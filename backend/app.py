import io
import os
import sys
from fastapi import FastAPI, HTTPException
from fastapi.responses import StreamingResponse, FileResponse
from fastapi.middleware.cors import CORSMiddleware
from fastapi.staticfiles import StaticFiles

from backend.models import PayloadExtratosRequest
from backend.generators.pdf_extrato import ExtratoIndividualPDF, carregar_logo_pil
from backend.generators.zip_builder import ExtratosZipBuilder
from fpdf import FPDF

app = FastAPI(
    title="Motor Cota Diária - Engine Backend",
    description="Backend de alta performance para apuração e geração de relatórios",
    version="2.0.0"
)

# Habilita CORS para conexão com o frontend Vite (desenvolvimento e produção local)
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

@app.get("/api/health")
def health_check():
    """Endpoint de checagem de integridade do servidor local."""
    return {"status": "ok", "engine": "Python FPDF2 + FastAPI", "version": "2.0.0"}

@app.post("/api/gerar-extratos")
def gerar_extratos(payload: PayloadExtratosRequest):
    """
    Endpoint principal para geração industrial de extratos em streaming.
    Recebe o payload estruturado do React e devolve o binário (.zip ou .pdf).
    """
    if not payload.colaboradores:
        raise HTTPException(status_code=400, detail="Nenhum colaborador enviado no payload.")

    # 1. Carrega e otimiza a imagem da logo uma única vez na memória
    logo_img = carregar_logo_pil(payload.config.logo_base64)
    total_colabs = len(payload.colaboradores)

    # 2. ROTA A: Pacote ZIP com arquivos individuais por colaborador (O(1) Memory Footprint)
    if payload.tipo_saida == "zip":
        zip_builder = ExtratosZipBuilder()

        for colab in payload.colaboradores:
            # Instância isolada descartável por colaborador
            pdf_builder = ExtratoIndividualPDF(
                colab=colab,
                mes_label=payload.mes_label,
                config=payload.config,
                logo_img=logo_img
            )
            pdf_bytes = pdf_builder.compilar()
            zip_builder.adicionar_extrato(colab.matricula, colab.colaborador, pdf_bytes)

            # Descarte explícito de memória
            del pdf_builder
            del pdf_bytes

        stream = zip_builder.fechar_e_obter_stream()
        safe_name = f"{payload.filename}.zip"
        return StreamingResponse(
            stream,
            media_type="application/zip",
            headers={"Content-Disposition": f'attachment; filename="{safe_name}"'}
        )

    # 3. ROTA B: PDF Único Consolidado com todas as páginas
    else:
        master_pdf = FPDF(orientation="P", unit="mm", format="A4")
        master_pdf.set_auto_page_break(auto=False, margin=8)

        for colab in payload.colaboradores:
            pdf_builder = ExtratoIndividualPDF(
                colab=colab,
                mes_label=payload.mes_label,
                config=payload.config,
                logo_img=logo_img,
                existing_pdf=master_pdf
            )
            pdf_builder.desenhar_via("1ª VIA: EMPREGADOR")
            pdf_builder.desenhar_via("2ª VIA: COLABORADOR")
            del pdf_builder

        pdf_bytes = bytes(master_pdf.output())
        del master_pdf
        stream = io.BytesIO(pdf_bytes)
        safe_name = f"{payload.filename}.pdf"
        return StreamingResponse(
            stream,
            media_type="application/pdf",
            headers={"Content-Disposition": f'attachment; filename="{safe_name}"'}
        )

# Monta a pasta dist/ estática do React tanto em modo dev quanto empacotado via PyInstaller
def get_dist_path():
    if getattr(sys, "frozen", False):
        base_dir = getattr(sys, "_MEIPASS", os.path.dirname(sys.executable))
        p1 = os.path.join(base_dir, "dist")
        if os.path.exists(p1):
            return p1
        p2 = os.path.join(base_dir, "_internal", "dist")
        if os.path.exists(p2):
            return p2
        return os.path.join(os.path.dirname(sys.executable), "dist")
    return os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "dist"))

dist_path = get_dist_path()
if os.path.exists(dist_path):
    app.mount("/", StaticFiles(directory=dist_path, html=True), name="static")

