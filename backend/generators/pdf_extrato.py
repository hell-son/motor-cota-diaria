import io
import base64
from PIL import Image
from fpdf import FPDF
from typing import Optional

def fmt_brl(n: float) -> str:
    """Formata valor em moeda Real (R$ 1.234,56)."""
    val = round(n or 0, 2)
    s = f"{val:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {s}"

def fmt_int(n: float) -> str:
    """Formata valor inteiro com separador de milhar (1.234)."""
    val = round(n or 0)
    return f"{val:,}".replace(",", ".")

def carregar_logo_pil(logo_base64: Optional[str]) -> Optional[Image.Image]:
    """Decodifica e otimiza a logo base64 para PIL.Image a 150 DPI."""
    if not logo_base64:
        return None
    try:
        raw_b64 = logo_base64
        if "base64," in raw_b64:
            raw_b64 = raw_b64.split("base64,")[1]
        img_bytes = base64.b64decode(raw_b64)
        img = Image.open(io.BytesIO(img_bytes))
        
        # Redimensiona para ~150x150px mantendo proporção
        max_dim = 150
        w, h = img.size
        if w > max_dim or h > max_dim:
            if w > h:
                h = int((h * max_dim) / w)
                w = max_dim
            else:
                w = int((w * max_dim) / h)
                h = max_dim
            img = img.resize((w, h), Image.Resampling.LANCZOS)
        return img
    except Exception:
        return None


class ExtratoIndividualPDF:
    """
    Construtor e gerador vetorial de alta performance das 2 vias do Extrato Individual.
    Implementa auto-shrink dinâmico de fonte para travar as tabelas no limite estrito de página.
    """

    def __init__(self, colab, mes_label: str, config, logo_img: Optional[Image.Image] = None, existing_pdf: Optional[FPDF] = None):
        self.colab = colab
        self.mes_label = mes_label
        self.config = config
        self.logo_img = logo_img
        
        # Se um PDF existente for passado, anexa as páginas nele; senão cria nova instância
        if existing_pdf is not None:
            self.pdf = existing_pdf
        else:
            self.pdf = FPDF(orientation="P", unit="mm", format="A4")
            self.pdf.set_auto_page_break(auto=False, margin=8)

        self.page_w = 210.0
        self.margin_x = 8.0
        self.usable_w = 194.0
        self.center_x = 105.0

    def _celula_auto_shrink(self, w: float, h: float, text: str, max_font: float = 6.8, min_font: float = 4.8, align: str = "L", fill: bool = False):
        """Reduz a fonte dinamicamente se o texto ultrapassar a largura da célula."""
        font_size = max_font
        self.pdf.set_font("Helvetica", size=font_size)
        
        # Margem de segurança de 1.8mm dentro da célula
        while font_size > min_font and self.pdf.get_string_width(text) > (w - 1.8):
            font_size -= 0.3
            self.pdf.set_font("Helvetica", size=font_size)
            
        self.pdf.cell(w, h, text, border=1, align=align, fill=fill)

    def desenhar_via(self, via_label: str):
        """Desenha uma via completa (A4 retrato)."""
        self.pdf.add_page()
        self.pdf.set_margins(self.margin_x, 8.0, self.margin_x)

        # 1. CABEÇALHO (LOGO + IDENTIFICAÇÃO)
        if self.logo_img:
            try:
                self.pdf.image(self.logo_img, x=self.margin_x, y=6.5, w=12, h=12)
            except Exception:
                self._desenhar_badge_iniciais()
        else:
            self._desenhar_badge_iniciais()

        # Textos da Empresa
        self.pdf.set_text_color(32, 27, 18)
        self.pdf.set_font("Helvetica", "B", 11)
        self.pdf.set_y(8.5)
        self.pdf.cell(self.usable_w, 4.5, self.config.empresa or "EMPRESA AGRÍCOLA", align="C", ln=True)

        self.pdf.set_text_color(74, 64, 48)
        self.pdf.set_font("Helvetica", size=8)
        self.pdf.cell(self.usable_w, 3.8, self.config.local or "POLO", align="C", ln=True)

        self.pdf.set_font("Helvetica", size=7)
        self.pdf.cell(self.usable_w, 3.5, "PCP - PLANEJAMENTO E CONTROLE DE PRODUÇÃO", align="C", ln=True)

        # Linha horizontal divisória escura
        self.pdf.set_draw_color(32, 27, 18)
        self.pdf.set_line_width(0.38)
        self.pdf.line(self.margin_x, 20.5, self.page_w - self.margin_x, 20.5)

        # 2. TÍTULOS E IDENTIFICAÇÃO DO COLABORADOR
        self.pdf.set_y(22.0)
        self.pdf.set_text_color(32, 27, 18)
        self.pdf.set_font("Helvetica", "B", 11.5)
        self.pdf.cell(self.usable_w, 4.8, "Extrato de Produção Individual", align="C", ln=True)

        self.pdf.set_text_color(74, 64, 48)
        self.pdf.set_font("Helvetica", size=8)
        self.pdf.cell(self.usable_w, 3.8, f"REFERÊNCIA: {self.mes_label}", align="C", ln=True)

        # Rótulo da Via em Vinho (#A5433A)
        self.pdf.set_text_color(165, 67, 58)
        self.pdf.set_font("Helvetica", "B", 8.5)
        self.pdf.cell(self.usable_w, 4.0, via_label, align="C", ln=True)

        # Linha de Identificação: Rótulos em Negrito e Valores em Peso Normal
        self._desenhar_linha_colaborador(self.pdf.get_y() + 0.5)

        # Banner de Rescisão (se aplicável)
        if self.colab.demissao_exibida:
            self.pdf.set_y(self.pdf.get_y() + 4.0)
            self.pdf.set_text_color(165, 67, 58)
            self.pdf.set_font("Helvetica", "B", 8.0)
            self.pdf.cell(self.usable_w, 4.0, f"FECHAMENTO DE RESCISÃO — DATA DE SAÍDA: {self.colab.demissao_exibida}", align="C", ln=True)
            table1_start_y = self.pdf.get_y() + 1.5
        else:
            table1_start_y = self.pdf.get_y() + 4.5

        # 3. TABELA 1: LANÇAMENTOS DIÁRIOS
        self.pdf.set_y(table1_start_y)
        
        # Configuração de Cores da Grade
        self.pdf.set_fill_color(237, 230, 216)  # #EDE6D8
        self.pdf.set_draw_color(201, 191, 168)  # #C9BFA8
        self.pdf.set_line_width(0.18)
        self.pdf.set_text_color(32, 27, 18)
        self.pdf.set_font("Helvetica", "B", 6.8)

        cols_t1 = [
            ("Data", 15.0, "L"),
            ("Fazenda", 48.0, "L"),
            ("Tarefa", 30.0, "L"),
            ("Unidade", 14.0, "L"),
            ("Produção", 16.0, "R"),
            ("Cota dia", 16.0, "R"),
            ("Excedente", 16.0, "R"),
            ("Valor unitario", 19.0, "R"),
            ("Prêmio", 20.0, "R"),
        ]

        # Cabeçalho da Tabela 1
        for title, w, align in cols_t1:
            self.pdf.cell(w, 4.2, title, border=1, align=align, fill=True)
        self.pdf.ln()

        # Linhas de Dados da Tabela 1
        self.pdf.set_draw_color(221, 212, 190)  # #DDD4BE
        self.pdf.set_line_width(0.14)

        for d in self.colab.linhas_diarias:
            cota_str = fmt_int(d.cota_dia) if d.tem_regra else "—"
            
            # Células com auto-shrink onde textos podem ser longos
            self._celula_auto_shrink(15.0, 3.8, d.data_str, align="L")
            self._celula_auto_shrink(48.0, 3.8, d.fazenda or "—", align="L")
            self._celula_auto_shrink(30.0, 3.8, d.tarefa, align="L")
            self._celula_auto_shrink(14.0, 3.8, d.unidade, align="L")
            self._celula_auto_shrink(16.0, 3.8, fmt_int(d.producao), align="R")
            self._celula_auto_shrink(16.0, 3.8, cota_str, align="R")
            self._celula_auto_shrink(16.0, 3.8, fmt_int(d.excedente_dia), align="R")
            self._celula_auto_shrink(19.0, 3.8, fmt_brl(d.valor_cacho), align="R")
            self._celula_auto_shrink(20.0, 3.8, fmt_brl(d.premio_cota_dia), align="R")
            self.pdf.ln()

        # 4. TABELA 2: RESUMO DE PREMIAÇÃO
        self.pdf.set_y(self.pdf.get_y() + 3.0)
        self.pdf.set_font("Helvetica", "B", 8.5)
        self.pdf.cell(self.usable_w, 4.0, "RESUMO DE PREMIAÇÃO", align="C", ln=True)

        self.pdf.set_fill_color(237, 230, 216)
        self.pdf.set_draw_color(201, 191, 168)
        self.pdf.set_line_width(0.18)
        self.pdf.set_font("Helvetica", "B", 6.8)

        cols_t2 = [
            ("Tarefa", 106.0, "L"),
            ("Produção", 28.0, "R"),
            ("Excedente", 28.0, "R"),
            ("Prêmio", 32.0, "R"),
        ]

        for title, w, align in cols_t2:
            self.pdf.cell(w, 4.2, title, border=1, align=align, fill=True)
        self.pdf.ln()

        self.pdf.set_draw_color(221, 212, 190)
        self.pdf.set_line_width(0.14)

        for r in self.colab.resumo_tarefas:
            tarefa_desc = f"{r.tarefa} ({r.municipio})" if r.municipio and r.municipio != "—" else r.tarefa
            self._celula_auto_shrink(106.0, 3.8, tarefa_desc, align="L")
            self._celula_auto_shrink(28.0, 3.8, fmt_int(r.producao_total), align="R")
            self._celula_auto_shrink(28.0, 3.8, fmt_int(r.excedente_total), align="R")
            self._celula_auto_shrink(32.0, 3.8, fmt_brl(r.premio_total), align="R")
            self.pdf.ln()

        # 5. TOTAL GERAL (ALINHADO À DIREITA)
        self.pdf.set_y(self.pdf.get_y() + 2.0)
        self.pdf.set_font("Helvetica", "B", 9.0)
        self.pdf.set_text_color(32, 27, 18)
        self.pdf.cell(self.usable_w, 4.5, f"TOTAL GERAL: {fmt_brl(self.colab.total_geral)}", align="R", ln=True)

        # 6. LINHA DE ASSINATURA
        sign_y = self.pdf.get_y() + 10.0
        if sign_y + 8.0 < 290.0:
            self.pdf.set_draw_color(32, 27, 18)
            self.pdf.set_line_width(0.28)
            self.pdf.line(self.center_x - 35, sign_y, self.center_x + 35, sign_y)

            self.pdf.set_y(sign_y + 1.2)
            self.pdf.set_font("Helvetica", size=7.5)
            self.pdf.set_text_color(74, 64, 48)
            self.pdf.cell(self.usable_w, 3.5, "Assinatura Colaborador", align="C")
        else:
            self.pdf.add_page()
            self.pdf.set_draw_color(32, 27, 18)
            self.pdf.set_line_width(0.28)
            self.pdf.line(self.center_x - 35, 30.0, self.center_x + 35, 30.0)

            self.pdf.set_y(31.2)
            self.pdf.set_font("Helvetica", size=7.5)
            self.pdf.set_text_color(74, 64, 48)
            self.pdf.cell(self.usable_w, 3.5, "Assinatura Colaborador", align="C")

    def _desenhar_badge_iniciais(self):
        """Desenha o círculo com iniciais caso não haja logo."""
        emp = self.config.empresa or "RT"
        iniciais = "".join([c for c in emp if c.isalnum()]).upper()[:2] or "RT"
        self.pdf.set_fill_color(165, 67, 58)
        self.pdf.ellipse(self.margin_x, 6.5, 12, 12, style="F")
        self.pdf.set_text_color(255, 255, 255)
        self.pdf.set_font("Helvetica", "B", 7.5)
        self.pdf.text(self.margin_x + 2.8, 14.5, iniciais)

    def _desenhar_linha_colaborador(self, y: float):
        """Renderiza a linha do colaborador com rótulos em negrito e valores normais."""
        self.pdf.set_y(y)
        parts = [
            ("COLABORADOR: ", True),
            (f"{self.colab.colaborador}   ·   ", False),
            ("MATRÍCULA: ", True),
            (f"{self.colab.matricula}   ·   ", False),
            ("CEI: ", True),
            (str(self.colab.cei), False),
        ]

        # Medição total para centralização
        total_w = 0.0
        for text, is_bold in parts:
            self.pdf.set_font("Helvetica", "B" if is_bold else "", 8.0)
            total_w += self.pdf.get_string_width(text)

        start_x = self.center_x - total_w / 2.0
        cur_x = start_x
        self.pdf.set_text_color(32, 27, 18)

        for text, is_bold in parts:
            self.pdf.set_font("Helvetica", "B" if is_bold else "", 8.0)
            self.pdf.text(cur_x, y + 2.5, text)
            cur_x += self.pdf.get_string_width(text)

    def compilar(self) -> bytes:
        """Executa a emissão das duas vias e retorna os bytes do PDF."""
        self.desenhar_via("1ª VIA: EMPREGADOR")
        self.desenhar_via("2ª VIA: COLABORADOR")
        return bytes(self.pdf.output())
