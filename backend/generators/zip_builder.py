import io
import zipfile
from backend.models import clean_filename

class ExtratosZipBuilder:
    """
    Construtor e agregador de pacotes ZIP em memória RAM (streaming O(1)).
    Evita gravação em disco durante o processamento.
    """

    def __init__(self):
        self.buffer = io.BytesIO()
        self.zip_file = zipfile.ZipFile(self.buffer, mode="w", compression=zipfile.ZIP_DEFLATED)

    def adicionar_extrato(self, matricula: str, nome: str, pdf_bytes: bytes):
        """Grava o binário do PDF do colaborador diretamente no arquivo ZIP na memória."""
        mat_clean = clean_filename(str(matricula or "sem_mat"))
        nome_clean = clean_filename(nome or "colaborador")
        filename = f"Extratos/extrato_{mat_clean}_{nome_clean}.pdf"
        self.zip_file.writestr(filename, pdf_bytes)

    def fechar_e_obter_stream(self) -> io.BytesIO:
        """Finaliza o cabeçalho do arquivo ZIP e posiciona o ponteiro no início para envio."""
        self.zip_file.close()
        self.buffer.seek(0)
        return self.buffer
