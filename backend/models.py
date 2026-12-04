from pydantic import BaseModel, Field
from typing import List, Optional
import re
import unicodedata

def clean_filename(s: str) -> str:
    """Remove caracteres especiais e espaços para nomes de arquivos seguros."""
    s = unicodedata.normalize("NFD", s).encode("ascii", "ignore").decode("utf-8")
    s = re.sub(r"[^\w\s-]", "", s).strip()
    return re.sub(r"[-\s]+", "_", s)

class LancamentoDiarioItem(BaseModel):
    data_str: str = Field(alias="DATA_STR")
    fazenda: Optional[str] = Field(default="—", alias="FAZENDA")
    tarefa: str = Field(alias="TAREFA")
    unidade: str = Field(default="CACHO", alias="UNIDADE")
    producao: float = Field(default=0, alias="PRODUCAO")
    cota_dia: float = Field(default=0, alias="COTA_DIA")
    tem_regra: bool = Field(default=False, alias="TEM_REGRA")
    excedente_dia: float = Field(default=0, alias="EXCEDENTE_DIA")
    valor_cacho: float = Field(default=0, alias="VALOR_CACHO")
    premio_cota_dia: float = Field(default=0, alias="PREMIO_COTA_DIA")

class ResumoTarefaItem(BaseModel):
    tarefa: str
    municipio: Optional[str] = None
    producao_total: float = 0
    excedente_total: float = 0
    premio_total: float = 0

class ColaboradorExtratoItem(BaseModel):
    colaborador: str
    matricula: str = "—"
    cei: str = "—"
    demissao_exibida: Optional[str] = None
    linhas_diarias: List[LancamentoDiarioItem]
    resumo_tarefas: List[ResumoTarefaItem]
    total_geral: float = 0

class ConfigRelatorio(BaseModel):
    empresa: str = "RT AGRÍCOLA"
    local: str = "Polo 1 (CDP)"
    logo_base64: Optional[str] = None

class PayloadExtratosRequest(BaseModel):
    colaboradores: List[ColaboradorExtratoItem]
    mes_label: str = ""
    config: ConfigRelatorio = Field(default_factory=ConfigRelatorio)
    filename: str = "Extratos"
    tipo_saida: str = "zip"  # "zip" para pasta com PDFs individuais, ou "pdf_unico"
