"""Caminhos do projeto e configurações lidas do .env."""

import os
from pathlib import Path

from dotenv import load_dotenv

ROOT = Path(__file__).resolve().parent.parent
MODEL_PATH = ROOT / "modelo" / "Modelo_Padrao_Valuation_IB_v1.10.xlsx"
MODEL_VERSION = MODEL_PATH.stem.rsplit("_", 1)[-1]  # "v1.10"


def libreoffice_path() -> Path:
    """Devolve o executável do LibreOffice definido em LIBREOFFICE_PATH."""
    load_dotenv(ROOT / ".env")
    value = os.getenv("LIBREOFFICE_PATH", "").strip()
    if not value:
        raise RuntimeError("Preencha LIBREOFFICE_PATH no arquivo .env.")
    path = Path(value)
    if not path.is_file():
        raise RuntimeError(f"LibreOffice não encontrado em: {path}")
    return path
