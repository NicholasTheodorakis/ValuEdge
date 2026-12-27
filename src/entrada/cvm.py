"""Baixa e lê as demonstrações consolidadas dos dados abertos da CVM (DFP e ITR)."""

import zipfile
from functools import lru_cache
from pathlib import Path

import pandas as pd
import requests

from src.config import ROOT

BASE_URL = "https://dados.cvm.gov.br/dados/CIA_ABERTA/DOC"
CACHE = ROOT / "dados" / "cvm"
STATEMENTS = ("BPA", "BPP", "DRE", "DFC_MI", "DFC_MD", "DMPL")
SCALE = {"MIL": 1.0, "UNIDADE": 0.001}


def file_name(document: str, year: int) -> str:
    return f"{document.lower()}_cia_aberta_{year}.zip"


def download(document: str, year: int, folder: Path = CACHE) -> Path:
    """Baixa o arquivo anual de 'DFP' ou 'ITR', se ainda não estiver no computador."""
    target = folder / file_name(document, year)
    if target.exists():
        return target
    folder.mkdir(parents=True, exist_ok=True)
    partial = target.with_suffix(".parcial")
    url = f"{BASE_URL}/{document}/DADOS/{target.name}"
    with requests.get(url, stream=True, timeout=60) as response:
        response.raise_for_status()
        with partial.open("wb") as file:
            for block in response.iter_content(1 << 20):
                file.write(block)
    if not zipfile.is_zipfile(partial):
        raise ValueError(f"O arquivo {target.name} veio incompleto da CVM. Tente de novo.")
    partial.replace(target)
    return target


def _read_csv(archive: zipfile.ZipFile, name: str, cnpj: str) -> pd.DataFrame:
    with archive.open(name) as file:
        table = pd.read_csv(file, sep=";", encoding="latin-1", dtype=str, quoting=3)
    return table[table["CNPJ_CIA"] == cnpj]


def read_statements(path: Path, cnpj: str) -> pd.DataFrame:
    """Contas consolidadas da empresa em R$ mil, só da versão mais recente de cada data."""
    return _read_statements(path, cnpj, path.stat().st_mtime_ns).copy()


@lru_cache(maxsize=32)
def _read_statements(path: Path, cnpj: str, modified: int) -> pd.DataFrame:
    """Leitura guardada na memória; um arquivo novo da CVM (outra data de modificação) é lido de novo."""
    document, year = path.name.split("_")[0], path.stem[-4:]
    parts = []
    with zipfile.ZipFile(path) as archive:
        names = set(archive.namelist())
        for statement in STATEMENTS:
            name = f"{document}_cia_aberta_{statement}_con_{year}.csv"
            if name in names:
                rows = _read_csv(archive, name, cnpj)
                parts.append(rows.assign(statement=statement))
    data = pd.concat(parts, ignore_index=True)
    data["VERSAO"] = data["VERSAO"].astype(int)
    data = data[data["VERSAO"] == data.groupby("DT_REFER")["VERSAO"].transform("max")]
    data["value"] = data["VL_CONTA"].astype(float) * data["ESCALA_MOEDA"].map(SCALE)
    return data.reset_index(drop=True)


def read_share_count(path: Path, cnpj: str) -> pd.DataFrame:
    """Ações emitidas e em tesouraria por data de referência."""
    document, year = path.name.split("_")[0], path.stem[-4:]
    with zipfile.ZipFile(path) as archive:
        return _read_csv(archive, f"{document}_cia_aberta_composicao_capital_{year}.csv", cnpj)
