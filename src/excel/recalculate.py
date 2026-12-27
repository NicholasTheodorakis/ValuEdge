"""Gera a cópia de leitura do modelo, recalculada pelo LibreOffice sem abrir janela."""

import subprocess
import tempfile
import time
from pathlib import Path

from src.config import libreoffice_path

RETRY_WAITS = (3, 8, 15)  # segundos; a recusa do Windows costuma passar sozinha

# Sem isto, o LibreOffice pode reaproveitar valores antigos gravados no arquivo.
# 0 = recalcular sempre ao abrir.
_PROFILE_SETTINGS = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry"
 xmlns:xs="http://www.w3.org/2001/XMLSchema"
 xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Calc/Formula/Load">
<prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop>
</item>
</oor:items>
"""


def _run(command: list[str], timeout: float) -> subprocess.CompletedProcess[str]:
    """Abre o LibreOffice. Se o Windows recusar por um instante, espera e tenta de novo."""
    refused = None
    for wait in (0, *RETRY_WAITS):
        time.sleep(wait)
        try:
            return subprocess.run(command, capture_output=True, text=True, errors="replace", timeout=timeout)
        except PermissionError as error:
            refused = error
    raise RuntimeError(
        "O Windows não deixou abrir o LibreOffice. Costuma ser o antivírus e passar sozinho: "
        "espere alguns segundos e tente de novo."
    ) from refused


def recalculate(source: Path, output_dir: Path, timeout: int = 180) -> Path:
    """Recalcula `source` e devolve `<nome>_leitura.xlsx` em `output_dir`.

    Essa cópia serve só para o programa ler resultados; nunca vai para o usuário.
    """
    return recalculate_many([source], output_dir, timeout)[0]


def recalculate_many(sources: list[Path], output_dir: Path, timeout: int = 180) -> list[Path]:
    """Recalcula vários arquivos abrindo o LibreOffice uma vez só. Os nomes não podem se repetir."""
    names = [source.stem for source in sources]
    if len(set(names)) != len(names):
        raise ValueError("Os arquivos a recalcular precisam ter nomes diferentes.")
    output_dir.mkdir(parents=True, exist_ok=True)
    targets = []
    # O perfil temporário evita conflito com um LibreOffice já aberto pelo usuário.
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as temp:
        profile, converted_dir = Path(temp) / "perfil", Path(temp) / "saida"
        (profile / "user").mkdir(parents=True)
        (profile / "user" / "registrymodifications.xcu").write_text(
            _PROFILE_SETTINGS, encoding="utf-8"
        )
        result = _run(
            [
                str(libreoffice_path()),
                f"-env:UserInstallation={profile.as_uri()}",
                "--headless",
                "--convert-to",
                "xlsx:Calc MS Excel 2007 XML",
                "--outdir",
                str(converted_dir),
                *(str(source.resolve()) for source in sources),
            ],
            timeout,
        )
        for source in sources:
            converted = converted_dir / f"{source.stem}.xlsx"
            if result.returncode != 0 or not converted.is_file():
                raise RuntimeError(
                    f"O LibreOffice não recalculou {source.name}: {result.stderr.strip()}"
                )
            target = output_dir / f"{source.stem}_leitura.xlsx"
            target.write_bytes(converted.read_bytes())
            targets.append(target)
    return targets
