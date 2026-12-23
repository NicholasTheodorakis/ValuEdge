"""Lembra a última ficha de cada empresa, só neste computador.

Empresa confidencial fica em `clientes/<empresa>/ficha.json`; as outras, em `dados/fichas/`.
As duas pastas estão fora do Git.
"""

import json
import re
import unicodedata
from datetime import date
from pathlib import Path

from src.config import ROOT
from src.ficha.fields import DOCUMENT_FIELDS, FIELDS, Values

_NOT_SAVED = {"last_year", "reference", *(field.key for field in DOCUMENT_FIELDS)}


def _digits(cnpj: object) -> str:
    return re.sub(r"\D", "", str(cnpj or ""))


def _slug(name: object) -> str:
    """'Padaria São João Ltda.' -> 'padaria_sao_joao_ltda'."""
    plain = unicodedata.normalize("NFKD", str(name or "")).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]+", "_", plain.lower()).strip("_")


class CriteriaMemory:
    def __init__(self, root: Path = ROOT) -> None:
        self.confidential, self.regular = root / "clientes", root / "dados" / "fichas"

    def _files(self) -> list[Path]:
        return [*self.confidential.glob("*/ficha.json"), *self.regular.glob("*.json")]

    def _find(self, cnpj: object, name: object) -> list[tuple[Path, dict]]:
        """Fichas da empresa: pelo CNPJ quando os dois lados têm; senão, pelo nome."""
        digits, slug = _digits(cnpj), _slug(name)
        found = []
        for path in self._files():
            try:
                saved = json.loads(path.read_text(encoding="utf-8"))
                known = _digits(saved["values"].get("cnpj"))
                same = known == digits if known and digits else _slug(saved["values"].get("name")) == slug != ""
                date.fromisoformat(saved["confirmed"])
            except (OSError, ValueError, KeyError, TypeError, AttributeError):
                continue  # arquivo estragado: a ficha volta às sugestões padrão
            if same:
                found.append((path, saved))
        return found

    def load(self, cnpj: object, name: object) -> tuple[Values, date] | None:
        """Última ficha da empresa e a data em que foi confirmada."""
        found = self._find(cnpj, name)
        if not found:
            return None
        _, saved = max(found, key=lambda item: item[1]["confirmed"])
        return saved["values"], date.fromisoformat(saved["confirmed"])

    def save(self, values: Values, today: date) -> Path:
        """Guarda a ficha no lugar certo e tira a cópia antiga, se a confidencialidade mudou."""
        slug = _slug(values["name"]) or _digits(values.get("cnpj")) or "empresa"
        if values.get("confidential"):
            target = self.confidential / slug / "ficha.json"
        else:
            target = self.regular / f"{slug}.json"
        old = [path for path, _ in self._find(values.get("cnpj"), values["name"]) if path != target]
        kept = {
            field.key: values.get(field.key)
            for field in FIELDS
            if field.key not in _NOT_SAVED and field.applies(values)
        }
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(
            json.dumps({"confirmed": today.isoformat(), "values": kept}, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        for path in old:
            path.unlink()
        return target
