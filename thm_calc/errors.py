"""Errori e avvisi di validazione, pensati per essere mostrati all'utente."""
from __future__ import annotations

from dataclasses import dataclass

import pandas as pd

ERROR = "Errore"
WARNING = "Avviso"


@dataclass
class Issue:
    level: str
    message: str
    row: int | None = None  # numero di riga Excel (1-based, come la vede l'utente)
    column: str | None = None

    @property
    def is_error(self) -> bool:
        return self.level == ERROR


def issues_frame(issues: list[Issue]) -> pd.DataFrame:
    return pd.DataFrame(
        [
            {
                "Tipo": i.level,
                "Riga Excel": "" if i.row is None else i.row,
                "Colonna": i.column or "",
                "Problema": i.message,
            }
            for i in issues
        ],
        columns=["Tipo", "Riga Excel", "Colonna", "Problema"],
    )


class CalcError(Exception):
    """Errore bloccante con elenco di problemi da mostrare all'utente.

    kind: "file" (file mancante/illeggibile), "template" (struttura non conforme),
    "dati" (valori non validi), "parametri", "vincoli" (problema infeasible).
    """

    def __init__(self, kind: str, issues: list[Issue]):
        self.kind = kind
        self.issues = issues
        super().__init__("; ".join(i.message for i in issues))

    @property
    def show_template(self) -> bool:
        return self.kind in {"file", "template", "dati"}
