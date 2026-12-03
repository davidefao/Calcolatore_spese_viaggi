"""Flusso completo: Excel -> validazione -> calcoli -> ottimizzazione -> prospetto/Excel."""
from __future__ import annotations

from dataclasses import dataclass
from typing import Sequence

import pandas as pd

from .calc import check_against_params, compute_costs
from .config import Params, validate_params
from .errors import ERROR, CalcError, Issue
from .io_excel import FileLike, InputData, parse_constraint, read_input
from .model import ModelDescription, describe
from .optimizer import Allocation, allocate
from .report import Result, build_result, write_excel


@dataclass
class RunOutput:
    data: InputData
    costs: pd.DataFrame
    allocation: Allocation
    result: Result
    model: ModelDescription
    excel: bytes
    params: Params


def apply_constraints(data: InputData, constraints: Sequence[object] | None) -> None:
    """Sovrascrive la colonna vincolo con i valori modificati da interfaccia."""
    if constraints is None:
        return
    if len(constraints) != len(data.df):
        raise CalcError("dati", [Issue(ERROR, "Vincoli di alloggio non allineati ai dipendenti: "
                                              "ricarica il file.")])
    data.df["vincolo"] = [parse_constraint(v) for v in constraints]


def describe_for(df: pd.DataFrame, p: Params) -> ModelDescription:
    """Formula del modello per i dati correnti (df di input o di costi)."""
    if df.empty:
        return describe(p)
    home = pd.Series([not p.residents_lodged and p.is_event_city(c) for c in df["citta"]],
                     index=df.index)
    v = df["vincolo"].where(~home, None)
    n_hotel = int((v == "HOTEL").sum())
    n_house = int((v.notna() & (v != "HOTEL")).sum())
    has_tariffs = bool(df["costo_hotel_notte"].notna().any())
    return describe(p, len(df), n_hotel, n_house, has_tariffs, int(home.sum()))


def run(file: FileLike | None, p: Params, sheet: str | None = None,
        constraints: Sequence[object] | None = None) -> RunOutput:
    perrs = validate_params(p)
    if perrs:
        raise CalcError("parametri", [Issue(ERROR, m) for m in perrs])
    data = read_input(file, sheet)
    apply_constraints(data, constraints)
    data.issues.extend(check_against_params(data.df, p))
    if data.errors:
        raise CalcError("dati", data.issues)
    costs = compute_costs(data.df, p)
    allocation = allocate(costs, p)
    result = build_result(costs, allocation, p)
    model = describe_for(costs, p)
    excel = write_excel(result, p, model, data.warnings)
    return RunOutput(data, costs, allocation, result, model, excel, p)
