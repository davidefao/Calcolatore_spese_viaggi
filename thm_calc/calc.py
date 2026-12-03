"""Calcoli per dipendente: notti, diaria, trasporto effettivo, costo hotel."""
from __future__ import annotations

import pandas as pd

from .config import Params
from .errors import ERROR, Issue


def _is_set(v: object) -> bool:
    return v is not None and not (isinstance(v, float) and pd.isna(v))


def check_against_params(df: pd.DataFrame, p: Params) -> list[Issue]:
    """Verifiche che dipendono dai parametri (persone forzate in House/Hotel)."""
    issues: list[Issue] = []

    forced_any = 0
    forced_specific: dict[str, int] = {}
    for _, r in df.iterrows():
        v = r["vincolo"]
        if not _is_set(v):
            continue
        if not p.residents_lodged and p.is_event_city(r["citta"]):
            issues.append(Issue(ERROR, f"{r['nome']} risiede a {p.event_city} e, con le ipotesi "
                                       "attuali, non viene alloggiato: toglilo dalle persone "
                                       "forzate.", int(r["riga_excel"])))
            continue
        if v == "HOTEL":
            continue
        if v == "HOUSE":
            forced_any += 1
            continue
        h = p.house_by_name(v)
        if h is None:
            issues.append(Issue(ERROR, f"{r['nome']} è forzato in '{v}', che non è tra le House "
                                       "configurate.", int(r["riga_excel"])))
        else:
            forced_specific[h.name] = forced_specific.get(h.name, 0) + 1

    total_cap = sum(int(h.capacity) for h in p.houses)
    if (forced_any or forced_specific) and not p.houses:
        issues.append(Issue(ERROR, "Ci sono persone forzate in House ma nessuna House è "
                                   "configurata."))
    if not p.bed_sharing:
        for name, n in forced_specific.items():
            cap = int(p.house_by_name(name).capacity)
            if n > cap:
                issues.append(Issue(ERROR, f"{n} persone forzate in '{name}' ma i posti sono "
                                           f"solo {cap}."))
        n_forced = forced_any + sum(forced_specific.values())
        if p.houses and n_forced > total_cap:
            issues.append(Issue(ERROR, f"{n_forced} persone forzate in House ma i posti letto "
                                       f"totali sono {total_cap}."))
    return issues


def compute_costs(df: pd.DataFrame, p: Params) -> pd.DataFrame:
    """Aggiunge le colonne di calcolo. Presuppone input già validato."""
    out = df.copy()
    ci = pd.to_datetime(out["check_in"])
    co = pd.to_datetime(out["check_out"])
    bk = pd.to_datetime(out["data_prenotazione"])

    out["giorni_anticipo"] = (ci - bk).dt.days.astype(int)
    out["penale"] = out["giorni_anticipo"] < p.penalty_threshold_days

    bases, sources = [], []
    for _, r in out.iterrows():
        if not pd.isna(r["costo_trasporto"]):
            bases.append(float(r["costo_trasporto"]))
            sources.append("Excel")
        elif p.is_event_city(r["citta"]):
            bases.append(0.0)
            sources.append("Città evento")
        elif p.city_price(r["citta"]) is not None:
            bases.append(float(p.city_price(r["citta"])))
            sources.append("Tabella città")
        else:
            bases.append(float(p.default_transport_price))
            sources.append("Prezzo di default")
    out["trasporto_base"] = bases
    out["fonte_prezzo"] = sources
    factor = 1 + p.penalty_pct / 100.0
    out["trasporto_effettivo"] = out["trasporto_base"].where(
        ~out["penale"], out["trasporto_base"] * factor).round(2)
    out["costo_penale"] = (out["trasporto_effettivo"] - out["trasporto_base"]).round(2)

    out["notti"] = (co - ci).dt.days.astype(int)
    out["giorni_diaria"] = out["notti"] + 1
    out["costo_pasti"] = (out["giorni_diaria"] * p.meal_per_day).round(2)

    out["alloggiato"] = [p.residents_lodged or not p.is_event_city(c) for c in out["citta"]]
    tariff = out["costo_hotel_notte"].fillna(p.hotel_cap_per_night)
    out["hotel_notte_rimborsabile"] = tariff.clip(upper=p.hotel_cap_per_night).round(2)
    out["costo_hotel"] = (out["notti"] * out["hotel_notte_rimborsabile"]).round(2)
    out.loc[~out["alloggiato"], ["hotel_notte_rimborsabile", "costo_hotel"]] = 0.0
    out["vincolo"] = out["vincolo"].where(out["vincolo"].notna(), None)
    return out.reset_index(drop=True)
