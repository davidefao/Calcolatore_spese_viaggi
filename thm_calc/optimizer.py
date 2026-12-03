"""Allocazione House/Hotel come problema di programmazione lineare intera (MILP).

Variabili: x[i,h] = 1 se la persona i dorme nella House h; y[h] = 1 se la House h è prenotata.
Obiettivo (max): risparmio = Σ c_i x_ih − Σ F_h y_h, con c_i = costo hotel evitato.
Vincoli (ipotesi modificabili da Params):
  - ogni persona al più in una House (altrimenti Hotel)
  - capienza: Σ_i x_ih ≤ K_h y_h, oppure per ogni notte t se i letti sono riutilizzabili
  - House obbligatoria (y = 1), House da riempire (Σ_i x_ih ≥ K_h y_h)
  - persone forzate in Hotel / House; residenti non alloggiati
A parità di risparmio si sceglie in ordine alfabetico del nome (secondo stadio).
"""
from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from datetime import timedelta

import numpy as np
import pandas as pd
from scipy.optimize import Bounds, LinearConstraint, milp
from scipy.sparse import lil_matrix

from .config import HOME_LABEL, HOTEL_LABEL, Params, norm_text
from .errors import ERROR, CalcError, Issue

TIME_LIMIT_S = 120

# HiGHS (dietro scipy.optimize.milp) crea strutture interne legate al thread chiamante: su
# Windows, chiamarlo ogni volta da un thread nuovo (come fa Streamlit a ogni rerun) degrada
# fino a bloccarsi. Tutte le risoluzioni passano quindi da un unico thread persistente.
_SOLVER_THREAD = ThreadPoolExecutor(max_workers=1, thread_name_prefix="thm-milp")


def _milp(*args, **kwargs):
    return _SOLVER_THREAD.submit(milp, *args, **kwargs).result()


@dataclass
class Allocation:
    assignment: list[str]
    houses_booked: dict[str, bool]
    saving: float
    optimal: bool = True
    notes: list[str] = field(default_factory=list)


def _alphabetical_ranks(costs: pd.DataFrame) -> np.ndarray:
    keys = costs["nome"].map(norm_text).tolist()
    order = sorted(range(len(costs)), key=lambda i: (keys[i], i))
    ranks = np.empty(len(costs))
    for pos, i in enumerate(order):
        ranks[i] = pos + 1
    return ranks


def _nights(ci, co) -> list:
    return [ci + timedelta(days=k) for k in range((co - ci).days)]


def _infeasible(p: Params, costs: pd.DataFrame) -> CalcError:
    hints = []
    if p.fill_house:
        n_free = int(((costs["vincolo"] != "HOTEL") & costs["alloggiato"]).sum())
        hints.append("l'ipotesi 'la House va riempita' richiede almeno "
                     f"{sum(int(h.capacity) for h in p.houses)} persone assegnabili, "
                     f"ce ne sono {n_free}")
    if p.force_house_booking:
        hints.append("l'ipotesi 'House obbligatoria' impone di prenotare tutte le House")
    n_forced = int(costs["vincolo"].notna().sum())
    if n_forced:
        hints.append(f"{n_forced} persone sono forzate in House o in Hotel")
    msg = "Le ipotesi impostate sono in contraddizione: nessuna allocazione le rispetta tutte."
    if hints:
        msg += " Da controllare: " + "; ".join(hints) + "."
    return CalcError("vincoli", [Issue(ERROR, msg)])


def allocate(costs: pd.DataFrame, p: Params) -> Allocation:
    N, H = len(costs), len(p.houses)
    lodged = costs["alloggiato"].tolist() if "alloggiato" in costs else [True] * N
    base_label = [HOTEL_LABEL if l else HOME_LABEL for l in lodged]
    if N == 0:
        return Allocation([], {h.name: False for h in p.houses}, 0.0)
    if H == 0:
        return Allocation(base_label, {}, 0.0, notes=["Nessuna House configurata: tutti in "
                                                       "Hotel."])

    c = costs["costo_hotel"].to_numpy(float)
    nx, nv = N * H, N * H + H

    def xi(i: int, h: int) -> int:
        return i * H + h

    obj = np.zeros(nv)
    lb, ub = np.zeros(nv), np.ones(nv)
    for i in range(N):
        for h in range(H):
            obj[xi(i, h)] = -c[i]
    for h, house in enumerate(p.houses):
        obj[nx + h] = house.fixed_cost
        if p.force_house_booking:
            lb[nx + h] = 1
        if int(house.capacity) == 0:
            ub[[xi(i, h) for i in range(N)]] = 0

    row_lo = np.zeros(N)
    for i, v in enumerate(costs["vincolo"]):
        if not lodged[i]:
            ub[[xi(i, h) for h in range(H)]] = 0
            continue
        if v is None or (isinstance(v, float) and np.isnan(v)):
            continue
        if v == "HOTEL":
            ub[[xi(i, h) for h in range(H)]] = 0
        elif v == "HOUSE":
            row_lo[i] = 1
        else:
            target = next(h for h, x in enumerate(p.houses) if norm_text(x.name) == norm_text(v))
            for h in range(H):
                if h == target:
                    lb[xi(i, h)] = 1
                else:
                    ub[xi(i, h)] = 0
    if np.any(lb > ub):
        raise _infeasible(p, costs)

    rows: list[tuple[dict[int, float], float, float]] = []
    for i in range(N):  # ogni persona al più in una House
        rows.append(({xi(i, h): 1.0 for h in range(H)}, row_lo[i], 1.0))
    if p.bed_sharing:
        stays = [_nights(a, b) for a, b in zip(costs["check_in"], costs["check_out"])]
        all_nights = sorted({n for s in stays for n in s})
        present: dict = {t: [] for t in all_nights}
        for i, s in enumerate(stays):
            for t in s:
                present[t].append(i)
        for h, house in enumerate(p.houses):
            for t in all_nights:   # capienza notte per notte
                coefs = {xi(i, h): 1.0 for i in present[t]}
                coefs[nx + h] = -int(house.capacity)
                rows.append((coefs, -np.inf, 0.0))
            for i in range(N):     # chi ha 0 notti può stare in House solo se prenotata
                if not stays[i]:
                    rows.append(({xi(i, h): 1.0, nx + h: -1.0}, -np.inf, 0.0))
    else:
        for h, house in enumerate(p.houses):   # un letto per persona per tutto il soggiorno
            coefs = {xi(i, h): 1.0 for i in range(N)}
            coefs[nx + h] = -int(house.capacity)
            rows.append((coefs, -np.inf, 0.0))
    if p.fill_house:
        for h, house in enumerate(p.houses):
            coefs = {xi(i, h): 1.0 for i in range(N)}
            coefs[nx + h] = -int(house.capacity)
            rows.append((coefs, 0.0, np.inf))

    A = lil_matrix((len(rows), nv))
    lo, hi = np.zeros(len(rows)), np.zeros(len(rows))
    for r, (coefs, l, u) in enumerate(rows):
        for j, v in coefs.items():
            A[r, j] = v
        lo[r], hi[r] = l, u
    A = A.tocsr()
    integrality = np.ones(nv)
    opts = {"mip_rel_gap": 0.0, "time_limit": TIME_LIMIT_S, "presolve": True}

    res = _milp(obj, constraints=[LinearConstraint(A, lo, hi)], integrality=integrality,
                bounds=Bounds(lb, ub), options=opts)
    notes: list[str] = []
    if res.x is None:
        if res.status != 1:
            raise _infeasible(p, costs)
        raise CalcError("vincoli", [Issue(ERROR, "Il calcolo ha superato il tempo massimo "
                                                 f"({TIME_LIMIT_S} s) senza trovare una "
                                                 "soluzione.")])
    optimal = res.status == 0
    if not optimal:
        notes.append(f"Il calcolo ha raggiunto il tempo massimo ({TIME_LIMIT_S} s): la "
                     "soluzione è valida ma potrebbe non essere la migliore possibile.")
    best = float(obj @ res.x)
    x = res.x

    # Secondo stadio: a parità di risparmio, ordine alfabetico
    ranks = _alphabetical_ranks(costs)
    obj2 = np.zeros(nv)
    for i in range(N):
        for h in range(H):
            obj2[xi(i, h)] = ranks[i] + h / (H + 1)
    tol = 1e-7 * max(1.0, abs(best)) + 1e-6
    res2 = _milp(obj2, constraints=[LinearConstraint(A, lo, hi),
                                    LinearConstraint(obj.reshape(1, -1), -np.inf, best + tol)],
                 integrality=integrality, bounds=Bounds(lb, ub), options=opts)
    if res2.x is not None and float(obj @ res2.x) <= best + tol:
        x = res2.x

    xr = np.round(x).astype(int)
    assignment = []
    occupants = [0] * H
    for i in range(N):
        h_sel = [h for h in range(H) if xr[xi(i, h)] == 1]
        if h_sel:
            assignment.append(p.houses[h_sel[0]].name)
            occupants[h_sel[0]] += 1
        else:
            assignment.append(base_label[i])
    booked = {
        house.name: bool(xr[nx + h] == 1 and (occupants[h] > 0 or p.force_house_booking))
        for h, house in enumerate(p.houses)
    }
    return Allocation(assignment, booked, -best, optimal, notes)
