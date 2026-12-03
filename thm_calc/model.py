"""Descrizione leggibile (LaTeX + testo) del modello di ottimizzazione corrente."""
from __future__ import annotations

from dataclasses import dataclass, field

from .config import Params


def fmt_num(v: float) -> str:
    """Numero in formato italiano: 3.500 | 1.234,50"""
    if float(v).is_integer():
        return f"{int(v):,}".replace(",", ".")
    return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _tex(v: float) -> str:
    return fmt_num(v).replace(".", "{.}").replace(",", "{,}")


@dataclass
class ModelDescription:
    objective_symbolic: str
    objective_instance: str
    definitions: list[tuple[str, str]] = field(default_factory=list)
    constraints: list[tuple[str, str]] = field(default_factory=list)
    text_lines: list[str] = field(default_factory=list)


def describe(p: Params, n_people: int = 0, n_forced_hotel: int = 0, n_forced_house: int = 0,
             has_tariffs: bool = False, n_home: int = 0) -> ModelDescription:
    H = len(p.houses)
    one = H == 1
    x = "x_i" if one else "x_{ih}"
    sx = r"\sum_{i}" if one else r"\sum_{i}\sum_{h}"
    cap = _tex(p.hotel_cap_per_night)

    obj_sym = rf"\max\; Z = {sx} c_i\,{x} - " + ("F\\,y" if one else r"\sum_{h} F_h\,y_h")
    if one:
        fixed = _tex(p.houses[0].fixed_cost) + r"\,y"
    elif H == 0:
        fixed = "0"
    else:
        fixed = "(" + " + ".join(rf"{_tex(h.fixed_cost)}\,y_{{{k + 1}}}"
                                 for k, h in enumerate(p.houses)) + ")"
    c_inst = rf"c_i\,{x}" if has_tariffs else rf"{cap}\, n_i\,{x}"
    sx_inst = sx.replace(r"\sum_{i}", rf"\sum_{{i=1}}^{{{n_people}}}") if n_people else sx
    obj_inst = rf"\max\; Z = {sx_inst} {c_inst} - {fixed}"

    defs = [
        (rf"{x} \in \{{0,1\}}", "1 se la persona i dorme " + ("nella House" if one else
                                                               "nella House h")
         + ", 0 se dorme in Hotel"),
        ("y \\in \\{0,1\\}" if one else "y_h \\in \\{0,1\\}",
         "1 se la House viene prenotata, e quindi si paga il suo costo fisso"),
        ("n_i", "notti della persona i = check-out − check-in"),
        ("p_i", "tariffa hotel a notte della persona i (colonna 'Costo Hotel/notte' dell'Excel)"
         + ("" if has_tariffs else f"; il file non la contiene, quindi vale il massimale "
                                   f"di {fmt_num(p.hotel_cap_per_night)} € per tutti")),
        (rf"c_i = n_i \cdot \min(p_i,\ {cap})",
         "costo hotel rimborsabile che si risparmia mettendo la persona i in House"),
    ]
    if one:
        h = p.houses[0]
        defs.append((rf"F = {_tex(h.fixed_cost)},\ K = {int(h.capacity)}",
                     f"costo fisso e posti letto di '{h.name}'"))
    elif H:
        defs.append(("F_h,\\ K_h", "costo fisso e posti letto di ogni House: " + "; ".join(
            f"{x_.name} {fmt_num(x_.fixed_cost)} €, {int(x_.capacity)} posti"
            for x_ in p.houses)))
    if p.bed_sharing:
        defs.append(("P_t", "persone presenti la notte t"))

    cons: list[tuple[str, str]] = []
    if H:
        sum_i = r"\sum_{i}" + (" x_i" if one else " x_{ih}")
        Ky = "K\\,y" if one else "K_h\\,y_h"
        per_h = "" if one else r" \quad \forall h"
        if not one:
            cons.append((r"\sum_{h} x_{ih} \le 1 \quad \forall i",
                         "ogni persona dorme in una sola House (o in Hotel)"))
        if p.bed_sharing:
            cons.append((rf"\sum_{{i \in P_t}} {x} \le {Ky} \quad \forall t" + per_h,
                         "ogni notte al massimo K persone presenti: un letto si libera quando "
                         "chi lo occupa riparte"))
        else:
            cons.append((rf"{sum_i} \le {Ky}" + per_h,
                         "un letto per persona per tutto il soggiorno: al massimo K persone, "
                         "nessuna se la House non è prenotata"))
        if p.fill_house:
            cons.append((rf"{sum_i} \ge {Ky}" + per_h,
                         "se la House è prenotata va riempita: almeno K persone"))
        if p.force_house_booking:
            cons.append(("y = 1" if one else r"y_h = 1 \quad \forall h",
                         "la House è obbligatoria: il costo fisso si paga comunque"))
        if n_forced_hotel:
            cons.append((rf"{x} = 0 \quad i \in \text{{forzati in Hotel}}",
                         f"{n_forced_hotel} persone forzate in Hotel"))
        if n_forced_house:
            cons.append((rf"{x} = 1 \quad i \in \text{{forzati in House}}",
                         f"{n_forced_house} persone forzate in House"))
        if n_home:
            cons.append((rf"{x} = 0 \quad i \in \text{{residenti}}",
                         f"{n_home} residenti a {p.event_city} dormono a casa: nessun alloggio"))
    cons.append((r"\text{a parità di } Z", "si scelgono le persone in ordine alfabetico del nome"))

    text = ["OBIETTIVO: massimizzare il risparmio sull'alloggio rispetto a 'Tutti in Hotel'",
            "  Z = Σ c_i·x_i − Σ F_h·y_h", "", "DEFINIZIONI"]
    text += [f"  {t}" for _, t in defs]
    text += ["  " + "c_i = n_i × min(p_i, " + fmt_num(p.hotel_cap_per_night) + " €)", "",
             "IPOTESI E VINCOLI"]
    text += [f"  - {t}" for _, t in cons]
    text += ["", "Trasporti e pasti non dipendono dall'alloggio: sono uguali nei due scenari e "
                 "non entrano nell'ottimizzazione."]
    return ModelDescription(obj_sym, obj_inst, defs, cons, text)
