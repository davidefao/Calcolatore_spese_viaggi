"""Prospetto riepilogativo e file Excel di output."""
from __future__ import annotations

import io
from dataclasses import dataclass, field

import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .config import HOME_LABEL, HOTEL_LABEL, Params
from .errors import Issue, issues_frame
from .model import ModelDescription, fmt_num
from .optimizer import Allocation

EUR = '#,##0.00 "€"'
PCT = "0.0%"
DATE = "DD/MM/YYYY"

DETAIL_COLUMNS = {
    "nome": "Nome",
    "citta": "Città",
    "data_prenotazione": "Data Prenotazione",
    "check_in": "Check-in",
    "check_out": "Check-out",
    "giorni_anticipo": "Giorni di anticipo",
    "penale_txt": "Penale trasporto",
    "fonte_prezzo": "Fonte prezzo",
    "trasporto_base": "Trasporto base €",
    "trasporto_effettivo": "Trasporto effettivo €",
    "notti": "Notti",
    "giorni_diaria": "Giorni diaria",
    "costo_pasti": "Pasti €",
    "hotel_notte_rimborsabile": "Hotel rimborsabile €/notte",
    "costo_hotel": "Alloggio se tutti in Hotel €",
    "vincolo_txt": "Forzato in",
    "alloggio": "Alloggio assegnato",
    "costo_alloggio_opt": "Alloggio ottimizzato €",
    "totale_opt": "Totale persona €",
}
EUR_COLS = {v for v in DETAIL_COLUMNS.values() if v.endswith("€") or v.endswith("€/notte")}
DATE_COLS = {"Data Prenotazione", "Check-in", "Check-out"}


@dataclass
class Result:
    detail: pd.DataFrame          # colonne interne
    detail_view: pd.DataFrame     # colonne con nomi leggibili
    comparison: pd.DataFrame      # solo voci confrontabili: alloggio e totale
    cost_items: pd.DataFrame      # voci di costo della soluzione ottimizzata
    houses: pd.DataFrame
    kpi: dict
    notes: list[str] = field(default_factory=list)


def _pct(a: float, b: float) -> float:
    return a / b if b else 0.0


def build_result(costs: pd.DataFrame, alloc: Allocation, p: Params) -> Result:
    d = costs.copy()
    d["alloggio"] = alloc.assignment
    occupants = d["alloggio"].value_counts().to_dict()
    house_cost = {h.name: h.fixed_cost for h in p.houses}

    def lodging_cost(row) -> float:
        if row["alloggio"] in (HOTEL_LABEL, HOME_LABEL):
            return row["costo_hotel"]
        return round(house_cost[row["alloggio"]] / occupants[row["alloggio"]], 2)

    d["costo_alloggio_opt"] = d.apply(lodging_cost, axis=1) if len(d) else []
    d["totale_base"] = (d["trasporto_effettivo"] + d["costo_pasti"] + d["costo_hotel"]).round(2)
    d["totale_opt"] = (d["trasporto_effettivo"] + d["costo_pasti"]
                       + d["costo_alloggio_opt"]).round(2)
    d["penale_txt"] = d["penale"].map({True: "Sì", False: "No"})
    d["vincolo_txt"] = d["vincolo"].map(
        lambda v: "" if v is None or v != v else {"HOUSE": "House", "HOTEL": "Hotel"}.get(v, v))

    in_hotel = d["alloggio"] == HOTEL_LABEL
    at_home = d["alloggio"] == HOME_LABEL
    in_house = ~in_hotel & ~at_home
    transport = float(d["trasporto_effettivo"].sum())
    transport_base = float(d["trasporto_base"].sum())
    penalties = float(d["costo_penale"].sum())
    meals = float(d["costo_pasti"].sum())
    lodging_base = float(d["costo_hotel"].sum())
    hotel_opt = float(d.loc[in_hotel, "costo_hotel"].sum())
    house_opt = float(sum(h.fixed_cost for h in p.houses if alloc.houses_booked.get(h.name)))
    lodging_opt = hotel_opt + house_opt
    base_total = transport + meals + lodging_base
    opt_total = transport + meals + lodging_opt
    saving = base_total - opt_total

    comparison = pd.DataFrame([
        {"Voce": "Alloggio", "Tutti in Hotel €": lodging_base, "Con House €": lodging_opt,
         "Saving €": lodging_base - lodging_opt,
         "Saving %": _pct(lodging_base - lodging_opt, lodging_base)},
        {"Voce": "Totale trasferta", "Tutti in Hotel €": base_total, "Con House €": opt_total,
         "Saving €": saving, "Saving %": _pct(saving, base_total)},
    ]).round({"Tutti in Hotel €": 2, "Con House €": 2, "Saving €": 2, "Saving %": 4})

    n_pen = int(d["penale"].sum())
    items = [
        ("Trasporti", transport,
         f"prezzo base {fmt_num(round(transport_base, 2))} € + penali "
         f"{fmt_num(round(penalties, 2))} € ({n_pen} biglietti prenotati a meno di "
         f"{p.penalty_threshold_days} giorni)"),
        ("Pasti (diaria)", meals,
         f"{int(d['giorni_diaria'].sum())} giorni × {fmt_num(p.meal_per_day)} €"),
    ]
    for h in p.houses:
        mask = d["alloggio"] == h.name
        if alloc.houses_booked.get(h.name):
            items.append((f"Alloggio – {h.name}", h.fixed_cost,
                          f"{int(mask.sum())} persone, {int(d.loc[mask, 'notti'].sum())} notti "
                          "(costo fisso)"))
    items.append(("Alloggio – Hotel", hotel_opt,
                  f"{int(in_hotel.sum())} persone, {int(d.loc[in_hotel, 'notti'].sum())} notti"))
    items.append(("TOTALE", opt_total, ""))
    cost_items = pd.DataFrame(items, columns=["Voce", "Importo €", "Dettaglio"])
    cost_items["Importo €"] = cost_items["Importo €"].round(2)

    house_rows = []
    for h in p.houses:
        mask = d["alloggio"] == h.name
        booked = alloc.houses_booked.get(h.name, False)
        avoided = float(d.loc[mask, "costo_hotel"].sum())
        house_rows.append({
            "House": h.name,
            "Posti letto": int(h.capacity),
            "Costo fisso €": h.fixed_cost,
            "Prenotata": "Sì" if booked else "No",
            "Persone": int(mask.sum()),
            "Notti": int(d.loc[mask, "notti"].sum()),
            "Hotel evitato €": round(avoided, 2),
            "Risparmio netto €": round(avoided - (h.fixed_cost if booked else 0.0), 2),
        })
    houses = pd.DataFrame(house_rows, columns=[
        "House", "Posti letto", "Costo fisso €", "Prenotata", "Persone", "Notti",
        "Hotel evitato €", "Risparmio netto €"])

    kpi = {
        "persone": len(d),
        "in_house": int(in_house.sum()),
        "in_hotel": int(in_hotel.sum()),
        "a_casa": int(at_home.sum()),
        "notti_house": int(d.loc[in_house, "notti"].sum()),
        "notti_hotel": int(d.loc[in_hotel, "notti"].sum()),
        "notti_totali": int(d["notti"].sum()),
        "giorni_diaria": int(d["giorni_diaria"].sum()),
        "persone_con_penale": n_pen,
        "costo_penali": round(penalties, 2),
        "trasporti_base": round(transport_base, 2),
        "trasporti": round(transport, 2),
        "pasti": round(meals, 2),
        "hotel_ottimizzato": round(hotel_opt, 2),
        "house_ottimizzato": round(house_opt, 2),
        "alloggio_base": round(lodging_base, 2),
        "alloggio_ottimizzato": round(lodging_opt, 2),
        "totale_base": round(base_total, 2),
        "totale_ottimizzato": round(opt_total, 2),
        "saving": round(saving, 2),
        "saving_pct": _pct(saving, base_total),
        "saving_pct_alloggio": _pct(lodging_base - lodging_opt, lodging_base),
    }
    notes = list(alloc.notes)
    if saving < 0:
        notes.append("Con le ipotesi scelte la soluzione costa più di 'Tutti in Hotel'.")
    for h in p.houses:
        if alloc.houses_booked.get(h.name) and not (d["alloggio"] == h.name).any():
            notes.append(f"'{h.name}' è prenotata ma vuota: il costo fisso è comunque incluso.")
        if not alloc.houses_booked.get(h.name):
            notes.append(f"'{h.name}' non viene prenotata: il costo fisso supererebbe le notti "
                         "di hotel risparmiate.")

    view = d[list(DETAIL_COLUMNS)].rename(columns=DETAIL_COLUMNS)
    return Result(d, view, comparison, cost_items, houses, kpi, notes)


# --------------------------------------------------------------------------- Excel

HEAD_FILL = PatternFill("solid", fgColor="1F4E78")
TOTAL_FILL = PatternFill("solid", fgColor="DDEBF7")
THIN = Side(style="thin", color="BFBFBF")


def _style_table(ws, df: pd.DataFrame, start_row: int = 1, start_col: int = 1,
                 eur: set | None = None, pct: set | None = None,
                 dates: set | None = None) -> None:
    eur, pct, dates = eur or set(), pct or set(), dates or set()
    for j, col in enumerate(df.columns, start=start_col):
        c = ws.cell(row=start_row, column=j)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = HEAD_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        fmt = EUR if col in eur else PCT if col in pct else DATE if col in dates else None
        width = max([len(str(col))] + [len(str(v)) for v in df[col].head(200)]) + 2
        letter = get_column_letter(j)
        ws.column_dimensions[letter].width = max(ws.column_dimensions[letter].width or 0,
                                                 min(max(width, 10), 60))
        for i in range(len(df)):
            cell = ws.cell(row=start_row + 1 + i, column=j)
            cell.border = Border(bottom=THIN)
            if fmt:
                cell.number_format = fmt
    ws.row_dimensions[start_row].height = 30


def _bold_row(ws, row: int, ncols: int) -> None:
    for j in range(1, ncols + 1):
        ws.cell(row=row, column=j).font = Font(bold=True)
        ws.cell(row=row, column=j).fill = TOTAL_FILL


def write_excel(res: Result, p: Params, model: ModelDescription,
                issues: list[Issue] | None = None) -> bytes:
    buf = io.BytesIO()
    k = res.kpi
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        # ---- Riepilogo
        cmp_row = 4
        res.comparison.to_excel(xw, sheet_name="Riepilogo", index=False, startrow=cmp_row - 1)
        ws = xw.sheets["Riepilogo"]
        ws["A1"] = "THM – Prospetto costi e saving"
        ws["A1"].font = Font(bold=True, size=14)
        ws["A2"] = (f"Saving netto {fmt_num(k['saving'])} € ({k['saving_pct']:.1%} del totale "
                    f"trasferta, {k['saving_pct_alloggio']:.1%} dell'alloggio) · "
                    f"{k['in_house']} persone in House, {k['in_hotel']} in Hotel")
        ws.cell(row=cmp_row - 1, column=1,
                value="Confronto con lo scenario 'Tutti in Hotel'").font = Font(bold=True)
        _style_table(ws, res.comparison, start_row=cmp_row,
                     eur={c for c in res.comparison.columns if c.endswith("€")},
                     pct={"Saving %"})
        _bold_row(ws, cmp_row + len(res.comparison), len(res.comparison.columns))

        items_row = cmp_row + len(res.comparison) + 3
        ws.cell(row=items_row - 1, column=1,
                value="Voci di costo della soluzione ottimizzata").font = Font(bold=True)
        res.cost_items.to_excel(xw, sheet_name="Riepilogo", index=False,
                                startrow=items_row - 1)
        _style_table(ws, res.cost_items, start_row=items_row, eur={"Importo €"})
        _bold_row(ws, items_row + len(res.cost_items), len(res.cost_items.columns))
        ws.column_dimensions["A"].width = 32
        ws.column_dimensions["C"].width = 70

        r = items_row + len(res.cost_items) + 2
        for n in res.notes:
            ws.cell(row=r, column=1, value="Nota: " + n).font = Font(italic=True)
            r += 1

        # ---- Dettaglio dipendenti
        view = res.detail_view
        view.to_excel(xw, sheet_name="Dettaglio dipendenti", index=False)
        ws = xw.sheets["Dettaglio dipendenti"]
        _style_table(ws, view, eur=EUR_COLS, dates=DATE_COLS)
        tot_row = len(view) + 2
        ws.cell(row=tot_row, column=1, value="TOTALE").font = Font(bold=True)
        for j, col in enumerate(view.columns, start=1):
            if col in EUR_COLS - {"Hotel rimborsabile €/notte"} or col in {"Notti",
                                                                           "Giorni diaria"}:
                letter = get_column_letter(j)
                c = ws.cell(row=tot_row, column=j, value=f"=SUM({letter}2:{letter}{tot_row - 1})")
                c.font = Font(bold=True)
                c.fill = TOTAL_FILL
                if col in EUR_COLS:
                    c.number_format = EUR
        ws.freeze_panes = "B2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(view.columns))}{len(view) + 1}"

        # ---- Allocazione
        alloc = res.detail[["nome", "citta", "check_in", "check_out", "notti", "costo_hotel",
                            "alloggio"]].rename(columns={
            "nome": "Nome", "citta": "Città", "check_in": "Check-in", "check_out": "Check-out",
            "notti": "Notti", "costo_hotel": "Hotel evitabile €",
            "alloggio": "Alloggio assegnato"})
        alloc = alloc.sort_values(["Alloggio assegnato", "Hotel evitabile €", "Nome"],
                                  ascending=[True, False, True], kind="stable")
        alloc.to_excel(xw, sheet_name="Allocazione", index=False)
        ws = xw.sheets["Allocazione"]
        _style_table(ws, alloc, eur={"Hotel evitabile €"}, dates={"Check-in", "Check-out"})
        off = len(alloc.columns) + 2
        res.houses.to_excel(xw, sheet_name="Allocazione", index=False, startcol=off - 1)
        _style_table(ws, res.houses, start_col=off,
                     eur={c for c in res.houses.columns if c.endswith("€")})

        # ---- Parametri e ipotesi
        yn = {True: "Sì", False: "No"}
        prm = [
            ("Città evento", p.event_city),
            ("Diaria pasti €/giorno (incl. check-in e check-out)", p.meal_per_day),
            ("Massimale hotel €/notte", p.hotel_cap_per_night),
            ("Penale trasporto %", p.penalty_pct),
            ("Prezzo trasporto di default (città non in tabella) €",
             p.default_transport_price),
            ("Penale se prenotato a meno di N giorni dal check-in, N =",
             p.penalty_threshold_days),
            ("Ipotesi: letto riutilizzabile tra soggiorni non sovrapposti", yn[p.bed_sharing]),
            ("Ipotesi: House obbligatoria", yn[p.force_house_booking]),
            ("Ipotesi: se prenotata la House va riempita", yn[p.fill_house]),
            ("Ipotesi: i residenti nella città evento vengono alloggiati",
             yn[p.residents_lodged]),
        ]
        pdf = pd.DataFrame(prm, columns=["Parametro", "Valore"])
        pdf.to_excel(xw, sheet_name="Parametri", index=False)
        ws = xw.sheets["Parametri"]
        _style_table(ws, pdf)
        ws.column_dimensions["A"].width = 60
        ws.column_dimensions["B"].width = 18
        hdf = pd.DataFrame([{"House": h.name, "Posti letto": int(h.capacity),
                             "Costo fisso €": h.fixed_cost} for h in p.houses],
                           columns=["House", "Posti letto", "Costo fisso €"])
        hdf.to_excel(xw, sheet_name="Parametri", index=False, startcol=3)
        _style_table(ws, hdf, start_col=4, eur={"Costo fisso €"})
        cdf = pd.DataFrame(sorted(p.city_prices.items()),
                           columns=["Città", "Prezzo trasporto base €"])
        cdf.to_excel(xw, sheet_name="Parametri", index=False, startcol=7)
        _style_table(ws, cdf, start_col=8, eur={"Prezzo trasporto base €"})

        # ---- Modello
        mdf = pd.DataFrame({"Modello di ottimizzazione": model.text_lines})
        mdf.to_excel(xw, sheet_name="Modello", index=False)
        ws = xw.sheets["Modello"]
        ws.column_dimensions["A"].width = 110
        ws["A1"].font = Font(bold=True, color="FFFFFF")
        ws["A1"].fill = HEAD_FILL

        # ---- Avvisi
        if issues:
            idf = issues_frame(issues)
            idf.to_excel(xw, sheet_name="Avvisi input", index=False)
            _style_table(xw.sheets["Avvisi input"], idf)
            xw.sheets["Avvisi input"].column_dimensions["D"].width = 100
    return buf.getvalue()
