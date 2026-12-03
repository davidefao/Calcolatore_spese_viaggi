"""Interfaccia Streamlit del calcolatore costi THM.

Avvio:  streamlit run app.py
"""
from __future__ import annotations

import hashlib
from datetime import date
from pathlib import Path

import pandas as pd
import streamlit as st

from thm_calc.calc import check_against_params
from thm_calc.config import (DEFAULT_CITY_PRICES, HOME_LABEL, HOTEL_LABEL, House, Params,
                             validate_params)
from thm_calc.errors import ERROR, CalcError, Issue, issues_frame
from thm_calc.io_excel import build_template, list_sheets, read_input, template_frame
from thm_calc.model import fmt_num
from thm_calc.pipeline import apply_constraints, describe_for, run

EXAMPLE_FILE = Path(__file__).parent / "examples" / "Viaggi.xlsx"
DEFAULTS = Params()

st.set_page_config(page_title="THM – Calcolatore trasferte", page_icon="🧳", layout="wide")

ERROR_TITLES = {
    "file": "File mancante o non leggibile",
    "template": "Input errato: il file non rispetta il template",
    "dati": "Input errato: ci sono valori da correggere",
    "parametri": "Parametri non validi",
    "vincoli": "Ipotesi incompatibili: nessuna allocazione possibile",
}


def eur(v: float) -> str:
    return fmt_num(round(v, 2)) + " €"


def pct(v: float) -> str:
    return f"{v:.1%}".replace(".", ",")


def show_template(expanded: bool, key: str) -> None:
    with st.expander("📄 Template da seguire", expanded=expanded):
        st.markdown("Una riga per dipendente. Le prime cinque colonne sono **obbligatorie**, "
                    "le altre si possono omettere. Le intestazioni sono riconosciute anche con "
                    "piccole varianti (es. *Citta*, *Check in*).")
        st.dataframe(template_frame(), hide_index=True, width="stretch")
        st.download_button("⬇️ Scarica il template Excel", build_template(),
                           file_name="THM_template_input.xlsx",
                           mime="application/vnd.openxmlformats-officedocument."
                                "spreadsheetml.sheet", key=key)


def show_calc_error(err: CalcError, key: str) -> None:
    errors = [i for i in err.issues if i.is_error]
    st.error(f"**{ERROR_TITLES.get(err.kind, 'Errore')}** – {len(errors)} "
             f"{'problema' if len(errors) == 1 else 'problemi'} da correggere.", icon="🚫")
    st.dataframe(issues_frame(err.issues), hide_index=True, width="stretch")
    if err.show_template:
        show_template(expanded=err.kind in {"file", "template"}, key=f"tpl_{key}")


def show_issues(issues: list[Issue], key: str) -> None:
    if not issues:
        return
    n_err = sum(i.is_error for i in issues)
    if n_err:
        st.error(f"**Input errato** – {n_err} {'errore' if n_err == 1 else 'errori'} da "
                 "correggere prima di calcolare.", icon="🚫")
    else:
        st.warning(f"{len(issues)} {'avviso' if len(issues) == 1 else 'avvisi'}: il calcolo è "
                   "comunque possibile.", icon="⚠️")
    st.dataframe(issues_frame(issues), hide_index=True, width="stretch")
    if n_err:
        show_template(expanded=False, key=f"tpl_{key}")


# ============================================================== sidebar: parametri di costo
if "reset_n" not in st.session_state:
    st.session_state.reset_n = 0
rn = st.session_state.reset_n

with st.sidebar:
    st.header("⚙️ Parametri di costo")
    event_city = st.text_input("Città dell'evento", DEFAULTS.event_city, key=f"city_{rn}",
                               help="Chi parte da questa città non ha costi di trasporto.")
    meal = st.number_input("Diaria pasti (€/giorno)", min_value=0.0, value=DEFAULTS.meal_per_day,
                           step=5.0, key=f"meal_{rn}",
                           help="Conteggiata anche nei giorni di check-in e check-out.")
    cap = st.number_input("Massimale hotel (€/notte a persona)", min_value=0.0,
                          value=DEFAULTS.hotel_cap_per_night, step=5.0, key=f"cap_{rn}")
    pen = st.number_input("Penale trasporto (%)", min_value=0.0, max_value=1000.0,
                          value=DEFAULTS.penalty_pct, step=5.0, key=f"pen_{rn}")
    thr = st.number_input("Penale se prenotato a meno di … giorni dal check-in", min_value=0,
                          max_value=365, value=DEFAULTS.penalty_threshold_days, step=1,
                          key=f"thr_{rn}",
                          help="Con 14: prenotato 14 giorni prima nessuna penale, 13 sì.")
    st.divider()
    if st.button("↺ Ripristina i valori di default", width="stretch"):
        st.session_state.reset_n += 1
        st.session_state.pop("output", None)
        st.rerun()

# ============================================================== header
st.title("🧳 THM – Calcolatore costi trasferta")
st.markdown("Calcola notti, diaria e trasporto effettivo per ogni dipendente, decide chi "
            "alloggia in **House** e chi in **Hotel** per spendere il meno possibile, e "
            "confronta il risultato con lo scenario *Tutti in Hotel*.")

# ============================================================== 1. dati
st.subheader("1 · Dati dei dipendenti")
c_up, c_tpl = st.columns([3, 2])
with c_up:
    uploaded = st.file_uploader("Carica il file Excel (.xlsx)", type=["xlsx", "xlsm"])
    use_example = st.toggle("Usa i dati di esempio (15 dipendenti, THM Milano)", value=True,
                            disabled=uploaded is not None,
                            help="Attivo solo se non hai caricato un file.")
with c_tpl:
    show_template(expanded=False, key="tpl_top")

file_bytes: bytes | None = None
source = ""
if uploaded is not None:
    file_bytes, source = uploaded.getvalue(), uploaded.name
elif use_example and EXAMPLE_FILE.exists():
    file_bytes, source = EXAMPLE_FILE.read_bytes(), "Viaggi.xlsx (esempio)"

sheet = None
data = None
load_error: CalcError | None = None
if file_bytes is not None:
    try:
        sheets = list_sheets(file_bytes)
        if len(sheets) > 1:
            sheet = st.selectbox("Foglio da leggere", sheets, key="sheet")
        data = read_input(file_bytes, sheet)
    except CalcError as e:
        load_error = e
    except Exception:  # pragma: no cover - difesa da file anomali
        load_error = CalcError("file", [Issue(ERROR, "Il file non può essere letto: verifica "
                                                     "che sia un Excel .xlsx valido.")])
file_sig = hashlib.md5(file_bytes).hexdigest() if file_bytes else "none"

if file_bytes is None:
    st.info("Nessun file caricato: carica un Excel oppure attiva i dati di esempio.", icon="📂")
elif load_error is not None:
    show_calc_error(load_error, "load")
preview_box = st.container()  # riempito dopo, quando la tabella prezzi è nota

# ============================================================== 2. prezzi trasporti
st.subheader("2 · Prezzi dei trasporti")
c_c, c_info = st.columns([3, 2])
with c_c:
    default_price = st.number_input(
        "Prezzo di default per le città non in tabella (€)", min_value=0.0,
        value=DEFAULTS.default_transport_price, step=10.0, key=f"defprice_{rn}",
        help="Usato per chi parte da una città che non compare nella tabella sotto "
             "(e non ha il Costo Trasporto nell'Excel).")
    cities_df = st.data_editor(
        pd.DataFrame([{"Città": k, "Prezzo base €": v} for k, v in DEFAULT_CITY_PRICES.items()]),
        num_rows="dynamic", hide_index=True, key=f"cities_{rn}", width="stretch", height=250,
        column_config={
            "Città": st.column_config.TextColumn(required=True),
            "Prezzo base €": st.column_config.NumberColumn(min_value=0.0, format="%.2f €",
                                                           required=True),
        })
    default_note = st.empty()  # città del file che usano il prezzo di default
with c_info:
    st.info("Prezzo base del biglietto per città di partenza, prima della penale. I valori di "
            "default sono indicativi: sostituiscili con quelli reali. Se l'Excel ha la colonna "
            "*Costo Trasporto*, per quella persona vale il valore dell'Excel.", icon="🚆")

# ============================================================== 3. modello
st.subheader("3 · Modello di ottimizzazione")
st.markdown("**Obiettivo:** massimizzare il risparmio sull'alloggio rispetto a *Tutti in "
            "Hotel*. Trasporti e pasti non cambiano in base a dove si dorme, quindi restano "
            "fuori dall'ottimizzazione.")
c_hyp, c_formula = st.columns([1, 1], gap="large")

with c_hyp:
    st.markdown("##### Ipotesi e vincoli (modificabili)")
    st.markdown("**House disponibili**: posti letto (K) e costo fisso (F). Aggiungi una riga per "
                "avere più House.")
    houses_df = st.data_editor(
        pd.DataFrame([{"Nome": h.name, "Posti letto": h.capacity, "Costo fisso €": h.fixed_cost}
                      for h in DEFAULTS.houses]),
        num_rows="dynamic", hide_index=True, key=f"houses_{rn}", width="stretch",
        column_config={
            "Nome": st.column_config.TextColumn(required=True),
            "Posti letto": st.column_config.NumberColumn(min_value=0, step=1, format="%d",
                                                         required=True),
            "Costo fisso €": st.column_config.NumberColumn(min_value=0.0, format="%.2f €",
                                                           required=True),
        })
    bed_sharing = st.toggle(
        "Un letto si libera quando chi lo occupa riparte", key=f"share_{rn}",
        help="Spento: ogni persona in House occupa un letto per tutto il soggiorno (al massimo "
             "K persone in totale). Acceso: conta chi è presente notte per notte, quindi chi "
             "arriva dopo può usare il letto di chi è già partito.")
    force = st.toggle("La House è obbligatoria (costo fisso già impegnato)", key=f"force_{rn}",
                      help="Il costo fisso si paga comunque, anche se non conviene.")
    fill = st.toggle("Se prenotata, la House va riempita", key=f"fill_{rn}",
                     help="Almeno K persone devono dormire nella House.")
    residents = st.toggle(f"I residenti a {event_city or 'città evento'} vengono alloggiati",
                          value=True, key=f"resid_{rn}",
                          help="Spento: chi abita nella città dell'evento dorme a casa e non "
                               "ha costi di alloggio.")

# --- costruzione parametri
param_errors: list[str] = []
houses: list[House] = []
for _, r in houses_df.iterrows():
    if all(pd.isna(v) or str(v).strip() == "" for v in r.values):
        continue
    houses.append(House(
        name="" if pd.isna(r["Nome"]) else str(r["Nome"]).strip(),
        capacity=None if pd.isna(r["Posti letto"]) else float(r["Posti letto"]),
        fixed_cost=None if pd.isna(r["Costo fisso €"]) else float(r["Costo fisso €"]),
    ))
city_prices: dict[str, float] = {}
for _, r in cities_df.iterrows():
    name = "" if pd.isna(r["Città"]) else str(r["Città"]).strip()
    price = None if pd.isna(r["Prezzo base €"]) else float(r["Prezzo base €"])
    if not name and price is None:
        continue
    if name in city_prices:
        param_errors.append(f"Tabella prezzi trasporto: città '{name}' duplicata.")
    city_prices[name] = price
params = Params(event_city=event_city.strip(), meal_per_day=meal, hotel_cap_per_night=cap,
                penalty_pct=pen, penalty_threshold_days=int(thr), city_prices=city_prices,
                default_transport_price=default_price,
                houses=houses, bed_sharing=bed_sharing, force_house_booking=force,
                fill_house=fill, residents_lodged=residents)
param_errors += validate_params(params)
for h in houses:
    if h.capacity is not None and h.capacity == h.capacity:
        h.capacity = int(h.capacity)

# --- città del file senza prezzo in tabella (sezione 2)
if data is not None and not param_errors:
    df_ = data.df
    uses_default = sorted({c for c, t in zip(df_["citta"], df_["costo_trasporto"])
                           if c and pd.isna(t) and not params.is_event_city(c)
                           and params.city_price(c) is None})
    if uses_default:
        default_note.caption(f"Città del file non in tabella, a {eur(default_price)}: "
                             + ", ".join(uses_default) + ".")

# --- anteprima dati (sezione 1)
if data is not None:
    with preview_box:
        st.markdown(f"**Anteprima** – `{source}`"
                    + (f", foglio *{data.sheet}*" if data.sheet else "")
                    + f" · {len(data.df)} dipendenti")
        prev = data.df.rename(columns={
            "riga_excel": "Riga", "nome": "Nome", "citta": "Città",
            "data_prenotazione": "Prenotazione", "check_in": "Check-in", "check_out": "Check-out",
            "costo_trasporto": "Costo trasporto €", "costo_hotel_notte": "Hotel €/notte (p_i)"})
        cols = ["Riga", "Nome", "Città", "Prenotazione", "Check-in", "Check-out"]
        cols += [c for c in ("Costo trasporto €", "Hotel €/notte (p_i)")
                 if prev[c].notna().any()]
        st.dataframe(prev[cols], hide_index=True, width="stretch", height=250, column_config={
            **{c: st.column_config.DateColumn(format="DD/MM/YYYY")
               for c in ("Prenotazione", "Check-in", "Check-out")},
            "Costo trasporto €": st.column_config.NumberColumn(format="%.2f €"),
            "Hotel €/notte (p_i)": st.column_config.NumberColumn(format="%.2f €"),
        })
        file_issues = list(data.issues)
        if not param_errors:
            file_issues += check_against_params(data.df, params)
        show_issues(file_issues, "preview")

# --- persone forzate (sezione 3)
constraints = None
constraint_issues: list[Issue] = []
with c_hyp:
    st.markdown("**Persone forzate** (vuoto = decide il modello)")
    if data is None:
        st.caption("Disponibile dopo aver caricato i dati.")
    else:
        names = data.df["nome"].tolist()
        dup = {n for n in names if names.count(n) > 1}
        labels = [f"{n} (riga {r})" if n in dup else n
                  for n, r in zip(names, data.df["riga_excel"])]
        idx = {lab: i for i, lab in enumerate(labels)}
        targets = [HOTEL_LABEL] + [h.name for h in houses if h.name]
        chosen: dict[int, list[str]] = {}
        for t in targets:
            sel = st.multiselect(f"Sempre in {t}", labels, key=f"force_{t}_{file_sig}_{rn}",
                                 placeholder="Nessuno")
            for lab in sel:
                chosen.setdefault(idx[lab], []).append(t)
        constraints = [None] * len(labels)
        for i, ts in chosen.items():
            if len(ts) > 1:
                constraint_issues.append(Issue(ERROR, f"{labels[i]} è forzato in più posti "
                                                      f"({', '.join(ts)}): lascialo in uno solo."))
            constraints[i] = "HOTEL" if ts[0] == HOTEL_LABEL else ts[0]
        apply_constraints(data, constraints)
        if not param_errors:
            constraint_issues += [i for i in check_against_params(data.df, params)
                                  if i.column != "Città"]
        for i in constraint_issues:
            st.error(i.message, icon="🚫")

# --- formula (sezione 3)
with c_formula:
    st.markdown("##### Formula")
    with st.container(border=True):
        if param_errors:
            st.error("**Parametri non validi**\n\n" + "\n".join(f"- {m}" for m in param_errors),
                     icon="🚫")
        else:
            md = describe_for(data.df if data is not None else pd.DataFrame(), params)
            st.markdown("**Da massimizzare** (risparmio sull'alloggio)")
            st.latex(md.objective_symbolic)
            st.latex(md.objective_instance)
            st.markdown("**Dove**")
            for tex, txt in md.definitions:
                st.markdown(f"- ${tex}$: {txt}")
            st.markdown("**Vincoli** (seguono le ipotesi a sinistra)")
            for tex, txt in md.constraints:
                st.markdown(f"- ${tex}$ — {txt}")

# ============================================================== calcola
signature = hashlib.md5(repr((file_sig, sheet, params, constraints)).encode()).hexdigest()
st.write("")
clicked = st.button("🧮  CALCOLA", type="primary", width="stretch", key="calcola")
if clicked:
    st.session_state.pop("output", None)
    try:
        if param_errors:
            raise CalcError("parametri", [Issue(ERROR, m) for m in param_errors])
        if constraint_issues:
            raise CalcError("vincoli", constraint_issues)
        with st.spinner("Calcolo in corso…"):
            out = run(file_bytes, params, sheet, constraints)
        st.session_state.output = out
        st.session_state.output_sig = signature
    except CalcError as e:
        show_calc_error(e, "calc")
    except Exception as e:
        st.error("**Errore imprevisto** durante il calcolo. Controlla il file e i parametri; "
                 "se il problema persiste segnala il dettaglio qui sotto.", icon="💥")
        with st.expander("Dettaglio tecnico"):
            st.exception(e)

# ============================================================== 4. risultati
out = st.session_state.get("output")
if out is not None:
    st.subheader("4 · Risultati")
    if st.session_state.get("output_sig") != signature:
        st.warning("Dati, parametri o ipotesi modificati dopo l'ultimo calcolo: premi "
                   "**CALCOLA** per aggiornare.", icon="🔄")
    res, k = out.result, out.result.kpi
    used_params = out.params

    # --- snapshot: il succo del confronto
    where = f"{k['in_hotel']} in Hotel" + (f", {k['a_casa']} a casa" if k["a_casa"] else "")
    snapshot = [
        ("Saving netto", eur(k["saving"]), f"{pct(k['saving_pct'])} del totale", "normal",
         f"{pct(k['saving_pct_alloggio'])} del costo di alloggio"),
        ("Alloggio", eur(k["alloggio_ottimizzato"]), pct(-k["saving_pct_alloggio"]), "inverse",
         f"Tutti in Hotel: {eur(k['alloggio_base'])}"),
        ("Costo totale trasferta", eur(k["totale_ottimizzato"]), pct(-k["saving_pct"]),
         "inverse", f"Tutti in Hotel: {eur(k['totale_base'])}"),
        ("Persone in House", f"{k['in_house']} su {k['persone']}", None, "off", where),
    ]
    for col, (label, value, delta, color, note) in zip(st.columns(4), snapshot):
        with col.container(border=True):
            st.metric(label, value, delta=delta, delta_color=color)
            st.caption(note)
    for n in res.notes:
        st.info(n, icon="ℹ️")

    st.download_button("⬇️  Scarica i risultati (.xlsx)", out.excel,
                       file_name=f"THM_risultati_{date.today():%Y%m%d}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       type="primary", width="stretch", key="download")

    # --- un box per ogni voce di costo
    st.markdown("##### Voci di costo")
    boxes = [
        ("🚆 Trasporti", k["trasporti"],
         f"Prezzo base {eur(k['trasporti_base'])} + penali {eur(k['costo_penali'])} "
         f"({k['persone_con_penale']} biglietti prenotati a meno di "
         f"{used_params.penalty_threshold_days} giorni dal check-in)."),
        ("🍽️ Pasti", k["pasti"],
         f"{k['giorni_diaria']} giorni di diaria × {eur(used_params.meal_per_day)}, "
         "check-in e check-out inclusi."),
    ]
    for _, h in res.houses.iterrows():
        if h["Prenotata"] == "Sì":
            per_night = h["Costo fisso €"] / h["Notti"] if h["Notti"] else 0
            boxes.append((f"🏠 {h['House']}", h["Costo fisso €"],
                          f"{h['Persone']} persone, {h['Notti']} notti: costo fisso, pari a "
                          f"{eur(per_night)} a notte per persona."))
    boxes.append(("🏨 Hotel", k["hotel_ottimizzato"],
                  f"{k['in_hotel']} persone, {k['notti_hotel']} notti a max "
                  f"{eur(used_params.hotel_cap_per_night)} a notte."))
    for col, (label, value, detail) in zip(st.columns(len(boxes)), boxes):
        with col.container(border=True):
            st.metric(label, eur(value))
            st.caption(detail)

    eur_cfg = st.column_config.NumberColumn(format="%.2f €")
    t1, t2 = st.tabs(["Chi va in House e chi in Hotel", "Dettaglio per dipendente"])
    with t1:
        d = res.detail
        cols = {"nome": "Nome", "citta": "Città", "notti": "Notti",
                "costo_hotel": "Hotel evitato €", "vincolo_txt": "Forzato"}
        groups = [h.name for h in used_params.houses if (d["alloggio"] == h.name).any()]
        groups += [g for g in (HOTEL_LABEL, HOME_LABEL) if (d["alloggio"] == g).any()]
        for g, col in zip(groups, st.columns(len(groups))):
            sub = d[d["alloggio"] == g].sort_values(["costo_hotel", "nome"],
                                                     ascending=[False, True])
            icon = "🏨" if g == HOTEL_LABEL else "🏡" if g == HOME_LABEL else "🏠"
            with col:
                st.markdown(f"**{icon} {g}** – {len(sub)} persone, "
                            f"{int(sub['notti'].sum())} notti")
                show = [c for c in cols if c != "vincolo_txt" or (sub["vincolo_txt"] != "").any()]
                st.dataframe(sub[show].rename(columns=cols), hide_index=True,
                             width="stretch", column_config={"Hotel evitato €": eur_cfg})
        st.caption("Ogni persona messa in House fa risparmiare il suo costo hotel "
                   "(notti × tariffa). Conviene quindi metterci chi ha più notti, purché il "
                   "risparmio superi il costo fisso; a parità di notti si procede in ordine "
                   "alfabetico.")
    with t2:
        v = res.detail_view
        st.dataframe(v, hide_index=True, width="stretch", column_config={
            **{c: eur_cfg for c in v.columns if c.endswith("€") or c.endswith("€/notte")},
            **{c: st.column_config.DateColumn(format="DD/MM/YYYY")
               for c in ("Data Prenotazione", "Check-in", "Check-out")}})
