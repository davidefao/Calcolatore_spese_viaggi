"""Flusso completo, prospetto riepilogativo, Excel di output, parametri, modello."""
import io
from datetime import date, timedelta
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

from conftest import ROOT, make_xlsx, person
from thm_calc import CalcError, House, Params, run
from thm_calc.config import validate_params
from thm_calc.model import describe, fmt_num

EXAMPLE_20 = ROOT / "examples" / "Viaggi_20.xlsx"


def test_default_run_summary(example_bytes):
    out = run(example_bytes, Params())
    k = out.result.kpi
    assert (k["persone"], k["in_house"], k["in_hotel"], k["a_casa"]) == (15, 10, 5, 0)
    assert (k["trasporti"], k["pasti"]) == (1925, 3150)
    assert k["alloggio_base"] == 6240 and k["alloggio_ottimizzato"] == 3500 + 1690
    assert k["totale_base"] == pytest.approx(11315)
    assert k["totale_ottimizzato"] == pytest.approx(10265)
    assert k["saving"] == pytest.approx(1050)
    assert k["saving_pct"] == pytest.approx(1050 / 11315)
    assert k["saving_pct_alloggio"] == pytest.approx(1050 / 6240)


def test_only_lodging_and_total_are_compared(example_bytes):
    res = run(example_bytes, Params()).result
    assert list(res.comparison["Voce"]) == ["Alloggio", "Totale trasferta"]
    assert list(res.comparison["Saving €"]) == [1050, 1050]
    items = res.cost_items.set_index("Voce")["Importo €"]
    assert list(items.index) == ["Trasporti", "Pasti (diaria)", "Alloggio – Complaion House",
                                 "Alloggio – Hotel", "TOTALE"]
    assert items.iloc[:-1].sum() == pytest.approx(items["TOTALE"]) == pytest.approx(10265)
    assert "Saving €" not in res.cost_items.columns


def test_detail_totals_consistent(example_bytes):
    d = run(example_bytes, Params()).result.detail
    assert d["totale_opt"].sum() == pytest.approx(10265)
    quota = d.loc[d["alloggio"] != "Hotel", "costo_alloggio_opt"]
    assert quota.sum() == pytest.approx(3500) and (quota == 350).all()


def test_excel_output_structure(example_bytes):
    out = run(example_bytes, Params())
    wb = openpyxl.load_workbook(io.BytesIO(out.excel))
    assert wb.sheetnames == ["Riepilogo", "Dettaglio dipendenti", "Allocazione", "Parametri",
                             "Modello"]
    ws = wb["Riepilogo"]
    assert ws["A3"].value.startswith("Confronto")
    assert [ws.cell(row=r, column=1).value for r in (5, 6)] == ["Alloggio", "Totale trasferta"]
    assert ws.cell(row=6, column=4).value == pytest.approx(1050)
    texts = [ws.cell(row=r, column=1).value for r in range(1, 20)]
    assert "Voci di costo della soluzione ottimizzata" in texts
    all_text = " ".join(str(c.value) for row in ws.iter_rows() for c in row if c.value)
    assert "solutore" not in all_text.lower()
    df = pd.read_excel(io.BytesIO(out.excel), sheet_name="Dettaglio dipendenti")
    assert len(df) == 16 and (df["Alloggio assegnato"].iloc[:15] == "Hotel").sum() == 5
    wsd = wb["Dettaglio dipendenti"]
    assert wsd.cell(row=17, column=1).value == "TOTALE"
    assert any(str(c.value).startswith("=SUM(") for c in wsd[17] if c.value)
    model = " ".join(str(c.value) for c in wb["Modello"]["A"])
    assert "ordine alfabetico" in model


def test_warnings_sheet_when_warnings(params):
    out = run(make_xlsx([person("A"), person("A")]), params)
    assert "Avvisi input" in openpyxl.load_workbook(io.BytesIO(out.excel)).sheetnames


def test_run_raises_on_data_errors(params):
    with pytest.raises(CalcError) as e:
        run(make_xlsx([person(city="Atlantide"), person("B", ci=date(2026, 6, 1),
                                                       co=date(2026, 5, 1))]), params)
    assert e.value.kind == "dati"
    msgs = " ".join(i.message for i in e.value.issues)
    assert "precedente al check-in" in msgs and "Atlantide" not in msgs


def test_unknown_city_runs_with_default(params):
    out = run(make_xlsx([person(city="Atlantide")]), params)
    d = out.result.detail
    assert d.loc[0, "trasporto_base"] == 100 and d.loc[0, "fonte_prezzo"] == "Prezzo di default"
    prm = pd.read_excel(io.BytesIO(out.excel), sheet_name="Parametri")
    assert (prm["Parametro"].str.contains("default")).any()


def test_run_missing_file(params):
    with pytest.raises(CalcError) as e:
        run(None, params)
    assert e.value.kind == "file"


@pytest.mark.parametrize("change,fragment", [
    (dict(meal_per_day=-1), "negativo"),
    (dict(hotel_cap_per_night=float("nan")), "mancante"),
    (dict(event_city=" "), "città dell'evento"),
    (dict(houses=[House("", 10, 3500.0)]), "nome è obbligatorio"),
    (dict(houses=[House("A", 10, 1.0), House("a", 5, 1.0)]), "duplicato"),
    (dict(houses=[House("A", -1, 1.0)]), "posti letto non validi"),
    (dict(houses=[House("A", 2.5, 1.0)]), "intero"),
    (dict(houses=[House("A", 2, None)]), "costo fisso non valido"),
    (dict(houses=[House("Hotel", 2, 1.0)]), "non può chiamarsi"),
    (dict(city_prices={"Roma": -3.0}), "prezzo non valido"),
    (dict(city_prices={"": 3.0}), "senza città"),
    (dict(default_transport_price=-1), "negativo"),
    (dict(default_transport_price=float("nan")), "mancante"),
])
def test_param_validation(change, fragment, example_bytes):
    p = Params(**change)
    assert any(fragment in m for m in validate_params(p)), validate_params(p)
    with pytest.raises(CalcError) as e:
        run(example_bytes, p)
    assert e.value.kind == "parametri" and not e.value.show_template


def test_default_params_valid():
    assert validate_params(Params()) == []


def test_forced_people(example_bytes, params):
    forced = [None] * 15
    forced[8] = "Hotel"    # Matteo Marrone (5 notti) sempre in Hotel
    forced[3] = "Complaion House"    # Elena Neri (2 notti) sempre in House
    out = run(example_bytes, params, constraints=forced)
    a = out.result.detail.set_index("nome")["alloggio"]
    assert a["Matteo Marrone"] == "Hotel" and a["Elena Neri"] == "Complaion House"
    # Matteo (650) sostituito da una 3 notti (390), una 3 notti (390) da Elena (260)
    assert out.result.kpi["saving"] == pytest.approx(1050 - 260 - 130)
    with pytest.raises(CalcError, match="non allineati"):
        run(example_bytes, params, constraints=[None] * 3)


def test_residents_at_home(example_bytes):
    out = run(example_bytes, Params(residents_lodged=False))
    k = out.result.kpi
    assert (k["a_casa"], k["in_house"], k["in_hotel"]) == (1, 10, 4)
    assert k["alloggio_base"] == 6240 - 390
    d = out.result.detail.set_index("nome")
    assert d.loc["Francesca Rosa", "alloggio"] == "A casa (residente)"
    assert d.loc["Francesca Rosa", "costo_pasti"] == 200


def test_negative_saving_reported(example_bytes):
    out = run(example_bytes, Params(houses=[House("Lusso", 10, 20000.0)],
                                    force_house_booking=True))
    assert out.result.kpi["saving"] < 0
    assert any("costa più" in n for n in out.result.notes)


def test_house_not_booked_note():
    out = run(make_xlsx([person()]), Params())
    assert out.result.kpi["in_house"] == 0 and out.result.kpi["saving"] == 0
    assert any("non viene prenotata" in n for n in out.result.notes)
    assert "Alloggio – Complaion House" not in list(out.result.cost_items["Voce"])


def test_twenty_people():
    out = run(EXAMPLE_20, Params())
    k = out.result.kpi
    assert (k["persone"], k["in_house"], k["in_hotel"]) == (20, 10, 10)
    assert k["notti_house"] == 39 and k["saving"] == pytest.approx(39 * 130 - 3500)
    two = Params(houses=[House("A", 10, 3500.0), House("B", 10, 3500.0)])
    assert run(EXAMPLE_20, two).result.kpi["in_house"] == 20


def test_multi_house_end_to_end():
    rows = [person(f"P{i}", "Roma", booking=date(2026, 3, 1) + timedelta(days=i),
                   co=date(2026, 5, 13 + i % 6)) for i in range(60)]
    p = Params(houses=[House("H1", 10, 3500.0), House("H2", 20, 5000.0)])
    out = run(make_xlsx(rows), p)
    h = out.result.houses.set_index("House")
    assert (h["Persone"] <= h["Posti letto"]).all() and out.result.kpi["saving"] >= 0


def test_model_description_reflects_hypotheses():
    md = describe(Params(), 15)
    assert r"\max" in md.objective_symbolic and "3{.}500" in md.objective_instance
    assert r"\sum_{i=1}^{15} 130\, n_i" in md.objective_instance
    assert any(tex == "p_i" and "massimale" in txt for tex, txt in md.definitions)
    texts = " ".join(t for _, t in md.constraints)
    assert "un letto per persona per tutto il soggiorno" in texts
    assert "ordine alfabetico" in texts
    md2 = describe(Params(fill_house=True, force_house_booking=True, bed_sharing=True,
                          houses=[House("A", 5, 1000.0), House("B", 3, 500.0)]),
                   8, 2, 1, has_tariffs=True, n_home=1)
    texts = " ".join(t for _, t in md2.constraints)
    for frag in ("riempita", "obbligatoria", "notte", "2 persone forzate in Hotel",
                 "1 persone forzate in House", "residenti"):
        assert frag in texts
    assert r"c_i\," in md2.objective_instance


def test_fmt_num():
    assert fmt_num(3500) == "3.500" and fmt_num(1234.5) == "1.234,50" and fmt_num(0) == "0"


def test_scalability_end_to_end():
    rows = [person(f"P{i}", ["Roma", "Napoli", "Bari", "Milano", "Torino"][i % 5],
                   booking=date(2026, 4, 1) + timedelta(days=i % 39),
                   ci=date(2026, 5, 10 + i % 3), co=date(2026, 5, 14 + i % 4))
            for i in range(1000)]
    p = Params(houses=[House(f"House {k}", 10, 3500.0) for k in range(10)])
    out = run(make_xlsx(rows), p)
    assert out.result.kpi["persone"] == 1000 and out.result.kpi["in_house"] == 100
