"""Test dell'interfaccia Streamlit (streamlit.testing.AppTest)."""
from pathlib import Path

import pytest

st_testing = pytest.importorskip("streamlit.testing.v1")
AppTest = st_testing.AppTest

APP = str(Path(__file__).resolve().parents[1] / "app.py")


def fresh():
    at = AppTest.from_file(APP, default_timeout=120)
    at.run()
    assert not at.exception, at.exception
    return at


def texts(elements):
    return " ".join(str(e.value) for e in elements)


def metrics(at):
    return {m.label: m.value for m in at.metric}


def multiselect(at, label):
    return next(m for m in at.multiselect if m.label == label)


def calc(at):
    at.button(key="calcola").click().run()
    assert not at.exception, at.exception
    return at


def test_loads_with_example_and_shows_model():
    at = fresh()
    assert at.title[0].value.startswith("🧳 THM")
    assert any(r"\max" in str(l.value) for l in at.latex)
    assert not at.error
    assert any(b.label.endswith("CALCOLA") for b in at.button)
    labels = [s.label for s in at.selectbox] + [n.label for n in at.number_input]
    assert not any("Spareggio" in l or "Peso" in l or "Funzione obiettivo" in l for l in labels)
    assert {m.label for m in at.multiselect} == {"Sempre in Hotel",
                                                 "Sempre in Complaion House"}
    assert "p_i" in texts(at.markdown)
    assert at.number_input(key="defprice_0").value == 100.0


def test_default_price_note_and_effect():
    at = fresh()
    assert "non in tabella" not in texts(at.caption)  # nel file d'esempio tutte le città ci sono
    at.number_input(key="defprice_0").set_value(400.0).run()
    calc(at)
    assert metrics(at)["🚆 Trasporti"] == "1.925 €"   # nessuna città usa il default


def test_calculate_default():
    at = calc(fresh())
    assert not at.error
    m = metrics(at)
    assert m["Saving netto"] == "1.050 €"
    assert m["Alloggio"] == "5.190 €"
    assert m["Costo totale trasferta"] == "10.265 €"
    assert m["Persone in House"] == "10 su 15"
    assert "Tutti in Hotel: 6.240 €" in texts(at.caption)
    assert "Tutti in Hotel: 11.315 €" in texts(at.caption)
    assert m["🚆 Trasporti"] == "1.925 €" and m["🍽️ Pasti"] == "3.150 €"
    assert m["🏠 Complaion House"] == "3.500 €" and m["🏨 Hotel"] == "1.690 €"
    shown = texts(at.markdown) + texts(at.caption) + texts(at.info)
    assert "solutore" not in shown.lower()


def test_missing_file_message():
    at = fresh()
    at.toggle[0].set_value(False).run()
    assert "Nessun file caricato" in texts(at.info)
    calc(at)
    shown = texts(at.error) + " ".join(df.value.to_string() for df in at.dataframe)
    assert "File mancante" in shown
    assert not at.metric


def test_forced_person_changes_result():
    at = fresh()
    multiselect(at, "Sempre in Hotel").set_value(["Matteo Marrone"]).run()
    assert any("forzati in Hotel" in str(l.value) for l in at.latex) or \
        "forzate in Hotel" in texts(at.markdown)
    calc(at)
    assert metrics(at)["Saving netto"] == "790 €"   # 1.050 − (650 − 390)


def test_forced_conflict_is_blocked():
    at = fresh()
    multiselect(at, "Sempre in Hotel").set_value(["Luca Verdi"]).run()
    multiselect(at, "Sempre in Complaion House").set_value(["Luca Verdi"]).run()
    assert "forzato in più posti" in texts(at.error)
    calc(at)
    assert not at.metric and "forzato in più posti" in texts(at.error) + " ".join(
        df.value.to_string() for df in at.dataframe)


def test_residents_at_home():
    at = fresh()
    at.toggle(key="resid_0").set_value(False).run()
    calc(at)
    assert metrics(at)["Persone in House"] == "10 su 15"
    assert "4 in Hotel, 1 a casa" in texts(at.caption)


def test_hypothesis_toggles_change_formula():
    at = fresh()
    base = texts(at.markdown)
    at.toggle(key="share_0").set_value(True).run()
    assert "ogni notte" in texts(at.markdown) and "ogni notte" not in base
    at.toggle(key="fill_0").set_value(True).run()
    assert "va riempita" in texts(at.markdown)


def test_infeasible_hypotheses_message():
    at = fresh()
    multiselect(at, "Sempre in Hotel").set_value(
        ["Marco Rossi", "Sara Bianchi", "Luca Verdi", "Elena Neri", "Paolo Gialli",
         "Giulia Viola"]).run()
    at.toggle(key="force_0").set_value(True).run()
    at.toggle(key="fill_0").set_value(True).run()
    calc(at)
    assert "Ipotesi incompatibili" in texts(at.error) and not at.metric


def test_stale_results_warning():
    at = calc(fresh())
    at.number_input(key="meal_0").set_value(60.0).run()
    assert "modificati dopo l'ultimo calcolo" in texts(at.warning)
    calc(at)
    assert "modificati" not in texts(at.warning)
    assert metrics(at)["🍽️ Pasti"] == "3.780 €"


def test_parameter_change_updates_result():
    at = fresh()
    at.number_input(key="cap_0").set_value(100.0).run()   # 35 notti × 100 = 3.500: pareggio
    calc(at)
    assert metrics(at)["Saving netto"] == "0 €"


def test_reset_restores_defaults():
    at = fresh()
    at.number_input(key="meal_0").set_value(80.0).run()
    next(b for b in at.button if "Ripristina" in b.label).click().run()
    assert at.number_input(key="meal_1").value == 50.0
