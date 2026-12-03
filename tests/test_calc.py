"""Notti, diaria, penale trasporti, costo hotel."""
from datetime import date, timedelta

import pandas as pd
import pytest

from conftest import HEADERS, make_xlsx, person
from thm_calc.calc import check_against_params, compute_costs
from thm_calc.config import House, Params
from thm_calc.io_excel import read_input
from thm_calc.pipeline import apply_constraints


def costs_for(rows, p=None, headers=HEADERS):
    p = p or Params()
    data = read_input(make_xlsx(rows, headers=headers))
    assert not data.errors, data.errors
    assert not check_against_params(data.df, p)
    return compute_costs(data.df, p)


def test_example_values(example_bytes, params):
    c = compute_costs(read_input(example_bytes).df, params)
    marco = c.iloc[0]   # Roma, prenotato 32 gg prima, 12->15 maggio
    assert (marco["notti"], marco["giorni_diaria"], marco["costo_pasti"]) == (3, 4, 200)
    assert not marco["penale"] and marco["trasporto_effettivo"] == 120
    sara = c.iloc[1]    # Napoli, 11 giorni prima -> penale 30%
    assert sara["penale"] and sara["trasporto_effettivo"] == pytest.approx(182.0)
    assert c["notti"].sum() == 48 and c["giorni_diaria"].sum() == 63
    assert c["costo_pasti"].sum() == 3150
    assert int(c["penale"].sum()) == 7


@pytest.mark.parametrize("days_before,penalty", [(0, True), (1, True), (13, True),
                                                 (14, False), (15, False), (200, False)])
def test_penalty_boundary(days_before, penalty):
    ci = date(2026, 5, 12)
    c = costs_for([person(booking=ci - timedelta(days=days_before), ci=ci)])
    assert bool(c.loc[0, "penale"]) is penalty
    assert c.loc[0, "trasporto_effettivo"] == pytest.approx(120 * (1.3 if penalty else 1))
    assert c.loc[0, "giorni_anticipo"] == days_before


def test_penalty_parameters_editable():
    p = Params(penalty_pct=50, penalty_threshold_days=30)
    c = costs_for([person(booking=date(2026, 4, 20))], p)  # 22 giorni < 30
    assert c.loc[0, "trasporto_effettivo"] == 180
    p0 = Params(penalty_threshold_days=0)
    assert not costs_for([person(booking=date(2026, 5, 12))], p0).loc[0, "penale"]


def test_zero_nights():
    c = costs_for([person(ci=date(2026, 5, 12), co=date(2026, 5, 12))])
    assert (c.loc[0, "notti"], c.loc[0, "giorni_diaria"], c.loc[0, "costo_hotel"]) == (0, 1, 0)
    assert c.loc[0, "costo_pasti"] == 50


def test_event_city_resident_zero_transport_but_lodged():
    c = costs_for([person(city="milano", booking=date(2026, 5, 10))])
    assert c.loc[0, "trasporto_effettivo"] == 0 and c.loc[0, "fonte_prezzo"] == "Città evento"
    assert c.loc[0, "costo_hotel"] == 390


def test_event_city_parameter_changes_resident():
    p = Params(event_city="Roma")
    c = costs_for([person(city="Roma"), person("B", city="Milano")], p)
    assert list(c["trasporto_base"]) == [0, 0]  # Milano a 0 anche da tabella


def test_city_lookup_is_case_and_accent_insensitive():
    p = Params(city_prices={"Forlì": 90.0})
    c = costs_for([person(city="  FORLI ")], p)
    assert c.loc[0, "trasporto_base"] == 90


def test_excel_transport_overrides_table_and_event_city():
    headers = HEADERS + ["Costo Trasporto"]
    rows = [person("A", "Roma") + [200], person("B", "Milano") + [15], person("C", "Roma") + [None]]
    c = costs_for(rows, headers=headers)
    assert list(c["trasporto_base"]) == [200, 15, 120]
    assert list(c["fonte_prezzo"]) == ["Excel", "Excel", "Tabella città"]


def test_unknown_city_uses_default_price_never_error():
    data = read_input(make_xlsx([person(city="Cagliari"), person("B", city="Cagliari")]))
    assert check_against_params(data.df, Params()) == []
    c = compute_costs(data.df, Params())
    assert list(c["trasporto_base"]) == [100, 100]
    assert set(c["fonte_prezzo"]) == {"Prezzo di default"}
    c2 = compute_costs(data.df, Params(default_transport_price=250))
    assert list(c2["trasporto_base"]) == [250, 250]


def test_default_price_has_lowest_priority():
    headers = HEADERS + ["Costo Trasporto"]
    rows = [person("A", "Cagliari") + [99], person("B", "Roma") + [None],
            person("C", "Milano") + [None], person("D", "Cagliari") + [None]]
    c = costs_for(rows, Params(default_transport_price=500), headers=headers)
    assert list(c["trasporto_base"]) == [99, 120, 0, 500]
    assert list(c["fonte_prezzo"]) == ["Excel", "Tabella città", "Città evento",
                                       "Prezzo di default"]


def test_default_price_gets_penalty():
    c = costs_for([person(city="Cagliari", booking=date(2026, 5, 10))])
    assert c.loc[0, "trasporto_effettivo"] == 130


def test_hotel_tariff_capped():
    headers = HEADERS + ["Costo Hotel/notte"]
    rows = [person("A") + [100], person("B") + [180], person("C") + [None], person("D") + [130]]
    c = costs_for(rows, headers=headers)
    assert list(c["hotel_notte_rimborsabile"]) == [100, 130, 130, 130]
    assert list(c["costo_hotel"]) == [300, 390, 390, 390]


def with_constraints(rows, constraints, p):
    data = read_input(make_xlsx(rows))
    apply_constraints(data, constraints)
    return [i.message for i in check_against_params(data.df, p)]


def test_constraint_checks():
    p = Params(houses=[House("Villa", 1, 100.0)])
    assert "non è tra le House" in with_constraints([person("A")], ["Castello"], p)[0]
    msgs = with_constraints([person("A"), person("B")], ["Villa", "villa"], p)
    assert any("forzate in 'Villa'" in m for m in msgs)
    msgs = with_constraints([person("A"), person("B")], ["House", "House"], p)
    assert any("posti letto totali sono 1" in m for m in msgs)
    assert any("nessuna House" in m for m in with_constraints([person("A")], ["House"],
                                                              Params(houses=[])))
    # con letti riutilizzabili il conteggio dipende dalle notti: lo verifica l'ottimizzatore
    p.bed_sharing = True
    assert with_constraints([person("A"), person("B")], ["House", "House"], p) == []


def test_forced_resident_not_lodged_is_error():
    p = Params(residents_lodged=False)
    msgs = with_constraints([person("A", "Milano")], ["House"], p)
    assert any("non viene alloggiato" in m for m in msgs)
    assert with_constraints([person("A", "Milano")], ["House"], Params()) == []


def test_residents_not_lodged_have_no_lodging_cost():
    c = costs_for([person("A", "Milano"), person("B", "Roma")], Params(residents_lodged=False))
    assert list(c["alloggiato"]) == [False, True]
    assert list(c["costo_hotel"]) == [0, 390] and list(c["costo_pasti"]) == [200, 200]


def test_scales_to_many_people():
    rows = [person(f"P{i}", ["Roma", "Bari", "Milano"][i % 3],
                   booking=date(2026, 4, 1) + timedelta(days=i % 40),
                   ci=date(2026, 5, 12), co=date(2026, 5, 13 + i % 5)) for i in range(2000)]
    c = costs_for(rows)
    assert len(c) == 2000 and isinstance(c, pd.DataFrame)
    assert (c["giorni_diaria"] == c["notti"] + 1).all()
