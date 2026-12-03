"""Allocazione House/Hotel: ottimalità, ipotesi/vincoli, spareggio alfabetico, scala."""
import itertools
import random
import threading
import time
from datetime import date, timedelta

import pandas as pd
import pytest

from thm_calc.calc import compute_costs
from thm_calc.config import HOME_LABEL, HOTEL_LABEL, House, Params
from thm_calc.errors import CalcError
from thm_calc.io_excel import read_input
from thm_calc.optimizer import allocate

D0 = date(2026, 5, 10)


def costs_df(nights, vincoli=None, names=None, starts=None, lodged=None):
    """DataFrame minimo con le colonne usate dall'ottimizzatore (tariffa 130)."""
    n = len(nights)
    starts = starts or [0] * n
    ci = [D0 + timedelta(days=s) for s in starts]
    return pd.DataFrame({
        "nome": names or [f"P{i:02d}" for i in range(n)],
        "notti": nights,
        "costo_hotel": [130.0 * x if (lodged is None or lodged[i]) else 0.0
                        for i, x in enumerate(nights)],
        "check_in": ci,
        "check_out": [c + timedelta(days=x) for c, x in zip(ci, nights)],
        "vincolo": vincoli or [None] * n,
        "alloggiato": lodged or [True] * n,
    })


def saving_of(c, assignment, p):
    z = 0.0
    for h in p.houses:
        occ = [i for i, a in enumerate(assignment) if a == h.name]
        if occ or p.force_house_booking:
            z += sum(c["costo_hotel"][i] for i in occ) - h.fixed_cost
    return z


def feasible(c, combo, p):
    for h in p.houses:
        occ = [i for i, a in enumerate(combo) if a == h.name]
        booked = bool(occ) or p.force_house_booking
        if p.bed_sharing:
            for t in range(0, 20):
                day = D0 + timedelta(days=t)
                here = [i for i in occ if c["check_in"][i] <= day < c["check_out"][i]]
                if len(here) > h.capacity:
                    return False
        elif len(occ) > h.capacity:
            return False
        if p.fill_house and booked and len(occ) < h.capacity:
            return False
    for i, (v, a) in enumerate(zip(c["vincolo"], combo)):
        if not c["alloggiato"][i] and a != HOME_LABEL:
            return False
        if c["alloggiato"][i] and a == HOME_LABEL:
            return False
        if v == "HOTEL" and a != HOTEL_LABEL or v == "HOUSE" and a in (HOTEL_LABEL, HOME_LABEL):
            return False
    return True


def brute_force(c, p):
    labels = [HOTEL_LABEL, HOME_LABEL] + [h.name for h in p.houses]
    best = None
    for combo in itertools.product(labels, repeat=len(c)):
        if feasible(c, combo, p):
            z = saving_of(c, combo, p)
            best = z if best is None else max(best, z)
    return best


# ------------------------------------------------------------------ caso THM di default

def test_default_case(example_bytes, params):
    c = compute_costs(read_input(example_bytes).df, params)
    a = allocate(c, params)
    house = [n for n, x in zip(c["nome"], a.assignment) if x != HOTEL_LABEL]
    hotel = sorted(n for n, x in zip(c["nome"], a.assignment) if x == HOTEL_LABEL)
    assert len(house) == 10 and a.saving == pytest.approx(1050)
    for name in ["Luca Verdi", "Giulia Viola", "Matteo Marrone", "Federico Bronzo"]:
        assert name in house       # 4-5 notti
    # 2 notti in Hotel; tra le 3 notti restano fuori le ultime in ordine alfabetico
    assert hotel == ["Chiara Arancio", "Elena Neri", "Sara Bianchi", "Simona Marrone",
                     "Valentina Argento"]
    assert a.houses_booked == {"Complaion House": True} and a.optimal


# ------------------------------------------------------------------ ottimalità (forza bruta)

@pytest.mark.parametrize("seed", range(50))
def test_matches_brute_force(seed):
    rnd = random.Random(seed)
    n = rnd.randint(1, 6)
    nights = [rnd.randint(0, 5) for _ in range(n)]
    starts = [rnd.randint(0, 4) for _ in range(n)]
    lodged = [rnd.random() > 0.15 for _ in range(n)]
    houses = [House(f"H{k}", rnd.randint(0, 3), float(rnd.choice([0, 200, 500, 900, 1500])))
              for k in range(rnd.randint(1, 2))]
    vincoli = [rnd.choice([None, None, None, "HOTEL", "HOUSE"]) if lodged[i] else None
               for i in range(n)]
    p = Params(houses=houses, bed_sharing=rnd.random() < 0.5, fill_house=rnd.random() < 0.3,
               force_house_booking=rnd.random() < 0.2)
    c = costs_df(nights, vincoli, starts=starts, lodged=lodged)
    expected = brute_force(c, p)
    if expected is None:
        with pytest.raises(CalcError) as e:
            allocate(c, p)
        assert e.value.kind == "vincoli"
        return
    a = allocate(c, p)
    assert feasible(c, a.assignment, p)
    assert saving_of(c, a.assignment, p) == pytest.approx(expected)
    assert a.saving == pytest.approx(expected)


# ------------------------------------------------------------------ casi limite

def test_house_not_worth_it():
    a = allocate(costs_df([1, 1, 2]), Params())     # 520 € evitabili < 3.500
    assert a.assignment == [HOTEL_LABEL] * 3 and a.houses_booked["Complaion House"] is False


def test_break_even():
    a = allocate(costs_df([10, 10, 5, 2]), Params())  # 27 notti × 130 = 3.510 > 3.500
    assert HOTEL_LABEL not in a.assignment and a.saving == pytest.approx(10)
    assert allocate(costs_df([10, 10, 5]), Params()).houses_booked["Complaion House"] is False


def test_forced_booking_even_at_a_loss():
    a = allocate(costs_df([1, 1, 2]), Params(force_house_booking=True))
    assert a.houses_booked["Complaion House"] is True
    assert a.assignment.count("Complaion House") == 3
    assert a.saving == pytest.approx(520 - 3500)


def test_fill_house_infeasible_with_forced_booking():
    with pytest.raises(CalcError) as e:
        allocate(costs_df([3] * 5), Params(force_house_booking=True, fill_house=True))
    assert e.value.kind == "vincoli" and "riempita" in str(e.value)


def test_fill_house_without_forcing_falls_back_to_hotel():
    a = allocate(costs_df([5] * 8), Params(fill_house=True))   # 8 < 10 posti
    assert set(a.assignment) == {HOTEL_LABEL}


def test_bed_sharing_uses_freed_beds():
    # 2 letti; 4 persone in due turni che non si sovrappongono
    p = Params(houses=[House("H", 2, 1000.0)])
    c = costs_df([3, 3, 3, 3], starts=[0, 0, 3, 3])
    # senza riuso entrano solo 2 persone: 2 × 390 = 780 < 1.000, la House non conviene
    assert allocate(c, p).assignment.count("H") == 0
    p.bed_sharing = True
    a = allocate(c, p)
    assert a.assignment == ["H"] * 4 and a.saving == pytest.approx(4 * 390 - 1000)


def test_bed_sharing_overlap_still_limited():
    p = Params(houses=[House("H", 1, 0.0)], bed_sharing=True)
    c = costs_df([3, 3], starts=[0, 2])    # si sovrappongono la notte 2
    assert allocate(c, p).assignment.count("H") == 1


def test_residents_not_lodged():
    c = costs_df([5, 5], lodged=[False, True])
    a = allocate(c, Params(houses=[House("H", 5, 0.0)]))
    assert a.assignment == [HOME_LABEL, "H"]


def test_forced_constraints_respected():
    nights = [5, 5, 5, 1, 1] + [3] * 10
    vincoli = ["HOTEL", "HOTEL", None, "HOUSE", "Complaion House"] + [None] * 10
    a = allocate(costs_df(nights, vincoli), Params())
    assert a.assignment[0] == a.assignment[1] == HOTEL_LABEL
    assert a.assignment[3] == a.assignment[4] == "Complaion House"
    assert a.assignment.count("Complaion House") == 10


def test_contradictory_forced_specific_house():
    with pytest.raises(CalcError):
        allocate(costs_df([3], ["A"]), Params(houses=[House("A", 0, 0.0)]))


def test_no_houses():
    a = allocate(costs_df([3, 4]), Params(houses=[]))
    assert a.assignment == [HOTEL_LABEL] * 2 and a.houses_booked == {}


def test_zero_capacity_house():
    a = allocate(costs_df([9, 9]), Params(houses=[House("Vuota", 0, 0.0)]))
    assert a.assignment == [HOTEL_LABEL] * 2


def test_capacity_larger_than_people():
    a = allocate(costs_df([5] * 6), Params())   # 3.900 > 3.500
    assert a.assignment.count("Complaion House") == 6


def test_zero_night_people_do_not_take_beds():
    for share in (False, True):
        a = allocate(costs_df([0, 0, 9, 9, 9]), Params(bed_sharing=share))
        assert a.assignment[:2] == [HOTEL_LABEL] * 2
        assert a.assignment[2:] == ["Complaion House"] * 3


def test_single_person():
    assert allocate(costs_df([40]), Params()).assignment == ["Complaion House"]
    assert allocate(costs_df([2]), Params()).assignment == [HOTEL_LABEL]


def test_free_house_used_fully():
    a = allocate(costs_df([1, 3, 2]), Params(houses=[House("Gratis", 2, 0.0)]))
    assert a.assignment == [HOTEL_LABEL, "Gratis", "Gratis"]


def test_two_houses_picks_cheaper():
    p = Params(houses=[House("Cara", 5, 3000.0), House("Economica", 5, 1000.0)])
    a = allocate(costs_df([4] * 6), p)
    assert a.assignment.count("Economica") == 5 and a.assignment.count("Cara") == 0
    assert a.houses_booked == {"Cara": False, "Economica": True}


def test_tie_break_alphabetical():
    names = ["Zeta", "Alfa", "Mike", "bravo"]
    a = allocate(costs_df([3] * 4, names=names), Params(houses=[House("H", 2, 0.0)]))
    assert a.assignment == [HOTEL_LABEL, "H", HOTEL_LABEL, "H"]


def test_deterministic():
    c = costs_df([3] * 30)
    assert len({tuple(allocate(c, Params()).assignment) for _ in range(3)}) == 1


# ------------------------------------------------------------------ scala e thread

def test_large_instance_fast():
    rnd = random.Random(7)
    c = costs_df([rnd.randint(1, 6) for _ in range(1500)],
                 starts=[rnd.randint(0, 3) for _ in range(1500)])
    p = Params(houses=[House(f"H{k}", 10, 3500.0) for k in range(5)])
    for share in (False, True):
        p.bed_sharing = share
        t = time.perf_counter()
        a = allocate(c, p)
        assert time.perf_counter() - t < 60
        if not share:
            assert sum(1 for x in a.assignment if x != HOTEL_LABEL) == 50
            assert all(n == 6 for n, x in zip(c["notti"], a.assignment) if x != HOTEL_LABEL)


def test_repeated_solves_from_fresh_threads():
    """Streamlit esegue ogni rerun in un thread nuovo: il solutore non deve degradare."""
    c = costs_df([5, 4, 3, 3, 2] * 3)
    results = []
    t0 = time.perf_counter()
    for _ in range(40):
        th = threading.Thread(target=lambda: results.append(allocate(c, Params()).saving))
        th.start()
        th.join(timeout=30)
        assert not th.is_alive(), "solutore bloccato"
    assert len(results) == 40 and len(set(results)) == 1
    assert time.perf_counter() - t0 < 60
