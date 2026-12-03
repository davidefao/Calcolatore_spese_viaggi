"""Lettura e validazione dell'Excel di input: tutti i casi di input errato."""
import zipfile
from datetime import date, datetime

import pytest

from conftest import EXAMPLE, HEADERS, make_xlsx, person
from thm_calc.errors import CalcError
from thm_calc.io_excel import (build_template, list_sheets, match_field, parse_amount,
                               parse_constraint, parse_date, read_input)


def errors_of(data):
    return [i.message for i in data.errors]


# ------------------------------------------------------------------ file mancante / illeggibile

def test_file_missing_none():
    with pytest.raises(CalcError) as e:
        read_input(None)
    assert e.value.kind == "file" and "File mancante" in e.value.issues[0].message
    assert e.value.show_template


def test_file_missing_path(tmp_path):
    with pytest.raises(CalcError) as e:
        read_input(tmp_path / "non_esiste.xlsx")
    assert e.value.kind == "file" and "non esiste" in str(e.value)


def test_empty_bytes():
    with pytest.raises(CalcError, match="vuoto"):
        read_input(b"")


def test_csv_instead_of_xlsx():
    with pytest.raises(CalcError, match="non è un Excel .xlsx valido"):
        read_input(b"Nome;Citta\nMario;Roma\n")


def test_old_xls_or_password_protected():
    with pytest.raises(CalcError, match=r"\.xls"):
        read_input(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 100)


def test_corrupted_zip():
    with pytest.raises(CalcError, match="danneggiato"):
        read_input(b"PK\x03\x04garbage-garbage-garbage")


def test_zip_that_is_not_excel(tmp_path):
    p = tmp_path / "x.zip"
    with zipfile.ZipFile(p, "w") as z:
        z.writestr("hello.txt", "ciao")
    with pytest.raises(CalcError, match="danneggiato"):
        read_input(p.read_bytes())


def test_file_like_object(example_bytes):
    import io
    data = read_input(io.BytesIO(example_bytes))
    assert len(data.df) == 15


# ------------------------------------------------------------------ struttura / template

def test_example_file_reads_clean():
    data = read_input(EXAMPLE)
    assert len(data.df) == 15 and data.errors == [] and data.warnings == []
    assert data.df.loc[0, "nome"] == "Marco Rossi"
    assert data.df.loc[0, "check_in"] == date(2026, 5, 12)
    assert data.df.loc[0, "riga_excel"] == 2


def test_empty_sheet():
    with pytest.raises(CalcError) as e:
        read_input(make_xlsx([], headers=None))
    assert e.value.kind == "template" and "vuoto" in str(e.value)


def test_header_only():
    with pytest.raises(CalcError) as e:
        read_input(make_xlsx([]))
    assert e.value.kind == "dati" and "Nessun dipendente" in str(e.value)


def test_missing_required_columns_listed():
    with pytest.raises(CalcError) as e:
        read_input(make_xlsx([["Mario", "Roma", date(2026, 5, 1)]],
                             headers=["Nome", "Città", "Data Check-in"]))
    msg = str(e.value)
    assert e.value.kind == "template"
    assert "Data Prenotazione" in msg and "Data Check-out" in msg
    assert "Intestazioni trovate" in msg


def test_completely_wrong_headers():
    with pytest.raises(CalcError) as e:
        read_input(make_xlsx([[1, 2, 3]], headers=["A", "B", "C"]))
    assert e.value.kind == "template"


def test_header_not_on_first_row():
    data = read_input(make_xlsx([person()], title_rows=[["THM Milano 2026"], []]))
    assert len(data.df) == 1 and data.header_row == 3
    assert data.df.loc[0, "riga_excel"] == 4


def test_header_variants_and_column_order():
    headers = ["check out", "CITTA", "Nominativo", "Data di booking", "Check In"]
    row = [date(2026, 5, 15), "Roma", "Mario", date(2026, 4, 1), date(2026, 5, 12)]
    data = read_input(make_xlsx([row], headers=headers))
    r = data.df.iloc[0]
    assert (r["nome"], r["citta"]) == ("Mario", "Roma")
    assert r["check_in"] == date(2026, 5, 12) and r["check_out"] == date(2026, 5, 15)


def test_unknown_columns_warned():
    data = read_input(make_xlsx([person() + ["x"]], headers=HEADERS + ["Note"]))
    assert not data.errors
    assert any("ignorate" in w.message and "Note" in w.message for w in data.warnings)


def test_duplicate_column_warned():
    data = read_input(make_xlsx([person() + ["Napoli"]], headers=HEADERS + ["Città"]))
    assert data.df.loc[0, "citta"] == "Roma"
    assert any("duplicata" in w.message for w in data.warnings)


def test_blank_rows_skipped():
    rows = [person("A"), [None] * 5, ["", " ", None, None, None], person("B")]
    data = read_input(make_xlsx(rows))
    assert list(data.df["nome"]) == ["A", "B"]


def test_sheet_selection(example_bytes):
    content = make_xlsx([person("Altro")], extra_sheets={"Secondo": [HEADERS, person("Zeta")]})
    assert list_sheets(content) == ["Viaggi", "Secondo"]
    assert read_input(content, "Secondo").df.loc[0, "nome"] == "Zeta"
    with pytest.raises(CalcError, match="non trovato"):
        read_input(content, "Inesistente")


def test_template_is_valid_input():
    data = read_input(build_template())
    assert len(data.df) == 2 and data.errors == [] and data.warnings == []
    assert data.df["vincolo"].isna().all()
    assert data.df.loc[1, "costo_trasporto"] == 150 and data.df.loc[1, "costo_hotel_notte"] == 120


def test_old_constraint_column_is_ignored():
    data = read_input(make_xlsx([person() + ["Hotel"]], headers=HEADERS + ["Vincolo Alloggio"]))
    assert data.df.loc[0, "vincolo"] is None
    assert any("ignorate" in w.message for w in data.warnings)


# ------------------------------------------------------------------ valori di riga

def test_invalid_date_text():
    data = read_input(make_xlsx([["Mario", "Roma", "ieri", date(2026, 5, 12),
                                  date(2026, 5, 15)]]))
    assert any("non valida" in m for m in errors_of(data))
    assert data.errors[0].row == 2 and data.errors[0].column == "Data Prenotazione"


def test_missing_date():
    data = read_input(make_xlsx([["Mario", "Roma", date(2026, 4, 1), None, date(2026, 5, 15)]]))
    assert any("mancante" in m for m in errors_of(data))


def test_text_dates_and_serials_parsed():
    rows = [["A", "Roma", "01/04/2026", "2026-05-12", 46157]]  # 46157 = 15/05/2026
    data = read_input(make_xlsx(rows))
    assert not data.errors
    r = data.df.iloc[0]
    assert r["data_prenotazione"] == date(2026, 4, 1)
    assert r["check_in"] == date(2026, 5, 12)
    assert r["check_out"] == date(2026, 5, 15)


def test_checkout_before_checkin():
    data = read_input(make_xlsx([person(ci=date(2026, 5, 15), co=date(2026, 5, 12))]))
    assert any("precedente al check-in" in m for m in errors_of(data))


def test_same_day_is_warning_not_error():
    data = read_input(make_xlsx([person(ci=date(2026, 5, 12), co=date(2026, 5, 12))]))
    assert not data.errors and any("0 notti" in w.message for w in data.warnings)


def test_booking_after_checkin():
    data = read_input(make_xlsx([person(booking=date(2026, 6, 1))]))
    assert any("successiva al check-in" in m for m in errors_of(data))


def test_booking_same_day_as_checkin_ok():
    data = read_input(make_xlsx([person(booking=date(2026, 5, 12))]))
    assert not data.errors


def test_long_stay_and_odd_year_warnings():
    data = read_input(make_xlsx([person(booking=date(1990, 1, 1), ci=date(2026, 1, 1),
                                        co=date(2026, 6, 1))]))
    msgs = [w.message for w in data.warnings]
    assert any("molto lunga" in m for m in msgs) and any("Anno insolito" in m for m in msgs)


def test_missing_name_and_city():
    data = read_input(make_xlsx([[None, "", date(2026, 4, 1), date(2026, 5, 12),
                                  date(2026, 5, 15)]]))
    msgs = errors_of(data)
    assert any("Nome mancante" in m for m in msgs) and any("Città mancante" in m for m in msgs)


def test_all_errors_collected_not_just_first():
    rows = [["A", "Roma", "boh", date(2026, 5, 12), date(2026, 5, 15)],
            ["B", "", date(2026, 4, 1), date(2026, 5, 12), date(2026, 5, 15)],
            ["C", "Roma", date(2026, 4, 1), date(2026, 5, 15), date(2026, 5, 12)]]
    data = read_input(make_xlsx(rows))
    assert {i.row for i in data.errors} == {2, 3, 4}


def test_amount_columns():
    headers = HEADERS + ["Costo Trasporto", "Costo Hotel/notte"]
    rows = [person("A") + ["€ 1.234,50", "99,9"],
            person("B") + [-5, None],
            person("C") + ["gratis", "abc"]]
    data = read_input(make_xlsx(rows, headers=headers))
    assert data.df.loc[0, "costo_trasporto"] == 1234.5
    assert data.df.loc[0, "costo_hotel_notte"] == pytest.approx(99.9)
    msgs = errors_of(data)
    assert any("negativo" in m for m in msgs)
    assert sum("non numerico" in m for m in msgs) == 2


def test_duplicate_names_warning():
    data = read_input(make_xlsx([person("Mario Rossi"), person("mario  rossi")]))
    assert not data.errors and any("ripetuto" in w.message for w in data.warnings)


# ------------------------------------------------------------------ helper unitari

@pytest.mark.parametrize("raw,expected", [
    (datetime(2026, 5, 12, 10, 30), date(2026, 5, 12)),
    (date(2026, 5, 12), date(2026, 5, 12)),
    ("12/05/2026", date(2026, 5, 12)),
    ("12-05-2026", date(2026, 5, 12)),
    ("12.05.2026", date(2026, 5, 12)),
    ("2026-05-12", date(2026, 5, 12)),
    ("12/05/26", date(2026, 5, 12)),
    (46154, date(2026, 5, 12)),
])
def test_parse_date_ok(raw, expected):
    assert parse_date(raw) == (expected, None)


@pytest.mark.parametrize("raw", [None, "", "31/02/2026", "domani", -3, True, float("nan")])
def test_parse_date_ko(raw):
    d, err = parse_date(raw)
    assert d is None and err


@pytest.mark.parametrize("raw,expected", [
    (120, 120.0), ("120", 120.0), ("120,5", 120.5), ("1,234.50", 1234.5), ("€ 80", 80.0),
    (None, None), ("", None), (0, 0.0),
])
def test_parse_amount(raw, expected):
    assert parse_amount(raw) == (expected, None)


@pytest.mark.parametrize("raw,expected", [
    (None, None), ("", None), ("  ", None), ("House", "HOUSE"), ("casa", "HOUSE"),
    ("HOTEL", "HOTEL"), ("Albergo", "HOTEL"), ("Villa Due", "Villa Due"),
])
def test_parse_constraint(raw, expected):
    assert parse_constraint(raw) == expected


@pytest.mark.parametrize("header,field", [
    ("Nome", "nome"), ("Città", "citta"), ("Citta", "citta"), ("Data Prenotazione",
                                                              "data_prenotazione"),
    ("Data Check-in", "check_in"), ("CHECKIN", "check_in"), ("Data Check-out", "check_out"),
    ("Costo Trasporto (opzionale)", "costo_trasporto"), ("Costo Hotel/notte", "costo_hotel_notte"),
    ("Vincolo Alloggio", None), ("Note", None), (None, None), ("", None),
])
def test_match_field(header, field):
    assert match_field(header) == field
