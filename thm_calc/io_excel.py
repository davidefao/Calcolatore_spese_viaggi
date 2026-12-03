"""Lettura e validazione dell'Excel di input + generazione del template."""
from __future__ import annotations

import io
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import BinaryIO, Union

import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils.exceptions import InvalidFileException

from .config import norm_text
from .errors import ERROR, WARNING, CalcError, Issue

FileLike = Union[bytes, bytearray, str, Path, BinaryIO]

# campo interno -> (intestazione nel template, obbligatorio)
FIELDS: dict[str, tuple[str, bool]] = {
    "nome": ("Nome", True),
    "citta": ("Città", True),
    "data_prenotazione": ("Data Prenotazione", True),
    "check_in": ("Data Check-in", True),
    "check_out": ("Data Check-out", True),
    "costo_trasporto": ("Costo Trasporto", False),
    "costo_hotel_notte": ("Costo Hotel/notte", False),
}
REQUIRED = [k for k, (_, req) in FIELDS.items() if req]
DATE_FIELDS = ["data_prenotazione", "check_in", "check_out"]

TEMPLATE_SPEC = [
    ("Nome", "Sì", "Testo", "Nome e cognome del dipendente", "Marco Rossi"),
    ("Città", "Sì", "Testo", "Città di partenza: il prezzo viene dalla tabella per città, "
     "se manca vale il prezzo di default", "Roma"),
    ("Data Prenotazione", "Sì", "Data", "Data in cui è stato prenotato il trasporto", "10/04/2026"),
    ("Data Check-in", "Sì", "Data", "Primo giorno di permanenza", "12/05/2026"),
    ("Data Check-out", "Sì", "Data", "Ultimo giorno (≥ check-in)", "15/05/2026"),
    ("Costo Trasporto", "No", "Numero €", "Prezzo base del trasporto (prima della penale). "
     "Se vuoto si usa la tabella prezzi per città", "120"),
    ("Costo Hotel/notte", "No", "Numero €", "Tariffa hotel a notte della persona (p_i); si "
     "rimborsa fino al massimale. Se vuoto = massimale", "125"),
]

DATE_FORMATS = ["%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%Y-%m-%d", "%d/%m/%y", "%d-%m-%y",
                "%Y/%m/%d", "%d/%m/%Y %H:%M", "%d/%m/%Y %H:%M:%S", "%Y-%m-%d %H:%M:%S",
                "%Y-%m-%dT%H:%M:%S"]

HOUSE_TOKENS = {"house", "casa", "h"}
HOTEL_TOKENS = {"hotel", "albergo"}


@dataclass
class InputData:
    df: pd.DataFrame
    issues: list[Issue] = field(default_factory=list)
    sheet: str = ""
    header_row: int = 1

    @property
    def errors(self) -> list[Issue]:
        return [i for i in self.issues if i.is_error]

    @property
    def warnings(self) -> list[Issue]:
        return [i for i in self.issues if not i.is_error]


# --------------------------------------------------------------------------- helpers

def _to_bytes(file: FileLike | None) -> bytes:
    if file is None:
        raise CalcError("file", [Issue(ERROR, "File mancante: carica un file Excel (.xlsx) "
                                              "con il formato del template.")])
    if isinstance(file, (bytes, bytearray)):
        data = bytes(file)
    elif isinstance(file, (str, Path)):
        p = Path(file)
        if not p.exists():
            raise CalcError("file", [Issue(ERROR, f"File mancante: '{p}' non esiste.")])
        data = p.read_bytes()
    else:
        if hasattr(file, "seek"):
            file.seek(0)
        data = file.read()
    if not data:
        raise CalcError("file", [Issue(ERROR, "Il file caricato è vuoto (0 byte).")])
    return data


def _open_workbook(data: bytes) -> openpyxl.Workbook:
    if data[:4] == b"\xd0\xcf\x11\xe0":
        raise CalcError("file", [Issue(ERROR, "Formato non supportato: il file è un Excel "
                                              "97-2003 (.xls) oppure è protetto da password. "
                                              "Salvalo come .xlsx senza password.")])
    if data[:2] != b"PK":
        raise CalcError("file", [Issue(ERROR, "Il file non è un Excel .xlsx valido (sembra un "
                                              "file di testo/CSV, PDF o altro). Usa il template "
                                              ".xlsx.")])
    try:
        return openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    except (zipfile.BadZipFile, InvalidFileException, KeyError, OSError, ValueError) as exc:
        raise CalcError("file", [Issue(ERROR, f"File Excel danneggiato o non leggibile ({exc}).")])


def list_sheets(file: FileLike) -> list[str]:
    wb = _open_workbook(_to_bytes(file))
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def match_field(header: object) -> str | None:
    """Riconosce a quale campo corrisponde un'intestazione (tollerante a varianti)."""
    if header is None:
        return None
    h = norm_text(header)
    if not h:
        return None
    compact = h.replace(" ", "")
    if "prenot" in h or "booking" in h:
        return "data_prenotazione"
    if "checkin" in compact or "arrivo" in h:
        return "check_in"
    if "checkout" in compact or "ritorno" in h:
        return "check_out"
    if "trasport" in h or "biglietto" in h:
        return "costo_trasporto"
    if "hotel" in h or "albergo" in h:
        return "costo_hotel_notte"
    if "citta" in h or "city" in h or "provenienza" in h or "sede" in h:
        return "citta"
    if set(h.split()) & {"nome", "name", "dipendente", "nominativo"}:
        return "nome"
    return None


def parse_date(value: object) -> tuple[date | None, str | None]:
    if value is None or (isinstance(value, str) and not value.strip()):
        return None, "data mancante"
    if isinstance(value, bool):
        return None, f"valore non valido ({value})"
    if isinstance(value, datetime):
        return value.date(), None
    if isinstance(value, date):
        return value, None
    if isinstance(value, pd.Timestamp):
        return value.date(), None
    if isinstance(value, (int, float)):
        if value != value or not (1 <= value < 2958466):
            return None, f"numero non interpretabile come data ({value})"
        return date(1899, 12, 30) + timedelta(days=int(value)), None
    s = str(value).strip()
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(s, fmt).date(), None
        except ValueError:
            continue
    return None, f"data non valida '{s}' (usa GG/MM/AAAA o una cella data di Excel)"


def parse_amount(value: object) -> tuple[float | None, str | None]:
    """Importo opzionale: None se vuoto; accetta 120 | 120,50 | € 1.234,50."""
    if value is None or (isinstance(value, str) and not value.strip()):
        return None, None
    if isinstance(value, bool):
        return None, f"valore non numerico ({value})"
    if isinstance(value, (int, float)):
        if value != value:
            return None, None
        v = float(value)
    else:
        s = str(value).replace("€", "").replace("EUR", "").replace(" ", "").strip()
        if "," in s and "." in s:
            s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") \
                else s.replace(",", "")
        elif "," in s:
            s = s.replace(",", ".")
        try:
            v = float(s)
        except ValueError:
            return None, f"valore non numerico '{value}'"
    if v < 0:
        return None, f"importo negativo ({v})"
    return v, None


def parse_constraint(value: object) -> str | None:
    if value is None:
        return None
    s = str(value).strip()
    if not s:
        return None
    n = norm_text(s)
    if n in HOUSE_TOKENS:
        return "HOUSE"
    if n in HOTEL_TOKENS:
        return "HOTEL"
    return s  # nome di una House specifica: validato rispetto ai parametri


def _find_header(rows: list[tuple]) -> tuple[int, dict[str, int], list[str], list[Issue]]:
    """Cerca la riga di intestazione nelle prime 30 righe."""
    best: tuple[int, dict[str, int], list[str]] | None = None
    for r_idx, row in enumerate(rows[:30]):
        mapping: dict[str, int] = {}
        dupes: list[str] = []
        for c_idx, cell in enumerate(row):
            f = match_field(cell)
            if f is None:
                continue
            if f in mapping:
                dupes.append(str(cell))
            else:
                mapping[f] = c_idx
        n_req = sum(1 for f in REQUIRED if f in mapping)
        if best is None or n_req > sum(1 for f in REQUIRED if f in best[1]):
            best = (r_idx, mapping, dupes)
        if n_req == len(REQUIRED):
            break
    if best is None:
        raise CalcError("template", [Issue(ERROR, "Il foglio è vuoto: nessuna intestazione "
                                                  "trovata.")])
    r_idx, mapping, dupes = best
    missing = [FIELDS[f][0] for f in REQUIRED if f not in mapping]
    if missing:
        found = [str(c) for c in rows[r_idx] if c is not None and str(c).strip()]
        raise CalcError("template", [Issue(
            ERROR,
            "Colonne obbligatorie mancanti: " + ", ".join(missing)
            + ". Intestazioni trovate: " + (", ".join(found) if found else "nessuna")
            + ". Usa le intestazioni del template.",
            row=r_idx + 1,
        )])
    issues = [Issue(WARNING, f"Colonna '{d}' duplicata: usata solo la prima occorrenza.",
                    row=r_idx + 1, column=d) for d in dupes]
    known = set(mapping.values())
    ignored = [str(c) for i, c in enumerate(rows[r_idx])
               if c is not None and str(c).strip() and i not in known and str(c) not in dupes]
    if ignored:
        issues.append(Issue(WARNING, "Colonne non riconosciute e ignorate: "
                            + ", ".join(ignored), row=r_idx + 1))
    return r_idx, mapping, list(mapping.keys()), issues


# --------------------------------------------------------------------------- lettura

def read_input(file: FileLike | None, sheet: str | None = None) -> InputData:
    """Legge e valida il file. Solleva CalcError per problemi strutturali (file/template);
    gli errori sui singoli valori sono restituiti in InputData.issues."""
    data = _to_bytes(file)
    wb = _open_workbook(data)
    try:
        if sheet is not None:
            if sheet not in wb.sheetnames:
                raise CalcError("file", [Issue(ERROR, f"Foglio '{sheet}' non trovato. Fogli "
                                                      f"disponibili: {', '.join(wb.sheetnames)}")])
            ws = wb[sheet]
        else:
            ws = wb[wb.sheetnames[0]]
        rows = [tuple(r) for r in ws.iter_rows(values_only=True)]
        sheet_name = ws.title
    finally:
        wb.close()

    if not rows or all(all(c is None or str(c).strip() == "" for c in r) for r in rows):
        raise CalcError("template", [Issue(ERROR, f"Il foglio '{sheet_name}' è vuoto.")])

    h_idx, mapping, _, issues = _find_header(rows)
    headers = {f: FIELDS[f][0] for f in FIELDS}
    records = []
    for r_idx in range(h_idx + 1, len(rows)):
        row = rows[r_idx]
        vals = {f: (row[c] if c < len(row) else None) for f, c in mapping.items()}
        if all(v is None or (isinstance(v, str) and not v.strip()) for v in vals.values()):
            continue  # riga vuota
        excel_row = r_idx + 1
        rec: dict = {"riga_excel": excel_row}
        row_err = False

        for f in ("nome", "citta"):
            v = vals.get(f)
            s = "" if v is None else str(v).strip()
            if not s:
                issues.append(Issue(ERROR, f"{headers[f]} mancante.", excel_row, headers[f]))
                row_err = True
            rec[f] = s

        for f in DATE_FIELDS:
            d, err = parse_date(vals.get(f))
            if err:
                issues.append(Issue(ERROR, err.capitalize() + ".", excel_row, headers[f]))
                row_err = True
            elif not (2000 <= d.year <= 2100):
                issues.append(Issue(WARNING, f"Anno insolito ({d.year}): verifica la data.",
                                    excel_row, headers[f]))
            rec[f] = d

        for f in ("costo_trasporto", "costo_hotel_notte"):
            v, err = parse_amount(vals.get(f))
            if err:
                issues.append(Issue(ERROR, err.capitalize() + ".", excel_row, headers[f]))
                row_err = True
            rec[f] = v

        rec["vincolo"] = None  # le persone forzate si impostano nell'app

        ci, co, bk = rec["check_in"], rec["check_out"], rec["data_prenotazione"]
        if ci and co:
            if co < ci:
                issues.append(Issue(ERROR, f"Check-out ({co:%d/%m/%Y}) precedente al check-in "
                                           f"({ci:%d/%m/%Y}).", excel_row, headers["check_out"]))
                row_err = True
            elif co == ci:
                issues.append(Issue(WARNING, "Check-in e check-out nello stesso giorno: 0 notti, "
                                             "1 giorno di diaria.", excel_row,
                                    headers["check_out"]))
            elif (co - ci).days > 60:
                issues.append(Issue(WARNING, f"Permanenza molto lunga ({(co - ci).days} notti): "
                                             "verifica le date.", excel_row, headers["check_out"]))
        if ci and bk and bk > ci:
            issues.append(Issue(ERROR, f"Data prenotazione ({bk:%d/%m/%Y}) successiva al "
                                       f"check-in ({ci:%d/%m/%Y}).", excel_row,
                                headers["data_prenotazione"]))
            row_err = True
        rec["_valida"] = not row_err
        records.append(rec)

    if not records:
        raise CalcError("dati", [Issue(ERROR, "Nessun dipendente trovato: il file contiene solo "
                                              "l'intestazione.", row=h_idx + 1)])

    df = pd.DataFrame.from_records(records)
    for col in ("costo_trasporto", "costo_hotel_notte"):
        df[col] = pd.to_numeric(df[col], errors="coerce").astype(float)

    names = df["nome"].map(norm_text)
    dup = df[names.duplicated(keep=False) & (names != "")]
    for name, grp in dup.groupby(names[dup.index]):
        issues.append(Issue(WARNING, f"Nome '{grp['nome'].iloc[0]}' ripetuto alle righe "
                                     f"{', '.join(map(str, grp['riga_excel']))}: verificare che "
                                     "non sia un doppione.", column="Nome"))

    return InputData(df=df, issues=issues, sheet=sheet_name, header_row=h_idx + 1)


# --------------------------------------------------------------------------- template

def template_frame() -> pd.DataFrame:
    return pd.DataFrame(
        TEMPLATE_SPEC,
        columns=["Colonna", "Obbligatoria", "Tipo", "Descrizione", "Esempio"],
    )


def build_template() -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Viaggi"
    headers = [c[0] for c in TEMPLATE_SPEC]
    ws.append(headers)
    examples = [
        ["Marco Rossi", "Roma", date(2026, 4, 10), date(2026, 5, 12), date(2026, 5, 15),
         None, None],
        ["Sara Bianchi", "Napoli", date(2026, 5, 1), date(2026, 5, 12), date(2026, 5, 15),
         150, 120],
    ]
    for ex in examples:
        ws.append(ex)
    head_fill = PatternFill("solid", fgColor="1F4E78")
    opt_fill = PatternFill("solid", fgColor="5B9BD5")
    for i, (_, req, *_rest) in enumerate(TEMPLATE_SPEC, start=1):
        c = ws.cell(row=1, column=i)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = head_fill if req == "Sì" else opt_fill
        c.alignment = Alignment(horizontal="center")
        ws.column_dimensions[c.column_letter].width = 20
        for r in (2, 3):
            if TEMPLATE_SPEC[i - 1][2] == "Data":
                ws.cell(row=r, column=i).number_format = "DD/MM/YYYY"
            elif TEMPLATE_SPEC[i - 1][2] == "Numero €":
                ws.cell(row=r, column=i).number_format = '#,##0.00 "€"'
    ws.freeze_panes = "A2"

    info = wb.create_sheet("Istruzioni")
    info.append(["Colonna", "Obbligatoria", "Tipo", "Descrizione", "Esempio"])
    for row in TEMPLATE_SPEC:
        info.append(list(row))
    for c in info[1]:
        c.font = Font(bold=True)
    for col, w in zip("ABCDE", (22, 13, 11, 90, 16)):
        info.column_dimensions[col].width = w
    info.append([])
    info.append(["Note: una riga per dipendente; le righe vuote sono ignorate; si legge il primo "
                 "foglio (o quello scelto nell'app). Colonne blu scuro = obbligatorie, "
                 "blu chiaro = opzionali (possono anche essere eliminate)."])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
