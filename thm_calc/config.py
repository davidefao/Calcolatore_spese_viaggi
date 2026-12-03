"""Parametri del calcolatore e valori di default (scenario THM Milano, 15 persone)."""
from __future__ import annotations

import unicodedata
from dataclasses import dataclass, field

# Prezzi base A/R indicativi verso Milano (segnaposto: modificabili da interfaccia
# o sovrascrivibili per persona con la colonna "Costo Trasporto" dell'Excel).
DEFAULT_CITY_PRICES: dict[str, float] = {
    "Roma": 120.0,
    "Napoli": 140.0,
    "Bari": 160.0,
    "Torino": 60.0,
    "Palermo": 180.0,
    "Venezia": 80.0,
    "Catania": 180.0,
    "Bologna": 70.0,
    "Milano": 0.0,
}

HOTEL_LABEL = "Hotel"
HOME_LABEL = "A casa (residente)"


def norm_text(value: object) -> str:
    """Normalizza un testo per confronti: minuscolo, senza accenti/spazi doppi."""
    s = unicodedata.normalize("NFKD", str(value))
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = s.casefold().replace("_", " ").replace("-", " ").replace("/", " ").replace(".", " ")
    return " ".join(s.split())


@dataclass
class House:
    name: str
    capacity: int
    fixed_cost: float


@dataclass
class Params:
    # --- parametri di costo
    event_city: str = "Milano"
    meal_per_day: float = 50.0
    hotel_cap_per_night: float = 130.0
    penalty_pct: float = 30.0
    penalty_threshold_days: int = 14
    city_prices: dict[str, float] = field(default_factory=lambda: dict(DEFAULT_CITY_PRICES))
    default_transport_price: float = 100.0  # città non presenti in tabella
    # --- ipotesi del modello di allocazione (modificabili)
    houses: list[House] = field(
        default_factory=lambda: [House("Complaion House", 10, 3500.0)]
    )
    bed_sharing: bool = False          # un letto può servire più persone in notti diverse
    force_house_booking: bool = False  # la House si paga comunque (y = 1)
    fill_house: bool = False           # se prenotata, almeno K persone assegnate
    residents_lodged: bool = True      # i residenti nella città evento vengono alloggiati

    def city_price(self, city: str) -> float | None:
        key = norm_text(city)
        for name, price in self.city_prices.items():
            if norm_text(name) == key:
                return price
        return None

    def is_event_city(self, city: str) -> bool:
        return norm_text(city) == norm_text(self.event_city)

    def house_by_name(self, name: str) -> House | None:
        key = norm_text(name)
        for h in self.houses:
            if norm_text(h.name) == key:
                return h
        return None


def validate_params(p: Params) -> list[str]:
    """Restituisce la lista dei problemi nei parametri (vuota se tutto ok)."""
    errs: list[str] = []
    if not str(p.event_city).strip():
        errs.append("La città dell'evento non può essere vuota.")
    for label, val in [
        ("Diaria pasti €/giorno", p.meal_per_day),
        ("Massimale hotel €/notte", p.hotel_cap_per_night),
        ("Penale trasporto %", p.penalty_pct),
        ("Prezzo trasporto di default", p.default_transport_price),
        ("Soglia giorni penale", p.penalty_threshold_days),
    ]:
        if val is None or val != val:  # None o NaN
            errs.append(f"Parametro '{label}' mancante.")
        elif val < 0:
            errs.append(f"Parametro '{label}' non può essere negativo ({val}).")
    names: set[str] = set()
    for i, h in enumerate(p.houses, start=1):
        if not str(h.name).strip():
            errs.append(f"House #{i}: il nome è obbligatorio.")
        elif norm_text(h.name) in names:
            errs.append(f"House '{h.name}': nome duplicato.")
        elif norm_text(h.name) in {norm_text(HOTEL_LABEL), norm_text(HOME_LABEL)}:
            errs.append(f"Una House non può chiamarsi '{h.name}'.")
        names.add(norm_text(h.name))
        if h.capacity is None or h.capacity != h.capacity or h.capacity < 0:
            errs.append(f"House '{h.name}': posti letto non validi ({h.capacity}).")
        elif int(h.capacity) != h.capacity:
            errs.append(f"House '{h.name}': i posti letto devono essere un numero intero.")
        if h.fixed_cost is None or h.fixed_cost != h.fixed_cost or h.fixed_cost < 0:
            errs.append(f"House '{h.name}': costo fisso non valido ({h.fixed_cost}).")
    cities: set[str] = set()
    for city, price in p.city_prices.items():
        if not str(city).strip():
            errs.append("Tabella prezzi trasporto: c'è una riga senza città.")
            continue
        if norm_text(city) in cities:
            errs.append(f"Tabella prezzi trasporto: città '{city}' duplicata.")
        cities.add(norm_text(city))
        if price is None or price != price or price < 0:
            errs.append(f"Tabella prezzi trasporto: prezzo non valido per '{city}' ({price}).")
    return errs
