# -*- coding: utf-8 -*-
"""
parameter_layout.py -- Parameter-Zellen über die BEZEICHNUNG in Spalte A finden.

Der Code adressiert Parameter historisch über feste Zellen (z.B. "C29" = Kapazität).
Seit Zeilen im Parameter-Blatt eingefügt werden (z.B. Netznutzung & Abgaben ab Zeile 14),
stimmen diese Adressen nicht mehr für jede Datei. `zelle(ws, "C29")` übersetzt die
historische Adresse in die tatsächliche Zeile der aktuellen Datei:

    ws[zelle(ws, "C29")].value      # Kapazität, egal in welcher Zeile sie steht

Funktioniert für alte Dateien (Originallayout) und neue Dateien (mit eingefügten Zeilen).
Wird eine Bezeichnung nicht gefunden, bleibt die Adresse unverändert.
"""

from __future__ import annotations

import re

# Originallayout: Zeile -> Bezeichnung in Spalte A (Stand vor dem Einfügen von Zeilen)
ALT_LABELS = {
    1: "Parameter", 2: "Beginn Analysezeitraum", 3: "Ende Analysezeitraum", 4: "Energie-Tarif",
    5: "Tarifschema", 6: "HT", 7: "NT", 8: "Netznutzung Leistung", 9: "Tage HT", 10: "Startzeit HT",
    11: "Endzeit HT", 12: "Spot_Abschlag_Lieferung", 13: "Spot_Aufschlag_Bezug", 14: "Rücklieferung_PV",
    19: "Rücklieferung_Batterie", 24: "PV", 25: "DC Leistung", 26: "Produktions-Input",
    27: "Abschaltung bei Negativpreisen", 28: "Batterie", 29: "Kapazität", 30: "Leistung",
    31: "Wirkungsgrad Transformator", 32: "Ladewirkungsgard", 33: "Entladewirkungsgard",
    34: "Investitionskosten pro kWh", 35: "Unterhaltkosten", 36: "Lebenszeit", 37: "Vollzyklen Lebensdauer",
    38: "Durchsatzbegrenzung/jahr", 39: "Ladegrenze SOC", 40: "Entladegrenze SOC", 41: "Netto Kosten",
    42: "Netz", 43: "Maximale Einspeisung", 44: "Maximaler Bezug", 45: "Maximale Einspeisung Batterie",
    46: "Maximaler Bezug Batterie", 48: "SRL", 49: "SRL-Leistung", 50: "SRL-Leistung-Preise",
    51: "SRL-Energie", 52: "SRL-Kundenfaktor", 53: "Last", 54: "Lastgang",
}
# Doppelte Bezeichnungen (HKN/Floor/Fixtarif bei PV und Batterie): relativ zum Abschnittstitel
RELATIV = {
    15: ("Rücklieferung_PV", 1), 16: ("Rücklieferung_PV", 2), 17: ("Rücklieferung_PV", 3),
    20: ("Rücklieferung_Batterie", 1), 21: ("Rücklieferung_Batterie", 2), 22: ("Rücklieferung_Batterie", 3),
}

_CACHE: dict[int, dict[str, int]] = {}


def _norm(txt) -> str:
    return " ".join(str(txt or "").lower().split())


def _zeilen(ws) -> dict[str, int]:
    key = id(ws)
    if key not in _CACHE:
        z = {}
        for r in range(1, (ws.max_row or 1) + 1):
            v = ws.cell(row=r, column=1).value
            if v is not None:
                key = _norm(LABELS_EN.get(_norm(v), v))     # English labels -> German key
                if key not in z:
                    z[key] = r
        _CACHE[key] = z
    return _CACHE[key]


def zeile(ws, alte_zeile: int) -> int:
    """Tatsächliche Zeile zur historischen Zeilennummer."""
    z = _zeilen(ws)
    if alte_zeile in RELATIV:
        anker, off = RELATIV[alte_zeile]
        r = z.get(_norm(anker))
        return r + off if r else alte_zeile
    label = ALT_LABELS.get(alte_zeile)
    if label:
        return z.get(_norm(label), alte_zeile)
    return alte_zeile


def zelle(ws, adresse: str) -> str:
    """Historische Adresse (z.B. 'C29') -> Adresse in der aktuellen Datei."""
    m = re.fullmatch(r"([A-Z]+)(\d+)", adresse)
    if not m:
        return adresse
    return f"{m.group(1)}{zeile(ws, int(m.group(2)))}"


def cache_leeren():
    _CACHE.clear()


# =============================================================================
# English templates (since 12/2026)
# =============================================================================
# The input templates are in English. Internally the code keeps working with the
# German labels/values (also for older projects). normalise_workbook() translates an
# English workbook to the German canonical form right after loading (input_prep.main),
# zelle() understands both languages directly (e.g. for battery_sizing).

SHEETS_EN = {"parameters": "Parameter", "time_series": "Zeitreihen", "lists": "Hilfen_Listen"}

LABELS_EN = {
    "parameter": "Parameter",
    "analysis period start": "Beginn Analysezeitraum",
    "analysis period end": "Ende Analysezeitraum",
    "energy tariff": "Energie-Tarif",
    "tariff scheme": "Tarifschema",
    "grid demand charge": "Netznutzung Leistung",
    "ht days": "Tage HT",
    "ht start time": "Startzeit HT",
    "ht end time": "Endzeit HT",
    "spot_discount_feed_in": "Spot_Abschlag_Lieferung",
    "spot_markup_purchase": "Spot_Aufschlag_Bezug",
    "grid usage & levies": "Netznutzung & Abgaben",
    "grid + levies ht": "Netz + Abgaben HT",
    "grid + levies nt": "Netz + Abgaben NT",
    "storage grid fee": "Netzentgelt Speicher",
    "refund tariff ht": "Rückerstattungstarif HT",
    "refund tariff nt": "Rückerstattungstarif NT",
    "feed_in_pv": "Rücklieferung_PV",
    "go": "HKN",
    "fixed_tariff": "Fixtarif",
    "feed_in_battery": "Rücklieferung_Batterie",
    "dc power": "DC Leistung",
    "production input": "Produktions-Input",
    "curtailment at negative prices": "Abschaltung bei Negativpreisen",
    "battery": "Batterie",
    "capacity": "Kapazität",
    "power": "Leistung",
    "transformer efficiency": "Wirkungsgrad Transformator",
    "charging efficiency": "Ladewirkungsgard",
    "discharging efficiency": "Entladewirkungsgard",
    "investment cost per kwh": "Investitionskosten pro kWh",
    "maintenance cost": "Unterhaltkosten",
    "lifetime": "Lebenszeit",
    "full cycles lifetime": "Vollzyklen Lebensdauer",
    "throughput limit/year": "Durchsatzbegrenzung/jahr",
    "soc upper limit": "Ladegrenze SOC",
    "soc lower limit": "Entladegrenze SOC",
    "net cost": "Netto Kosten",
    "grid": "Netz",
    "max grid export": "Maximale Einspeisung",
    "max grid import": "Maximaler Bezug",
    "max grid export battery": "Maximale Einspeisung Batterie",
    "max grid import battery": "Maximaler Bezug Batterie",
    "srl capacity": "SRL-Leistung",
    "srl capacity prices": "SRL-Leistung-Preise",
    "srl energy": "SRL-Energie",
    "srl customer factor": "SRL-Kundenfaktor",
    "load": "Last",
    "load profile": "Lastgang",
    "pv site": "PV-Standort",
    "site postcode": "PLZ Standort",
    "system losses": "Systemverluste",
    "inverter ac power": "Wechselrichter AC-Leistung",
}
for _i in range(1, 5):
    LABELS_EN[f"array {_i} – power"] = f"Fläche {_i} – Leistung"
    LABELS_EN[f"array {_i} – tilt"] = f"Fläche {_i} – Neigung"
    LABELS_EN[f"array {_i} – azimuth"] = f"Fläche {_i} – Ausrichtung"

# Dropdown values (column C of the parameter sheet), English -> German
VALUES_EN = {
    "yes": "Ja", "no": "Nein",
    "none": "keine", "refund": "Rückerstattung", "exempt": "befreit",
    "customer": "Kunde", "market": "Markt",
    "fixed_tariff": "Fixtarif",
    "time_series": "Zeitreihen",
    "measured_profile": "Profil_Zeitreihe", "standard_profile": "normiert", "site_profile": "Standortprofil",
    "yes_residual": "Ja_Residual", "yes_optimized": "Ja_optimiert",
}

# Column headers of the time series sheet (row 1), English -> German
HEADERS_EN = {
    "time": "Zeit", "swissix [chf/kwh]": "SwissIX[CHF/kWh]", "feed-in tariff [chf/kwh]": "Rückliefertarif [CHF/kWh]",
    "purchase tariff [chf/kwh]": "Bezugstarif  [CHF/kWh]", "ch_pv_normalised_1kwp [kw]": "CH_PV_normiert_1kWp [kW]",
    "pv_profile": "PV_Profil", "srl_neg_price [chf/kwh]": "SRL_NEG_PREIS[CHF/kWh]",
    "srl_pos_price [chf/kwh]": "SRL_POS_PREIS[CHF/kWh]", "load [kwh]": "Last [kWh]", "helper column": "Hilfsspalte",
}


def label_de(txt):
    """English label -> German label (German labels are returned unchanged)."""
    return LABELS_EN.get(_norm(txt), txt)


def blatt(wb, name: str):
    """Sheet by German name, also if the workbook uses the English sheet names."""
    if name in wb.sheetnames:
        return wb[name]
    for en, de in SHEETS_EN.items():
        if de == name:
            for s in wb.sheetnames:
                if s.strip().lower() == en:
                    return wb[s]
    raise KeyError(name)


def normalise_workbook(wb) -> bool:
    """Translates an English input workbook in place to the German canonical form
    (sheet names, labels in column A, dropdown values in column C, time series headers,
    SRL forecast headers). Returns True if anything was translated."""
    geaendert = False
    for s in list(wb.sheetnames):
        de = SHEETS_EN.get(s.strip().lower())
        if de and de not in wb.sheetnames:
            wb[s].title = de
            geaendert = True
    if "Parameter" in wb.sheetnames:
        ws = wb["Parameter"]
        for r in range(1, (ws.max_row or 1) + 1):
            a = ws.cell(row=r, column=1)
            if isinstance(a.value, str) and _norm(a.value) in LABELS_EN:
                neu = LABELS_EN[_norm(a.value)]
                geaendert |= neu != a.value
                a.value = neu
            c = ws.cell(row=r, column=3)
            if isinstance(c.value, str) and c.value.strip().lower() in VALUES_EN:
                c.value = VALUES_EN[c.value.strip().lower()]
                geaendert = True
    if "Zeitreihen" in wb.sheetnames:
        ws = wb["Zeitreihen"]
        for col in range(1, 16):
            h = ws.cell(row=1, column=col)
            if isinstance(h.value, str) and _norm(h.value) in HEADERS_EN:
                h.value = HEADERS_EN[_norm(h.value)]
    if "Hilfen_Listen" in wb.sheetnames:
        ws = wb["Hilfen_Listen"]
        for r in (3, 18):
            h = ws.cell(row=r, column=10)
            if isinstance(h.value, str) and "market" in h.value.lower():
                h.value = "Forecast_Markt"
    cache_leeren()
    return geaendert
