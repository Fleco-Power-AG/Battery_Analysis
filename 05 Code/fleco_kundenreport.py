# -*- coding: utf-8 -*-
"""
fleco_kundenreport.py
=====================
Erzeugt aus einem Berechnungsreport (Batterieanalyse) und optional einer
Sizing-Analyse (Sweep) einen standardisierten Kundenbericht im Fleco-Layout.

Aufruf (Spyder / Konsole):
    python fleco_kundenreport.py --bericht inputs/Bericht_Meccano.pdf \
                                 --sweep   inputs/Sweep_Meccano_1.pdf \
                                 --kunde   inputs/kunde_meccano.json \
                                 --out     outputs/Kundenbericht_Meccano.pdf

Inputs
------
--bericht : PDF aus Batterieanalyse (Seiten "Eingabeparameter", "System-Zusammenfassung",
            "Wirtschaftlichkeit", "Eigenverbrauch/Lastspitze", "Kumulierte Erträge")
            ODER eine JSON-Datei mit denselben Schlüsseln wie parse_bericht() liefert.
--sweep   : (optional) Sweep-PDF mit den drei Heatmaps (Gewinn netto, Kapitalverzinsung,
            operativer Gesamtertrag) ODER CSV (Spalten: kapazitaet_kwh;c_rate;leistung_kw;
            netto_chf;roi_pct;operativ_chf), Semikolon-getrennt.
--kunde   : JSON mit Kundendaten, Texten und optionalen Zusatzdaten (Monatsspitzen, Investition).
            Englische Schlüssel (customer/project/...) und deutsche Schlüssel werden beide akzeptiert.
--lang    : Sprache des Kundenberichts, DE (Standard) oder FR.

Abhängigkeiten: pdfplumber, matplotlib, numpy, pandas, reportlab, pillow
"""

from __future__ import annotations

import argparse
import json
import math
import os
import re
import sys
from dataclasses import dataclass
from pathlib import Path

import numpy as np
import pandas as pd
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager
from matplotlib.colors import LinearSegmentedColormap, TwoSlopeNorm, Normalize
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch, Circle

from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib.colors import HexColor, white
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas
from reportlab.platypus import Paragraph

HERE = Path(__file__).resolve().parent
ASSETS = HERE / "assets"

# =============================================================================
# 1) Corporate Design
# =============================================================================
C = dict(
    dark="#1D6B2C", green="#3F8F3A", mid="#78B85A", light="#B7DCA3", pale="#EFF6EB",
    ink="#1F2A24", grey="#66756D", grey2="#A3AEA8", line="#DCE3DE", bg="#F6F8F6",
    amber="#E3A72F", amber_pale="#FDF5E3", blue="#3E7CB1", red="#C8553D",
)
MODUL_FARBEN = {
    "SRL": C["dark"],
    "Peak-Shaving": "#5FA84A",
    "Eigenverbrauchsoptimierung": "#A9D18E",
    "Bezugskostenoptimierung": "#9B7BB8",
    "Einspeiseoptimierung": C["amber"],
    "Arbitrage": C["blue"],
    "Netzentgelt Speicher": "#56B4E9",
    "Übrige": C["grey2"],
}
# =============================================================================
# Sprache des Kundenberichts: DE (Standard) oder FR
# =============================================================================
# Gesetzt in build() aus --lang bzw. "report_language" im Kunden-JSON. Alle Texte im Bericht
# laufen über t(de, fr). Interne Meldungen (Konsole, QA-Datei) bleiben deutsch.
SPRACHE = "DE"
SPRACHEN = ("DE", "FR")


def t(de: str, fr: str) -> str:
    return fr if SPRACHE == "FR" else de


def setze_sprache(sprache) -> str:
    global SPRACHE
    s = str(sprache or "DE").strip().upper()[:2]
    SPRACHE = s if s in SPRACHEN else "DE"
    return SPRACHE


# interner Schlüssel -> (deutsch, französisch); SRL heisst auf Französisch "réglage secondaire", kurz SRL
_MODUL_LANG = {
    "SRL": ("Sekundärregelleistung (SRL)", "Réglage secondaire (SRL)"),
    "Peak-Shaving": ("Peak-Shaving", "Écrêtage des pointes"),
    "Eigenverbrauchsoptimierung": ("Eigenverbrauchsoptimierung", "Optimisation de l’autoconsommation"),
    "Bezugskostenoptimierung": ("Bezugskostenoptimierung", "Optimisation des coûts de soutirage"),
    "Einspeiseoptimierung": ("Einspeiseoptimierung", "Optimisation de l’injection"),
    "Arbitrage": ("Arbitrage", "Arbitrage"),
    "Netzentgelt Speicher": ("Netzentgelt Speicher", "Timbre réseau (stockage)"),
    "Übrige": ("Übrige", "Autres"),
}


class _ModulLang(dict):
    """MODUL_LANG[n] liefert den Modulnamen in der aktuellen Berichtssprache."""
    def __getitem__(self, key):
        de, fr = _MODUL_LANG[key]
        return t(de, fr)

    def get(self, key, default=None):
        return self[key] if key in _MODUL_LANG else default

    def __contains__(self, key):
        return key in _MODUL_LANG


MODUL_LANG = _ModulLang()


def srl_kurz() -> str:
    """Kurzbezeichnung der Sekundärregelleistung in Grafiken und Texten."""
    return "SRL"


FIRMA_FOOTER = ("Fleco Power AG  |  Technoparkstrasse 2  |  8406 Winterthur  |  "
                "052 209 04 04  |  info@flecopower.ch  |  www.flecopower.ch")


def _register_fonts():
    """Calibri (Windows) bevorzugt, sonst Carlito (metrisch identisch), sonst DejaVu."""
    candidates = [
        ("C:/Windows/Fonts/calibri.ttf", "C:/Windows/Fonts/calibrib.ttf",
         "C:/Windows/Fonts/calibrii.ttf", "Calibri"),
        ("/usr/share/fonts/truetype/crosextra/Carlito-Regular.ttf",
         "/usr/share/fonts/truetype/crosextra/Carlito-Bold.ttf",
         "/usr/share/fonts/truetype/crosextra/Carlito-Italic.ttf", "Carlito"),
        ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
         "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
         "/usr/share/fonts/truetype/dejavu/DejaVuSans-Oblique.ttf", "DejaVu Sans"),
    ]
    for reg, bold, ital, family in candidates:
        if all(os.path.exists(p) for p in (reg, bold, ital)):
            pdfmetrics.registerFont(TTFont("F", reg))
            pdfmetrics.registerFont(TTFont("F-B", bold))
            pdfmetrics.registerFont(TTFont("F-I", ital))
            pdfmetrics.registerFontFamily("F", normal="F", bold="F-B", italic="F-I", boldItalic="F-B")
            for p in (reg, bold, ital):
                font_manager.fontManager.addfont(p)
            return family
    raise RuntimeError("Keine geeignete Schrift gefunden.")


FONT_FAMILY = _register_fonts()
plt.rcParams.update({
    "font.family": FONT_FAMILY, "font.size": 9, "axes.edgecolor": C["line"],
    "axes.labelcolor": C["grey"], "xtick.color": C["grey"], "ytick.color": C["grey"],
    "axes.spines.top": False, "axes.spines.right": False, "axes.spines.left": False,
    "axes.grid": True, "grid.color": C["line"], "grid.linewidth": 0.6, "axes.axisbelow": True,
    "axes.titleweight": "bold", "axes.titlesize": 10, "axes.titlecolor": C["ink"],
    "legend.frameon": False, "savefig.dpi": 300,
})


# =============================================================================
# 2) Formatierung
# =============================================================================
def num(x, dec=0):
    """Schweizer Zahlenformat mit typografischem Apostroph."""
    if x is None or (isinstance(x, float) and math.isnan(x)):
        return "–"
    s = f"{x:,.{dec}f}".replace(",", "’")
    return s.replace("-", "−")


def sgn(x):
    """Vorzeichenbehaftete Zahl mit typografischem Minus."""
    return (f"{x:+.0f}").replace("-", "−")


def pct(x):
    return "<1 %" if 0 < x < 0.5 else f"{x:.0f} %"


def chf(x, dec=0):
    return f"{num(x, dec)} CHF"


def _f(s: str) -> float:
    s = s.replace("’", "").replace("'", "").replace(",", "").replace("−", "-").strip()
    return float(s)


# =============================================================================
# 3) Parser
# =============================================================================
def _pdf_text(path) -> list[str]:
    import pdfplumber
    with pdfplumber.open(path) as pdf:
        return [p.extract_text() or "" for p in pdf.pages]


def _rx(pattern, text, cast=_f, default=None, group=1):
    m = re.search(pattern, text, flags=re.M)
    if not m:
        return default
    return cast(m.group(group)) if cast else m.group(group)


NUM = r"(-?[\d'’.,]+)"


def parse_bericht(path) -> dict:
    """Liest den Berechnungsreport (PDF oder JSON) in ein flaches Dict."""
    path = Path(path)
    if path.suffix.lower() == ".json":
        return json.loads(path.read_text(encoding="utf-8"))

    pages = _pdf_text(path)
    t = "\n".join(pages)
    b = {}
    b["zeitraum_von"] = _rx(r"Simulierter Zeitraum\s+(\S+)–(\S+)", t, cast=str)
    b["zeitraum_bis"] = _rx(r"Simulierter Zeitraum\s+(\S+)–(\S+)", t, cast=str, group=2)
    b["tarifschema"] = _rx(r"^Schema\s+(\S+)", t, cast=str)
    b["ht_preis"] = _rx(r"HT-Preis\s+(.+?CHF/kWh)", t, cast=str)
    b["nt_preis"] = _rx(r"NT-Preis\s+(.+?CHF/kWh)", t, cast=str)
    b["abgaben_ht"] = _rx(r"Netz \+ Abgaben HT\s+(.+?CHF/kWh)", t, cast=str)
    b["abgaben_nt"] = _rx(r"Netz \+ Abgaben NT\s+(.+?CHF/kWh)", t, cast=str)
    m_inv = re.search(r"^Investition\s+" + NUM + r"\s*CHF\s*\((fixer Betrag|Annahme[^)]*)\)", t, re.M)
    b["investition_bericht"] = _f(m_inv.group(1)) if m_inv else None
    b["investition_fix"] = bool(m_inv and m_inv.group(2).startswith("fixer"))
    b["netzentgelt"] = _rx(r"^Netzentgelt Speicher\s+([A-Za-zÄÖÜäöü].+)$", t, cast=str)
    b["ht_fenster"] = _rx(r"HT-Zeitfenster\s+(.+)$", t, cast=str)
    b["ht_tage"] = _rx(r"HT-Tage\s+(.+)$", t, cast=str)
    b["pv_schema"] = _rx(r"PV-Schema\s+(\S+)", t, cast=str)
    b["bat_schema"] = _rx(r"Batterie-Schema\s+(\S+)", t, cast=str)
    b["pv_fixtarif"] = _rx(r"PV-Fixtarif\s+" + NUM + r"\s*CHF/kWh", t)
    b["pv_floor"] = _rx(r"PV-Floor\s+" + NUM + r"\s*CHF/kWh", t)
    b["bat_fixtarif"] = _rx(r"Batterie-Fixtarif\s+" + NUM + r"\s*CHF/kWh", t)
    b["pv_profil"] = _rx(r"^PV-Profil\s+(.+)$", t, cast=str)
    b["pv_kwp"] = _rx(r"DC-Leistung\s+" + NUM + r"\s*kWp", t)
    b["pv_abschaltung_neg"] = _rx(r"Abschaltung bei Negativpreisen\s+(\S+)", t, cast=str)
    b["bat_kw"] = _rx(r"Batteriespeicher\s+" + NUM + r"\s*kW\s*/", t)
    b["bat_kwh"] = _rx(r"Batteriespeicher\s+[\d'’.,]+\s*kW\s*/\s*" + NUM + r"\s*kWh", t)
    b["rte_pct"] = _rx(r"Rundwirkungsgrad.*?\s" + NUM + r"\s*%", t)
    b["soc_min"] = _rx(r"SOC-Betriebsgrenzen\s+" + NUM + r"\s*%", t)
    b["soc_max"] = _rx(r"SOC-Betriebsgrenzen\s+[\d.]+\s*%\s*–\s*" + NUM + r"\s*%", t)
    m_nb = re.search(r"Netz-Grenzen Batterie \(Einspeisung / Bezug\)\s+" + NUM + r"\s*kW\s*/\s*" + NUM + r"\s*kW", t)
    b["bat_einspeisung_kw"], b["bat_bezug_kw"] = (_f(m_nb.group(1)), _f(m_nb.group(2))) if m_nb else (None, None)
    b["netz_standort"] = _rx(r"Netz-Grenzen Standort.*?\)\s+(.+)$", t, cast=str)
    b["last_mwh"] = _rx(r"Last \(Jahreslast\)\s+" + NUM + r"\s*MWh", t)
    b["leistungspreis"] = _rx(r"Peak-Shaving\s+aktiv,?\s*\(?" + NUM + r"\s*CHF/kW/Monat", t)
    b["srl_modus"] = _rx(r"Modus\s+(.+)$", t, cast=str)
    b["srl_preise"] = _rx(r"Preise Sekundärregelleistung \(SRL\)\s+(.+)$", t, cast=str)

    e = {}
    for key in ["Eigenverbrauchsoptimierung", "Bezugskostenoptimierung", "Einspeiseoptimierung", "Peak-Shaving",
                "Arbitrage", "SRL", "Netzentgelt Speicher"]:
        e[key] = _rx(rf"^{re.escape(key)}\s+{NUM}\s*CHF\s*$", t, default=0.0)
    for opt in ("Netzentgelt Speicher", "Bezugskostenoptimierung"):   # nur, wenn im Bericht vorhanden
        if not e.get(opt):
            e.pop(opt, None)
    b["einnahmen"] = e
    b["total_einnahmen"] = _rx(r"Total Einnahmen\s+" + NUM + r"\s*CHF", t)
    b["amortisation"] = -_rx(r"^Amortisation\s+" + NUM + r"\s*CHF", t)
    b["kapitalkosten"] = -_rx(r"Kapitalkosten.*?\s" + NUM + r"\s*CHF", t)
    b["kapitalzins_pct"] = _rx(r"Kapitalkosten \(Annahme\s*" + NUM + r"\s*%\)", t)
    b["unterhalt"] = -_rx(r"^Unterhalt\s+" + NUM + r"\s*CHF", t)
    b["degradation"] = -_rx(r"Batterie-Degradation\s+" + NUM + r"\s*CHF", t)
    b["total_ausgaben"] = -_rx(r"Total Ausgaben\s+" + NUM + r"\s*CHF", t)
    b["netto"] = _rx(r"Gewinn / Verlust \(netto\)\s+" + NUM + r"\s*CHF", t)
    b["lcos_rp"] = _rx(NUM + r"\s*Rp/kWh\s+[\d.]+\s*Jahre", t)
    b["amortisationsdauer_j"] = _rx(r"Rp/kWh\s+" + NUM + r"\s*Jahre", t)
    b["kapitalverzinsung_pct"] = _rx(r"Jahre\s+" + NUM + r"\s*%", t)
    b["wert_pv_abschaltung"] = _rx(r"Wert der Abschaltung ohne Batterie\s+" + NUM + r"\s*CHF", t)

    evq = re.findall(r"Eigenverbrauchsquote:\s*" + NUM + r"\s*%", t)
    b["evq_ohne"], b["evq_mit"] = (_f(evq[0]), _f(evq[1])) if len(evq) >= 2 else (None, None)
    nb = re.findall(r"Ø Netzbezug:\s*" + NUM + r"\s*kW\s*·\s*Ø Netzeinspeisung:\s*" + NUM, t)
    if len(nb) >= 2:
        b["netzbezug_ohne"], b["einspeisung_ohne"] = _f(nb[0][0]), _f(nb[0][1])
        b["netzbezug_mit"], b["einspeisung_mit"] = _f(nb[1][0]), _f(nb[1][1])
    m = re.search(r"Ø Ohne\s+" + NUM + r"\s*kW\s*\(Max\s*" + NUM + r"\s*kW\)\s*·\s*Ø Mit\s+" + NUM +
                  r"\s*kW\s*\(Max\s*" + NUM + r"\s*kW\)\s*·\s*Ersparnis:\s*" + NUM, t)
    if m:
        (b["spitze_avg_ohne"], b["spitze_max_ohne"], b["spitze_avg_mit"],
         b["spitze_max_mit"], b["peak_ersparnis"]) = map(_f, m.groups())
    # Kontrollwerte aus der Grafik "Kumulierte Erträge"
    b["kumuliert_total"] = _rx(r"Kumulierter operativer Gesamtertrag per [\d.]+:\s*" + NUM, t)
    kum = {}
    for key in ["Arbitrage", "SRL", "Peak-Shaving", "Eigenverbrauchsoptimierung", "Bezugskostenoptimierung",
                "Einspeiseoptimierung"]:
        kum[key] = _rx(rf"{re.escape(key)} \({NUM} CHF\)", t)
    b["kumuliert_module"] = kum
    return b


def parse_sweep(path) -> pd.DataFrame | None:
    """Liest die Sizing-Analyse (PDF mit 3 Heatmaps oder CSV)."""
    if path is None:
        return None
    path = Path(path)
    if path.suffix.lower() == ".csv":
        return pd.read_csv(path, sep=";", encoding="utf-8-sig")

    pages = _pdf_text(path)
    out = {}
    caps = rates = None
    for t in pages:
        caps = [_f(x) for x in re.findall(r"^([\d,]+) kWh$", t, flags=re.M)] or caps
        rr = re.search(r"^((?:[\d.]+C\s*)+)$", t, flags=re.M)
        rates = [_f(x) for x in re.findall(r"([\d.]+)C", rr.group(1))] if rr else rates
        kw = [_f(x) for x in re.findall(r"\(([\d,]+) kW\)", t)]
        if "Gewinn/Verlust netto" in t:
            out["netto_chf"] = [_f(x) for x in re.findall(r"(-?[\d,]+) CHF/Jahr", t)]
            out["leistung_kw"] = kw
        elif "Kapitalverzinsung" in t:
            out["roi_pct"] = [_f(x) for x in re.findall(r"(-?\d+)%", t)]
        elif "Operativer Gesamtertrag" in t:
            out["operativ_chf"] = [_f(x) for x in re.findall(r"(-?[\d,]+) CHF/Jahr", t)]
    n = len(caps) * len(rates)
    rows = []
    for i in range(n):
        rows.append(dict(
            kapazitaet_kwh=caps[i // len(rates)], c_rate=rates[i % len(rates)],
            leistung_kw=out["leistung_kw"][i], netto_chf=out["netto_chf"][i],
            roi_pct=out["roi_pct"][i], operativ_chf=out["operativ_chf"][i]))
    return pd.DataFrame(rows)


# =============================================================================
# 4) Analytik
# =============================================================================
@dataclass
class Kennzahlen:
    investition: float
    investition_abgeleitet: bool
    lebensdauer_j: float | None
    opex: float
    finanzierung: float
    op_ertrag: float
    module: dict
    anteile: dict
    srl: float
    payback_ohne_srl: float
    roi_ohne_srl: float
    netto_ohne_srl: float
    breakeven_srl_pct: float | None


def kennzahlen(b: dict, kunde: dict) -> Kennzahlen:
    op = b["total_einnahmen"]
    opex = b["unterhalt"] + b["degradation"]
    fin = b["amortisation"] + b["kapitalkosten"]
    inv = kunde.get("investition_chf")
    abgeleitet = False
    if not inv and b.get("investition_bericht"):
        inv = b["investition_bericht"]
        abgeleitet = not b.get("investition_fix")      # Kapazität x CHF/kWh = Annahme
    r = b["kapitalzins_pct"] / 100
    n = None
    if not inv:
        abgeleitet = True
        # Neue Aufteilung (ab 11/2026): Amortisation = Investition / n, Zins = Annuität - Amortisation.
        # -> n so suchen, dass Amortisation x n x Annuitätenfaktor(n) = Amortisation + Zins
        af = lambda n_: r * (1 + r) ** n_ / ((1 + r) ** n_ - 1) if r else 1 / n_
        treffer = [(abs(b["amortisation"] * n_ * af(n_) - fin) / fin, n_) for n_ in range(3, 51)]
        fehler, n_best = min(treffer)
        if fehler < 0.002:
            n, inv = float(n_best), b["amortisation"] * n_best
        else:
            # Alte Aufteilung: Kapitalkosten = Zins x Investition (Zins des ersten Jahres)
            inv = b["kapitalkosten"] / r
    if n is None:
        ann = fin / inv          # Lebensdauer aus Annuität rückrechnen
        if ann > r:
            n = -math.log(1 - r / ann) / math.log(1 + r)
    module = {k: v for k, v in b["einnahmen"].items()}
    anteile = {k: v / op * 100 for k, v in module.items()}
    srl = module.get("SRL", 0.0)
    cf_ohne = op - srl - opex
    return Kennzahlen(
        investition=inv, investition_abgeleitet=abgeleitet, lebensdauer_j=n,
        opex=opex, finanzierung=fin, op_ertrag=op, module=module, anteile=anteile, srl=srl,
        payback_ohne_srl=inv / cf_ohne if cf_ohne > 0 else float("inf"),
        roi_ohne_srl=cf_ohne / inv * 100, netto_ohne_srl=b["netto"] - srl,
        breakeven_srl_pct=(-b["netto"] / srl * 100) if srl > 0 else None,
    )


def szenario(b, k: Kennzahlen, delta_srl_pct):
    """Linear: SRL-Erlös skaliert mit Preisniveau, Mengen/Kosten unverändert."""
    d = delta_srl_pct / 100
    netto = b["netto"] + k.srl * d
    cf = k.op_ertrag + k.srl * d - k.opex
    return netto, (k.investition / cf if cf > 0 else float("inf")), cf / k.investition * 100


def netzanschluss_kw(b, kunde) -> float | None:
    """Maximale Leistung am Netzanschluss (kleinerer Wert aus Einspeisung/Bezug des Standorts).
    Überschreibbar mit "max_leistung_kw" im Kunden-JSON (0 = keine Begrenzung)."""
    if "max_leistung_kw" in kunde:
        v = kunde["max_leistung_kw"]
        return float(v) if v else None
    werte = re.findall(r"[\d'’.,]+(?=\s*kW)", b.get("netz_standort") or "")
    werte = [_f(w) for w in werte if _f(w) > 0]
    return min(werte) if werte else None


def sizing(df: pd.DataFrame, ziel_roi: float | None = None, p_max: float | None = None) -> dict:
    """ziel_roi=None: keine Zielrendite (Standard) -> nur Varianten R (Rendite) und E (Ertrag)."""
    df = df.copy()
    df["label"] = df.apply(lambda r: f"{num(r.kapazitaet_kwh)} kWh / {num(r.leistung_kw)} kW", axis=1)
    df["zulaessig"] = True if p_max is None else df.leistung_kw <= p_max + 1e-6
    z = df[df.zulaessig] if df.zulaessig.any() else df
    best_net = z.loc[z.netto_chf.idxmax()]
    best_roi = z.sort_values(["roi_pct", "netto_chf"], ascending=False).iloc[0]
    kand = z[z.roi_pct >= ziel_roi] if ziel_roi is not None else z.iloc[0:0]
    ausgewogen = kand.loc[kand.netto_chf.idxmax()] if len(kand) else best_roi
    caps = sorted(df.kapazitaet_kwh.unique())
    rates = sorted(df.c_rate.unique())
    dom = z.loc[z.groupby("kapazitaet_kwh").netto_chf.idxmax(), "c_rate"].unique()
    gleich = lambda a, b_: a.kapazitaet_kwh == b_.kapazitaet_kwh and a.c_rate == b_.c_rate
    ausgeschlossen = int((~df.zulaessig).sum())
    return dict(
        df=df, z=z, caps=caps, rates=rates, best_net=best_net, best_roi=best_roi,
        ausgewogen=ausgewogen, ziel_roi=ziel_roi, p_max=p_max, ausgeschlossen=ausgeschlossen,
        ziel_erreicht=len(kand) > 0 or ziel_roi is None,
        a_gleich_e=len(kand) > 0 and gleich(ausgewogen, best_net), a_gleich_r=gleich(ausgewogen, best_roi),
        r_gleich_e=gleich(best_roi, best_net),
        netz_am_rand=ausgeschlossen > 0 and best_net.leistung_kw >= z.leistung_kw.max() - 1e-6,
        dominante_crate=dom[0] if len(dom) == 1 else None,
        rand_optimum=bool(best_net.kapazitaet_kwh == max(caps)) and ausgeschlossen == 0,
        netz_begrenzt=ausgeschlossen > 0,
        negative=z[z.netto_chf < 0],
    )


def varianten(sz):
    """R/A/E ohne Doppelungen: A entfällt, wenn identisch mit E oder R."""
    v = [("R", sz["best_roi"])]
    if not (sz["a_gleich_e"] or sz["a_gleich_r"]):
        v.append(("A", sz["ausgewogen"]))
    v.append(("E", sz["best_net"]))
    if len(v) == 2 and v[0][1].kapazitaet_kwh == v[1][1].kapazitaet_kwh and v[0][1].c_rate == v[1][1].c_rate:
        v = [("E", sz["best_net"])]
    return v


def detail_konsistent(b, sz, tol=0.03) -> bool:
    """Liegt die Detailvariante (Bericht) auf der Sweep-Kurve? Sonst nicht im Kundenbericht plotten."""
    df = sz["df"]
    sub = df[np.isclose(df.c_rate, b["bat_kw"] / b["bat_kwh"])].sort_values("kapazitaet_kwh")
    if not len(sub) or not (sub.kapazitaet_kwh.min() <= b["bat_kwh"] <= sub.kapazitaet_kwh.max()):
        return False
    net_i = np.interp(b["bat_kwh"], sub.kapazitaet_kwh, sub.netto_chf)
    op_i = np.interp(b["bat_kwh"], sub.kapazitaet_kwh, sub.operativ_chf)
    return abs(net_i - b["netto"]) <= tol * abs(net_i) and abs(op_i - b["total_einnahmen"]) <= tol * op_i


def plausibilitaet(b, k: Kennzahlen, sz: dict | None) -> list[str]:
    """Interne Checks — erscheinen NICHT im Kundenbericht, nur in Konsole/QA-Datei (englisch)."""
    msgs = []

    def chk(name, a, bb, tol=1.0):
        ok = abs(a - bb) <= tol
        dec = 2 if max(abs(a), abs(bb)) < 100 else 0
        msgs.append(f"[{'OK ' if ok else '!! '}] {name}: {num(a, dec)} vs. {num(bb, dec)} (Diff {num(a - bb, dec)})")

    chk("Sum of modules = total revenue", sum(k.module.values()), b["total_einnahmen"])
    chk("Revenue − costs = net", b["total_einnahmen"] - b["total_ausgaben"], b["netto"])
    if b.get("kumuliert_total"):
        chk("Total revenue = cumulative (chart p.4)", b["total_einnahmen"], b["kumuliert_total"])
        for m, v in b["kumuliert_module"].items():
            if v is not None:
                chk(f"Module {m} table vs. chart", k.module.get(m, 0), v)
    chk("Payback period (inv/(revenue−OPEX))", k.investition / (k.op_ertrag - k.opex),
        b["amortisationsdauer_j"], tol=0.06)
    chk("Return on capital ((revenue−OPEX)/inv)", (k.op_ertrag - k.opex) / k.investition * 100,
        b["kapitalverzinsung_pct"], tol=0.06)
    if b.get("spitze_avg_ohne") is not None and b.get("leistungspreis"):
        est = (b["spitze_avg_ohne"] - b["spitze_avg_mit"]) * 12 * b["leistungspreis"]
        chk("Peak shaving ≈ Δavg peak×12×demand charge (rounded avg)", est, b["einnahmen"]["Peak-Shaving"], tol=150)
    if k.investition_abgeleitet:
        msgs.append(f"[i  ] Investment derived from capital costs: {chf(k.investition)} "
                    f"({num(k.investition / b['bat_kwh'])} CHF/kWh), lifetime ≈ {num(k.lebensdauer_j, 1)} yrs "
                    f"-> better set 'investment_chf' in the customer JSON.")
    if sz is not None:
        df = sz["df"]
        cr = b["bat_kw"] / b["bat_kwh"]
        sub = df[np.isclose(df.c_rate, cr)].sort_values("kapazitaet_kwh")
        if len(sub) and sub.kapazitaet_kwh.min() <= b["bat_kwh"] <= sub.kapazitaet_kwh.max():
            op_i = np.interp(b["bat_kwh"], sub.kapazitaet_kwh, sub.operativ_chf)
            net_i = np.interp(b["bat_kwh"], sub.kapazitaet_kwh, sub.netto_chf)
            chk("Sweep (interpolated) vs. report: operating revenue", op_i, b["total_einnahmen"], tol=0.03 * op_i)
            chk("Sweep (interpolated) vs. report: net (cost basis!)", net_i, b["netto"], tol=0.03 * abs(net_i))
            if not (df.kapazitaet_kwh == b["bat_kwh"]).any():
                msgs.append(f"[i  ] Report variant {num(b['bat_kwh'])} kWh is not part of the sweep grid.")
        if sz["rand_optimum"]:
            msgs.append("[!! ] Max. net profit is at the edge of the sweep grid -> extend the grid "
                        "or justify the limit (grid connection/prequalification).")
    return msgs


# =============================================================================
# 5) Grafiken (matplotlib -> PNG)
# =============================================================================
def _save(fig, path):
    fig.savefig(path, bbox_inches="tight", pad_inches=0.04, transparent=True)
    plt.close(fig)
    return path


def module_sortiert(k: Kennzahlen, schwelle_pct=2.0):
    """Module absteigend; Kleinstmodule (< schwelle) zu 'Übrige' zusammenfassen."""
    items = sorted(k.module.items(), key=lambda x: -x[1])
    gross = [(n, v) for n, v in items if k.anteile[n] >= schwelle_pct]
    klein = [(n, v) for n, v in items if k.anteile[n] < schwelle_pct and v != 0]
    if klein:
        gross.append(("Übrige", sum(v for _, v in klein)))
    return gross, [n for n, _ in klein]


def chart_donut(k: Kennzahlen, path, b):
    items, klein = module_sortiert(k)
    fig, ax = plt.subplots(figsize=(7.2, 2.15))
    ax.set_position([0.0, 0.0, 0.34, 1.0])
    vals = [v for _, v in items]
    cols = [MODUL_FARBEN[n] for n, _ in items]
    ax.pie(vals, colors=cols, startangle=90, counterclock=False,
           wedgeprops=dict(width=0.30, edgecolor="white", linewidth=2))
    ax.text(0, 0.10, num(k.op_ertrag), ha="center", va="center", fontsize=17, fontweight="bold", color=C["ink"])
    ax.text(0, -0.20, t("CHF / Jahr", "CHF / an"), ha="center", va="center", fontsize=8.5, color=C["grey"])
    ax.set_aspect("equal")
    # Legende als Tabelle rechts
    lx = fig.add_axes([0.40, 0.04, 0.59, 0.92])
    lx.axis("off")
    lx.set_xlim(0, 1)
    lx.set_ylim(0, 1)
    step = 1 / max(len(items), 4)
    for i, (n, v) in enumerate(items):
        y = 1 - (i + 0.5) * step
        lx.add_patch(FancyBboxPatch((0, y - 0.035), 0.03, 0.07, boxstyle="round,pad=0,rounding_size=0.012",
                                    color=MODUL_FARBEN[n], transform=lx.transAxes))
        name = MODUL_LANG.get(n, n)
        if n == "Übrige":
            name = MODUL_LANG["Übrige"] + " (" + ", ".join(MODUL_LANG.get(x, x) for x in klein) + ")"
        lx.text(0.06, y, name, va="center", fontsize=9, color=C["ink"])
        lx.text(0.80, y, num(v), va="center", ha="right", fontsize=9, fontweight="bold", color=C["ink"])
        lx.text(0.99, y, pct(k.anteile.get(n, v / k.op_ertrag * 100)), va="center", ha="right",
                fontsize=9, color=C["grey"])
        lx.plot([0, 1], [y - step / 2, y - step / 2], color=C["line"], lw=0.6)
    return _save(fig, path)


# Wasserfall: eine Farbe je Kategorie (Erträge, Kosten, Netto)
WF_ERTRAG, WF_KOSTEN, WF_NETTO = "#5FA84A", "#C8553D", "#3E7CB1"


def chart_waterfall(b, k: Kennzahlen, path):
    items, _ = module_sortiert(k)
    kosten = [(t("Unterhalt", "Entretien"), -b["unterhalt"]), (t("Degra-\ndation", "Dégra-\ndation"), -b["degradation"]),
              (t("Kapital-\nkosten", "Coûts du\ncapital"), -b["kapitalkosten"]),
              (t("Amorti-\nsation", "Amortis-\nsement"), -b["amortisation"])]
    labels, starts, heights, cols = [], [], [], []
    cum = 0
    for n, v in items:
        labels.append({"SRL": srl_kurz(),
                       "Eigenverbrauchsoptimierung": t("Eigen-\nverbrauch", "Autocon-\nsommation"),
                       "Bezugskostenoptimierung": t("Bezugs-\nkosten", "Coûts\nsoutirage"),
                       "Peak-Shaving": t("Peak-\nShaving", "Écrêtage\npointes"), "Übrige": MODUL_LANG["Übrige"],
                       "Einspeiseoptimierung": t("Einspeise-\noptimierung", "Optim.\ninjection"),
                       "Arbitrage": "Arbitrage",
                       "Netzentgelt Speicher": t("Netz-\nentgelt", "Timbre\nréseau")}.get(n, n))
        starts.append(cum); heights.append(v); cols.append(WF_ERTRAG); cum += v
    cum = b["total_einnahmen"]  # gemeldeter Wert (Rundungsdifferenzen der Module)
    labels.append(t("Operativer\nErtrag", "Revenu\nopérationnel")); starts.append(0); heights.append(cum); cols.append(WF_ERTRAG)
    for n, v in kosten:
        labels.append(n)
        starts.append(cum + v); heights.append(-v); cols.append(WF_KOSTEN); cum += v
    cum = b["netto"]
    labels.append(t("Netto-\ngewinn", "Bénéfice\nnet")); starts.append(0); heights.append(cum)
    cols.append(WF_NETTO)

    fig, ax = plt.subplots(figsize=(7.0, 2.9))
    x = np.arange(len(labels))
    for i in range(len(labels)):
        alpha = 0.55 if cols[i] == WF_KOSTEN else 1
        ax.bar(x[i], heights[i], bottom=starts[i], color=cols[i], width=0.62, alpha=alpha,
               edgecolor="none", zorder=3)
        top = starts[i] + max(heights[i], 0) if cols[i] != WF_KOSTEN else starts[i] + heights[i]
        val = heights[i] if cols[i] != WF_KOSTEN else -heights[i]
        ax.text(x[i], top + cum * 0.015 + 300, num(val), ha="center", va="bottom", fontsize=7.6,
                color=WF_KOSTEN if val < 0 else C["ink"], fontweight="bold" if i in (len(items), len(labels) - 1) else None)
        if i < len(labels) - 1:
            lvl = starts[i] + heights[i] if cols[i] != WF_KOSTEN else starts[i]
            if i == len(items):
                lvl = heights[i]
            ax.plot([x[i] + 0.31, x[i + 1] - 0.31], [lvl, lvl], color=C["grey2"], lw=0.7, ls=":", zorder=2)
    ax.set_xticks(x, labels, fontsize=7.6)
    ax.tick_params(axis="x", length=0)
    ax.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: num(v)))
    ax.set_ylabel(t("CHF / Jahr", "CHF / an"))
    ax.axvspan(len(items) + 0.5, len(labels) - 1.5, color=C["bg"], zorder=0)
    ax.set_ylim(0, max(starts[i] + heights[i] for i in range(len(labels))) * 1.12)
    from matplotlib.patches import Patch
    ax.legend(handles=[Patch(color=WF_ERTRAG, label=t("Erträge", "Revenus")),
                       Patch(color=WF_KOSTEN, alpha=0.55, label=t("Kosten", "Coûts")),
                       Patch(color=WF_NETTO, label=t("Nettogewinn", "Bénéfice net"))], loc="upper right", ncol=3, fontsize=7.5,
              bbox_to_anchor=(1.0, 1.12))
    return _save(fig, path)


def chart_sensitivitaet(b, k: Kennzahlen, path, bereich=(-50, 50)):
    lo, hi = bereich
    d = np.linspace(lo, hi, int(hi - lo) + 1)
    net = np.array([szenario(b, k, x)[0] for x in d])
    pb = np.array([szenario(b, k, x)[1] for x in d])
    fig, (a1, a2) = plt.subplots(1, 2, figsize=(7.2, 2.6), gridspec_kw=dict(wspace=0.32))
    for ax in (a1, a2):
        ax.axvspan(lo, hi, color=C["bg"], zorder=0)
        ax.axvline(0, color=C["grey2"], lw=0.8, ls=":")
        ax.set_xlim(lo, hi)
        ax.set_xticks(np.linspace(lo, hi, 5))
        ax.xaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: f"{sgn(v)} %" if v else "0 %"))
        ax.set_xlabel(t(f"SRL-Erlöse ggü. {periode(b)['kurz']}", f"Revenus SRL vs. {periode(b)['kurz']}"))
    a1.fill_between(d, net, 0, where=net >= 0, color=C["light"], alpha=0.55, lw=0)
    a1.plot(d, net, color=C["dark"], lw=2)
    a1.scatter([0], [b["netto"]], color=C["dark"], zorder=5, s=28)
    a1.annotate(t("Basis", "Base"), (0, b["netto"]), xytext=(8, -12), textcoords="offset points", fontsize=7.5,
                color=C["dark"])
    a1.set_ylim(min(0, net.min() * 1.1), net.max() * 1.12)
    a1.set_title(t("Nettogewinn pro Jahr [CHF]", "Bénéfice net par an [CHF]"), loc="left")
    a1.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: num(v)))

    a2.plot(d, pb, color=C["dark"], lw=2)
    a2.scatter([0], [b["amortisationsdauer_j"]], color=C["dark"], zorder=5, s=28)
    a2.annotate(t("Basis", "Base"), (0, b["amortisationsdauer_j"]), xytext=(8, 6), textcoords="offset points",
                fontsize=7.5, color=C["dark"])
    a2.set_ylim(0, np.nanmax(pb) * 1.2)
    a2.set_title(t("Amortisationsdauer [Jahre]", "Délai d’amortissement [ans]"), loc="left")
    return _save(fig, path)


def chart_lastspitzen(ohne, mit, path):
    mon = (["Jan", "Feb", "Mär", "Apr", "Mai", "Jun", "Jul", "Aug", "Sep", "Okt", "Nov", "Dez"] if SPRACHE != "FR" else
           ["janv.", "févr.", "mars", "avr.", "mai", "juin", "juil.", "août", "sept.", "oct.", "nov.", "déc."])
    x = np.arange(12)
    fig, ax = plt.subplots(figsize=(7.2, 2.8))
    ax.bar(x - 0.19, ohne, 0.36, color=C["grey2"], label=t("ohne Batterie", "sans batterie"), zorder=3)
    ax.bar(x + 0.19, mit, 0.36, color=C["dark"], label=t("mit Batterie", "avec batterie"), zorder=3)
    for val, col, lab in [(np.mean(ohne), C["grey"], t("Ø ohne", "Ø sans")),
                          (np.mean(mit), C["dark"], t("Ø mit", "Ø avec"))]:
        ax.axhline(val, color=col, lw=0.9, ls="--", zorder=4)
        ax.text(11.5, val + 1.5, f"{lab}\n{val:.0f} kW", va="bottom", fontsize=7.2, color=col, linespacing=1.0)
    ax.set_xticks(x, mon)
    ax.tick_params(axis="x", length=0)
    ax.set_ylabel("kW")
    ax.set_ylim(0, max(ohne) * 1.28)
    ax.legend(loc="upper center", ncol=2, fontsize=8)
    ax.set_xlim(-0.6, 12.5)
    return _save(fig, path)


def chart_schema(b, k, path):
    """Systemschema mit einem Pfeil pro Produkt und Energiefluss.
    Farben = Produktfarben (wie Ringdiagramm/Wasserfall), Beschriftung = Energiefluss.
    Komponenten und Flüsse erscheinen nur, wenn sie vorhanden bzw. zulässig sind."""
    from matplotlib.lines import Line2D
    pv, last = pv_da(b), last_da(b)
    m = k.module
    aktiv = lambda key: m.get(key, 0) > 0
    einsp, bezug = b.get("bat_einspeisung_kw"), b.get("bat_bezug_kw")
    bat_an_netz = einsp is None or einsp > 0          # Batterie darf ins Netz einspeisen
    netz_an_bat = bezug is None or bezug > 0          # Batterie darf aus dem Netz laden

    pos = {"Batterie": (5.0, 0.5), "Netz": (0.95, 2.55), "Verbraucher": (9.05, 2.55), "PV": (5.0, 4.45)}
    W_, H_ = 1.85, 0.9

    # Flüsse: (von, nach, Beschriftung, Farbe, Produkt, beidseitig, gestrichelt)
    fl = []
    PV_C, NETZ_C = C["amber"], C["blue"]
    OHNE_C = "#9AA59F"                              # Flüsse, die auch ohne Batterie stattfinden
    if pv and last:
        fl.append(("PV", "Verbraucher", t("Direktverbrauch", "Consommation directe"), OHNE_C, t("ohne Batterie", "sans batterie"), False, False))
    if pv:
        fl.append(("PV", "Netz", t("Einspeisung PV", "Injection PV"), OHNE_C, t("ohne Batterie", "sans batterie"), False, False))
    if last:
        fl.append(("Netz", "Verbraucher", t("Netzbezug", "Soutirage réseau"), OHNE_C, t("ohne Batterie", "sans batterie"), False, True))
    if aktiv("Eigenverbrauchsoptimierung") and last and pv:
        fe = MODUL_FARBEN["Eigenverbrauchsoptimierung"]
        fl.append(("PV", "Batterie", t("Überschuss laden", "Stocker le surplus"), fe, t("Eigenverbrauch", "Autoconsommation"), False, False))
        fl.append(("Batterie", "Verbraucher", t("Solarstrom statt Netzbezug", "Solaire au lieu du réseau"), fe, t("Eigenverbrauch", "Autoconsommation"), False, False))
    elif aktiv("Eigenverbrauchsoptimierung") and last:       # alte Berichte ohne Aufteilung, ohne PV
        fe = MODUL_FARBEN["Bezugskostenoptimierung"]
        if netz_an_bat:
            fl.append(("Netz", "Batterie", t("günstig laden", "charger à bas prix"), fe, t("Bezugskosten", "Coûts de soutirage"), False, False))
        fl.append(("Batterie", "Verbraucher", t("Entladen zu teuren Zeiten", "décharger aux heures chères"), fe, t("Bezugskosten", "Coûts de soutirage"), False, False))
    if aktiv("Bezugskostenoptimierung") and last and netz_an_bat:
        fe = MODUL_FARBEN["Bezugskostenoptimierung"]
        fl.append(("Netz", "Batterie", t("günstig laden", "charger à bas prix"), fe, t("Bezugskosten", "Coûts de soutirage"), False, False))
        fl.append(("Batterie", "Verbraucher", t("Entladen zu teuren Zeiten", "décharger aux heures chères"), fe, t("Bezugskosten", "Coûts de soutirage"), False, False))
    if aktiv("Peak-Shaving") and peak_relevant(b):
        fl.append(("Batterie", "Verbraucher", t("Entladen bei Lastspitzen", "décharger lors des pointes"), MODUL_FARBEN["Peak-Shaving"],
                   MODUL_LANG["Peak-Shaving"], False, False))
    if aktiv("Einspeiseoptimierung") and pv and bat_an_netz:
        fe = MODUL_FARBEN["Einspeiseoptimierung"]
        fl.append(("PV", "Batterie", t("laden bei tiefen Preisen", "charger à prix bas"), fe, MODUL_LANG["Einspeiseoptimierung"], False, False))
        fl.append(("Batterie", "Netz", t("einspeisen bei hohen Preisen", "injecter à prix élevés"), fe, MODUL_LANG["Einspeiseoptimierung"], False, False))
    if aktiv("Arbitrage") and bat_an_netz and netz_an_bat:
        fe = MODUL_FARBEN["Arbitrage"]
        fl.append(("Netz", "Batterie", t("günstig laden", "charger à bas prix"), fe, "Arbitrage", False, False))
        fl.append(("Batterie", "Netz", t("teuer zurückspeisen", "réinjecter à prix élevé"), fe, "Arbitrage", False, False))
    if aktiv("SRL"):   # Regelleistung wird immer in beide Richtungen vorgehalten
        fl.append(("Netz", "Batterie", t("SRL-Abrufe (±)", "Appels SRL (±)"), MODUL_FARBEN["SRL"], srl_kurz(), True, False))

    knoten = {"Batterie", "Netz"} | ({"PV"} if pv else set()) | ({"Verbraucher"} if last else set())
    ytop = 5.0 if pv else 3.15
    fig, ax = plt.subplots(figsize=(7.2, 3.9 * ytop / 5.0))
    ax.set_xlim(0, 10); ax.set_ylim(-0.05, ytop); ax.axis("off")

    def node(name, titel, wert, farbe):
        x, y = pos[name]
        ax.add_patch(FancyBboxPatch((x - W_ / 2, y - H_ / 2), W_, H_, boxstyle="round,pad=0.02,rounding_size=0.18",
                                    fc="white", ec=C["line"], lw=1.0, zorder=3))
        ax.add_patch(FancyBboxPatch((x - W_ / 2, y - H_ / 2), 0.14, H_, boxstyle="round,pad=0,rounding_size=0.07",
                                    fc=farbe, ec="none", zorder=4))
        fs = 9.2 if len(titel) <= 16 else 7.6        # z.B. "Stockage par batterie" passt sonst nicht in den Kasten
        ax.text(x - W_ / 2 + 0.28, y + 0.15, titel, fontsize=fs, fontweight="bold", color=C["ink"], va="center", zorder=5)
        ax.text(x - W_ / 2 + 0.28, y - 0.18, wert, fontsize=8.0, color=C["grey"], va="center", zorder=5)

    node("Batterie", t("Batteriespeicher", "Stockage par batterie"), f"{num(b['bat_kw'])} kW / {num(b['bat_kwh'])} kWh", C["dark"])
    netz_bezug = last or netz_an_bat
    node("Netz", t("Stromnetz", "Réseau"), t("Bezug & Rücklieferung", "Soutirage & injection") if netz_bezug
         else t("Rücklieferung", "Injection"), NETZ_C)
    if last:
        node("Verbraucher", t("Verbraucher", "Consommateur"), f"{num(b['last_mwh'], 1)} MWh/" + t("Jahr", "an"), C["mid"])
    if pv:
        node("PV", t("PV-Anlage", "Installation PV"), f"{num(b['pv_kwp'])} kWp", PV_C)

    def rand(von, nach):
        """Start-/Endpunkt am Kastenrand entlang der Verbindungslinie."""
        (x1, y1), (x2, y2) = pos[von], pos[nach]
        dx, dy = x2 - x1, y2 - y1
        t = min((W_ / 2 + 0.08) / abs(dx) if dx else 9, (H_ / 2 + 0.08) / abs(dy) if dy else 9)
        return (x1 + dx * t, y1 + dy * t), (x2 - dx * t, y2 - dy * t)

    # Flüsse je Knotenpaar gruppieren -> parallele Pfeile
    paare = {}
    for f_ in fl:
        if f_[0] in knoten and f_[1] in knoten:
            paare.setdefault(frozenset(f_[:2]), []).append(f_)
    for gruppe in paare.values():
        n = len(gruppe)
        a_ref, b_ref = sorted(gruppe[0][:2])                      # feste Bezugsrichtung der Gruppe
        p1, p2 = rand(a_ref, b_ref)
        dx, dy = p2[0] - p1[0], p2[1] - p1[1]
        lng = math.hypot(dx, dy)
        ux, uy = dy / lng, -dx / lng                             # Normale (Richtung der arc3-Biegung)
        for i_, (von, nach, txt, farbe, _, beidseitig, gestrichelt) in enumerate(gruppe):
            o = i_ - (n - 1) / 2
            rad = o * min(0.3, 0.9 / max(n, 1)) if n > 1 else 0.0  # parallele Pfeile auseinanderbiegen
            q1 = (p1[0] + ux * o * 0.08, p1[1] + uy * o * 0.08)
            q2 = (p2[0] + ux * o * 0.08, p2[1] + uy * o * 0.08)
            start, ende, r = (q1, q2, rad) if von == a_ref else (q2, q1, -rad)
            ax.add_patch(FancyArrowPatch(start, ende, arrowstyle="<|-|>" if beidseitig else "-|>", mutation_scale=10,
                                         connectionstyle=f"arc3,rad={r}", color=farbe, lw=1.6,
                                         ls=(0, (4, 3)) if gestrichelt else "-", zorder=2))
            # Beschriftung auf dem Bogen (quadratische Bezierkurve wie arc3), etwas nach aussen versetzt
            cx = (q1[0] + q2[0]) / 2 + rad * (q2[1] - q1[1])
            cy = (q1[1] + q2[1]) / 2 - rad * (q2[0] - q1[0])

            def punkt(t):
                return ((1 - t) ** 2 * q1[0] + 2 * (1 - t) * t * cx + t ** 2 * q2[0],
                        (1 - t) ** 2 * q1[1] + 2 * (1 - t) * t * cy + t ** 2 * q2[1])
            mx, my = punkt(0.5)
            if last and frozenset((von, nach)) == frozenset(("PV", "Batterie")):
                mx, my = punkt(0.75 if a_ref == "Batterie" else 0.25)  # oberhalb der Netzbezug-Linie
            seite = 1 if o > 0 else (-1 if o < 0 else 1)
            if n == 1 and txt == t("Netzbezug", "Soutirage réseau"):                     # nicht in der Mitte über die PV-Pfeile
                mx, my = q1[0] + (q2[0] - q1[0]) * 0.18, q1[1] + (q2[1] - q1[1]) * 0.18
            ha = "center"
            if abs(dx) < abs(dy) and n > 1:                      # steile Bündel: Text seitlich ausrichten
                ha = "left" if ux * seite > 0 else "right"
            ax.text(mx + ux * 0.14 * seite, my + uy * 0.14 * seite, txt, fontsize=6.9, color=farbe, ha=ha,
                    va="center", zorder=6, bbox=dict(fc="white", ec="none", pad=0.5, alpha=0.92))

    # Legende: Produktfarben
    produkte = []
    for f_ in fl:
        if f_[4] not in [p_[0] for p_ in produkte]:
            produkte.append((f_[4], f_[3], f_[6]))
    griffe = [Line2D([], [], color=c_, lw=2, ls="--" if g_ else "-", label=p_) for p_, c_, g_ in produkte]
    ax.legend(handles=griffe, loc="upper center", bbox_to_anchor=(0.5, 0.0), ncol=min(len(griffe), 6),
              fontsize=7.2, frameon=False, handlelength=1.6, columnspacing=1.2)
    return _save(fig, path)


def _cell_grid(ax, df, sz, wert, fmt, cmap, norm, titel, highlight):
    caps, rates = sz["caps"], sz["rates"]
    ax.set_xlim(-0.5, len(rates) - 0.5); ax.set_ylim(len(caps) - 0.5, -0.5)
    ax.grid(False)
    for spine in ax.spines.values():
        spine.set_visible(False)
    for _, r in df.iterrows():
        i, j = caps.index(r.kapazitaet_kwh), rates.index(r.c_rate)
        v = r[wert]
        fc = cmap(norm(v)) if r.get("zulaessig", True) else matplotlib.colors.to_rgba("#E9ECEA")
        ax.add_patch(FancyBboxPatch((j - 0.46, i - 0.43), 0.92, 0.86,
                                    boxstyle="round,pad=0,rounding_size=0.12", fc=fc, ec="white", lw=1))
        lum = 0.299 * fc[0] + 0.587 * fc[1] + 0.114 * fc[2]
        tc = "white" if lum < 0.55 else C["ink"]
        ax.text(j, i - 0.09, fmt(v), ha="center", va="center", fontsize=8.6, fontweight="bold", color=tc)
        ax.text(j, i + 0.22, f"{num(r.leistung_kw)} kW", ha="center", va="center", fontsize=6.6, color=tc, alpha=0.85)
        for tag, row in highlight.items():
            if row is not None and row.kapazitaet_kwh == r.kapazitaet_kwh and row.c_rate == r.c_rate:
                ax.add_patch(FancyBboxPatch((j - 0.46, i - 0.43), 0.92, 0.86,
                                            boxstyle="round,pad=0,rounding_size=0.12", fc="none",
                                            ec=C["ink"], lw=1.6))
                ax.add_patch(Circle((j + 0.36, i - 0.31), 0.11, fc=C["ink"], ec="white", lw=0.8, zorder=6))
                ax.text(j + 0.36, i - 0.31, tag, ha="center", va="center", fontsize=6.5, color="white",
                        fontweight="bold", zorder=7)
    ax.set_xticks(range(len(rates)), [f"{r:g}C" for r in rates])
    ax.set_yticks(range(len(caps)), [f"{num(c)} kWh" for c in caps])
    ax.tick_params(length=0)
    ax.xaxis.tick_top()
    ax.set_title(titel, loc="left", pad=18)


def chart_heatmaps(sz, path):
    df = sz["df"]
    hl = dict(varianten(sz))
    fig, (a1, a2) = plt.subplots(1, 2, figsize=(7.2, 4.4), gridspec_kw=dict(wspace=0.38))
    vmax = max(abs(df.netto_chf.max()), abs(df.netto_chf.min()))
    cmap_net = LinearSegmentedColormap.from_list("net", [C["red"], "#F4E3DE", "#F4F7F3", C["light"], C["dark"]])
    _cell_grid(a1, df, sz, "netto_chf", lambda v: "0.0k" if abs(v) < 50 else f"{num(v / 1000, 1)}k", cmap_net,
               TwoSlopeNorm(vmin=-vmax, vcenter=0, vmax=vmax), t("Nettogewinn [CHF/Jahr]", "Bénéfice net [CHF/an]"), hl)
    cmap_roi = LinearSegmentedColormap.from_list("roi", ["#F4F7F3", C["light"], C["dark"]])
    _cell_grid(a2, df, sz, "roi_pct", lambda v: f"{v:.0f} %", cmap_roi,
               Normalize(vmin=min(0, df.roi_pct.min()), vmax=df.roi_pct.max()), t("Kapitalverzinsung [%]", "Rendement du capital [%]"), hl)
    a2.set_yticklabels([])
    return _save(fig, path)


def chart_tradeoff(sz, b, path):
    """Kapitalverzinsung vs. Nettogewinn. Im Diagramm nur Badges R/A/E, die Konfigurationen
    stehen in der Legendenzeile unter dem Diagramm (seite_dimensionierung)."""
    df = sz["df"]
    fig, ax = plt.subplots(figsize=(7.2, 3.0))
    farben = {r: c for r, c in zip(sz["rates"], [C["grey2"], C["mid"], C["dark"], C["blue"]])}
    kmax = df.kapazitaet_kwh.max()
    groesse = lambda kap: 22 + 240 * kap / kmax
    for r in sz["rates"]:
        s = df[df.c_rate == r].sort_values("kapazitaet_kwh")
        ok = s[s.zulaessig]
        ax.plot(ok.netto_chf / 1000, ok.roi_pct, color=farben[r], lw=1.4, zorder=2)
        ax.scatter(ok.netto_chf / 1000, ok.roi_pct, s=groesse(ok.kapazitaet_kwh), color=farben[r],
                   edgecolor="white", lw=0.8, zorder=3, label=f"{r:g}C", alpha=0.85)
        nok = s[~s.zulaessig]
        if len(nok):
            ax.scatter(nok.netto_chf / 1000, nok.roi_pct, s=groesse(nok.kapazitaet_kwh), facecolor="none",
                       edgecolor=farben[r], lw=0.8, ls=":", zorder=2, alpha=0.6)
    for tag, row in varianten(sz):
        px, py = row.netto_chf / 1000, row.roi_pct
        ax.scatter([px], [py], s=700, color=C["amber"], alpha=0.25, lw=0, zorder=1)            # Halo
        ax.scatter([px], [py], s=260, facecolor="none", edgecolor=C["ink"], lw=1.8, zorder=6)  # Ring
        ax.annotate(tag, (px, py), xytext=(0, 17), textcoords="offset points", ha="center", va="center",
                    fontsize=8, fontweight="bold", color="white", zorder=8,
                    bbox=dict(boxstyle="circle,pad=0.3", fc=C["ink"], ec="white", lw=0.8),
                    arrowprops=dict(arrowstyle="-", color=C["ink"], lw=0.9, shrinkA=6, shrinkB=8))
    if sz.get("detail_konsistent"):
        ax.scatter([b["netto"] / 1000], [b["kapitalverzinsung_pct"]], marker="D", s=46, color=C["amber"],
                   edgecolor="white", zorder=5, label=t("Detailanalyse", "Analyse détaillée"))
    ax.axvline(0, color=C["grey"], lw=0.8)
    if sz["ziel_roi"] is not None:
        ax.axhline(sz["ziel_roi"], color=C["grey2"], lw=0.8, ls="--", label=t(f"Zielrendite {sz['ziel_roi'] or 0:g} %", f"Rendement cible {sz['ziel_roi'] or 0:g} %"))
    ax.set_ylim(min(0, df.roi_pct.min() - 1), df.roi_pct.max() * 1.18 + 1)
    ax.set_xlabel(t("Nettogewinn [1’000 CHF/Jahr]", "Bénéfice net [1’000 CHF/an]"))
    ax.set_ylabel(t("Kapitalverzinsung [%]", "Rendement du capital [%]"))
    ax.plot([], [], ls="none", label=t("Punktgrösse = Kapazität", "Taille du point = capacité"))
    if sz["netz_begrenzt"]:
        ax.scatter([], [], s=40, facecolor="none", edgecolor=C["grey"], ls=":", label=t("über Netzanschluss", "au-delà du raccordement"))
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.2), ncol=6, fontsize=7.5, markerscale=0.7,
              handletextpad=0.4, columnspacing=1.4)
    return _save(fig, path)


# =============================================================================
# 6) PDF-Layout (reportlab)
# =============================================================================
W, H = A4
M = 18 * mm  # Seitenrand
CW = W - 2 * M  # Inhaltsbreite


def S(size=9.5, color=C["ink"], lead=None, font="F", align=0):
    return ParagraphStyle("s", fontName=font, fontSize=size, leading=lead or size * 1.38,
                          textColor=HexColor(color), alignment=align)


_NBSP = re.compile(r"(\d) (%|CHF|kWh|kWp|kW|MWh|Rp|Jahren|Jahre|Prozentpunkte|ans|an|points)")


def para(c, text, x, y_top, w, style=None):
    text = re.sub(r"&(?!(?:amp|lt|gt|quot|nbsp|#\d+);)", "&amp;", text)
    text = _NBSP.sub(lambda m: m.group(1) + "&nbsp;" + m.group(2), text)
    p = Paragraph(text, style or S())
    _, h = p.wrap(w, 1000)
    p.drawOn(c, x, y_top - h)
    return h


def rrect(c, x, y, w, h, r, fill=None, stroke=None, lw=0.8):
    c.saveState()
    if fill:
        c.setFillColor(HexColor(fill))
    if stroke:
        c.setStrokeColor(HexColor(stroke)); c.setLineWidth(lw)
    c.roundRect(x, y, w, h, r, fill=1 if fill else 0, stroke=1 if stroke else 0)
    c.restoreState()


def img(c, path, x, y_top, w):
    ir = ImageReader(str(path))
    iw, ih = ir.getSize()
    h = w * ih / iw
    c.drawImage(ir, x, y_top - h, w, h, mask="auto")
    return h


class Doc:
    def __init__(self, out, kunde, b):
        self.c = canvas.Canvas(out if not isinstance(out, (str, Path)) else str(out), pagesize=A4)
        self.kunde, self.b = kunde, b
        proj = projekt(kunde)
        self.c.setTitle(t("Wirtschaftlichkeitsanalyse Batteriespeicher", "Analyse de rentabilité stockage par batterie")
                        + (f" – {proj}" if proj else ""))
        self.c.setAuthor("Fleco Power AG")
        self.page = 0
        self.total = None
        self.kap_nr = 0

    TOP = H - 30 * mm      # erste Inhaltszeile unter dem Seitenkopf
    BOTTOM = 20 * mm       # unterste Inhaltszeile über der Fusszeile

    def seitenkopf(self):
        c = self.c
        logo = ASSETS / "fleco_logo_rund.png"
        if logo.exists():
            c.drawImage(ImageReader(str(logo)), M, H - 21 * mm, 11 * mm, 11 * mm, mask="auto")
        c.setFont("F", 8); c.setFillColor(HexColor(C["grey"]))
        c.drawRightString(W - M, H - 15.5 * mm,
                          t("Wirtschaftlichkeitsanalyse Batteriespeicher", "Analyse de rentabilité stockage par batterie")
                          + (t("  ·  Projekt ", "  ·  Projet ") + projekt(self.kunde) if projekt(self.kunde) else ""))
        c.setStrokeColor(HexColor(C["line"])); c.setLineWidth(0.6)
        c.line(M, H - 24 * mm, W - M, H - 24 * mm)

    def kapitel(self, titel, y=None):
        """Kapiteltitel mit fortlaufender Nummer an Position y (Standard: Seitenanfang)."""
        self.kap_nr += 1
        c = self.c
        y = (self.TOP if y is None else y) - 8 * mm
        rrect(c, M, y - 1.5 * mm, 11 * mm, 8 * mm, 2 * mm, fill=C["dark"])
        c.setFont("F-B", 11); c.setFillColor(white)
        c.drawCentredString(M + 5.5 * mm, y + 0.9 * mm, f"{self.kap_nr:02d}")
        c.setFont("F-B", 19); c.setFillColor(HexColor(C["dark"]))
        c.drawString(M + 15 * mm, y, titel)
        return y - 8 * mm

    def footer(self):
        c = self.c
        c.setStrokeColor(HexColor(C["line"])); c.setLineWidth(0.6)
        c.line(M, 14 * mm, W - M, 14 * mm)
        c.setFont("F", 7); c.setFillColor(HexColor(C["grey"]))
        c.drawString(M, 9.5 * mm, FIRMA_FOOTER)
        c.drawRightString(W - M, 9.5 * mm, t("Seite", "Page") + f" {self.page} / {self.total}")

    def new_page(self):
        if self.page:
            self.c.showPage()
        self.page += 1

    def h2(self, text, y, x=M):
        self.c.setFont("F-B", 11.5); self.c.setFillColor(HexColor(C["ink"]))
        self.c.drawString(x, y - 4 * mm, text)
        return y - 7.5 * mm

    def kpi(self, x, y_top, w, h, wert, einheit, label, farbe=C["dark"], hint=None, fill=C["pale"]):
        c = self.c
        rrect(c, x, y_top - h, w, h, 3 * mm, fill=fill)
        rrect(c, x, y_top - h, 1.4 * mm, h, 0.7 * mm, fill=farbe)
        c.setFont("F", 8); c.setFillColor(HexColor(C["grey"]))
        c.drawString(x + 5 * mm, y_top - 6.5 * mm, label.upper())
        c.setFont("F-B", 20); c.setFillColor(HexColor(farbe))
        c.drawString(x + 5 * mm, y_top - 15.5 * mm, wert)
        tw = pdfmetrics.stringWidth(wert, "F-B", 20)
        c.setFont("F", 9); c.setFillColor(HexColor(C["grey"]))
        c.drawString(x + 6 * mm + tw, y_top - 15.5 * mm, einheit)
        if hint:
            c.setFont("F", 7.5); c.drawString(x + 5 * mm, y_top - h + 4 * mm, hint)

    def vergleich(self, x, y_top, w, h, label, ohne, mit, einheit, besser_hoch):
        c = self.c
        rrect(c, x, y_top - h, w, h, 3 * mm, fill="#FFFFFF", stroke=C["line"])
        c.setFont("F", 8); c.setFillColor(HexColor(C["grey"]))
        c.drawString(x + 4 * mm, y_top - 6 * mm, label.upper())
        c.setFont("F", 13); c.setFillColor(HexColor(C["grey2"]))
        c.drawString(x + 4 * mm, y_top - 14 * mm, f"{ohne}")
        tw = pdfmetrics.stringWidth(f"{ohne}", "F", 13)
        c.setFont("F-B", 13); c.setFillColor(HexColor(C["mid"]))
        c.drawString(x + 5.5 * mm + tw, y_top - 14 * mm, "→")
        tw2 = pdfmetrics.stringWidth("→", "F-B", 13)
        c.setFont("F-B", 17); c.setFillColor(HexColor(C["dark"]))
        c.drawString(x + 7.5 * mm + tw + tw2, y_top - 14 * mm, f"{mit}")
        c.setFont("F", 8); c.setFillColor(HexColor(C["grey"]))
        c.drawString(x + 4 * mm, y_top - h + 3.5 * mm,
                     t(f"ohne → mit Batterie, in {einheit}", f"sans → avec batterie, en {einheit}"))

    def tabelle(self, x, y_top, w, rows, col1=0.55, size=9, header=None, rh=6.4 * mm):
        """rows: list of (label, value) oder ('__h__', title) für Zwischentitel."""
        c = self.c
        y = y_top
        for lab, val in rows:
            if lab in ("__qh__", "__q__"):
                # val = (label, [4 Werte]) -> Quartalsspalten
                txt, werte = val
                hdr = lab == "__qh__"
                c.setFont("F-B" if hdr else "F", size - (1 if hdr else 0))
                c.setFillColor(HexColor(C["grey"] if hdr else C["ink"]))
                c.drawString(x + 1 * mm, y - 4.5 * mm, txt)
                x0, sw = x + w * 0.50, w * 0.50 / 4
                for i, v in enumerate(werte):
                    c.drawRightString(x0 + (i + 1) * sw - 1 * mm, y - 4.5 * mm, v)
                y -= rh
                c.setStrokeColor(HexColor(C["line"])); c.setLineWidth(0.5); c.line(x, y + 0.6 * mm, x + w, y + 0.6 * mm)
                continue
            if lab == "__h__":
                c.setFont("F-B", 9); c.setFillColor(HexColor(C["dark"]))
                c.drawString(x, y - 4.6 * mm, val)
                y -= rh
                c.setStrokeColor(HexColor(C["dark"])); c.setLineWidth(0.8); c.line(x, y + 0.6 * mm, x + w, y + 0.6 * mm)
                continue
            bold = lab.startswith("**")
            lab = lab.strip("*")
            c.setFont("F-B" if bold else "F", size); c.setFillColor(HexColor(C["ink"]))
            c.drawString(x + 1 * mm, y - 4.5 * mm, lab)
            c.drawRightString(x + w - 1 * mm, y - 4.5 * mm, val)
            y -= rh
            c.setStrokeColor(HexColor(C["line"])); c.setLineWidth(0.5); c.line(x, y + 0.6 * mm, x + w, y + 0.6 * mm)
        return y_top - y

    def callout(self, x, y_top, w, text, farbe=C["amber"], fill=C["amber_pale"], titel=None):
        st = S(9, C["ink"])
        inner = (f"<b>{titel}</b><br/>" if titel else "") + text
        p = Paragraph(inner, st)
        _, h = p.wrap(w - 10 * mm, 1000)
        rrect(self.c, x, y_top - h - 7 * mm, w, h + 7 * mm, 3 * mm, fill=fill)
        rrect(self.c, x, y_top - h - 7 * mm, 1.4 * mm, h + 7 * mm, 0.7 * mm, fill=farbe)
        p.drawOn(self.c, x + 6 * mm, y_top - 3.5 * mm - h)
        return h + 7 * mm


# =============================================================================
# 7) Texte
# =============================================================================
# Platzhalter aus der Vorlage (kunde_vorlage.json). Nicht ausgefüllt = fehlt.
VORLAGE_PLATZHALTER = {"firma auftraggeber", "firma/auftraggeber", "vorname name", "strasse nr.", "plz ort", "projektname",
                       "strasse nr., plz ort", "tt.mm.jjjj", "standort", "funktion",
                       # englische Vorlage
                       "company/client", "company", "first last", "street no.", "postcode city", "project name",
                       "street no., postcode city", "dd.mm.yyyy", "site", "function"}

# Englische Schlüssel der Kunden-JSON (Vorlage ab 12/2026) -> interne deutsche Schlüssel, je Abschnitt
_JSON_KEYS = {
    None: {"customer": "kunde", "project": "projekt", "report_date": "bericht_datum", "contact": "kontakt",
           "texts": "texte", "investment_chf": "investition_chf", "sensitivity_range_pct": "sensitivitaet_bereich_pct",
           "sensitivity_scenarios_pct": "sensitivitaet_szenarien_pct", "target_return_pct": "ziel_kapitalverzinsung_pct",
           "max_power_kw": "max_leistung_kw", "monthly_peaks_without_kw": "monatsspitzen_ohne_kw",
           "monthly_peaks_with_kw": "monatsspitzen_mit_kw", "language": "report_language"},
    "kunde": {"company": "firma", "contact_person": "kontaktperson", "address": "adresse"},
    "projekt": {"name": "bezeichnung", "site": "standort", "additional": "zusatz"},
    "kontakt": {"function": "funktion", "phone": "telefon"},
    "texte": {"conclusion": "fazit", "not_assessed": "nicht_bewertet"},
}


def kunden_json_deutsch(d: dict) -> dict:
    """Englische Schlüssel der Kunden-JSON auf die internen deutschen Schlüssel abbilden
    (deutsche JSON-Dateien älterer Projekte bleiben unverändert)."""
    if not isinstance(d, dict):
        return d
    out = {}
    for k_, v in d.items():
        k2 = _JSON_KEYS[None].get(k_, k_)
        if isinstance(v, dict) and k2 in _JSON_KEYS:
            v = {_JSON_KEYS[k2].get(kk, kk): vv for kk, vv in v.items()}
        out[k2] = v
    return out


def bereinige_kundendaten(o):
    """Entfernt eckige Klammern um ausgefüllte Werte ("[Muster AG]" -> "Muster AG") und
    setzt leere bzw. nicht ausgefüllte Vorlagen-Platzhalter auf None."""
    if isinstance(o, dict):
        return {k: (v if k.startswith("_") else bereinige_kundendaten(v)) for k, v in o.items()}
    if isinstance(o, list):
        return [v for v in (bereinige_kundendaten(x) for x in o) if v is not None]
    if isinstance(o, str):
        t_ = o.strip()
        m = re.fullmatch(r"\[(.*)\]", t_)
        if m:
            t_ = m.group(1).strip()
        if t_.lower() in VORLAGE_PLATZHALTER:
            return None
        return t_ or None
    return o


def lade_kunden_json(pfad):
    """Liest die Kunden-JSON tolerant: typografische Anführungszeichen und überzählige
    Kommas vor } oder ] werden korrigiert. Bei anderen Fehlern klare Meldung mit Zeile.
    Englische Schlüssel (Vorlage ab 12/2026) werden auf die internen Schlüssel abgebildet."""
    roh = Path(pfad).read_text(encoding="utf-8-sig")
    text = (roh.replace("“", '"').replace("”", '"').replace("„", '"')
               .replace("«", '"').replace("»", '"'))
    text = re.sub(r",(\s*[}\]])", r"\1", text)
    try:
        return kunden_json_deutsch(json.loads(text))
    except json.JSONDecodeError as e:
        zeilen = roh.splitlines()
        z = zeilen[e.lineno - 1] if 0 < e.lineno <= len(zeilen) else ""
        vorher = zeilen[e.lineno - 2] if e.lineno >= 2 else ""
        raise SystemExit(
            f"\n[ERROR] Customer JSON is not valid: {pfad}\n"
            f"        Line {e.lineno}: {e.msg}\n"
            f"          {e.lineno - 1:>3} | {vorher}\n"
            f"          {e.lineno:>3} | {z}\n"
            "        Common causes: missing comma at the end of a line, field name without \"\", "
            "missing quotation mark.")


def auftraggeber(kunde):
    return (kunde.get("kunde") or {}).get("firma")


def standort(kunde):
    return (kunde.get("projekt") or {}).get("standort")


def projekt(kunde):
    return (kunde.get("projekt") or {}).get("bezeichnung")


def am_standort(kunde):
    """'am Standort X' bzw. 'am untersuchten Standort', falls nicht angegeben."""
    if standort(kunde):
        return t(f"am Standort {standort(kunde)}", f"sur le site {standort(kunde)}")
    return t("am untersuchten Standort", "sur le site étudié")


def quartalspreise(txt):
    """'Q1=0.216 / Q2=0.197 / ...' -> [21.6, 19.7, ...] Rp/kWh (None, falls anderes Format)."""
    v = re.findall(r"Q\d\s*=\s*([\d.]+)", txt or "")
    return [float(x) * 100 for x in v] if len(v) == 4 else None


MONATE = ["Januar", "Februar", "März", "April", "Mai", "Juni", "Juli", "August", "September", "Oktober",
          "November", "Dezember"]
MOIS = ["janvier", "février", "mars", "avril", "mai", "juin", "juillet", "août", "septembre", "octobre",
        "novembre", "décembre"]


def periode(b):
    """Analysierter Zeitraum aus dem Bericht.
    bez:    '2025' bzw. 'Juli 2025 bis Juni 2026'      (FR: 'juillet 2025 à juin 2026')
    kurz:   '2025' bzw. '07/2025–06/2026'
    phrase: 'des Jahres 2025' bzw. 'von Juli 2025 bis Juni 2026'
            (FR: 'de l’année 2025' bzw. 'de juillet 2025 à juin 2026')"""
    jahr_phrase = lambda j: t(f"des Jahres {j}", f"de l’année {j}")
    try:
        v = pd.to_datetime(b.get("zeitraum_von"), dayfirst=True)
        z = pd.to_datetime(b.get("zeitraum_bis"), dayfirst=True)
    except Exception:
        j = (b.get("zeitraum_von") or "")[-4:]
        return dict(bez=j, kurz=j, phrase=jahr_phrase(j))
    if v.year == z.year and (v.month, v.day) == (1, 1) and (z.month, z.day) == (12, 31):
        return dict(bez=str(v.year), kurz=str(v.year), phrase=jahr_phrase(v.year))
    if SPRACHE == "FR":
        bez = f"{MOIS[v.month - 1]} {v.year} à {MOIS[z.month - 1]} {z.year}"
        phrase = f"de {bez}"
    else:
        bez = f"{MONATE[v.month - 1]} {v.year} bis {MONATE[z.month - 1]} {z.year}"
        phrase = f"von {bez}"
    return dict(bez=bez, kurz=f"{v.month:02d}/{v.year}–{z.month:02d}/{z.year}", phrase=phrase)


def ganzjahr(b):
    try:
        v = pd.to_datetime(b.get("zeitraum_von"), dayfirst=True)
        z = pd.to_datetime(b.get("zeitraum_bis"), dayfirst=True)
        return (z - v).days >= 360
    except Exception:
        return True


def wirkung_relevant(b):
    """Kapitel 'Wirkung am Standort' nur mit Verbraucher (Lastgang). Ohne Lastgang wirkt die
    Batterie rein wirtschaftlich (Einspeisezeitpunkt, SRL) -> steht im Kapitel Wirtschaftlichkeit."""
    return last_da(b)


def pv_da(b):
    return (b.get("pv_kwp") or 0) > 0


def last_da(b):
    return (b.get("last_mwh") or 0) > 0


def rueckliefer_text(schema, fixtarif=None, floor=None):
    """Kundenverständliche Bezeichnung des Rückliefer-Schemas."""
    sch = (schema or "").strip().lower()
    if sch in ("fixtarif", "fixed_tariff"):
        if not fixtarif:
            return t("keine Vergütung (0 Rp/kWh)", "aucune rétribution (0 Rp/kWh)")
        return t(f"Fixtarif {num(fixtarif * 100, 1)} Rp/kWh", f"tarif fixe {num(fixtarif * 100, 1)} Rp/kWh")
    if sch == "spot":
        return t("Spotpreis", "prix spot")
    if sch == "rmp":
        return t("Referenz-Marktpreis (RMP)", "prix de marché de référence (PMR)")
    if sch == "rmp_floor":
        if floor:
            return t(f"RMP, mind. {num(floor * 100, 1)} Rp/kWh", f"PMR, min. {num(floor * 100, 1)} Rp/kWh")
        return t("RMP mit Mindestpreis", "PMR avec prix minimum")
    return schema or "–"


NETZ_DEFAULT_KW = 5000.0   # Platzhalter in den Inputs-Vorlagen = "keine Begrenzung"


def netzanschluss_text(b):
    """Netzanschluss für Seite 2: '250 kW / 200 kW' (Bezug / Einspeisung), 'nicht einschränkend' beim
    Vorlagen-Standardwert (5'000 kW = keine Begrenzung) bzw. wenn keine Grenze angegeben ist."""
    werte = [_f(w) for w in re.findall(r"[\d'’.,]+(?=\s*kW)", b.get("netz_standort") or "")]
    einsp, bezug = (werte[0], werte[1]) if len(werte) >= 2 else (NETZ_DEFAULT_KW, NETZ_DEFAULT_KW)
    txt = lambda v: t("nicht einschränkend", "non limitant") if abs(v - NETZ_DEFAULT_KW) < 1e-6 else f"{num(v)} kW"
    return f"{txt(bezug)} / {txt(einsp)}"


def netz_zulaessig(kw):
    """Netz-Grenze der Batterie als Text: nicht zulässig / zulässig / zulässig bis X kW."""
    if kw is None or abs(kw - NETZ_DEFAULT_KW) < 1e-6:
        return t("zulässig", "autorisé")
    if kw <= 1e-6:
        return t("nicht zulässig", "non autorisé")
    return t(f"zulässig bis {num(kw)} kW", f"autorisé jusqu’à {num(kw)} kW")


def bezug_moeglich(b):
    """Netzbezug am Standort zulässig? (Netz-Grenzen Standort: Einspeisung / Bezug)."""
    werte = re.findall(r"[\d'’.,]+(?=\s*kW)", b.get("netz_standort") or "")
    return _f(werte[1]) > 0 if len(werte) >= 2 else True


def peak_relevant(b):
    """Lastspitzen/Peak-Shaving sind nur ein Thema, wenn die Batterie hinter dem Zähler eines
    Verbrauchers sitzt (Lastgang), ein Leistungspreis gilt und Netzbezug zulässig ist."""
    return last_da(b) and bool(b.get("leistungspreis")) and bezug_moeglich(b)


def werte_rp(txt):
    """'Q1=0.120 / ... CHF/kWh' oder '0.090 CHF/kWh' -> Liste in Rp/kWh (None, falls leer)."""
    if not txt:
        return None
    q = quartalspreise(txt)
    if q:
        return q
    zahlen = re.findall(r"=?\s*(-?\d+(?:\.\d+)?)", txt)
    return [float(z) * 100 for z in zahlen] or None


def rp() -> str:
    """Rappen pro kWh, in beiden Sprachen "Rp/kWh" (Schweiz)."""
    return t("Rp/kWh", "Rp/kWh")


def jahre(x, dec=1) -> str:
    return f"{num(x, dec)} " + t("Jahren", "ans")


def und_liste(teile, und=None) -> str:
    """['a', 'b', 'c'] -> 'a, b und c' (FR: 'a, b et c')."""
    und = und or t("und", "et")
    teile = list(teile)
    if len(teile) <= 1:
        return "".join(teile)
    return ", ".join(teile[:-1]) + f" {und} " + teile[-1]


_TAGE_FR = {"Mo": "lu", "Di": "ma", "Mi": "me", "Do": "je", "Fr": "ve", "Sa": "sa", "So": "di"}


def ht_zeiten_text(b):
    """'Mo–Fr, 07:00–13:00' aus dem Bericht; französisch 'lu–ve, 07:00–13:00'."""
    tage, fenster = b.get("ht_tage") or "", b.get("ht_fenster") or ""
    if SPRACHE == "FR":
        tage = re.sub(r"\b(Mo|Di|Mi|Do|Fr|Sa|So)\b", lambda m: _TAGE_FR[m.group(1)], tage)
        tage = tage.replace("keine (nur NT)", "aucun (TB uniquement)")
    return ", ".join(x for x in (tage, fenster) if x)


def cfg_label(row):
    return f"{num(row.kapazitaet_kwh)} kWh / {num(row.leistung_kw)} kW"


def text_summary(b, k, sz, kunde):
    items = sorted(k.module.items(), key=lambda x: -x[1])
    top = [(n, k.anteile[n]) for n, v in items if v > 0][:3]
    namen = {"SRL": t("der Vermarktung von Sekundärregelleistung (SRL)", "la commercialisation de réglage secondaire (SRL)"),
             "Peak-Shaving": t("Peak-Shaving", "l’écrêtage des pointes"),
             "Eigenverbrauchsoptimierung": t("der Optimierung des Eigenverbrauchs", "l’optimisation de l’autoconsommation"),
             "Bezugskostenoptimierung": t("der Senkung der Bezugskosten", "la réduction des coûts de soutirage"),
             "Einspeiseoptimierung": t("der Einspeiseoptimierung", "l’optimisation de l’injection"),
             "Arbitrage": t("Arbitrage", "l’arbitrage"),
             "Netzentgelt Speicher": t("der Rückerstattung des Netzentgelts", "le remboursement du timbre réseau")}
    jahr = periode(b)["bez"]
    anlage = f"<b>{num(b['bat_kw'])} kW / {num(b['bat_kwh'])} kWh</b>"
    if SPRACHE == "FR":
        s = (f"Sur mandat de <b>{auftraggeber(kunde)}</b>, un" if auftraggeber(kunde) else "Un")
        s += f" stockage par batterie de {anlage} a été simulé"
        if projekt(kunde):
            s += f" pour le projet {projekt(kunde)}"
        if standort(kunde):
            s += " " + am_standort(kunde)
        s += (f" sur une année d’exploitation complète ({jahr}). " if ganzjahr(b) else f" sur la période {jahr}. ")
        s += (f"Le stockage génère un revenu opérationnel de <b>{chf(k.op_ertrag)}</b> par an. "
              f"Après déduction du financement, de l’entretien et de la dégradation, il reste un bénéfice net de "
              f"<b>{chf(b['netto'])}</b> par an. L’investissement est amorti en <b>{jahre(b['amortisationsdauer_j'])}</b> "
              f"environ. ")
        if top:
            s += f"La majeure partie du revenu provient de {namen[top[0][0]]} ({top[0][1]:.0f} %)"
            if len(top) > 1:
                s += ", suivie de " + " et ".join(f"{namen[n]} ({a:.0f} %)" for n, a in top[1:])
            s += "."
    else:
        teile = [f"Im Auftrag von <b>{auftraggeber(kunde)}</b> wurde" if auftraggeber(kunde) else "Es wurde"]
        if projekt(kunde):
            teile.append(f"für das Projekt {projekt(kunde)}")
        if standort(kunde):
            teile.append(am_standort(kunde))
        s = (" ".join(teile) + f" ein Batteriespeicher mit {anlage} "
             + (f"über ein ganzes Betriebsjahr ({jahr})" if ganzjahr(b) else f"über den Zeitraum {jahr}")
             + " simuliert. "
             f"Der Speicher erwirtschaftet einen operativen Ertrag von <b>{chf(k.op_ertrag)}</b> pro Jahr. "
             f"Nach Abzug von Finanzierung, Unterhalt und Degradation verbleibt ein Nettogewinn von "
             f"<b>{chf(b['netto'])}</b> pro Jahr. Die Investition ist nach rund <b>{jahre(b['amortisationsdauer_j'])}</b> "
             f"amortisiert. ")
        if top:
            s += f"Der grösste Teil des Ertrags stammt aus {namen[top[0][0]]} ({top[0][1]:.0f} %)"
            if len(top) > 1:
                s += ", gefolgt von " + " und ".join(f"{namen[n]} ({a:.0f} %)" for n, a in top[1:])
            s += "."
    if sz is not None:
        R, E = sz["best_roi"], sz["best_net"]
        ziel = f"{sz['ziel_roi'] or 0:g}"
        netz = (t(f", die grösste Variante innerhalb des Netzanschlusses von {num(sz['p_max'])} kW",
                  f", la plus grande variante compatible avec le raccordement de {num(sz['p_max'])} kW")
                if sz["netz_am_rand"] else "")
        s += t(f"<br/><br/>Die Grössenanalyse über {len(sz['df'])} Varianten zeigt: ",
               f"<br/><br/>L’analyse de dimensionnement portant sur {len(sz['df'])} variantes montre que ")
        if sz["r_gleich_e"]:
            s += t(f"Die Variante <b>{cfg_label(E)}</b> erzielt sowohl die höchste Kapitalverzinsung "
                   f"({E.roi_pct:.0f} %) als auch den höchsten Nettogewinn ({chf(E.netto_chf)}/Jahr){netz}.",
                   f"la variante <b>{cfg_label(E)}</b> obtient à la fois le meilleur rendement du capital "
                   f"({E.roi_pct:.0f} %) et le bénéfice net le plus élevé ({chf(E.netto_chf)}/an){netz}.")
        else:
            s += t(f"Die höchste Kapitalverzinsung erzielt die Variante {cfg_label(R)} ({R.roi_pct:.0f} %), "
                   f"den höchsten Nettogewinn die Variante {cfg_label(E)} ({chf(E.netto_chf)}/Jahr){netz}.",
                   f"la variante {cfg_label(R)} offre le meilleur rendement du capital ({R.roi_pct:.0f} %) et "
                   f"la variante {cfg_label(E)} le bénéfice net le plus élevé ({chf(E.netto_chf)}/an){netz}.")
            if sz["a_gleich_e"]:
                s += t(f" Diese erreicht zugleich mindestens {ziel} % Verzinsung und ist damit auch die ausgewogene Lösung.",
                       f" Celle-ci atteint en outre un rendement d’au moins {ziel} % et constitue donc aussi la "
                       "solution équilibrée.")
            elif sz["ziel_erreicht"] and not sz["a_gleich_r"]:
                s += t(f" Als ausgewogene Lösung bietet sich <b>{cfg_label(sz['ausgewogen'])}</b> an.",
                       f" La variante <b>{cfg_label(sz['ausgewogen'])}</b> représente une solution équilibrée.")
        if not sz["ziel_erreicht"]:
            s += t(f" Die Zielrendite von {ziel} % erreicht keine der untersuchten Varianten.",
                   f" Aucune des variantes étudiées n’atteint le rendement cible de {ziel} %.")
    return s


def text_ertragsstruktur(b, k, kunde):
    """Neutraler Hinweis zur Ertragsstruktur (Titelseite)."""
    if k.srl <= 0:
        return None
    lo, _ = kunde.get("sensitivitaet_bereich_pct", [-50, 50])
    net_lo, pb_lo, _ = szenario(b, k, lo)
    kap = f"{5 if wirkung_relevant(b) else 4:02d}"
    if SPRACHE == "FR":
        s = (f"Avec {k.anteile['SRL']:.0f} %, la commercialisation de réglage secondaire représente la plus grande part "
             "du revenu. ")
        if net_lo > 0:
            s += (f"Même si les revenus SRL sont inférieurs de {abs(lo):.0f} % à ceux de la période analysée, le "
                  f"stockage reste rentable avec {chf(net_lo)} par an. ")
        s += f"Le chapitre {kap} montre l’effet de différents niveaux de prix sur le bénéfice et l’amortissement."
        return s
    s = (f"Mit {k.anteile['SRL']:.0f} % trägt die Vermarktung von Sekundärregelleistung den grössten Teil des "
         f"Ertrags. ")
    if net_lo > 0:
        s += (f"Auch wenn die SRL-Erlöse {abs(lo):.0f} % tiefer liegen als im analysierten Zeitraum, bleibt der Speicher mit "
              f"{chf(net_lo)} pro Jahr wirtschaftlich. ")
    s += f"Kapitel {kap} zeigt die Wirkung unterschiedlicher Preisniveaus auf Gewinn und Amortisation."
    return s


# =============================================================================
# 8) Seiten
# =============================================================================
def seite_titel(d: Doc, b, k, sz, ch):
    c, kunde = d.c, d.kunde
    band = 88 * mm
    c.setFillColor(HexColor(C["dark"])); c.rect(0, H - band, W, band, fill=1, stroke=0)
    # dekorative Kreise
    c.saveState()
    pth = c.beginPath(); pth.rect(0, H - band, W, band); c.clipPath(pth, stroke=0, fill=0)
    for (cx, cy, r, a) in [(W - 25 * mm, H - 20 * mm, 70 * mm, 0.10), (W - 5 * mm, H - 95 * mm, 45 * mm, 0.08),
                           (W - 75 * mm, H - 110 * mm, 30 * mm, 0.06)]:
        c.setFillColor(HexColor(C["mid"])); c.setFillAlpha(a); c.circle(cx, cy, r, fill=1, stroke=0)
    c.restoreState()
    logo = ASSETS / "fleco_logo_rund.png"
    c.setFillColor(white); c.circle(W - M - 15 * mm, H - 27 * mm, 16.5 * mm, fill=1, stroke=0)
    if logo.exists():
        c.drawImage(ImageReader(str(logo)), W - M - 30 * mm, H - 42 * mm, 30 * mm, 30 * mm, mask="auto")
    c.setFillColor(HexColor(C["light"])); c.setFont("F-B", 9)
    c.drawString(M, H - 30 * mm, t("WIRTSCHAFTLICHKEITSANALYSE", "ANALYSE DE RENTABILITÉ"))
    c.setFillColor(white); c.setFont("F-B", 32)
    c.drawString(M, H - 45 * mm, t("Batteriespeicher", "Stockage par batterie"))
    c.setFont("F", 14)
    c.drawString(M, H - 54 * mm, (t("Projekt ", "Projet ") + f"{projekt(kunde)}  ·  " if projekt(kunde) else "")
                 + f"{num(b['bat_kw'])} kW / {num(b['bat_kwh'])} kWh")
    # Meta-Zeile: nur ausgefüllte Angaben, gleichmässig verteilt
    meta = [(lab, val) for lab, val in (("Auftraggeber", auftraggeber(kunde)), ("Projekt", projekt(kunde)),
                                        ("Standort", standort(kunde)), ("Datum", kunde.get("bericht_datum")))
            if val]
    breiten = {"Auftraggeber": 50, "Projekt": 36, "Standort": 52, "Datum": 30}
    meta_fr = {"Auftraggeber": "Mandant", "Projekt": "Projet", "Standort": "Site", "Datum": "Date"}
    x = M
    for lab, val in meta:
        c.setFont("F", 7.5); c.setFillColor(HexColor(C["light"]))
        c.drawString(x, H - 68 * mm, t(lab, meta_fr[lab]).upper())
        c.setFont("F-B", 10); c.setFillColor(white); c.drawString(x, H - 74 * mm, val)
        x += max(breiten[lab] * mm, pdfmetrics.stringWidth(val, "F-B", 10) + 8 * mm)

    y = H - band - 10 * mm
    y = d.h2(t("Auf einen Blick", "En bref"), y)
    gap = 4 * mm
    tw = (CW - 3 * gap) / 4
    tiles = [(num(b["netto"]), t("CHF/J.", "CHF/an"), t("Nettogewinn", "Bénéfice net"), C["dark"]),
             (num(b["amortisationsdauer_j"], 1), t("Jahre", "ans"), t("Amortisation", "Amortissement"), C["dark"]),
             (num(b["kapitalverzinsung_pct"], 1), "%", t("Kapitalverzinsung", "Rendement du capital"), C["dark"]),
             (num(k.op_ertrag), t("CHF/J.", "CHF/an"), t("Operativer Ertrag", "Revenu opérationnel"), C["green"])]
    for i, (v, u, l, f) in enumerate(tiles):
        d.kpi(M + i * (tw + gap), y, tw, 22 * mm, v, u, l, f)
    y -= 29 * mm
    y -= para(c, text_summary(b, k, sz, kunde), M, y, CW, S(9.6)) + 5 * mm
    y = d.h2(t("Ertrag nach Anwendung", "Revenu par application"), y)
    y -= img(c, ch["donut"], M, y, CW) + 4 * mm
    r = text_ertragsstruktur(b, k, kunde)
    if r and y > 44 * mm:
        d.callout(M, y, CW, r, titel=t("Ertragsstruktur", "Structure des revenus"), farbe=C["mid"], fill=C["pale"])


def seite_ausgangslage(d: Doc, b, k, ch, y=None):
    c, kunde = d.c, d.kunde
    y = d.kapitel(t("Ausgangslage & System", "Situation initiale & système"), y)
    # Auftrag & Objekt
    colw = (CW - 8 * mm) / 2
    adr = (kunde.get("kunde") or {}).get("adresse") or []
    kp = (kunde.get("kunde") or {}).get("kontaktperson")
    links = [("__h__", t("Auftraggeber", "Mandant"))]
    if auftraggeber(kunde):
        links.append((t("Firma", "Entreprise"), auftraggeber(kunde)))
    if kp:
        links.append((t("Ansprechperson", "Interlocuteur"), kp))
    if adr:
        links.append((t("Adresse", "Adresse"), ", ".join(adr)))
    rechts = [("__h__", t("Objekt", "Objet"))]
    rechts += [(lab, v) for lab, v in ((t("Projekt", "Projet"), projekt(kunde)), (t("Standort", "Site"), standort(kunde)))
               if v]
    rechts += [(k_, v_) for k_, v_ in ((kunde.get("projekt") or {}).get("zusatz") or {}).items() if v_]
    if len(links) > 1 or len(rechts) > 1:   # Block nur zeigen, wenn es etwas anzuzeigen gibt
        h1 = d.tabelle(M, y, colw, links) if len(links) > 1 else 0
        h2 = d.tabelle(M + colw + 8 * mm, y, colw, rechts) if len(rechts) > 1 else 0
        y -= max(h1, h2) + 6 * mm

    effekte = [t("Energiekosten", "les coûts d’énergie")] if last_da(b) else []
    if peak_relevant(b):
        effekte.append(t("Lastspitzen", "les pointes de charge"))
    effekte.append(t("zusätzliche Markterlöse", "des revenus de marché supplémentaires"))
    effekte_txt = und_liste(effekte)
    grundlage = []
    if last_da(b):
        grundlage.append(t(f"der Lastgang mit einem Jahresverbrauch von {num(b['last_mwh'], 1)} MWh",
                           f"la courbe de charge avec une consommation annuelle de {num(b['last_mwh'], 1)} MWh"))
    if pv_da(b):
        grundlage.append(t(f"die bestehende PV-Anlage mit {num(b['pv_kwp'])} kWp",
                           f"l’installation PV existante de {num(b['pv_kwp'])} kWp"))
    if SPRACHE == "FR":
        txt = f"L’étude examine l’effet d’un stockage par batterie {am_standort(kunde)} sur {effekte_txt}. "
        if grundlage:
            txt += "Elle se base sur " + " ainsi que ".join(grundlage) + ". "
        txt += (f"L’exploitation <b>sans</b> et <b>avec</b> batterie est comparée sur la période du "
                f"{b['zeitraum_von']} au {b['zeitraum_bis']}.")
    else:
        txt = f"Untersucht wird, wie sich ein Batteriespeicher {am_standort(kunde)} auf {effekte_txt} auswirkt. "
        if grundlage:
            txt += "Grundlage ist " + " sowie ".join(grundlage) + ". "
        txt += (f"Verglichen wird der Betrieb <b>ohne</b> und <b>mit</b> Batteriespeicher über den Zeitraum "
                f"{b['zeitraum_von']} bis {b['zeitraum_bis']}.")
    y -= para(c, txt, M, y, CW, S(9.4)) + 3 * mm
    y -= img(c, ch["schema"], M + 16 * mm, y, CW - 32 * mm) + 4 * mm

    ht, nt = quartalspreise(b.get("ht_preis")), quartalspreise(b.get("nt_preis"))
    # Verbrauch / Last (links) und PV-Anlage (rechts, über der Batterie) getrennt
    left = [("__h__", t("Verbrauch / Last", "Consommation / charge"))]
    left.append((t("Jahresverbrauch", "Consommation annuelle"),
                 f"{num(b['last_mwh'], 1)} MWh" if last_da(b) else t("kein Lastgang", "pas de courbe de charge")))
    zeitraum_ist_jahr = periode(b)["kurz"] == periode(b)["bez"]
    left.append((t("Referenzjahr", "Année de référence") if zeitraum_ist_jahr
                 else t("Referenzzeitraum", "Période de référence"), periode(b)["kurz"]))
    pv_zeilen = [("__h__", t("PV-Anlage", "Installation PV"))]
    if pv_da(b):
        pv_zeilen.append((t("Leistung (DC)", "Puissance (DC)"), f"{num(b['pv_kwp'], 1)} kWp"))
        quelle = (b.get("pv_profil") or "").lower()
        if quelle.startswith("standortprofil"):
            m = re.search(r"MeteoSwiss\s+(\w+)\s*\((\d+)\s*km\)", b["pv_profil"])
            pv_zeilen.append((t("Erzeugungsprofil", "Profil de production"),
                              t(f"berechnet, Wetterstation {m.group(1)} ({m.group(2)} km)",
                                f"calculé, station météo {m.group(1)} ({m.group(2)} km)") if m
                              else t("berechnet aus MeteoSwiss-Messdaten", "calculé à partir des mesures MeteoSwiss")))
        elif quelle.startswith("messprofil"):
            pv_zeilen.append((t("Erzeugungsprofil", "Profil de production"), t("gemessen", "mesuré")))
        abregelung = (b.get("pv_abschaltung_neg") or "").lower() in ("ja", "yes")
        pv_zeilen.append((t("Abregelung bei negativen Preisen", "Bridage en cas de prix négatifs"),
                          t("ja", "oui") if abregelung else t("nein", "non")))
    else:
        pv_zeilen.append((t("PV-Anlage", "Installation PV"), t("keine", "aucune")))
    schema = (b.get("tarifschema") or "").upper()
    tarifname = {"HT_NT": t("Hoch-/Niedertarif", "Tarif haut/bas"), "SPOT": t("Spotpreis (dynamisch)", "Prix spot (dynamique)"),
                 "ZEITREIHEN": t("Zeitreihe (individuell)", "Série temporelle (individuelle)")}.get(
        schema, b.get("tarifschema") or "–")
    na_bezug, na_einsp = netzanschluss_text(b).split(" / ")
    left += [("__h__", t("Netzanschluss", "Raccordement au réseau")), (t("Bezug", "Soutirage"), na_bezug),
             (t("Einspeisung", "Injection"), na_einsp)]
    left.append(("__h__", t("Tarife", "Tarifs")))
    if b.get("tarifschema"):
        left.append((t("Tarifmodell", "Modèle tarifaire"), tarifname))
    if schema == "HT_NT":
        left.append((t("Hochtarif-Zeiten", "Heures de tarif haut"), ht_zeiten_text(b)))
    abg_ht, abg_nt = werte_rp(b.get("abgaben_ht")), werte_rp(b.get("abgaben_nt"))
    if schema == "HT_NT" and ht and nt:
        left += [("__qh__", (t("Preise in Rp/kWh", "Prix en Rp/kWh"), ["Q1", "Q2", "Q3", "Q4"]
                             if SPRACHE != "FR" else ["T1", "T2", "T3", "T4"])),
                 ("__q__", (t("Energie HT", "Énergie TH"), [num(v, 1) for v in ht])),
                 ("__q__", (t("Energie NT", "Énergie TB"), [num(v, 1) for v in nt]))]
    elif schema == "HT_NT" and b.get("ht_preis"):
        left += [(t("Energiepreis HT", "Prix de l’énergie TH"), b.get("ht_preis")),
                 (t("Energiepreis NT", "Prix de l’énergie TB"), b.get("nt_preis") or "–")]
    if abg_ht or abg_nt:
        abg_ht, abg_nt = abg_ht or abg_nt, abg_nt or abg_ht
        if schema == "HT_NT" and ht and len(abg_ht) == 4 and len(abg_nt) == 4:
            left += [("__q__", (t("Netz + Abgaben HT", "Réseau + taxes TH"), [num(v, 1) for v in abg_ht])),
                     ("__q__", (t("Netz + Abgaben NT", "Réseau + taxes TB"), [num(v, 1) for v in abg_nt]))]
        else:
            txt_ht = " / ".join(num(v, 1) for v in abg_ht)
            txt_nt = " / ".join(num(v, 1) for v in abg_nt)
            left.append((t("Netz + Abgaben (HT | NT)", "Réseau + taxes (TH | TB)"),
                         f"{txt_ht} | {txt_nt} {rp()}" if txt_ht != txt_nt else f"{txt_ht} {rp()}"))
    if b.get("netzentgelt"):
        ne = b["netzentgelt"].lower()
        left.append((MODUL_LANG["Netzentgelt Speicher"],
                     t("Rückerstattung", "remboursement") if "rückerstattung" in ne
                     else t("befreit", "exonéré") if "befreit" in ne
                     else t(b["netzentgelt"], "aucun") if ne.startswith("kein") else b["netzentgelt"]))
    if peak_relevant(b):
        left.append((t("Leistungspreis", "Prix de la puissance"),
                     f"{num(b['leistungspreis'], 2)} " + t("CHF/kW/Monat", "CHF/kW/mois")))
    if pv_da(b):
        left.append((t("Rücklieferung PV", "Injection PV"),
                     rueckliefer_text(b.get("pv_schema"), b.get("pv_fixtarif"), b.get("pv_floor"))))
    left.append((t("Rücklieferung Batterie", "Injection batterie"),
                 rueckliefer_text(b.get("bat_schema"), b.get("bat_fixtarif"))))
    right = pv_zeilen + [("__h__", t("Batteriespeicher", "Stockage par batterie")),
             (t("Leistung", "Puissance"), f"{num(b['bat_kw'])} kW"),
             (t("Kapazität", "Capacité"), f"{num(b['bat_kwh'])} kWh"),
             (t("C-Rate", "Taux C"), f"{b['bat_kw'] / b['bat_kwh']:.2g}C"),
             (t("Wirkungsgrad (Zyklus)", "Rendement (cycle)"), f"{num(b['rte_pct'], 1)} %"),
             (t("Nutzbarer Ladezustand", "État de charge utilisable"), f"{num(b['soc_min'])} – {num(b['soc_max'])} %"),
             (t("Netz: Laden / Einspeisung", "Réseau : charge / injection"),
              f"{netz_zulaessig(b.get('bat_bezug_kw'))} / {netz_zulaessig(b.get('bat_einspeisung_kw'))}"),
             ("__h__", t("Investition & Finanzierung", "Investissement & financement")),
             (t("Investition", "Investissement") + (t(" (Annahme)", " (hypothèse)") if k.investition_abgeleitet else ""),
              t("ca. ", "env. ") + chf(round(k.investition, -2)) if k.investition_abgeleitet and not b.get("investition_bericht")
              else chf(k.investition)),
             (t("Kapitalzins", "Taux d’intérêt"), f"{num(b['kapitalzins_pct'], 1)} % " + t("p.a.", "par an")),
             (t("Nutzungsdauer", "Durée d’utilisation"),
              f"{num(k.lebensdauer_j)} " + t("Jahre", "ans") if k.lebensdauer_j else "–")]
    # Zeilenhöhe so wählen, dass beide Tabellen über der Fusszeile enden (max. 6.4 mm, min. 5.4 mm)
    rh = max(5.4 * mm, min(6.4 * mm, (y - Doc.BOTTOM - 2 * mm) / max(len(left), len(right))))
    h1 = d.tabelle(M, y, colw, left, rh=rh)
    h2 = d.tabelle(M + colw + 8 * mm, y, colw, right, rh=rh)
    return y - max(h1, h2)


def datengrundlage_text(b):
    teile = []
    if last_da(b) and pv_da(b):
        teile.append(t("Lastgang des Verbrauchs und PV-Produktion", "Courbe de charge de la consommation et production PV"))
    elif last_da(b):
        teile.append(t("Lastgang des Verbrauchs", "Courbe de charge de la consommation"))
    elif pv_da(b):
        teile.append(t("PV-Produktion", "Production PV"))
    schema = (b.get("tarifschema") or "").upper()
    tarif = {"HT_NT": t("Hoch-/Niedertarif", "tarif haut/bas"),
             "SPOT": t("dynamischer Spotpreis-Tarif", "tarif dynamique au prix spot")}.get(
        schema, t("Stromtarif", "tarif d’électricité"))
    if b.get("tarifschema"):
        teile.append(tarif + (t(" und Leistungspreis", " et prix de la puissance") if peak_relevant(b) else ""))
    teile.append(t("Preise für die Rücklieferung", "prix de reprise de l’injection"))
    teile.append(t("SRL-Marktpreise des analysierten Zeitraums", "prix de marché SRL de la période analysée"))
    return ", ".join(teile[:-1]) + t(" sowie ", " ainsi que ") + teile[-1] + "."


def seite_methodik(d: Doc, b, k, y=None):
    c = d.c
    y = d.kapitel(t("Methodik & Vermarktungsmöglichkeiten", "Méthode & possibilités de commercialisation"), y)
    schritte = [
        ("1", t("Datengrundlage", "Données de base"), datengrundlage_text(b)),
        ("2", t("Jahressimulation", "Simulation annuelle") if ganzjahr(b) else "Simulation",
         t(("Der Batteriebetrieb wird über ein ganzes Jahr" if ganzjahr(b) else
            "Der Batteriebetrieb wird über den ganzen Zeitraum") + " simuliert und dem Betrieb ohne "
           "Batterie gegenübergestellt. Die Differenz ergibt den Nutzen des Speichers.",
           ("L’exploitation de la batterie est simulée sur une année complète" if ganzjahr(b) else
            "L’exploitation de la batterie est simulée sur toute la période")
           + " et comparée à l’exploitation sans batterie. La différence correspond au bénéfice du stockage.")),
        ("3", t("Bewertung", "Évaluation"),
         t("Erträge je Anwendung, Kosten für Investition, Finanzierung, Unterhalt und Alterung "
           "sowie Kennzahlen zu Rendite, Amortisation und Risiko.",
           "Revenus par application, coûts d’investissement, de financement, d’entretien et de vieillissement, "
           "ainsi qu’indicateurs de rendement, d’amortissement et de risque.")),
    ]
    bw = (CW - 2 * 5 * mm) / 3
    bh = 39 * mm
    for i, (n, titel, txt) in enumerate(schritte):
        x = M + i * (bw + 5 * mm)
        rrect(c, x, y - bh, bw, bh, 3 * mm, fill=C["bg"])
        c.setFillColor(HexColor(C["dark"])); c.circle(x + 7 * mm, y - 7 * mm, 3.6 * mm, fill=1, stroke=0)
        c.setFont("F-B", 10); c.setFillColor(white); c.drawCentredString(x + 7 * mm, y - 8.3 * mm, n)
        c.setFont("F-B", 10); c.setFillColor(HexColor(C["ink"])); c.drawString(x + 13 * mm, y - 8.3 * mm, titel)
        para(c, txt, x + 4 * mm, y - 13 * mm, bw - 8 * mm, S(8.3, C["grey"]))
        if i < 2:
            c.setFillColor(HexColor(C["mid"])); c.setFont("F-B", 14)
            c.drawCentredString(x + bw + 2.5 * mm, y - bh / 2 - 2 * mm, "›")
    y -= bh + 6 * mm
    lokal = [n for m_, n in (("Eigenverbrauchsoptimierung", t("Eigenverbrauch", "autoconsommation")),
                             ("Bezugskostenoptimierung", t("Bezugskosten", "coûts de soutirage")),
                             ("Peak-Shaving", t("Lastspitzen", "pointes de charge")))
             if k.module.get(m_, 0) > 0]
    band = f"{num(b['soc_min'])} – {num(b['soc_max'])} %"
    txt = t("<b>Betriebsstrategie.</b> Die Batterie bedient zuerst die lokalen Anwendungen beim Verbraucher"
            + (f" ({', '.join(lokal)})" if lokal else "") + ". "
            "Die dafür nicht benötigte Leistung (Residualflexibilität) wird als "
            f"Sekundärregelleistung vermarktet. Dabei wird der Ladezustand in einem Band von {band} gehalten, "
            "damit die Batterie Regelabrufe in beide Richtungen jederzeit erbringen kann und schonend betrieben wird.",
            "<b>Stratégie d’exploitation.</b> La batterie sert d’abord les applications locales du consommateur"
            + (f" ({', '.join(lokal)})" if lokal else "") + ". "
            "La puissance qui n’est pas nécessaire à cet effet (flexibilité résiduelle) est commercialisée comme "
            f"réglage secondaire. L’état de charge est maintenu dans une plage de {band} afin que la batterie puisse "
            "fournir à tout moment des appels de réglage dans les deux sens et soit exploitée de manière ménageante.")
    y -= para(c, txt, M, y, CW, S(9.4)) + 6 * mm
    y = d.h2(t("Untersuchte Anwendungen", "Applications étudiées"), y)
    lp = (f"{num(b['leistungspreis'], 2)} " + t("CHF/kW/Monat", "CHF/kW/mois")) if b.get("leistungspreis") else ""
    rueckerstattung = "rückerstattung" in (b.get("netzentgelt") or "").lower()
    besch = {
        "SRL": t("Die Batterie stellt Swissgrid Regelleistung zur Stabilisierung des Stromnetzes bereit. Vergütet werden "
                 "die vorgehaltene Leistung und die abgerufene Energie.",
                 "La batterie met à disposition de Swissgrid de la puissance de réglage pour stabiliser le réseau. "
                 "La puissance réservée et l’énergie appelée sont rémunérées."),
        "Peak-Shaving": t("Die Batterie entlädt bei hoher Last und senkt so die monatliche Bezugsspitze, die über den "
                          + (f"Leistungspreis von {lp} verrechnet wird." if lp else "Leistungspreis verrechnet wird."),
                          "La batterie se décharge en cas de forte charge et réduit ainsi la pointe mensuelle de soutirage, "
                          + (f"facturée via le prix de la puissance de {lp}." if lp else
                             "facturée via le prix de la puissance.")),
        "Eigenverbrauchsoptimierung": (t("Überschüssiger Solarstrom wird in der Batterie zwischengespeichert und später "
                                         "selbst verbraucht, statt ihn einzuspeisen und Strom aus dem Netz zu beziehen.",
                                         "Le surplus solaire est stocké dans la batterie et consommé plus tard sur place, "
                                         "au lieu d’être injecté puis racheté au réseau.")
                                       if pv_da(b) else
                                       t("Die Batterie deckt den Verbrauch zu Zeiten hoher Strompreise und wird zu "
                                         "günstigen Zeiten geladen. Das senkt die Bezugskosten des Verbrauchers.",
                                         "La batterie couvre la consommation aux heures de prix élevés et se recharge aux "
                                         "heures avantageuses. Cela réduit les coûts de soutirage du consommateur.")),
        "Bezugskostenoptimierung": t("Die Batterie wird zu günstigen Zeiten aus dem Netz geladen und deckt den "
                                     "Verbrauch zu Zeiten hoher Strompreise. Das senkt die Bezugskosten.",
                                     "La batterie se recharge sur le réseau aux heures avantageuses et couvre la "
                                     "consommation aux heures de prix élevés. Cela réduit les coûts de soutirage."),
        "Einspeiseoptimierung": t("Solarstrom wird bei tiefen Spotpreisen eingespeichert und zu Zeiten höherer Preise "
                                  "ins Netz zurückgeliefert.",
                                  "L’électricité solaire est stockée lorsque les prix spot sont bas et injectée dans le "
                                  "réseau lorsque les prix sont plus élevés."),
        "Arbitrage": t("Netzstrom wird zu günstigen Zeiten bezogen und zu teureren Zeiten zurückgespeist.",
                       "L’électricité est achetée au réseau aux heures avantageuses et réinjectée aux heures plus chères."),
        "Netzentgelt Speicher": (t("Für Strom, den die Batterie aus dem Netz lädt und wieder ins Netz zurückspeist, wird "
                                   "das Netzentgelt zurückerstattet (Art. 14a StromVG).",
                                   "Pour l’électricité que la batterie soutire du réseau et y réinjecte, la rémunération "
                                   "pour l’utilisation du réseau est remboursée (art. 14a LApEl).")
                                 if rueckerstattung else
                                 t("Als Speicher ohne Endverbrauch ist die Batterie beim Laden aus dem Netz vom "
                                   "Netzentgelt befreit (Art. 14a StromVG).",
                                   "En tant que stockage sans consommation finale, la batterie est exonérée de la "
                                   "rémunération pour l’utilisation du réseau lors de la recharge (art. 14a LApEl).")),
    }
    order = [n for n in sorted(k.module.keys(), key=lambda n: -k.module[n]) if abs(k.module[n]) >= 0.5]
    cw2 = (CW - 5 * mm) / 2
    ch_ = 31 * mm
    for i, n in enumerate(order):
        col, row = i % 2, i // 2
        x = M + col * (cw2 + 5 * mm)
        yt = y - row * (ch_ + 4 * mm)
        rrect(c, x, yt - ch_, cw2, ch_, 3 * mm, fill="#FFFFFF", stroke=C["line"])
        rrect(c, x, yt - ch_, 1.4 * mm, ch_, 0.7 * mm, fill=MODUL_FARBEN[n])
        c.setFont("F-B", 9.8); c.setFillColor(HexColor(C["ink"])); c.drawString(x + 5 * mm, yt - 6.5 * mm, MODUL_LANG[n])
        c.setFont("F-B", 9.8); c.setFillColor(HexColor(C["dark"]))
        c.drawRightString(x + cw2 - 4 * mm, yt - 6.5 * mm, chf(k.module[n]))
        para(c, besch[n], x + 5 * mm, yt - 9.5 * mm, cw2 - 9 * mm, S(8.1, C["grey"]))
        # Anteilsbalken
        bx, bw_ = x + 5 * mm, cw2 - 9 * mm
        rrect(c, bx, yt - ch_ + 3.5 * mm, bw_, 1.6 * mm, 0.8 * mm, fill=C["line"])
        rrect(c, bx, yt - ch_ + 3.5 * mm, max(bw_ * k.anteile[n] / 100, 1.6 * mm), 1.6 * mm, 0.8 * mm,
              fill=MODUL_FARBEN[n])
        c.setFont("F", 7); c.setFillColor(HexColor(C["grey"]))
        c.drawRightString(x + cw2 - 4 * mm, yt - ch_ + 6.3 * mm, f"{pct(k.anteile[n])} " + t("des Ertrags", "du revenu"))
    if len(order) % 2 == 1:
        i = len(order)
        x = M + (cw2 + 5 * mm)
        yt = y - (i // 2) * (ch_ + 4 * mm)
        rrect(c, x, yt - ch_, cw2, ch_, 3 * mm, fill=C["bg"])
        c.setFont("F-B", 9.8); c.setFillColor(HexColor(C["grey"])); c.drawString(x + 5 * mm, yt - 6.5 * mm,
                                                                                 t("Nicht Teil dieser Analyse",
                                                                                   "Hors du périmètre de l’analyse"))
        para(c, d.kunde.get("texte", {}).get("nicht_bewertet") or
             t("Weitere Regelenergieprodukte (Primär- und Tertiärregelleistung) sowie dynamische Netztarife wurden "
               "nicht bewertet und können zusätzliches Potenzial bieten.",
               "D’autres produits de réglage (réglage primaire et tertiaire) ainsi que les tarifs de réseau dynamiques "
               "n’ont pas été évalués et peuvent offrir un potentiel supplémentaire."),
             x + 5 * mm, yt - 9.5 * mm, cw2 - 9 * mm, S(8.1, C["grey"]))
    n_karten = len(order) + (len(order) % 2)
    return y - (n_karten // 2) * (ch_ + 4 * mm) + 4 * mm


def seite_wirkung(d: Doc, b, ch, kunde, y=None):
    """Wirkung am Standort. Zeigt nur, was der Bericht liefert (z.B. keine Lastspitzen,
    wenn Peak-Shaving nicht aktiv ist, kein Eigenverbrauch ohne PV)."""
    c = d.c
    y = d.kapitel(t("Wirkung auf Verbrauch und Netz", "Effet sur la consommation et le réseau"), y)
    hat = lambda *keys: all(b.get(k) is not None for k in keys)
    ev = hat("evq_ohne", "evq_mit") and pv_da(b) and last_da(b)
    netz = hat("netzbezug_ohne", "netzbezug_mit") and (
        last_da(b) or max(b["netzbezug_ohne"], b["netzbezug_mit"]) > 0.05)
    spitze = hat("spitze_avg_ohne", "spitze_avg_mit") and peak_relevant(b)

    teile = []
    if ev and b["evq_mit"] > b["evq_ohne"]:
        teile.append(t("mehr Solarstrom wird vor Ort genutzt", "davantage d’électricité solaire est utilisée sur place"))
    if netz and b["netzbezug_mit"] < b["netzbezug_ohne"]:
        teile.append(t("weniger Energie wird aus dem Netz bezogen", "moins d’énergie est soutirée du réseau"))
    if netz and hat("einspeisung_ohne", "einspeisung_mit") and b["einspeisung_mit"] < b["einspeisung_ohne"]:
        teile.append(t("weniger Energie wird eingespeist", "moins d’énergie est injectée"))
    if spitze and b["spitze_avg_mit"] < b["spitze_avg_ohne"]:
        teile.append(t("die monatlichen Lastspitzen sinken", "les pointes de charge mensuelles diminuent"))
    if teile:
        satz = und_liste(teile)
        txt = t(f"Die Batterie verändert das Bezugsverhalten des Verbrauchers: {satz[0].upper() + satz[1:]}.",
                f"La batterie modifie le profil de soutirage du consommateur : {satz}.")
    else:
        txt = t("Die folgenden Kennzahlen zeigen, wie die Batterie das "
                + ("Bezugsverhalten des Verbrauchers" if last_da(b) else "Einspeiseverhalten der PV-Anlage")
                + " verändert.",
                "Les indicateurs suivants montrent comment la batterie modifie "
                + ("le profil de soutirage du consommateur" if last_da(b) else "le profil d’injection de l’installation PV")
                + ".")
    y -= para(c, txt, M, y, CW, S(9.6)) + 5 * mm

    vals = []
    if ev:
        vals.append((t("Eigenverbrauchsquote", "Taux d’autoconsommation"), num(b["evq_ohne"]), num(b["evq_mit"]), "%"))
    if netz:
        vals.append((t("Ø Netzbezug", "Ø soutirage réseau"), num(b["netzbezug_ohne"], 1), num(b["netzbezug_mit"], 1), "kW"))
        if hat("einspeisung_ohne", "einspeisung_mit"):
            vals.append((t("Ø Netzeinspeisung", "Ø injection réseau"), num(b["einspeisung_ohne"], 1),
                         num(b["einspeisung_mit"], 1), "kW"))
    if spitze:
        vals.append((t("Ø Monatsspitze", "Ø pointe mensuelle"), num(b["spitze_avg_ohne"]), num(b["spitze_avg_mit"]), "kW"))
    if vals:
        gap = 4 * mm
        tw = (CW - (len(vals) - 1) * gap) / len(vals)
        for i, (l, o, m, u) in enumerate(vals):
            d.vergleich(M + i * (tw + gap), y, tw, 24 * mm, l, o, m, u, True)
        y -= 31 * mm

    if netz and b["netzbezug_mit"] > b["netzbezug_ohne"]:
        o_, m_ = num(b['netzbezug_ohne'], 1), num(b['netzbezug_mit'], 1)
        txt = t(f"<b>Netzbezug.</b> Der mittlere Netzbezug steigt von {o_} kW auf {m_} kW. Die Batterie lädt zu Zeiten "
                "tiefer Strompreise aus dem Netz und gibt die Energie zu teureren Zeiten an den Verbrauch oder das Netz ab. "
                "Ein Teil der zusätzlichen Energie geht dabei als Lade- und Entladeverlust verloren. Dieser Effekt ist in "
                "der Wirtschaftlichkeit bereits berücksichtigt.",
                f"<b>Soutirage réseau.</b> Le soutirage moyen augmente de {o_} kW à {m_} kW. La batterie se recharge sur le "
                "réseau lorsque les prix sont bas et restitue l’énergie à la consommation ou au réseau lorsque les prix "
                "sont plus élevés. Une partie de l’énergie supplémentaire est perdue lors de la charge et de la décharge. "
                "Cet effet est déjà pris en compte dans le calcul de rentabilité.")
        y -= para(c, txt, M, y, CW, S(9.4)) + 6 * mm
    if spitze:
        y = d.h2(t("Monatliche Lastspitzen", "Pointes de charge mensuelles"), y)
        if ch.get("spitzen"):
            y -= img(c, ch["spitzen"], M, y, CW) + 3 * mm
        red = (1 - b["spitze_avg_mit"] / b["spitze_avg_ohne"]) * 100 if b["spitze_avg_ohne"] else 0
        txt = t(f"Die höchste Bezugsleistung pro Monat sinkt im Mittel von {num(b['spitze_avg_ohne'])} kW auf "
                f"{num(b['spitze_avg_mit'])} kW (−{red:.0f} %)",
                f"La puissance de soutirage maximale par mois diminue en moyenne de {num(b['spitze_avg_ohne'])} kW à "
                f"{num(b['spitze_avg_mit'])} kW (−{red:.0f} %)")
        if hat("spitze_max_ohne", "spitze_max_mit"):
            txt += t(f", die Jahreshöchstspitze von {num(b['spitze_max_ohne'])} kW auf {num(b['spitze_max_mit'])} kW",
                     f", la pointe annuelle de {num(b['spitze_max_ohne'])} kW à {num(b['spitze_max_mit'])} kW")
        txt += "."
        if peak_relevant(b) and b["einnahmen"].get("Peak-Shaving"):
            ps = chf(b['einnahmen']['Peak-Shaving'])
            txt += t(f" Bei einem Leistungspreis von {num(b['leistungspreis'], 2)} CHF/kW/Monat entspricht dies "
                     f"einer Einsparung von <b>{ps}</b> pro Jahr.",
                     f" Avec un prix de la puissance de {num(b['leistungspreis'], 2)} CHF/kW/mois, cela correspond à "
                     f"une économie de <b>{ps}</b> par an.")
        y -= para(c, txt, M, y, CW, S(9.4)) + 6 * mm

    if ev:
        evd = b["evq_mit"] - b["evq_ohne"]
        txt = t("<b>Eigenverbrauch.</b> ", "<b>Autoconsommation.</b> ")
        if evd > 0:
            txt += t(f"Der Anteil des Solarstroms, der direkt vom Verbraucher genutzt wird, steigt um {num(evd)} "
                     f"Prozentpunkte auf {num(b['evq_mit'])} %.",
                     f"La part de l’électricité solaire utilisée directement par le consommateur augmente de {num(evd)} "
                     f"points de pourcentage pour atteindre {num(b['evq_mit'])} %.")
        else:
            txt += t(f"Der Anteil des direkt vom Verbraucher genutzten Solarstroms liegt bei {num(b['evq_mit'])} %.",
                     f"La part de l’électricité solaire utilisée directement par le consommateur s’élève à "
                     f"{num(b['evq_mit'])} %.")
        if b["einnahmen"].get("Eigenverbrauchsoptimierung"):
            ev_chf = chf(b['einnahmen']['Eigenverbrauchsoptimierung'])
            txt += t(f" Die eingesparten Netzbezugskosten betragen <b>{ev_chf}</b> pro Jahr.",
                     f" Les coûts de soutirage économisés s’élèvent à <b>{ev_chf}</b> par an.")
        if b["evq_ohne"] >= 60 and evd > 0:
            txt += t(" Der Effekt bleibt begrenzt, weil der Verbraucher bereits ohne Batterie einen grossen Teil des "
                     "Solarstroms selbst verbraucht.",
                     " L’effet reste limité, car le consommateur utilise déjà une grande partie de l’électricité solaire "
                     "sans batterie.")
        y -= para(c, txt, M, y, CW, S(9.4)) + 4 * mm
    if b.get("wert_pv_abschaltung"):
        para(c, pv_abregelung_text(b, fett=False), M, y, CW, S(8, C["grey"]))
        y -= 8 * mm
    return y


def pv_abregelung_text(b, fett=True):
    w = chf(b['wert_pv_abschaltung'])
    if fett:
        return t(f"<b>PV-Abregelung.</b> Die Abregelung der PV-Anlage bei negativen Strompreisen hat bereits ohne "
                 f"Batterie einen Wert von {w} pro Jahr. Dieser Wert ist im Batterienutzen nicht enthalten.",
                 f"<b>Bridage PV.</b> Le bridage de l’installation PV en cas de prix négatifs a déjà, sans batterie, une "
                 f"valeur de {w} par an. Cette valeur n’est pas incluse dans le bénéfice de la batterie.")
    return t(f"Hinweis: Die Abregelung der PV-Anlage bei negativen Strompreisen hat bereits ohne Batterie einen Wert "
             f"von {w} pro Jahr. Dieser Wert ist im Batterienutzen nicht enthalten.",
             f"Remarque : le bridage de l’installation PV en cas de prix négatifs a déjà, sans batterie, une valeur "
             f"de {w} par an. Cette valeur n’est pas incluse dans le bénéfice de la batterie.")


def seite_wirtschaft(d: Doc, b, k, ch, y=None):
    c = d.c
    y = d.kapitel(t("Wirtschaftlichkeit", "Rentabilité"), y)
    txt = t("Die Grafik zeigt, wie sich der jährliche Nettogewinn zusammensetzt: links die Erträge je Anwendung, "
            "rechts die jährlichen Kosten für Unterhalt, Batteriealterung und Finanzierung der Investition.",
            "Le graphique montre la composition du bénéfice net annuel : à gauche les revenus par application, "
            "à droite les coûts annuels d’entretien, de vieillissement de la batterie et de financement de "
            "l’investissement.")
    y -= para(c, txt, M, y, CW, S(9.6)) + 3 * mm
    y -= img(c, ch["waterfall"], M, y, CW) + 5 * mm

    colw = (CW - 8 * mm) / 2
    items, klein = module_sortiert(k, schwelle_pct=0)
    rows = [("__h__", t("Erträge pro Jahr", "Revenus par an"))]
    rows += [(MODUL_LANG.get(n, n), chf(v)) for n, v in items]
    rows += [("**" + t("Operativer Ertrag", "Revenu opérationnel"), chf(k.op_ertrag))]
    rows2 = [("__h__", t("Kosten pro Jahr", "Coûts par an")),
             (t("Unterhalt", "Entretien"), chf(-b["unterhalt"])),
             (t("Batterie-Degradation", "Dégradation de la batterie"), chf(-b["degradation"])),
             (t("Kapitalkosten", "Coûts du capital") + f" ({num(b['kapitalzins_pct'], 0)} %)", chf(-b["kapitalkosten"])),
             (t("Amortisation", "Amortissement"), chf(-b["amortisation"])),
             ("**" + t("Total Kosten", "Total des coûts"), chf(-b["total_ausgaben"])),
             ("**" + t("Nettogewinn", "Bénéfice net"), chf(b["netto"]))]
    h1 = d.tabelle(M, y, colw, rows)
    h2 = d.tabelle(M + colw + 8 * mm, y, colw, rows2)
    y -= max(h1, h2) + 7 * mm

    y = d.h2(t("Rendite", "Rendement"), y)
    gap = 4 * mm
    tw = (CW - 2 * gap) / 3
    d.kpi(M, y, tw, 24 * mm, num(b["amortisationsdauer_j"], 1), t("Jahre", "ans"),
          t("Amortisationsdauer", "Délai d’amortissement"), hint=t("ohne Zinsen", "sans intérêts"))
    d.kpi(M + tw + gap, y, tw, 24 * mm, num(b["kapitalverzinsung_pct"], 1), "%", t("Kapitalverzinsung", "Rendement du capital"),
          hint=t("Jahresertrag nach Unterhalt / Investition", "revenu annuel après entretien / investissement"))
    d.kpi(M + 2 * (tw + gap), y, tw, 24 * mm, num(b["lcos_rp"], 1), rp(), t("Speicherkosten (LCOS)", "Coût du stockage (LCOS)"),
          farbe=C["green"], hint=t("Kosten je ausgespeicherter kWh", "coût par kWh restitué"))
    y -= 30 * mm
    dauer = num(k.lebensdauer_j) if k.lebensdauer_j else None
    zins = num(b['kapitalzins_pct'], 0)
    if SPRACHE == "FR":
        txt = ("<b>Aide à la lecture.</b> Le <i>bénéfice net</i> tient compte du financement de l’investissement sur "
               f"{dauer + ' ans' if dauer else 'la durée d’utilisation'} à {zins} % (annuité). L’<i>amortissement</i> en "
               "est la part linéaire (investissement ÷ durée d’utilisation), les <i>coûts du capital</i> la part moyenne "
               "des intérêts. Les deux se rapportent à l’investissement "
               + ("supposé " if k.investition_abgeleitet else "") + f"de {chf(k.investition)}.")
    else:
        txt = ("<b>Lesehilfe.</b> Der <i>Nettogewinn</i> berücksichtigt die Finanzierung der Investition über "
               f"{dauer or 'die Nutzungsdauer'} Jahre zu {zins} % "
               "(Annuität). Davon ist die <i>Amortisation</i> der lineare Anteil (Investition ÷ Nutzungsdauer), die "
               "<i>Kapitalkosten</i> der durchschnittliche Zinsanteil. Beide beziehen sich auf die "
               + ("angenommene " if k.investition_abgeleitet else "") + f"Investition von {chf(k.investition)}.")
    srl_anteil = k.srl / k.op_ertrag * 100 if k.op_ertrag else 0
    if b.get("lcos_rp") and (srl_anteil >= 30 or b["lcos_rp"] > 25):
        ps = k.module.get("Peak-Shaving", 0) > 0
        txt += t(" Die <i>Speicherkosten</i> (LCOS) verteilen die jährlichen Kosten auf die ausgespeicherte Energie. "
                 "Sie sind hier nur bedingt aussagekräftig: "
                 + (f"{num(srl_anteil)} % des Ertrags stammen aus der Sekundärregelleistung, bei der vor allem die "
                    "vorgehaltene Leistung vergütet wird und nur wenig Energie fliesst" if srl_anteil >= 30 else
                    "ein grosser Teil des Nutzens entsteht nicht durch zeitlich verschobene Energie")
                 + (" sowie aus gesenkten Lastspitzen" if ps else "")
                 + ". Die Batterie verdient also Geld, ohne viele Kilowattstunden umzusetzen. Ein Vergleich mit "
                 "dem Strompreis greift deshalb zu kurz.",
                 " Le <i>coût du stockage</i> (LCOS) répartit les coûts annuels sur l’énergie restituée. "
                 "Il n’est ici que partiellement pertinent : "
                 + (f"{num(srl_anteil)} % du revenu proviennent du réglage secondaire, pour lequel c’est surtout la "
                    "puissance réservée qui est rémunérée et peu d’énergie circule" if srl_anteil >= 30 else
                    "une grande partie du bénéfice ne provient pas d’un déplacement temporel de l’énergie")
                 + (" ainsi que de la réduction des pointes de charge" if ps else "")
                 + ". La batterie gagne donc de l’argent sans transférer beaucoup de kilowattheures. Une comparaison "
                 "avec le prix de l’électricité est donc réductrice.")
    y -= para(c, txt, M, y, CW, S(8.4, C["grey"]))
    # Ohne Lastgang entfällt das Kapitel "Wirkung am Standort" -> PV-Hinweis hier
    if not wirkung_relevant(b) and b.get("wert_pv_abschaltung"):
        y -= 3 * mm
        y -= para(c, pv_abregelung_text(b), M, y, CW, S(8.4, C["grey"]))
    return y


def seite_risiko(d: Doc, b, k, ch, y=None):
    c, kunde = d.c, d.kunde
    lo, hi = kunde.get("sensitivitaet_bereich_pct", [-50, 50])
    y = d.kapitel(t("Sensitivität & Risiken", "Sensibilité & risques"), y)
    txt = t("Die Erträge aus Sekundärregelleistung richten sich nach der Entwicklung des Regelleistungsmarkts. "
            "Um die Robustheit der Investition einzuordnen, zeigt die folgende Auswertung Nettogewinn und "
            f"Amortisationsdauer für ein SRL-Preisniveau zwischen {sgn(lo)} % und {sgn(hi)} % gegenüber dem analysierten Zeitraum.",
            "Les revenus du réglage secondaire dépendent de l’évolution du marché de la puissance de réglage. "
            "Pour évaluer la robustesse de l’investissement, l’analyse suivante présente le bénéfice net et le délai "
            f"d’amortissement pour un niveau de prix SRL compris entre {sgn(lo)} % et {sgn(hi)} % par rapport à la "
            "période analysée.")
    y -= para(c, txt, M, y, CW, S(9.6)) + 4 * mm
    y -= img(c, ch["sens"], M, y, CW) + 6 * mm

    szen = kunde.get("sensitivitaet_szenarien_pct", [-50, -25, 0, 25, 50])
    gap = 3 * mm
    tw = (CW - (len(szen) - 1) * gap) / len(szen)
    h = 27 * mm
    for i, dlt in enumerate(szen):
        net, pb, roi = szenario(b, k, dlt)
        x = M + i * (tw + gap)
        basis = dlt == 0
        rrect(c, x, y - h, tw, h, 3 * mm, fill=C["dark"] if basis else C["pale"])
        hc = HexColor(C["light"]) if basis else HexColor(C["grey"])
        vc = white if basis else HexColor(C["dark"])
        c.setFont("F", 7.5); c.setFillColor(hc)
        c.drawString(x + 3.5 * mm, y - 6 * mm, t("BASIS", "BASE") if basis else
                     t(f"SRL-ERLÖSE {sgn(dlt)} %", f"REVENUS SRL {sgn(dlt)} %"))
        c.setFont("F-B", 14); c.setFillColor(vc); c.drawString(x + 3.5 * mm, y - 13.5 * mm, num(net))
        c.setFont("F", 7.5); c.setFillColor(hc)
        c.drawString(x + 3.5 * mm, y - 17.5 * mm, t("CHF Nettogewinn / Jahr", "CHF bénéfice net / an"))
        c.drawString(x + 3.5 * mm, y - 21.5 * mm, t(f"Amortisation {num(pb, 1)} J.", f"Amortissement {num(pb, 1)} ans"))
        c.drawString(x + 3.5 * mm, y - 25 * mm, t(f"Verzinsung {num(roi, 1)} %", f"Rendement {num(roi, 1)} %"))
    y -= h + 7 * mm

    net_lo, pb_lo, _ = szenario(b, k, lo)
    net_hi, pb_hi, _ = szenario(b, k, hi)
    if net_lo > 0:
        txt = t(f"Der Speicher ist über die gesamte betrachtete Bandbreite wirtschaftlich: Auch bei einem Rückgang der "
                f"SRL-Erlöse um {abs(lo):.0f} % erzielt er einen Nettogewinn von <b>{chf(net_lo)}</b> pro Jahr und "
                f"amortisiert sich in {jahre(pb_lo)}. Bei höheren Erlösen steigt der Nettogewinn auf bis zu "
                f"<b>{chf(net_hi)}</b> pro Jahr, die Amortisationsdauer sinkt auf {num(pb_hi, 1)} Jahre.",
                f"Le stockage est rentable sur toute la plage considérée : même avec une baisse des revenus SRL de "
                f"{abs(lo):.0f} %, il dégage un bénéfice net de <b>{chf(net_lo)}</b> par an et s’amortit en "
                f"{jahre(pb_lo)}. Avec des revenus plus élevés, le bénéfice net atteint jusqu’à <b>{chf(net_hi)}</b> "
                f"par an et le délai d’amortissement descend à {jahre(pb_hi)}.")
    else:
        txt = t(f"Innerhalb der betrachteten Bandbreite liegt der Nettogewinn zwischen {chf(net_lo)} und "
                f"{chf(net_hi)} pro Jahr, die Amortisationsdauer zwischen {num(pb_hi, 1)} und {num(pb_lo, 1)} Jahren.",
                f"Sur la plage considérée, le bénéfice net se situe entre {chf(net_lo)} et {chf(net_hi)} par an, le "
                f"délai d’amortissement entre {num(pb_hi, 1)} et {num(pb_lo, 1)} ans.")
    y -= para(c, txt, M, y, CW, S(9.4)) + 6 * mm
    faktoren = ([t("Veränderungen im Verbrauchsverhalten", "l’évolution du comportement de consommation")]
                if last_da(b) else []) \
        + ([t("abweichende Solarerträge", "des rendements solaires différents")] if pv_da(b) else []) \
        + [t("Veränderungen bei Netz- und Energietarifen", "l’évolution des tarifs de réseau et d’énergie"),
           t("Ausfallzeiten der Anlage", "les temps d’arrêt de l’installation"),
           t("die tatsächliche Alterung der Batterie", "le vieillissement effectif de la batterie")]
    txt = t(f"<b>Weitere Einflussfaktoren.</b> Die Berechnung basiert auf historischen Daten ({datenarten(b)}). "
            "Abweichungen ergeben sich insbesondere durch " + ", ".join(faktoren[:-1]) + " sowie " + faktoren[-1] + ".",
            f"<b>Autres facteurs d’influence.</b> Le calcul se base sur des données historiques ({datenarten(b)}). "
            "Des écarts peuvent résulter notamment de " + ", ".join(faktoren[:-1]) + " ainsi que de " + faktoren[-1] + ".")
    y -= para(c, txt, M, y, CW, S(8.6, C["grey"]))
    return y


def seite_dimensionierung(d: Doc, b, sz, ch, y=None):
    c = d.c
    y = d.kapitel(t("Dimensionierung", "Dimensionnement"), y)
    kmin, kmax = num(min(sz['caps'])), num(max(sz['caps']))
    txt = t(f"Um die passende Batteriegrösse zu bestimmen, wurden {len(sz['df'])} Varianten mit "
            f"{len(sz['caps'])} Kapazitäten ({kmin} – {kmax} kWh) und "
            f"{len(sz['rates'])} Leistungsverhältnissen (C-Rate) gerechnet. Die C-Rate gibt an, wie gross die Leistung im "
            f"Verhältnis zur Kapazität ist: 1C bedeutet z. B. 300 kW bei 300 kWh.",
            f"Pour déterminer la taille de batterie adaptée, {len(sz['df'])} variantes ont été calculées avec "
            f"{len(sz['caps'])} capacités ({kmin} – {kmax} kWh) et {len(sz['rates'])} rapports de puissance (taux C). "
            "Le taux C indique le rapport entre la puissance et la capacité : 1C signifie par exemple 300 kW pour 300 kWh.")
    y -= para(c, txt, M, y, CW, S(9.6)) + 2 * mm
    y -= img(c, ch["heat"], M, y, CW) + 2 * mm
    ziel = f"{sz['ziel_roi'] or 0:g}"
    texte = {"R": t("höchste Kapitalverzinsung", "meilleur rendement du capital"),
             "A": t(f"ausgewogen, höchster Gewinn bei mind. {ziel} % Verzinsung",
                    f"équilibrée, bénéfice maximal avec un rendement d’au moins {ziel} %"),
             "E": (t("höchste Kapitalverzinsung und höchster Nettogewinn", "meilleur rendement et bénéfice net maximal")
                   if sz["r_gleich_e"] else
                   t("höchster Nettogewinn", "bénéfice net maximal")
                   + (t(f", erreicht auch mind. {ziel} % Verzinsung", f", atteint aussi un rendement d’au moins {ziel} %")
                      if sz["a_gleich_e"] else ""))}
    lg = "   ·   ".join(f"<b>{tg}</b> = {texte[tg]} ({cfg_label(r)})" for tg, r in varianten(sz))
    if sz["netz_begrenzt"]:
        lg += t(f"<br/>Grau: Leistung über dem Netzanschluss von {num(sz['p_max'])} kW, "
                "in der Auswahl nicht berücksichtigt.",
                f"<br/>Gris : puissance supérieure au raccordement de {num(sz['p_max'])} kW, non retenue dans la sélection.")
    y -= para(c, lg, M, y, CW, S(8, C["grey"])) + 5 * mm
    y = d.h2(t("Rendite und Gewinn im Vergleich", "Rendement et bénéfice comparés"), y)
    y -= img(c, ch["trade"], M, y, CW)
    return y


def datenarten(b):
    teile = []
    if last_da(b):
        teile.append(t("Lastgang", "courbe de charge"))
    if pv_da(b):
        teile.append(t("PV-Produktion", "production PV"))
    teile.append(t("Strom- und Regelleistungspreise", "prix de l’électricité et de la puissance de réglage"))
    return ", ".join(teile)


def nebeneffekte_text(b, k):
    eff = []
    if peak_relevant(b) and k.module.get("Peak-Shaving", 0) > 0:
        eff.append(t("senkt die Lastspitzen des Verbrauchs", "réduit les pointes de charge de la consommation"))
    if pv_da(b) and k.module.get("Eigenverbrauchsoptimierung", 0) > 0:
        eff.append(t("erhöht den Anteil des selbst genutzten Solarstroms",
                     "augmente la part d’électricité solaire autoconsommée"))
    if not eff:
        return ""
    return t(" Neben dem finanziellen Ertrag " + " und ".join(eff) + " der Speicher.",
             " Outre le revenu financier, le stockage " + " et ".join(eff) + ".")


def kernaussagen(d: Doc, b, k, kunde, y):
    """Kernaussagen-Kacheln für Berichte ohne Sizing-Analyse."""
    c = d.c
    y = d.h2(t("Kernaussagen", "Points clés"), y)
    lo, _ = kunde.get("sensitivitaet_bereich_pct", [-50, 50])
    net_lo, pb_lo, _ = szenario(b, k, lo)
    top = sorted(k.module.items(), key=lambda x: -x[1])[:2]
    quellen = f"{MODUL_LANG[top[0][0]]} ({k.anteile[top[0][0]]:.0f} %)"
    if len(top) > 1:
        quellen += t(" und ", " et ") + f"{MODUL_LANG[top[1][0]]} ({k.anteile[top[1][0]]:.0f} %)"
    items = [
        (t("Wirtschaftlichkeit", "Rentabilité"),
         t(f"Nettogewinn von {chf(b['netto'])} pro Jahr. Die Investition amortisiert sich in "
           f"{jahre(b['amortisationsdauer_j'])}, die Kapitalverzinsung beträgt {num(b['kapitalverzinsung_pct'], 1)} %.",
           f"Bénéfice net de {chf(b['netto'])} par an. L’investissement s’amortit en "
           f"{jahre(b['amortisationsdauer_j'])}, le rendement du capital s’élève à {num(b['kapitalverzinsung_pct'], 1)} %.")),
        (t("Ertragsquellen", "Sources de revenus"),
         t(f"Der operative Ertrag von {chf(k.op_ertrag)} pro Jahr stammt vor allem aus {quellen}.",
           f"Le revenu opérationnel de {chf(k.op_ertrag)} par an provient surtout de : {quellen}.")),
    ]
    wirkung = []
    if b.get("spitze_avg_ohne") is not None and b.get("spitze_avg_mit") is not None and peak_relevant(b):
        wirkung.append(t(f"Die mittlere Monatsspitze sinkt von {num(b['spitze_avg_ohne'])} kW auf "
                         f"{num(b['spitze_avg_mit'])} kW.",
                         f"La pointe mensuelle moyenne passe de {num(b['spitze_avg_ohne'])} kW à "
                         f"{num(b['spitze_avg_mit'])} kW."))
    if b.get("evq_ohne") is not None and b.get("evq_mit") is not None and pv_da(b) and last_da(b):
        wirkung.append(t(f"Die Eigenverbrauchsquote liegt mit Batterie bei {num(b['evq_mit'])} % "
                         f"(ohne {num(b['evq_ohne'])} %).",
                         f"Le taux d’autoconsommation atteint {num(b['evq_mit'])} % avec batterie "
                         f"(sans : {num(b['evq_ohne'])} %)."))
    if wirkung:
        items.append((t("Wirkung auf Verbrauch und Netz", "Effet sur la consommation et le réseau"), " ".join(wirkung)))
    if k.srl > 0:
        op_lo = k.op_ertrag + lo / 100 * k.srl
        amort = pb_lo and pb_lo < 30
        items.append((t("Robustheit", "Robustesse"),
                      t(f"Bei SRL-Erlösen, die {abs(lo):.0f} % tiefer liegen als im analysierten Zeitraum, erzielt "
                        f"der Speicher einen operativen Ertrag von {chf(op_lo)} pro Jahr"
                        + (f" und amortisiert sich in {jahre(pb_lo)}." if amort else "."),
                        f"Avec des revenus SRL inférieurs de {abs(lo):.0f} % à ceux de la période analysée, le stockage "
                        f"dégage un revenu opérationnel de {chf(op_lo)} par an"
                        + (f" et s’amortit en {jahre(pb_lo)}." if amort else "."))))
    gap = 4 * mm
    cw2 = (CW - gap) / 2
    h = 30 * mm
    for i, (tt, txt) in enumerate(items):
        x = M + (i % 2) * (cw2 + gap)
        yt = y - (i // 2) * (h + gap)
        rrect(c, x, yt - h, cw2, h, 3 * mm, fill=C["pale"])
        rrect(c, x, yt - h, 1.4 * mm, h, 0.7 * mm, fill=C["dark"])
        c.setFont("F-B", 10); c.setFillColor(HexColor(C["dark"])); c.drawString(x + 5 * mm, yt - 6.5 * mm, tt)
        para(c, txt, x + 5 * mm, yt - 9.5 * mm, cw2 - 9 * mm, S(8.8))
    rows = (len(items) + 1) // 2
    return y - rows * (h + gap) - 4 * mm


def seite_empfehlung(d: Doc, b, k, sz, kunde, y=None):
    c = d.c
    y = d.kapitel(t("Empfehlung & Fazit", "Recommandation & conclusion") if sz is not None
                  else t("Fazit", "Conclusion"), y)
    if sz is not None:
        ziel = f"{sz['ziel_roi'] or 0:g}"
        punkte = []
        if sz["dominante_crate"] is not None:
            cr = f"{sz['dominante_crate']:g}C"
            punkte.append(t(f"<b>Leistung ist der stärkste Hebel.</b> Bei jeder Kapazität erzielt die Variante mit "
                            f"{cr} den höchsten Gewinn. Die SRL-Erlöse skalieren vor allem mit der "
                            "vorgehaltenen Leistung (kW). Zusätzliche Kapazität ohne zusätzliche Leistung bringt deshalb nur "
                            "wenig Mehrertrag.",
                            f"<b>La puissance est le levier principal.</b> Pour chaque capacité, la variante à {cr} "
                            "obtient le bénéfice le plus élevé. Les revenus SRL dépendent surtout de la puissance réservée "
                            "(kW). Une capacité supplémentaire sans puissance supplémentaire n’apporte donc que peu de "
                            "revenu additionnel."))
        # Verzinsung entlang der Empfehlung: rendite-optimierte vs. ertrags-maximierte Variante
        roi_small, roi_big = sz["best_roi"].roi_pct, sz["best_net"].roi_pct
        lokal = [n for key, n in (("Eigenverbrauchsoptimierung", t("Eigenverbrauch", "l’autoconsommation")),
                                  ("Bezugskostenoptimierung", t("Bezugskosten", "les coûts de soutirage")),
                                  ("Peak-Shaving", t("Peak-Shaving", "l’écrêtage des pointes")))
                 if k.module.get(key, 0) > 0]
        if roi_small - roi_big >= 3:
            txt = t(f"<b>Grösser heisst mehr Gewinn, aber tiefere Verzinsung.</b> Die Kapitalverzinsung sinkt mit "
                    f"zunehmender Grösse von {roi_small:.0f} % auf {roi_big:.0f} %.",
                    f"<b>Plus grand signifie plus de bénéfice, mais un rendement plus faible.</b> Le rendement du capital "
                    f"diminue avec la taille, de {roi_small:.0f} % à {roi_big:.0f} %.")
            if lokal:
                txt += t(f" Der Grund: Schon ein kleiner Speicher deckt einen grossen Teil des Nutzens aus "
                         f"{' und '.join(lokal)} ab. Jede zusätzliche Kilowattstunde wird deshalb vor allem für die "
                         "SRL-Vermarktung eingesetzt.",
                         f" La raison : un petit stockage couvre déjà une grande partie du bénéfice lié à "
                         f"{' et à '.join(lokal)}. Chaque kilowattheure supplémentaire sert donc surtout à la "
                         "commercialisation SRL.")
            txt += t(" Damit steigt mit der Grösse auch der Anteil des Ertrags, der von den Regelleistungspreisen abhängt.",
                     " Avec la taille augmente donc aussi la part du revenu qui dépend des prix de la puissance de réglage.")
        else:
            txt = t(f"<b>Die Verzinsung hängt kaum von der Grösse ab.</b> Sie liegt zwischen {roi_big:.0f} % und "
                    f"{roi_small:.0f} %, weil der Ertrag vor allem aus der SRL-Vermarktung stammt und mit der Leistung "
                    "fast proportional wächst. Mit der Grösse steigen deshalb Gewinn, Investition und die Abhängigkeit "
                    "von den Regelleistungspreisen im gleichen Mass.",
                    f"<b>Le rendement dépend peu de la taille.</b> Il se situe entre {roi_big:.0f} % et "
                    f"{roi_small:.0f} %, car le revenu provient surtout de la commercialisation SRL et croît presque "
                    "proportionnellement à la puissance. Le bénéfice, l’investissement et la dépendance aux prix de la "
                    "puissance de réglage augmentent donc dans la même mesure avec la taille.")
        punkte.append(txt)
        if sz["netz_begrenzt"]:
            punkte.append(t(f"<b>Netzanschluss.</b> {sz['ausgeschlossen']} Varianten benötigen mehr Leistung als der "
                            f"Netzanschluss von {num(sz['p_max'])} kW zulässt. Sie sind in der Auswahl nicht berücksichtigt.",
                            f"<b>Raccordement au réseau.</b> {sz['ausgeschlossen']} variantes nécessitent plus de puissance "
                            f"que ne le permet le raccordement de {num(sz['p_max'])} kW. Elles ne sont pas retenues."))
        if len(sz["negative"]):
            neg = sz["negative"]
            if SPRACHE == "FR":
                punkte.append("<b>Une puissance trop faible n’est pas rentable.</b> "
                              + (f"{len(neg)} variantes à faible taux C (p. ex. {cfg_label(neg.iloc[0])}) ne dégagent "
                                 if len(neg) > 1 else f"La variante {cfg_label(neg.iloc[0])} ne dégage ")
                              + "aucun bénéfice net.")
            else:
                punkte.append("<b>Zu wenig Leistung lohnt sich nicht.</b> "
                              + (f"{len(neg)} Varianten mit tiefer C-Rate (z. B. {cfg_label(neg.iloc[0])}) erzielen "
                                 if len(neg) > 1 else f"Die Variante {cfg_label(neg.iloc[0])} erzielt ")
                              + "keinen Nettogewinn.")
        if sz["rand_optimum"]:
            punkte.append(t("<b>Obergrenze.</b> Der Gewinn steigt bis zur grössten untersuchten Variante weiter an. "
                            "Die sinnvolle Obergrenze ergibt sich deshalb aus Investitionsbudget, Platz, "
                            "Netzanschluss und Risikobereitschaft.",
                            "<b>Limite supérieure.</b> Le bénéfice continue d’augmenter jusqu’à la plus grande variante "
                            "étudiée. La limite raisonnable résulte donc du budget d’investissement, de la place "
                            "disponible, du raccordement au réseau et de la propension au risque."))
        for p in punkte:
            c.setFillColor(HexColor(C["mid"])); c.circle(M + 1.5 * mm, y - 2.3 * mm, 1.1 * mm, fill=1, stroke=0)
            y -= para(c, p, M + 5 * mm, y, CW - 5 * mm, S(9)) + 2 * mm
        y -= 2 * mm
        info = {"R": (t("Rendite-optimiert", "Rendement optimisé"),
                      t("Höchste Verzinsung des eingesetzten Kapitals.", "Meilleur rendement du capital investi.")),
                "A": (t("Ausgewogen", "Équilibrée"),
                      t(f"Hoher Gewinn bei einer Verzinsung von mindestens {ziel} %.",
                        f"Bénéfice élevé avec un rendement d’au moins {ziel} %.")),
                "E": (t("Rendite- und ertrags-optimiert", "Rendement et revenu optimisés") if sz["r_gleich_e"]
                      else t("Ertrags-maximiert", "Revenu maximisé"),
                      t("Höchste Kapitalverzinsung und höchster Nettogewinn.",
                        "Meilleur rendement du capital et bénéfice net maximal.") if sz["r_gleich_e"] else
                      t(f"Höchster Nettogewinn und zugleich mindestens {ziel} % Verzinsung.",
                        f"Bénéfice net maximal avec un rendement d’au moins {ziel} %.")
                      if sz["a_gleich_e"] else
                      t("Höchster Nettogewinn bei der grössten Abhängigkeit von den SRL-Preisen.",
                        "Bénéfice net maximal, avec la plus forte dépendance aux prix SRL."))}
        karten = [(tg, info[tg][0], r, info[tg][1]) for tg, r in varianten(sz)]
        hero_tag = "A" if any(tg == "A" for tg, *_ in karten) else "E"
        anz = {1: t("Empfohlene Variante", "Variante recommandée"),
               2: t("Zwei Varianten zur Auswahl", "Deux variantes au choix"),
               3: t("Drei Varianten zur Auswahl", "Trois variantes au choix")}[len(karten)]
        y = d.h2(anz, y)
        gap = 4 * mm
        tw = (CW - (len(karten) - 1) * gap) / len(karten)
        h = 49 * mm
        pj = t("/J.", "/an")
        for i, (tag, titel, row, besch) in enumerate(karten):
            x = M + i * (tw + gap)
            hero = tag == hero_tag
            rrect(c, x, y - h, tw, h, 3 * mm, fill=C["dark"] if hero else C["bg"])
            fc = white if hero else HexColor(C["ink"])
            gc = HexColor(C["light"]) if hero else HexColor(C["grey"])
            c.setFillColor(HexColor(C["light"]) if hero else HexColor(C["dark"]))
            c.circle(x + 7 * mm, y - 7 * mm, 3.3 * mm, fill=1, stroke=0)
            c.setFont("F-B", 9); c.setFillColor(HexColor(C["dark"]) if hero else white)
            c.drawCentredString(x + 7 * mm, y - 8.2 * mm, tag)
            c.setFont("F-B", 10); c.setFillColor(fc); c.drawString(x + 12.5 * mm, y - 8.4 * mm, titel)
            c.setFont("F-B", 13); c.drawString(x + 4 * mm, y - 17 * mm, cfg_label(row))
            c.setFont("F", 8.5); c.setFillColor(gc)
            c.drawString(x + 4 * mm, y - 23.5 * mm, t("Nettogewinn", "Bénéfice net"))
            c.drawRightString(x + tw - 4 * mm, y - 23.5 * mm, f"{chf(row.netto_chf)}{pj}")
            c.drawString(x + 4 * mm, y - 28.5 * mm, t("Kapitalverzinsung", "Rendement du capital"))
            c.drawRightString(x + tw - 4 * mm, y - 28.5 * mm, f"{row.roi_pct:.0f} %")
            c.drawString(x + 4 * mm, y - 33.5 * mm, t("Operativer Ertrag", "Revenu opérationnel"))
            c.drawRightString(x + tw - 4 * mm, y - 33.5 * mm, f"{chf(row.operativ_chf)}{pj}")
            para(c, besch, x + 4 * mm, y - 36.5 * mm, tw - 8 * mm, S(7.6, C["light"] if hero else C["grey"]))
        y -= h + 5 * mm

    jahr = periode(b)["phrase"]
    if sz is None:
        y = kernaussagen(d, b, k, kunde, y)
    y = d.h2(t("Fazit", "Conclusion"), y)
    anlage = f"{num(b['bat_kw'])} kW / {num(b['bat_kwh'])} kWh"
    if sz is not None:
        fazit_auto = t(
            f"Ein Batteriespeicher ist {am_standort(kunde)} unter den Marktbedingungen {jahr} wirtschaftlich "
            f"attraktiv. Die detailliert analysierte Variante ({anlage}) erzielt "
            f"einen Nettogewinn von {chf(b['netto'])} pro Jahr und amortisiert sich in "
            f"{jahre(b['amortisationsdauer_j'])}. Entscheidend für die Wahl der Grösse ist die "
            f"Risikobereitschaft. Je grösser der Speicher, desto höher ist der mögliche Gewinn, aber auch die "
            f"Abhängigkeit von den Preisen für Regelleistung.",
            f"Un stockage par batterie est économiquement intéressant {am_standort(kunde)} dans les conditions de marché "
            f"{jahr}. La variante analysée en détail ({anlage}) dégage un bénéfice net de {chf(b['netto'])} par an et "
            f"s’amortit en {jahre(b['amortisationsdauer_j'])}. Le choix de la taille dépend avant tout de la propension "
            "au risque : plus le stockage est grand, plus le bénéfice possible est élevé, mais plus la dépendance aux "
            "prix de la puissance de réglage est forte.")
    else:
        if b["netto"] > 0:
            bewertung = t("wirtschaftlich attraktiv", "économiquement intéressant")
        else:
            bewertung = t("unter den getroffenen Annahmen nicht wirtschaftlich",
                          "non rentable selon les hypothèses retenues")
        fazit_auto = t(
            f"Ein Batteriespeicher mit {anlage} ist {am_standort(kunde)} "
            f"unter den Marktbedingungen {jahr} {bewertung}. Er erzielt einen Nettogewinn von {chf(b['netto'])} pro "
            f"Jahr und amortisiert sich in {jahre(b['amortisationsdauer_j'])}.",
            f"Un stockage par batterie de {anlage} est {bewertung} {am_standort(kunde)} dans les conditions de marché "
            f"{jahr}. Il dégage un bénéfice net de {chf(b['netto'])} par an et s’amortit en "
            f"{jahre(b['amortisationsdauer_j'])}.") + nebeneffekte_text(b, k)
    fazit = kunde.get("texte", {}).get("fazit") or fazit_auto
    y -= para(c, fazit, M, y, CW, S(9.2)) + 4 * mm
    hinweis = t(f"Alle Ergebnisse beruhen auf historischen Daten {periode(b)['phrase']} "
                "(" + datenarten(b) + "). Sie zeigen, was der Speicher unter diesen Bedingungen "
                "erwirtschaftet hätte. Zukünftige Erträge können davon abweichen. Die Ergebnisse sind deshalb keine "
                "Garantie für die Wirtschaftlichkeit in den kommenden Jahren.",
                f"Tous les résultats reposent sur des données historiques {periode(b)['phrase']} "
                "(" + datenarten(b) + "). Ils montrent ce que le stockage aurait rapporté dans ces conditions. Les revenus "
                "futurs peuvent s’en écarter. Les résultats ne constituent donc pas une garantie de rentabilité pour les "
                "années à venir.")
    y -= d.callout(M, y, CW, hinweis, titel=t("Wichtiger Hinweis: Berechnung auf Basis historischer Daten",
                                              "Remarque importante : calcul basé sur des données historiques"),
                   farbe=C["amber"], fill=C["amber_pale"]) + 4 * mm
    return y


KONTAKT_H = 34 * mm


def disclaimer():
    return t("<b>Haftungsausschluss.</b> Alle Berechnungen sind unverbindlich. Die Fleco Power AG übernimmt keine "
             "Verantwortung für deren Genauigkeit oder Vollständigkeit. Jegliche Haftung aus der Verwendung oder "
             "Nichtverwendung der in diesem Bericht präsentierten Informationen ist ausgeschlossen. Alle angenommenen "
             "Hypothesen werden im Bericht transparent dargestellt. Die Berechnungen beruhen auf Daten aus der Vergangenheit "
             "und stellen keine Garantie für zukünftige Erträge dar.",
             "<b>Exclusion de responsabilité.</b> Tous les calculs sont fournis sans engagement. Fleco Power AG décline "
             "toute responsabilité quant à leur exactitude ou leur exhaustivité. Toute responsabilité découlant de "
             "l’utilisation ou de la non-utilisation des informations présentées dans ce rapport est exclue. Toutes les "
             "hypothèses retenues sont présentées de manière transparente dans le rapport. Les calculs reposent sur des "
             "données du passé et ne constituent aucune garantie de revenus futurs.")


def abschluss_block(d: Doc, kunde):
    """Kontaktbox + Haftungsausschluss, unten auf der Seite verankert."""
    c = d.c
    y0 = 20 * mm
    rrect(c, M, y0, CW, KONTAKT_H, 3 * mm, fill=C["pale"])
    c.setFont("F-B", 11); c.setFillColor(HexColor(C["dark"]))
    c.drawString(M + 6 * mm, y0 + KONTAKT_H - 8 * mm, t("Bei Fragen stehen wir Ihnen jederzeit gerne zur Verfügung.",
                                                         "Nous restons volontiers à votre disposition pour toute question."))
    # Kontaktangaben aus der Kunden-JSON ("contact": name, function, phone, email); leere Felder entfallen
    k = kunde.get("kontakt") or {}
    l1 = [f"<b>{k['name']}</b>" if k.get("name") else "", k.get("funktion") or "", "Fleco Power AG"]
    l2 = [k.get("telefon") or "+41 52 209 04 04", k.get("email") or "info@flecopower.ch", "www.flecopower.ch"]
    para(c, "<br/>".join(z for z in l1 if z), M + 6 * mm, y0 + KONTAKT_H - 12 * mm, 45 * mm, S(8.8))
    para(c, "<br/>".join(l2), M + 52 * mm, y0 + KONTAKT_H - 12 * mm, 50 * mm, S(8.8))
    para(c, disclaimer(), M, y0 + KONTAKT_H + 3 * mm + 14 * mm, CW, S(7.2, C["grey"]))
    # Fleco-Illustration unten rechts in der Kontaktbox (rechts neben den Kontaktangaben)
    illu = ASSETS / "fleco_illustration.png"
    if illu.exists():
        ir = ImageReader(str(illu))
        iw, ih = ir.getSize()
        w_max, h_max = 64 * mm, KONTAKT_H - 4 * mm
        w = min(w_max, h_max * iw / ih)
        h = w * ih / iw
        c.drawImage(ir, M + CW - w - 3 * mm, y0 + 2 * mm, w, h, mask="auto")


ABSCHLUSS_RESERVE = 20 * mm + KONTAKT_H + 19 * mm


def seite_hinweise(d: Doc, kunde):
    d.kapitel(t("Hinweise & Kontakt", "Remarques & contact"))
    abschluss_block(d, kunde)


# =============================================================================
# 9) Main
# =============================================================================
def build(bericht, sweep, kunde_json, out, sprache=None):
    """sprache: 'DE' oder 'FR'. Ohne Angabe gilt "report_language" aus dem Kunden-JSON, sonst DE."""
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    import tempfile, shutil
    tmp = Path(tempfile.mkdtemp(prefix="fleco_charts_"))  # Grafiken nur temporär

    kunde = bereinige_kundendaten(lade_kunden_json(kunde_json))
    setze_sprache(sprache or kunde.get("report_language") or "DE")
    print(f"  Report language: {SPRACHE}")
    b = parse_bericht(bericht)
    k = kennzahlen(b, kunde)
    df = parse_sweep(sweep) if sweep else None
    sz = (sizing(df, kunde.get("ziel_kapitalverzinsung_pct"), netzanschluss_kw(b, kunde))
          if df is not None else None)
    kunde["_hat_sweep"] = sz is not None
    if sz is not None:
        sz["detail_konsistent"] = detail_konsistent(b, sz)
        if not sz["detail_konsistent"]:
            print("WARNING: detailed variant does not match the sweep (see QA) -> not shown in the trade-off chart.")

    qa = plausibilitaet(b, k, sz)
    # Fehlende Kundendaten (leer oder Vorlagen-Platzhalter) -> Bericht noch nicht versandfähig
    for pfad, wert in (("customer.company", auftraggeber(kunde)), ("project.name", projekt(kunde)),
                       ("project.site", standort(kunde)), ("report_date", kunde.get("bericht_datum"))):
        if not wert:
            qa.append(f"[!! ] Customer data missing: {pfad} (left out of the report)")
    if os.environ.get("BATTERIE_KONSOLE", "kompakt").strip().lower() == "voll":
        print("\n".join(["Plausibility checks:"] + qa))
    else:
        offen = [q for q in qa if q.startswith("[!!")]
        print(f"  Plausibility checks: {sum(q.startswith('[OK') for q in qa)} OK, {len(offen)} open"
              + (" (details in the QA file)" if offen else ""))
    (out.with_name(out.stem + "_QA.txt")).write_text("\n".join(qa), encoding="utf-8")

    ch = {
        "donut": chart_donut(k, tmp / "donut.png", b),
        "waterfall": chart_waterfall(b, k, tmp / "waterfall.png"),
        "sens": chart_sensitivitaet(b, k, tmp / "sens.png", tuple(kunde.get("sensitivitaet_bereich_pct", [-50, 50]))),
        "schema": chart_schema(b, k, tmp / "schema.png"),
    }
    if kunde.get("monatsspitzen_ohne_kw") and kunde.get("monatsspitzen_mit_kw"):
        ch["spitzen"] = chart_lastspitzen(kunde["monatsspitzen_ohne_kw"], kunde["monatsspitzen_mit_kw"],
                                          tmp / "spitzen.png")
    if sz is not None:
        ch["heat"] = chart_heatmaps(sz, tmp / "heat.png")
        ch["trade"] = chart_tradeoff(sz, b, tmp / "trade.png")

    import io
    # Abschnitte im Fluss: ein Abschnitt beginnt auf der laufenden Seite, wenn er dort ganz Platz hat.
    abschnitte = [lambda d, y: seite_ausgangslage(d, b, k, ch, y),
                  lambda d, y: seite_methodik(d, b, k, y),
                  *([lambda d, y: seite_wirkung(d, b, ch, kunde, y)] if wirkung_relevant(b) else []),
                  lambda d, y: seite_wirtschaft(d, b, k, ch, y),
                  lambda d, y: seite_risiko(d, b, k, ch, y)]
    if sz is not None:
        abschnitte.append(lambda d, y: seite_dimensionierung(d, b, sz, ch, y))
    fazit = lambda d, y: seite_empfehlung(d, b, k, sz, kunde, y)

    def hoehe(f):
        """Höhe eines Abschnitts durch Probe-Zeichnen auf einer Schmierseite."""
        sd = Doc(io.BytesIO(), kunde, b)
        sd.total = 0
        sd.new_page()
        return Doc.TOP - f(sd, Doc.TOP)

    hoehen = [hoehe(f) for f in abschnitte]
    h_fazit = hoehe(fazit) + (ABSCHLUSS_RESERVE - Doc.BOTTOM)   # Fazit möglichst mit Kontaktbox
    ABSTAND = 12 * mm

    def render(target, total):
        d = Doc(target, kunde, b)
        d.total = total
        d.new_page(); seite_titel(d, b, k, sz, ch); d.footer()

        def neue_seite():
            d.new_page(); d.seitenkopf()
            return Doc.TOP

        y = neue_seite()
        for f, h in list(zip(abschnitte, hoehen)) + [(fazit, h_fazit)]:
            if y < Doc.TOP:                                  # Seite enthält schon einen Abschnitt
                if y - ABSTAND - h < Doc.BOTTOM:
                    d.footer(); y = neue_seite()
                else:
                    y -= ABSTAND
            y = f(d, y)
        if y >= ABSCHLUSS_RESERVE:
            abschluss_block(d, kunde)
            d.footer()
        else:
            d.footer(); neue_seite(); seite_hinweise(d, kunde); d.footer()
        d.c.save()
        return d.page

    n = render(io.BytesIO(), 0)
    render(str(out), n)
    shutil.rmtree(tmp, ignore_errors=True)
    print(f"\nReport created: {out}")
    return out


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Fleco Kundenbericht Batteriespeicher")
    ap.add_argument("--bericht", required=True)
    ap.add_argument("--sweep", default=None)
    ap.add_argument("--kunde", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--lang", default=None, type=str.upper, choices=list(SPRACHEN),
                    help="Report language DE or FR (default: report_language in the customer JSON, else DE)")
    a = ap.parse_args()
    build(a.bericht, a.sweep, a.kunde, a.out, a.lang)
