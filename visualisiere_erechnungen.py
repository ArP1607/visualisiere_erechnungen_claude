#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
visualisiere_erechnungen.py
===========================

Visualisiert elektronische Rechnungen (XRechnung / ZUGFeRD / Factur-X)
als layout-orientierte PDF-Datei.

Eingang:  Verzeichnis mit *.xml und/oder *.pdf
Ausgang:  Pro Datei eine PDF "<basename>_visualisiert.pdf" im selben Verzeichnis;
          erfolgreich verarbeitete Quelldateien werden mit fuehrendem "_" umbenannt.

Unterstuetzte XML-Formate:
  - CII  (UN/CEFACT CrossIndustryInvoice)         -> ZUGFeRD / Factur-X / XRechnung-CII
  - UBL  (OASIS Universal Business Language)      -> XRechnung-UBL / PEPPOL BIS Billing 3.0

Layout:
  Wird zur Laufzeit aus 'visualisiere_erechnungen.layout.json' (Skript-Root)
  geladen. Fehlt die Datei, wird ein definierter Defaultsatz benutzt
  und der Fehlfall klar geloggt.

Aufruf:
  python visualisiere_erechnungen.py "<eingangsverzeichnis>"
"""

from __future__ import annotations

# ----------------------------------------------------------------------------
# BUILD-ID  (klare, eindeutige Kennzeichnung dieser Skript-Version)
# ----------------------------------------------------------------------------
BUILD_ID = "visualisiere_erechnungen-2026.06.23-r1"

# ----------------------------------------------------------------------------
# Standardbibliothek
# ----------------------------------------------------------------------------
import argparse
import json
import logging
import os
import re
import sys
import traceback
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Callable, Dict, Iterable, List, Optional, Tuple

# ----------------------------------------------------------------------------
# Drittanbieter-Bibliotheken (mit aussagekraeftiger Fehlermeldung)
# ----------------------------------------------------------------------------
try:
    from lxml import etree
except ImportError as e:  # pragma: no cover
    print("FEHLER: lxml ist nicht installiert. Bitte 'pip install lxml' ausfuehren.", file=sys.stderr)
    raise

try:
    from pypdf import PdfReader  # type: ignore
    from pypdf.generic import (
        ArrayObject,
        DictionaryObject,
        EncodedStreamObject,
        StreamObject,
        IndirectObject,
        ByteStringObject,
        TextStringObject,
    )
except ImportError as e:  # pragma: no cover
    print("FEHLER: pypdf ist nicht installiert. Bitte 'pip install pypdf' ausfuehren.", file=sys.stderr)
    raise

try:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.pdfbase import pdfmetrics
    from reportlab.platypus import (
        BaseDocTemplate,
        Frame,
        KeepTogether,
        PageBreak,
        PageTemplate,
        Paragraph,
        Spacer,
        Table,
        TableStyle,
    )
    from reportlab.pdfgen import canvas as rl_canvas
except ImportError as e:  # pragma: no cover
    print("FEHLER: reportlab ist nicht installiert. Bitte 'pip install reportlab' ausfuehren.", file=sys.stderr)
    raise


# ============================================================================
# LOGGING
# ============================================================================
def _configure_logging() -> logging.Logger:
    log = logging.getLogger("visualisiere_erechnungen")
    if log.handlers:
        return log
    log.setLevel(logging.INFO)
    handler = logging.StreamHandler(sys.stdout)
    fmt = logging.Formatter(
        fmt="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )
    handler.setFormatter(fmt)
    log.addHandler(handler)
    log.propagate = False
    return log


LOG = _configure_logging()


# ============================================================================
# NAMESPACES (CII + UBL)
# ============================================================================
NS_CII = {
    "rsm": "urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100",
    "ram": "urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100",
    "udt": "urn:un:unece:uncefact:data:standard:UnqualifiedDataType:100",
    "qdt": "urn:un:unece:uncefact:data:standard:QualifiedDataType:100",
}

NS_UBL = {
    "ubl": "urn:oasis:names:specification:ubl:schema:xsd:Invoice-2",
    "cn":  "urn:oasis:names:specification:ubl:schema:xsd:CreditNote-2",
    "cac": "urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2",
    "cbc": "urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2",
}


# ============================================================================
# MENGENEINHEITEN-MAPPING (UN/ECE Rec. 20 + branchenuebliche Faelle)
# ----------------------------------------------------------------------------
# - Bewusste, fachlich korrekte Zuordnungen (z. B. Z62 -> LE, nicht "Stueck")
# - Unbekannte Codes werden NICHT zerstoert, sondern unveraendert ausgegeben
# ============================================================================
UNIT_CODE_MAP: Dict[str, str] = {
    # Stueckzahlen
    "H87": "Stk",
    "C62": "Stk",   # one (dimensionless)
    "EA":  "Stk",
    "PCE": "Stk",
    "NAR": "Stk",
    "PR":  "Paar",
    # Logistische/proprietaere Einheiten
    "Z62": "LE",    # Z62 wird haeufig fuer Leistungseinheit (LE) verwendet
    "Z3":  "LE",
    "ZZ":  "ZZ",
    # Laenge
    "MMT": "mm",
    "CMT": "cm",
    "MTR": "m",
    "KMT": "km",
    # Flaeche
    "MMK": "mm²",
    "CMK": "cm²",
    "MTK": "m²",
    "HAR": "ha",
    # Volumen
    "MMQ": "mm³",
    "CMQ": "cm³",
    "MTQ": "m³",
    "LTR": "l",
    "MLT": "ml",
    "HLT": "hl",
    # Gewicht
    "MGM": "mg",
    "GRM": "g",
    "KGM": "kg",
    "TNE": "t",
    # Zeit
    "SEC": "Sek",
    "MIN": "Min",
    "HUR": "Std",
    "DAY": "Tag",
    "WEE": "Wo",
    "MON": "Mon",
    "ANN": "Jahr",
    # Verpackung
    "PK":  "Pck",
    "BX":  "Krt",
    "CT":  "Krt",
    "PA":  "Pck",
    "SET": "Set",
    "ROL": "Rol",
    # Preis-/Mengen-Sonderfaelle
    "P1":  "%",
    "PR":  "Paar",
    "LS":  "psch",
}


def map_unit_code(code: Optional[str]) -> str:
    """Bildet UN-Mengeneinheitencodes auf lesbare Kuerzel ab.
    Unbekannte Codes werden unveraendert zurueckgegeben."""
    if not code:
        return ""
    code = code.strip()
    if not code:
        return ""
    return UNIT_CODE_MAP.get(code, code)


# ============================================================================
# DOKUMENTTYP-MAPPING (BT-3 TypeCode -> Klartext)
# ============================================================================
DOC_TYPE_MAP: Dict[str, str] = {
    "380": "Rechnung",
    "381": "Gutschrift (Belastungsanzeige)",
    "383": "Belastungsanzeige",
    "384": "Rechnungskorrektur",
    "386": "Vorauszahlungsrechnung",
    "389": "Selbstfakturierung (ERS)",
    "326": "Teilrechnung",
    "875": "Bauleistungsrechnung",
    "876": "Teil-Bauleistungsrechnung",
    "877": "Schlussrechnung Bauleistung",
    "751": "Buchungshilfe / Pro-forma",
}


def map_doc_type(code: Optional[str]) -> str:
    if not code:
        return "Rechnung"
    code = code.strip()
    return DOC_TYPE_MAP.get(code, f"Rechnung (TypeCode {code})")


# ============================================================================
# DATEN-MODELL (normalisierte Zwischenrepraesentation)
# ============================================================================
@dataclass
class Party:
    name: str = ""
    branch_name: str = ""
    street: str = ""
    additional_street: str = ""
    postcode: str = ""
    city: str = ""
    country: str = ""
    vat_id: str = ""
    tax_id: str = ""
    contact_name: str = ""
    phone: str = ""
    fax: str = ""
    email: str = ""
    gln: str = ""
    customer_no: str = ""

    def has_content(self) -> bool:
        return any([
            self.name, self.branch_name, self.street, self.additional_street,
            self.postcode, self.city, self.country,
            self.vat_id, self.tax_id, self.contact_name, self.phone, self.email,
            self.gln, self.customer_no,
        ])


@dataclass
class InvoiceLine:
    position: str = ""
    article_number: str = ""        # SellerAssignedID
    buyer_article_number: str = ""  # BuyerAssignedID
    global_id: str = ""             # GlobalID (z. B. EAN)
    description: str = ""
    quantity: str = ""
    unit: str = ""
    unit_price: str = ""
    price_unit_qty: str = ""        # Preiseinheit / BasisQuantity
    price_unit_code: str = ""
    line_total: str = ""
    vat_rate: str = ""
    # Subrow-Details
    despatch_no: str = ""
    despatch_date: str = ""
    weight: str = ""
    buyer_accounting_reference: str = ""   # BT-133, CII: ram:ReceivableSpecifiedTradeAccountingAccount/ram:ID (Position), UBL: cbc:AccountingCost
    notes: List[str] = field(default_factory=list)


@dataclass
class PaymentMeans:
    type_code: str = ""
    type_text: str = ""
    information: str = ""
    iban: str = ""
    bic: str = ""
    account_holder: str = ""
    bank_name: str = ""


@dataclass
class Totals:
    line_total: str = ""
    tax_basis_total: str = ""
    tax_total: str = ""
    grand_total: str = ""
    prepaid_amount: str = ""
    due_payable_amount: str = ""
    rounding_amount: str = ""
    allowance_total: str = ""
    charge_total: str = ""


@dataclass
class TaxBreakdown:
    category_code: str = ""
    rate_percent: str = ""
    basis_amount: str = ""
    calculated_amount: str = ""
    exemption_reason: str = ""


@dataclass
class Invoice:
    # Quelle
    source_format: str = ""        # "CII" | "UBL"
    source_origin: str = ""        # "XML-DATEI" | "EINGEBETTETE-XML-AUS-PDF"
    profile_uri: str = ""
    # Kopfdaten
    invoice_number: str = ""
    invoice_date: str = ""
    due_date: str = ""
    type_code: str = ""
    type_text: str = ""
    currency: str = ""
    buyer_reference: str = ""
    buyer_order_reference: str = ""
    seller_order_reference: str = ""
    despatch_advice_no: str = ""
    despatch_advice_date: str = ""
    contract_reference: str = ""
    project_reference: str = ""
    buyer_accounting_reference: str = ""  # BT-19, CII: ram:ReceivableSpecifiedTradeAccountingAccount/ram:ID (Header), UBL: /Invoice/cbc:AccountingCost
    # Parteien
    seller: Party = field(default_factory=Party)
    buyer: Party = field(default_factory=Party)
    ship_to: Party = field(default_factory=Party)
    payee: Party = field(default_factory=Party)
    tax_representative: Party = field(default_factory=Party)
    # Zahlung
    payment: PaymentMeans = field(default_factory=PaymentMeans)
    payment_terms_text: str = ""
    # Steuer
    tax_breakdown: List[TaxBreakdown] = field(default_factory=list)
    # Summen
    totals: Totals = field(default_factory=Totals)
    # Positionen
    lines: List[InvoiceLine] = field(default_factory=list)
    # Kopf-/Freitexte
    notes: List[str] = field(default_factory=list)


# ============================================================================
# ARGUMENT PARSING
# ============================================================================
def parse_args(argv: Optional[List[str]] = None) -> argparse.Namespace:
    """Parsed die Kommandozeile.

    Erwartet ein positionales Argument: <eingangsverzeichnis>.
    """
    parser = argparse.ArgumentParser(
        prog="visualisiere_erechnungen.py",
        description="Visualisiert E-Rechnungen (XRechnung/ZUGFeRD/Factur-X) als PDF.",
    )
    parser.add_argument(
        "input_dir",
        type=str,
        help="Verzeichnis mit XML- und/oder PDF-Eingangsdateien.",
    )
    parser.add_argument(
        "--layout",
        type=str,
        default="",
        help="Optionaler Pfad zur Layout-JSON (Default: visualisiere_erechnungen.layout.json neben dem Skript).",
    )
    parser.add_argument(
        "--quiet", action="store_true",
        help="Reduziert die Logausgabe auf Warnungen und Fehler.",
    )
    args = parser.parse_args(argv)
    if args.quiet:
        LOG.setLevel(logging.WARNING)
    return args


# ============================================================================
# LAYOUT-LADEN
# ============================================================================
DEFAULT_LAYOUT: Dict[str, Any] = {
    "layout_name": "default_inline_fallback",
    "version": 1,
    "page": {
        "size": "A4",
        "orientation": "portrait",
        "margins_mm": {"left": 14, "right": 14, "top": 12, "bottom": 12},
    },
    "fonts": {
        "family_regular": "Helvetica",
        "family_bold": "Helvetica-Bold",
        "title_size_pt": 17,
        "section_size_pt": 9.5,
        "body_size_pt": 8.5,
        "small_size_pt": 7.2,
        "table_header_size_pt": 8.0,
        "table_body_size_pt": 8.0,
        "line_height_factor": 1.15,
    },
    "colors": {
        "text": "#111111",
        "border": "#2b2b2b",
        "section_fill": "#e9e9e9",
        "muted": "#505050",
    },
    "regions": {
        "items_table": {
            "columns": [
                {"key": "position",       "label": "Pos.",          "w_mm": 12, "align": "left"},
                {"key": "article_number", "label": "Artikelnummer", "w_mm": 25, "align": "left"},
                {"key": "description",    "label": "Bezeichnung",   "w_mm": 55, "align": "left"},
                {"key": "quantity",       "label": "Menge",         "w_mm": 18, "align": "right"},
                {"key": "unit",           "label": "ME",            "w_mm": 10, "align": "center"},
                {"key": "unit_price",     "label": "Einzelpreis",   "w_mm": 22, "align": "right"},
                {"key": "price_unit",     "label": "PE",            "w_mm": 10, "align": "center"},
                {"key": "line_total",     "label": "Wert",          "w_mm": 20, "align": "right"},
                {"key": "vat_rate",       "label": "U %",           "w_mm": 10, "align": "right"},
            ],
        },
    },
}


def _script_dir() -> Path:
    try:
        return Path(__file__).resolve().parent
    except NameError:
        return Path.cwd()


def load_layout(explicit_path: str = "") -> Dict[str, Any]:
    """Laedt die Layout-JSON. Faellt bei Fehlen sauber auf Defaults zurueck."""
    candidates: List[Path] = []
    if explicit_path:
        candidates.append(Path(explicit_path))
    candidates.append(_script_dir() / "visualisiere_erechnungen.layout.json")
    candidates.append(Path.cwd() / "visualisiere_erechnungen.layout.json")

    for cand in candidates:
        try:
            if cand.is_file():
                with cand.open("r", encoding="utf-8") as fh:
                    data = json.load(fh)
                LOG.info("Layout geladen aus: %s (layout_name=%s)",
                         cand, data.get("layout_name", "?"))
                return data
        except Exception as e:
            LOG.error("Layout-Datei %s konnte nicht geladen werden: %s", cand, e)

    LOG.warning(
        "Layout-Datei 'visualisiere_erechnungen.layout.json' wurde NICHT gefunden. "
        "Verwende internen Default-Layoutsatz. Geprueft wurde: %s",
        ", ".join(str(c) for c in candidates),
    )
    return DEFAULT_LAYOUT


# ============================================================================
# SELBSTPRUEFUNG (startup_selfcheck)
# ============================================================================
REQUIRED_FUNCTIONS: List[str] = [
    "parse_args",
    "startup_selfcheck",
    "extract_pdf_text",
    "extract_embedded_xml_from_pdf",
    "detect_xml_format",
    "parse_invoice",
    "parse_invoice_cii",
    "parse_invoice_ubl",
    "build_document",
    "collect_input_files",
    "process_file",
    "load_layout",
    "main",
]


def startup_selfcheck() -> None:
    """Prueft beim Start, ob alle Pflichtfunktionen vorhanden und callable sind.

    Wird eine Pflichtfunktion vermisst, wird das Skript mit klarer
    Fehlermeldung abgebrochen, bevor irgendeine Datei verarbeitet wird.
    """
    LOG.info("Startup-Selfcheck laeuft ... (BUILD_ID=%s)", BUILD_ID)
    g = globals()
    missing: List[str] = []
    not_callable: List[str] = []
    for name in REQUIRED_FUNCTIONS:
        if name not in g:
            missing.append(name)
        elif not callable(g[name]):
            not_callable.append(name)
    if missing or not_callable:
        msg_parts = []
        if missing:
            msg_parts.append("FEHLEND: " + ", ".join(missing))
        if not_callable:
            msg_parts.append("NICHT AUFRUFBAR: " + ", ".join(not_callable))
        raise RuntimeError(
            "startup_selfcheck() fehlgeschlagen - Pflichtfunktionen fehlen: "
            + "; ".join(msg_parts)
        )
    LOG.info("Startup-Selfcheck OK (%d Pflichtfunktionen vorhanden).", len(REQUIRED_FUNCTIONS))


# ============================================================================
# DATEIAUSWAHL
# ============================================================================
SKIP_SUFFIX_PATTERNS = (
    "_visualisiert.pdf",
    "_visualisiert.PDF",
)


def collect_input_files(input_dir: Path) -> List[Path]:
    """Sammelt alle relevanten Eingangsdateien (XML / PDF).

    Ausgeschlossen werden:
      - Dateien, deren Name mit '_' beginnt (= bereits verarbeitet markiert)
      - Bereits erzeugte Visualisate (*_visualisiert.pdf)
      - Versteckte Dateien (.*) und nicht-Dateien
    """
    if not input_dir.exists():
        raise FileNotFoundError(f"Eingangsverzeichnis existiert nicht: {input_dir}")
    if not input_dir.is_dir():
        raise NotADirectoryError(f"Eingangspfad ist kein Verzeichnis: {input_dir}")

    files: List[Path] = []
    for entry in sorted(input_dir.iterdir()):
        if not entry.is_file():
            continue
        name = entry.name
        if name.startswith(".") or name.startswith("_"):
            continue
        lower = name.lower()
        if lower.endswith("_visualisiert.pdf"):
            continue
        if not (lower.endswith(".xml") or lower.endswith(".pdf")):
            continue
        files.append(entry)
    return files


# ============================================================================
# PDF-TEXT-EXTRAKTION (Diagnose / Hilfe)
# ============================================================================
def extract_pdf_text(pdf_path: Path) -> str:
    """Extrahiert den sichtbaren Text einer PDF (best-effort).

    Wird primaer fuer Diagnose-/Heuristikzwecke benutzt (z. B. wenn keine
    eingebettete XML gefunden wurde, kann man hieraus erkennen, ob es
    sich ueberhaupt um eine Rechnung handelt). Niemals zur fachlichen
    Auswertung der Rechnungsdaten benutzen - dafuer ist ausschliesslich
    die XML zustaendig.
    """
    text_parts: List[str] = []
    try:
        reader = PdfReader(str(pdf_path))
        for page in reader.pages:
            try:
                t = page.extract_text() or ""
            except Exception:
                t = ""
            if t:
                text_parts.append(t)
    except Exception as e:
        LOG.debug("extract_pdf_text: Fehler bei %s: %s", pdf_path.name, e)
        return ""
    return "\n".join(text_parts)


# ============================================================================
# EINGEBETTETE XML AUS PDF EXTRAHIEREN  (robust, mehrere Fallbacks)
# ============================================================================
ZUGFERD_XML_NAMES = (
    "factur-x.xml",
    "zugferd-invoice.xml",
    "ZUGFeRD-invoice.xml",
    "zugferd-rechnung.xml",
    "xrechnung.xml",
    "order-x.xml",
)


def _decode_pdf_string(obj: Any) -> str:
    """Wandelt einen pypdf-Stringobject in str um."""
    if obj is None:
        return ""
    try:
        if isinstance(obj, bytes):
            try:
                return obj.decode("utf-8")
            except UnicodeDecodeError:
                return obj.decode("latin-1", errors="replace")
        # pypdf TextStringObject / ByteStringObject
        return str(obj)
    except Exception:
        return ""


def _stream_to_bytes(stream_obj: Any) -> Optional[bytes]:
    """Holt die Rohbytes aus einem pypdf-Streamobjekt."""
    if stream_obj is None:
        return None
    try:
        if isinstance(stream_obj, IndirectObject):
            stream_obj = stream_obj.get_object()
    except Exception:
        pass
    # bevorzugt get_data (decodiert komprimiert)
    try:
        if hasattr(stream_obj, "get_data"):
            data = stream_obj.get_data()
            if data:
                return data
    except Exception:
        pass
    try:
        if hasattr(stream_obj, "_data"):
            d = stream_obj._data
            if isinstance(d, bytes) and d:
                return d
    except Exception:
        pass
    return None


def _looks_like_invoice_xml(b: bytes) -> bool:
    """Heuristik: Sind das XML-Bytes einer CII- oder UBL-Rechnung?"""
    if not b or len(b) < 50:
        return False
    head = b[:4096].lower()
    if b"<?xml" not in head and b"<rsm:crossindustryinvoice" not in head \
       and b"<crossindustryinvoice" not in head \
       and b"<invoice" not in head \
       and b"<creditnote" not in head:
        # XML-Header oder bekannter Wurzel-Tag-Anfang fehlt -> kein Treffer
        # (Wir akzeptieren beide Schreibweisen.)
        return False
    if b"crossindustryinvoice" in head:
        return True
    if b"oasis:names:specification:ubl:schema:xsd:invoice-2" in head:
        return True
    if b"oasis:names:specification:ubl:schema:xsd:creditnote-2" in head:
        return True
    # Manchmal stehen die Namespaces erst weiter hinten:
    body = b[:200_000].lower()
    if b"crossindustryinvoice" in body:
        return True
    if b"oasis:names:specification:ubl:schema:xsd:invoice-2" in body:
        return True
    if b"oasis:names:specification:ubl:schema:xsd:creditnote-2" in body:
        return True
    return False


def _extract_via_attachments_api(reader: PdfReader) -> Dict[str, bytes]:
    """Versuch 1: pypdf-eigene .attachments-API."""
    result: Dict[str, bytes] = {}
    try:
        atts = getattr(reader, "attachments", None)
        if not atts:
            return result
        # atts ist i. d. R. dict-aehnlich: name -> list[bytes] (manchmal bytes direkt)
        for name, payload in atts.items():
            try:
                if isinstance(payload, list):
                    for p in payload:
                        if isinstance(p, bytes):
                            result[str(name)] = p
                            break
                elif isinstance(payload, bytes):
                    result[str(name)] = payload
            except Exception:
                continue
    except Exception as e:
        LOG.debug("attachments-API nicht verfuegbar/fehlerhaft: %s", e)
    return result


def _walk_name_tree(node: Any, out: Dict[str, bytes]) -> None:
    """Versuch 2: Name-Tree /EmbeddedFiles rekursiv durchlaufen."""
    if node is None:
        return
    try:
        if isinstance(node, IndirectObject):
            node = node.get_object()
    except Exception:
        return
    if not isinstance(node, DictionaryObject):
        return

    # Blattknoten: /Names = [name1, filespec1, name2, filespec2, ...]
    names = node.get("/Names")
    if isinstance(names, ArrayObject):
        for i in range(0, len(names) - 1, 2):
            try:
                key = _decode_pdf_string(names[i])
                filespec = names[i + 1]
                if isinstance(filespec, IndirectObject):
                    filespec = filespec.get_object()
                if not isinstance(filespec, DictionaryObject):
                    continue
                ef = filespec.get("/EF")
                if isinstance(ef, IndirectObject):
                    ef = ef.get_object()
                if not isinstance(ef, DictionaryObject):
                    continue
                # UF bevorzugen, sonst F
                stream = ef.get("/UF") or ef.get("/F")
                data = _stream_to_bytes(stream)
                if data:
                    # bevorzugter Anzeigename
                    display = filespec.get("/UF") or filespec.get("/F") or key
                    out[_decode_pdf_string(display) or key] = data
            except Exception as e:
                LOG.debug("Name-Tree Eintrag uebersprungen: %s", e)

    # Zwischenknoten: /Kids
    kids = node.get("/Kids")
    if isinstance(kids, ArrayObject):
        for k in kids:
            _walk_name_tree(k, out)


def _extract_via_name_tree(reader: PdfReader) -> Dict[str, bytes]:
    """Versuch 2: Catalog -> /Names -> /EmbeddedFiles (Name-Tree)."""
    result: Dict[str, bytes] = {}
    try:
        root = reader.trailer["/Root"]
        if isinstance(root, IndirectObject):
            root = root.get_object()
        if not isinstance(root, DictionaryObject):
            return result
        names = root.get("/Names")
        if isinstance(names, IndirectObject):
            names = names.get_object()
        if not isinstance(names, DictionaryObject):
            return result
        embedded = names.get("/EmbeddedFiles")
        if isinstance(embedded, IndirectObject):
            embedded = embedded.get_object()
        if not isinstance(embedded, DictionaryObject):
            return result
        _walk_name_tree(embedded, result)
    except Exception as e:
        LOG.debug("Name-Tree-Extraktion fehlgeschlagen: %s", e)
    return result


def _extract_via_af_array(reader: PdfReader) -> Dict[str, bytes]:
    """Versuch 3: /AF-Array im Catalog (PDF/A-3 Associated Files)."""
    result: Dict[str, bytes] = {}
    try:
        root = reader.trailer["/Root"]
        if isinstance(root, IndirectObject):
            root = root.get_object()
        if not isinstance(root, DictionaryObject):
            return result
        af = root.get("/AF")
        if af is None:
            return result
        if isinstance(af, IndirectObject):
            af = af.get_object()
        if not isinstance(af, ArrayObject):
            return result
        for item in af:
            try:
                if isinstance(item, IndirectObject):
                    item = item.get_object()
                if not isinstance(item, DictionaryObject):
                    continue
                ef = item.get("/EF")
                if isinstance(ef, IndirectObject):
                    ef = ef.get_object()
                if not isinstance(ef, DictionaryObject):
                    continue
                stream = ef.get("/UF") or ef.get("/F")
                data = _stream_to_bytes(stream)
                if data:
                    display = item.get("/UF") or item.get("/F") or "embedded.xml"
                    result[_decode_pdf_string(display) or "embedded.xml"] = data
            except Exception:
                continue
    except Exception as e:
        LOG.debug("AF-Array-Extraktion fehlgeschlagen: %s", e)
    return result


def _extract_via_raw_scan(pdf_path: Path) -> Dict[str, bytes]:
    """Versuch 4: harter Rohdaten-Scan der PDF-Datei nach <CrossIndustryInvoice> /
    <Invoice xmlns=...> / <CreditNote xmlns=...>.

    Dieser Fallback greift, wenn weder die pypdf-API noch der Name-Tree den
    Anhang preisgeben - z. B. bei kaputten Object-Streams oder ungewoehnlich
    eingebetteten Anhaengen.
    """
    result: Dict[str, bytes] = {}
    try:
        raw = pdf_path.read_bytes()
    except Exception as e:
        LOG.debug("Rohdaten-Scan: Datei nicht lesbar: %s", e)
        return result

    # Roots, die wir suchen, jeweils mit / ohne Praefix
    patterns = [
        re.compile(rb"<\s*(?:[A-Za-z0-9_]+:)?CrossIndustryInvoice\b[^>]*>", re.IGNORECASE),
        re.compile(rb"<\s*(?:[A-Za-z0-9_]+:)?Invoice\b[^>]*xmlns[^>]*urn:oasis:names:specification:ubl:schema:xsd:Invoice-2[^>]*>", re.IGNORECASE),
        re.compile(rb"<\s*(?:[A-Za-z0-9_]+:)?CreditNote\b[^>]*xmlns[^>]*urn:oasis:names:specification:ubl:schema:xsd:CreditNote-2[^>]*>", re.IGNORECASE),
    ]
    end_patterns = [
        re.compile(rb"</\s*(?:[A-Za-z0-9_]+:)?CrossIndustryInvoice\s*>", re.IGNORECASE),
        re.compile(rb"</\s*(?:[A-Za-z0-9_]+:)?Invoice\s*>", re.IGNORECASE),
        re.compile(rb"</\s*(?:[A-Za-z0-9_]+:)?CreditNote\s*>", re.IGNORECASE),
    ]
    names = ["factur-x.xml", "xrechnung-ubl-invoice.xml", "xrechnung-ubl-creditnote.xml"]

    for start_re, end_re, fallback_name in zip(patterns, end_patterns, names):
        m_start = start_re.search(raw)
        if not m_start:
            continue
        m_end = end_re.search(raw, m_start.end())
        if not m_end:
            continue
        candidate = raw[m_start.start():m_end.end()]
        # XML-Deklaration ggf. davor suchen
        pre = raw.rfind(b"<?xml", max(0, m_start.start() - 200), m_start.start())
        if pre != -1:
            candidate = raw[pre:m_end.end()]
        if _looks_like_invoice_xml(candidate):
            result[fallback_name] = candidate
            break  # Eine Quelle reicht; weitere Funde waeren Duplikate.
    return result


def extract_embedded_xml_from_pdf(pdf_path: Path) -> Tuple[Optional[bytes], Optional[str], Optional[str]]:
    """Holt eingebettete XML aus einer PDF.

    Reihenfolge:
      1. pypdf.attachments
      2. /Names -> /EmbeddedFiles (Name-Tree)
      3. /AF-Array (PDF/A-3 Associated Files)
      4. Roher Rohdaten-Scan nach CII/UBL-Wurzeltags

    Rueckgabe: (xml_bytes | None, filename | None, methode | None)
    """
    methods: List[Tuple[str, Callable[[], Dict[str, bytes]]]] = []
    reader: Optional[PdfReader] = None
    try:
        reader = PdfReader(str(pdf_path))
    except Exception as e:
        LOG.warning("PDF nicht lesbar (%s): %s", pdf_path.name, e)
        reader = None

    if reader is not None:
        methods.append(("attachments-API", lambda: _extract_via_attachments_api(reader)))
        methods.append(("Name-Tree /EmbeddedFiles", lambda: _extract_via_name_tree(reader)))
        methods.append(("/AF-Array (PDF/A-3)", lambda: _extract_via_af_array(reader)))
    methods.append(("Rohdaten-Scan", lambda: _extract_via_raw_scan(pdf_path)))

    # Bevorzugte Anhangsnamen zuerst
    def pick_best(candidates: Dict[str, bytes]) -> Optional[Tuple[str, bytes]]:
        # 1) Bekannte ZUGFeRD/Factur-X Namen bevorzugen
        lower_map = {k.lower(): k for k in candidates}
        for pref in ZUGFERD_XML_NAMES:
            key = lower_map.get(pref.lower())
            if key and _looks_like_invoice_xml(candidates[key]):
                return key, candidates[key]
        # 2) Sonst irgendeine *.xml mit passendem Inhalt
        for k, v in candidates.items():
            if k.lower().endswith(".xml") and _looks_like_invoice_xml(v):
                return k, v
        # 3) Notfalls erstbestes XML-aehnliches Blob
        for k, v in candidates.items():
            if _looks_like_invoice_xml(v):
                return k, v
        return None

    for method_name, fn in methods:
        try:
            candidates = fn() or {}
        except Exception as e:
            LOG.debug("Methode %s warf Ausnahme: %s", method_name, e)
            continue
        if not candidates:
            continue
        picked = pick_best(candidates)
        if picked:
            name, data = picked
            LOG.info("Eingebettete XML gefunden via '%s' (Name=%s, %d Bytes)",
                     method_name, name, len(data))
            return data, name, method_name

    return None, None, None


# ============================================================================
# XML-FORMAT-ERKENNUNG
# ============================================================================
def detect_xml_format(xml_bytes: bytes) -> Optional[str]:
    """Erkennt das XML-Format: 'CII' oder 'UBL'. None, wenn unklar."""
    if not xml_bytes:
        return None
    head = xml_bytes[:8192].lower()
    body = xml_bytes[:200_000].lower()
    if b"crossindustryinvoice" in head or b"crossindustryinvoice" in body:
        return "CII"
    if b"urn:oasis:names:specification:ubl:schema:xsd:invoice-2" in body:
        return "UBL"
    if b"urn:oasis:names:specification:ubl:schema:xsd:creditnote-2" in body:
        return "UBL"
    # Letzter Versuch ueber parse + Wurzeltag
    try:
        root = etree.fromstring(xml_bytes)
        tag = etree.QName(root.tag).localname
        if tag == "CrossIndustryInvoice":
            return "CII"
        if tag in ("Invoice", "CreditNote"):
            return "UBL"
    except Exception:
        return None
    return None


# ============================================================================
# XML -> Invoice  (CII)
# ============================================================================
def _t(elem: Optional[etree._Element]) -> str:
    if elem is None:
        return ""
    if elem.text is None:
        return ""
    return elem.text.strip()


def _first(root: etree._Element, xpath: str, ns: Dict[str, str]) -> Optional[etree._Element]:
    res = root.xpath(xpath, namespaces=ns)
    if res:
        return res[0]
    return None


def _first_text(root: etree._Element, xpath: str, ns: Dict[str, str]) -> str:
    el = _first(root, xpath, ns)
    return _t(el)


def _format_date_yyyymmdd(s: str) -> str:
    s = (s or "").strip()
    if not s:
        return ""
    if len(s) == 8 and s.isdigit():
        return f"{s[6:8]}.{s[4:6]}.{s[0:4]}"
    # ISO-Datum (UBL)
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})", s)
    if m:
        return f"{m.group(3)}.{m.group(2)}.{m.group(1)}"
    return s


def _format_amount(s: str) -> str:
    s = (s or "").strip()
    if not s:
        return ""
    try:
        d = Decimal(s)
    except InvalidOperation:
        return s
    sign = "-" if d < 0 else ""
    d = abs(d)
    # 2 Nachkommastellen, deutsche Formatierung
    quant = d.quantize(Decimal("0.01"))
    int_part, _, frac_part = format(quant, "f").partition(".")
    # Tausenderpunkte
    with_thousands = ""
    while len(int_part) > 3:
        with_thousands = "." + int_part[-3:] + with_thousands
        int_part = int_part[:-3]
    with_thousands = int_part + with_thousands
    return f"{sign}{with_thousands},{frac_part or '00'}"


def _format_quantity(s: str) -> str:
    s = (s or "").strip()
    if not s:
        return ""
    try:
        d = Decimal(s)
    except InvalidOperation:
        return s
    # bis zu 3 Nachkommastellen, Trailing-Zeros entfernen, deutsche Formatierung
    quant = d.quantize(Decimal("0.001"))
    txt = format(quant, "f")
    if "." in txt:
        txt = txt.rstrip("0").rstrip(".")
    sign = ""
    if txt.startswith("-"):
        sign = "-"
        txt = txt[1:]
    int_part, _, frac_part = txt.partition(".")
    with_thousands = ""
    while len(int_part) > 3:
        with_thousands = "." + int_part[-3:] + with_thousands
        int_part = int_part[:-3]
    with_thousands = int_part + with_thousands
    if frac_part:
        return f"{sign}{with_thousands},{frac_part}"
    return f"{sign}{with_thousands}"


def _format_percent(s: str) -> str:
    s = (s or "").strip()
    if not s:
        return ""
    try:
        d = Decimal(s)
    except InvalidOperation:
        return s
    # ganzzahlig falls moeglich, sonst max. 2 Nachkommastellen
    if d == d.to_integral_value():
        return f"{int(d)}"
    txt = format(d.normalize(), "f")
    if "." in txt:
        int_part, _, frac_part = txt.partition(".")
        frac_part = frac_part.rstrip("0")
        if not frac_part:
            return int_part
        return f"{int_part},{frac_part}"
    return txt


def _attr(el: Optional[etree._Element], name: str) -> str:
    if el is None:
        return ""
    return (el.get(name) or "").strip()


def _parse_party_cii(party_el: Optional[etree._Element]) -> Party:
    p = Party()
    if party_el is None:
        return p
    ns = NS_CII
    p.name = _first_text(party_el, "./ram:Name", ns)
    p.gln = _first_text(party_el, "./ram:GlobalID", ns) or _first_text(party_el, "./ram:ID", ns)
    addr = _first(party_el, "./ram:PostalTradeAddress", ns)
    if addr is not None:
        p.street = _first_text(addr, "./ram:LineOne", ns)
        p.additional_street = _first_text(addr, "./ram:LineTwo", ns)
        p.postcode = _first_text(addr, "./ram:PostcodeCode", ns)
        p.city = _first_text(addr, "./ram:CityName", ns)
        p.country = _first_text(addr, "./ram:CountryID", ns)
    # Steuer-IDs
    for tax in party_el.xpath("./ram:SpecifiedTaxRegistration", namespaces=ns):
        tid_el = _first(tax, "./ram:ID", ns)
        scheme = _attr(tid_el, "schemeID").upper()
        tid = _t(tid_el)
        if not tid:
            continue
        if scheme == "VA":
            p.vat_id = tid
        elif scheme == "FC":
            p.tax_id = tid
        else:
            if not p.vat_id:
                p.vat_id = tid
    # Kontakt
    contact = _first(party_el, "./ram:DefinedTradeContact", ns)
    if contact is not None:
        p.contact_name = _first_text(contact, "./ram:PersonName", ns) \
                         or _first_text(contact, "./ram:DepartmentName", ns)
        p.phone = _first_text(contact, "./ram:TelephoneUniversalCommunication/ram:CompleteNumber", ns)
        p.fax = _first_text(contact, "./ram:FaxUniversalCommunication/ram:CompleteNumber", ns)
        p.email = _first_text(contact, "./ram:EmailURIUniversalCommunication/ram:URIID", ns)
    return p


def _parse_party_ubl(party_el: Optional[etree._Element]) -> Party:
    p = Party()
    if party_el is None:
        return p
    ns = NS_UBL
    # Name: bevorzugt cac:PartyName/cbc:Name, Fallback cac:PartyLegalEntity/cbc:RegistrationName
    p.name = _first_text(party_el, "./cac:PartyName/cbc:Name", ns) \
             or _first_text(party_el, "./cac:PartyLegalEntity/cbc:RegistrationName", ns)
    # Adresse
    addr = _first(party_el, "./cac:PostalAddress", ns)
    if addr is not None:
        p.street = _first_text(addr, "./cbc:StreetName", ns)
        p.additional_street = _first_text(addr, "./cbc:AdditionalStreetName", ns)
        p.postcode = _first_text(addr, "./cbc:PostalZone", ns)
        p.city = _first_text(addr, "./cbc:CityName", ns)
        p.country = _first_text(addr, "./cac:Country/cbc:IdentificationCode", ns)
    # USt-IdNr.
    for ts in party_el.xpath("./cac:PartyTaxScheme", namespaces=ns):
        tid = _first_text(ts, "./cbc:CompanyID", ns)
        scheme = _first_text(ts, "./cac:TaxScheme/cbc:ID", ns).upper()
        if not tid:
            continue
        if scheme == "VAT":
            p.vat_id = tid
        elif scheme in ("FC", "LOC", "STNR"):
            p.tax_id = tid
        else:
            if not p.vat_id:
                p.vat_id = tid
    # Kontakt
    contact = _first(party_el, "./cac:Contact", ns)
    if contact is not None:
        p.contact_name = _first_text(contact, "./cbc:Name", ns)
        p.phone = _first_text(contact, "./cbc:Telephone", ns)
        p.email = _first_text(contact, "./cbc:ElectronicMail", ns)
    # GLN / EndpointID
    ep = _first(party_el, "./cbc:EndpointID", ns)
    if ep is not None:
        p.gln = _t(ep)
    return p


def parse_invoice_cii(root: etree._Element) -> Invoice:
    """Parsen einer CII-Rechnung (CrossIndustryInvoice) in unser Modell."""
    ns = NS_CII
    inv = Invoice(source_format="CII")

    # Profil
    inv.profile_uri = _first_text(
        root, ".//rsm:ExchangedDocumentContext/ram:GuidelineSpecifiedDocumentContextParameter/ram:ID", ns,
    )

    # Kopf
    inv.invoice_number = _first_text(root, ".//rsm:ExchangedDocument/ram:ID", ns)
    inv.type_code = _first_text(root, ".//rsm:ExchangedDocument/ram:TypeCode", ns)
    inv.type_text = map_doc_type(inv.type_code)
    inv.invoice_date = _format_date_yyyymmdd(
        _first_text(root, ".//rsm:ExchangedDocument/ram:IssueDateTime/udt:DateTimeString", ns)
    )

    # Kopfnotes (BT-22 / Freitexte)
    for note_el in root.xpath(".//rsm:ExchangedDocument/ram:IncludedNote", namespaces=ns):
        c = _first_text(note_el, "./ram:Content", ns)
        if c:
            inv.notes.append(c)

    # Trade -> Agreement
    agreement = _first(root, ".//rsm:SupplyChainTradeTransaction/ram:ApplicableHeaderTradeAgreement", ns)
    if agreement is not None:
        inv.buyer_reference = _first_text(agreement, "./ram:BuyerReference", ns)
        inv.buyer_order_reference = _first_text(
            agreement, "./ram:BuyerOrderReferencedDocument/ram:IssuerAssignedID", ns
        )
        inv.seller_order_reference = _first_text(
            agreement, "./ram:SellerOrderReferencedDocument/ram:IssuerAssignedID", ns
        )
        inv.contract_reference = _first_text(
            agreement, "./ram:ContractReferencedDocument/ram:IssuerAssignedID", ns
        )
        inv.project_reference = _first_text(
            agreement, "./ram:SpecifiedProcuringProject/ram:ID", ns
        )
        inv.seller = _parse_party_cii(_first(agreement, "./ram:SellerTradeParty", ns))
        inv.buyer = _parse_party_cii(_first(agreement, "./ram:BuyerTradeParty", ns))
        # Steuerbevollmaechtigter Verkaeufer
        inv.tax_representative = _parse_party_cii(
            _first(agreement, "./ram:SellerTaxRepresentativeTradeParty", ns)
        )

    # Trade -> Delivery
    delivery = _first(root, ".//rsm:SupplyChainTradeTransaction/ram:ApplicableHeaderTradeDelivery", ns)
    if delivery is not None:
        inv.ship_to = _parse_party_cii(_first(delivery, "./ram:ShipToTradeParty", ns))
        inv.despatch_advice_no = _first_text(
            delivery, "./ram:DespatchAdviceReferencedDocument/ram:IssuerAssignedID", ns
        )
        inv.despatch_advice_date = _format_date_yyyymmdd(
            _first_text(
                delivery,
                "./ram:DespatchAdviceReferencedDocument/ram:FormattedIssueDateTime/qdt:DateTimeString",
                ns,
            )
            or _first_text(
                delivery,
                "./ram:ActualDeliverySupplyChainEvent/ram:OccurrenceDateTime/udt:DateTimeString",
                ns,
            )
        )

    # Trade -> Settlement
    settlement = _first(root, ".//rsm:SupplyChainTradeTransaction/ram:ApplicableHeaderTradeSettlement", ns)
    if settlement is not None:
        inv.currency = _first_text(settlement, "./ram:InvoiceCurrencyCode", ns)
        inv.payee = _parse_party_cii(_first(settlement, "./ram:PayeeTradeParty", ns))
        # BT-19 Buyer accounting reference / Kostenstelle (Kaeufer/Auftraggeber)
        inv.buyer_accounting_reference = _first_text(
            settlement, "./ram:ReceivableSpecifiedTradeAccountingAccount/ram:ID", ns
        )

        # Zahlungsmittel
        pm = _first(settlement, "./ram:SpecifiedTradeSettlementPaymentMeans", ns)
        if pm is not None:
            inv.payment.type_code = _first_text(pm, "./ram:TypeCode", ns)
            inv.payment.information = _first_text(pm, "./ram:Information", ns)
            inv.payment.iban = _first_text(
                pm, "./ram:PayeePartyCreditorFinancialAccount/ram:IBANID", ns
            )
            inv.payment.account_holder = _first_text(
                pm, "./ram:PayeePartyCreditorFinancialAccount/ram:AccountName", ns
            )
            inv.payment.bic = _first_text(
                pm, "./ram:PayeeSpecifiedCreditorFinancialInstitution/ram:BICID", ns
            )
            inv.payment.bank_name = _first_text(
                pm, "./ram:PayeeSpecifiedCreditorFinancialInstitution/ram:Name", ns
            )

        # Steuer-Aufschluesselung
        for tax in settlement.xpath("./ram:ApplicableTradeTax", namespaces=ns):
            tb = TaxBreakdown(
                category_code=_first_text(tax, "./ram:CategoryCode", ns),
                rate_percent=_format_percent(_first_text(tax, "./ram:RateApplicablePercent", ns)),
                basis_amount=_format_amount(_first_text(tax, "./ram:BasisAmount", ns)),
                calculated_amount=_format_amount(_first_text(tax, "./ram:CalculatedAmount", ns)),
                exemption_reason=_first_text(tax, "./ram:ExemptionReason", ns),
            )
            inv.tax_breakdown.append(tb)

        # Zahlungsbedingungen / Faelligkeit
        terms_texts: List[str] = []
        for terms in settlement.xpath("./ram:SpecifiedTradePaymentTerms", namespaces=ns):
            desc = _first_text(terms, "./ram:Description", ns)
            if desc:
                terms_texts.append(desc)
            due = _format_date_yyyymmdd(
                _first_text(terms, "./ram:DueDateDateTime/udt:DateTimeString", ns)
            )
            if due and not inv.due_date:
                inv.due_date = due
        inv.payment_terms_text = "\n".join(terms_texts)

        # Summen
        summ = _first(settlement, "./ram:SpecifiedTradeSettlementHeaderMonetarySummation", ns)
        if summ is not None:
            inv.totals.line_total = _format_amount(_first_text(summ, "./ram:LineTotalAmount", ns))
            inv.totals.tax_basis_total = _format_amount(_first_text(summ, "./ram:TaxBasisTotalAmount", ns))
            inv.totals.tax_total = _format_amount(_first_text(summ, "./ram:TaxTotalAmount", ns))
            inv.totals.grand_total = _format_amount(_first_text(summ, "./ram:GrandTotalAmount", ns))
            inv.totals.prepaid_amount = _format_amount(_first_text(summ, "./ram:TotalPrepaidAmount", ns))
            inv.totals.due_payable_amount = _format_amount(_first_text(summ, "./ram:DuePayableAmount", ns))
            inv.totals.rounding_amount = _format_amount(_first_text(summ, "./ram:RoundingAmount", ns))
            inv.totals.allowance_total = _format_amount(_first_text(summ, "./ram:AllowanceTotalAmount", ns))
            inv.totals.charge_total = _format_amount(_first_text(summ, "./ram:ChargeTotalAmount", ns))

    # Positionen
    for line_el in root.xpath(".//rsm:SupplyChainTradeTransaction/ram:IncludedSupplyChainTradeLineItem", namespaces=ns):
        line = InvoiceLine()
        line.position = _first_text(line_el, "./ram:AssociatedDocumentLineDocument/ram:LineID", ns)
        # Notes pro Position
        for n in line_el.xpath("./ram:AssociatedDocumentLineDocument/ram:IncludedNote/ram:Content", namespaces=ns):
            txt = _t(n)
            if txt:
                line.notes.append(txt)

        product = _first(line_el, "./ram:SpecifiedTradeProduct", ns)
        if product is not None:
            line.article_number = _first_text(product, "./ram:SellerAssignedID", ns)
            line.buyer_article_number = _first_text(product, "./ram:BuyerAssignedID", ns)
            line.global_id = _first_text(product, "./ram:GlobalID", ns)
            line.description = _first_text(product, "./ram:Name", ns)
            desc = _first_text(product, "./ram:Description", ns)
            if desc and desc not in line.notes:
                line.notes.append(desc)

        # Agreement (Preis)
        ag = _first(line_el, "./ram:SpecifiedLineTradeAgreement", ns)
        if ag is not None:
            np_el = _first(ag, "./ram:NetPriceProductTradePrice", ns)
            if np_el is not None:
                line.unit_price = _format_amount(_first_text(np_el, "./ram:ChargeAmount", ns))
                bq_el = _first(np_el, "./ram:BasisQuantity", ns)
                if bq_el is not None:
                    line.price_unit_qty = _format_quantity(_t(bq_el))
                    line.price_unit_code = _attr(bq_el, "unitCode")

        # Delivery (Menge)
        dl = _first(line_el, "./ram:SpecifiedLineTradeDelivery", ns)
        if dl is not None:
            bq = _first(dl, "./ram:BilledQuantity", ns)
            if bq is not None:
                line.quantity = _format_quantity(_t(bq))
                line.unit = _attr(bq, "unitCode")
            # Position-Lieferschein
            line.despatch_no = _first_text(
                dl, "./ram:DespatchAdviceReferencedDocument/ram:IssuerAssignedID", ns
            )
            line.despatch_date = _format_date_yyyymmdd(
                _first_text(
                    dl,
                    "./ram:DespatchAdviceReferencedDocument/ram:FormattedIssueDateTime/qdt:DateTimeString",
                    ns,
                )
                or _first_text(
                    dl,
                    "./ram:ActualDeliverySupplyChainEvent/ram:OccurrenceDateTime/udt:DateTimeString",
                    ns,
                )
            )

        # Settlement (Steuersatz, Linienwert)
        st = _first(line_el, "./ram:SpecifiedLineTradeSettlement", ns)
        if st is not None:
            line.vat_rate = _format_percent(
                _first_text(st, "./ram:ApplicableTradeTax/ram:RateApplicablePercent", ns)
            )
            line.line_total = _format_amount(
                _first_text(st, "./ram:SpecifiedTradeSettlementLineMonetarySummation/ram:LineTotalAmount", ns)
            )
            # BT-133 Buyer accounting reference / Kostenstelle (Position)
            line.buyer_accounting_reference = _first_text(
                st, "./ram:ReceivableSpecifiedTradeAccountingAccount/ram:ID", ns
            )
            # Gewicht (BG-31 - falls als Charakteristik im Produkt nicht vorhanden, hier per ApplicableProductCharacteristic versuchen)
        # Gewicht via ApplicableProductCharacteristic
        if product is not None:
            for charac in product.xpath("./ram:ApplicableProductCharacteristic", namespaces=ns):
                desc = _first_text(charac, "./ram:Description", ns)
                val = _first_text(charac, "./ram:Value", ns)
                if desc and val:
                    low = desc.lower()
                    if "gewicht" in low or "weight" in low or "kg" in low:
                        line.weight = f"{val}"
                    else:
                        line.notes.append(f"{desc}: {val}")

        line.unit = map_unit_code(line.unit)
        line.price_unit_code = map_unit_code(line.price_unit_code)

        inv.lines.append(line)

    return inv


def parse_invoice_ubl(root: etree._Element) -> Invoice:
    """Parsen einer UBL-Rechnung (Invoice / CreditNote) in unser Modell."""
    ns = NS_UBL
    inv = Invoice(source_format="UBL")

    inv.invoice_number = _first_text(root, "./cbc:ID", ns)
    inv.invoice_date = _format_date_yyyymmdd(_first_text(root, "./cbc:IssueDate", ns))
    inv.due_date = _format_date_yyyymmdd(_first_text(root, "./cbc:DueDate", ns))
    inv.type_code = _first_text(root, "./cbc:InvoiceTypeCode", ns) \
                    or _first_text(root, "./cbc:CreditNoteTypeCode", ns)
    inv.type_text = map_doc_type(inv.type_code)
    inv.currency = _first_text(root, "./cbc:DocumentCurrencyCode", ns)
    inv.buyer_reference = _first_text(root, "./cbc:BuyerReference", ns)
    inv.buyer_order_reference = _first_text(root, "./cac:OrderReference/cbc:ID", ns)
    inv.seller_order_reference = _first_text(root, "./cac:OrderReference/cbc:SalesOrderID", ns)
    inv.contract_reference = _first_text(root, "./cac:ContractDocumentReference/cbc:ID", ns)
    inv.project_reference = _first_text(root, "./cac:ProjectReference/cbc:ID", ns)
    # BT-19 Buyer accounting reference / Kostenstelle (Header)
    inv.buyer_accounting_reference = _first_text(root, "./cbc:AccountingCost", ns)
    inv.profile_uri = _first_text(root, "./cbc:CustomizationID", ns)

    # Notes
    for n in root.xpath("./cbc:Note", namespaces=ns):
        txt = _t(n)
        if txt:
            inv.notes.append(txt)

    # Despatch (Header)
    inv.despatch_advice_no = _first_text(root, "./cac:DespatchDocumentReference/cbc:ID", ns)
    inv.despatch_advice_date = _format_date_yyyymmdd(
        _first_text(root, "./cac:DespatchDocumentReference/cbc:IssueDate", ns)
    )

    # Parteien
    inv.seller = _parse_party_ubl(_first(root, "./cac:AccountingSupplierParty/cac:Party", ns))
    inv.buyer = _parse_party_ubl(_first(root, "./cac:AccountingCustomerParty/cac:Party", ns))
    inv.ship_to = _parse_party_ubl(_first(root, "./cac:Delivery/cac:DeliveryParty", ns))
    inv.payee = _parse_party_ubl(_first(root, "./cac:PayeeParty", ns))
    inv.tax_representative = _parse_party_ubl(_first(root, "./cac:TaxRepresentativeParty", ns))

    # Zahlungsmittel
    pm = _first(root, "./cac:PaymentMeans", ns)
    if pm is not None:
        inv.payment.type_code = _first_text(pm, "./cbc:PaymentMeansCode", ns)
        inv.payment.information = _first_text(pm, "./cbc:PaymentID", ns)
        inv.payment.iban = _first_text(pm, "./cac:PayeeFinancialAccount/cbc:ID", ns)
        inv.payment.account_holder = _first_text(pm, "./cac:PayeeFinancialAccount/cbc:Name", ns)
        inv.payment.bic = _first_text(
            pm, "./cac:PayeeFinancialAccount/cac:FinancialInstitutionBranch/cbc:ID", ns
        )
        inv.payment.bank_name = _first_text(
            pm, "./cac:PayeeFinancialAccount/cac:FinancialInstitutionBranch/cbc:Name", ns
        )

    # Zahlungsbedingungen
    pt_texts: List[str] = []
    for pt in root.xpath("./cac:PaymentTerms", namespaces=ns):
        n = _first_text(pt, "./cbc:Note", ns)
        if n:
            pt_texts.append(n)
    inv.payment_terms_text = "\n".join(pt_texts)

    # Steueraufschluesselung
    for taxtotal in root.xpath("./cac:TaxTotal", namespaces=ns):
        for sub in taxtotal.xpath("./cac:TaxSubtotal", namespaces=ns):
            tb = TaxBreakdown(
                category_code=_first_text(sub, "./cac:TaxCategory/cbc:ID", ns),
                rate_percent=_format_percent(_first_text(sub, "./cac:TaxCategory/cbc:Percent", ns)),
                basis_amount=_format_amount(_first_text(sub, "./cbc:TaxableAmount", ns)),
                calculated_amount=_format_amount(_first_text(sub, "./cbc:TaxAmount", ns)),
                exemption_reason=_first_text(sub, "./cac:TaxCategory/cbc:TaxExemptionReason", ns),
            )
            inv.tax_breakdown.append(tb)

    # Summen
    lmt = _first(root, "./cac:LegalMonetaryTotal", ns)
    if lmt is not None:
        inv.totals.line_total = _format_amount(_first_text(lmt, "./cbc:LineExtensionAmount", ns))
        inv.totals.tax_basis_total = _format_amount(_first_text(lmt, "./cbc:TaxExclusiveAmount", ns))
        inv.totals.grand_total = _format_amount(_first_text(lmt, "./cbc:TaxInclusiveAmount", ns))
        inv.totals.prepaid_amount = _format_amount(_first_text(lmt, "./cbc:PrepaidAmount", ns))
        inv.totals.due_payable_amount = _format_amount(_first_text(lmt, "./cbc:PayableAmount", ns))
        inv.totals.allowance_total = _format_amount(_first_text(lmt, "./cbc:AllowanceTotalAmount", ns))
        inv.totals.charge_total = _format_amount(_first_text(lmt, "./cbc:ChargeTotalAmount", ns))
    # Steuersumme separat
    tt_el = _first(root, "./cac:TaxTotal/cbc:TaxAmount", ns)
    if tt_el is not None:
        inv.totals.tax_total = _format_amount(_t(tt_el))

    # Positionen (Invoice ODER CreditNote)
    is_credit = etree.QName(root.tag).localname == "CreditNote"
    line_xpath = "./cac:CreditNoteLine" if is_credit else "./cac:InvoiceLine"
    qty_tag = "cbc:CreditedQuantity" if is_credit else "cbc:InvoicedQuantity"
    for line_el in root.xpath(line_xpath, namespaces=ns):
        line = InvoiceLine()
        line.position = _first_text(line_el, "./cbc:ID", ns)
        # Notes pro Position
        for n in line_el.xpath("./cbc:Note", namespaces=ns):
            t = _t(n)
            if t:
                line.notes.append(t)

        # Menge
        q_el = _first(line_el, f"./{qty_tag}", ns)
        if q_el is not None:
            line.quantity = _format_quantity(_t(q_el))
            line.unit = _attr(q_el, "unitCode")

        # Linienwert
        line.line_total = _format_amount(_first_text(line_el, "./cbc:LineExtensionAmount", ns))

        # BT-133 Buyer accounting reference / Kostenstelle (Position)
        line.buyer_accounting_reference = _first_text(line_el, "./cbc:AccountingCost", ns)

        # Item
        item = _first(line_el, "./cac:Item", ns)
        if item is not None:
            line.description = _first_text(item, "./cbc:Name", ns)
            desc = _first_text(item, "./cbc:Description", ns)
            if desc and desc not in line.notes:
                line.notes.append(desc)
            line.article_number = _first_text(item, "./cac:SellersItemIdentification/cbc:ID", ns)
            line.buyer_article_number = _first_text(item, "./cac:BuyersItemIdentification/cbc:ID", ns)
            line.global_id = _first_text(item, "./cac:StandardItemIdentification/cbc:ID", ns)
            # Steuerkategorie / Satz
            line.vat_rate = _format_percent(
                _first_text(item, "./cac:ClassifiedTaxCategory/cbc:Percent", ns)
            )
            # Eigenschaften (Gewicht)
            for prop in item.xpath("./cac:AdditionalItemProperty", namespaces=ns):
                pname = _first_text(prop, "./cbc:Name", ns)
                pval = _first_text(prop, "./cbc:Value", ns)
                if pname and pval:
                    low = pname.lower()
                    if "gewicht" in low or "weight" in low:
                        line.weight = pval
                    else:
                        line.notes.append(f"{pname}: {pval}")

        # Preis
        price = _first(line_el, "./cac:Price", ns)
        if price is not None:
            line.unit_price = _format_amount(_first_text(price, "./cbc:PriceAmount", ns))
            bq = _first(price, "./cbc:BaseQuantity", ns)
            if bq is not None:
                line.price_unit_qty = _format_quantity(_t(bq))
                line.price_unit_code = _attr(bq, "unitCode")

        # Lieferscheinangaben auf Positionsebene
        line.despatch_no = _first_text(
            line_el, "./cac:DespatchLineReference/cbc:LineID", ns
        ) or _first_text(line_el, "./cac:Delivery/cac:DespatchDocumentReference/cbc:ID", ns)
        line.despatch_date = _format_date_yyyymmdd(
            _first_text(line_el, "./cac:Delivery/cac:DespatchDocumentReference/cbc:IssueDate", ns)
        )

        line.unit = map_unit_code(line.unit)
        line.price_unit_code = map_unit_code(line.price_unit_code)

        inv.lines.append(line)

    return inv


def parse_invoice(xml_bytes: bytes) -> Invoice:
    """Parsen einer beliebigen E-Rechnung (CII oder UBL) in das Invoice-Modell."""
    fmt = detect_xml_format(xml_bytes)
    if fmt is None:
        raise ValueError("XML ist weder CII (CrossIndustryInvoice) noch UBL (Invoice/CreditNote).")
    try:
        # huge_tree=True fuer sehr grosse Anhaenge, recover=False fuer harte XML-Fehler
        parser = etree.XMLParser(huge_tree=True, recover=False, resolve_entities=False)
        root = etree.fromstring(xml_bytes, parser=parser)
    except etree.XMLSyntaxError as e:
        raise ValueError(f"XML-Syntaxfehler: {e}") from e

    if fmt == "CII":
        return parse_invoice_cii(root)
    if fmt == "UBL":
        return parse_invoice_ubl(root)
    raise ValueError(f"Unbekanntes XML-Format: {fmt}")


# ============================================================================
# PDF-AUFBAU (reportlab + Layout-JSON)
# ============================================================================
def _color(hex_or_name: str, default: str = "#000000") -> colors.Color:
    try:
        return colors.HexColor(hex_or_name)
    except Exception:
        try:
            return colors.HexColor(default)
        except Exception:
            return colors.black


def _layout_get(layout: Dict[str, Any], dotted: str, default: Any) -> Any:
    cur: Any = layout
    for key in dotted.split("."):
        if isinstance(cur, dict) and key in cur:
            cur = cur[key]
        else:
            return default
    return cur


def _para(text: str, style: ParagraphStyle) -> Paragraph:
    safe = (text or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    safe = safe.replace("\n", "<br/>")
    return Paragraph(safe, style)


def _join_nonempty(parts: Iterable[str], sep: str = " ") -> str:
    return sep.join(p for p in parts if p)


def _party_block(p: Party, with_contact: bool = True) -> List[str]:
    lines: List[str] = []
    if p.name:
        lines.append(p.name)
    if p.branch_name:
        lines.append(p.branch_name)
    if p.street:
        lines.append(p.street)
    if p.additional_street:
        lines.append(p.additional_street)
    plzort = _join_nonempty([p.postcode, p.city], " ")
    if plzort:
        lines.append(plzort)
    if p.country:
        lines.append(p.country)
    if p.vat_id:
        lines.append(f"USt-IdNr.: {p.vat_id}")
    if p.tax_id:
        lines.append(f"Steuernummer: {p.tax_id}")
    if p.gln:
        lines.append(f"GLN/ID: {p.gln}")
    if p.customer_no:
        lines.append(f"Kundennummer: {p.customer_no}")
    if with_contact:
        if p.contact_name:
            lines.append(f"Ansprechpartner: {p.contact_name}")
        if p.phone:
            lines.append(f"Tel.: {p.phone}")
        if p.fax:
            lines.append(f"Fax: {p.fax}")
        if p.email:
            lines.append(f"E-Mail: {p.email}")
    return lines


def _on_page(layout: Dict[str, Any]) -> Callable:
    """Liefert einen onPage-Handler, der einen einfachen Fusszeilenkasten zeichnet."""
    small_size = float(_layout_get(layout, "fonts.small_size_pt", 7.2))
    margins = _layout_get(layout, "page.margins_mm", {"left": 14, "right": 14, "top": 12, "bottom": 12})
    left_mm = float(margins.get("left", 14))
    right_mm = float(margins.get("right", 14))
    border_color_hex = _layout_get(layout, "colors.border", "#2b2b2b")
    muted_hex = _layout_get(layout, "colors.muted", "#505050")

    def on_page(canvas: rl_canvas.Canvas, doc: BaseDocTemplate) -> None:
        canvas.saveState()
        # Fussleiste
        page_w, page_h = A4
        x = left_mm * mm
        w = page_w - (left_mm + right_mm) * mm
        y = 8 * mm
        canvas.setStrokeColor(_color(border_color_hex))
        canvas.setLineWidth(0.3)
        canvas.line(x, y + 5 * mm, x + w, y + 5 * mm)
        canvas.setFont(_layout_get(layout, "fonts.family_regular", "Helvetica"), small_size)
        canvas.setFillColor(_color(muted_hex))
        footer_left = f"Visualisierung erzeugt mit {BUILD_ID}"
        footer_right = f"Seite {doc.page}"
        canvas.drawString(x, y, footer_left)
        canvas.drawRightString(x + w, y, footer_right)
        canvas.restoreState()

    return on_page


def _column_widths_mm(layout: Dict[str, Any], available_mm: float) -> Tuple[List[float], List[Dict[str, Any]]]:
    cols_cfg = _layout_get(
        layout, "regions.items_table.columns",
        DEFAULT_LAYOUT["regions"]["items_table"]["columns"],
    )
    widths = [float(c.get("w_mm", 20)) for c in cols_cfg]
    total = sum(widths)
    if total <= 0:
        # gleichmaessig verteilen
        widths = [available_mm / max(1, len(cols_cfg))] * len(cols_cfg)
    elif abs(total - available_mm) > 0.5:
        # proportional skalieren
        factor = available_mm / total
        widths = [w * factor for w in widths]
    return widths, cols_cfg


def build_document(
    invoice: Invoice,
    output_path: Path,
    layout: Dict[str, Any],
    source_label: str,
) -> None:
    """Baut die layout-orientierte PDF-Visualisierung der Rechnung."""
    # Layout-Parameter
    margins = _layout_get(layout, "page.margins_mm", {"left": 14, "right": 14, "top": 12, "bottom": 12})
    left_m = float(margins.get("left", 14)) * mm
    right_m = float(margins.get("right", 14)) * mm
    top_m = float(margins.get("top", 12)) * mm
    bot_m = float(margins.get("bottom", 12)) * mm

    family_reg = _layout_get(layout, "fonts.family_regular", "Helvetica")
    family_bold = _layout_get(layout, "fonts.family_bold", "Helvetica-Bold")
    size_title = float(_layout_get(layout, "fonts.title_size_pt", 17))
    size_section = float(_layout_get(layout, "fonts.section_size_pt", 9.5))
    size_body = float(_layout_get(layout, "fonts.body_size_pt", 8.5))
    size_small = float(_layout_get(layout, "fonts.small_size_pt", 7.2))
    size_th = float(_layout_get(layout, "fonts.table_header_size_pt", 8.0))
    size_td = float(_layout_get(layout, "fonts.table_body_size_pt", 8.0))
    line_factor = float(_layout_get(layout, "fonts.line_height_factor", 1.15))

    col_text = _color(_layout_get(layout, "colors.text", "#111111"))
    col_border = _color(_layout_get(layout, "colors.border", "#2b2b2b"))
    col_section = _color(_layout_get(layout, "colors.section_fill", "#e9e9e9"))
    col_muted = _color(_layout_get(layout, "colors.muted", "#505050"))

    # Styles
    base = ParagraphStyle(
        "Base", fontName=family_reg, fontSize=size_body, leading=size_body * line_factor,
        textColor=col_text,
    )
    base_bold = ParagraphStyle(
        "BaseBold", parent=base, fontName=family_bold,
    )
    title_style = ParagraphStyle(
        "Title", parent=base, fontName=family_bold, fontSize=size_title,
        leading=size_title * line_factor, textColor=col_text,
    )
    section_style = ParagraphStyle(
        "Section", parent=base, fontName=family_bold, fontSize=size_section,
        leading=size_section * line_factor, textColor=col_text, spaceAfter=2,
    )
    small_style = ParagraphStyle(
        "Small", parent=base, fontSize=size_small, leading=size_small * line_factor,
        textColor=col_muted,
    )
    cell_style = ParagraphStyle(
        "Cell", parent=base, fontSize=size_td, leading=size_td * line_factor,
    )
    cell_style_right = ParagraphStyle("CellR", parent=cell_style, alignment=2)
    cell_style_center = ParagraphStyle("CellC", parent=cell_style, alignment=1)
    cell_header_style = ParagraphStyle(
        "CellH", parent=base_bold, fontSize=size_th, leading=size_th * line_factor,
    )
    sub_style = ParagraphStyle(
        "Sub", parent=base, fontSize=size_small, leading=size_small * line_factor,
        textColor=col_muted,
    )

    # DocTemplate
    doc = BaseDocTemplate(
        str(output_path),
        pagesize=A4,
        leftMargin=left_m, rightMargin=right_m, topMargin=top_m, bottomMargin=bot_m,
        title=f"Visualisierung {invoice.invoice_number or output_path.stem}",
        author="visualisiere_erechnungen.py",
        subject=f"E-Rechnung {invoice.source_format}",
        creator=BUILD_ID,
    )
    page_w, page_h = A4
    avail_w = page_w - left_m - right_m
    avail_h = page_h - top_m - bot_m - (12 * mm)  # Platz fuer Footer
    frame = Frame(left_m, bot_m + 12 * mm, avail_w, avail_h, id="main",
                  leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)
    doc.addPageTemplates([PageTemplate(id="Main", frames=[frame], onPage=_on_page(layout))])

    story: List[Any] = []

    # ----------------------------------------------------------------
    # Titel
    # ----------------------------------------------------------------
    doc_type = invoice.type_text or "Rechnung"
    title_text = f"{doc_type}"
    if invoice.invoice_number:
        title_text += f"  Nr. {invoice.invoice_number}"
    story.append(_para(title_text, title_style))
    meta_line = _join_nonempty(
        [
            f"Datum: {invoice.invoice_date}" if invoice.invoice_date else "",
            f"Fälligkeit: {invoice.due_date}" if invoice.due_date else "",
            f"Währung: {invoice.currency}" if invoice.currency else "",
        ],
        "   |   ",
    )
    if meta_line:
        story.append(_para(meta_line, small_style))
    src = f"Quelle: {source_label}  |  Format: {invoice.source_format}"
    if invoice.profile_uri:
        src += f"  |  Profil: {invoice.profile_uri}"
    story.append(_para(src, small_style))
    story.append(Spacer(1, 4 * mm))

    # ----------------------------------------------------------------
    # Parteien-Block (Verkaeufer, Kaeufer, Lieferadresse) als 3-spaltige Tabelle
    # ----------------------------------------------------------------
    def party_paragraph(title: str, p: Party) -> Any:
        flowables: List[Any] = []
        flowables.append(_para(title, base_bold))
        lines = _party_block(p, with_contact=True)
        if not lines:
            flowables.append(_para("(keine Angaben)", small_style))
        else:
            for ln in lines:
                flowables.append(_para(ln, base))
        return flowables

    parties_data = [[
        party_paragraph("Verkäufer", invoice.seller),
        party_paragraph("Käufer", invoice.buyer),
        party_paragraph("Lieferadresse / Warenempfänger", invoice.ship_to)
            if invoice.ship_to.has_content() else party_paragraph("Lieferadresse / Warenempfänger", Party()),
    ]]
    party_col_w = avail_w / 3.0
    party_tbl = Table(parties_data, colWidths=[party_col_w] * 3)
    party_tbl.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("BOX", (0, 0), (-1, -1), 0.4, col_border),
        ("INNERGRID", (0, 0), (-1, -1), 0.3, col_border),
        ("BACKGROUND", (0, 0), (-1, 0), colors.white),
    ]))
    story.append(party_tbl)
    story.append(Spacer(1, 3 * mm))

    # Zahlungsempfaenger / Steuerbevollmaechtigter (optional)
    extra_parties: List[Tuple[str, Party]] = []
    if invoice.payee.has_content():
        extra_parties.append(("Zahlungsempfänger (abweichend)", invoice.payee))
    if invoice.tax_representative.has_content():
        extra_parties.append(("Steuerbevollmächtigter Verkäufer", invoice.tax_representative))
    if extra_parties:
        cells: List[List[Any]] = [[party_paragraph(t, p) for (t, p) in extra_parties]]
        col_w = avail_w / len(extra_parties)
        t = Table(cells, colWidths=[col_w] * len(extra_parties))
        t.setStyle(TableStyle([
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ("BOX", (0, 0), (-1, -1), 0.4, col_border),
            ("INNERGRID", (0, 0), (-1, -1), 0.3, col_border),
        ]))
        story.append(t)
        story.append(Spacer(1, 3 * mm))

    # ----------------------------------------------------------------
    # Belegkopf-Box (Referenzen)
    # ----------------------------------------------------------------
    header_pairs: List[Tuple[str, str]] = []

    def add_pair(label: str, value: str) -> None:
        if value:
            header_pairs.append((label, value))

    add_pair("Rechnungsnummer", invoice.invoice_number)
    add_pair("Rechnungsdatum", invoice.invoice_date)
    add_pair("Fälligkeitsdatum", invoice.due_date)
    add_pair("Belegart (TypeCode)", f"{invoice.type_code} - {invoice.type_text}" if invoice.type_code else invoice.type_text)
    add_pair("Währung", invoice.currency)
    add_pair("Käuferreferenz / Leitweg-ID", invoice.buyer_reference)
    add_pair("Kunden-Bestellreferenz", invoice.buyer_order_reference)
    add_pair("Verkäufer-Auftragsreferenz", invoice.seller_order_reference)
    add_pair("Lieferscheinnummer (Kopf)", invoice.despatch_advice_no)
    add_pair("Lieferscheindatum (Kopf)", invoice.despatch_advice_date)
    add_pair("Vertragsreferenz", invoice.contract_reference)
    add_pair("Projektreferenz", invoice.project_reference)
    add_pair("Kostenstelle (Käufer)", invoice.buyer_accounting_reference)

    if header_pairs:
        # zweispaltige Anordnung
        rows: List[List[Any]] = []
        half = (len(header_pairs) + 1) // 2
        left_pairs = header_pairs[:half]
        right_pairs = header_pairs[half:]
        max_rows = max(len(left_pairs), len(right_pairs))
        for i in range(max_rows):
            lp = left_pairs[i] if i < len(left_pairs) else ("", "")
            rp = right_pairs[i] if i < len(right_pairs) else ("", "")
            rows.append([
                _para(lp[0], base_bold) if lp[0] else _para("", base),
                _para(lp[1], base),
                _para(rp[0], base_bold) if rp[0] else _para("", base),
                _para(rp[1], base),
            ])
        col_w_label = avail_w * 0.18
        col_w_value = avail_w * 0.32
        head_tbl = Table(
            [[_para("Belegkopf", section_style), "", "", ""]] + rows,
            colWidths=[col_w_label, col_w_value, col_w_label, col_w_value],
        )
        head_style = TableStyle([
            ("SPAN", (0, 0), (-1, 0)),
            ("BACKGROUND", (0, 0), (-1, 0), col_section),
            ("BOX", (0, 0), (-1, -1), 0.4, col_border),
            ("LINEBELOW", (0, 0), (-1, 0), 0.4, col_border),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ("TOPPADDING", (0, 0), (-1, -1), 2),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
        ])
        head_tbl.setStyle(head_style)
        story.append(head_tbl)
        story.append(Spacer(1, 3 * mm))

    # ----------------------------------------------------------------
    # Kopf-Freitexte (BT-22 / IncludedNote)
    # ----------------------------------------------------------------
    if invoice.notes:
        story.append(_para("Hinweise", section_style))
        for nt in invoice.notes:
            story.append(_para(nt, base))
        story.append(Spacer(1, 3 * mm))

    # ----------------------------------------------------------------
    # Positionstabelle  (mit Subrows direkt unter jeder Position)
    # ----------------------------------------------------------------
    story.append(_para("Positionen", section_style))

    col_widths_mm, cols_cfg = _column_widths_mm(layout, avail_w / mm)
    col_widths_pt = [w * mm for w in col_widths_mm]

    align_map = {"left": cell_style, "right": cell_style_right, "center": cell_style_center}
    header_cells = []
    for c in cols_cfg:
        label = c.get("label", c.get("key", ""))
        header_cells.append(_para(label, cell_header_style))

    data_rows: List[List[Any]] = [header_cells]
    style_cmds: List[Tuple[str, Tuple[int, int], Tuple[int, int], Any]] = [
        ("BACKGROUND", (0, 0), (-1, 0), col_section),
        ("BOX", (0, 0), (-1, 0), 0.4, col_border),
        ("LINEBELOW", (0, 0), (-1, 0), 0.4, col_border),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 3),
        ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
    ]

    def build_value_for_column(line: InvoiceLine, key: str, currency: str) -> str:
        if key == "position":
            return line.position
        if key == "article_number":
            # Lieferantenartikel + ggf. Kunden-/EAN-Nr. in Klammern
            parts: List[str] = []
            if line.article_number:
                # Fuehrende Nullen entfernen, aber nur bei rein numerischen IDs
                # (typische SAP-MM-Materialnummer "000000123456" -> "123456").
                # Strukturierte IDs wie "ART-1001" bleiben unveraendert.
                an = line.article_number
                if an.isdigit():
                    an = an.lstrip("0") or "0"
                parts.append(an)
            if line.buyer_article_number and line.buyer_article_number != line.article_number:
                parts.append(f"K: {line.buyer_article_number}")
            if line.global_id and line.global_id not in (line.article_number, line.buyer_article_number):
                parts.append(f"EAN: {line.global_id}")
            return "\n".join(parts)
        if key == "description":
            return line.description or ""
        if key == "quantity":
            return line.quantity
        if key == "unit":
            return line.unit
        if key == "unit_price":
            # Waehrungssymbol bewusst weglassen, Spalte 'Wert' zeigt es ggf.
            return line.unit_price
        if key == "price_unit":
            parts = []
            if line.price_unit_qty:
                parts.append(line.price_unit_qty)
            if line.price_unit_code:
                parts.append(line.price_unit_code)
            if not parts:
                return ""
            return " ".join(parts).strip()
        if key == "line_total":
            return line.line_total
        if key == "vat_rate":
            return f"{line.vat_rate} %" if line.vat_rate else ""
        return ""

    row_index = 1
    for line in invoice.lines:
        row_cells: List[Any] = []
        for c in cols_cfg:
            key = c.get("key", "")
            align = c.get("align", "left")
            val = build_value_for_column(line, key, invoice.currency)
            style = align_map.get(align, cell_style)
            row_cells.append(_para(val, style))
        data_rows.append(row_cells)
        # Zeilenstil: feine Trennlinie OBERHALB der Position (ausser fuer 1. Position direkt nach Header)
        if row_index > 1:
            style_cmds.append(("LINEABOVE", (0, row_index), (-1, row_index), 0.25, col_border))
        position_row_idx = row_index
        row_index += 1

        # Subrow direkt unter dieser Position - wenn relevant
        sub_parts: List[str] = []
        if line.despatch_no or line.despatch_date:
            sub_parts.append(_join_nonempty([
                f"Lieferschein: {line.despatch_no}" if line.despatch_no else "",
                f"vom {line.despatch_date}" if line.despatch_date else "",
            ], " "))
        if line.weight:
            sub_parts.append(f"Gewicht: {line.weight}")
        if line.buyer_accounting_reference:
            sub_parts.append(f"Kostenstelle: {line.buyer_accounting_reference}")
        for nt in line.notes:
            sub_parts.append(nt)
        if sub_parts:
            # alle Spalten zu einer Sub-Zelle zusammenfassen
            sub_text = " • ".join([s for s in sub_parts if s])
            sub_row = [_para(sub_text, sub_style)] + [""] * (len(cols_cfg) - 1)
            data_rows.append(sub_row)
            style_cmds.append(("SPAN", (0, row_index), (-1, row_index)))
            style_cmds.append(("BACKGROUND", (0, row_index), (-1, row_index), colors.HexColor("#f4f4f4")))
            style_cmds.append(("LEFTPADDING", (0, row_index), (-1, row_index), 14))
            style_cmds.append(("TOPPADDING", (0, row_index), (-1, row_index), 1))
            style_cmds.append(("BOTTOMPADDING", (0, row_index), (-1, row_index), 2))
            row_index += 1

    if len(data_rows) == 1:
        # keine Positionen
        data_rows.append([_para("(keine Positionen enthalten)", small_style)] + [""] * (len(cols_cfg) - 1))
        style_cmds.append(("SPAN", (0, 1), (-1, 1)))
        row_index = 2

    items_tbl = Table(
        data_rows,
        colWidths=col_widths_pt,
        repeatRows=1,
        splitByRow=True,
    )
    base_style = TableStyle(style_cmds + [
        ("LINEBELOW", (0, -1), (-1, -1), 0.4, col_border),
    ])
    items_tbl.setStyle(base_style)
    story.append(items_tbl)
    story.append(Spacer(1, 3 * mm))

    # ----------------------------------------------------------------
    # Steueraufschluesselung
    # ----------------------------------------------------------------
    if invoice.tax_breakdown:
        story.append(_para("Steueraufschlüsselung", section_style))
        tax_rows: List[List[Any]] = [[
            _para("Kategorie", cell_header_style),
            _para("Satz", cell_header_style),
            _para("Basis", cell_header_style),
            _para("Steuerbetrag", cell_header_style),
            _para("Hinweis", cell_header_style),
        ]]
        for tb in invoice.tax_breakdown:
            tax_rows.append([
                _para(tb.category_code, cell_style),
                _para(f"{tb.rate_percent} %" if tb.rate_percent else "", cell_style_right),
                _para(tb.basis_amount, cell_style_right),
                _para(tb.calculated_amount, cell_style_right),
                _para(tb.exemption_reason, cell_style),
            ])
        tax_tbl = Table(
            tax_rows,
            colWidths=[avail_w * 0.12, avail_w * 0.10, avail_w * 0.22, avail_w * 0.22, avail_w * 0.34],
        )
        tax_tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), col_section),
            ("BOX", (0, 0), (-1, -1), 0.4, col_border),
            ("INNERGRID", (0, 0), (-1, -1), 0.25, col_border),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (-1, -1), 3),
            ("RIGHTPADDING", (0, 0), (-1, -1), 3),
            ("TOPPADDING", (0, 0), (-1, -1), 2),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
        ]))
        story.append(tax_tbl)
        story.append(Spacer(1, 3 * mm))

    # ----------------------------------------------------------------
    # Summen + Zahlung (zweispaltig)
    # ----------------------------------------------------------------
    totals_rows: List[List[Any]] = []
    cur = invoice.currency or ""

    def t_row(label: str, value: str, bold: bool = False) -> None:
        if not value:
            return
        l_style = base_bold if bold else base
        v_style = ParagraphStyle("V", parent=base, alignment=2,
                                 fontName=family_bold if bold else family_reg)
        totals_rows.append([
            _para(label, l_style),
            _para(f"{value} {cur}".strip(), v_style),
        ])

    t_row("Positionssumme (netto)", invoice.totals.line_total)
    if invoice.totals.allowance_total:
        t_row("Nachlässe gesamt", f"- {invoice.totals.allowance_total}")
    if invoice.totals.charge_total:
        t_row("Aufschläge gesamt", invoice.totals.charge_total)
    t_row("Rechnungssumme ohne USt", invoice.totals.tax_basis_total)
    t_row("Steuerbetrag", invoice.totals.tax_total)
    t_row("Bruttosumme", invoice.totals.grand_total, bold=True)
    if invoice.totals.prepaid_amount:
        t_row("Erhaltene Anzahlungen", invoice.totals.prepaid_amount)
    if invoice.totals.rounding_amount:
        t_row("Rundung", invoice.totals.rounding_amount)
    t_row("Zahlbetrag", invoice.totals.due_payable_amount, bold=True)

    # Zahlungsblock
    pay_rows: List[List[Any]] = []

    def p_row(label: str, value: str) -> None:
        if not value:
            return
        pay_rows.append([_para(label, base), _para(value, base)])

    pay_type = invoice.payment.type_code
    pay_type_disp = pay_type
    pay_type_names = {
        "30": "Überweisung (SEPA)",
        "58": "SEPA-Überweisung",
        "59": "SEPA-Lastschrift",
        "48": "Bankkarte",
        "49": "Lastschrift",
        "57": "Daueranweisung",
        "10": "Barzahlung",
        "20": "Scheck",
        "ZZZ": "Sonstiges",
    }
    if pay_type:
        pay_type_disp = f"{pay_type} - {pay_type_names.get(pay_type, 'Zahlung')}"
    p_row("Zahlungsart", pay_type_disp)
    p_row("Zahlungsinformation", invoice.payment.information)
    p_row("Zahlungsbedingungen", invoice.payment_terms_text)
    p_row("IBAN", invoice.payment.iban)
    p_row("BIC", invoice.payment.bic)
    p_row("Kontoinhaber", invoice.payment.account_holder)
    p_row("Bank", invoice.payment.bank_name)
    p_row("Fälligkeitsdatum", invoice.due_date)

    # Layout: links Zahlung, rechts Summen
    left_col_w = avail_w * 0.58
    right_col_w = avail_w * 0.42

    if not pay_rows:
        pay_rows = [[_para("(keine Zahlungsdetails)", small_style), _para("", base)]]
    pay_tbl = Table(
        [[_para("Zahlung", section_style), ""]] + pay_rows,
        colWidths=[left_col_w * 0.45, left_col_w * 0.55],
    )
    pay_tbl.setStyle(TableStyle([
        ("SPAN", (0, 0), (-1, 0)),
        ("BACKGROUND", (0, 0), (-1, 0), col_section),
        ("BOX", (0, 0), (-1, -1), 0.4, col_border),
        ("LINEBELOW", (0, 0), (-1, 0), 0.4, col_border),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
    ]))

    if not totals_rows:
        totals_rows = [[_para("(keine Summen)", small_style), _para("", base)]]
    totals_tbl = Table(
        [[_para("Summen", section_style), ""]] + totals_rows,
        colWidths=[right_col_w * 0.55, right_col_w * 0.45],
    )
    totals_tbl.setStyle(TableStyle([
        ("SPAN", (0, 0), (-1, 0)),
        ("BACKGROUND", (0, 0), (-1, 0), col_section),
        ("BOX", (0, 0), (-1, -1), 0.4, col_border),
        ("LINEBELOW", (0, 0), (-1, 0), 0.4, col_border),
        ("LINEABOVE", (0, 1), (-1, -1), 0.25, col_border),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
    ]))

    combo = Table(
        [[pay_tbl, totals_tbl]],
        colWidths=[left_col_w, right_col_w],
    )
    combo.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
    ]))
    story.append(combo)

    # ----------------------------------------------------------------
    # Build PDF
    # ----------------------------------------------------------------
    doc.build(story)


# ============================================================================
# VERARBEITUNG EINER EINZELNEN DATEI
# ============================================================================
def _safe_rename_with_underscore(p: Path) -> Optional[Path]:
    """Benennt eine Datei mit fuehrendem '_' um. Bei Kollisionen wird ein
    Suffix angehaengt. Gibt den neuen Pfad zurueck (oder None bei Fehler)."""
    target = p.with_name("_" + p.name)
    if target.exists():
        stem = "_" + p.stem
        suf = p.suffix
        i = 1
        while True:
            cand = p.with_name(f"{stem}_{i}{suf}")
            if not cand.exists():
                target = cand
                break
            i += 1
            if i > 9999:
                LOG.warning("Konnte fuer %s keinen freien Umbenennungsnamen finden.", p.name)
                return None
    try:
        p.rename(target)
        return target
    except Exception as e:
        LOG.warning("Konnte %s nicht umbenennen (%s).", p.name, e)
        return None


def process_file(path: Path, layout: Dict[str, Any]) -> bool:
    """Verarbeitet eine einzelne Eingangsdatei.

    Liefert True bei Erfolg (PDF erzeugt), False bei Fehler.
    Eine Exception wird hier abgefangen - der Lauf darf NICHT abbrechen.
    """
    LOG.info("--- Verarbeitung: %s", path.name)
    suffix = path.suffix.lower()
    xml_bytes: Optional[bytes] = None
    source_origin: str = ""
    xml_inner_name: str = ""
    extraction_method: str = ""

    try:
        if suffix == ".xml":
            try:
                xml_bytes = path.read_bytes()
            except Exception as e:
                LOG.error("XML-Datei %s konnte nicht gelesen werden: %s", path.name, e)
                return False
            fmt = detect_xml_format(xml_bytes)
            if fmt is None:
                LOG.error(
                    "Datei %s ist eine XML-Datei, aber WEDER CII (CrossIndustryInvoice) "
                    "NOCH UBL (Invoice/CreditNote). Datei wird uebersprungen.",
                    path.name,
                )
                return False
            source_origin = "XML-DATEI"
            LOG.info("Quelle: reine XML-Datei  |  Format: %s", fmt)

        elif suffix == ".pdf":
            xml_bytes, xml_inner_name, extraction_method = extract_embedded_xml_from_pdf(path)
            if xml_bytes is None:
                LOG.error(
                    "PDF %s enthaelt KEINE eingebettete CII-/UBL-XML. Datei wird uebersprungen.",
                    path.name,
                )
                # Diagnose: nur loggen wenn DEBUG, kein Abbruch
                if LOG.isEnabledFor(logging.DEBUG):
                    sample = extract_pdf_text(path)[:300].replace("\n", " ")
                    LOG.debug("Vorschau auf PDF-Text (max. 300 Zeichen): %s", sample)
                return False
            fmt = detect_xml_format(xml_bytes)
            if fmt is None:
                LOG.error(
                    "PDF %s enthaelt zwar einen XML-Anhang (%s), dieser ist aber weder CII noch UBL. "
                    "Datei wird uebersprungen.",
                    path.name, xml_inner_name or "?",
                )
                return False
            source_origin = "EINGEBETTETE-XML-AUS-PDF"
            LOG.info(
                "Quelle: eingebettete XML aus PDF  |  Format: %s  |  Methode: %s  |  Name: %s",
                fmt, extraction_method or "?", xml_inner_name or "?",
            )

        else:
            LOG.error("Nicht unterstuetzte Dateiendung: %s", path.name)
            return False

        # XML -> Invoice
        try:
            invoice = parse_invoice(xml_bytes)
        except Exception as e:
            LOG.error("Parsing der Rechnung %s fehlgeschlagen: %s", path.name, e)
            LOG.debug("Traceback:\n%s", traceback.format_exc())
            return False

        invoice.source_origin = source_origin

        # PDF schreiben
        out_path = path.with_name(path.stem + "_visualisiert.pdf")
        try:
            source_label = source_origin
            if xml_inner_name:
                source_label += f" ({xml_inner_name})"
            build_document(invoice, out_path, layout, source_label=source_label)
        except Exception as e:
            LOG.error("PDF-Erzeugung fuer %s fehlgeschlagen: %s", path.name, e)
            LOG.debug("Traceback:\n%s", traceback.format_exc())
            return False

        LOG.info("OK: Visualisierung erzeugt -> %s", out_path.name)

        # Quelldatei mit '_' umbenennen
        renamed = _safe_rename_with_underscore(path)
        if renamed is not None:
            LOG.info("Quelldatei markiert (umbenannt): %s -> %s", path.name, renamed.name)
        return True

    except Exception as e:
        LOG.error("Unerwarteter Fehler bei %s: %s", path.name, e)
        LOG.debug("Traceback:\n%s", traceback.format_exc())
        return False


# ============================================================================
# MAIN
# ============================================================================
def main(argv: Optional[List[str]] = None) -> int:
    LOG.info("=" * 70)
    LOG.info("Start  visualisiere_erechnungen.py  (BUILD_ID=%s)", BUILD_ID)
    LOG.info("=" * 70)

    # 1) Selfcheck VOR allem anderen - das Skript darf hier abbrechen,
    #    aber NICHT spaeter wegen NameError beim Aufruf einer Funktion.
    try:
        startup_selfcheck()
    except Exception as e:
        LOG.critical("ABBRUCH: %s", e)
        return 2

    # 2) Argumente
    try:
        args = parse_args(argv)
    except SystemExit as e:
        return int(e.code or 2)

    input_dir = Path(args.input_dir).expanduser().resolve()

    # 3) Layout laden
    layout = load_layout(args.layout)

    # 4) Dateien sammeln
    try:
        files = collect_input_files(input_dir)
    except Exception as e:
        LOG.critical("Eingangsverzeichnis nicht verarbeitbar: %s", e)
        return 2

    if not files:
        LOG.warning("Keine zu verarbeitenden Dateien gefunden in: %s", input_dir)
        return 0

    LOG.info("Eingang: %s", input_dir)
    LOG.info("Zu verarbeitende Dateien (%d):", len(files))
    for f in files:
        LOG.info("  - %s", f.name)

    # 5) Verarbeitung (eine Datei darf den Lauf NICHT abbrechen)
    ok = 0
    fail = 0
    for f in files:
        try:
            if process_file(f, layout):
                ok += 1
            else:
                fail += 1
        except Exception as e:  # Schutzgurt
            LOG.error("Verarbeitung von %s warf unerwartete Ausnahme: %s", f.name, e)
            LOG.debug("Traceback:\n%s", traceback.format_exc())
            fail += 1

    LOG.info("-" * 70)
    LOG.info("Fertig.  Erfolgreich: %d  |  Fehler: %d  |  Gesamt: %d",
             ok, fail, len(files))
    LOG.info("-" * 70)
    return 0 if fail == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
