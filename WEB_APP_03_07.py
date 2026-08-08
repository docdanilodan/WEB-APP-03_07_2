
# -*- coding: utf-8 -*-
"""
WEB APP 03_07 - FinancePlus Mail / Archivio IA
Unico file Streamlit/Python

Avvio locale:
    streamlit run WEB_APP_03_07.py

Dipendenze consigliate:
    pip install streamlit pandas python-dotenv reportlab pypdf pillow pytesseract openai

Configurazione OpenAI sicura:
    - variabile ambiente OPENAI_API_KEY
    - oppure file .env nella stessa cartella con OPENAI_API_KEY=...
    - oppure Streamlit secrets: OPENAI_API_KEY="..."

Nota sicurezza:
    La chiave API non deve mai essere scritta dentro questo file.
"""

from __future__ import annotations

import base64
import dataclasses
import datetime as dt
import email
import email.header
import email.policy
import hashlib
import imaplib
import io
import json
import os
import re
import shutil
import sqlite3
import sys
import textwrap
import traceback
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

try:
    import pandas as pd
except Exception:
    pd = None  # type: ignore

try:
    import streamlit as st
except Exception as exc:  # pragma: no cover
    raise SystemExit("Installa Streamlit: pip install streamlit") from exc

try:
    from dotenv import load_dotenv
except Exception:
    load_dotenv = None  # type: ignore

try:
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import cm
    from reportlab.platypus import (
        SimpleDocTemplate,
        Paragraph,
        Spacer,
        Table,
        TableStyle,
        PageBreak,
    )
except Exception:
    SimpleDocTemplate = None  # type: ignore

try:
    from pypdf import PdfReader
except Exception:
    PdfReader = None  # type: ignore

try:
    from PIL import Image
except Exception:
    Image = None  # type: ignore

try:
    import pytesseract
except Exception:
    pytesseract = None  # type: ignore

try:
    from openai import OpenAI
except Exception:
    OpenAI = None  # type: ignore


# =============================================================================
# CONFIGURAZIONE PROGETTO
# =============================================================================

PROJECT_NAME = "WEB APP 03_07"
APP_VERSION = "v20_STABILE_UNICO"
DEFAULT_ROOT = Path("financeplus_data")
DB_PATH = DEFAULT_ROOT / "financeplus_web_app_03_07.db"
ARCHIVE_ROOT = DEFAULT_ROOT / "ARCHIVIO_GENERALE"
REPORT_ROOT = DEFAULT_ROOT / "REPORT"
TMP_ROOT = DEFAULT_ROOT / "TEMP"

CATEGORIES = [
    "MAIL",
    "VISURE",
    "BILANCI",
    "CENTRALE_RISCHI",
    "CONTRATTI",
    "FATTURE",
    "DOCUMENTI_IDENTITA",
    "ESTRATTI_CONTO",
    "BUSINESS_PLAN",
    "REPORT",
    "MANDATI",
    "ALTRO_DA_VERIFICARE",
]

CATEGORY_KEYWORDS = {
    "VISURE": ["visura", "camera di commercio", "registro imprese", "rea", "cciaa"],
    "BILANCI": ["bilancio", "stato patrimoniale", "conto economico", "nota integrativa", "xbrl"],
    "CENTRALE_RISCHI": ["centrale rischi", "crif", "banca d'italia", "sofferen", "sconfino", "accordato", "utilizzato"],
    "CONTRATTI": ["contratto", "fornitura", "accordo", "ordine", "preventivo", "commessa"],
    "FATTURE": ["fattura", "invoice", "f.e.", "xml", "sdi", "imponibile", "iva"],
    "DOCUMENTI_IDENTITA": ["carta identita", "documento identita", "patente", "passaporto", "tessera sanitaria"],
    "ESTRATTI_CONTO": ["estratto conto", "movimenti", "conto corrente", "saldo", "bonifico"],
    "BUSINESS_PLAN": ["business plan", "piano economico", "forecast", "previsionale", "dscr"],
    "REPORT": ["report", "relazione", "dossier", "analisi", "rating", "mcc", "score"],
    "MANDATI": ["mandato", "incarico professionale", "privacy", "antiriciclaggio"],
}

COMPANY_SUFFIXES = [
    "s.r.l.", "srl", "s.p.a.", "spa", "s.a.s.", "sas", "s.n.c.", "snc", "societa", "società",
    "cooperativa", "coop", "impresa", "ditta", "group", "holding", "italia", "europe",
]

MONTHS_IT = {
    1: "GENNAIO", 2: "FEBBRAIO", 3: "MARZO", 4: "APRILE", 5: "MAGGIO", 6: "GIUGNO",
    7: "LUGLIO", 8: "AGOSTO", 9: "SETTEMBRE", 10: "OTTOBRE", 11: "NOVEMBRE", 12: "DICEMBRE",
}


# =============================================================================
# UTILITY BASE
# =============================================================================

def ensure_dirs() -> None:
    for path in [DEFAULT_ROOT, ARCHIVE_ROOT, REPORT_ROOT, TMP_ROOT]:
        path.mkdir(parents=True, exist_ok=True)


def now_iso() -> str:
    return dt.datetime.now().replace(microsecond=0).isoformat(sep=" ")


def today_it() -> str:
    d = dt.date.today()
    return f"{d.day:02d}-{d.month:02d}-{d.year}"


def date_for_filename(value: Optional[dt.datetime | dt.date | str] = None) -> str:
    if value is None:
        d = dt.date.today()
    elif isinstance(value, dt.datetime):
        d = value.date()
    elif isinstance(value, dt.date):
        d = value
    else:
        parsed = parse_email_date(value)
        d = parsed.date() if parsed else dt.date.today()
    return f"{d.day:02d}-{d.month:02d}-{d.year}"


def date_for_pdf_name(value: Optional[dt.datetime | dt.date | str] = None) -> str:
    if value is None:
        d = dt.date.today()
    elif isinstance(value, dt.datetime):
        d = value.date()
    elif isinstance(value, dt.date):
        d = value
    else:
        parsed = parse_email_date(value)
        d = parsed.date() if parsed else dt.date.today()
    return f"{d.day:02d}_{MONTHS_IT[d.month]}_{d.year}"


def parse_email_date(value: Optional[str]) -> Optional[dt.datetime]:
    if not value:
        return None
    try:
        parsed = email.utils.parsedate_to_datetime(value)
        if parsed.tzinfo:
            parsed = parsed.astimezone().replace(tzinfo=None)
        return parsed
    except Exception:
        return None


def decode_header_value(value: Optional[str]) -> str:
    if not value:
        return ""
    parts = email.header.decode_header(value)
    out = []
    for fragment, enc in parts:
        if isinstance(fragment, bytes):
            try:
                out.append(fragment.decode(enc or "utf-8", errors="replace"))
            except Exception:
                out.append(fragment.decode("utf-8", errors="replace"))
        else:
            out.append(fragment)
    return "".join(out).strip()


def clean_text(value: Any) -> str:
    if value is None:
        return ""
    value = str(value)
    value = value.replace("\x00", " ")
    value = re.sub(r"\s+", " ", value)
    return value.strip()


def normalize_text(value: Any) -> str:
    value = clean_text(value).lower()
    value = value.replace("à", "a").replace("è", "e").replace("é", "e").replace("ì", "i").replace("ò", "o").replace("ù", "u")
    value = re.sub(r"[^a-z0-9@._+\- ]+", " ", value)
    value = re.sub(r"\s+", " ", value).strip()
    return value


def safe_filename(value: str, max_len: int = 120) -> str:
    value = clean_text(value)
    value = value.replace("/", "-").replace("\\", "-").replace(":", "-")
    value = re.sub(r"[^A-Za-z0-9À-ÿ._()\- ]+", "_", value)
    value = re.sub(r"\s+", "_", value).strip("._-")
    if not value:
        value = "file"
    return value[:max_len]


def safe_folder(value: str) -> str:
    value = safe_filename(value, 90)
    return value.upper()


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def file_sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def split_aliases(value: str) -> List[str]:
    raw = re.split(r"[,;\n]+", value or "")
    return [clean_text(x) for x in raw if clean_text(x)]


def truncate(value: str, n: int = 240) -> str:
    value = clean_text(value)
    return value if len(value) <= n else value[: n - 3] + "..."


def sanitize_email_for_folder(sender: str) -> str:
    name, addr = email.utils.parseaddr(sender or "")
    candidate = addr or name or "MITTENTE_SCONOSCIUTO"
    return safe_folder(candidate)


def get_openai_api_key() -> Optional[str]:
    if load_dotenv:
        try:
            load_dotenv()
        except Exception:
            pass
    # Priorita: env, secrets Streamlit
    key = os.environ.get("OPENAI_API_KEY")
    if key:
        return key
    try:
        key = st.secrets.get("OPENAI_API_KEY")  # type: ignore[attr-defined]
        if key:
            return str(key)
    except Exception:
        pass
    return None


def openai_available() -> Tuple[bool, str]:
    if OpenAI is None:
        return False, "Pacchetto openai non installato. Usa: pip install openai"
    if not get_openai_api_key():
        return False, "OPENAI_API_KEY non configurata. Uso regole locali."
    return True, "OpenAI configurato."


def generate_short_summary(subject: str, body: str, attachment_text: str = "") -> str:
    text = clean_text(" ".join([subject, body, attachment_text]))
    if not text:
        return "Nessun testo leggibile."
    # fallback locale, robusto e veloce
    sentences = re.split(r"(?<=[.!?])\s+", text)
    summary = " ".join(sentences[:3])
    return truncate(summary, 600)


# =============================================================================
# DATABASE
# =============================================================================

SCHEMA = r"""
CREATE TABLE IF NOT EXISTS clienti (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    ragione_sociale TEXT NOT NULL UNIQUE,
    partita_iva TEXT,
    codice_fiscale TEXT,
    pec TEXT,
    email TEXT,
    amministratore TEXT,
    ateco TEXT,
    cartella_cliente TEXT,
    note TEXT,
    created_at TEXT,
    updated_at TEXT
);

CREATE TABLE IF NOT EXISTS aliases (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    cliente_id INTEGER NOT NULL,
    alias TEXT NOT NULL,
    alias_norm TEXT NOT NULL,
    created_at TEXT,
    UNIQUE(cliente_id, alias_norm),
    FOREIGN KEY(cliente_id) REFERENCES clienti(id) ON DELETE CASCADE
);

CREATE TABLE IF NOT EXISTS accounts (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    nome TEXT NOT NULL,
    imap_server TEXT NOT NULL,
    imap_port INTEGER DEFAULT 993,
    username TEXT NOT NULL,
    password TEXT,
    use_ssl INTEGER DEFAULT 1,
    active INTEGER DEFAULT 1,
    created_at TEXT,
    updated_at TEXT
);

CREATE TABLE IF NOT EXISTS emails (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    account_id INTEGER,
    message_uid TEXT,
    message_id TEXT,
    sender TEXT,
    recipients TEXT,
    subject TEXT,
    email_date TEXT,
    body TEXT,
    company_id INTEGER,
    company_name TEXT,
    confidence INTEGER,
    category TEXT,
    status TEXT,
    summary TEXT,
    eml_hash TEXT,
    eml_path TEXT,
    pdf_path TEXT,
    created_at TEXT,
    UNIQUE(account_id, message_uid),
    FOREIGN KEY(account_id) REFERENCES accounts(id),
    FOREIGN KEY(company_id) REFERENCES clienti(id)
);

CREATE TABLE IF NOT EXISTS attachments (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    email_id INTEGER,
    filename TEXT,
    category TEXT,
    company_name TEXT,
    content_hash TEXT,
    source_size INTEGER,
    saved_path TEXT,
    status TEXT,
    extracted_text TEXT,
    created_at TEXT,
    FOREIGN KEY(email_id) REFERENCES emails(id)
);

CREATE TABLE IF NOT EXISTS document_index (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    source_type TEXT,
    source_name TEXT,
    company_name TEXT,
    category TEXT,
    original_path TEXT,
    saved_path TEXT,
    content_hash TEXT UNIQUE,
    status TEXT,
    extracted_text TEXT,
    created_at TEXT
);

CREATE TABLE IF NOT EXISTS logs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    level TEXT,
    area TEXT,
    message TEXT,
    payload TEXT,
    created_at TEXT
);
"""


def connect_db() -> sqlite3.Connection:
    ensure_dirs()
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def init_db() -> None:
    with connect_db() as conn:
        conn.executescript(SCHEMA)
        conn.commit()


def log_event(level: str, area: str, message: str, payload: Optional[dict] = None) -> None:
    try:
        with connect_db() as conn:
            conn.execute(
                "INSERT INTO logs(level, area, message, payload, created_at) VALUES(?,?,?,?,?)",
                (level, area, message, json.dumps(payload or {}, ensure_ascii=False), now_iso()),
            )
            conn.commit()
    except Exception:
        pass


def db_df(query: str, params: Tuple[Any, ...] = ()) -> Any:
    with connect_db() as conn:
        if pd is None:
            rows = conn.execute(query, params).fetchall()
            return [dict(r) for r in rows]
        return pd.read_sql_query(query, conn, params=params)


def upsert_client(
    ragione_sociale: str,
    partita_iva: str = "",
    codice_fiscale: str = "",
    pec: str = "",
    email_addr: str = "",
    amministratore: str = "",
    ateco: str = "",
    aliases: Optional[List[str]] = None,
    note: str = "",
) -> int:
    ragione_sociale = clean_text(ragione_sociale).upper()
    if not ragione_sociale:
        raise ValueError("Ragione sociale obbligatoria")
    cartella = safe_folder(ragione_sociale)
    aliases = aliases or []
    with connect_db() as conn:
        row = conn.execute("SELECT id FROM clienti WHERE ragione_sociale=?", (ragione_sociale,)).fetchone()
        if row:
            cid = int(row["id"])
            conn.execute(
                """UPDATE clienti SET partita_iva=?, codice_fiscale=?, pec=?, email=?, amministratore=?, ateco=?, cartella_cliente=?, note=?, updated_at=? WHERE id=?""",
                (partita_iva, codice_fiscale, pec, email_addr, amministratore, ateco, cartella, note, now_iso(), cid),
            )
        else:
            cur = conn.execute(
                """INSERT INTO clienti(ragione_sociale, partita_iva, codice_fiscale, pec, email, amministratore, ateco, cartella_cliente, note, created_at, updated_at)
                   VALUES(?,?,?,?,?,?,?,?,?,?,?)""",
                (ragione_sociale, partita_iva, codice_fiscale, pec, email_addr, amministratore, ateco, cartella, note, now_iso(), now_iso()),
            )
            cid = int(cur.lastrowid)
        base_aliases = [ragione_sociale, cartella, partita_iva, codice_fiscale, pec, email_addr, amministratore]
        for a in list(base_aliases) + aliases:
            a = clean_text(a)
            if a:
                conn.execute(
                    "INSERT OR IGNORE INTO aliases(cliente_id, alias, alias_norm, created_at) VALUES(?,?,?,?)",
                    (cid, a, normalize_text(a), now_iso()),
                )
        conn.commit()
        return cid


def delete_client(client_id: int) -> None:
    with connect_db() as conn:
        conn.execute("DELETE FROM aliases WHERE cliente_id=?", (client_id,))
        conn.execute("DELETE FROM clienti WHERE id=?", (client_id,))
        conn.commit()


def get_clients() -> List[sqlite3.Row]:
    with connect_db() as conn:
        return conn.execute("SELECT * FROM clienti ORDER BY ragione_sociale").fetchall()


def get_client_aliases(client_id: int) -> List[str]:
    with connect_db() as conn:
        rows = conn.execute("SELECT alias FROM aliases WHERE cliente_id=? ORDER BY alias", (client_id,)).fetchall()
    return [r["alias"] for r in rows]


def load_alias_index() -> List[Dict[str, Any]]:
    with connect_db() as conn:
        rows = conn.execute(
            """
            SELECT c.id AS cliente_id, c.ragione_sociale, c.partita_iva, c.codice_fiscale, c.pec,
                   c.email, c.amministratore, c.cartella_cliente, a.alias, a.alias_norm
            FROM clienti c
            LEFT JOIN aliases a ON a.cliente_id = c.id
            ORDER BY c.ragione_sociale
            """
        ).fetchall()
    return [dict(r) for r in rows]


def seed_demo_clients() -> None:
    examples = [
        {
            "ragione_sociale": "BEL GARDEN EUROPE S.R.L.",
            "partita_iva": "12958900966",
            "pec": "bge@arubapec.it",
            "email_addr": "bge@belgardeneurope.com",
            "amministratore": "Coletta Daniele",
            "aliases": ["BelGarden", "BGE", "Bel Garden", "documentazione BelGarden"],
        },
        {
            "ragione_sociale": "PELCOM S.R.L.",
            "aliases": ["Pelcom"],
        },
        {
            "ragione_sociale": "ETS GROUP S.R.L.",
            "aliases": ["ETS Group"],
        },
    ]
    for item in examples:
        try:
            upsert_client(**item)
        except Exception:
            pass


# =============================================================================
# RICONOSCIMENTO AZIENDA E CATEGORIA
# =============================================================================

@dataclass
class RecognitionResult:
    cliente_id: Optional[int]
    company_name: str
    confidence: int
    reason: str
    matched_alias: str = ""


def text_contains_alias(text: str, alias_norm: str) -> bool:
    if not alias_norm:
        return False
    if len(alias_norm) <= 3 and alias_norm not in text.split():
        return False
    return alias_norm in text


def recognize_company(subject: str = "", body: str = "", attachment_text: str = "", filename: str = "", sender: str = "", manual_query: str = "") -> RecognitionResult:
    # Peso conforme alla priorita operativa:
    # 1 Oggetto, 2 corpo, 3 allegato, 4 PIVA/CF/PEC/amministratore, 5 nome file, 6 mittente.
    sources = [
        ("oggetto", subject, 42),
        ("corpo", body, 28),
        ("allegato", attachment_text, 25),
        ("nome_file", filename, 12),
        ("mittente", sender, 10),
        ("ricerca", manual_query, 35),
    ]
    aliases = load_alias_index()
    best: Optional[Dict[str, Any]] = None
    best_score = 0
    best_reason_parts: List[str] = []

    for row in aliases:
        alias = row.get("alias") or row.get("ragione_sociale") or ""
        alias_norm = row.get("alias_norm") or normalize_text(alias)
        if not alias_norm:
            continue
        score = 0
        reasons = []
        for src_name, src_text, weight in sources:
            src_norm = normalize_text(src_text)
            if text_contains_alias(src_norm, alias_norm):
                add = weight
                # Se corrisponde a p.iva/cf/pec, alza la certezza.
                if alias_norm.isdigit() and len(alias_norm) >= 11:
                    add += 25
                if "@" in alias_norm:
                    add += 18
                score += add
                reasons.append(f"alias '{alias}' in {src_name}")
        if score > best_score:
            best = row
            best_score = score
            best_reason_parts = reasons

    if best and best_score >= 35:
        confidence = min(99, max(40, best_score))
        return RecognitionResult(
            cliente_id=int(best["cliente_id"]),
            company_name=best["ragione_sociale"],
            confidence=confidence,
            reason="; ".join(best_reason_parts) or "alias cliente riconosciuto",
            matched_alias=best.get("alias") or "",
        )

    # Fallback: tenta estrazione ragione sociale da testo.
    text = clean_text(" ".join([subject, body, attachment_text, filename, manual_query]))
    candidate = extract_company_candidate(text)
    if candidate:
        return RecognitionResult(None, candidate.upper(), 45, "candidato estratto dal testo; cliente non presente in anagrafica")

    return RecognitionResult(None, "DA_VERIFICARE", 0, "nessun cliente riconosciuto")


def extract_company_candidate(text: str) -> str:
    if not text:
        return ""
    # Cattura frasi con suffisso societario.
    pattern = re.compile(r"([A-ZÀ-Ý0-9][A-ZÀ-Ý0-9&.,'\- ]{2,80}\s+(?:S\.?R\.?L\.?|SRL|S\.?P\.?A\.?|SPA|S\.?A\.?S\.?|SAS|S\.?N\.?C\.?|SNC))", re.I)
    matches = pattern.findall(text)
    if matches:
        return clean_text(matches[0])[:90]
    # fallback su parole dopo documentazione / pratica / cliente
    pattern2 = re.compile(r"(?:documentazione|pratica|cliente|azienda)\s+([A-ZÀ-Ý][A-ZÀ-Ý0-9&.,'\- ]{2,50})", re.I)
    m = pattern2.search(text)
    if m:
        return clean_text(m.group(1))[:70]
    return ""


def detect_category(filename: str = "", text: str = "", default: str = "ALTRO_DA_VERIFICARE") -> str:
    combined = normalize_text(f"{filename} {text}")
    scores: Dict[str, int] = {}
    for category, keys in CATEGORY_KEYWORDS.items():
        score = 0
        for k in keys:
            if normalize_text(k) in combined:
                score += 1
        if score:
            scores[category] = score
    if not scores:
        ext = Path(filename or "").suffix.lower()
        if ext in [".eml", ".msg"]:
            return "MAIL"
        return default
    return max(scores, key=scores.get)


def category_folder(category: str) -> str:
    category = (category or "ALTRO_DA_VERIFICARE").upper()
    return category if category in CATEGORIES else "ALTRO_DA_VERIFICARE"


def build_archive_path(sender: str, company_name: str, category: str) -> Path:
    mittente = sanitize_email_for_folder(sender)
    azienda = safe_folder(company_name or "DA_VERIFICARE")
    cat = category_folder(category)
    path = ARCHIVE_ROOT / mittente / azienda / cat
    path.mkdir(parents=True, exist_ok=True)
    return path


def build_verify_path(sender: str, possible_company: str = "DA_VERIFICARE") -> Path:
    mittente = sanitize_email_for_folder(sender)
    path = ARCHIVE_ROOT / "DA_VERIFICARE" / mittente / safe_folder(possible_company or "AZIENDA_INCERTA")
    path.mkdir(parents=True, exist_ok=True)
    return path


# =============================================================================
# LETTURA DOCUMENTI
# =============================================================================

def extract_text_from_pdf_bytes(data: bytes, max_pages: int = 8) -> str:
    if PdfReader is None:
        return ""
    try:
        reader = PdfReader(io.BytesIO(data))
        parts: List[str] = []
        for page in reader.pages[:max_pages]:
            try:
                parts.append(page.extract_text() or "")
            except Exception:
                continue
        return clean_text("\n".join(parts))
    except Exception:
        return ""


def extract_text_from_image_bytes(data: bytes) -> str:
    if Image is None or pytesseract is None:
        return ""
    try:
        img = Image.open(io.BytesIO(data))
        return clean_text(pytesseract.image_to_string(img, lang="ita+eng"))
    except Exception:
        try:
            img = Image.open(io.BytesIO(data))
            return clean_text(pytesseract.image_to_string(img))
        except Exception:
            return ""


def extract_text_from_bytes(filename: str, data: bytes) -> str:
    ext = Path(filename).suffix.lower()
    if ext == ".pdf":
        return extract_text_from_pdf_bytes(data)
    if ext in [".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp"]:
        return extract_text_from_image_bytes(data)
    if ext in [".txt", ".csv", ".log"]:
        try:
            return clean_text(data.decode("utf-8", errors="replace"))
        except Exception:
            return ""
    return ""


def should_skip_auto_attachment(filename: str, data: bytes) -> bool:
    # Non scaricare automaticamente immagini decorative/piccole delle email.
    ext = Path(filename or "").suffix.lower()
    if ext in [".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp"] and len(data) < 250_000:
        return True
    name = normalize_text(filename)
    if any(x in name for x in ["logo", "firma", "signature", "facebook", "linkedin", "instagram", "image001", "image002"]):
        return True
    return False


# =============================================================================
# PDF REPORT / EMAIL
# =============================================================================

def _pdf_header_footer(canvas, doc, title: str = PROJECT_NAME) -> None:
    canvas.saveState()
    w, h = A4
    canvas.setFillColor(colors.HexColor("#0B1F3A"))
    canvas.rect(0, h - 1.3 * cm, w, 1.3 * cm, fill=True, stroke=False)
    canvas.setFillColor(colors.white)
    canvas.setFont("Helvetica-Bold", 10)
    canvas.drawString(1.3 * cm, h - 0.82 * cm, title)
    canvas.setFillColor(colors.HexColor("#B87333"))
    canvas.setFont("Helvetica", 8)
    canvas.drawRightString(w - 1.2 * cm, 0.8 * cm, f"FinancePlus.Tech | pag. {doc.page}")
    canvas.restoreState()


def make_pdf(path: Path, title: str, sections: List[Tuple[str, Any]]) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    if SimpleDocTemplate is None:
        # fallback TXT con estensione .txt se reportlab non installato
        fallback = path.with_suffix(".txt")
        with fallback.open("w", encoding="utf-8") as f:
            f.write(title + "\n" + "=" * len(title) + "\n\n")
            for heading, body in sections:
                f.write(heading + "\n" + "-" * len(heading) + "\n")
                f.write(str(body) + "\n\n")
        return fallback

    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="FPTitle", parent=styles["Title"], textColor=colors.HexColor("#0B1F3A"), alignment=TA_CENTER, fontSize=18, leading=22))
    styles.add(ParagraphStyle(name="FPHeading", parent=styles["Heading2"], textColor=colors.HexColor("#0B1F3A"), fontSize=13, leading=16, spaceAfter=8))
    styles.add(ParagraphStyle(name="FPBody", parent=styles["BodyText"], fontSize=9, leading=12, alignment=TA_LEFT))
    doc = SimpleDocTemplate(str(path), pagesize=A4, rightMargin=1.4 * cm, leftMargin=1.4 * cm, topMargin=2 * cm, bottomMargin=1.5 * cm)
    story: List[Any] = [Paragraph(title, styles["FPTitle"]), Spacer(1, 0.4 * cm)]
    for heading, body in sections:
        story.append(Paragraph(str(heading), styles["FPHeading"]))
        if isinstance(body, list):
            # table data
            table = Table(body, repeatRows=1)
            table.setStyle(
                TableStyle(
                    [
                        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0B1F3A")),
                        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                        ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#D9D9D9")),
                        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                        ("FONTSIZE", (0, 0), (-1, -1), 7),
                        ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ]
                )
            )
            story.append(table)
        else:
            text = str(body).replace("\n", "<br/>")
            story.append(Paragraph(text, styles["FPBody"]))
        story.append(Spacer(1, 0.3 * cm))
    doc.build(story, onFirstPage=lambda c, d: _pdf_header_footer(c, d, title), onLaterPages=lambda c, d: _pdf_header_footer(c, d, title))
    return path


def make_email_pdf(path: Path, sender: str, recipients: str, subject: str, email_date: str, body: str, summary: str) -> Path:
    sections = [
        ("Dati email", f"Data: {email_date}\nMittente: {sender}\nDestinatari: {recipients}\nOggetto: {subject}"),
        ("Sintesi intelligente", summary or "Nessuna sintesi disponibile."),
        ("Corpo email", body or "Corpo email non disponibile."),
    ]
    return make_pdf(path, f"MAIL - {truncate(subject, 70)}", sections)


def make_download_report(rows: List[Dict[str, Any]], title: str = "REPORT SCARICO EMAIL / ALLEGATI") -> Path:
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    path = REPORT_ROOT / f"{safe_filename(title)}_{stamp}.pdf"
    total = len(rows)
    saved = sum(1 for r in rows if str(r.get("stato", "")).lower() in ["salvato", "scaricata", "ok"])
    dup = sum(1 for r in rows if "duplic" in str(r.get("stato", "")).lower())
    verify = sum(1 for r in rows if "verific" in str(r.get("stato", "")).lower())
    errors = sum(1 for r in rows if "erro" in str(r.get("stato", "")).lower())
    table = [["Data", "Mittente", "Azienda", "Tipo", "Stato", "Conf.", "Oggetto/File"]]
    for r in rows[:80]:
        table.append([
            truncate(str(r.get("data", "")), 16),
            truncate(str(r.get("mittente", "")), 25),
            truncate(str(r.get("azienda", "")), 24),
            truncate(str(r.get("categoria", "")), 20),
            truncate(str(r.get("stato", "")), 16),
            str(r.get("confidenza", "")),
            truncate(str(r.get("oggetto_file", "")), 35),
        ])
    sections = [
        ("Riepilogo generale", f"Totale righe: {total}\nSalvati: {saved}\nDuplicati esclusi: {dup}\nDa verificare: {verify}\nErrori: {errors}\nGenerato il: {now_iso()}"),
        ("Dettaglio operativo", table),
    ]
    return make_pdf(path, title, sections)


# =============================================================================
# EMAIL / IMAP
# =============================================================================

@dataclass
class MailAccount:
    id: Optional[int]
    nome: str
    imap_server: str
    imap_port: int
    username: str
    password: str
    use_ssl: bool = True
    active: bool = True


def save_account(account: MailAccount) -> int:
    with connect_db() as conn:
        if account.id:
            conn.execute(
                """UPDATE accounts SET nome=?, imap_server=?, imap_port=?, username=?, password=?, use_ssl=?, active=?, updated_at=? WHERE id=?""",
                (account.nome, account.imap_server, account.imap_port, account.username, account.password, int(account.use_ssl), int(account.active), now_iso(), account.id),
            )
            aid = account.id
        else:
            cur = conn.execute(
                """INSERT INTO accounts(nome, imap_server, imap_port, username, password, use_ssl, active, created_at, updated_at)
                   VALUES(?,?,?,?,?,?,?,?,?)""",
                (account.nome, account.imap_server, account.imap_port, account.username, account.password, int(account.use_ssl), int(account.active), now_iso(), now_iso()),
            )
            aid = int(cur.lastrowid)
        conn.commit()
        return int(aid)


def get_accounts(active_only: bool = False) -> List[MailAccount]:
    sql = "SELECT * FROM accounts"
    if active_only:
        sql += " WHERE active=1"
    sql += " ORDER BY id"
    with connect_db() as conn:
        rows = conn.execute(sql).fetchall()
    return [
        MailAccount(
            id=int(r["id"]),
            nome=r["nome"],
            imap_server=r["imap_server"],
            imap_port=int(r["imap_port"] or 993),
            username=r["username"],
            password=r["password"] or "",
            use_ssl=bool(r["use_ssl"]),
            active=bool(r["active"]),
        )
        for r in rows
    ]


def delete_account(account_id: int) -> None:
    with connect_db() as conn:
        conn.execute("DELETE FROM accounts WHERE id=?", (account_id,))
        conn.commit()


def imap_connect(account: MailAccount) -> imaplib.IMAP4:
    if account.use_ssl:
        imap = imaplib.IMAP4_SSL(account.imap_server, account.imap_port)
    else:
        imap = imaplib.IMAP4(account.imap_server, account.imap_port)
    imap.login(account.username, account.password)
    return imap


def build_imap_search_query(company_query: str = "", since: Optional[dt.date] = None, until: Optional[dt.date] = None, include_body: bool = True) -> str:
    parts = []
    if since:
        parts += ["SINCE", since.strftime("%d-%b-%Y")]
    if until:
        # IMAP BEFORE e' esclusivo: aggiunge un giorno.
        before = until + dt.timedelta(days=1)
        parts += ["BEFORE", before.strftime("%d-%b-%Y")]
    if company_query:
        q = company_query.replace('"', "")
        # TEXT cerca in header e body; piu compatibile.
        parts += ["TEXT", f'"{q}"']
    if not parts:
        return "ALL"
    return " ".join(parts)


def fetch_imap_messages(account: MailAccount, company_query: str = "", since: Optional[dt.date] = None, until: Optional[dt.date] = None, limit: int = 50) -> List[Dict[str, Any]]:
    out: List[Dict[str, Any]] = []
    imap: Optional[imaplib.IMAP4] = None
    try:
        imap = imap_connect(account)
        imap.select("INBOX")
        search_query = build_imap_search_query(company_query, since, until)
        typ, data = imap.search(None, search_query)
        if typ != "OK":
            raise RuntimeError(f"Ricerca IMAP fallita: {typ} {data}")
        ids = data[0].split()[-limit:]
        ids = list(reversed(ids))
        for uid in ids:
            typ, msg_data = imap.fetch(uid, "(RFC822)")
            if typ != "OK" or not msg_data:
                continue
            raw = b""
            for part in msg_data:
                if isinstance(part, tuple):
                    raw += part[1]
            if not raw:
                continue
            parsed = parse_raw_email(raw)
            parsed["account_id"] = account.id
            parsed["account_name"] = account.nome
            parsed["message_uid"] = uid.decode(errors="ignore")
            parsed["raw_bytes"] = raw
            # Raffina: se la ricerca TEXT non basta, comunque filtra su alias query a livello app.
            if company_query:
                hay = normalize_text(" ".join([parsed.get("subject", ""), parsed.get("body", ""), parsed.get("sender", "")]))
                if normalize_text(company_query) not in hay:
                    # Mantieni comunque, perche IMAP puo trovare in header non decodificati.
                    pass
            out.append(parsed)
    finally:
        try:
            if imap:
                imap.logout()
        except Exception:
            pass
    return out


def parse_raw_email(raw: bytes) -> Dict[str, Any]:
    msg = email.message_from_bytes(raw, policy=email.policy.default)
    subject = decode_header_value(msg.get("Subject"))
    sender = decode_header_value(msg.get("From"))
    recipients = decode_header_value(msg.get("To"))
    message_id = clean_text(msg.get("Message-ID") or "")
    email_date = clean_text(msg.get("Date") or "")
    body = extract_email_body(msg)
    attachments = []
    for part in msg.walk():
        disposition = part.get_content_disposition()
        filename = decode_header_value(part.get_filename())
        if disposition == "attachment" or filename:
            try:
                payload = part.get_payload(decode=True) or b""
            except Exception:
                payload = b""
            if not filename:
                filename = f"allegato_{len(attachments)+1}.bin"
            attachments.append({"filename": filename, "data": payload, "content_type": part.get_content_type(), "size": len(payload)})
    return {
        "subject": subject,
        "sender": sender,
        "recipients": recipients,
        "message_id": message_id,
        "email_date": email_date,
        "body": body,
        "attachments": attachments,
        "raw_bytes": raw,
    }


def extract_email_body(msg: email.message.EmailMessage) -> str:
    # Preferisci text/plain; fallback text/html ripulito.
    plain_parts = []
    html_parts = []
    if msg.is_multipart():
        for part in msg.walk():
            ctype = part.get_content_type()
            disp = part.get_content_disposition()
            if disp == "attachment":
                continue
            try:
                content = part.get_content()
            except Exception:
                try:
                    payload = part.get_payload(decode=True) or b""
                    charset = part.get_content_charset() or "utf-8"
                    content = payload.decode(charset, errors="replace")
                except Exception:
                    content = ""
            if ctype == "text/plain":
                plain_parts.append(str(content))
            elif ctype == "text/html":
                html_parts.append(strip_html(str(content)))
    else:
        try:
            content = msg.get_content()
        except Exception:
            content = ""
        if msg.get_content_type() == "text/html":
            html_parts.append(strip_html(str(content)))
        else:
            plain_parts.append(str(content))
    return clean_text("\n".join(plain_parts) or "\n".join(html_parts))


def strip_html(html: str) -> str:
    html = re.sub(r"(?is)<(script|style).*?>.*?</\1>", " ", html)
    html = re.sub(r"(?is)<br\s*/?>", "\n", html)
    html = re.sub(r"(?is)</p>", "\n", html)
    html = re.sub(r"(?is)<.*?>", " ", html)
    return clean_text(html)


def store_email_and_attachments(parsed: Dict[str, Any], manual_company_query: str = "", mode: str = "selected") -> Dict[str, Any]:
    raw = parsed.get("raw_bytes") or b""
    subject = parsed.get("subject", "")
    body = parsed.get("body", "")
    sender = parsed.get("sender", "")
    recipients = parsed.get("recipients", "")
    email_date = parsed.get("email_date", "")
    account_id = parsed.get("account_id")
    message_uid = parsed.get("message_uid", "")
    message_id = parsed.get("message_id", "")

    # Estrai testo allegati per riconoscimento, ma limita per prestazioni.
    attachment_texts = []
    for att in parsed.get("attachments", [])[:5]:
        if should_skip_auto_attachment(att.get("filename", ""), att.get("data", b"")):
            continue
        attachment_texts.append(extract_text_from_bytes(att.get("filename", ""), att.get("data", b""))[:4000])
    attachment_text = clean_text(" ".join(attachment_texts))

    rec = recognize_company(subject=subject, body=body, attachment_text=attachment_text, sender=sender, manual_query=manual_company_query)
    mail_category = "MAIL"
    summary = generate_short_summary(subject, body, attachment_text)
    email_dt = parse_email_date(email_date)
    file_date = date_for_filename(email_dt or email_date)
    pdf_date = date_for_pdf_name(email_dt or email_date)
    eml_hash = sha256_bytes(raw) if raw else ""
    status = "scaricata" if rec.confidence >= 35 else "da_verificare"

    if rec.confidence >= 35:
        mail_dir = build_archive_path(sender, rec.company_name, mail_category)
    else:
        mail_dir = build_verify_path(sender, rec.company_name)

    base = safe_filename(f"MAIL_{pdf_date}_{subject[:55]}")
    eml_path = mail_dir / f"{base}.eml"
    pdf_path = mail_dir / f"{base}.pdf"

    # Anti-duplicato email su hash/percorso.
    with connect_db() as conn:
        duplicate = None
        if eml_hash:
            duplicate = conn.execute("SELECT id, eml_path FROM emails WHERE eml_hash=?", (eml_hash,)).fetchone()
        if duplicate:
            status = "duplicato_email"
            email_db_id = int(duplicate["id"])
        else:
            if raw:
                eml_path.write_bytes(raw)
            make_email_pdf(pdf_path, sender, recipients, subject, email_date, body, summary)
            cur = conn.execute(
                """INSERT OR IGNORE INTO emails(account_id, message_uid, message_id, sender, recipients, subject, email_date, body, company_id, company_name, confidence, category, status, summary, eml_hash, eml_path, pdf_path, created_at)
                   VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (account_id, message_uid, message_id, sender, recipients, subject, email_date, body, rec.cliente_id, rec.company_name, rec.confidence, mail_category, status, summary, eml_hash, str(eml_path), str(pdf_path), now_iso()),
            )
            email_db_id = int(cur.lastrowid or 0)
            if not email_db_id:
                row = conn.execute("SELECT id FROM emails WHERE account_id=? AND message_uid=?", (account_id, message_uid)).fetchone()
                email_db_id = int(row["id"]) if row else 0
        conn.commit()

    report_rows = [{
        "data": file_date,
        "mittente": sender,
        "azienda": rec.company_name,
        "categoria": "MAIL",
        "stato": status,
        "confidenza": rec.confidence,
        "oggetto_file": subject,
        "path": str(pdf_path),
        "reason": rec.reason,
    }]

    # Allegati
    for att in parsed.get("attachments", []):
        filename = att.get("filename", "allegato.bin")
        data = att.get("data", b"")
        if not data:
            continue
        if should_skip_auto_attachment(filename, data):
            report_rows.append({
                "data": file_date,
                "mittente": sender,
                "azienda": rec.company_name,
                "categoria": "IMMAGINE_DECORATIVA",
                "stato": "saltata_automaticamente",
                "confidenza": rec.confidence,
                "oggetto_file": filename,
                "path": "",
                "reason": "immagine/firma/logo esclusa dallo scarico automatico",
            })
            continue
        extracted = extract_text_from_bytes(filename, data)
        att_rec = recognize_company(subject=subject, body=body, attachment_text=extracted, filename=filename, sender=sender, manual_query=manual_company_query)
        final_rec = att_rec if att_rec.confidence > rec.confidence else rec
        category = detect_category(filename, extracted, default="ALTRO_DA_VERIFICARE")
        content_hash = sha256_bytes(data)
        with connect_db() as conn:
            existing = conn.execute("SELECT saved_path, company_name, category FROM attachments WHERE content_hash=? UNION SELECT saved_path, company_name, category FROM document_index WHERE content_hash=?", (content_hash, content_hash)).fetchone()
        if existing:
            att_status = f"duplicato - gia presente in {existing['company_name']} / {existing['category']}"
            saved_path = existing["saved_path"]
        else:
            if final_rec.confidence >= 35:
                target_dir = build_archive_path(sender, final_rec.company_name, category)
            else:
                target_dir = build_verify_path(sender, final_rec.company_name)
                category = "ALTRO_DA_VERIFICARE"
            stem = Path(filename).stem
            ext = Path(filename).suffix or ".bin"
            out_name = f"{safe_filename(stem)}_{file_date}{ext}"
            saved = target_dir / out_name
            # Evita collisioni nome.
            i = 2
            while saved.exists():
                saved = target_dir / f"{safe_filename(stem)}_{file_date}_{i}{ext}"
                i += 1
            saved.write_bytes(data)
            saved_path = str(saved)
            att_status = "salvato" if final_rec.confidence >= 35 else "da_verificare"
            with connect_db() as conn:
                conn.execute(
                    """INSERT INTO attachments(email_id, filename, category, company_name, content_hash, source_size, saved_path, status, extracted_text, created_at)
                       VALUES(?,?,?,?,?,?,?,?,?,?)""",
                    (email_db_id, filename, category, final_rec.company_name, content_hash, len(data), saved_path, att_status, extracted[:10000], now_iso()),
                )
                conn.execute(
                    """INSERT OR IGNORE INTO document_index(source_type, source_name, company_name, category, original_path, saved_path, content_hash, status, extracted_text, created_at)
                       VALUES(?,?,?,?,?,?,?,?,?,?)""",
                    ("email_attachment", filename, final_rec.company_name, category, "", saved_path, content_hash, att_status, extracted[:10000], now_iso()),
                )
                conn.commit()
        report_rows.append({
            "data": file_date,
            "mittente": sender,
            "azienda": final_rec.company_name,
            "categoria": category,
            "stato": att_status,
            "confidenza": final_rec.confidence,
            "oggetto_file": filename,
            "path": saved_path,
            "reason": final_rec.reason,
        })
    return {"recognition": dataclasses.asdict(rec), "rows": report_rows, "email_pdf": str(pdf_path), "email_eml": str(eml_path)}


# =============================================================================
# IMPORT CARTELLA LOCALE / DOCUMENTI
# =============================================================================

def scan_local_folder(root_path: Path, recursive: bool = True) -> List[Path]:
    patterns = ["*.pdf", "*.txt", "*.csv", "*.xlsx", "*.xls", "*.docx", "*.png", "*.jpg", "*.jpeg", "*.tif", "*.tiff"]
    files: List[Path] = []
    for pat in patterns:
        files.extend(root_path.rglob(pat) if recursive else root_path.glob(pat))
    return [p for p in files if p.is_file()]


def import_local_file(path: Path, manual_company_query: str = "", sender_label: str = "IMPORT_LOCALE") -> Dict[str, Any]:
    data = path.read_bytes()
    content_hash = sha256_bytes(data)
    extracted = extract_text_from_bytes(path.name, data)
    rec = recognize_company(subject=path.name, body="", attachment_text=extracted, filename=path.name, sender=sender_label, manual_query=manual_company_query)
    category = detect_category(path.name, extracted)
    date_stamp = date_for_filename()
    with connect_db() as conn:
        existing = conn.execute("SELECT saved_path, company_name, category FROM document_index WHERE content_hash=?", (content_hash,)).fetchone()
    if existing:
        return {
            "file": str(path),
            "azienda": existing["company_name"],
            "categoria": existing["category"],
            "stato": f"duplicato - gia presente in {existing['company_name']} / {existing['category']}",
            "confidenza": rec.confidence,
            "path": existing["saved_path"],
            "reason": "hash SHA256 gia indicizzato",
        }
    if rec.confidence >= 35:
        target_dir = build_archive_path(sender_label, rec.company_name, category)
        status = "salvato"
    else:
        target_dir = build_verify_path(sender_label, rec.company_name)
        category = "ALTRO_DA_VERIFICARE"
        status = "da_verificare"
    saved = target_dir / f"{safe_filename(path.stem)}_{date_stamp}{path.suffix}"
    i = 2
    while saved.exists():
        saved = target_dir / f"{safe_filename(path.stem)}_{date_stamp}_{i}{path.suffix}"
        i += 1
    shutil.copy2(path, saved)
    with connect_db() as conn:
        conn.execute(
            """INSERT OR IGNORE INTO document_index(source_type, source_name, company_name, category, original_path, saved_path, content_hash, status, extracted_text, created_at)
               VALUES(?,?,?,?,?,?,?,?,?,?)""",
            ("local_file", path.name, rec.company_name, category, str(path), str(saved), content_hash, status, extracted[:10000], now_iso()),
        )
        conn.commit()
    return {
        "file": str(path),
        "azienda": rec.company_name,
        "categoria": category,
        "stato": status,
        "confidenza": rec.confidence,
        "path": str(saved),
        "reason": rec.reason,
    }


def import_uploaded_file(uploaded_file: Any, manual_company_query: str = "", sender_label: str = "UPLOAD") -> Dict[str, Any]:
    data = uploaded_file.getvalue()
    original_name = uploaded_file.name
    content_hash = sha256_bytes(data)
    extracted = extract_text_from_bytes(original_name, data)
    rec = recognize_company(subject=original_name, attachment_text=extracted, filename=original_name, sender=sender_label, manual_query=manual_company_query)
    category = detect_category(original_name, extracted)
    date_stamp = date_for_filename()
    with connect_db() as conn:
        existing = conn.execute("SELECT saved_path, company_name, category FROM document_index WHERE content_hash=?", (content_hash,)).fetchone()
    if existing:
        return {
            "file": original_name,
            "azienda": existing["company_name"],
            "categoria": existing["category"],
            "stato": f"duplicato - gia presente in {existing['company_name']} / {existing['category']}",
            "confidenza": rec.confidence,
            "path": existing["saved_path"],
            "reason": "hash SHA256 gia indicizzato",
        }
    target_dir = build_archive_path(sender_label, rec.company_name, category) if rec.confidence >= 35 else build_verify_path(sender_label, rec.company_name)
    if rec.confidence < 35:
        category = "ALTRO_DA_VERIFICARE"
    saved = target_dir / f"{safe_filename(Path(original_name).stem)}_{date_stamp}{Path(original_name).suffix}"
    i = 2
    while saved.exists():
        saved = target_dir / f"{safe_filename(Path(original_name).stem)}_{date_stamp}_{i}{Path(original_name).suffix}"
        i += 1
    saved.write_bytes(data)
    status = "salvato" if rec.confidence >= 35 else "da_verificare"
    with connect_db() as conn:
        conn.execute(
            """INSERT OR IGNORE INTO document_index(source_type, source_name, company_name, category, original_path, saved_path, content_hash, status, extracted_text, created_at)
               VALUES(?,?,?,?,?,?,?,?,?,?)""",
            ("upload", original_name, rec.company_name, category, original_name, str(saved), content_hash, status, extracted[:10000], now_iso()),
        )
        conn.commit()
    return {"file": original_name, "azienda": rec.company_name, "categoria": category, "stato": status, "confidenza": rec.confidence, "path": str(saved), "reason": rec.reason}


# =============================================================================
# STREAMLIT UI
# =============================================================================

def inject_css() -> None:
    st.markdown(
        """
        <style>
        :root {
            --fp-blue: #0B1F3A;
            --fp-blue2: #123B63;
            --fp-copper: #B87333;
            --fp-bg: #F5F7FB;
            --fp-card: #FFFFFF;
        }
        .stApp { background: var(--fp-bg); }
        section[data-testid="stSidebar"] { background: linear-gradient(180deg, #0B1F3A 0%, #123B63 100%); }
        section[data-testid="stSidebar"] * { color: #FFFFFF !important; }
        .fp-title {
            padding: 1.2rem 1.4rem; border-radius: 18px;
            background: linear-gradient(135deg, #0B1F3A 0%, #123B63 65%, #B87333 100%);
            color: white; margin-bottom: 1rem;
            box-shadow: 0 8px 24px rgba(11,31,58,.18);
        }
        .fp-title h1 { margin: 0; font-size: 2rem; }
        .fp-title p { margin: .4rem 0 0 0; color: #EDEDED; }
        .fp-card {
            background: white; padding: 1rem; border-radius: 16px;
            border: 1px solid #E8EAF0; box-shadow: 0 4px 18px rgba(11,31,58,.06);
        }
        .fp-kpi {
            background: white; border-left: 5px solid #B87333; border-radius: 14px;
            padding: 1rem; box-shadow: 0 4px 16px rgba(0,0,0,.05);
        }
        .fp-small { color: #6B7280; font-size: .88rem; }
        div.stButton > button[kind="primary"] { background-color: #B87333; border-color: #B87333; }
        div[data-testid="stMetric"] { background: white; padding: .7rem; border-radius: 14px; border: 1px solid #E5E7EB; }
        </style>
        """,
        unsafe_allow_html=True,
    )


def sidebar_nav() -> str:
    st.sidebar.markdown("# FinancePlus.Tech")
    st.sidebar.markdown(f"**{PROJECT_NAME}**  \n{APP_VERSION}")
    menu = st.sidebar.radio(
        "Menu",
        [
            "Dashboard",
            "CERCA AZIENDA",
            "Scarico email",
            "Importa documenti/cartella",
            "Clienti e alias",
            "Da verificare",
            "Archivio e report",
            "Account mail",
            "OpenAI / API",
            "Guida rapida",
        ],
    )
    st.sidebar.divider()
    st.sidebar.caption("Archivio: MITTENTE → AZIENDA → CATEGORIA")
    st.sidebar.caption(f"DB: {DB_PATH}")
    return menu


def header(title: str, subtitle: str = "") -> None:
    st.markdown(
        f"""
        <div class="fp-title">
            <h1>{title}</h1>
            <p>{subtitle}</p>
        </div>
        """,
        unsafe_allow_html=True,
    )


def dashboard_page() -> None:
    header("WEB APP 03_07", "Gestionale unico FinancePlus per mail, allegati, archivio IA, clienti, alias, report e anti-duplicati.")
    c1, c2, c3, c4 = st.columns(4)
    with connect_db() as conn:
        clienti = conn.execute("SELECT COUNT(*) c FROM clienti").fetchone()["c"]
        emails = conn.execute("SELECT COUNT(*) c FROM emails").fetchone()["c"]
        docs = conn.execute("SELECT COUNT(*) c FROM document_index").fetchone()["c"]
        verify = conn.execute("SELECT COUNT(*) c FROM document_index WHERE status LIKE '%verificare%' OR company_name='DA_VERIFICARE'").fetchone()["c"]
    c1.metric("Clienti", clienti)
    c2.metric("Email archiviate", emails)
    c3.metric("Documenti indicizzati", docs)
    c4.metric("Da verificare", verify)

    st.subheader("Funzioni integrate")
    st.markdown(
        """
        - **CERCA AZIENDA** con `VEDI TUTTO`, `SCARICA TUTTO`, `SCARICA SELEZIONATI`.
        - Riconoscimento azienda da **oggetto email, corpo, allegati, partita IVA, codice fiscale, PEC, amministratore, alias e mittente**.
        - Archivio automatico: **ARCHIVIO_GENERALE / MITTENTE / AZIENDA / CATEGORIA**.
        - Cartella **DA_VERIFICARE** quando la confidenza è bassa.
        - Database SQLite con clienti, alias, account, email, allegati, hash e log.
        - Anti-duplicati con **SHA256**, non solo nome file.
        - PDF email e PDF riepilogativo scarico.
        - OpenAI opzionale tramite `.env`, variabile ambiente o `st.secrets`, mai dentro il codice.
        """
    )

    st.subheader("Ultime attività")
    logs = db_df("SELECT created_at, level, area, message FROM logs ORDER BY id DESC LIMIT 20")
    if pd is not None and hasattr(logs, "empty") and not logs.empty:
        st.dataframe(logs, use_container_width=True, hide_index=True)
    else:
        st.info("Nessun log ancora disponibile.")


def clients_page() -> None:
    header("Clienti e alias", "Anagrafica clienti SQLite per riconoscere sempre la stessa azienda anche con nomi abbreviati.")
    with st.expander("Nuovo / modifica cliente", expanded=True):
        col1, col2 = st.columns(2)
        with col1:
            ragione = st.text_input("Ragione sociale *", key="client_ragione")
            piva = st.text_input("Partita IVA", key="client_piva")
            cf = st.text_input("Codice fiscale", key="client_cf")
            pec = st.text_input("PEC", key="client_pec")
        with col2:
            email_addr = st.text_input("Email ordinaria", key="client_email")
            amm = st.text_input("Amministratore / referente", key="client_amm")
            ateco = st.text_input("ATECO", key="client_ateco")
            aliases_text = st.text_area("Alias, abbreviazioni, PEC, amministratori, parole chiave", key="client_aliases", height=110)
        note = st.text_area("Note", key="client_note", height=80)
        if st.button("Salva cliente", type="primary"):
            try:
                cid = upsert_client(ragione, piva, cf, pec, email_addr, amm, ateco, split_aliases(aliases_text), note)
                st.success(f"Cliente salvato. ID {cid}")
                log_event("INFO", "clienti", f"Cliente salvato: {ragione}")
            except Exception as exc:
                st.error(str(exc))
    col_a, col_b = st.columns([1, 3])
    with col_a:
        if st.button("Carica esempi BelGarden/Pelcom/ETS"):
            seed_demo_clients()
            st.success("Esempi caricati.")
    df = db_df(
        """
        SELECT c.id, c.ragione_sociale, c.partita_iva, c.codice_fiscale, c.pec, c.email, c.amministratore,
               GROUP_CONCAT(a.alias, '; ') AS aliases
        FROM clienti c LEFT JOIN aliases a ON a.cliente_id=c.id
        GROUP BY c.id
        ORDER BY c.ragione_sociale
        """
    )
    st.subheader("Elenco clienti")
    if pd is not None and hasattr(df, "empty") and not df.empty:
        st.dataframe(df, use_container_width=True, hide_index=True)
    else:
        st.info("Nessun cliente inserito.")


def accounts_page() -> None:
    header("Account mail", "Configura fino a 6 caselle IMAP. La password è salvata solo nel database locale se decidi di inserirla qui.")
    accounts = get_accounts()
    st.caption("Consiglio: per Gmail/Google Workspace usa password per app o OAuth esterno. Per PEC/IMAP inserisci server, porta e credenziali.")
    with st.expander("Nuovo account IMAP", expanded=len(accounts) == 0):
        col1, col2, col3 = st.columns(3)
        nome = col1.text_input("Nome account", placeholder="pratiche@financeplus.tech")
        server = col2.text_input("Server IMAP", placeholder="imap.gmail.com / imaps.pec.aruba.it")
        port = col3.number_input("Porta", value=993, step=1)
        user = st.text_input("Username/email")
        pwd = st.text_input("Password / app password", type="password")
        use_ssl = st.checkbox("Usa SSL", value=True)
        active = st.checkbox("Account attivo", value=True)
        if st.button("Salva account", type="primary"):
            if len(accounts) >= 6:
                st.error("Limite consigliato raggiunto: 6 account. Elimina un account o disattivane uno.")
            else:
                save_account(MailAccount(None, nome, server, int(port), user, pwd, use_ssl, active))
                st.success("Account salvato.")
                log_event("INFO", "account", f"Account salvato: {nome}")
                st.rerun()

    st.subheader("Account configurati")
    if not accounts:
        st.info("Nessun account configurato.")
        return
    for acc in accounts:
        with st.expander(f"{acc.id} - {acc.nome} / {acc.username}"):
            col1, col2, col3 = st.columns(3)
            col1.write(f"Server: `{acc.imap_server}`")
            col2.write(f"Porta: `{acc.imap_port}`")
            col3.write("Attivo" if acc.active else "Non attivo")
            t1, t2 = st.columns(2)
            if t1.button("Test connessione", key=f"test_acc_{acc.id}"):
                try:
                    im = imap_connect(acc)
                    im.logout()
                    st.success("Connessione IMAP riuscita.")
                except Exception as exc:
                    st.error(f"Errore connessione: {exc}")
            if t2.button("Elimina account", key=f"del_acc_{acc.id}"):
                delete_account(acc.id or 0)
                st.warning("Account eliminato.")
                st.rerun()


def search_company_page() -> None:
    header("CERCA AZIENDA", "Centro operativo: cerca per ragione sociale, alias, P.IVA, PEC, amministratore o parola presente nell'oggetto email.")
    query = st.text_input("Nome azienda / alias / P.IVA / PEC / amministratore", placeholder="Esempio: BelGarden, BGE, 12958900966")
    col1, col2, col3 = st.columns(3)
    since = col1.date_input("Data inizio", value=dt.date.today() - dt.timedelta(days=90))
    until = col2.date_input("Data fine", value=dt.date.today())
    limit = col3.number_input("Limite email per account", min_value=1, max_value=500, value=50, step=10)

    accounts = get_accounts(active_only=True)
    acc_labels = {f"{a.id} - {a.nome} ({a.username})": a for a in accounts}
    selected_labels = st.multiselect("Account da interrogare", list(acc_labels.keys()), default=list(acc_labels.keys())[:1])

    st.markdown("### Azioni")
    a1, a2, a3 = st.columns(3)
    if "search_results" not in st.session_state:
        st.session_state.search_results = []

    if a1.button("VEDI TUTTO", type="primary"):
        if not query:
            st.warning("Inserisci un nome azienda o alias.")
        elif not selected_labels:
            st.warning("Seleziona almeno un account.")
        else:
            all_rows: List[Dict[str, Any]] = []
            progress = st.progress(0)
            for idx, label in enumerate(selected_labels, start=1):
                acc = acc_labels[label]
                try:
                    msgs = fetch_imap_messages(acc, query, since, until, int(limit))
                    for m in msgs:
                        rec = recognize_company(subject=m.get("subject", ""), body=m.get("body", ""), sender=m.get("sender", ""), manual_query=query)
                        row = {
                            "key": f"{acc.id}_{m.get('message_uid')}",
                            "account": acc.nome,
                            "account_id": acc.id,
                            "message_uid": m.get("message_uid"),
                            "data_email": m.get("email_date", ""),
                            "mittente": m.get("sender", ""),
                            "oggetto": m.get("subject", ""),
                            "azienda_riconosciuta": rec.company_name,
                            "confidenza": rec.confidence,
                            "n_allegati": len(m.get("attachments", [])),
                            "stato": "trovata" if rec.confidence >= 35 else "da_verificare",
                            "sintesi": generate_short_summary(m.get("subject", ""), m.get("body", "")),
                            "_raw": m,
                        }
                        all_rows.append(row)
                except Exception as exc:
                    st.error(f"Errore account {acc.nome}: {exc}")
                    log_event("ERROR", "imap", f"Errore ricerca {acc.nome}: {exc}")
                progress.progress(idx / max(1, len(selected_labels)))
            st.session_state.search_results = all_rows
            st.success(f"Ricerca completata. Email trovate: {len(all_rows)}")

    results: List[Dict[str, Any]] = st.session_state.get("search_results", [])
    if results:
        display_rows = [{k: v for k, v in r.items() if not k.startswith("_")} for r in results]
        st.dataframe(display_rows, use_container_width=True, hide_index=True)
        st.subheader("Anteprima e selezione")
        selected_keys = []
        for i, row in enumerate(results[:100]):
            with st.expander(f"{i+1}. {truncate(row['oggetto'], 80)} | {row['mittente']} | allegati: {row['n_allegati']}"):
                checked = st.checkbox("Seleziona per SCARICA SELEZIONATI", key=f"sel_{row['key']}")
                if checked:
                    selected_keys.append(row["key"])
                st.write("**Azienda riconosciuta:**", row["azienda_riconosciuta"], "- confidenza", row["confidenza"])
                st.write("**Sintesi:**", row["sintesi"])
                st.text_area("Corpo email", value=row["_raw"].get("body", ""), height=140, key=f"body_{row['key']}")
                if row["_raw"].get("attachments"):
                    st.write("**Allegati:**")
                    for att in row["_raw"].get("attachments", []):
                        st.write(f"- {att.get('filename')} ({att.get('size',0)} byte)")
        b1, b2 = st.columns(2)
        if b1.button("SCARICA TUTTO"):
            rows = []
            for row in results:
                try:
                    stored = store_email_and_attachments(row["_raw"], manual_company_query=query, mode="all")
                    rows.extend(stored["rows"])
                except Exception as exc:
                    rows.append({"data": today_it(), "mittente": row.get("mittente"), "azienda": "", "categoria": "", "stato": f"errore: {exc}", "confidenza": "", "oggetto_file": row.get("oggetto")})
            report = make_download_report(rows)
            st.success(f"Scarico completato. Report: {report}")
            with open(report, "rb") as f:
                st.download_button("Scarica report PDF", f, file_name=Path(report).name)
        if b2.button("SCARICA SELEZIONATI"):
            rows = []
            if not selected_keys:
                st.warning("Nessuna email selezionata.")
            else:
                selected = [r for r in results if r["key"] in selected_keys]
                for row in selected:
                    try:
                        stored = store_email_and_attachments(row["_raw"], manual_company_query=query, mode="selected")
                        rows.extend(stored["rows"])
                    except Exception as exc:
                        rows.append({"data": today_it(), "mittente": row.get("mittente"), "azienda": "", "categoria": "", "stato": f"errore: {exc}", "confidenza": "", "oggetto_file": row.get("oggetto")})
                report = make_download_report(rows)
                st.success(f"Scarico selezionati completato. Report: {report}")
                with open(report, "rb") as f:
                    st.download_button("Scarica report PDF", f, file_name=Path(report).name)
    else:
        st.info("Premi VEDI TUTTO per cercare email e allegati riferiti all'azienda.")


def mail_download_page() -> None:
    header("Scarico email", "Scarico operativo da una o più caselle con archiviazione automatica e PDF riepilogativo.")
    accounts = get_accounts(active_only=True)
    if not accounts:
        st.warning("Configura prima almeno un account mail attivo.")
        return
    acc_map = {f"{a.id} - {a.nome}": a for a in accounts}
    selected = st.multiselect("Account", list(acc_map.keys()), default=list(acc_map.keys())[:1])
    query = st.text_input("Filtro opzionale testo/azienda", placeholder="BelGarden / fattura / bilancio / ...")
    col1, col2, col3 = st.columns(3)
    since = col1.date_input("Dal", value=dt.date.today() - dt.timedelta(days=30), key="dl_since")
    until = col2.date_input("Al", value=dt.date.today(), key="dl_until")
    limit = col3.number_input("Limite per account", min_value=1, max_value=500, value=30, step=10, key="dl_limit")
    if st.button("Scarica e archivia email", type="primary"):
        report_rows = []
        for label in selected:
            acc = acc_map[label]
            try:
                msgs = fetch_imap_messages(acc, query, since, until, int(limit))
                for m in msgs:
                    stored = store_email_and_attachments(m, manual_company_query=query)
                    report_rows.extend(stored["rows"])
            except Exception as exc:
                st.error(f"Errore {acc.nome}: {exc}")
                report_rows.append({"data": today_it(), "mittente": acc.username, "azienda": "", "categoria": "EMAIL", "stato": f"errore: {exc}", "confidenza": "", "oggetto_file": query})
        report = make_download_report(report_rows)
        st.success(f"Operazione completata. Righe report: {len(report_rows)}")
        with open(report, "rb") as f:
            st.download_button("Scarica report PDF", f, file_name=Path(report).name)


def import_documents_page() -> None:
    header("Importa documenti/cartella", "Importazione locale o upload multiplo con riconoscimento cliente, categoria, hash anti-duplicati e cartella DA_VERIFICARE.")
    tabs = st.tabs(["Upload file", "Cartella locale ricorsiva"])
    with tabs[0]:
        manual = st.text_input("Azienda/alias guida per upload", key="upload_manual")
        files = st.file_uploader("Carica PDF, immagini, TXT, CSV, XLSX, DOCX", accept_multiple_files=True)
        if st.button("Archivia upload", type="primary"):
            if not files:
                st.warning("Carica almeno un file.")
            else:
                rows = []
                for f in files:
                    try:
                        rows.append(import_uploaded_file(f, manual))
                    except Exception as exc:
                        rows.append({"file": getattr(f, "name", ""), "azienda": "", "categoria": "", "stato": f"errore: {exc}", "confidenza": "", "path": "", "reason": ""})
                st.dataframe(rows, use_container_width=True, hide_index=True)
                rep_rows = [{"data": today_it(), "mittente": "UPLOAD", "azienda": r.get("azienda"), "categoria": r.get("categoria"), "stato": r.get("stato"), "confidenza": r.get("confidenza"), "oggetto_file": r.get("file")} for r in rows]
                report = make_download_report(rep_rows, "REPORT IMPORT DOCUMENTI")
                with open(report, "rb") as fh:
                    st.download_button("Scarica report PDF", fh, file_name=Path(report).name)
    with tabs[1]:
        st.caption("Questa funzione opera quando Streamlit gira sul tuo PC o server e può leggere il percorso indicato.")
        folder = st.text_input("Percorso cartella locale", placeholder=r"C:\Users\Danilo\Desktop\Documenti oppure /Users/.../Documenti")
        recursive = st.checkbox("Includi sottocartelle", value=True)
        manual2 = st.text_input("Azienda/alias guida per cartella", key="folder_manual")
        if st.button("Scansiona e archivia cartella", type="primary"):
            root = Path(folder).expanduser()
            if not root.exists() or not root.is_dir():
                st.error("Cartella non trovata o non leggibile.")
            else:
                files = scan_local_folder(root, recursive)
                st.info(f"File trovati: {len(files)}")
                rows = []
                progress = st.progress(0)
                for i, p in enumerate(files, start=1):
                    try:
                        rows.append(import_local_file(p, manual2))
                    except Exception as exc:
                        rows.append({"file": str(p), "azienda": "", "categoria": "", "stato": f"errore: {exc}", "confidenza": "", "path": "", "reason": ""})
                    progress.progress(i / max(1, len(files)))
                st.dataframe(rows, use_container_width=True, hide_index=True)
                rep_rows = [{"data": today_it(), "mittente": "IMPORT_LOCALE", "azienda": r.get("azienda"), "categoria": r.get("categoria"), "stato": r.get("stato"), "confidenza": r.get("confidenza"), "oggetto_file": r.get("file")} for r in rows]
                report = make_download_report(rep_rows, "REPORT IMPORT CARTELLA")
                with open(report, "rb") as fh:
                    st.download_button("Scarica report PDF", fh, file_name=Path(report).name)


def verify_page() -> None:
    header("Da verificare", "Coda manuale: documenti non riconosciuti o con bassa confidenza. Correggi l'azienda e il sistema impara tramite alias.")
    df = db_df("SELECT id, source_name, company_name, category, status, saved_path, created_at FROM document_index WHERE status LIKE '%verificare%' OR company_name='DA_VERIFICARE' ORDER BY id DESC")
    if pd is not None and hasattr(df, "empty") and not df.empty:
        st.dataframe(df, use_container_width=True, hide_index=True)
    elif isinstance(df, list) and df:
        st.write(df)
    else:
        st.success("Nessun documento da verificare.")
        return
    st.subheader("Correzione manuale")
    doc_id = st.number_input("ID documento", min_value=1, step=1)
    clients = get_clients()
    names = [c["ragione_sociale"] for c in clients]
    selected_company = st.selectbox("Azienda corretta", names if names else [""], index=0)
    new_alias = st.text_input("Alias da aggiungere perché il sistema impari", placeholder="Esempio: BelGarden / BGE / email mittente")
    if st.button("Correggi e sposta documento", type="primary"):
        if not selected_company:
            st.error("Inserisci/seleziona un cliente.")
            return
        with connect_db() as conn:
            row = conn.execute("SELECT * FROM document_index WHERE id=?", (int(doc_id),)).fetchone()
            client = conn.execute("SELECT * FROM clienti WHERE ragione_sociale=?", (selected_company,)).fetchone()
        if not row:
            st.error("Documento non trovato.")
            return
        src = Path(row["saved_path"])
        cat = detect_category(row["source_name"], row["extracted_text"] or "")
        target_dir = build_archive_path("CORREZIONE_MANUALE", selected_company, cat)
        target = target_dir / src.name
        i = 2
        while target.exists():
            target = target_dir / f"{src.stem}_{i}{src.suffix}"
            i += 1
        try:
            if src.exists():
                shutil.move(str(src), str(target))
            with connect_db() as conn:
                conn.execute("UPDATE document_index SET company_name=?, category=?, saved_path=?, status=? WHERE id=?", (selected_company, cat, str(target), "corretto", int(doc_id)))
                if client and new_alias:
                    conn.execute("INSERT OR IGNORE INTO aliases(cliente_id, alias, alias_norm, created_at) VALUES(?,?,?,?)", (client["id"], new_alias, normalize_text(new_alias), now_iso()))
                conn.commit()
            st.success("Documento corretto e spostato. Alias appreso.")
        except Exception as exc:
            st.error(str(exc))


def archive_report_page() -> None:
    header("Archivio e report", "Consulta email, allegati, documenti, percorsi fisici e genera report PDF.")
    tab1, tab2, tab3 = st.tabs(["Email", "Documenti", "Report PDF"])
    with tab1:
        df = db_df("SELECT id, email_date, sender, subject, company_name, confidence, status, pdf_path FROM emails ORDER BY id DESC LIMIT 500")
        if pd is not None and hasattr(df, "empty") and not df.empty:
            st.dataframe(df, use_container_width=True, hide_index=True)
        else:
            st.info("Nessuna email archiviata.")
    with tab2:
        q = st.text_input("Cerca in archivio", placeholder="azienda, categoria, file...")
        sql = "SELECT id, source_type, source_name, company_name, category, status, saved_path, created_at FROM document_index"
        params: Tuple[Any, ...] = ()
        if q:
            sql += " WHERE source_name LIKE ? OR company_name LIKE ? OR category LIKE ? OR saved_path LIKE ?"
            like = f"%{q}%"
            params = (like, like, like, like)
        sql += " ORDER BY id DESC LIMIT 1000"
        df2 = db_df(sql, params)
        if pd is not None and hasattr(df2, "empty") and not df2.empty:
            st.dataframe(df2, use_container_width=True, hide_index=True)
        else:
            st.info("Nessun documento indicizzato.")
    with tab3:
        if st.button("Genera report generale archivio", type="primary"):
            with connect_db() as conn:
                rows = conn.execute("SELECT company_name, category, status, source_name, created_at FROM document_index ORDER BY id DESC LIMIT 300").fetchall()
            report_rows = [{"data": r["created_at"], "mittente": "ARCHIVIO", "azienda": r["company_name"], "categoria": r["category"], "stato": r["status"], "confidenza": "", "oggetto_file": r["source_name"]} for r in rows]
            report = make_download_report(report_rows, "REPORT GENERALE ARCHIVIO WEB APP 03_07")
            with open(report, "rb") as f:
                st.download_button("Scarica report PDF", f, file_name=Path(report).name)


def openai_page() -> None:
    header("OpenAI / API", "Test configurazione IA senza salvare mai la chiave nel file Python.")
    ok, msg = openai_available()
    if ok:
        st.success(msg)
    else:
        st.warning(msg)
    st.markdown(
        """
        **Metodo corretto per la chiave API**

        1. File `.env` nella stessa cartella:
           `OPENAI_API_KEY=sk-...`
        2. Variabile ambiente Windows/Mac/Linux: `OPENAI_API_KEY`
        3. Streamlit Cloud: `Secrets` → `OPENAI_API_KEY="sk-..."`

        La web app funziona anche senza OpenAI usando regole locali: alias, P.IVA, codice fiscale, PEC, oggetto, corpo mail e testo allegati.
        """
    )
    sample = st.text_area("Test classificazione locale", value="Oggetto: documentazione BelGarden - allegato bilancio.pdf")
    if st.button("TEST OPENAI / REGOLE LOCALI", type="primary"):
        local = recognize_company(subject=sample, manual_query=sample)
        cat = detect_category(sample, sample)
        st.write("**Risultato locale:**")
        st.json(dataclasses.asdict(local) | {"categoria": cat})
        if ok:
            try:
                client = OpenAI(api_key=get_openai_api_key())
                resp = client.responses.create(
                    model="gpt-4.1-mini",
                    input=(
                        "Rispondi in JSON con campi azienda, categoria, confidenza, motivazione. "
                        "Analizza questo testo documentale/email: " + sample[:2000]
                    ),
                    temperature=0,
                )
                st.write("**Risultato OpenAI:**")
                st.code(resp.output_text)
            except Exception as exc:
                st.error(f"OpenAI non ha risposto correttamente: {exc}")


def guide_page() -> None:
    header("Guida rapida", "Uso essenziale della web app unica.")
    st.markdown(
        f"""
        ## Avvio

        ```bash
        pip install streamlit pandas python-dotenv reportlab pypdf pillow pytesseract openai
        streamlit run WEB_APP_03_07.py
        ```

        ## Flusso corretto

        1. Vai in **Clienti e alias** e carica clienti, P.IVA, PEC, amministratore e alias.
        2. Vai in **Account mail** e configura gli account IMAP.
        3. Vai in **CERCA AZIENDA**.
        4. Scrivi il nome azienda, ad esempio `BelGarden`.
        5. Premi **VEDI TUTTO** per vedere email e allegati.
        6. Premi **SCARICA TUTTO** o seleziona una o più email e premi **SCARICA SELEZIONATI**.
        7. Il programma salva in:

        ```text
        financeplus_data/
        └── ARCHIVIO_GENERALE/
            └── MITTENTE/
                └── AZIENDA/
                    ├── MAIL/
                    ├── VISURE/
                    ├── BILANCI/
                    ├── CENTRALE_RISCHI/
                    ├── CONTRATTI/
                    ├── FATTURE/
                    └── ALTRO_DA_VERIFICARE/
        ```

        ## Regola di riconoscimento azienda

        La priorità è:

        1. Oggetto email.
        2. Corpo email.
        3. Testo dell'allegato.
        4. Partita IVA / codice fiscale / PEC.
        5. Amministratore.
        6. Nome allegato.
        7. Mittente.
        8. Alias salvati nel database.
        9. OpenAI, se configurato.

        ## Nome file

        Formato documento:

        ```text
        NOME_DOCUMENTO_GG-MM-AAAA.pdf
        ```

        Esempio:

        ```text
        bilancio_06-05-2026.pdf
        ```

        ## Duplicati

        Il controllo non usa solo il nome file: usa hash **SHA256** del contenuto.
        """
    )


def require_access_password() -> bool:
    """Gate the app behind a password when ACCESS_PASSWORD is set in st.secrets.

    No-op (returns True immediately) when no secret is configured, so local
    Windows use stays password-free while a public Streamlit Cloud
    deployment can be locked down by setting ACCESS_PASSWORD in Settings > Secrets.
    """
    try:
        expected = st.secrets.get("ACCESS_PASSWORD", "")
    except Exception:
        expected = ""
    if not expected:
        return True
    if st.session_state.get("_access_ok"):
        return True
    st.title("🔒 Accesso protetto")
    pwd = st.text_input("Password di accesso", type="password")
    if st.button("Entra"):
        if pwd == expected:
            st.session_state["_access_ok"] = True
            st.rerun()
        else:
            st.error("Password errata.")
    return False


def main() -> None:
    st.set_page_config(page_title=PROJECT_NAME, page_icon="📁", layout="wide")
    if not require_access_password():
        return
    ensure_dirs()
    init_db()
    inject_css()
    menu = sidebar_nav()
    try:
        if menu == "Dashboard":
            dashboard_page()
        elif menu == "CERCA AZIENDA":
            search_company_page()
        elif menu == "Scarico email":
            mail_download_page()
        elif menu == "Importa documenti/cartella":
            import_documents_page()
        elif menu == "Clienti e alias":
            clients_page()
        elif menu == "Da verificare":
            verify_page()
        elif menu == "Archivio e report":
            archive_report_page()
        elif menu == "Account mail":
            accounts_page()
        elif menu == "OpenAI / API":
            openai_page()
        elif menu == "Guida rapida":
            guide_page()
    except Exception as exc:
        st.error("Errore applicazione")
        st.exception(exc)
        log_event("ERROR", "app", str(exc), {"traceback": traceback.format_exc()})


if __name__ == "__main__":
    main()
