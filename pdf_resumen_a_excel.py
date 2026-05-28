#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
RESUMEN TC A EXCEL
------------------
Convierte resúmenes de tarjeta/cuenta (PDF) de distintos bancos a un Excel:
- 1 solapa por banco (nombre del banco)
- 1 solapa Consolidado (todos juntos)

Diseñado para:
- Galicia (Visa Business)
- Macro
- Santa Fe (Grupo Petersen)
- Santander

Notas:
- Funciona mejor con PDFs "texto" (no escaneados).
- Si algún banco cambia el layout, ajustá los regex del parser de ese banco.

Uso:
  python pdf_resumen_a_excel.py --out salida.xlsx Galicia.pdf Macro.pdf "Santa Fe.pdf" Santander.pdf
"""

from __future__ import annotations

import argparse
import datetime as _dt
import calendar
import os
import re
from typing import Dict, List, Optional, Tuple

import pandas as pd
import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ----------------------------
# Helpers generales
# ----------------------------

MONTHS = {
    "ene": 1, "enero": 1,
    "feb": 2, "febrero": 2,
    "mar": 3, "marzo": 3,
    "abr": 4, "abril": 4,
    "may": 5, "mayo": 5,
    "jun": 6, "junio": 6,
    "jul": 7, "julio": 7,
    "ago": 8, "agosto": 8,
    "sep": 9, "set": 9, "sept": 9, "septiembre": 9, "setiembre": 9, "setiem": 9,
    "oct": 10, "octubre": 10,
    "nov": 11, "noviembre": 11, "noviem": 11,
    "dic": 12, "diciembre": 12,
}

CURRENCY_CODES = ["USD", "EUR", "UYU", "CNY", "GBP", "BRL"]

def parse_amount(s: Optional[str]) -> Optional[float]:
    if s is None:
        return None
    s = str(s).strip()
    if not s:
        return None
    neg = False
    if s.endswith("-"):
        neg = True
        s = s[:-1]
    s = s.replace(".", "").replace(",", ".")
    try:
        v = float(s)
        return -v if neg else v
    except Exception:
        return None



def parse_amount_macro(s: Optional[str]) -> Optional[float]:
    """Parseo tolerante a OCR/ruido (Macro escaneado)."""
    if s is None:
        return None
    s = str(s).strip()
    if not s:
        return None

    # Normalizaciones típicas OCR
    trans = str.maketrans({
        "ø": "0", "Ø": "0", "O": "0", "o": "0",
        "I": "1", "l": "1", "|": "1",
        "S": "5", "s": "5",
        "B": "8",
        "A": "0", "a": "0",
        "E": "0", "e": "0",
    })
    s = s.translate(trans)

    neg = False
    if s.endswith("-"):
        neg = True
        s = s[:-1]

    # conservar números y separadores
    s = re.sub(r"[^0-9\.,]", "", s)
    if not s:
        return None

    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(".", "").replace(",", ".")
    else:
        # sin coma ni punto -> probablemente NO es monto
        return None

    try:
        v = float(s)
        return -v if neg else v
    except Exception:
        return None

def _macro_fix_month_spelling(ln: str) -> str:
    # Une meses partidos por OCR: "E nero" -> "Enero"
    ln = re.sub(r"\b([Ee])\s+nero\b", r"\1nero", ln)
    ln = re.sub(r"\b([Ff])\s+ebrero\b", r"\1ebrero", ln)
    ln = re.sub(r"\b([Mm])\s+arzo\b", r"\1arzo", ln)
    ln = re.sub(r"\b([Aa])\s+bril\b", r"\1bril", ln)
    ln = re.sub(r"\b([Mm])\s+ayo\b", r"\1ayo", ln)
    ln = re.sub(r"\b([Jj])\s+unio\b", r"\1unio", ln)
    ln = re.sub(r"\b([Jj])\s+ulio\b", r"\1ulio", ln)
    ln = re.sub(r"\b([Aa])\s+gosto\b", r"\1gosto", ln)
    ln = re.sub(r"\b([Oo])\s+ctubre\b", r"\1ctubre", ln)
    ln = re.sub(r"\b([Nn])\s+oviembre\b", r"\1oviembre", ln)
    ln = re.sub(r"\b([Dd])\s+iciembre\b", r"\1iciembre", ln)
    return ln

def parse_tot_tarjeta_line_macro(line: str) -> Optional[Dict[str, object]]:
    """Total por tarjeta en Macro (suele traer 1 monto ARS; a veces 2)."""
    ln = " ".join((line or "").replace("»"," ").replace("«"," ").split())
    m = re.match(r"^TARJETA\s+(?P<tarjeta>\d{4})\s+Total\s+Consumos\s+de\s+(?P<tail>.+)$", ln, flags=re.I)
    if not m:
        return None

    tarjeta = m.group("tarjeta")
    tail = m.group("tail").strip()
    toks = tail.split()

    # buscar tokens de monto (1 o 2) desde el final
    amt_vals: List[float] = []
    amt_idxs: List[int] = []
    for i in range(len(toks)-1, -1, -1):
        tok = toks[i].strip("*+")
        v = parse_amount(tok) or parse_amount_macro(tok)
        if v is not None:
            amt_vals.append(v)
            amt_idxs.append(i)
            if len(amt_vals) == 2:
                break

    if not amt_vals:
        return {"tarjeta": tarjeta, "titular": tail, "total_pesos": None, "total_usd": None}

    # Si hay 2 montos contiguos al final, asumimos pesos+usd (como Santander). Si hay 1, solo pesos.
    amt_vals = list(reversed(amt_vals))
    amt_idxs = list(reversed(amt_idxs))
    if len(amt_vals) == 2 and (amt_idxs[1] == amt_idxs[0] + 1):
        total_pesos, total_usd = amt_vals[0], amt_vals[1]
        titular = " ".join(toks[:amt_idxs[0]]).strip()
    else:
        total_pesos, total_usd = amt_vals[-1], None
        titular = " ".join(toks[:amt_idxs[-1]]).strip()

    return {"tarjeta": tarjeta, "titular": titular, "total_pesos": total_pesos, "total_usd": total_usd}

def is_noise_line_macro(line: str) -> bool:
    if is_noise_line(line):
        return True
    u = (line or "").upper()
    noise = [
        "INGRESE A MIS TARJETAS", "REPORTES DE GESTION", "CARTERA COMERCIAL",
        "RENOVACION ANUAL", "REPOSICION DE TARJETA", "CENTRO DE ATENCION",
        "TASA NOMINAL ANUAL", "CFTNA", "SEGUROS", "POLIZA", "SANCOR", "SAN CRISTOBAL",
        "BANCA INTERNET", "TIPO DE CAMBIO", "COBERTURAS", "MONOTRIBUT", "LEY",
    ]
    if any(k in u for k in noise):
        return True
    # Muy largas y sin estructura de movimiento
    if len(line) > 240 and "TARJETA" not in u:
        return True
    return False

def _macro_is_amount_token(tok: str) -> bool:
    if not tok:
        return False
    return bool(re.search(r"[\.,]|[aAeEøØ]", tok))

def normalize_month(token: str) -> Optional[int]:
    t = token.strip().lower()
    t = re.sub(r"[^a-záéíóúñ\.]", "", t)
    t = t.replace("á","a").replace("é","e").replace("í","i").replace("ó","o").replace("ú","u").replace("ñ","n")
    if t.endswith("."):
        t = t[:-1]
    if t in MONTHS:
        return MONTHS[t]
    if len(t) >= 3 and t[:3] in MONTHS:
        return MONTHS[t[:3]]
    return None


def _safe_date(year: int, month: int, day: int, *, try_rollover: bool = True) -> Optional[_dt.date]:
    """Crea una fecha tolerante a OCR/ruido (evita ValueError)."""
    try:
        return _dt.date(year, month, day)
    except Exception:
        try:
            last_day = calendar.monthrange(year, month)[1]
        except Exception:
            return None

        if try_rollover and day > last_day:
            # a veces el día pertenece al mes siguiente (OCR corta el mes)
            month2 = month + 1
            year2 = year
            if month2 == 13:
                month2 = 1
                year2 += 1
            try:
                last2 = calendar.monthrange(year2, month2)[1]
                if 1 <= day <= last2:
                    return _dt.date(year2, month2, day)
            except Exception:
                pass

        day2 = max(1, min(int(day), int(last_day)))
        try:
            return _dt.date(year, month, day2)
        except Exception:
            return None

def _parse_year(yy: str) -> Optional[int]:
    yy = (yy or "").strip()
    if not yy:
        return None
    digits = re.sub(r"\D", "", yy)
    if not digits:
        return None
    if len(digits) == 2:
        return 2000 + int(digits)
    if len(digits) == 4:
        return int(digits)
    # fallback: últimos 2 dígitos
    return 2000 + int(digits[-2:])

def make_date_from_ymd(yy: str, mes: str, dd: str) -> Optional[_dt.date]:
    m = normalize_month(mes)
    if m is None:
        return None
    year = _parse_year(yy)
    if year is None:
        return None
    d = re.sub(r"\D", "", str(dd))
    if not d:
        return None
    return _safe_date(year, m, int(d))

def make_date_from_dmy(dd: str, mes: str, yy: str) -> Optional[_dt.date]:
    m = normalize_month(mes)
    if m is None:
        return None
    year = _parse_year(yy)
    if year is None:
        return None
    d = re.sub(r"\D", "", str(dd))
    if not d:
        return None
    return _safe_date(year, m, int(d))

def _pymupdf_text(path: str) -> str:
    """Extrae texto con PyMuPDF (útil cuando pdfplumber falla)."""
    try:
        import fitz  # PyMuPDF
    except Exception:
        return ""
    try:
        doc = fitz.open(path)
    except Exception:
        return ""
    out: List[str] = []
    for i in range(len(doc)):
        try:
            out.append(doc.load_page(i).get_text("text") or "")
        except Exception:
            continue
    return "\n".join(out)

def _ocr_pdf_to_text(path: str, dpi: int = 220, lang: str = "spa+eng") -> str:
    """OCR fallback para PDFs escaneados o con streams dañados."""
    try:
        import fitz  # PyMuPDF
        from PIL import Image
        import pytesseract
    except Exception:
        return ""

    out: List[str] = []
    try:
        doc = fitz.open(path)
    except Exception:
        return ""

    timeout_s = int(os.environ.get("TESSERACT_TIMEOUT", "25"))
    for i in range(len(doc)):
        try:
            page = doc.load_page(i)
            pix = page.get_pixmap(dpi=dpi)
            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            txt = pytesseract.image_to_string(img, lang=lang, config="--psm 6", timeout=timeout_s)
            out.append(txt)
        except Exception:
            continue
    return "\n".join(out)

def read_pdf_text(path: str, filename: Optional[str] = None) -> str:
    """Extrae texto desde PDF. Si sale vacío, intenta PyMuPDF y luego OCR."""
    parts: List[str] = []
    try:
        with pdfplumber.open(path) as pdf:
            for p in pdf.pages:
                parts.append(p.extract_text() or "")
    except Exception:
        parts = []

    text = "\n".join(parts)
    compact = re.sub(r"\s+", "", text)

    if len(compact) < 50:
        # 2) fallback: PyMuPDF text layer
        t2 = _pymupdf_text(path)
        if len(re.sub(r"\s+", "", t2)) >= 50:
            return t2

        # 3) fallback: OCR (si está disponible)
        lang = os.environ.get("TESSERACT_LANG", "spa+eng")
        dpi = int(os.environ.get("OCR_DPI", "220"))
        ocr_text = _ocr_pdf_to_text(path, dpi=dpi, lang=lang)
        if len(re.sub(r"\s+", "", ocr_text)) >= 50:
            return ocr_text

    return text

def detect_bank(text: str, filename: Optional[str] = None) -> str:
    t = (text or "").lower()
    fn = (filename or "").lower()

    # Hint por nombre de archivo (muy confiable para PDFs escaneados)
    if "macro" in fn:
        return "Macro"
    if "galicia" in fn:
        return "Galicia"
    if "santander" in fn:
        return "Santander"
    if "santa fe" in fn or "santafe" in fn or "sta fe" in fn:
        return "Santa Fe"

    if "santander" in t:
        return "Santander"
    if "prov sta fe" in t or "casa rosario" in t or "suc : 000" in t or "suc: 000" in t:
        return "Santa Fe"
    if "galicia" in t or "visa business" in t or "galicia office" in t:
        return "Galicia"

    # Macro
    if "grupo: macro" in t or re.search(r"\bmacro\b", t) is not None:
        return "Macro"
    if "tarjeta" in t and "total consumos" in t:
        return "Macro"

    return "Desconocido"

def extract_metadata_common(text: str, bank: str) -> Dict[str, str]:
    meta: Dict[str, str] = {"Banco": bank}
    t = text.replace("\n", " ")
    m = re.search(r"Fecha de Cierre\s+(\d{2}-[A-Za-z]{3}-\d{2})", t, flags=re.I)
    if m:
        meta["Cierre"] = m.group(1)
    m = re.search(r"Fecha de Vencimiento\s+(\d{2}-[A-Za-z]{3}-\d{2})", t, flags=re.I)
    if m:
        meta["Vencimiento"] = m.group(1)
    m = re.search(r"Cierre\s+(\d{1,2}\s+[A-Za-z]{3,}\.?\s+\d{2})", t, flags=re.I)
    if m and "Cierre" not in meta:
        meta["Cierre"] = m.group(1)
    m = re.search(r"Vencimiento\s+(\d{1,2}\s+[A-Za-z]{3,}\.?\s+\d{2})", t, flags=re.I)
    if m and "Vencimiento" not in meta:
        meta["Vencimiento"] = m.group(1)
    m = re.search(r"Cuenta:\s*([0-9/]+)", t)
    if m:
        meta["Cuenta"] = m.group(1)
    m = re.search(r"N°\s*Cuenta\s+([0-9]+)", t, flags=re.I)
    if m and "Cuenta" not in meta:
        meta["Cuenta"] = m.group(1)
    return meta

# ----------------------------
# Parsing: Galicia
# ----------------------------

def extract_galicia_totals(text: str) -> Optional[Dict[str, object]]:
    for ln in [l.strip() for l in text.splitlines() if l.strip()]:
        m = re.match(r"^TARJETA\s+(\d{4})\s+Total\s+Consumos\s+de\s+(.+?)\s+([\d\.,]+)\s+([\d\.,]+)$",
                     ln, flags=re.I)
        if m:
            return {
                "tarjeta": m.group(1),
                "titular": m.group(2).strip(),
                "total_pesos": parse_amount(m.group(3)),
                "total_usd": parse_amount(m.group(4)),
            }
    return None

def parse_galicia(text: str) -> pd.DataFrame:
    rows: List[Dict[str, object]] = []
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    for ln in lines:
        if not re.match(r"^\d{2}-\d{2}-\d{2}\b", ln):
            continue
        fecha_str = ln.split()[0]
        rest = ln[len(fecha_str):].strip()
        dd, mm, yy = fecha_str.split("-")
        fecha = _dt.date(2000 + int(yy), int(mm), int(dd))

        # pagos
        m_pay = re.match(r"^(SU PAGO EN PESOS)\s+([-\d\.,]+)$", rest, flags=re.I)
        if m_pay:
            rows.append({
                "Fecha": fecha, "Descripcion": m_pay.group(1).upper(),
                "Comprobante": None, "Referencia": None, "Cuota": None,
                "Importe_ARS": parse_amount(m_pay.group(2)),
                "Moneda_ext": None, "Importe_ext": None, "Importe_USD": None,
                "Tarjeta": None, "Titular": None, "Tipo": "PAGO"
            })
            continue
        m_payusd = re.match(r"^(SU PAGO EN USD)\s+([-\d\.,]+)$", rest, flags=re.I)
        if m_payusd:
            amt = parse_amount(m_payusd.group(2))
            rows.append({
                "Fecha": fecha, "Descripcion": m_payusd.group(1).upper(),
                "Comprobante": None, "Referencia": None, "Cuota": None,
                "Importe_ARS": None,
                "Moneda_ext": "USD", "Importe_ext": amt, "Importe_USD": amt,
                "Tarjeta": None, "Titular": None, "Tipo": "PAGO"
            })
            continue

        # cargos con $
        if re.search(r"\$\s*[\d\.,]+$", rest):
            amt = parse_amount(re.search(r"([\d\.,]+)$", rest).group(1))
            desc = re.sub(r"\$\s*[\d\.,]+$", "", rest).strip()
            rows.append({
                "Fecha": fecha, "Descripcion": desc,
                "Comprobante": None, "Referencia": None, "Cuota": None,
                "Importe_ARS": amt,
                "Moneda_ext": None, "Importe_ext": None, "Importe_USD": None,
                "Tarjeta": None, "Titular": None, "Tipo": "CARGO"
            })
            continue

        # consumo en moneda extranjera (permite USD pegado a token previo)
        m_fx = re.search(r"(USD|EUR|UYU|CNY|GBP|BRL)\s+([\d\.,]+)\s+(\d{3,})\s+([\d\.,]+)$", rest, flags=re.I)
        if m_fx:
            moneda = m_fx.group(1).upper()
            imp_ext = parse_amount(m_fx.group(2))
            comp = m_fx.group(3)
            usd = parse_amount(m_fx.group(4))
            desc = rest[:m_fx.start()].strip()
            rows.append({
                "Fecha": fecha, "Descripcion": desc,
                "Comprobante": comp, "Referencia": None, "Cuota": None,
                "Importe_ARS": None,
                "Moneda_ext": moneda, "Importe_ext": imp_ext, "Importe_USD": usd,
                "Tarjeta": None, "Titular": None, "Tipo": "CONSUMO"
            })
            continue

        # consumo en pesos
        m_loc = re.match(r"^(?P<desc>.+?)\s+(?P<comprob>\d{3,})\s+(?P<pesos>[\d\.,]+)$", rest)
        if m_loc:
            rows.append({
                "Fecha": fecha, "Descripcion": m_loc.group("desc").strip(),
                "Comprobante": m_loc.group("comprob"), "Referencia": None, "Cuota": None,
                "Importe_ARS": parse_amount(m_loc.group("pesos")),
                "Moneda_ext": None, "Importe_ext": None, "Importe_USD": None,
                "Tarjeta": None, "Titular": None, "Tipo": "CONSUMO"
            })
            continue

    df = pd.DataFrame(rows)
    tot = extract_galicia_totals(text)
    if tot is not None and not df.empty:
        df.loc[df["Tipo"].isin(["CONSUMO", "PAGO"]), "Tarjeta"] = str(tot["tarjeta"])
        df.loc[df["Tipo"].isin(["CONSUMO", "PAGO"]), "Titular"] = str(tot["titular"])
        df = pd.concat([df, pd.DataFrame([{
            "Fecha": None,
            "Descripcion": f"Total Consumos de {tot['titular']}",
            "Comprobante": None, "Referencia": None, "Cuota": None,
            "Importe_ARS": tot["total_pesos"],
            "Moneda_ext": "USD", "Importe_ext": tot["total_usd"], "Importe_USD": tot["total_usd"],
            "Tarjeta": str(tot["tarjeta"]), "Titular": str(tot["titular"]),
            "Tipo": "TOTAL_TARJETA"
        }])], ignore_index=True)
    return df

# ----------------------------
# Parsing: Santander / Santa Fe (YY Mes DD + DD)
# ----------------------------

def parse_tot_tarjeta_line(line: str) -> Optional[Dict[str, object]]:
    m = re.match(r"^(?:Tarjeta|TARJETA)\s+(\d{4})\s+Total\s+Consumos\s+de\s+(.+?)\s+([\d\.,]+)\s+\*\s*([\d\.,]+)\s*\*",
                 line, flags=re.I)
    if m:
        return {"tarjeta": m.group(1), "titular": m.group(2).strip(),
                "total_pesos": parse_amount(m.group(3)), "total_usd": parse_amount(m.group(4))}
    # variante sin asteriscos (poco común en Santander, sí en otros)
    m = re.match(r"^(?:Tarjeta|TARJETA)\s+(\d{4})\s+Total\s+Consumos\s+de\s+(.+?)\s+([\d\.,]+)\s+([\d\.,]+)$",
                 line, flags=re.I)
    if m:
        return {"tarjeta": m.group(1), "titular": m.group(2).strip(),
                "total_pesos": parse_amount(m.group(3)), "total_usd": parse_amount(m.group(4))}
    return None

def is_noise_line(line: str) -> bool:
    u = line.upper()
    keywords = [
        "CIERRE", "VENCIMIENTO", "PROX.CIERRE", "LIMITES", "CUOTAS A VENCER",
        "USTED DISPONE", "INTERESES", "REGIMEN", "CENTRO DE ATENCION", "COSTO FINANCIERO",
        "VISA TRAVEL", "BCRA", "DEBITAREMOS"
    ]
    if any(k in u for k in keywords):
        return True
    if u.startswith("AUTOPISTA") or ("AUTOPISTA" in u and ("BS AS" in u or "ROS" in u or "KM" in u)):
        return True
    if u.startswith("CARLOS BOERO") or u.startswith("AT:") or u.startswith("PROV STA FE") or u.startswith("ROSARIO CENTRO"):
        return True
    return False

def parse_yy_month_dd_context(text: str) -> pd.DataFrame:
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]

    current_yy: Optional[str] = None
    current_mes: Optional[str] = None

    current_record: Optional[str] = None
    current_date: Optional[_dt.date] = None

    records: List[Tuple[object, str]] = []

    tarjeta_buf: Optional[str] = None

    for ln in lines:
        if is_noise_line(ln):
            continue

        # Tarjeta total (puede venir cortado en 2 líneas)
        if tarjeta_buf is not None:
            tarjeta_buf = tarjeta_buf + " " + ln
            if parse_tot_tarjeta_line(tarjeta_buf) is not None:
                if current_record is not None:
                    records.append((current_date, current_record.strip()))
                    current_record = None
                    current_date = None
                records.append(("TARJETA", tarjeta_buf.strip()))
                tarjeta_buf = None
            continue

        if re.match(r"^(Tarjeta|TARJETA)\s+\d{4}\s+Total", ln, flags=re.I):
            if parse_tot_tarjeta_line(ln) is not None:
                if current_record is not None:
                    records.append((current_date, current_record.strip()))
                    current_record = None
                    current_date = None
                records.append(("TARJETA", ln.strip()))
            else:
                tarjeta_buf = ln.strip()
            continue

        # Fecha completa: YY Mes DD
        m_full = re.match(r"^(?P<yy>\d{2})\s+(?P<mes>[A-Za-zÁÉÍÓÚÑáéíóú\.]+)\s+(?P<dd>\d{2})\s+(?P<rest>.+)$", ln)
        if m_full and normalize_month(m_full.group("mes")) is not None:
            if current_record is not None:
                records.append((current_date, current_record.strip()))
            current_yy = m_full.group("yy")
            current_mes = m_full.group("mes")
            current_date = make_date_from_ymd(current_yy, current_mes, m_full.group("dd"))
            current_record = m_full.group("rest").strip()
            continue

        # Fecha corta: DD (mismo YY/Mes que la anterior)
        m_short = re.match(r"^(?P<dd>\d{2})\s+(?P<rest>.+)$", ln)
        if m_short and current_yy is not None and current_mes is not None:
            if current_record is not None:
                records.append((current_date, current_record.strip()))
            current_date = make_date_from_ymd(current_yy, current_mes, m_short.group("dd"))
            current_record = m_short.group("rest").strip()
            continue

        # Continuación (wrapping)
        if current_record is not None:
            current_record += " " + ln

    if current_record is not None:
        records.append((current_date, current_record.strip()))

    parsed: List[Dict[str, object]] = []
    pending: List[Dict[str, object]] = []

    for item in records:
        if item[0] == "TARJETA":
            info = parse_tot_tarjeta_line(item[1])
            if info:
                for r in pending:
                    r["Tarjeta"] = str(info["tarjeta"])
                    r["Titular"] = str(info["titular"])
                parsed.extend(pending)
                pending = []
                parsed.append({
                    "Fecha": None,
                    "Descripcion": f"Total Consumos de {info['titular']}",
                    "Comprobante": None, "Referencia": None, "Cuota": None,
                    "Importe_ARS": info["total_pesos"],
                    "Moneda_ext": "USD", "Importe_ext": info["total_usd"], "Importe_USD": info["total_usd"],
                    "Tarjeta": str(info["tarjeta"]), "Titular": str(info["titular"]),
                    "Tipo": "TOTAL_TARJETA"
                })
            continue

        fecha, rest = item

        # pagos
        if isinstance(rest, str) and rest.upper().startswith("SU PAGO EN PESOS"):
            m_amt = re.search(r"SU PAGO EN PESOS\s+([\d\.,]+)", rest, flags=re.I)
            amt = parse_amount(m_amt.group(1)) if m_amt else None
            if amt is not None:
                amt = -abs(amt)
            parsed.append({
                "Fecha": fecha, "Descripcion": "SU PAGO EN PESOS",
                "Comprobante": None, "Referencia": None, "Cuota": None,
                "Importe_ARS": amt,
                "Moneda_ext": None, "Importe_ext": None, "Importe_USD": None,
                "Tarjeta": None, "Titular": None, "Tipo": "PAGO"
            })
            continue

        cuota = None
        m_cuota = re.search(r"\bC\.(\d{2})/(\d{2})\b", rest)
        if m_cuota:
            cuota = f"{m_cuota.group(1)}/{m_cuota.group(2)}"
            rest = rest.replace(m_cuota.group(0), "").strip()

        # moneda extranjera al final (permite USD pegado a token previo)
        m_fx = re.search(r"(USD|EUR|UYU|CNY|GBP|BRL)\s+([\d\.,]+)\s+([\d\.,]+)$", rest, flags=re.I)
        moneda = None
        imp_ext = None
        usd = None
        pesos = None
        if m_fx:
            moneda = m_fx.group(1).upper()
            imp_ext = parse_amount(m_fx.group(2))
            usd = parse_amount(m_fx.group(3))
            main = rest[:m_fx.start()].strip()
        else:
            m_amt = re.search(r"([\d\.,]+)$", rest)
            if not m_amt:
                continue
            pesos = parse_amount(m_amt.group(1))
            main = rest[:m_amt.start()].strip()

        tokens = main.split()
        comp = None
        indicador = None
        referencia = None

        if tokens and re.fullmatch(r"\d{3,}", tokens[0]):
            comp = tokens[0]
            tokens = tokens[1:]
        if tokens and tokens[0] in ["K", "E", "F", "V", "*"]:
            indicador = tokens[0]
            tokens = tokens[1:]
        if tokens and re.fullmatch(r"\d{10,}", tokens[-1]):
            referencia = tokens[-1]
            tokens = tokens[:-1]

        desc = " ".join(tokens).strip()
        if indicador and indicador != "*":
            desc = f"{indicador} {desc}".strip()

        tipo = "CONSUMO"
        if desc.upper().startswith(("IMPUESTO", "COMI", "DB", "IIBB")):
            tipo = "CARGO"

        row = {
            "Fecha": fecha, "Descripcion": desc,
            "Comprobante": comp, "Referencia": referencia, "Cuota": cuota,
            "Importe_ARS": pesos,
            "Moneda_ext": moneda, "Importe_ext": imp_ext, "Importe_USD": usd,
            "Tarjeta": None, "Titular": None,
            "Tipo": tipo
        }

        # cargos sin comprobante: se agregan directo (no al bloque de tarjeta)
        if tipo == "CARGO" and comp is None:
            parsed.append(row)
        else:
            pending.append(row)

    parsed.extend(pending)
    return pd.DataFrame(parsed)

# ----------------------------
# Parsing: Macro (DD Mes YY)
# ----------------------------



def parse_macro(text: str) -> pd.DataFrame:
    """Parser Macro robusto para formato nuevo/escaneado (OCR)."""
    raw_lines = [ln for ln in (text or "").splitlines() if ln and ln.strip()]

    # Limpieza y normalización de líneas (meses partidos / spacing)
    lines: List[str] = []
    for ln in raw_lines:
        ln = " ".join(ln.strip().replace("\t", " ").split())
        ln = _macro_fix_month_spelling(ln)

        # Si viene mes primero: "Febrero 26 19 ..." -> "19 Febrero 26 ..."
        m_rev = re.match(r"^(?P<mes>[A-Za-zÁÉÍÓÚÑáéíóú\.]+)\s+(?P<yy>\d{2,4})\s+(?P<dd>\d{1,2})\s+(?P<rest>.+)$", ln)
        if m_rev and normalize_month(m_rev.group("mes")) is not None:
            ln = f"{m_rev.group('dd')} {m_rev.group('mes')} {m_rev.group('yy')} {m_rev.group('rest')}"

        # Si está pegado: "27Enero" -> "27 Enero"
        ln = re.sub(r"^(\d{1,2})([A-Za-zÁÉÍÓÚÑáéíóú])", r"\1 \2", ln)

        lines.append(ln)

    # Contexto de tarjeta (Macro abre sección con "TARJETA ... Total Consumos ...")
    current_card: Optional[str] = None
    current_titular: Optional[str] = None
    current_total_info: Optional[Dict[str, object]] = None

    # Filas que aparecen antes del primer header de tarjeta (se asignan a la 1ra tarjeta)
    unassigned_rows: List[int] = []

    # Date context (cuando OCR separa el año/rest en otra línea)
    pending_dd: Optional[str] = None
    pending_mes: Optional[str] = None

    current_date: Optional[_dt.date] = None
    current_record: Optional[str] = None

    rows: List[Dict[str, object]] = []

    # Año plausible (para filtrar falsos "5617")
    stmt_year: Optional[int] = None
    m_stmt = re.search(r"CIERRE\s+\d{1,2}\s+[A-Za-z]{3,}\s+(\d{2,4})", text, flags=re.I)
    if m_stmt:
        stmt_year = _parse_year(m_stmt.group(1))

    def flush_total():
        nonlocal current_total_info
        if current_total_info:
            rows.append({
                "Fecha": None,
                "Descripcion": f"Total Consumos de {current_total_info.get('titular')}",
                "Comprobante": None, "Referencia": None, "Cuota": None,
                "Importe_ARS": current_total_info.get("total_pesos"),
                "Moneda_ext": "USD" if current_total_info.get("total_usd") is not None else None,
                "Importe_ext": current_total_info.get("total_usd"),
                "Importe_USD": current_total_info.get("total_usd"),
                "Tarjeta": str(current_total_info.get("tarjeta")),
                "Titular": str(current_total_info.get("titular")),
                "Tipo": "TOTAL_TARJETA"
            })
            current_total_info = None

    def _append_row(row: Dict[str, object]):
        rows.append(row)
        if row.get("Tarjeta") is None and row.get("Titular") is None and current_card is None and current_titular is None:
            unassigned_rows.append(len(rows) - 1)

    def flush_record():
        nonlocal current_record, current_date
        if not current_record:
            current_record = None
            return

        rest = current_record.strip()

        # Pago
        if rest.upper().startswith("SU PAGO EN PESOS"):
            # a veces Macro no expone el monto en OCR; lo dejamos en None si no aparece
            m_amt = re.search(r"SU PAGO EN PESOS\s+([\w\.,-]+)", rest, flags=re.I)
            amt = None
            if m_amt:
                amt = parse_amount(m_amt.group(1)) or parse_amount_macro(m_amt.group(1))
            if amt is not None:
                amt = -abs(amt)

            _append_row({
                "Fecha": current_date, "Descripcion": "SU PAGO EN PESOS",
                "Comprobante": None, "Referencia": None, "Cuota": None,
                "Importe_ARS": amt,
                "Moneda_ext": None, "Importe_ext": None, "Importe_USD": None,
                "Tarjeta": current_card, "Titular": current_titular,
                "Tipo": "PAGO"
            })
            current_record = None
            return

        toks = rest.split()

        # Buscar monto (del final hacia el inicio)
        amt = None
        amt_idx = None
        for i in range(len(toks) - 1, -1, -1):
            tok = toks[i].strip("*+")
            if not _macro_is_amount_token(tok):
                continue
            v = parse_amount(tok) or parse_amount_macro(tok)
            if v is None:
                continue
            amt = v
            amt_idx = i
            break

        if amt is None or amt_idx is None:
            current_record = None
            return

        main = " ".join(toks[:amt_idx]).strip()

        # cuota
        cuota = None
        m_cuota = re.search(r"\bC\.(\d{2})/(\d{2})\b", main)
        if m_cuota:
            cuota = f"{m_cuota.group(1)}/{m_cuota.group(2)}"
            main = main.replace(m_cuota.group(0), " ").strip()

        tokens = main.split()
        comp = None
        indicador = None
        referencia = None

        if tokens and tokens[0] in ["K", "E", "F", "V", "*"]:
            indicador = tokens[0]
            tokens = tokens[1:]

        if tokens:
            dig = re.sub(r"\D", "", tokens[0])
            # comprobante típico 5-10 dígitos
            if 5 <= len(dig) <= 10:
                comp = dig
                tokens = tokens[1:]

        if tokens:
            dig_last = re.sub(r"\D", "", tokens[-1])
            if len(dig_last) >= 10:
                referencia = dig_last
                tokens = tokens[:-1]

        desc = " ".join(tokens).strip()
        if indicador and indicador != "*":
            desc = f"{indicador} {desc}".strip()

        tipo = "CONSUMO"
        if desc.upper().startswith(("IMPUESTO", "COMI", "DB", "IIBB", "SELLADO", "PUNIT")):
            tipo = "CARGO"

        _append_row({
            "Fecha": current_date, "Descripcion": desc or rest,
            "Comprobante": comp, "Referencia": referencia, "Cuota": cuota,
            "Importe_ARS": amt,
            "Moneda_ext": None, "Importe_ext": None, "Importe_USD": None,
            "Tarjeta": current_card, "Titular": current_titular,
            "Tipo": tipo
        })

        current_record = None

    for ln in lines:
        if is_noise_line_macro(ln):
            continue

        # Header de tarjeta
        if re.match(r"^TARJETA\s+\d{4}\s+Total\s+Consumos", ln, flags=re.I):
            flush_record()
            flush_total()

            info = parse_tot_tarjeta_line_macro(ln)
            if info:
                # Si es la primera tarjeta, asignamos filas previas sin tarjeta (p.ej pago / consumos antes del header)
                if current_card is None and unassigned_rows:
                    for idx in unassigned_rows:
                        rows[idx]["Tarjeta"] = str(info.get("tarjeta"))
                        rows[idx]["Titular"] = str(info.get("titular"))
                    unassigned_rows.clear()

                current_card = str(info.get("tarjeta"))
                current_titular = str(info.get("titular"))
                current_total_info = info
                pending_dd = None
                pending_mes = None
            continue

        # Fecha completa DD Mes YY + resto
        m_full = re.match(r"^(?P<dd>\d{1,2})\s+(?P<mes>[A-Za-zÁÉÍÓÚÑáéíóú\.]+)\s+(?P<yy>\d{2,4})\s+(?P<rest>.+)$", ln)
        if m_full and normalize_month(m_full.group("mes")) is not None:
            year = _parse_year(m_full.group("yy"))
            if year is not None and year > 2100:
                if current_record is not None:
                    current_record += " " + ln
                continue
            if stmt_year and year and abs(year - stmt_year) > 1:
                if current_record is not None:
                    current_record += " " + ln
                continue

            flush_record()
            current_date = make_date_from_dmy(m_full.group("dd"), m_full.group("mes"), m_full.group("yy"))
            current_record = m_full.group("rest").strip()
            pending_dd = None
            pending_mes = None
            continue

        # Fecha parcial DD Mes
        m_dm = re.match(r"^(?P<dd>\d{1,2})\s+(?P<mes>[A-Za-zÁÉÍÓÚÑáéíóú\.]+)$", ln)
        if m_dm and normalize_month(m_dm.group("mes")) is not None:
            flush_record()
            pending_dd = m_dm.group("dd")
            pending_mes = m_dm.group("mes")
            current_date = None
            current_record = None
            continue

        # Continuación: YY + resto (para completar DD Mes)
        m_yr = re.match(r"^(?P<yy>\d{2,4})\s+(?P<rest>.+)$", ln)
        if m_yr and pending_dd and pending_mes:
            year = _parse_year(m_yr.group("yy"))
            if year is None or year > 2100:
                if current_record is not None:
                    current_record += " " + ln
                continue
            current_date = make_date_from_dmy(pending_dd, pending_mes, m_yr.group("yy"))
            current_record = m_yr.group("rest").strip()
            pending_dd = None
            pending_mes = None
            continue

        # Línea solo monto (OCR lo parte)
        if current_record is not None and _macro_is_amount_token(ln):
            v = parse_amount(ln) or parse_amount_macro(ln)
            if v is not None:
                current_record += " " + ln
                continue

        # Wrapping
        if current_record is not None:
            current_record += " " + ln

    flush_record()
    flush_total()

    return pd.DataFrame(rows)

# ----------------------------
# Excel writer
# ----------------------------

THIN = Side(style="thin", color="D9D9D9")
HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(color="FFFFFF", bold=True)
TITLE_FONT = Font(bold=True, size=16)
BOLD = Font(bold=True)
WRAP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="top", wrap_text=True)

def set_col_widths(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

def write_bank_sheet(wb: Workbook, sheet_name: str, df: pd.DataFrame, meta: Dict[str, str]):
    # df viene con columna Banco; se elimina para la solapa específica
    df2 = df.copy()
    if "Banco" in df2.columns:
        df2 = df2.drop(columns=["Banco"])

    ws = wb.create_sheet(sheet_name)

    ws["A1"] = f"Resumen - {sheet_name}"
    ws["A1"].font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=df2.shape[1])
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")

    r = 2
    for k in ["Banco", "Cuenta", "Cierre", "Vencimiento"]:
        if k in meta:
            ws[f"A{r}"] = k
            ws[f"A{r}"].font = BOLD
            ws[f"A{r}"].alignment = LEFT
            ws[f"B{r}"] = meta[k]
            ws[f"B{r}"].alignment = LEFT
            r += 1

    start_row = 7
    headers = ["Fecha", "Descripción", "Comprobante", "Referencia", "Cuota",
               "Importe (ARS)", "Moneda ext.", "Importe ext.", "Importe (USD)",
               "Tarjeta", "Titular", "Tipo"]

    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=start_row, column=c, value=h)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER

    for i, row in enumerate(df2.itertuples(index=False), start=start_row + 1):
        for j, val in enumerate(row, start=1):
            cell = ws.cell(row=i, column=j, value=val)
            if j == 1 and isinstance(val, (_dt.date, _dt.datetime)):
                cell.number_format = "yyyy-mm-dd"
                cell.alignment = CENTER
            elif j in [6, 8, 9] and val is not None:
                cell.number_format = "#,##0.00;[Red]-#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="top")
            elif j == 2:
                cell.alignment = WRAP
            elif j in [7, 10, 12]:
                cell.alignment = CENTER
            else:
                cell.alignment = Alignment(vertical="top")

    last_data_row = start_row + len(df2)
    total_row = last_data_row + 1
    ws.cell(row=total_row, column=2, value="TOTAL").font = BOLD
    for col in [6, 8, 9]:
        col_letter = get_column_letter(col)
        formula = f"=SUM({col_letter}{start_row+1}:{col_letter}{last_data_row})"
        cell = ws.cell(row=total_row, column=col, value=formula)
        cell.font = BOLD
        cell.number_format = "#,##0.00;[Red]-#,##0.00"
        cell.alignment = Alignment(horizontal="right", vertical="center")
        cell.border = Border(top=THIN)

    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    ws.auto_filter.ref = f"A{start_row}:{get_column_letter(df2.shape[1])}{last_data_row}"

    widths = [12, 45, 14, 18, 10, 16, 12, 16, 16, 10, 24, 12]
    set_col_widths(ws, widths)

def write_consolidated_sheet(wb: Workbook, df: pd.DataFrame):
    ws = wb.create_sheet("Consolidado")
    ws["A1"] = "Consolidado (todos los bancos)"
    ws["A1"].font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=df.shape[1])
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")

    start_row = 3
    headers = ["Banco", "Fecha", "Descripción", "Comprobante", "Referencia", "Cuota",
               "Importe (ARS)", "Moneda ext.", "Importe ext.", "Importe (USD)",
               "Tarjeta", "Titular", "Tipo"]
    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=start_row, column=c, value=h)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER

    for i, row in enumerate(df.itertuples(index=False), start=start_row + 1):
        for j, val in enumerate(row, start=1):
            cell = ws.cell(row=i, column=j, value=val)
            if j == 2 and isinstance(val, (_dt.date, _dt.datetime)):
                cell.number_format = "yyyy-mm-dd"
                cell.alignment = CENTER
            elif j in [7, 9, 10] and val is not None:
                cell.number_format = "#,##0.00;[Red]-#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="top")
            elif j == 3:
                cell.alignment = WRAP
            else:
                cell.alignment = Alignment(vertical="top")

    last_data_row = start_row + len(df)
    total_row = last_data_row + 1
    ws.cell(row=total_row, column=3, value="TOTAL").font = BOLD
    for col in [7, 9, 10]:
        col_letter = get_column_letter(col)
        formula = f"=SUM({col_letter}{start_row+1}:{col_letter}{last_data_row})"
        cell = ws.cell(row=total_row, column=col, value=formula)
        cell.font = BOLD
        cell.number_format = "#,##0.00;[Red]-#,##0.00"
        cell.alignment = Alignment(horizontal="right", vertical="center")
        cell.border = Border(top=THIN)

    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    ws.auto_filter.ref = f"A{start_row}:{get_column_letter(df.shape[1])}{last_data_row}"
    widths = [14, 12, 45, 14, 18, 10, 16, 12, 16, 16, 10, 24, 12]
    set_col_widths(ws, widths)

def build_excel(dfs: Dict[str, pd.DataFrame], metas: Dict[str, Dict[str, str]], out_path: str):
    # Normalización de columnas
    cols = ["Banco", "Fecha", "Descripcion", "Comprobante", "Referencia", "Cuota",
            "Importe_ARS", "Moneda_ext", "Importe_ext", "Importe_USD", "Tarjeta", "Titular", "Tipo"]

    normalized = {}
    for bank, df in dfs.items():
        df = df.copy()
        df.insert(0, "Banco", bank)
        for c in cols:
            if c not in df.columns:
                df[c] = None
        df = df[cols]
        normalized[bank] = df

    consolidado = pd.concat(list(normalized.values()), ignore_index=True)

    wb = Workbook()
    wb.remove(wb.active)

    # Consolidado primero
    write_consolidated_sheet(wb, consolidado)

    # Solapas por banco
    for bank in sorted(normalized.keys()):
        write_bank_sheet(wb, bank, normalized[bank], metas.get(bank, {"Banco": bank}))

    wb.save(out_path)

# ----------------------------
# Main
# ----------------------------

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pdfs", nargs="+", help="Rutas a PDFs de resumen (uno o varios bancos).")
    ap.add_argument("--out", default="resumenes_bancos.xlsx", help="Salida .xlsx")
    args = ap.parse_args()

    dfs: Dict[str, pd.DataFrame] = {}
    metas: Dict[str, Dict[str, str]] = {}

    for pdf_path in args.pdfs:
        if not os.path.exists(pdf_path):
            raise FileNotFoundError(pdf_path)
        text = read_pdf_text(pdf_path)
        bank = detect_bank(text, filename=pdf_path)
        meta = extract_metadata_common(text, bank)

        if bank == "Galicia":
            df = parse_galicia(text)
        elif bank == "Macro":
            df = parse_macro(text)
        elif bank in ("Santander", "Santa Fe"):
            df = parse_yy_month_dd_context(text)
        else:
            # fallback: intenta Santander-like por layout
            df = parse_yy_month_dd_context(text)

        # si hay más de un PDF del mismo banco, concatenar
        if bank in dfs:
            dfs[bank] = pd.concat([dfs[bank], df], ignore_index=True)
        else:
            dfs[bank] = df

        metas[bank] = meta

    build_excel(dfs, metas, args.out)
    print(f"OK -> {args.out}")

if __name__ == "__main__":
    main()
