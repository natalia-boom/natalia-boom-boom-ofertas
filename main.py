import os
import re
import json
import base64
import traceback
from contextlib import contextmanager

from dotenv import load_dotenv
load_dotenv()
from typing import Optional, List, Union, Any
from datetime import date, datetime
from io import BytesIO

import pg8000.dbapi as pgdb

import hashlib
import secrets
import time

from fastapi import FastAPI, HTTPException, Request, Response, Query, UploadFile, File
from fastapi.responses import HTMLResponse, FileResponse, Response as FastResponse, JSONResponse, StreamingResponse
from pydantic import BaseModel

# ── Anthropic ────────────────────────────────────────────────────────────────
try:
    import anthropic as _anthropic
    ANTHROPIC_OK = True
except ImportError:
    ANTHROPIC_OK = False

# ── Excel ─────────────────────────────────────────────────────────────────────
try:
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    OPENPYXL_OK = True
except ImportError:
    OPENPYXL_OK = False

# ── WeasyPrint (HTML → PDF, requiere GTK/Pango — funciona en Linux/Railway) ───
try:
    import weasyprint as _weasyprint
    WEASYPRINT_OK = True
except Exception:
    WEASYPRINT_OK = False

# ── xhtml2pdf (HTML → PDF, puro Python — funciona en Windows y Linux) ─────────
try:
    from xhtml2pdf import pisa as _pisa
    XHTML2PDF_OK = True
except ImportError:
    XHTML2PDF_OK = False

# ── PDF (ReportLab — fallback) ────────────────────────────────────────────────
try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import cm
    from reportlab.lib.colors import HexColor, white, black
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT
    from reportlab.platypus import (
        SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
        Image as RLImage, HRFlowable, KeepTogether,
    )
    REPORTLAB_OK = True
except ImportError:
    REPORTLAB_OK = False

# ── DB config ─────────────────────────────────────────────────────────────────
# .strip() defensivo: si al pegar la clave en el entorno quedó un espacio o
# salto de línea invisible, la API la rechazaría; lo quitamos por seguridad.
ANTHROPIC_API_KEY = os.environ.get("ANTHROPIC_API_KEY", "").strip()
# Espacio de trabajo (workspace) de Anthropic. Las API keys "vinculadas a un
# usuario" (identity-linked) EXIGEN enviar este ID en cada solicitud; sin el,
# la API responde 400 y el chat de IA muestra "Connection error".
ANTHROPIC_WORKSPACE_ID = os.environ.get("ANTHROPIC_WORKSPACE_ID", "wrkspc_01GYH8XvAbtR3Y2CrjtBkchQ").strip()


def _anthropic_client():
    """Crea el cliente de Anthropic, agregando el header del workspace si está definido."""
    _kwargs = {"api_key": ANTHROPIC_API_KEY}
    if ANTHROPIC_WORKSPACE_ID:
        _kwargs["default_headers"] = {"anthropic-workspace-id": ANTHROPIC_WORKSPACE_ID}
    return _anthropic.Anthropic(**_kwargs)


DB_HOST     = os.environ.get("DB_HOST",     "localhost")
DB_PORT     = int(os.environ.get("DB_PORT", "5432"))
DB_NAME     = os.environ.get("DB_NAME",     "boom_ofertas")
DB_USER     = os.environ.get("DB_USER",     "postgres")
DB_PASSWORD = os.environ.get("DB_PASSWORD", "")  # NUNCA poner la clave aquí: va en variable de entorno (Railway)

# ── SMTP config ───────────────────────────────────────────────────────────────
SMTP_HOST     = os.environ.get("SMTP_HOST",     "smtp.office365.com")
SMTP_PORT     = int(os.environ.get("SMTP_PORT", "587"))
SMTP_USER     = os.environ.get("SMTP_USER",     "")
SMTP_PASSWORD = os.environ.get("SMTP_PASSWORD", "")
SMTP_FROM     = os.environ.get("SMTP_FROM",     "nvargas@boomlts.com")

NOTIF_TO = [
    "cnavarro@boomlts.com", "ingenieria@boomlts.com", "jsarmiento@boomlts.com",
    "hseboom@boomlts.com",  "rromerro@boomlts.com",   "analistadocumental@boomlts.com",
    "analistatracking@boomlts.com", "proyectos@boomlts.com",
    "ncampomas@boomlts.com",
]
NOTIF_CC = [
    "mjamis@boomlts.com", "operaciones@boomlts.com",
    "bborrego@boomlts.com", "comercial@boomlts.com",
]

print(f"[DB] host={DB_HOST} port={DB_PORT} db={DB_NAME} user={DB_USER}")

# ── BOOM comercial info ───────────────────────────────────────────────────────
COMERCIAL_INFO = {
    # Nombres legales completos (firma de la oferta según el ejecutivo)
    "NATALIA ANDREA VARGAS LEAL":   ("Ejecutiva Comercial",   "nvargas@boomlts.com"),
    "BORIS ANDRES BORREGO JIMENEZ": ("Gerente General",        "bborrego@boomlts.com"),
    "WILLINGTON ORTIZ PLATA":       ("Director Comercial",     "comercial@boomlts.com"),
    # Compatibilidad con nombres cortos anteriores
    "Natalia Vargas":   ("Ejecutiva Comercial",   "nvargas@boomlts.com"),
    "Boris Borrego":    ("Gerente General",        "bborrego@boomlts.com"),
    "Willington Ortiz": ("Director Comercial",    "comercial@boomlts.com"),
}


def _logo_src() -> str:
    try:
        logo_path = os.path.join(os.path.dirname(__file__), "templates", "boom_logo.b64")
        with open(logo_path, "r") as f:
            return f.read().strip()
    except Exception:
        return ""


def _sello_src() -> str:
    """Sello 'Construimos País' (PNG transparente, líneas blancas)."""
    try:
        sello_path = os.path.join(os.path.dirname(__file__), "templates", "sello_pais.b64")
        with open(sello_path, "r") as f:
            return f.read().strip()
    except Exception:
        return ""


def _fmt_cop(v) -> str:
    try:
        return "${:,}".format(int(v)).replace(",", ".")
    except Exception:
        return "$0"


def _fmt_ref(num) -> str:
    n = str(num).zfill(6)
    return f"{n[:2]}-{n[2:]}"


# ── Auth helpers ──────────────────────────────────────────────────────────────
def _hash_pw(password: str) -> str:
    salt = secrets.token_hex(16)
    key = hashlib.pbkdf2_hmac("sha256", password.encode(), salt.encode(), 200_000)
    return f"{salt}:{key.hex()}"


def _verify_pw(password: str, stored: str) -> bool:
    try:
        salt, key_hex = stored.split(":", 1)
        key = hashlib.pbkdf2_hmac("sha256", password.encode(), salt.encode(), 200_000)
        return secrets.compare_digest(key.hex(), key_hex)
    except Exception:
        return False


def _logo_for_pdf(height_cm: float = 1.1, max_width_cm: float = 3.5):
    """Return a reportlab Image for the BOOM logo sized to fit the header cell."""
    if not REPORTLAB_OK:
        return None
    try:
        from reportlab.lib.utils import ImageReader
        logo_path = os.path.join(os.path.dirname(__file__), "templates", "boom_logo.b64")
        with open(logo_path, "r") as f:
            b64_str = f.read().strip()
        if "," in b64_str:
            b64_str = b64_str.split(",", 1)[1]
        img_bytes = base64.b64decode(b64_str)
        iw, ih = ImageReader(BytesIO(img_bytes)).getSize()
        aspect = iw / ih if ih else 1
        target_h = height_cm * cm
        target_w = min(target_h * aspect, max_width_cm * cm)
        target_h = target_w / aspect
        return RLImage(BytesIO(img_bytes), width=target_w, height=target_h)
    except Exception as exc:
        print(f"[PDF] logo error: {exc}")
        return None


def _sello_for_pdf(height_cm: float = 1.5, max_width_cm: float = 2.6):
    """Return a reportlab Image for the 'Construimos País' seal sized for the header."""
    if not REPORTLAB_OK:
        return None
    try:
        from reportlab.lib.utils import ImageReader
        sello_path = os.path.join(os.path.dirname(__file__), "templates", "sello_pais.b64")
        with open(sello_path, "r") as f:
            b64_str = f.read().strip()
        if "," in b64_str:
            b64_str = b64_str.split(",", 1)[1]
        img_bytes = base64.b64decode(b64_str)
        iw, ih = ImageReader(BytesIO(img_bytes)).getSize()
        aspect = iw / ih if ih else 1
        target_h = height_cm * cm
        target_w = min(target_h * aspect, max_width_cm * cm)
        target_h = target_w / aspect
        return RLImage(BytesIO(img_bytes), width=target_w, height=target_h)
    except Exception as exc:
        print(f"[PDF] sello error: {exc}")
        return None


def _parsear_detalle(texto: str) -> list:
    """Parse a pricing block into a list of equipment dicts.

    Expected format (one block per empty line):
        Nombre del equipo
        • Descripción / configuración
        • $XX.XXX.XXX,oo
    """
    items: list = []
    current: dict | None = None

    for raw in texto.strip().split("\n"):
        line = raw.strip()

        if not line:
            if current is not None:
                items.append(current)
                current = None
            continue

        is_bullet = bool(re.match(r"^[•\-\*•–]", line))
        clean = re.sub(r"^[•\-\*•–]\s*", "", line).strip()

        if not is_bullet:
            # New equipment – save previous block first
            if current is not None:
                items.append(current)
            # Try to extract leading quantity:  "5 Contenedor 40HC"  or  "Contenedor x5"
            qty = 1
            name = line
            m_qty = re.match(r"^(\d+)\s+(.+)$", line)
            if m_qty:
                qty = int(m_qty.group(1))
                name = m_qty.group(2)
            else:
                m_qty2 = re.search(r"\s+[xX]\s*(\d+)$", line)
                if m_qty2:
                    qty = int(m_qty2.group(1))
                    name = line[: m_qty2.start()]
            current = {"equipo": name.strip(), "dimensiones": "", "cant": qty,
                       "config": "", "valor_unit": 0}
        else:
            if current is None:
                current = {"equipo": "", "dimensiones": "", "cant": 1,
                           "config": "", "valor_unit": 0}
            price_m = re.search(r"\$\s*([\d.,]+)", clean)
            if price_m:
                p = price_m.group(1)
                p = re.sub(r",?[oO]{2}$", "", p)   # strip trailing ,oo
                p = p.replace(".", "").replace(",", "")
                try:
                    current["valor_unit"] = int(p)
                except Exception:
                    pass
            else:
                current["config"] = (current["config"] + "\n" + clean).strip()

    if current is not None:
        items.append(current)

    return [i for i in items if i.get("equipo") or i.get("config")]


def _auto_notas(equipos: list, texto_cliente: str = "",
                origen: str = "", destino: str = "") -> str:
    """Apply BOOM Logistics business rules to generate standard technical notes."""
    all_cfg = " ".join(
        (eq.get("config", "") or "") + " " + (eq.get("equipo", "") or "")
        for eq in equipos
    ).lower()
    all_text = all_cfg + " " + texto_cliente.lower()

    # ── Detect vehicle type for stand-by rate ─────────────────────────────
    is_cama5 = any(w in all_text for w in ["5 ejes", "5ejes", "cama baja 5", "cb5"])
    is_cama4 = any(w in all_text for w in ["4 ejes", "4ejes", "cama baja 4", "cb4"])
    is_cama3 = any(w in all_text for w in [
        "3 ejes", "3ejes", "cama baja 3", "cb3", "camabaja", "cama baja",
    ])
    is_cama_alta = any(w in all_text for w in [
        "cama alta", "camalta", "cama-alta", "extensible",
    ])

    # Tarifas stand-by (actualizadas por Natalia 2026-10-06): semimodular/extensible
    # y cama baja 5 ejes comparten tarifa ($2.800.000). Los ejes se evalúan antes
    # que el semimodular genérico.
    is_extensible  = "extensible" in all_text
    is_semimodular = any(w in all_text for w in ["semi modular", "semimodular"])
    if is_extensible:
        standby_valor = "$2.800.000"
        standby_tipo  = "Extensible / Semimodular"
    elif is_cama5:
        standby_valor = "$2.800.000"
        standby_tipo  = "5 Ejes"
    elif is_cama4:
        standby_valor = "$2.100.000"
        standby_tipo  = "Cama Baja 4 Ejes"
    elif is_cama3:
        standby_valor = "$1.800.000"
        standby_tipo  = "Cama Baja 3 Ejes"
    elif is_semimodular:
        standby_valor = "$2.800.000"
        standby_tipo  = "Semimodular / Extensible"
    else:
        standby_valor = "$1.500.000"
        standby_tipo  = "Cama Alta"

    # ── Detect extra/special service ──────────────────────────────────────
    is_izaje = any(w in all_text for w in [
        "izaje", "grúa", "grua", "modular en operación",
        "modular en operacion", "izar", "montaje de", "pluma",
    ])
    is_extra = any(w in all_text for w in [
        "extradi", "extrapesa", "escolta", "tecnólog", "tecnolog",
        "2 esc", "1 esc", "oversize",
    ])
    is_modular = any(w in all_text for w in ["modular", "spmt", "self-propelled"])

    for m_dim in re.finditer(r'(\d+(?:[.,]\d+)?)\s*m(?:\b|\s)', all_text):
        try:
            if float(m_dim.group(1).replace(",", ".")) > 3.0:
                is_extra = True
                break
        except Exception:
            pass

    tiempos_libres = (
        "12 horas para cargue / 12 horas para descargue" if is_modular
        else "6 horas para cargue / 6 horas para descargue"
    )

    notas = []

    # ── Fijos siempre presentes ────────────────────────────────────────────
    notas.append(f"Origen: {origen}" if origen else "Origen: ")
    notas.append(f"Destino: {destino}" if destino else "Destino: ")
    notas.append("Esquema de seguridad: ")

    if is_izaje:
        notas.append(
            f"Stand-by {standby_tipo}: {standby_valor} COP/día por unidad. "
            "Stand-by de grúa/equipo especializado: valor proporcional a la hora según equipo asignado."
        )
        notas.append(
            "Inicio de operación: Se requiere visita técnica previa al inicio "
            "de labores de izaje/montaje. El tiempo de alistamiento está incluido."
        )
    else:
        notas.append(f"Stand-by {standby_tipo}: {standby_valor} COP/día por unidad en espera.")

    if is_extra:
        notas.append(
            "Esquema extradimensionado/extrapesado: se incluyen 2 escoltas + 2 tecnólogos por despacho."
        )

    notas.append(f"Tiempos libres: {tiempos_libres}.")

    notas.append(
        "Devolución: Las tarifas incluyen el retorno (viaje vacío) del equipo "
        "hasta el punto de origen o patio BOOM."
    )
    notas.append(
        "Permisos: Incluye gestión de permisos de tránsito ante autoridades "
        "competentes (según aplique y reglamentación vigente)."
    )


    return "\n".join(notas)


# ── HTML offer generation ─────────────────────────────────────────────────────

# Tarifas FIJAS 2026 (tabla oficial confirmada por Natalia). El ORDEN importa:
# se devuelve la PRIMERA categoría que coincide, así que las más específicas y
# las que sufren choque de subcadena van primero.
#  · SEMIMODULAR/EXTENSIBLE va de PRIMERO: "semimodular 5 ejes" contiene
#    "modular 5" y antes caía por error en la tarifa de modular ($8.500.000).
#  · CAMA ALTA va antes que las cama baja: "cama alta 3 ejes" contiene "3 ejes"
#    y no debe caer en la de cama baja 3.
_STANDBY_RATES = [
    # El ORDEN importa (gana la PRIMERA coincidencia). Tarifas actualizadas por
    # Natalia (2026-10-06): CAMA ALTA $1.500.000, CAMA BAJA 3 EJES $1.800.000,
    # CAMA BAJA 4 EJES $2.100.000, SEMIMODULAR/EXTENSIBLE y CAMA BAJA 5 EJES
    # $2.800.000. "extensible" va antes que los ejes, y las cama baja por ejes
    # van antes que el semimodular genérico.
    (["jacking","skidding"],                                               "$15.000.000/día","12 horas", "12 horas"),
    (["modular 18","18 lineas","18 líneas"],                               "$15.000.000/día","12 horas", "12 horas"),
    (["modular 6","modular6","6 cuna","6-8 lineas","6-8 líneas",
      "6 lineas","6 líneas","modular 12","12 lineas","12 líneas"],         "$8.500.000/día", "12 horas", "12 horas"),
    (["modular 2","2 cuna","cuna 2 lineas","cuna 2 líneas"],               "$4.800.000/día", "12 horas", "12 horas"),
    (["extensible"],                                                       "$2.800.000/día", "12 horas", "12 horas"),
    (["cama alta","camalta","patineta"],                                   "$1.500.000/día", "6 horas",  "6 horas"),
    (["cama baja 5","camabaja5","cb5","5 ejes","60 ton","60ton"],          "$2.800.000/día", "6 horas",  "6 horas"),
    (["cama baja 4","camabaja4","cb4","4 ejes","45 ton","45ton"],          "$2.100.000/día", "8 horas",  "8 horas"),
    (["cama baja 3","camabaja3","cb3","3 ejes","30 ton","30ton",
      "cama baja","camabaja","cama plana"],                                "$1.800.000/día", "6 horas",  "6 horas"),
    (["modular 5","modular5","5 cuna","modular 4","modular4","4 cuna"],     "$8.500.000/día", "12 horas", "12 horas"),
    (["camión turbo","camion turbo","turbo","sencillo","camioneta"],       "$550.000/día",   "6 horas",  "6 horas"),
    (["semi modular","semimodular","modular","spmt","self-propelled"],     "$2.800.000/día", "12 horas", "12 horas"),
]

def _standby_for_equipo(eq_name: str, eq_config: str) -> tuple:
    txt = (eq_name + " " + eq_config).lower()
    for keywords, rate, libre_c, libre_d in _STANDBY_RATES:
        if any(k in txt for k in keywords):
            return rate, libre_c, libre_d
    return "$1.500.000/día", "6 horas", "6 horas"


def _personal_from_config(config: str) -> str:
    c = config.lower()
    esc = re.search(r"(\d+)\s*escolt", c)
    tec = re.search(r"(\d+)\s*tecn", c)
    parts = []
    if esc:
        parts.append(f"{esc.group(1)} Esc")
    if tec:
        parts.append(f"{tec.group(1)} Tec")
    return " &bull; ".join(parts) if parts else "&mdash;"


def generar_html_oferta(data: dict) -> str:
    ref_fmt       = _fmt_ref(data.get("ref", "260001"))
    cliente       = data.get("cliente", "")
    contacto      = data.get("contacto", "") or ""
    ref_cliente   = data.get("ref_cliente", "") or ""
    cliente_final = data.get("cliente_final", "") or ""
    origen        = data.get("origen", "")
    destino       = data.get("destino", "")
    mes_anio      = data.get("mes_anio", datetime.now().strftime("%b %Y").upper())
    descripcion   = data.get("descripcion", "")
    comercial     = data.get("comercial", "Natalia Vargas")
    cargo_com, email_com = COMERCIAL_INFO.get(comercial, ("Ejecutiva Comercial", "nvargas@boomlts.com"))

    equipos      = data.get("equipos", []) or []
    cargo_items  = data.get("cargo_items", []) or []
    notas_raw    = data.get("notas", "")
    forma_pago   = data.get("forma_pago", "50% anticipo / 50% a 30 días tras radicación de factura")
    vigencia     = data.get("vigencia", 30)
    poliza_carga = data.get("poliza_carga", "Hasta $4.000.000.000 COP")
    poliza_rc    = data.get("poliza_rc",    "Hasta $4.000.000.000 COP")
    excl_raw     = data.get("exclusiones",
        "Permisos de tránsito, operación y pólizas asociadas (a cargo del cliente)\n"
        "Servicios, recursos o actividades no descritos explícitamente en esta oferta")

    logo_src = _logo_src()
    logo_html = (f'<img src="{logo_src}" alt="BOOM Logistics" style="height:42px;width:auto;">'
                 if logo_src else
                 '<span style="color:white;font-weight:bold;font-size:18px;letter-spacing:1px;">BOOM</span>')

    sello_src = _sello_src()
    sello_html = (f'<img src="{sello_src}" alt="Construimos Pais - Boom Logistics" style="height:90px;width:auto;">'
                  if sello_src else "")

    # ── Ref-bar components ────────────────────────────────────────────────────
    ruta = ""
    if origen and destino:
        ruta = f" &nbsp;|&nbsp; {origen.upper()} &#8594; {destino.upper()}"
    elif origen:
        ruta = f" &nbsp;|&nbsp; {origen.upper()}"

    ref_extra_html = ""
    if ref_cliente:
        ref_extra_html = f" &nbsp;|&nbsp; {ref_cliente}"
        if cliente_final:
            ref_extra_html += f" / {cliente_final}"

    desc_bar = f" &nbsp;&mdash;&nbsp; {descripcion}" if descripcion else ""

    # ── Greeting ──────────────────────────────────────────────────────────────
    saludo_nombre = contacto if contacto else f"equipo {cliente}"
    intro_txt = descripcion if descripcion else "la prestación de servicios de logística especializada"

    # ── Detect service flavors ────────────────────────────────────────────────
    all_eq_txt = " ".join(
        (e.get("equipo","") + " " + e.get("config","")).lower() for e in equipos
    ) + " " + notas_raw.lower()
    has_izaje = any(w in all_eq_txt for w in
                    ["izaje","grúa","grua","modular","patineta","izar","montaje"])

    # ── Cargo technical section ────────────────────────────────────────────────
    cargo_section_html = ""
    valid_cargo = [c for c in cargo_items if c.get("descripcion")]
    if valid_cargo:
        show_dims = any(c.get("dimensiones") for c in valid_cargo)
        show_peso = any(c.get("peso")        for c in valid_cargo)
        show_vol  = any(c.get("volumen")     for c in valid_cargo)

        # Spec-grid from first cargo item that has dimensional data
        spec_grid_html = ""
        fc = next((c for c in valid_cargo if c.get("dimensiones") or c.get("peso")), None)
        if fc:
            spec_items = []
            dims_raw = fc.get("dimensiones", "")
            if dims_raw:
                parts = re.split(r'\s*[×xX*]\s*', dims_raw)
                if len(parts) >= 3:
                    spec_items.append(f'<div class="spec-card"><div class="val">{parts[0].strip()}</div><div class="lbl">Largo c/u</div></div>')
                    spec_items.append(f'<div class="spec-card"><div class="val">{parts[1].strip()}</div><div class="lbl">Ancho c/u</div></div>')
                    spec_items.append(f'<div class="spec-card"><div class="val">{parts[2].strip()}</div><div class="lbl">Alto c/u</div></div>')
            if fc.get("peso"):
                spec_items.append(f'<div class="spec-card"><div class="val">{fc["peso"]}</div><div class="lbl">Peso c/u</div></div>')
            elif fc.get("volumen"):
                spec_items.append(f'<div class="spec-card"><div class="val">{fc["volumen"]}</div><div class="lbl">Volumen</div></div>')
            if spec_items:
                spec_grid_html = '<div class="spec-grid">' + "".join(spec_items) + '</div>'

        # Cargo table headers
        cargo_hdrs = '<th style="text-align:left;">Commodity</th><th>Cant.</th>'
        if show_dims: cargo_hdrs += '<th>Dimensiones</th>'
        if show_peso: cargo_hdrs += '<th>Peso c/u</th>'
        if show_vol:  cargo_hdrs += '<th style="text-align:right;">Volumen</th>'

        # Cargo table rows
        cargo_rows_html = ""
        for ci in valid_cargo:
            desc   = ci.get("descripcion","")
            tipo   = ci.get("tipo","")
            cant_c = ci.get("cant", 1)
            dims   = ci.get("dimensiones","")
            peso   = ci.get("peso","")
            vol    = ci.get("volumen","")
            orig_d = ci.get("origen_detalle","")
            dest_d = ci.get("destino_detalle","")
            sub_sp = []
            if tipo: sub_sp.append(tipo)
            if orig_d or dest_d:
                sub_sp.append((orig_d or "") + (" &#8594; " if orig_d and dest_d else "") + (dest_d or ""))
            sub_html = (f'<br><span style="font-size:10px;color:#666;">{" &bull; ".join(sub_sp)}</span>'
                        if sub_sp else "")
            cargo_rows_html += f"""
      <tr>
        <td style="text-align:left;"><strong>{desc}</strong>{sub_html}</td>
        <td>{cant_c}</td>
        {'<td>' + (dims or '&mdash;') + '</td>' if show_dims else ''}
        {'<td>' + (peso or '&mdash;') + '</td>' if show_peso else ''}
        {'<td style="text-align:right;">' + (vol or '&mdash;') + '</td>' if show_vol else ''}
      </tr>"""

        cargo_section_html = f"""
  <div class="section-title">1. DETALLE T&Eacute;CNICO DE LA CARGA</div>
  {spec_grid_html}
  <div class="table-scroll">
  <table class="det">
    <thead><tr>{cargo_hdrs}</tr></thead>
    <tbody>{cargo_rows_html}
    </tbody>
  </table>
  </div>"""

    # ── Fotos de referencia de la carga (embebidas en Sección 1) ──────────────
    fotos = data.get("fotos", []) or []
    valid_fotos = [f for f in fotos if isinstance(f, str) and f.strip().startswith("data:image")]
    if valid_fotos:
        # Fotos GRANDES y AMPLIAS: a todo el ancho, sin recortar (aspecto natural)
        fotos_imgs = "".join(
            f'<img src="{src}" alt="Foto de referencia de la carga" '
            'style="width:100%;height:auto;display:block;margin:12px auto;'
            'border-radius:6px;border:1px solid #e0e0e0;">'
            for src in valid_fotos
        )
        fotos_grid = ('<div style="margin-top:10px;">' + fotos_imgs + '</div>')
        if cargo_section_html:
            cargo_section_html += (
                '<p style="font-size:12px;font-weight:bold;color:#1B2A4A;'
                'margin:16px 0 6px 0;">Fotos de referencia de la carga</p>' + fotos_grid)
        else:
            cargo_section_html = ('<div class="section-title">1. FOTOS DE REFERENCIA '
                                  'DE LA CARGA</div>' + fotos_grid)

    # ── Dynamic section numbering ─────────────────────────────────────────────
    sec = 2 if cargo_section_html else 1

    # ── Equipment rows: Equipo | Cant | Tarifa c/u | Total ────────────────────
    total = 0
    eq_rows_html      = ""
    summary_rows_html = ""
    standby_rows_html = ""
    n_valued = 0

    for e in equipos:
        cant   = int(e.get("cant", 1) or 1)
        v_unit = int(e.get("valor_unit", 0) or 0)
        sub    = cant * v_unit
        total += sub
        eq_name = e.get("equipo", "")
        config  = (e.get("config") or "")

        # Config sub-line (strip newlines, keep as small bullets)
        config_clean = config.strip().replace("\n", " &bull; ")
        tipo_tag = (f'<br><span style="font-size:10px;color:#666;">{config_clean}</span>'
                    if config_clean else "")

        # ITR inclusion box
        is_itr = "itr" in eq_name.lower()

        unit_str  = _fmt_cop(v_unit) if v_unit else "&mdash;"
        total_str = _fmt_cop(sub)    if sub    else "&mdash;"

        eq_rows_html += f"""
      <tr>
        <td style="text-align:left;"><strong>{eq_name}</strong>{tipo_tag}</td>
        <td>{cant}</td>
        <td>{unit_str}</td>
        <td>{total_str}</td>
      </tr>"""

        if v_unit:
            n_valued += 1
            label = f"{eq_name} &mdash; {cant} &times; {unit_str}" if cant > 1 else f"{eq_name} &mdash; {unit_str}"
            summary_rows_html += f"""
      <tr>
        <td style="text-align:left;font-size:12px;"><strong>{label}</strong></td>
        <td style="text-align:right;">{total_str}</td>
      </tr>"""

        # Stand-by
        sb_rate, sb_libre_c, sb_libre_d = _standby_for_equipo(eq_name, config)
        standby_rows_html += f"""
      <tr>
        <td style="text-align:left;"><strong>{eq_name}</strong></td>
        <td>{sb_libre_c}</td>
        <td>{sb_libre_d}</td>
        <td>{sb_rate}</td>
      </tr>"""

    ruta_fase = (f" &mdash; {origen.upper()} &#8594; {destino.upper()}"
                 if origen and destino else
                 (f" &mdash; {origen.upper()}" if origen else ""))

    # Resumen económico: solo desglosar cuando hay MÁS de una línea con valor.
    # Con una sola línea, el valor ya aparece en la tabla de equipos → mostramos
    # únicamente la barra TOTAL OFERTA (sin repetir la línea).
    summary_html = ""
    if total:
        desglose = summary_rows_html if n_valued > 1 else ""
        summary_html = f"""
  <div class="table-scroll" style="margin-top:12px;">
  <table class="det">
    <tbody>
      {desglose}
      <tr class="total-row">
        <td><strong>TOTAL OFERTA</strong></td>
        <td><strong>{_fmt_cop(total)} COP</strong></td>
      </tr>
    </tbody>
  </table>
  </div>"""

    # ── Notes → clean bullet list ─────────────────────────────────────────────
    skip_pfx = ("origen:", "destino:", "stand-by", "standby", "tiempos libres")
    note_items = [
        ln for ln in (n.strip() for n in notas_raw.split("\n") if n.strip())
        if not any(ln.lower().startswith(p) for p in skip_pfx)
    ]
    notes_section_html = ""
    if note_items:
        notes_li = "".join(f"    <li>{n}</li>\n" for n in note_items)
        notes_section_html = f"""
  <div class="section-title">{sec + 1}. NOTAS T&Eacute;CNICAS DE OPERACI&Oacute;N</div>
  <ul class="notas">
{notes_li}  </ul>"""

    standby_note = "* Las horas adicionales ser&aacute;n cobradas proporcionalmente seg&uacute;n tarifa establecida."
    if has_izaje:
        standby_note += " El cobro del equipo de izaje inicia desde la llegada al sitio designado."

    # ── Exclusiones ───────────────────────────────────────────────────────────
    excl_items = [e.strip() for e in excl_raw.split("\n") if e.strip()]
    excl_html  = "".join(f"    <li>{e}</li>\n" for e in excl_items)

    cond_num = sec + (2 if note_items else 1)
    excl_num = cond_num + 1

    _html_oferta = f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Oferta {ref_fmt} | {cliente}</title>
<style>
*{{box-sizing:border-box;}}
body{{font-family:Arial,sans-serif;font-size:13px;color:#1B2A4A;margin:0;padding:16px;background:#f4f4f4;}}
.wrapper{{max-width:860px;margin:0 auto;background:#fff;border-radius:6px;overflow:hidden;box-shadow:0 2px 8px rgba(0,0,0,.1);}}
.header-bar{{background:#1B2A4A;padding:14px 20px;display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:8px;}}
.header-bar img{{height:42px;width:auto;}}
.header-info{{color:#fff;font-size:11px;line-height:1.6;text-align:right;}}
.header-info strong{{font-size:12px;display:block;}}
.ref-bar{{background:#E8601C;padding:8px 20px;}}
.ref-bar p{{margin:0;color:#fff;font-size:11px;font-weight:bold;}}
.body{{padding:20px;}}
.greeting p{{font-size:13px;line-height:1.6;margin:0 0 10px 0;}}
.section-title{{background:#1B2A4A;color:#fff;font-size:12px;font-weight:bold;padding:7px 12px;margin:20px 0 8px 0;border-radius:3px;}}
.fase-title{{background:#2d4a7a;color:#fff;font-size:11px;font-weight:bold;padding:5px 12px;margin:10px 0 4px 0;border-radius:3px;}}
.spec-grid{{display:grid;grid-template-columns:repeat(4,1fr);gap:8px;margin:10px 0;}}
.spec-card{{background:#f0f4fa;border-radius:5px;padding:9px 8px;text-align:center;}}
.spec-card .val{{font-size:14px;font-weight:bold;color:#E8601C;}}
.spec-card .lbl{{font-size:10px;color:#666;margin-top:2px;}}
.incl-box{{background:#e8f5e9;border-left:4px solid #43a047;padding:8px 14px;font-size:12px;line-height:1.7;margin:6px 0 10px 0;}}
.note-box{{background:#fff8e1;border-left:4px solid #f9a825;padding:8px 14px;font-size:12px;line-height:1.7;margin:8px 0;}}
.table-scroll{{width:100%;overflow-x:auto;}}
table.det{{width:100%;border-collapse:collapse;font-size:12px;}}
table.det th{{background:#1B2A4A;color:#fff;padding:7px 8px;font-size:11px;text-align:center;white-space:nowrap;}}
table.det th:first-child{{text-align:left;}}
table.det td{{padding:7px 8px;border-bottom:1px solid #e5e5e5;vertical-align:middle;font-size:12px;}}
table.det td:not(:first-child){{text-align:center;}}
table.det td:last-child{{text-align:right;font-weight:bold;}}
table.det tr:nth-child(even) td{{background:#f9f9f9;}}
.subtotal-row td{{background:#e0e8f5!important;font-weight:bold;padding:7px 8px;border:none!important;color:#1B2A4A;}}
.subtotal-row td:last-child{{text-align:right;}}
.total-row td{{background:#E8601C!important;color:#fff;padding:9px 10px;font-weight:bold;font-size:13px;border:none!important;}}
.total-row td:last-child{{text-align:right;}}
ul.notas{{margin:0;padding-left:18px;}}
ul.notas li{{margin-bottom:7px;font-size:13px;line-height:1.6;}}
table.cond{{width:100%;border-collapse:collapse;font-size:13px;}}
table.cond td{{padding:7px 10px;border-bottom:1px solid #e5e5e5;vertical-align:top;line-height:1.5;}}
table.cond td:first-child{{font-weight:bold;width:40%;background:#f5f5f5;}}
.footer{{border-top:1px solid #e0e0e0;margin-top:22px;padding-top:12px;font-size:13px;color:#444;}}
.firma-nombre{{font-weight:bold;color:#1B2A4A;font-size:14px;margin:0 0 2px 0;}}
.firma-cargo{{color:#E8601C;font-size:13px;margin:2px 0;}}
.pie{{color:#aaa;font-size:11px;margin-top:10px;border-top:1px solid #eee;padding-top:8px;text-align:center;}}
</style>
</head>
<body>
<div class="wrapper">
<div class="header-bar">
  {logo_html}
  <div style="display:flex;align-items:center;gap:16px;">
    <div class="header-info">
      <strong>BOOM LOGISTICS COLOMBIA S.A.S.</strong>
      Soluciones de Transporte Especializado
    </div>
    {sello_html}
  </div>
</div>
<div class="ref-bar">
  <p>REF: {ref_fmt} &nbsp;|&nbsp; {cliente.upper()}{ruta} &nbsp;|&nbsp; {mes_anio}{ref_extra_html}{desc_bar}</p>
</div>

<div class="body">
  <div class="greeting">
    <p>Hola {saludo_nombre},</p>
    <p>En atenci&oacute;n a su solicitud, BOOM Logistics Colombia S.A.S. presenta a continuaci&oacute;n su propuesta para <strong>{intro_txt}</strong>.</p>
  </div>

  {cargo_section_html}

  <!-- ===== PROPUESTA ECONÓMICA ===== -->
  <div class="section-title">{sec}. PROPUESTA ECON&Oacute;MICA CON EQUIPO</div>

  <div class="fase-title">TRANSPORTE{ruta_fase}</div>
  <div class="table-scroll">
  <table class="det">
    <thead><tr>
      <th style="text-align:left;">Servicio / Equipo</th>
      <th>Cant.</th>
      <th>Tarifa c/u</th>
      <th style="text-align:right;">Total</th>
    </tr></thead>
    <tbody>
      {eq_rows_html}
    </tbody>
  </table>
  </div>

  {summary_html}

  <!-- Stand-by -->
  <p style="font-size:12px;font-weight:bold;color:#1B2A4A;margin:16px 0 5px 0;">STAND-BY</p>
  <div class="table-scroll">
  <table class="det">
    <thead><tr>
      <th style="text-align:left;">Equipo</th>
      <th>Tiempo libre cargue</th>
      <th>Tiempo libre descargue</th>
      <th style="text-align:right;">Stand-By (por d&iacute;a)</th>
    </tr></thead>
    <tbody>
      {standby_rows_html}
    </tbody>
  </table>
  </div>
  <p style="font-size:11px;color:#666;margin:4px 0 0 2px;">{standby_note}</p>

  {notes_section_html}

  <!-- ===== CONDICIONES COMERCIALES ===== -->
  <div class="section-title">{cond_num}. CONDICIONES COMERCIALES</div>
  <table class="cond">
    <tr><td>Forma de pago</td><td>{forma_pago}</td></tr>
    <tr><td>Moneda</td><td>Pesos colombianos (COP)</td></tr>
    <tr><td>Vigencia</td><td>{vigencia} d&iacute;as calendario a partir de la fecha de emisi&oacute;n</td></tr>
    <tr><td>P&oacute;liza de carga</td><td>{poliza_carga}</td></tr>
    <tr><td>P&oacute;liza RCE</td><td>{poliza_rc}</td></tr>
  </table>

  <!-- ===== EXCLUSIONES ===== -->
  <div class="section-title">{excl_num}. EXCLUSIONES</div>
  <ul class="notas">
{excl_html}  </ul>

  <!-- ===== FIRMA ===== -->
  <div class="footer">
    <p style="margin:0 0 10px 0;">Quedamos atentos a sus comentarios.</p>
    <p style="margin:0 0 2px 0;">Cordialmente,</p>
    <p class="firma-nombre">{comercial}</p>
    <p class="firma-cargo">{cargo_com}</p>
    <p style="margin:2px 0;">BOOM Logistics Colombia S.A.S.</p>
    <p style="margin:2px 0;">{email_com}</p>
    <p class="pie">BOOM LOGISTICS S.A.S. &nbsp;|&nbsp; Oferta v&aacute;lida por {vigencia} d&iacute;as &nbsp;|&nbsp; Ref: {ref_fmt} | {cliente.upper()}</p>
  </div>
</div>
</div>
</body>
</html>"""
    return _inject_anexo(_html_oferta)


# ── PDF helpers ───────────────────────────────────────────────────────────────
def _detect_service_type(equipos: list, notas: str = "") -> dict:
    """Detects service characteristics for dynamic PDF generation."""
    all_text = " ".join(
        (eq.get("equipo", "") + " " + eq.get("config", "")).lower()
        for eq in equipos
    ) + " " + notas.lower()

    has_izaje = any(kw in all_text for kw in [
        "izaje", "grúa", "grua", "modular", "patineta", "izamiento", "montaje con grúa"
    ])
    has_transport = any(kw in all_text for kw in [
        "transporte", "cama baja", "cama alta", "flete", "contenedor"
    ])
    has_security = any(kw in all_text for kw in ["escolta", "tecnólogo", "tecnologo"])

    phase_nums = set()
    for eq in equipos:
        m = re.search(r"fase\s*(\d+)", eq.get("equipo", "").lower())
        if m:
            phase_nums.add(int(m.group(1)))

    return {
        "has_izaje": has_izaje,
        "has_transport": has_transport,
        "has_security": has_security,
        "is_multiphase": len(phase_nums) > 0,
        "phases": sorted(phase_nums),
    }


def _split_notas(notas_raw: str) -> tuple:
    """Splits notas into (izaje_lines, other_lines)."""
    izaje_kws = ["stand-by", "standby", "/hora", "hora adicional", "proporcional",
                 "cobro inicia", "inicio de tiempo", "horas adicionales serán"]
    izaje, other = [], []
    for n in [n.strip() for n in notas_raw.split("\n") if n.strip()]:
        if any(kw in n.lower() for kw in izaje_kws):
            izaje.append(n)
        else:
            other.append(n)
    return izaje, other


# ── PDF offer generation ──────────────────────────────────────────────────────
def generar_pdf_oferta(data: dict) -> bytes:
    if not REPORTLAB_OK:
        raise RuntimeError("reportlab no está instalado")

    # ── Palette ───────────────────────────────────────────────────────────────
    NAVY    = HexColor("#1B2A4A")
    ORANGE  = HexColor("#E8601C")
    LGRAY   = HexColor("#F7F8FA")
    BORDER  = HexColor("#D8DCE4")
    FGRAY   = HexColor("#EEF0F4")
    MED     = HexColor("#5A6373")
    ACCENT  = HexColor("#F0F4FF")   # very light blue tint for alt rows

    # ── Data ──────────────────────────────────────────────────────────────────
    ref_fmt      = _fmt_ref(data.get("ref", "260001"))
    cliente      = data.get("cliente", "")
    contacto     = data.get("contacto", "")
    email_cl     = data.get("email_cliente", "")
    ref_cliente  = data.get("ref_cliente", "") or ""
    cliente_final= data.get("cliente_final", "") or ""
    origen       = data.get("origen", "")
    destino      = data.get("destino", "")
    mes_anio     = data.get("mes_anio", datetime.now().strftime("%b %Y").upper())
    descripcion  = data.get("descripcion", "")
    comercial    = data.get("comercial", "Natalia Vargas")
    cargo_str, email_com = COMERCIAL_INFO.get(comercial, ("Ejecutiva Comercial", "nvargas@boomlts.com"))
    cargo_items  = data.get("cargo_items", []) or []
    equipos      = data.get("equipos", []) or []
    notas_raw    = data.get("notas", "")
    forma_pago   = data.get("forma_pago", "50% anticipo / 50% a 30 días tras radicación de factura")
    vigencia     = data.get("vigencia", 30)
    poliza_carga = data.get("poliza_carga", "Hasta $4.000.000.000 COP por despacho")
    poliza_rc    = data.get("poliza_rc", "Hasta $4.000.000.000 COP")
    resolucion   = data.get("resolucion", "Carga extradimensionada/extrapesada incluida")
    excl_raw     = data.get("exclusiones", "")
    fecha_str    = data.get("fecha", "") or datetime.now().strftime("%d/%m/%Y")

    svc = _detect_service_type(equipos, notas_raw)
    izaje_notas, other_notas = _split_notas(notas_raw)

    # ── Document ──────────────────────────────────────────────────────────────
    buf = BytesIO()
    ML, MR, MT, MB = 1.6*cm, 1.6*cm, 1.4*cm, 1.9*cm
    doc = SimpleDocTemplate(
        buf, pagesize=A4,
        leftMargin=ML, rightMargin=MR, topMargin=MT, bottomMargin=MB,
        title=f"Oferta {ref_fmt} — {cliente}",
    )
    W = A4[0] - ML - MR

    # ── Page footer callback ──────────────────────────────────────────────────
    def _page_footer(canvas, doc):
        canvas.saveState()
        pw = A4[0]
        y  = 0.65 * cm
        canvas.setStrokeColor(BORDER)
        canvas.setLineWidth(0.4)
        canvas.line(ML, y + 0.28*cm, pw - MR, y + 0.28*cm)
        canvas.setFont("Helvetica", 6.5)
        canvas.setFillColor(MED)
        canvas.drawString(ML, y,
            f"BOOM Logistics Colombia S.A.S.  ·  NIT 900.548.985-7  ·  Ref. {ref_fmt}")
        canvas.drawRightString(pw - MR, y,
            f"Página {doc.page}  ·  {cliente.upper()}")
        canvas.restoreState()

    # ── Style factory ─────────────────────────────────────────────────────────
    def ps(name, **kw):
        d = dict(fontName="Helvetica", fontSize=8.5, leading=12,
                 textColor=NAVY, spaceAfter=0, spaceBefore=0)
        d.update(kw)
        return ParagraphStyle(name, **d)

    s_body    = ps("body",    fontSize=9,   leading=14)
    s_white   = ps("white",   textColor=white, fontName="Helvetica-Bold", fontSize=8.5)
    s_cell    = ps("cell",    fontSize=8,   leading=12)
    s_cell_c  = ps("cell_c",  fontSize=8,   leading=12, alignment=TA_CENTER)
    s_cell_r  = ps("cell_r",  fontSize=8,   leading=12, alignment=TA_RIGHT)
    s_cell_w  = ps("cell_w",  fontSize=8,   leading=12, textColor=white,
                   fontName="Helvetica-Bold", alignment=TA_CENTER)
    s_cell_wr = ps("cell_wr", fontSize=8,   leading=12, textColor=white,
                   fontName="Helvetica-Bold", alignment=TA_RIGHT)
    s_lbl     = ps("lbl",     fontSize=8,   leading=12, fontName="Helvetica-Bold")
    s_val     = ps("val",     fontSize=8,   leading=12, textColor=MED)
    s_foot    = ps("foot",    fontSize=7.5, leading=11, textColor=MED, alignment=TA_CENTER)

    SP  = lambda n: Spacer(1, n)   # compact spacer shorthand

    def note_para(text):
        m = re.match(r'^([^:]+:)\s*(.*)', text.strip(), re.DOTALL)
        st = ps("nota", fontSize=8, leading=13, leftIndent=10, spaceAfter=3)
        if m:
            return Paragraph(f"<font color='#E8601C'>▸</font> <b>{m.group(1)}</b> {m.group(2)}", st)
        return Paragraph(f"<font color='#E8601C'>▸</font> {text}", st)

    # ── Section title ─────────────────────────────────────────────────────────
    sec = [0]
    def sec_title(title: str):
        sec[0] += 1
        t = Table(
            [[Paragraph(f"<b>{sec[0]}. {title.upper()}</b>",
                        ps("st", fontName="Helvetica-Bold", fontSize=8.5,
                           textColor=white, leading=12))]],
            colWidths=[W],
        )
        t.setStyle(TableStyle([
            ("BACKGROUND",    (0, 0), (-1, -1), NAVY),
            ("LEFTPADDING",   (0, 0), (-1, -1), 10),
            ("RIGHTPADDING",  (0, 0), (-1, -1), 10),
            ("TOPPADDING",    (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ]))
        return t

    # ── Standard table style ─────────────────────────────────────────────────
    def _eq_table_style(data_rows, n_total_span):
        ts = [
            ("BACKGROUND",    (0, 0), (-1, 0),  NAVY),
            ("VALIGN",        (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING",   (0, 0), (-1, -1), 7),
            ("RIGHTPADDING",  (0, 0), (-1, -1), 7),
            ("TOPPADDING",    (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ("GRID",          (0, 0), (-1, -2), 0.4, BORDER),
            ("BACKGROUND",    (0, -1), (-1, -1), ORANGE),
            ("SPAN",          (0, -1), (n_total_span, -1)),
            ("ALIGN",         (0, -1), (0, -1), "RIGHT"),
            ("TOPPADDING",    (0, -1), (-1, -1), 7),
            ("BOTTOMPADDING", (0, -1), (-1, -1), 7),
        ]
        for i in range(1, len(data_rows) - 1):
            ts.append(("BACKGROUND", (0, i), (-1, i), ACCENT if i % 2 == 0 else white))
        return TableStyle(ts)

    story = []

    # ── Header: logo + company ────────────────────────────────────────────────
    logo = _logo_for_pdf(1.1, max_width_cm=3.4)
    company_p = Paragraph(
        '<font name="Helvetica-Bold" size="8.5" color="white">BOOM LOGISTICS COLOMBIA S.A.S.</font><br/>'
        '<font size="6.5" color="#4FC3D8">NIT: 900.548.985-7</font><br/>'
        '<font size="6.5" color="white">Soluciones de Transporte Especializado</font>',
        ps("hdr_r", textColor=white, fontSize=8, leading=10, alignment=TA_RIGHT),
    )
    left_cell = logo if logo else Paragraph("<b>BOOM</b>",
        ps("boom_fb", textColor=white, fontName="Helvetica-Bold", fontSize=15))
    sello = _sello_for_pdf(1.5, max_width_cm=2.6)
    if sello:
        hdr = Table([[left_cell, company_p, sello]], colWidths=[W * 0.20, W * 0.62, W * 0.18])
        hdr_align = ("ALIGN", (2, 0), (2, 0), "RIGHT")
    else:
        hdr = Table([[left_cell, company_p]], colWidths=[W * 0.22, W * 0.78])
        hdr_align = ("ALIGN", (1, 0), (1, 0), "RIGHT")
    hdr.setStyle(TableStyle([
        ("BACKGROUND",    (0, 0), (-1, -1), NAVY),
        ("VALIGN",        (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN",         (0, 0), (0,  0),  "LEFT"),
        ("ALIGN",         (1, 0), (1,  0),  "RIGHT"),
        hdr_align,
        ("LEFTPADDING",   (0, 0), (-1, -1), 12),
        ("RIGHTPADDING",  (0, 0), (-1, -1), 12),
        ("TOPPADDING",    (0, 0), (-1, -1), 9),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 9),
    ]))
    story.append(hdr)

    # ── Orange identifier bar ─────────────────────────────────────────────────
    ruta = ""
    if origen and destino:
        ruta = f"  ·  {origen.upper()} → {destino.upper()}"
    elif origen:
        ruta = f"  ·  {origen.upper()}"
    ref_extra = f"  ·  {ref_cliente}" if ref_cliente else ""
    if ref_extra and cliente_final:
        ref_extra += f" / {cliente_final}"
    ref_t = Table(
        [[Paragraph(
            f"<b>OFERTA  {ref_fmt}  ·  {cliente.upper()}{ruta}  ·  {mes_anio}{ref_extra}</b>",
            ps("refb", textColor=white, fontSize=8.5, leading=12)
        )]],
        colWidths=[W],
    )
    ref_t.setStyle(TableStyle([
        ("BACKGROUND",   (0, 0), (-1, -1), ORANGE),
        ("LEFTPADDING",  (0, 0), (-1, -1), 12),
        ("RIGHTPADDING", (0, 0), (-1, -1), 12),
        ("TOPPADDING",   (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING",(0, 0), (-1, -1), 6),
    ]))
    story.append(ref_t)
    story.append(SP(8))

    # ── Client info block ────────────────────────────────────────────────────
    ruta_display = f"{origen}  →  {destino}" if origen and destino else (origen or destino or "—")
    _fd = fecha_str if isinstance(fecha_str, str) else str(fecha_str)

    if svc["is_multiphase"]:
        svc_label = "Proyecto especializado — multifase"
    elif svc["has_izaje"] and svc["has_transport"]:
        svc_label = "Transporte e izaje especializado"
    elif svc["has_izaje"]:
        svc_label = "Operación de izaje especializado"
    else:
        svc_label = "Transporte especializado"

    info_rows = [
        [Paragraph("<b>Para:</b>",       s_lbl), Paragraph(cliente,        s_val),
         Paragraph("<b>Referencia:</b>", s_lbl), Paragraph(ref_fmt,        s_val)],
        [Paragraph("<b>Atención:</b>",   s_lbl), Paragraph(contacto or "—", s_val),
         Paragraph("<b>Fecha:</b>",      s_lbl), Paragraph(_fd,            s_val)],
        [Paragraph("<b>Ruta:</b>",       s_lbl), Paragraph(ruta_display,   s_val),
         Paragraph("<b>Vigencia:</b>",   s_lbl), Paragraph(f"{vigencia} días", s_val)],
        [Paragraph("<b>Servicio:</b>",   s_lbl), Paragraph(svc_label,      s_val),
         Paragraph("<b>Moneda:</b>",     s_lbl), Paragraph("COP",          s_val)],
    ]
    n_base = len(info_rows)
    if descripcion:
        info_rows.append([
            Paragraph(
                f"<b>Descripción:</b>  "
                f"<font color='#5A6373'>{descripcion[:220]}</font>",
                ps("desc_v", fontSize=8, leading=12, textColor=NAVY)
            ),
            "", "", "",
        ])
    info_t = Table(info_rows, colWidths=[W*0.15, W*0.38, W*0.15, W*0.32])
    info_ts = [
        ("VALIGN",        (0, 0), (-1, -1), "TOP"),
        ("TOPPADDING",    (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("LEFTPADDING",   (0, 0), (-1, -1), 7),
        ("RIGHTPADDING",  (0, 0), (-1, -1), 7),
        ("GRID",          (0, 0), (-1, -1), 0.4, BORDER),
        ("BACKGROUND",    (0, 0), (0, n_base - 1), FGRAY),
        ("BACKGROUND",    (2, 0), (2, n_base - 1), FGRAY),
    ]
    if descripcion:
        info_ts += [
            ("SPAN",       (0, n_base), (3, n_base)),
            ("BACKGROUND", (0, n_base), (3, n_base), ACCENT),
        ]
    info_t.setStyle(TableStyle(info_ts))
    story.append(info_t)
    story.append(SP(10))

    # ── Helper: render a section block (title + content) keeping together ──────
    def _section(title, content_flowables):
        return KeepTogether([sec_title(title), SP(3)] + content_flowables + [SP(8)])

    # ── Detect which cargo columns actually have data ─────────────────────────
    def _col_has(items, *keys):
        return any(any(ci.get(k) for k in keys) for ci in items)

    show_dim = _col_has(cargo_items, "dimensiones")
    show_peso = _col_has(cargo_items, "peso")
    show_vol  = _col_has(cargo_items, "volumen")
    show_orig = _col_has(cargo_items, "origen_detalle")
    show_dest = _col_has(cargo_items, "destino_detalle")
    has_detail = show_dim or show_peso or show_vol

    # ── TABLE 1: Physical cargo — full detail or compact ──────────────────────
    if cargo_items:
        if has_detail:
            # ── Full detail table (7 cols, only show populated columns) ───────
            active_cols = ["descripcion"]
            hdr_labels  = ["Descripción"]
            col_ws      = [W * 0.24]
            if show_dim:
                active_cols.append("dimensiones"); hdr_labels.append("Dimensiones"); col_ws.append(W * 0.17)
            if show_peso:
                active_cols.append("peso");        hdr_labels.append("Peso");        col_ws.append(W * 0.10)
            if show_vol:
                active_cols.append("volumen");     hdr_labels.append("Volumen");     col_ws.append(W * 0.11)
            # distribute remaining width to Origen + Destino
            used = sum(col_ws)
            rem  = W - used
            if show_orig:
                active_cols.append("origen_detalle");  hdr_labels.append("Origen");  col_ws.append(rem * 0.45)
            if show_dest:
                active_cols.append("destino_detalle"); hdr_labels.append("Destino"); col_ws.append(rem * 0.55 if show_orig else rem)

            c_hdr = [Paragraph(f"<b>{lbl}</b>", s_cell_w) for lbl in hdr_labels]
            c_data = [c_hdr]
            for ci in cargo_items:
                row = []
                desc = ci.get("descripcion", "") or ""
                tipo = ci.get("tipo", "") or ""
                row.append(Paragraph(
                    f"{desc}<br/><font size='6.5' color='#888'>{tipo}</font>" if tipo else desc,
                    s_cell))
                for col in active_cols[1:]:
                    val = (ci.get(col) or "").replace("\n", "<br/>")
                    row.append(Paragraph(val, s_cell))
                c_data.append(row)

            c_t = Table(c_data, colWidths=col_ws, repeatRows=1)
            c_ts = [
                ("BACKGROUND",    (0, 0), (-1, 0),  NAVY),
                ("VALIGN",        (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING",   (0, 0), (-1, -1), 6),
                ("RIGHTPADDING",  (0, 0), (-1, -1), 6),
                ("TOPPADDING",    (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                ("GRID",          (0, 0), (-1, -1), 0.4, BORDER),
                ("ALIGN",         (1, 0), (-1, 0),  "CENTER"),
                ("ALIGN",         (1, 1), (-1, -1), "LEFT"),
            ]
            for i in range(1, len(c_data)):
                c_ts.append(("BACKGROUND", (0, i), (-1, i), ACCENT if i % 2 == 0 else white))
            c_t.setStyle(TableStyle(c_ts))
            story.append(_section("DETALLE TÉCNICO DE LA CARGA", [c_t]))

        else:
            # ── Compact combined table: Servicio/Descripción | Equipo | Origen | Destino ──
            # Merge cargo info into the economic table (rendered later as one unified table)
            pass  # handled below via _use_combined flag

    _use_combined = cargo_items and not has_detail

    # ── Security callout ──────────────────────────────────────────────────────
    if svc["has_security"]:
        sec_box = Table(
            [[Paragraph(
                "<b>ESQUEMA DE SEGURIDAD:</b>  2 Escoltas + 2 Tecnólogos incluidos "
                "— carga extradimensionada / extrapesada (ancho &gt; 3.00 m).",
                ps("sec_n", textColor=NAVY, fontSize=8, leading=12)
            )]],
            colWidths=[W],
        )
        sec_box.setStyle(TableStyle([
            ("BACKGROUND",    (0, 0), (-1, -1), HexColor("#FFF7F3")),
            ("TOPPADDING",    (0, 0), (-1, -1), 7),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
            ("LEFTPADDING",   (0, 0), (-1, -1), 12),
            ("RIGHTPADDING",  (0, 0), (-1, -1), 8),
            ("BOX",           (0, 0), (-1, -1), 0.4, BORDER),
            ("LINEBELOW",     (0, 0), (-1, -1), 2.5, ORANGE),
        ]))
        story.append(sec_box)
        story.append(SP(8))

    # ── TABLE 2: Economic proposal (or combined if no cargo detail) ──────────
    if _use_combined:
        # ── Combined: Servicio/Descripción | Equipo/Config | Origen | Valor ──
        cb_hdr = [
            Paragraph("<b>Servicio / Descripción</b>", s_cell_w),
            Paragraph("<b>Equipo / Contenedor</b>",    s_cell_w),
            Paragraph("<b>Origen</b>",                 s_cell_w),
            Paragraph("<b>Valor</b>",                  s_cell_w),
        ]
        cw_cb = [W*0.36, W*0.24, W*0.20, W*0.20]
        cb_data = [cb_hdr]
        total_oferta = 0
        for i, eq in enumerate(equipos):
            cant   = int(eq.get("cant", 1) or 1)
            v_unit = int(eq.get("valor_unit", 0) or 0)
            sub    = cant * v_unit
            total_oferta += sub
            cfg = (eq.get("config") or "").strip()
            # match cargo_item if available
            ci = cargo_items[i] if i < len(cargo_items) else {}
            cargo_desc = ci.get("descripcion", "") or ""
            cargo_tipo = ci.get("tipo", "") or ""
            orig_val   = (ci.get("origen_detalle") or origen or "").strip()
            # service cell: equipo name bold + cargo description small
            svc_parts = f"<b>{eq.get('equipo','')}</b>"
            if cargo_desc:
                svc_parts += f"<br/><font size='7' color='#888'>{cargo_desc}"
                if cargo_tipo:
                    svc_parts += f" — {cargo_tipo}"
                svc_parts += "</font>"
            cb_data.append([
                Paragraph(svc_parts, s_cell),
                Paragraph(cfg, s_cell),
                Paragraph(orig_val, s_cell),
                Paragraph(f"<b>{_fmt_cop(sub)}</b>" if sub else "—", s_cell_r),
            ])
        # extra cargo items without matching equipo
        for ci in cargo_items[len(equipos):]:
            dest_val = (ci.get("destino_detalle") or destino or "").strip()
            cb_data.append([
                Paragraph(f"<font color='#888'>{ci.get('descripcion','')}</font>", s_cell),
                Paragraph("—", s_cell_c),
                Paragraph(dest_val, s_cell),
                Paragraph("—", s_cell_c),
            ])
        # total row
        ruta_total = f"{origen.upper()} → {destino.upper()}" if origen and destino else (origen or destino or "")
        cb_data.append([
            Paragraph("<b>TOTAL OFERTA</b>",
                      ps("tot_cb", textColor=white, fontName="Helvetica-Bold",
                         fontSize=10, leading=14, alignment=TA_RIGHT)),
            Paragraph(ruta_total,
                      ps("tot_rt", textColor=white, fontSize=8, leading=12, alignment=TA_CENTER)),
            "",
            Paragraph(f"<b>{_fmt_cop(total_oferta)} COP</b>", s_cell_wr),
        ])
        cb_ts = [
            ("BACKGROUND",    (0, 0), (-1, 0),  NAVY),
            ("VALIGN",        (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING",   (0, 0), (-1, -1), 7),
            ("RIGHTPADDING",  (0, 0), (-1, -1), 7),
            ("TOPPADDING",    (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ("GRID",          (0, 0), (-1, -2), 0.4, BORDER),
            ("BACKGROUND",    (0, -1), (-1, -1), ORANGE),
            ("SPAN",          (0, -1), (2, -1)),
            ("ALIGN",         (3, -1), (3, -1), "RIGHT"),
            ("TOPPADDING",    (0, -1), (-1, -1), 7),
            ("BOTTOMPADDING", (0, -1), (-1, -1), 7),
        ]
        for i in range(1, len(cb_data) - 1):
            cb_ts.append(("BACKGROUND", (0, i), (-1, i), ACCENT if i % 2 == 0 else white))
        eq_t = Table(cb_data, colWidths=cw_cb, repeatRows=1)
        eq_t.setStyle(TableStyle(cb_ts))
        story.append(_section("DETALLE TÉCNICO Y ECONÓMICO", [eq_t]))

    else:
        # ── Standard economic table ───────────────────────────────────────────
        e_hdr = [
            Paragraph("<b>Concepto</b>",                s_cell_w),
            Paragraph("<b>Configuración de Equipo</b>", s_cell_w),
            Paragraph("<b>Cant.</b>",                   s_cell_w),
            Paragraph("<b>Valor</b>",                   s_cell_w),
        ]
        cw_e = [W*0.29, W*0.44, W*0.07, W*0.20]

        if svc["is_multiphase"]:
            LIGHT_BLUE = HexColor("#EBF3FF")
            PHASE_BG   = HexColor("#1E3A8A")
            phase_groups = {}
            no_phase_eqs = []
            for eq in equipos:
                _m = re.search(r"fase\s*(\d+)", eq.get("equipo", "").lower())
                if _m:
                    phase_groups.setdefault(int(_m.group(1)), []).append(eq)
                else:
                    no_phase_eqs.append(eq)

            eq_data   = [e_hdr]
            row_types = ["header"]
            grand_total = 0

            for ph in sorted(phase_groups.keys()):
                phase_total = 0
                eq_data.append([
                    Paragraph(f"<b>FASE {ph}</b>",
                              ps(f"ph{ph}h", fontName="Helvetica-Bold", fontSize=8.5,
                                 textColor=white, leading=12)),
                    "", "", "",
                ])
                row_types.append("phase_hdr")
                for eq in phase_groups[ph]:
                    cant   = int(eq.get("cant", 1) or 1)
                    v_unit = int(eq.get("valor_unit", 0) or 0)
                    sub    = cant * v_unit
                    phase_total += sub
                    grand_total += sub
                    cfg = (eq.get("config") or "").replace("\n", "<br/>")
                    eq_data.append([
                        Paragraph(eq.get("equipo", "") or "", s_cell),
                        Paragraph(cfg, s_cell),
                        Paragraph(str(cant), s_cell_c),
                        Paragraph(f"<b>{_fmt_cop(sub)}</b>", s_cell_r),
                    ])
                    row_types.append("item")
                eq_data.append([
                    Paragraph(f"<b>SUBTOTAL FASE {ph}</b>",
                              ps(f"ph{ph}s", fontName="Helvetica-Bold", fontSize=8,
                                 textColor=NAVY, leading=12, alignment=TA_RIGHT)),
                    "", "",
                    Paragraph(f"<b>{_fmt_cop(phase_total)}</b>",
                              ps(f"ph{ph}v", fontName="Helvetica-Bold", fontSize=8,
                                 textColor=NAVY, leading=12, alignment=TA_RIGHT)),
                ])
                row_types.append("subtotal")

            for eq in no_phase_eqs:
                cant   = int(eq.get("cant", 1) or 1)
                v_unit = int(eq.get("valor_unit", 0) or 0)
                sub    = cant * v_unit
                grand_total += sub
                cfg = (eq.get("config") or "").replace("\n", "<br/>")
                eq_data.append([
                    Paragraph(eq.get("equipo", "") or "", s_cell),
                    Paragraph(cfg, s_cell),
                    Paragraph(str(cant), s_cell_c),
                    Paragraph(f"<b>{_fmt_cop(sub)}</b>", s_cell_r),
                ])
                row_types.append("item")

            total_label = "TOTAL PROYECTO"
            eq_data.append([
                Paragraph(f"<b>{total_label}</b>",
                          ps("tot_lp", textColor=white, fontName="Helvetica-Bold",
                             fontSize=10, leading=14, alignment=TA_RIGHT)),
                "", "",
                Paragraph(f"<b>{_fmt_cop(grand_total)} COP</b>", s_cell_wr),
            ])
            row_types.append("total")

            ts_mp = [
                ("VALIGN",        (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING",   (0, 0), (-1, -1), 7),
                ("RIGHTPADDING",  (0, 0), (-1, -1), 7),
                ("TOPPADDING",    (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                ("GRID",          (0, 0), (-1, -1), 0.4, BORDER),
            ]
            for i, rt in enumerate(row_types):
                if rt == "header":
                    ts_mp.append(("BACKGROUND", (0, i), (-1, i), NAVY))
                elif rt == "phase_hdr":
                    ts_mp.extend([
                        ("BACKGROUND", (0, i), (-1, i), PHASE_BG),
                        ("SPAN",       (0, i), (-1, i)),
                        ("LEFTPADDING",(0, i), (-1, i), 12),
                        ("TOPPADDING", (0, i), (-1, i), 6),
                        ("BOTTOMPADDING", (0, i), (-1, i), 6),
                    ])
                elif rt == "subtotal":
                    ts_mp.extend([
                        ("BACKGROUND", (0, i), (-1, i), LIGHT_BLUE),
                        ("SPAN",       (0, i), (2,  i)),
                        ("ALIGN",      (3, i), (3,  i), "RIGHT"),
                        ("TOPPADDING", (0, i), (-1, i), 6),
                        ("BOTTOMPADDING", (0, i), (-1, i), 6),
                    ])
                elif rt == "total":
                    ts_mp.extend([
                        ("BACKGROUND",    (0, i), (-1, i), ORANGE),
                        ("SPAN",          (0, i), (2,  i)),
                        ("ALIGN",         (0, i), (0,  i), "RIGHT"),
                        ("TOPPADDING",    (0, i), (-1, i), 7),
                        ("BOTTOMPADDING", (0, i), (-1, i), 7),
                    ])
                else:
                    ts_mp.append(("BACKGROUND", (0, i), (-1, i),
                                  ACCENT if i % 2 == 0 else white))
            eq_t = Table(eq_data, colWidths=cw_e, repeatRows=1)
            eq_t.setStyle(TableStyle(ts_mp))

        else:
            eq_data = [e_hdr]
            total_oferta = 0
            for eq in equipos:
                cant   = int(eq.get("cant", 1) or 1)
                v_unit = int(eq.get("valor_unit", 0) or 0)
                sub    = cant * v_unit
                total_oferta += sub
                cfg = (eq.get("config") or "").replace("\n", "<br/>")
                eq_data.append([
                    Paragraph(eq.get("equipo", "") or "", s_cell),
                    Paragraph(cfg, s_cell),
                    Paragraph(str(cant), s_cell_c),
                    Paragraph(f"<b>{_fmt_cop(sub)}</b>", s_cell_r),
                ])
            eq_data.append([
                Paragraph("<b>TOTAL OFERTA</b>",
                          ps("tot_l", textColor=white, fontName="Helvetica-Bold",
                             fontSize=10, leading=14, alignment=TA_RIGHT)),
                "", "",
                Paragraph(f"<b>{_fmt_cop(total_oferta)} COP</b>", s_cell_wr),
            ])
            eq_t = Table(eq_data, colWidths=cw_e, repeatRows=1)
            eq_t.setStyle(_eq_table_style(eq_data, 2))

        story.append(_section("PROPUESTA ECONÓMICA", [eq_t]))

    # ── Stand-by table ────────────────────────────────────────────────────────
    if equipos:
        sb_hdr = [
            Paragraph("<b>Equipo</b>",                       s_cell_w),
            Paragraph("<b>Tiempo libre cargue</b>",          s_cell_w),
            Paragraph("<b>Tiempo libre descargue</b>",       s_cell_w),
            Paragraph("<b>Stand-By (por día)</b>",      s_cell_w),
        ]
        sb_data = [sb_hdr]
        for eq in equipos:
            sb_rate, sb_lc, sb_ld = _standby_for_equipo(
                eq.get("equipo", ""), eq.get("config", "")
            )
            sb_data.append([
                Paragraph(eq.get("equipo", "") or "", s_cell),
                Paragraph(sb_lc,   s_cell_c),
                Paragraph(sb_ld,   s_cell_c),
                Paragraph(f"<b>{sb_rate}</b>", s_cell_r),
            ])
        sb_ts = [
            ("BACKGROUND",    (0, 0), (-1, 0),  NAVY),
            ("VALIGN",        (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING",   (0, 0), (-1, -1), 7),
            ("RIGHTPADDING",  (0, 0), (-1, -1), 7),
            ("TOPPADDING",    (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ("GRID",          (0, 0), (-1, -1), 0.4, BORDER),
        ]
        for i in range(1, len(sb_data)):
            sb_ts.append(("BACKGROUND", (0, i), (-1, i), ACCENT if i % 2 == 0 else white))
        sb_t = Table(sb_data, colWidths=[W*0.34, W*0.22, W*0.22, W*0.22], repeatRows=1)
        sb_t.setStyle(TableStyle(sb_ts))
        sb_note = Paragraph(
            "* Las horas adicionales serán cobradas proporcionalmente según tarifa establecida."
            + (" El cobro del equipo de izaje inicia desde la llegada al sitio designado."
               if svc["has_izaje"] else ""),
            ps("sb_note", fontSize=7.5, leading=11, textColor=MED)
        )
        story.append(_section("STAND-BY", [sb_t, SP(4), sb_note]))

    # ── Izaje conditions ──────────────────────────────────────────────────────
    if svc["has_izaje"] and izaje_notas:
        story.append(_section("CONDICIONES TÉCNICAS DE IZAJE",
                               [note_para(n) for n in izaje_notas]))

    # ── Other technical notes ─────────────────────────────────────────────────
    if other_notas:
        story.append(_section("NOTAS TÉCNICAS DE OPERACIÓN",
                               [note_para(n) for n in other_notas]))

    # ── Commercial conditions ─────────────────────────────────────────────────
    cond_rows = [
        ("Forma de pago",   forma_pago),
        ("Póliza de carga", poliza_carga),
        ("Póliza RC",       poliza_rc),
        ("Resolución",      resolucion),
    ]
    cond_left  = [
        [Paragraph(f"<b>{lbl}</b>", ps("cl", fontName="Helvetica-Bold", fontSize=8,
                                        textColor=NAVY, leading=12)),
         Paragraph(val, ps("cv", fontSize=8, leading=12, textColor=MED))]
        for lbl, val in cond_rows
    ]
    cond_t = Table(cond_left, colWidths=[W*0.30, W*0.70])
    cond_ts = [
        ("VALIGN",        (0, 0), (-1, -1), "TOP"),
        ("TOPPADDING",    (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("LEFTPADDING",   (0, 0), (-1, -1), 8),
        ("RIGHTPADDING",  (0, 0), (-1, -1), 8),
        ("GRID",          (0, 0), (-1, -1), 0.4, BORDER),
    ]
    for i in range(len(cond_left)):
        cond_ts.append(("BACKGROUND", (0, i), (0, i), FGRAY))
        cond_ts.append(("BACKGROUND", (1, i), (1, i), ACCENT if i % 2 == 0 else white))
    cond_t.setStyle(TableStyle(cond_ts))
    story.append(_section("CONDICIONES COMERCIALES", [cond_t]))

    # ── Exclusions ────────────────────────────────────────────────────────────
    excls = [e.strip() for e in excl_raw.split("\n") if e.strip()]
    if excls:
        story.append(_section("EXCLUSIONES", [note_para(e) for e in excls]))

    # ── Signature block ───────────────────────────────────────────────────────
    story.append(SP(4))
    story.append(HRFlowable(width=W, color=BORDER, thickness=0.5))
    story.append(SP(10))
    # Two-column: each cell is a single Paragraph combining multiple lines via <br/>
    left_txt = (
        f"<b>{comercial}</b><br/>"
        f"<font color='#E8601C'><b>{cargo_str}</b></font><br/>"
        f"<font size='8'>BOOM Logistics Colombia S.A.S.</font><br/>"
        f"<font size='8' color='#5A6373'>{email_com}</font>"
    )
    right_txt = ""
    sig_t = Table(
        [[Paragraph(left_txt,  ps("sig_l", fontSize=9, leading=14, textColor=NAVY)),
          Paragraph(right_txt, ps("sig_r", fontSize=8.5, leading=13, textColor=MED))]],
        colWidths=[W * 0.48, W * 0.52],
    )
    sig_t.setStyle(TableStyle([
        ("VALIGN",       (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING",  (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING",   (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING",(0, 0), (-1, -1), 0),
    ]))
    story.append(sig_t)

    doc.build(story,
              onFirstPage=_page_footer,
              onLaterPages=_page_footer)
    return buf.getvalue()


def _extraer_info(texto: str) -> dict:
    result = {}
    tl = texto.lower()
    m = re.search(r"[\w.\-]+@[\w.\-]+\.\w+", texto)
    if m:
        result["email_cliente"] = m.group(0)
    for pat in [
        r"(?:empresa|cliente|para|de|señores?)[:\s]+([A-ZÁÉÍÓÚÑ][A-Za-záéíóúñ\s&.,]+?(?:S\.A\.S?\.?|LTDA\.?|S\.A\.)?)",
        r"^([A-ZÁÉÍÓÚÑ][A-Za-záéíóúñ\s]{4,35})\s*[\n,]",
    ]:
        m2 = re.search(pat, texto, re.IGNORECASE | re.MULTILINE)
        if m2:
            result["cliente"] = m2.group(1).strip().rstrip(",.")
            break
    for pat in [
        r"(?:desde|origen|salida)[:\s]+([A-Za-záéíóúñ\s]+?)(?:\s+hasta|\s+a\s|\s+hacia|\.|,|\n)",
        r"(?:puerto de|ciudad de)\s+([A-Za-záéíóúñ\s]+?)(?:\s+a\s|\.|,|\n)",
    ]:
        m3 = re.search(pat, texto, re.IGNORECASE)
        if m3:
            result["origen"] = m3.group(1).strip()
            break
    for pat in [r"(?:hasta|destino|hacia|a)\s+([A-Za-záéíóúñ\s,]+?)(?:\.|,|\n|$)"]:
        m4 = re.search(pat, texto, re.IGNORECASE)
        if m4:
            v = m4.group(1).strip()
            if len(v) > 2:
                result["destino"] = v
            break
    if any(x in tl for x in ["izaje", "grúa", "grua", "izamiento", "montaje"]):
        result["tipo"] = "SPOT MIXTO" if "transporte" in tl else "SPOT IZAJE"
    elif any(x in tl for x in ["transporte", "contenedor", "carga", "flete"]):
        result["tipo"] = "SPOT TRANSPORTE"
    frases = [f.strip() for f in re.split(r"[.\n]", texto) if len(f.strip()) > 25]
    if frases:
        result["descripcion"] = frases[0][:220]
    return result


# ── DB init ───────────────────────────────────────────────────────────────────
def _ensure_db():
    try:
        admin = pgdb.connect(host=DB_HOST, port=DB_PORT, database="postgres",
                              user=DB_USER, password=DB_PASSWORD)
        admin.autocommit = True
        cur = admin.cursor()
        cur.execute("SELECT 1 FROM pg_database WHERE datname = %s", (DB_NAME,))
        if not cur.fetchone():
            cur.execute(f'CREATE DATABASE "{DB_NAME}"')
            print(f"[DB] Base de datos '{DB_NAME}' creada.")
        admin.close()
    except Exception as e:
        print(f"[DB] Advertencia al crear BD: {e}")
    try:
        conn = pgdb.connect(host=DB_HOST, port=DB_PORT, database=DB_NAME,
                             user=DB_USER, password=DB_PASSWORD)
        conn.autocommit = True
        cur = conn.cursor()
        cur.execute("""
            CREATE TABLE IF NOT EXISTS ofertas (
                id bigint generated always as identity primary key,
                num text unique not null,
                mes text, fecha date, cliente text,
                realizada text, formalizada text, unidad text, tipo text,
                valor bigint default 0, estado text default 'ENVIADO',
                respuesta text, facturacion text,
                general text, seguimiento text,
                mes_aceptado text, fecha_facturacion date,
                valor_facturado bigint, no_factura text,
                created_at timestamptz default now()
            )
        """)
        # Migraciones: agrega columnas si la tabla ya existía sin ellas
        cur.execute("ALTER TABLE ofertas ADD COLUMN IF NOT EXISTS facturacion text")
        cur.execute("ALTER TABLE ofertas ADD COLUMN IF NOT EXISTS sector text")
        cur.execute("ALTER TABLE ofertas ADD COLUMN IF NOT EXISTS pdf_data jsonb")
        cur.execute("ALTER TABLE ofertas ADD COLUMN IF NOT EXISTS costo_proyecto bigint DEFAULT NULL")
        # Anulación (ISO 9001 · trazabilidad): la oferta conserva su número,
        # no se borra ni se reutiliza el consecutivo. Queda motivo, quién y cuándo.
        cur.execute("ALTER TABLE ofertas ADD COLUMN IF NOT EXISTS anulada boolean DEFAULT false")
        cur.execute("ALTER TABLE ofertas ADD COLUMN IF NOT EXISTS anulada_motivo text")
        cur.execute("ALTER TABLE ofertas ADD COLUMN IF NOT EXISTS anulada_por text")
        cur.execute("ALTER TABLE ofertas ADD COLUMN IF NOT EXISTS anulada_fecha timestamptz")
        # Estrellita de seguimiento (Control → Acciones): ofertas a las que el
        # equipo comercial les tiene buen pronóstico y quiere hacerles seguimiento.
        cur.execute("ALTER TABLE ofertas ADD COLUMN IF NOT EXISTS estrella boolean DEFAULT false")
        cur.execute("ALTER TABLE ofertas ADD COLUMN IF NOT EXISTS estrella_por text")
        cur.execute("ALTER TABLE ofertas ADD COLUMN IF NOT EXISTS estrella_fecha timestamptz")
        # Ofertas de PRUEBA: no gastan consecutivo real ni afectan la numeración
        cur.execute("ALTER TABLE ofertas ADD COLUMN IF NOT EXISTS es_prueba boolean DEFAULT false")
        # Fecha en que la oferta se marcó ACEPTADA. Sirve para que el módulo de
        # Aprobadas ordene lo último aceptado ARRIBA (sin cambiar el número).
        cur.execute("ALTER TABLE ofertas ADD COLUMN IF NOT EXISTS aceptada_fecha timestamptz")
        # Aprobacion PARCIAL: el cliente autoriza solo una parte de la oferta al notificar.
        # valor = total cotizado ; valor_aprobado = lo realmente autorizado (<= valor).
        cur.execute("ALTER TABLE ofertas ADD COLUMN IF NOT EXISTS valor_aprobado bigint DEFAULT NULL")
        # Correo de INICIO DE SERVICIO: 'preparado' (se armó el .eml) o 'enviado'
        # (la persona confirmó que lo envió desde Outlook), quién y cuándo.
        cur.execute("ALTER TABLE ofertas ADD COLUMN IF NOT EXISTS correo_inicio_estado text")
        cur.execute("ALTER TABLE ofertas ADD COLUMN IF NOT EXISTS correo_inicio_por text")
        cur.execute("ALTER TABLE ofertas ADD COLUMN IF NOT EXISTS correo_inicio_fecha timestamptz")
        # Moneda de la oferta (COP por defecto). Las ofertas en USD ya no se muestran
        # ni se suman como si fueran pesos en el Control.
        cur.execute("ALTER TABLE ofertas ADD COLUMN IF NOT EXISTS moneda text DEFAULT 'COP'")
        # Packing List adjunto por oferta (Excel u otro archivo). Para ofertas muy
        # extensas se anexa el packing list en vez de listarlo dentro de la cotización.
        cur.execute("""
            CREATE TABLE IF NOT EXISTS oferta_packing (
                oferta_id  bigint PRIMARY KEY,
                nombre     text,
                mime       text,
                contenido  text,
                updated_by text,
                updated_at timestamptz DEFAULT now()
            )
        """)

        # ── Corrección de cliente: SOE 360 → GECOLSA (SOLO lo facturado) ──────
        # La ÚNICA fuente válida para decir que una oferta es GECOLSA es la
        # facturación de Vulcano al cliente "GENERAL DE EQUIPOS DE COLOMBIA SA"
        # (NIT 860002576). Según Vulcano, las facturas GECOLSA apuntan a:
        #   BLCE3888/3889 → 26-0941 ; BLCE3925 → 26-1014 ; BLCE3926 → 26-1076
        # Por eso GECOLSA son EXACTAMENTE esas 3 ofertas. El resto de las que
        # figuran como "SOE 360" se dejan como estaban (SOE 360 es su cliente).
        cur.execute("UPDATE ofertas SET cliente='GECOLSA' WHERE num IN ('260941','261014','261076') AND cliente <> 'GECOLSA'")
        # One-time: revertir la sobre-corrección previa (commit 84e6ecf marcó 10
        # ofertas como GECOLSA; solo 26-1076 era correcta). Guardado con marca
        # para NO pisar cambios manuales que Natalia haga después.
        cur.execute("CREATE TABLE IF NOT EXISTS app_migraciones (clave text primary key, aplicada_en timestamptz default now())")
        cur.execute("SELECT 1 FROM app_migraciones WHERE clave='soe360_revert_v1'")
        if not cur.fetchone():
            _revert = ('260933', '260942', '260342', '260559', '260816',
                       '260817', '260814', '261067', '260943')
            _phr = ",".join(["%s"] * len(_revert))
            cur.execute(
                f"UPDATE ofertas SET cliente='SOE 360' WHERE num IN ({_phr}) AND cliente='GECOLSA'",
                _revert)
            cur.execute("INSERT INTO app_migraciones (clave) VALUES ('soe360_revert_v1')")

        # ── Unificación DHL → DHL GLOBAL FORWARDING ───────────────────────────
        # Natalia: "todo lo de DHL" es el mismo cliente. Renombramos TODAS las
        # variantes (DHL, DHL GF, DHL GLOBAL FORWARDING SAS, etc.) en todas las
        # tablas con columna 'cliente' y fusionamos el catálogo en una sola fila.
        # Lo nuevo/editado ya se normaliza en _canon_cliente (prefijo "DHL").
        cur.execute("SELECT 1 FROM app_migraciones WHERE clave='dhl_unificar_v1'")
        if not cur.fetchone():
            for _t in ("ofertas", "ofertas_2025", "contratos", "facturacion_cat",
                       "notificaciones", "osi", "vulcano_facturas"):
                try:
                    cur.execute(
                        f"UPDATE {_t} SET cliente='DHL GLOBAL FORWARDING' "
                        f"WHERE UPPER(cliente) LIKE 'DHL%%' AND cliente <> 'DHL GLOBAL FORWARDING'")
                except Exception as _e:
                    print(f"[DHL] no se pudo normalizar {_t}: {_e}")
            # Catálogo de clientes: deja UNA sola fila DHL (conserva la que tenga NIT).
            try:
                cur.execute("SELECT id, nit FROM clientes WHERE UPPER(nombre_corto) LIKE 'DHL%' ORDER BY id")
                _rows = cur.fetchall()
                if _rows:
                    _con_nit = [r[0] for r in _rows if (r[1] or '').strip()]
                    _keep = _con_nit[0] if _con_nit else _rows[0][0]
                    # Borra primero las variantes sobrantes para no chocar con el
                    # índice único al renombrar la fila que se conserva.
                    for _r in _rows:
                        if _r[0] != _keep:
                            cur.execute("DELETE FROM clientes WHERE id=%s", (_r[0],))
                    cur.execute("UPDATE clientes SET nombre_corto='DHL GLOBAL FORWARDING' WHERE id=%s", (_keep,))
            except Exception as _e:
                print(f"[DHL] no se pudo fusionar el catálogo: {_e}")
            cur.execute("INSERT INTO app_migraciones (clave) VALUES ('dhl_unificar_v1')")

        # ── Corrección puntual: intercambio Komatsu 261243 ↔ DHL 261244 ───────
        # 2026-09-17: al crear dos ofertas casi al tiempo (Willington/Natalia),
        # los números quedaron cruzados. A DHL ya se le enviaron 261242 y 261243,
        # así que 261243 le pertenece a DHL ante el cliente; pero en Control quedó
        # como KOMATSU, y la DHL de $35M en 261244. Se intercambian para dejar
        # 261243=DHL (como lo recibió el cliente) y KOMATSU en 261244.
        # SOLO se aplica si el estado coincide EXACTAMENTE con lo esperado
        # (número + cliente + valor); si no, no toca nada. El PDF impreso se
        # autocorrige al descargar desde Control (_forzar_ref_en_html).
        cur.execute("SELECT 1 FROM app_migraciones WHERE clave='swap_komatsu_dhl_20260917_v1'")
        if not cur.fetchone():
            try:
                cur.execute("SELECT id FROM ofertas WHERE num='261243' AND UPPER(cliente) LIKE 'KOMATSU%%' AND valor=40000000 AND NOT COALESCE(anulada,false)")
                _kom = cur.fetchone()
                cur.execute("SELECT id FROM ofertas WHERE num='261244' AND UPPER(cliente) LIKE 'DHL%%' AND valor=35000000 AND NOT COALESCE(anulada,false)")
                _dhl = cur.fetchone()
                if _kom and _dhl:
                    _kid, _did = _kom[0], _dhl[0]
                    # Intercambio vía número temporal para no violar el índice único.
                    cur.execute("UPDATE ofertas SET num='900000243' WHERE id=%s", (_kid,))
                    cur.execute("UPDATE ofertas SET num='261243', pdf_data=jsonb_set(COALESCE(pdf_data,'{}'::jsonb),'{ref}',to_jsonb('261243'::text)) WHERE id=%s", (_did,))
                    cur.execute("UPDATE ofertas SET num='261244', pdf_data=jsonb_set(COALESCE(pdf_data,'{}'::jsonb),'{ref}',to_jsonb('261244'::text)) WHERE id=%s", (_kid,))
                    cur.execute("INSERT INTO app_migraciones (clave) VALUES ('swap_komatsu_dhl_20260917_v1')")
                    print("[SWAP] Komatsu<->DHL 261243/261244 aplicado")
                else:
                    print("[SWAP] estado no coincide con lo esperado; no se cambió nada (reintenta en el próximo deploy)")
            except Exception as _e:
                print(f"[SWAP] error, no se aplicó: {_e}")

        # ── CANDADO DE CONSECUTIVO ────────────────────────────────────────────
        # Evita que dos ofertas ACTIVAS compartan el mismo número (bug de
        # consecutivo duplicado). Tiene dos partes idempotentes:
        #   1) Resolver duplicados que ya existan: entre ofertas activas (no
        #      prueba, no anulada) con el MISMO número, se conserva la MÁS
        #      ANTIGUA (menor id) y se ANULAN las más nuevas (que son las que se
        #      crearon por accidente al chocar el consecutivo). Anular es
        #      reversible y conserva la trazabilidad (ISO 9001): el número no se
        #      borra ni se reutiliza.
        #   2) Crear un índice ÚNICO parcial para que la base RECHACE de raíz un
        #      segundo registro activo con el mismo número. Las ofertas de prueba
        #      y las anuladas quedan por fuera del candado (sí pueden repetir).
        try:
            cur.execute("""
                SELECT CAST(num AS INTEGER) AS n, array_agg(id ORDER BY id) AS ids
                  FROM ofertas
                 WHERE NOT COALESCE(es_prueba, false)
                   AND NOT COALESCE(anulada, false)
                   AND num ~ '^[0-9]+$'
                 GROUP BY CAST(num AS INTEGER)
                HAVING COUNT(*) > 1
            """)
            _dups = cur.fetchall() or []
            for _fila in _dups:
                _n = _fila[0]
                _ids = list(_fila[1] or [])
                _conservar = _ids[0]      # la más antigua queda vigente
                _anular = _ids[1:]        # las más nuevas se anulan
                for _oid in _anular:
                    cur.execute("""
                        UPDATE ofertas
                           SET anulada = true, estado = 'ANULADA',
                               anulada_motivo = COALESCE(anulada_motivo,
                                   'Consecutivo duplicado: el número ya estaba asignado a otra oferta.'),
                               anulada_por = COALESCE(anulada_por, 'Sistema'),
                               anulada_fecha = COALESCE(anulada_fecha, now())
                         WHERE id = %s
                    """, (_oid,))
                    try:
                        cur.execute("""
                            INSERT INTO oferta_historial
                                (oferta_id, oferta_num, campo, valor_ant, valor_nuevo, usuario)
                            VALUES (%s, %s, 'ANULACIÓN', 'VIGENTE',
                                    'ANULADA — consecutivo duplicado (saneamiento de integridad)', 'Sistema')
                        """, (_oid, str(_n)))
                    except Exception:
                        pass
                print(f"[DB][consecutivo] Duplicado {_n}: se conserva id={_conservar}, "
                      f"se anula(n) id={_anular}")
            if not _dups:
                print("[DB][consecutivo] Sin duplicados de consecutivo.")
        except Exception as e:
            print(f"[DB][consecutivo] No se pudieron resolver duplicados: {e}")
        try:
            cur.execute("""
                CREATE UNIQUE INDEX IF NOT EXISTS ofertas_num_activo_uidx
                    ON ofertas (CAST(num AS INTEGER))
                 WHERE NOT COALESCE(es_prueba, false)
                   AND NOT COALESCE(anulada, false)
            """)
            print("[DB][consecutivo] Candado de consecutivo activo listo.")
        except Exception as e:
            print(f"[DB][consecutivo] No se pudo crear el candado: {e}")

        # ── CORRECCIÓN PUNTUAL Y AUTO-SANADORA: el 261161 pertenece a TRANSBORDER ──
        # El consecutivo 261161 es de TRANSBORDER (COTECMAR Mamonal → Puerto
        # Cartagena, $13.600.000 COP). Otras ofertas (p. ej. CONTINENTAL GOLD) lo
        # tomaron por error. Reglas:
        #   1) Si existe la fila de TRANSBORDER → esa queda ACTIVA, las demás anuladas.
        #   2) Si NO existe TRANSBORDER → NUNCA dejar el 261161 sin oferta activa:
        #      se reactiva una sola fila (para que no "desaparezca" el número).
        # El índice único parcial exige que quede EXACTAMENTE una activa. Es idempotente.
        try:
            cur.execute("""
                SELECT id, COALESCE(cliente,'') AS cliente, COALESCE(anulada,false) AS anulada
                  FROM ofertas
                 WHERE num ~ '^[0-9]+$' AND CAST(num AS INTEGER) = 261161
                 ORDER BY id
            """)
            _r261161 = cur.fetchall() or []
            if _r261161:
                _tb = [x for x in _r261161 if str(x[1]).strip().upper().startswith("TRANSBORDER")]
                if _tb:
                    _keep = _tb[0][0]          # preferimos la de TRANSBORDER
                    _motivo = "Consecutivo duplicado: el 261161 pertenece a TRANSBORDER."
                else:
                    # No hay TRANSBORDER: conservamos UNA para no borrar el número.
                    # Preferimos una ya activa; si todas están anuladas, la más reciente.
                    _activas = [x for x in _r261161 if not x[2]]
                    _keep = (_activas[-1][0] if _activas else _r261161[-1][0])
                    _motivo = "Consecutivo duplicado 261161: se conserva una sola oferta activa."
                # 1) Anular todas las demás (libera el candado único).
                for _x in _r261161:
                    if _x[0] != _keep and not _x[2]:
                        cur.execute("""
                            UPDATE ofertas
                               SET anulada = true, estado = 'ANULADA',
                                   anulada_motivo = %s,
                                   anulada_por = 'Sistema', anulada_fecha = now()
                             WHERE id = %s
                        """, (_motivo, _x[0]))
                        print(f"[DB][261161] Anulada id={_x[0]} cliente='{_x[1]}'.")
                # 2) Reactivar SIEMPRE la que conservamos (nunca queda anulada).
                cur.execute("""
                    UPDATE ofertas
                       SET anulada = false,
                           estado = CASE WHEN estado = 'ANULADA' THEN 'ENVIADO' ELSE estado END,
                           anulada_motivo = NULL, anulada_por = NULL, anulada_fecha = NULL
                     WHERE id = %s
                """, (_keep,))
                print(f"[DB][261161] OK: activa id={_keep} (TRANSBORDER preferida).")
            else:
                print("[DB][261161] No existe ninguna fila 261161; nada que corregir.")
        except Exception as e:
            print(f"[DB][261161] No se pudo corregir: {e}")

        print("[DB] Tabla 'ofertas' lista.")

        # Tabla SEPARADA para las ofertas 2025 (histórico facturado).
        # No se mezcla con 'ofertas' (2026) para no afectar la operación viva.
        cur.execute("""
            CREATE TABLE IF NOT EXISTS ofertas_2025 (
                id bigint generated always as identity primary key,
                num text unique not null,
                num_orig text,
                mes text,
                cliente text,
                responsable text,
                descripcion text,
                valor_facturado bigint DEFAULT 0,
                no_factura text,
                fecha_facturacion date,
                seguimiento text DEFAULT 'Facturada',
                created_at timestamptz DEFAULT now()
            )
        """)
        print("[DB] Tabla 'ofertas_2025' lista.")

        # Tabla SEPARADA para los contratos (facturas sin número de oferta),
        # agrupados por cliente. Fuente: hoja "Facturación".
        cur.execute("""
            CREATE TABLE IF NOT EXISTS contratos (
                id bigint generated always as identity primary key,
                cliente text unique not null,
                valor_facturado bigint DEFAULT 0,
                n_facturas int DEFAULT 0,
                no_factura text,
                fecha_facturacion date,
                created_at timestamptz DEFAULT now()
            )
        """)
        print("[DB] Tabla 'contratos' lista.")

        # Facturas SIN número de oferta, categorizadas y agrupadas por cliente:
        # CONTRATO / 2025_ANO_PASADO / OTROS. Reemplaza el uso de 'contratos'.
        cur.execute("""
            CREATE TABLE IF NOT EXISTS facturacion_cat (
                id bigint generated always as identity primary key,
                categoria text NOT NULL,
                cliente text NOT NULL,
                valor_facturado bigint DEFAULT 0,
                n_facturas int DEFAULT 0,
                no_factura text,
                fecha_facturacion date,
                created_at timestamptz DEFAULT now(),
                UNIQUE (categoria, cliente)
            )
        """)
        print("[DB] Tabla 'facturacion_cat' lista.")

        # Catálogo maestro de CLIENTES: fuente única de verdad para el nombre
        # con el que se guardan las ofertas. Evita duplicados/errores de tipeo
        # (auditoría "cero errores"). 'nombre_corto' es el nombre comercial que
        # se muestra y se guarda en ofertas.cliente; razon_social + nit son los
        # datos oficiales (hoja Facturación).
        cur.execute("""
            CREATE TABLE IF NOT EXISTS clientes (
                id bigint generated always as identity primary key,
                nombre_corto text unique not null,
                razon_social text,
                nit text,
                activo boolean not null default true,
                created_at timestamptz DEFAULT now()
            )
        """)
        # Índice único case-insensitive para que "Tiba" y "TIBA" no coexistan.
        cur.execute("""
            CREATE UNIQUE INDEX IF NOT EXISTS clientes_nombre_lower_idx
            ON clientes (lower(nombre_corto))
        """)
        # Semilla idempotente: todo cliente que ya exista en ofertas queda en el
        # catálogo. Así el selector siempre tiene la lista real y unificada.
        cur.execute("""
            INSERT INTO clientes (nombre_corto)
            SELECT DISTINCT TRIM(cliente) FROM ofertas
            WHERE cliente IS NOT NULL AND TRIM(cliente) <> ''
            ON CONFLICT DO NOTHING
        """)
        print("[DB] Tabla 'clientes' lista y sembrada.")

        # Tabla ESPEJO de la facturación real de VULCANO (sistema externo donde
        # Natalia factura). Se llena importando el Excel que ella descarga de
        # Vulcano. 'excluida' marca las facturas que NO cuentan al total real
        # (p. ej. las que contabilidad marca en amarillo). Fuente autoritativa
        # para conciliar el total de la app contra contabilidad ("cero errores").
        cur.execute("""
            CREATE TABLE IF NOT EXISTS vulcano_facturas (
                id bigint generated always as identity primary key,
                factura text unique not null,
                fecha date,
                mes text,
                anio text,
                estado text,
                nit text,
                cliente text,
                subtotal bigint DEFAULT 0,
                total bigint DEFAULT 0,
                valor_pagado bigint DEFAULT 0,
                saldo bigint DEFAULT 0,
                excluida boolean not null default false,
                importado_at timestamptz DEFAULT now()
            )
        """)
        # Migración: N° de oferta y clasificación de origen (2026/2025/CONTRATO)
        # para el panel de Proyección (Bloque 1 "Facturado real").
        cur.execute("ALTER TABLE vulcano_facturas ADD COLUMN IF NOT EXISTS oferta_ref text")
        cur.execute("ALTER TABLE vulcano_facturas ADD COLUMN IF NOT EXISTS clase text")
        print("[DB] Tabla 'vulcano_facturas' lista.")

        # Contratos: pendiente por facturar (Bloque 3 de la Proyección).
        # Líneas manuales que digita Natalia cuando proyectos confirma un
        # servicio de contrato por WhatsApp y Vulcano aún no lo factura.
        cur.execute("""
            CREATE TABLE IF NOT EXISTS contratos_pendientes (
                id bigserial primary key,
                cliente text NOT NULL,
                descripcion text,
                valor bigint NOT NULL DEFAULT 0,
                mes text,
                estado text NOT NULL DEFAULT 'CONFIRMADO',
                oferta_ref text,
                creado_por text,
                created_at timestamptz DEFAULT now(),
                updated_at timestamptz DEFAULT now()
            )
        """)
        print("[DB] Tabla 'contratos_pendientes' lista.")

        # Presupuesto / META mensual de facturación por año. Fuente: Natalia.
        # Sirve para medir el % de cumplimiento (facturado real vs meta).
        cur.execute("""
            CREATE TABLE IF NOT EXISTS presupuesto (
                id bigint generated always as identity primary key,
                anio int NOT NULL,
                mes text NOT NULL,
                monto bigint NOT NULL DEFAULT 0,
                UNIQUE (anio, mes)
            )
        """)
        # Semilla idempotente del presupuesto 2026 (no pisa ediciones posteriores).
        _presu_2026 = [
            ("ENERO", 1250000000), ("FEBRERO", 1450000000), ("MARZO", 1550000000),
            ("ABRIL", 1650000000), ("MAYO", 1850000000), ("JUNIO", 1900000000),
            ("JULIO", 1850000000), ("AGOSTO", 1800000000), ("SEPTIEMBRE", 1600000000),
            ("OCTUBRE", 1650000000), ("NOVIEMBRE", 1450000000), ("DICIEMBRE", 1500000000),
        ]
        for _m, _v in _presu_2026:
            cur.execute("""
                INSERT INTO presupuesto (anio, mes, monto) VALUES (2026, %s, %s)
                ON CONFLICT (anio, mes) DO NOTHING
            """, (_m, _v))
        print("[DB] Tabla 'presupuesto' lista y sembrada (2026).")

        cur.execute("""
            CREATE TABLE IF NOT EXISTS usuarios (
                id        bigserial primary key,
                username  varchar(50) unique not null,
                nombre    varchar(100) not null,
                password_hash text not null,
                rol       varchar(20) not null default 'viewer',
                activo    boolean not null default true,
                creado_en timestamptz default now()
            )
        """)
        _admin_hash = _hash_pw("Boom2025*")
        cur.execute("""
            INSERT INTO usuarios (username, nombre, password_hash, rol)
            VALUES ('admin', 'Administrador', %s, 'admin')
            ON CONFLICT (username) DO NOTHING
        """, (_admin_hash,))
        # Migración: área en usuarios
        cur.execute("ALTER TABLE usuarios ADD COLUMN IF NOT EXISTS area varchar(60)")
        cur.execute("ALTER TABLE usuarios ADD COLUMN IF NOT EXISTS modulos text[] DEFAULT '{}'::text[]")

        cur.execute("""
            CREATE TABLE IF NOT EXISTS areas (
                id        bigserial primary key,
                nombre    varchar(100) unique not null,
                descripcion text,
                icono     varchar(10) default '🏢',
                activo    boolean not null default true,
                created_at timestamptz default now()
            )
        """)
        cur.execute("""
            INSERT INTO areas (nombre, descripcion, icono)
            VALUES ('Comercial', 'Área comercial — gestión de ofertas', '💼')
            ON CONFLICT (nombre) DO NOTHING
        """)

        cur.execute("""
            CREATE TABLE IF NOT EXISTS area_permisos (
                area_id   bigint references areas(id) on delete cascade,
                modulo    varchar(50) not null,
                activo    boolean not null default true,
                primary key (area_id, modulo)
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS notificaciones (
                id          bigserial primary key,
                oferta_id   bigint,
                oferta_num  text,
                cliente     text,
                origen      text,
                destino     text,
                valor       bigint default 0,
                leida       boolean default false,
                created_at  timestamptz default now()
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS osi (
                id           bigserial primary key,
                numero_osi   text unique not null,
                oferta_id    bigint,
                oferta_num   text,
                fecha        date default current_date,
                responsable  text,
                equipo       text,
                cliente      text,
                origen       text,
                destino      text,
                valor        bigint default 0,
                estado       text default 'PROGRAMADO',
                notas        text,
                created_at   timestamptz default now()
            )
        """)
        # Feature 3: OSI nuevas columnas
        cur.execute("ALTER TABLE osi ADD COLUMN IF NOT EXISTS fecha_despacho date")
        cur.execute("ALTER TABLE osi ADD COLUMN IF NOT EXISTS conductor text")
        cur.execute("ALTER TABLE osi ADD COLUMN IF NOT EXISTS placa text")
        cur.execute("ALTER TABLE osi ADD COLUMN IF NOT EXISTS observaciones text")
        # Estado de la OSI alineado 1:1 al "seguimiento" de la oferta (un solo idioma):
        # Por ejecutar / En ejecución / Ejecutado / Cancelado. Así, cuando Operaciones
        # mueve la OSI, la oferta casada se sincroniza sola. Migra los valores viejos.
        cur.execute("ALTER TABLE osi ALTER COLUMN estado SET DEFAULT 'Por ejecutar'")
        cur.execute("UPDATE osi SET estado='Por ejecutar' WHERE estado='PROGRAMADO'")
        cur.execute("UPDATE osi SET estado='En ejecución' WHERE estado IN ('EN EJECUCIÓN','EN EJECUCION')")
        cur.execute("UPDATE osi SET estado='Ejecutado'    WHERE estado IN ('COMPLETADO','EJECUTADO')")
        cur.execute("UPDATE osi SET estado='Cancelado'    WHERE estado IN ('CANCELADO','CANCELADA')")
        # Integración con el Panel de Operación (2026-12-10): la OSI que llega del
        # Panel se casa por su id de servicio; la bandeja de salida guarda los avisos.
        cur.execute("ALTER TABLE osi ADD COLUMN IF NOT EXISTS panel_servicio_id text")
        cur.execute("CREATE UNIQUE INDEX IF NOT EXISTS osi_panel_servicio_uq ON osi (panel_servicio_id) WHERE panel_servicio_id IS NOT NULL")
        cur.execute("""
            CREATE TABLE IF NOT EXISTS panel_envios (
                id           bigserial primary key,
                oferta_num   text,
                accion       text,
                payload      jsonb,
                intentos     int default 0,
                ultimo_error text,
                proximo      timestamptz,
                creado       timestamptz default now(),
                enviado      timestamptz
            )
        """)
        cur.execute("CREATE INDEX IF NOT EXISTS panel_envios_pend ON panel_envios (id) WHERE enviado IS NULL")

        # Catálogo Líder ↔ Cliente (Operaciones): qué líder atiende a qué cliente.
        # Se usa para autosugerir el líder al crear la OSI. En cada arranque se
        # asegura la lista base con ON CONFLICT DO NOTHING: así se agregan clientes
        # NUEVOS que sumemos aquí, pero NUNCA se pisa una reasignación que Natalia
        # haya hecho después desde la app (el DO NOTHING respeta lo ya existente).
        cur.execute("""
            CREATE TABLE IF NOT EXISTS lider_cliente (
                id          bigserial primary key,
                cliente_key text unique not null,
                lider       text not null,
                created_at  timestamptz default now()
            )
        """)
        _seed_lc = {
            "Sergio Pérez":   ["CRANE", "FCL", "CEVA", "SSAB", "REDGAMA", "GAMALOG", "BDP"],
            "Yennifer Balza": ["TIBA", "TERNIUM", "SERPOMAR", "TEBSA", "SAVINO DEL BENE",
                               "SACYR", "ENERGÍA EFICIENTE", "RELIANZ", "AHT"],
            "Roberto Romero": ["GLOBAL LOGISTICS", "CARBONES DEL CERREJON", "GM&M", "GRUAS MANIOBRAS", "CNR",
                               "COLOMBIAN NATURAL RESOURCES", "CENTRA", "ELOGIA",
                               "SION GLOBAL", "AUSA"],
            "Yilliam Ibarra": ["ISA INTERCOLOMBIA", "HARTRODT"],
            "Carlos Navarro": ["OBEN"],
        }
        for _lider, _claves in _seed_lc.items():
            for _k in _claves:
                cur.execute(
                    "INSERT INTO lider_cliente (cliente_key, lider) VALUES (%s,%s) "
                    "ON CONFLICT (cliente_key) DO NOTHING", (_k, _lider))

        # ── Presupuesto por OSI (módulo Rentabilidad) ──────────────────────
        # Un presupuesto por OSI. Los detalles (equipos, tramos, proveedores,
        # subcontratados y costos reales) se guardan como JSON en 'datos' para
        # replicar el artefacto de Natalia sin encajonar el modelo.
        cur.execute("""
            CREATE TABLE IF NOT EXISTS presupuesto_osi (
                id                   bigserial primary key,
                osi_id               bigint unique,
                numero_osi           text,
                oferta_num           text,
                cliente              text,
                facturacion_esperada bigint default 0,
                total_estimado       bigint default 0,
                total_real           bigint default 0,
                datos                text,
                created_at           timestamptz default now(),
                updated_at           timestamptz default now()
            )
        """)
        # ── Flujo de APROBACIÓN del presupuesto (pedido Natalia 2026-09-08) ──────
        # El presupuesto lo arma PROYECTOS después de la OSI y lo APRUEBA Boris.
        # estado: BORRADOR -> ENVIADO -> APROBADO / RECHAZADO. Se guarda quién y
        # cuándo (queda firmado para auditoría interna). 'justificacion' es
        # obligatoria cuando el presupuesto va en pérdida al enviarlo.
        for _col, _tipo in (
            ("estado", "text DEFAULT 'BORRADOR'"),
            ("justificacion", "text"),
            ("enviado_por", "text"),
            ("enviado_at", "timestamptz"),
            ("aprobado_por", "text"),
            ("aprobado_at", "timestamptz"),
            ("comentario_aprob", "text"),
        ):
            cur.execute(f"ALTER TABLE presupuesto_osi ADD COLUMN IF NOT EXISTS {_col} {_tipo}")
        cur.execute("UPDATE presupuesto_osi SET estado='BORRADOR' WHERE estado IS NULL")
        # ── Gasto REAL por OSI (relación de anticipos que exporta Jorge de Vulcano) ──
        # Cada anticipo se amarra a su OSI por el manifiesto (regla de Natalia:
        # si el manifiesto empieza por año 25/26 es la OSI; si no, el DocReference).
        # La suma por OSI alimenta presupuesto_osi.total_real (lo EJECUTADO).
        # dedup por 'documento' (número del anticipo en Vulcano) -> reimportar no duplica.
        cur.execute("""
            CREATE TABLE IF NOT EXISTS gastos_vulcano (
                id           bigserial primary key,
                documento    text unique,
                tipo         text,
                manifiesto   text,
                docref       text,
                osi          text,
                fecha        date,
                titular      text,
                placa        text,
                nombre       text,
                monto        bigint default 0,
                comentarios  text,
                anulado      boolean default false,
                importado_at timestamptz default now()
            )
        """)
        cur.execute("CREATE INDEX IF NOT EXISTS idx_gastos_vulcano_osi ON gastos_vulcano(osi)")
        # Parámetros editables del presupuesto (una sola fila, id=1). Así Natalia
        # ajusta el precio del galón o el viático sin depender de código.
        cur.execute("""
            CREATE TABLE IF NOT EXISTS presupuesto_config (
                id             int primary key default 1,
                precio_galon   bigint default 11000,
                rend_cargado   numeric default 5.5,
                rend_vacio     numeric default 8.0,
                valor_viatico  bigint default 100000,
                updated_at     timestamptz default now()
            )
        """)
        cur.execute("INSERT INTO presupuesto_config (id) VALUES (1) ON CONFLICT (id) DO NOTHING")

        # Datos que Jorge digita para el informe de costeo (lo que no sale solo):
        # km recorridos (GPS/odómetro), galones tanqueados, y overrides opcionales
        # de días/equipos/personas. Una fila por OSI. Todo lo demás se calcula.
        cur.execute("""
            CREATE TABLE IF NOT EXISTS costeo_inputs (
                numero_osi     text primary key,
                km_cabezote    bigint,
                galones        numeric,
                dias_override  int,
                precio_galon   numeric,
                equipos_json   text,
                personas_json  text,
                updated_by     text,
                updated_at     timestamptz default now()
            )
        """)

        # Informe de rentabilidad que genera el artefacto de Jorge, guardado por
        # OSI (auto-guardado cuando él descarga). Es el HTML completo tal cual lo
        # produce su herramienta; Boris lo descarga desde su pestaña.
        cur.execute("""
            CREATE TABLE IF NOT EXISTS costeo_informe (
                numero_osi   text primary key,
                html         text,
                oferta_num   text,
                cliente      text,
                updated_by   text,
                updated_at   timestamptz default now()
            )
        """)

        # Catálogo de equipos (módulo Operaciones) — propios + subcontratos
        cur.execute("""
            CREATE TABLE IF NOT EXISTS equipos (
                id          bigserial primary key,
                placa       text,
                tipo        text,
                propiedad   text default 'propio',
                tenedor     text,
                conductor   text,
                celular     text,
                estado      text default 'DISPONIBLE',
                created_at  timestamptz default now()
            )
        """)
        # Ampliación flota propia (Fase 1 módulo Operaciones): datos de ficha del equipo.
        for _col, _ddl in [
            ("codigo",      "text"),           # código interno (EXV241, MOD01, GN01…)
            ("categoria",   "text"),           # CABEZOTE / CAMA_ALTA / CAMA_BAJA / SEMI / MODULAR / ACCESORIO
            ("marca",       "text"),           # KENWORTH, SCANIA, GOLDHOFER…
            ("clase",       "text"),           # Extensible, Tecnipesado, Challenger, MODULAR…
            ("config",      "text"),           # CA2, CA3, CB3, CB4, SM5, M6…
            ("ejes",        "text"),           # nº de ejes / líneas
            ("ancho",       "text"),           # dimensiones (texto: admite rangos "14,73 - 23,15")
            ("largo",       "text"),
            ("alto",        "text"),
            ("capacidad",   "text"),
            ("peso",        "text"),
            ("descripcion", "text"),
            ("activo",      "boolean default true"),
        ]:
            cur.execute("ALTER TABLE equipos ADD COLUMN IF NOT EXISTS %s %s" % (_col, _ddl))

        # Feature 4: Historial de cambios
        cur.execute("""
            CREATE TABLE IF NOT EXISTS oferta_historial (
                id          bigserial primary key,
                oferta_id   bigint,
                oferta_num  text,
                campo       text,
                valor_ant   text,
                valor_nuevo text,
                usuario     text,
                created_at  timestamptz default now()
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS sessions (
                token      text primary key,
                user_id    bigint not null,
                username   text not null,
                nombre     text not null,
                rol        text not null,
                expires_at timestamptz not null,
                created_at timestamptz default now()
            )
        """)
        # Versiones del documento de una oferta (re-cotizaciones): cada guardado
        # desde el asistente crea una versión. Mantiene el MISMO número de oferta.
        cur.execute("""
            CREATE TABLE IF NOT EXISTS oferta_versiones (
                id          bigserial primary key,
                oferta_id   bigint not null,
                oferta_num  text,
                version     int not null default 1,
                valor       bigint default 0,
                moneda      text default 'COP',
                descripcion text,
                forma_pago  text,
                html        text,        -- documento de la oferta (HTML)
                pdf_b64     text,        -- PDF original subido (ej. v1 externa)
                resumen     text,        -- qué cambió en esta versión
                creado_por  text,
                vigente     boolean default true,
                created_at  timestamptz default now()
            )
        """)
        cur.execute("CREATE INDEX IF NOT EXISTS idx_oferta_versiones_of ON oferta_versiones(oferta_id)")
        # Metadatos de la app (clave/valor). Se usa para guardar el "sello de versión"
        # desplegada y así forzar re-login cuando se sube una versión nueva.
        cur.execute("""
            CREATE TABLE IF NOT EXISTS app_meta (
                clave text primary key,
                valor text
            )
        """)
        conn.close()
        print("[DB] Tablas 'areas', 'area_permisos', 'notificaciones', 'osi', 'oferta_historial', 'oferta_versiones' y 'sessions' listas.")
    except Exception as e:
        print(f"[DB] Error: {e}")
        raise

_ensure_db()

# ── Session helpers (DB-backed + memory cache) ────────────────────────────────
_sessions: dict = {}   # token -> {id, username, nombre, rol}

def _session_load_from_db():
    """Load all non-expired sessions from DB into memory cache on startup."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute(
                "SELECT s.token, s.user_id, s.username, s.nombre, s.rol, u.modulos "
                "FROM sessions s LEFT JOIN usuarios u ON u.id = s.user_id "
                "WHERE s.expires_at > now()"
            )
            rows = fetchall(cur)
        for r in rows:
            _sessions[r["token"]] = {
                "id": r["user_id"], "username": r["username"],
                "nombre": r["nombre"], "rol": r["rol"],
                "modulos": r.get("modulos") or [],
            }
        print(f"[AUTH] {len(rows)} sesión(es) activa(s) cargada(s) desde DB.")
    except Exception as e:
        print(f"[AUTH] No se pudieron cargar sesiones desde DB: {e}")

def _session_save(token: str, user: dict, max_age_s: int = 86400 * 7):
    _sessions[token] = user
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute(
                """INSERT INTO sessions (token, user_id, username, nombre, rol, expires_at)
                   VALUES (%s, %s, %s, %s, %s, now() + make_interval(secs => %s))
                   ON CONFLICT (token) DO UPDATE
                   SET expires_at = now() + make_interval(secs => %s)""",
                (token, user["id"], user["username"], user["nombre"], user["rol"],
                 max_age_s, max_age_s)
            )
    except Exception as e:
        print(f"[AUTH] Error guardando sesión en DB: {e}")

# ── Cierre por inactividad ────────────────────────────────────────────────────
# La sesión se cierra tras 2 horas SIN actividad real del usuario (mouse/teclado/
# clics). Los refrescos automáticos en segundo plano NO cuentan como actividad;
# solo el "ping" que envía el navegador ante interacción real renueva el reloj.
INACTIVITY_LIMIT_S = 2 * 3600
_session_activity: dict = {}   # token -> epoch de la última actividad real

def _activity_touch(token: str):
    if token:
        _session_activity[token] = time.time()

def _activity_expired(token: str) -> bool:
    """True si la sesión superó el límite de inactividad. Si no hay marca previa
    (p. ej. tras un reinicio del servidor), la inicializa como activa ahora."""
    if not token:
        return False
    last = _session_activity.get(token)
    if last is None:
        _session_activity[token] = time.time()   # gracia: primera vez que la vemos
        return False
    return (time.time() - last) > INACTIVITY_LIMIT_S

def _session_delete(token: str):
    _sessions.pop(token, None)
    _session_activity.pop(token, None)
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("DELETE FROM sessions WHERE token = %s", (token,))
    except Exception as e:
        print(f"[AUTH] Error eliminando sesión de DB: {e}")

def _session_get(token: str) -> dict | None:
    """Check memory first, then DB (and repopulate memory on DB hit)."""
    if not token:
        return None
    if token in _sessions:
        return _sessions[token]
    # Fallback: look up DB (handles restarts where memory was cleared)
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute(
                "SELECT s.user_id, s.username, s.nombre, s.rol, u.modulos "
                "FROM sessions s LEFT JOIN usuarios u ON u.id = s.user_id "
                "WHERE s.token = %s AND s.expires_at > now()",
                (token,)
            )
            row = fetchone(cur)
        if row:
            user = {"id": row["user_id"], "username": row["username"],
                    "nombre": row["nombre"], "rol": row["rol"],
                    "modulos": row.get("modulos") or []}
            _sessions[token] = user   # repopulate cache
            return user
    except Exception as e:
        print(f"[AUTH] Error consultando sesión en DB: {e}")
    return None

# ── Cierre de sesiones al desplegar una versión nueva ─────────────────────────
# Cada deploy en Railway trae un identificador distinto (commit o deployment id).
# Si cambia respecto al último guardado, se borran TODAS las sesiones activas para
# que todos los usuarios vuelvan a ingresar con usuario y contraseña.
APP_BUILD = (
    os.environ.get("RAILWAY_GIT_COMMIT_SHA")
    or os.environ.get("RAILWAY_DEPLOYMENT_ID")
    or "dev"
)

def _enforce_build_logout():
    if APP_BUILD == "dev":
        return  # entorno local: no cerramos sesiones
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT valor FROM app_meta WHERE clave = 'build'")
            row = fetchone(cur)
            stored = row["valor"] if row else None
            if stored != APP_BUILD:
                cur.execute("DELETE FROM sessions")
                cur.execute(
                    "INSERT INTO app_meta (clave, valor) VALUES ('build', %s) "
                    "ON CONFLICT (clave) DO UPDATE SET valor = EXCLUDED.valor",
                    (APP_BUILD,)
                )
                _sessions.clear()
                _session_activity.clear()
                print(f"[AUTH] Nueva versión desplegada ({APP_BUILD[:12]}). "
                      f"Sesiones cerradas: todos deben volver a ingresar.")
    except Exception as e:
        print(f"[AUTH] No se pudo aplicar el cierre por nueva versión: {e}")

_enforce_build_logout()
_session_load_from_db()


# ── Email notification ────────────────────────────────────────────────────────
_RE_ROTULO_LUGAR = r"\s*:\s*(.+?)\s*(?:\n|·|\||→|destino\s*:|origen\s*:|stand|$)"
_LUGAR_TXT = r"[A-ZÁÉÍÓÚÑ][A-Za-zÁÉÍÓÚÑáéíóúñ.]*(?:\s+[A-ZÁÉÍÓÚÑ][A-Za-zÁÉÍÓÚÑáéíóúñ.]*){0,3}(?:\s*\([^)]+\))?"
_RE_VERBO_RUTA = re.compile(r"^(transporte|transportes|movilizaci[oó]n|traslado|cargue|carga|servicio|alquiler|izaje|montaje|desmonte|retiro|entrega|despacho|ruta|desde|recogida|recolecci[oó]n)s?\s+", re.I)


def _od_base(oferta_row: dict, pdf: dict):
    """(origen, destino) de una oferta. Mismo criterio que Ofertas Aprobadas:
    1) campos del registro; 2) rótulos "Origen: … / Destino: …" en el texto de la
    oferta; 3) la ruta de la barra REF ("REF: 26-1363 | CLIENTE | A – B | MES");
    4) una ruta "A → B" en la descripción. Si no hay nada claro, deja vacío."""
    pdf = pdf or {}
    og = str(pdf.get("origen") or "").strip()
    de = str(pdf.get("destino") or "").strip()
    if og and de:
        return og, de
    notas = pdf.get("notas") or ""
    if isinstance(notas, list):
        notas = "\n".join(str(x) for x in notas)
    html_txt = str(pdf.get("ia_html") or pdf.get("html") or "")
    plano = re.sub(r"<[^>]+>", " ", html_txt).replace("&nbsp;", " ")
    blob = "\n".join([str(notas), plano, str(oferta_row.get("general") or ""), str(oferta_row.get("seguimiento") or "")])

    def rotulo(campo):
        m = re.search(campo + _RE_ROTULO_LUGAR, blob, re.I)
        if not m:
            return ""
        v = re.sub(r"\s{2,}", " ", m.group(1)).strip()
        return "" if (not v or re.match(r"^(a confirmar|por confirmar|sin |n/?a$|-$|—$)", v, re.I)) else v

    og = og or rotulo("origen")
    de = de or rotulo("destino")
    if not (og and de):
        # Barra REF: el tercer tramo suele ser la ruta.
        m = re.search(r"REF\s*:?\s*\d{2}\s*-\s*\d{3,4}\s*\|([^|]*)\|([^|]*)\|", re.sub(r"\s+", " ", plano))
        if m:
            tramo = m.group(2).strip()
            r = re.split(r"\s*(?:→|->|–|—|\s-\s)\s*", tramo)
            # Solo si parece una ruta (no "Servicio de grúas – San Pedro").
            no_lugar = re.compile(r"^(servicio|reemplazo|suministro|mantenimiento|alquiler|izaje|montaje|transporte|movilizaci|traslado|operaci|breakbulk)", re.I)
            if len(r) == 2 and all(r) and not any(no_lugar.match(x.strip()) for x in r):
                og, de = og or r[0].strip().title(), de or r[1].strip().title()
    if not (og and de):
        # Saludo de la oferta IA: "…transporte de X desde A hasta B, …" (solo el
        # saludo, para no tomar recorridos internos tipo "desde el cuarto hasta…").
        g = re.search(r'class="greeting".*?</div>', html_txt, re.S)
        sal = re.sub(r"\s+", " ", _txt(g.group(0))) if g else ""
        m = re.search(r"\bdesde\s+(?:el|la|los|las)?\s*(.{3,90}?)\s+(?:hasta|hacia)\s+(?:el|la|los|las)?\s*(.{3,90}?)(?=[,.;]|\s+(?:correspondiente|seg[uú]n|para|con|en\s+el\s+marco)\b|$)", sal, re.I)
        if m:
            og, de = og or m.group(1).strip(), de or m.group(2).strip()
    if not (og and de):
        texto = (str(pdf.get("descripcion") or oferta_row.get("general") or "")).replace("&rarr;", "→").replace("->", "→")
        m = re.search("(" + _LUGAR_TXT + r")\s*→\s*(" + _LUGAR_TXT + ")", texto)
        if m:
            og = og or _RE_VERBO_RUTA.sub("", m.group(1)).strip()
            de = de or _RE_VERBO_RUTA.sub("", m.group(2)).strip()
    if not (og and de):
        # "… desde Cali hasta Santa Marta …" en cualquier parte del texto, solo con
        # nombres propios (no toma "desde el cuarto hasta la bodega"); si no, una
        # ruta "Malambo → Puerto Nuevo" dentro del texto (p. ej. en la tabla).
        plano_u = re.sub(r"\s+", " ", _html_mod.unescape(plano))
        m = re.search(r"\bdesde\s+(" + _LUGAR_TXT + r")\s+hasta\s+(?:el\s+|la\s+)?(" + _LUGAR_TXT + ")", plano_u)
        if not m:
            m = re.search("(" + _LUGAR_TXT + r")\s*→\s*(" + _LUGAR_TXT + ")", plano_u)
        if m:
            limpio = lambda v: _RE_VERBO_RUTA.sub("", re.split(r"\.\s", v.strip())[0]).strip(" .")
            og, de = og or limpio(m.group(1)), de or limpio(m.group(2))
    return og, de


# Palabras que no identifican un lugar (no sirven para comparar campo vs. texto).
_OD_GENERICAS = {"puerto", "zona", "franca", "patio", "sociedad", "portuaria", "parque", "industrial",
                 "carretera", "mina", "estacion", "terminal", "bodega", "planta", "sitio", "final",
                 "obra", "proyecto", "cliente", "via", "hacia", "desde", "hasta", "entre", "sector",
                 "municipio", "ciudad", "departamento", "colombia", "s.a.s", "sas", "ltda", "boom",
                 "logistics", "confirmar", "definir", "coordenadas", "punto", "almacenamiento",
                 "cargue", "descargue", "entrega", "origen", "destino"}


def _od_norm(t):
    import unicodedata
    t = unicodedata.normalize("NFD", str(t or "").lower())
    return "".join(c for c in t if unicodedata.category(c) != "Mn")


def _od_claves(lugar):
    """Palabras propias de un lugar ("PUERTO DE BUENAVENTURA" -> {"buenaventura"})."""
    return {w for w in re.findall(r"[a-z0-9]{3,}", _od_norm(lugar)) if w not in _OD_GENERICAS and not w.isdigit()}


def _od_mismo(a, b):
    ka, kb = _od_claves(a), _od_claves(b)
    return bool(ka and kb and (ka & kb))


def _origen_destino(oferta_row: dict, pdf: dict):
    """(origen, destino) de una oferta (ver _od_base).
    CANDADO (caso 26-1667 REFISAMAG, dic-2026): los campos Origen/Destino del
    Generador pueden quedar con la ruta de la oferta anterior. Si el texto de la
    oferta trae una ruta clara y el lugar del campo NO aparece en el texto, manda
    el texto. Si los campos traen la misma ruta al revés, se respeta el orden del
    texto. Sin texto de oferta (ofertas viejas) los campos se usan tal cual."""
    pdf = pdf or {}
    og = str(pdf.get("origen") or "").strip()
    de = str(pdf.get("destino") or "").strip()
    if not (og or de):
        return _od_base(oferta_row, pdf)
    tog, tde = _od_base(oferta_row, {**pdf, "origen": "", "destino": ""})
    html_txt = str(pdf.get("ia_html") or pdf.get("html") or "")
    if not html_txt:
        return (og or tog), (de or tde)
    notas = pdf.get("notas") or ""
    if isinstance(notas, list):
        notas = "\n".join(str(x) for x in notas)
    texto_n = _od_norm("\n".join([str(notas), re.sub(r"<[^>]+>", " ", html_txt),
                                  str(oferta_row.get("general") or ""), str(oferta_row.get("seguimiento") or "")]))

    def en_texto(lugar):
        k = _od_claves(lugar)
        return (not k) or any(w in texto_n for w in k)

    if og and _od_claves(tog) and not en_texto(og) and not _od_mismo(og, tog):
        print(f"[RUTA] Oferta {oferta_row.get('num')}: origen '{og}' no aparece en la oferta; se usa '{tog}'")
        og = tog
    if de and _od_claves(tde) and not en_texto(de) and not _od_mismo(de, tde):
        print(f"[RUTA] Oferta {oferta_row.get('num')}: destino '{de}' no aparece en la oferta; se usa '{tde}'")
        de = tde
    if og and de and tog and tde and _od_mismo(og, tde) and _od_mismo(de, tog) and not _od_mismo(og, tog):
        og, de = de, og
    return (og or tog), (de or tde)


import html as _html_mod

_TD = "padding:6px 10px;border-bottom:1px solid #e5e5e5;vertical-align:top;"
_TH = "padding:7px 10px;text-align:left;background:#1B2A4A;color:#fff;"
_TOT = "padding:8px 10px;font-weight:bold;background:#2E5C8A;color:#fff;"
# Cajas de aviso del correo (solo azules: nada naranja, pedido de Natalia).
_AVISO = "background:#EAF2FB;border-left:4px solid #2E6DB4;color:#1B2A4A;padding:8px 12px;font-size:13px;margin:10px 0 0 0;"
_AVISO_FUERTE = "background:#E3EAF4;border-left:4px solid #1B2A4A;color:#1B2A4A;padding:8px 12px;font-size:13px;margin:10px 0 0 0;"
_UL = "margin:6px 0 0 0;padding-left:18px;font-size:13px;line-height:1.6;"


def _txt(t: str) -> str:
    """Texto plano de un trozo de HTML (sin etiquetas, con <br> como ' / ')."""
    t = re.sub(r"<br\s*/?>", " / ", str(t or ""), flags=re.I)
    return _html_mod.unescape(re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", t))).strip(" /")


def _seccion_oferta(ia_html: str, patron: str) -> str:
    """HTML interno de la sección de la oferta IA cuyo título (class="section-title",
    en div/h2/h3/p) contiene `patron`. Termina en la siguiente sección o en el Anexo."""
    if not ia_html:
        return ""
    m = re.search(r'class="section-title"[^>]*>[^<]*(?:' + patron + r')[^<]*</(?:div|h\d|p)>(.*?)(?=<[a-z0-9]+[^>]*class="section-title"|<!--ANEXO1-->|<div class="footer"|$)',
                  ia_html, re.I | re.S)
    return m.group(1) if m else ""


def _filas_tabla(tabla_html: str):
    """[(es_encabezado, es_total, [celdas texto], [colspans])] de una <table>."""
    filas = []
    for tr_attrs, tr in re.findall(r"<tr([^>]*)>(.*?)</tr>", tabla_html, re.S | re.I):
        celdas = re.findall(r"<(t[dh])([^>]*)>(.*?)</t[dh]>", tr, re.S | re.I)
        if not celdas:
            continue
        es_th = all(c[0].lower() == "th" for c in celdas)
        txts = [_txt(c[2]) for c in celdas]
        es_tot = ("total" in tr_attrs.lower()) or bool(re.match(r"^(valor\s+)?total|^subtotal", txts[0], re.I))
        spans = [int((re.search(r'colspan="?(\d+)', c[1]) or [0, 1])[1]) for c in celdas]
        filas.append((es_th, es_tot, txts, spans))
    return filas


def _tabla_correo(tabla_html: str) -> str:
    """Re-arma una tabla de la oferta con estilos en línea (Outlook ignora <style>)."""
    out = ""
    es_num = re.compile(r"^[$\d]")
    der = "text-align:right;white-space:nowrap;"
    for es_th, es_tot, txts, spans in _filas_tabla(tabla_html):
        est = _TH if es_th else (_TOT if es_tot else _TD)
        tag = "th" if es_th else "td"
        # Ojo: producción corre Python 3.11 → nada de "\" dentro de {…} en f-strings.
        out += "<tr>" + "".join(
            f"<{tag} colspan='{sp}' style='{est}{der if (es_num.match(t) and not es_th) else ''}'>{_html_mod.escape(t)}</{tag}>"
            for t, sp in zip(txts, spans)) + "</tr>"
    return f"<table style='width:100%;border-collapse:collapse;font-size:13px;margin-top:8px;'><tbody>{out}</tbody></table>" if out else ""


def _vinetas_seccion(sec: str, maximo: int = 14):
    """Renglones de texto (li / p / alertas) de una sección, sin tablas ni tarjetas."""
    sec = re.sub(r"<table.*?</table>", " ", sec, flags=re.S | re.I)
    sec = re.sub(r'<div class="spec-grid".*?</div>\s*</div>\s*</div>', " ", sec, flags=re.S)
    sec = re.sub(r'class="spec-card".*?</div>\s*</div>', " ", sec, flags=re.S)
    sec = re.sub(r"<img[^>]*>", " ", sec, flags=re.I)
    sec = re.sub(r"\s+", " ", sec)
    sec = re.sub(r"</(p|li|tr|div|h\d)>|<br\s*/?>", "\n", sec, flags=re.I)
    lineas = []
    for ln in limpio_lines(sec):
        ln = ln.strip(" ·")
        if len(ln) > 2 and ln not in lineas and not re.match(r"^(foto|imagen)s?\b", ln, re.I):
            lineas.append(ln)
    return lineas[:maximo]


def _ul(lineas) -> str:
    lineas = [l for l in lineas if l]
    return f"<ul style='{_UL}'>" + "".join(f"<li style='margin-bottom:3px;'>{l}</li>" for l in lineas) + "</ul>" if lineas else ""


def _sitio_operacion(oferta_row: dict, pdf: dict) -> str:
    """Para servicios en UN solo sitio (grúas, skidding): el lugar de operación.
    Rótulo "Punto de operación" o el lugar tras el guion en la barra REF
    ("Servicio de grúas – San Pedro, Sucre")."""
    html_txt = str((pdf or {}).get("ia_html") or "")
    plano = re.sub(r"\s+", " ", _txt(html_txt))
    m = re.search(r"REF\s*:?\s*\d{2}\s*-\s*\d{3,4}\s*\|[^|]*\|([^|]*)\|", plano)
    if m:
        partes = re.split(r"\s+[–—-]\s+", m.group(1).strip())
        if len(partes) == 2 and partes[1].strip():
            return partes[1].strip()
    m = re.search(r"([A-ZÁÉÍÓÚÑ][^|]{2,60}?)\s+Punto de operaci[oó]n", plano)
    return m.group(1).strip() if m else ""


def _detalle_carga_html(ia_html: str) -> str:
    """Sección "DETALLE TÉCNICO DE LA CARGA" (o "ACLARACIÓN TÉCNICA") de la oferta
    IA en HTML de correo: tarjetas como tabla de 2 columnas, tablas de piezas
    re-armadas y el resto (alertas, observaciones) como viñetas."""
    sec = _seccion_oferta(ia_html, r"DETALLE\s+T(?:É|&Eacute;|E)CNICO|ACLARACI(?:Ó|&Oacute;|O)N\s+T(?:É|&Eacute;|E)CNICA")
    if not sec:
        return ""
    tarjetas = re.findall(r'class="spec-card"[^>]*>\s*<div class="val"[^>]*>(.*?)</div>\s*<div class="lbl"[^>]*>(.*?)</div>', sec, re.S)
    filas = "".join(f"<tr><td style='{_TD}color:#555;'>{_txt(l)}</td><td style='{_TD}font-weight:bold;'>{_txt(v)}</td></tr>"
                    for v, l in tarjetas if _txt(v))
    out = f"<table style='width:100%;border-collapse:collapse;font-size:13px;margin-top:8px;'><tbody>{filas}</tbody></table>" if filas else ""
    out += "".join(_tabla_correo(t) for t in re.findall(r"<table.*?</table>", sec, re.S | re.I))
    return out + _ul(_vinetas_seccion(sec, 12))


def limpio_lines(texto: str):
    t = _html_mod.unescape(re.sub(r"<[^>]+>", " ", texto))
    return [re.sub(r"[ \t]+", " ", x).strip() for x in t.split("\n")]


def _num_m(v: str):
    """'4.60' / '4,60 m' / '460 cm' → metros (float) o None."""
    m = re.search(r"(\d+(?:[.,]\d+)?)\s*(cm|mm|m)?\b", str(v or ""), re.I)
    if not m:
        return None
    x = float(m.group(1).replace(",", "."))
    u = (m.group(2) or "").lower()
    if u == "mm" or (not u and x > 1000):
        x /= 1000
    elif u == "cm" or (not u and x > 20):
        x /= 100
    return x


def _max_dimensiones(ia_html: str, cargo_items):
    """(ancho_max, alto_max) en metros, de la tabla de piezas o de cargo_items."""
    anchos, altos = [], []
    sec = _seccion_oferta(ia_html, r"DETALLE\s+T(?:É|&Eacute;|E)CNICO|ACLARACI(?:Ó|&Oacute;|O)N\s+T(?:É|&Eacute;|E)CNICA")
    for t in re.findall(r"<table.*?</table>", sec, re.S | re.I):
        filas = _filas_tabla(t)
        enc = next((f[2] for f in filas if f[0]), None)
        if not enc:
            continue
        ia = next((i for i, h in enumerate(enc) if re.search(r"ancho|\bw\b", h, re.I)), None)
        il = next((i for i, h in enumerate(enc) if re.search(r"alto|\bh\b", h, re.I)), None)
        cm = any(re.search(r"\(cm\)", h, re.I) for h in enc)
        for es_th, _, txts, _ in filas:
            if es_th:
                continue
            for idx, lista in ((ia, anchos), (il, altos)):
                if idx is not None and idx < len(txts):
                    v = _num_m(txts[idx] + (" cm" if cm else ""))
                    if v:
                        lista.append(v)
    # Tarjetas o renglones "Dimensiones: 13,33 m × 2,89 m × 2,89 m" (L × A × H).
    texto = _txt(sec) + " " + " ".join(str((c or {}).get("dimensiones", "")) for c in (cargo_items or []))
    for m in re.finditer(r"(\d+(?:[.,]\d+)?)\s*(cm|m)?\s*(?:\([^)]*\))?\s*[x×X]\s*(\d+(?:[.,]\d+)?)\s*(cm|m)?\s*(?:\([^)]*\))?\s*[x×X]\s*(\d+(?:[.,]\d+)?)\s*(cm|m)?", texto):
        u = m.group(6) or m.group(4) or m.group(2) or ""
        a, h = _num_m(m.group(3) + " " + u), _num_m(m.group(5) + " " + u)
        if a and h:
            anchos.append(a); altos.append(h)
    for rot, lista in (("ancho", anchos), ("alto", altos)):
        for m in re.finditer(rot + r"\s*(?:\(m\))?\s*:?\s*(\d+(?:[.,]\d+)?\s*(?:cm|m)?)", texto, re.I):
            v = _num_m(m.group(1))
            if v:
                lista.append(v)
    return (max(anchos) if anchos else None, max(altos) if altos else None)


def _dinero(txt: str) -> int:
    """'$28.500.000' / 'USD 1,500.00' / '12.000.000 COP' → entero (0 si no hay)."""
    t = re.sub(r"[^\d.,]", "", str(txt or ""))
    if not t:
        return 0
    t = re.sub(r"[.,]\d{1,2}$", "", t)          # decimales
    t = re.sub(r"[.,]", "", t)
    try:
        return int(t)
    except ValueError:
        return 0


def _conceptos_oferta(oferta_row: dict, pdf: dict):
    """Renglones de precio de la oferta para la APROBACIÓN PARCIAL del correo:
    [{concepto, valor, texto}]. Del formulario clásico (equipos) o de la tabla de
    la PROPUESTA ECONÓMICA de la oferta IA (sin filas de total/subtotal). Si no
    hay renglones, un único concepto con el valor total de la oferta."""
    pdf = pdf or {}
    out = []
    for e in (pdf.get("equipos") or []):
        if e.get("equipo"):
            v = int(e.get("cant", 1) or 1) * int(e.get("valor_unit", 0) or 0)
            nombre = " ".join(x for x in (str(e.get("equipo") or ""), str(e.get("config") or "")) if x).strip()
            out.append({"concepto": nombre, "valor": v, "texto": _fmt_cop(v)})
    if not out:
        econ = _seccion_oferta(str(pdf.get("ia_html") or ""), r"PROPUESTA\s+ECON")
        for t in re.findall(r"<table.*?</table>", econ, re.S | re.I):
            for es_th, es_tot, txts, _ in _filas_tabla(t):
                if es_th or es_tot or len(txts) < 2:
                    continue
                ult = next((x for x in reversed(txts[1:]) if _dinero(x) > 0 and re.search(r"[$]|\d[.,]\d{3}", x)), "")
                if ult and txts[0]:
                    out.append({"concepto": txts[0], "valor": _dinero(ult), "texto": ult})
    if not out:
        v = int(oferta_row.get("valor") or 0)
        desc = (pdf.get("descripcion") or oferta_row.get("general") or "Servicio según oferta").strip()
        out.append({"concepto": desc[:160], "valor": v, "texto": _fmt_cop(v)})
    return out


def _contacto_cliente(oferta_row: dict, pdf: dict, ia_html: str) -> str:
    """Nombre del contacto del cliente (nunca alguien de BOOM)."""
    c = str(pdf.get("contacto") or "").strip()
    if not c:
        m = re.search(r'class="greeting".*?<p>\s*(?:Estimad[oa]s?|Apreciad[oa]s?|Señor(?:a|es)?)\s+([^,<]{2,60}),', ia_html or "", re.S | re.I)
        if m:
            c = _txt(m.group(1))
    if re.match(r"^(señor|equipo|cliente|ingenier)", c, re.I) or re.search(r"natalia|boris|willington", c, re.I):
        c = ""
    if c and _txt(oferta_row.get("cliente") or "").upper() in c.upper():
        c = ""
    return c


def _armar_notificacion_osi(oferta_row: dict, pdf_data: dict):
    """Arma (asunto, html) del correo de INICIO DE SERVICIO con el formato de
    notificación de Natalia (PARA / REF / CLIENTE / ESTADO + 5 secciones). Toma los
    datos de la oferta: formulario clásico (equipos, cargo_items, notas) o
    generador IA (secciones del HTML). Notificación interna: sin firma."""
    pdf_data = pdf_data or {}
    ia_html = str(pdf_data.get("ia_html") or "")
    num     = _fmt_ref(oferta_row.get("num", "")) if oferta_row.get("num") else ""
    cliente = str(oferta_row.get("cliente", "") or "").upper()
    valor   = oferta_row.get("valor", 0) or 0
    moneda  = (pdf_data.get("moneda") or oferta_row.get("moneda") or "COP").upper()
    origen, destino = _origen_destino(oferta_row, pdf_data)
    equipos = pdf_data.get("equipos") or []
    cargo_items = pdf_data.get("cargo_items") or []
    notas   = pdf_data.get("notas", "") or ""
    if isinstance(notas, list):
        notas = "\n".join(str(x) for x in notas)
    nota_lineas = [l.strip() for l in notas.split("\n") if l.strip()]
    descripcion = (pdf_data.get("descripcion") or oferta_row.get("general") or "").strip()
    fecha = (oferta_row.get("_fecha_cargue") or "").strip() or "A confirmar con cliente"
    contacto = _contacto_cliente(oferta_row, pdf_data, ia_html)
    proyecto = str(pdf_data.get("cliente_final") or pdf_data.get("proyecto") or "").strip()
    texto_todo = (_txt(ia_html) + " " + notas + " " + descripcion + " " + " ".join(str(e.get("equipo", "")) for e in equipos)).lower()

    def titulo(n, t):
        return f"<p style='background:#1B2A4A;color:#fff;font-weight:700;font-size:12px;padding:7px 12px;border-radius:3px;margin:18px 0 6px 0;'>{n}. {t}</p>"

    # Condiciones comerciales de la oferta IA: tabla rótulo → valor.
    cond = {}
    for _, _, txts, _ in _filas_tabla(_seccion_oferta(ia_html, r"CONDICIONES\s+COMERCIALES")):
        if len(txts) >= 2:
            cond[txts[0].lower()] = txts[1]
    def cond_de(*claves):
        for k, v in cond.items():
            if any(c in k for c in claves):
                return v
        return ""

    # ── 1. Información del proyecto
    modalidad = ", ".join(x for x, pat in (("DTA", r"\bdta\b"), ("ITR", r"\bitr\b"), ("OTM", r"\botm\b")) if re.search(pat, texto_todo))
    sitio = "" if (origen or destino) else _sitio_operacion(oferta_row, pdf_data)
    if sitio:   # servicio en un solo sitio (grúa, skidding…): no hay origen/destino
        info = [f"<strong>Sitio de operación:</strong> {sitio}",
                f"<strong>Fecha estimada de inicio:</strong> {fecha}"]
    else:
        info = [f"<strong>Origen:</strong> {origen or 'A confirmar con cliente'}",
                f"<strong>Destino:</strong> {destino or 'A confirmar con cliente'}",
                f"<strong>Fecha estimada de cargue:</strong> {fecha}"]
    if modalidad:
        info.append(f"<strong>Modalidad:</strong> {modalidad}")
    if descripcion:
        info.append(f"<strong>Servicio:</strong> {descripcion}")

    # ── 2. Detalle técnico de la carga
    if cargo_items:
        filas_c = "".join(f"<tr><td style='{_TD}'>{c.get('descripcion','')}</td><td style='{_TD}text-align:center;'>{c.get('cant',1)}</td>"
                          f"<td style='{_TD}text-align:center;'>{c.get('dimensiones','') or 'Por confirmar'}</td><td style='{_TD}text-align:center;'>{c.get('peso','') or 'Por confirmar'}</td></tr>"
                          for c in cargo_items if c.get('descripcion'))
        carga = (f"<table style='width:100%;border-collapse:collapse;font-size:13px;margin-top:8px;'><tbody>"
                 f"<tr><th style='{_TH}'>Descripción</th><th style='{_TH}'>Cant.</th><th style='{_TH}'>Dimensiones</th><th style='{_TH}'>Peso</th></tr>{filas_c}</tbody></table>")
    else:
        carga = _detalle_carga_html(ia_html) or f"<p style='font-size:13px;margin:6px 0;'>Por confirmar (ver la oferta {num} adjunta).</p>"
    ancho, alto = _max_dimensiones(ia_html, cargo_items)
    fmt_m = lambda x: f"{x:.2f}".replace(".", ",")
    if (ancho and ancho > 3.0) or (alto and alto > 4.2):
        partes = " / ".join(x for x in ((f"{fmt_m(ancho)} m de ancho" if ancho and ancho > 3.0 else ""),
                                        (f"{fmt_m(alto)} m de alto" if alto and alto > 4.2 else "")) if x)
        alerta_dim = (f"<p style='{_AVISO}'>"
                      f"⚠️ <strong>Alerta dimensiones:</strong> la carga tiene {partes}, superando el límite estándar. "
                      f"Los tecnólogos deben gestionar los permisos de carga extradimensionada antes del inicio del servicio.</p>")
    elif ancho or alto:
        alerta_dim = "<p style='font-size:13px;margin:10px 0 0 0;'>✅ <strong>Sin sobredimensión:</strong> dimensiones dentro de límites reglamentarios.</p>"
    else:
        alerta_dim = ""

    # ── 3. Configuración de transporte y tarifa
    econ = _seccion_oferta(ia_html, r"PROPUESTA\s+ECON")
    tablas_econ = "".join(_tabla_correo(t) for t in re.findall(r"<table.*?</table>", econ, re.S | re.I))
    if equipos and any(e.get("equipo") for e in equipos):
        total = sum(int(e.get("cant", 1) or 1) * int(e.get("valor_unit", 0) or 0) for e in equipos) or int(valor or 0)
        filas_e = "".join(f"<tr><td style='{_TD}text-align:center;'>{e.get('cant',1)}</td><td style='{_TD}'>{e.get('equipo','')}</td>"
                          f"<td style='{_TD}'>{e.get('config','')}</td><td style='{_TD}'>{(origen + ' – ' + destino) if origen and destino else ''}</td>"
                          f"<td style='{_TD}text-align:right;font-weight:bold;'>{_fmt_cop(int(e.get('cant',1) or 1) * int(e.get('valor_unit',0) or 0))}</td></tr>"
                          for e in equipos if e.get('equipo'))
        tarifa = (f"<table style='width:100%;border-collapse:collapse;font-size:13px;margin-top:8px;'><tbody>"
                  f"<tr><th style='{_TH}'>CANT.</th><th style='{_TH}'>EQUIPO</th><th style='{_TH}'>SEGURIDAD</th><th style='{_TH}'>TRAYECTO</th><th style='{_TH}text-align:right;'>TARIFA NETO ({moneda})</th></tr>"
                  f"{filas_e}<tr><td colspan='4' style='{_TOT}'>TOTAL OFERTA</td><td style='{_TOT}text-align:right;'>{_fmt_cop(total)} {moneda}</td></tr></tbody></table>")
    elif tablas_econ:
        tarifa = tablas_econ
    else:
        tarifa = (f"<table style='width:100%;border-collapse:collapse;font-size:13px;margin-top:8px;'><tbody>"
                  f"<tr><td style='{_TOT}'>TOTAL OFERTA: {_fmt_cop(int(valor or 0))} {moneda}</td></tr></tbody></table>")
    # Aprobación PARCIAL: el cliente aprobó solo algunos renglones (p. ej. el
    # transporte y no el izaje). Se notifica SOLO lo aprobado, con su total.
    excl = set(oferta_row.get("_excluir") or [])
    estado_extra, no_aprobado = "", ""
    conc = _conceptos_oferta(oferta_row, pdf_data)
    si = [c for i, c in enumerate(conc) if i not in excl]
    no = [c for i, c in enumerate(conc) if i in excl] if si else []
    # Equipos realmente aprobados: deciden las notas de izaje / póliza de montaje
    # (no el texto completo, que puede nombrar una grúa en exclusiones o en lo no aprobado).
    texto_eq = " ".join([c["concepto"] for c in si] + [str(e.get("equipo", "")) for e in equipos]).lower()
    if excl:
        if no and si:
            tot_si = sum(c["valor"] for c in si)
            filas_si = "".join(f"<tr><td style='{_TD}'>{_html_mod.escape(c['concepto'])}</td>"
                               f"<td style='{_TD}text-align:right;white-space:nowrap;'>{_html_mod.escape(c['texto'])}</td></tr>" for c in si)
            tarifa = (f"<table style='width:100%;border-collapse:collapse;font-size:13px;margin-top:8px;'><tbody>"
                      f"<tr><th style='{_TH}'>Concepto aprobado</th><th style='{_TH}text-align:right;'>Valor</th></tr>{filas_si}"
                      f"<tr><td style='{_TOT}'>TOTAL APROBADO</td><td style='{_TOT}text-align:right;white-space:nowrap;'>{_fmt_cop(tot_si)} {moneda}</td></tr></tbody></table>")
            estado_extra = (" — <span style='background:#DCE9F7;color:#1B4F8A;padding:1px 6px;border-radius:4px;font-weight:bold;'>"
                            "APROBACIÓN PARCIAL</span>")
            no_aprobado = (f"<p style='{_AVISO_FUERTE}'>"
                           "⛔ <strong>No aprobado por el cliente / no incluido:</strong> "
                           + "; ".join(_html_mod.escape(c["concepto"]) for c in no) + ". No programar.</p>")
            econ = ""   # las notas de la tabla completa ya no aplican tal cual
    extra_econ = _vinetas_seccion(econ, 8) if econ else []
    standby = cond_de("stand") or next((l for l in nota_lineas if "stand-by" in l.lower()), "")
    standby = re.sub(r"\s*(Las\s+)?horas adicionales.*$", "", standby, flags=re.I).strip()
    standby = re.sub(r"^\s*stand-?by\s*", "", standby, flags=re.I)
    standby = re.sub(r"^[\s:—–\-·]+", "", standby).strip()
    if no and standby:
        # Si el stand-by habla solo de un equipo NO aprobado (p. ej. la grúa), no aplica.
        kw = lambda c: next((w for w in re.findall(r"\w+", c["concepto"].lower()) if len(w) >= 4), "")
        sb = standby.lower()
        if any(kw(c) and kw(c) in sb for c in no) and not any(kw(c) and kw(c) in sb for c in si):
            standby = "según tarifa del equipo aprobado (ver oferta adjunta)."
    tarifa_lineas = extra_econ + [
        f"<strong>Stand-by:</strong> {standby}" if standby else "<strong>Stand-by:</strong> según tarifa del equipo ofertado.",
        "Las horas adicionales serán cobradas proporcionalmente según tarifa establecida.",
        f"<strong>IVA:</strong> {cond_de('iva') or 'No incluido'}",
    ]
    izaje = re.search(r"gr[uú]a|modular|skidding|jacking|montacarga|izaje", texto_eq)
    if izaje:
        tarifa_lineas.append("El cobro del equipo de izaje inicia desde la llegada del equipo al sitio designado.")

    # ── 4. Condiciones operativas y seguros
    notas_tec = []
    if ia_html:   # notas técnicas (tiempos libres, permisos…) primero, luego el alcance
        for ln in (_vinetas_seccion(_seccion_oferta(ia_html, r"NOTAS\s+T(?:É|&Eacute;|E)CNICAS"), 12)
                   + _vinetas_seccion(_seccion_oferta(ia_html, r"ALCANCE"), 8)):
            if ln not in notas_tec:
                notas_tec.append(ln)
    op = notas_tec or [l for l in nota_lineas if "stand-by" not in l.lower() and not l.lower().startswith(("origen:", "destino:"))]
    seguros = cond_de("seguro", "póliza", "poliza") or "Póliza de carga y RCE hasta $4.000.000.000 COP."
    op = op + [f"<strong>Pólizas:</strong> {seguros}"]
    exclus = _vinetas_seccion(_seccion_oferta(ia_html, r"EXCLUSIONES"), 10) if ia_html else []
    if exclus:
        op.append("<strong>Exclusiones:</strong> " + "; ".join(x.rstrip(".") for x in exclus) + ".")
    poliza_montaje = ""
    if re.search(r"skidding|jacking", texto_eq):
        poliza_montaje = (f"<p style='{_AVISO_FUERTE}'>"
                          "<strong>PÓLIZA ESPECÍFICA DE MONTAJE — CONDICIÓN OBLIGATORIA:</strong> el cliente debe declarar el valor del equipo; "
                          "la expedición toma 2 a 3 días hábiles; no está incluida en la oferta y sin ella no inicia la operación.</p>")

    # ── 5. Condiciones comerciales
    forma_pago = cond_de("forma de pago", "pago") or pdf_data.get("forma_pago") or "50% anticipo / 50% a 30 días tras radicación de factura"
    vig = cond_de("validez", "vigencia") or f"{pdf_data.get('vigencia', 30) or 30} días calendario"
    mon = cond_de("moneda") or ("Pesos colombianos (COP)" if moneda == "COP" else moneda)
    comerciales = [f"<strong>Forma de pago:</strong> {forma_pago}", f"<strong>Moneda:</strong> {mon}", f"<strong>Vigencia:</strong> {vig}"]

    email_cli = str(pdf_data.get("email_cliente") or "").strip()
    contacto_pie = " — ".join(x for x in (contacto, cliente, email_cli) if x)
    li = lambda xs: _ul(xs)

    html_body = f"""<!DOCTYPE html><html><head><meta charset='UTF-8'></head>
<body style='font-family:Arial,sans-serif;font-size:14px;color:#1B2A4A;margin:0;padding:16px;background:#ffffff;'>
<div style='max-width:720px;'>
  <p style='margin:0 0 12px 0;'>Cordial Saludo:</p>
  <p style='margin:0 0 16px 0;'>Para conocimiento de todos a continuación, notificamos lo siguiente:</p>

  <div style='background:#f0f4ff;border-left:4px solid #1B2A4A;padding:12px 16px;border-radius:4px;margin-bottom:8px;'>
    <p style='margin:0 0 6px 0;font-weight:700;font-size:15px;'>NOTIFICACIÓN DE INICIO DE SERVICIO 📄</p>
    <p style='margin:2px 0;font-size:13px;'><strong>PARA:</strong> Operaciones, Seguimiento y Control Documental</p>
    <p style='margin:2px 0;font-size:13px;'><strong>REF:</strong> OFERTA MERCANTIL No. {num}</p>
    <p style='margin:2px 0;font-size:13px;'><strong>CLIENTE:</strong> {cliente}{(' — Contacto: ' + contacto) if contacto else ''}</p>
    {f"<p style='margin:2px 0;font-size:13px;'><strong>PROYECTO:</strong> {proyecto}</p>" if proyecto else ""}
    <p style='margin:2px 0;font-size:13px;'><strong>ESTADO:</strong> 🟢 PROGRAMADO{estado_extra}</p>
  </div>

  {titulo(1, "INFORMACIÓN DEL PROYECTO")}{li(info)}
  {titulo(2, "DETALLE TÉCNICO DE LA CARGA")}{carga}{alerta_dim}
  {titulo(3, "CONFIGURACIÓN DE TRANSPORTE Y TARIFA")}{tarifa}{no_aprobado}{li(tarifa_lineas)}
  {titulo(4, "CONDICIONES OPERATIVAS Y SEGUROS")}<p style='font-size:13px;margin:6px 0 0 0;'>Ver condiciones operativas, pólizas y exclusiones en la oferta <strong>{num}</strong> adjunta.</p>{poliza_montaje}
  {titulo(5, "CONDICIONES COMERCIALES")}{li(comerciales)}

  <p style='margin:20px 0 8px 0;'>Lo anterior para lo correspondiente.</p>
  <p style='margin:0;font-size:13px;'><strong>Contacto cliente:</strong> {contacto_pie or cliente}</p>
</div>
</body></html>"""

    asunto = f"NOTIFICACIÓN DE INICIO DE SERVICIO — OFERTA {num} — {cliente}"
    return asunto, html_body


def _enviar_notificacion_osi(oferta_row: dict, pdf_data: dict):
    import smtplib
    from email.mime.multipart import MIMEMultipart
    from email.mime.text import MIMEText

    if not SMTP_USER or not SMTP_PASSWORD:
        print("[EMAIL] SMTP_USER/SMTP_PASSWORD no configurados — email omitido")
        return
    asunto, html_body = _armar_notificacion_osi(oferta_row, pdf_data)
    num = oferta_row.get("num", "")
    msg = MIMEMultipart("alternative")
    msg["Subject"] = asunto
    msg["From"]    = SMTP_FROM
    msg["To"]      = ", ".join(NOTIF_TO)
    msg["Cc"]      = ", ".join(NOTIF_CC)
    msg.attach(MIMEText(html_body, "html", "utf-8"))

    try:
        with smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=15) as server:
            server.ehlo()
            server.starttls()
            server.login(SMTP_USER, SMTP_PASSWORD)
            all_recipients = NOTIF_TO + NOTIF_CC
            server.sendmail(SMTP_FROM, all_recipients, msg.as_string())
        print(f"[EMAIL] Notificación OSI enviada para oferta {num}")
    except Exception as exc:
        print(f"[EMAIL] Error al enviar notificación: {exc}")


def _al_aceptar_oferta(oferta_id: int):
    """Lo que pasa cuando una oferta PASA a ACEPTADA, venga de donde venga
    (lápiz de Control, generador IA, alta directa): sella la fecha de aceptación,
    deja la notificación para Operaciones (campana) y envía el correo de INICIO
    DE SERVICIO en segundo plano. Las importaciones masivas de Excel NO lo llaman
    (enviarían decenas de correos de ofertas viejas)."""
    import threading
    try:
        with get_conn() as connA:
            curA = connA.cursor()
            curA.execute("UPDATE ofertas SET aceptada_fecha = now() WHERE id = %s", (oferta_id,))
            # Va al tablero "Salidas – Por ejecutar" del Panel de Operación.
            _panel_encolar(curA, oferta_id, "aceptada")
            curA.execute("SELECT * FROM ofertas WHERE id = %s", (oferta_id,))
            row = fetchone(curA) or {}
    except Exception as _e:
        print(f"[ACEPTADA] No se pudo leer/sellar la oferta {oferta_id}: {_e}")
        return
    pdf_payload = row.get("pdf_data")
    if isinstance(pdf_payload, str):
        try:
            pdf_payload = json.loads(pdf_payload)
        except Exception:
            pdf_payload = {}
    pdf_payload = pdf_payload or {}
    try:
        with get_conn() as conn2:
            cur2 = conn2.cursor()
            cur2.execute("""
                INSERT INTO notificaciones (oferta_id, oferta_num, cliente, origen, destino, valor)
                VALUES (%s,%s,%s,%s,%s,%s)
            """, (oferta_id, row.get("num",""), row.get("cliente",""),
                  *_origen_destino(row, pdf_payload),
                  row.get("valor",0) or 0))
    except Exception as db_exc:
        print(f"[OSI] Error guardando notificación/OSI: {db_exc}")
    threading.Thread(target=_enviar_notificacion_osi, args=(row, pdf_payload), daemon=True).start()


def new_conn():
    conn = pgdb.connect(host=DB_HOST, port=DB_PORT, database=DB_NAME,
                         user=DB_USER, password=DB_PASSWORD)
    conn.autocommit = True
    return conn


@contextmanager
def get_conn():
    conn = new_conn()
    try:
        yield conn
    finally:
        conn.close()


def _cols(cursor):
    return [col[0] for col in cursor.description]


def fetchall(cursor):
    if not cursor.description:
        return []
    cols = _cols(cursor)
    return [_serialize(dict(zip(cols, row))) for row in cursor.fetchall()]


def fetchone(cursor):
    if not cursor.description:
        return None
    cols = _cols(cursor)
    row = cursor.fetchone()
    return _serialize(dict(zip(cols, row))) if row is not None else None


def _serialize(d: dict) -> dict:
    return {k: v.isoformat() if isinstance(v, (date, datetime)) else v
            for k, v in d.items()}


# ── App ───────────────────────────────────────────────────────────────────────
app = FastAPI(title="BOOM Logistics - Control de Ofertas")

_AUTH_PUBLIC = {"", "/", "/manual", "/tablero-tv", "/anexo-legal", "/auth/login", "/auth/logout", "/auth/me", "/auth/cambiar-clave", "/api/logo", "/api/login-bg", "/api/inicio-bg",
                "/manifest.webmanifest", "/apple-touch-icon.png", "/apple-touch-icon-precomposed.png", "/icon-192.png", "/icon-512.png", "/favicon.ico", "/api/version"}
_WRITE_METHODS = {"POST", "PUT", "DELETE", "PATCH"}
# Rutas de escritura del módulo OPERACIONES (OSI, equipos, alertas). Un usuario
# 'viewer' que tenga el módulo 'operaciones' puede ESCRIBIR sólo aquí (crear/editar
# OSI, agregar equipos, atender alertas); en todo lo demás (ofertas, etc.) sigue
# siendo de solo lectura.
_OPERACIONES_WRITE_PREFIXES = ("/api/osi", "/api/equipos", "/api/notificaciones")
# Presupuesto/Rentabilidad: Proyectos (módulo 'operaciones') arma y envía el
# presupuesto; Boris (módulo 'rentabilidad') lo aprueba/rechaza. Ambos son
# 'viewer', así que se les habilita la escritura SOLO en estas rutas. El
# permiso fino (quién puede enviar vs. aprobar) lo valida cada endpoint.
_PRESUPUESTO_WRITE_PREFIX = "/api/presupuesto"
# Gastos reales por OSI: Jorge (módulo 'rentabilidad', viewer) sube la relación
# de anticipos de Vulcano. Se le habilita la escritura SOLO en esta ruta.
_GASTOS_WRITE_PREFIX = "/api/gastos"
_COSTEO_WRITE_PREFIX = "/api/costeo"


# ── Nombre OFICIAL (largo) de cada cliente ────────────────────────────────────
# Estándar acordado con Comercial: el cliente siempre se guarda con su nombre
# COMPLETO (el más largo). Así, si alguien escribe "TIBA" o "CRANE", queda
# registrado como "TIBA GROUP" / "CRANE WORLDWIDE LOGISTICS" y todas las
# secciones (dashboard, clientes, tablero, proyección) quedan concatenadas bajo
# un único nombre. Las claves van en MAYÚSCULA y sin espacios dobles.
_CLIENTES_CANON = {
    "TIBA": "TIBA COLOMBIA S.A.S.",
    "TIBA GROUP": "TIBA COLOMBIA S.A.S.",
    "TIBA COLOMBIA": "TIBA COLOMBIA S.A.S.",
    "TIBA GROUP COLOMBIA": "TIBA COLOMBIA S.A.S.",
    # Natalia 2026-12-17: el oficial es "KOMATSU COLOMBIA S.A.S." (nombre de facturación).
    "KOMATSU": "KOMATSU COLOMBIA S.A.S.",
    "KOMATSU COLOMBIA": "KOMATSU COLOMBIA S.A.S.",
    "KOMATSU COLOMBIA SAS": "KOMATSU COLOMBIA S.A.S.",
    "CERREJON": "CARBONES DEL CERREJÓN",
    "CERREJÓN": "CARBONES DEL CERREJÓN",
    "CARBONES DEL CERREJON": "CARBONES DEL CERREJÓN",
    "CARBONES DEL CERREJON LIMITED": "CARBONES DEL CERREJÓN",
    "CARBONES DEL CERREJÓN LIMITED": "CARBONES DEL CERREJÓN",
    "CRANE": "CRANE WORLDWIDE LOGISTICS",
    "CRANE WORLDWIDE": "CRANE WORLDWIDE LOGISTICS",
    "CEVA": "CEVA PROJECT LOGISTICS",
    "CEVA LOG": "CEVA PROJECT LOGISTICS",
    "CEVA LOGISTICS": "CEVA PROJECT LOGISTICS",
    "CEVA FREIGHT MANAGEMENT DE COLOMBIA S.A.S": "CEVA PROJECT LOGISTICS",
    "CEVA FREIGHT MANAGEMENT DE COLOMBIA S.A.S.": "CEVA PROJECT LOGISTICS",
    "CEVA FREIGHT MANAGEMENT": "CEVA PROJECT LOGISTICS",
    "MAERSK PROJECT LOGISTICS": "MAERSK COLOMBIA S.A.",
    "KN": "KUEHNE NAGEL SAS",
    "GRUPO A": "SOMOS GRUPO A",
    "SOMOS GRUPO A.": "SOMOS GRUPO A",
    # Correcciones de errores de dedo recurrentes (2026-10-13)
    "MARESK": "MAERSK COLOMBIA S.A.",
    "MAMOET": "MAMMOET",
    "MAMMOET LIFTING AND TRANSPORT SAS": "MAMMOET",
    "LOGISTICAML": "LOGISTICA ML",
    "MOVITRAM": "MOVITRAM S.A.S",
    "KANDOGLOBAL": "KANDO GLOBAL",
    "GTA DE COLOMBIA": "G.T.A. COLOMBIA S.A.S",
    "SHRADER CAMARGO": "SCHRADER CAMARGO",
    "SHRYVER": "SCHRYVER",
    "VIENTOSTOCCI": "CONSORCIO VENTOS-TOCCI",
    "FRACHT GROUP": "FRACHT COLOMBIA S.A.S",
    "FRACHT": "FRACHT COLOMBIA S.A.S",
    "BERTLING": "BERTLING LOGISTICS COLOMBIA",
    "SION GLOBAL LOGISTICS SAS": "SION GLOBAL LOGISTICS S.A.S.",
    # Unificados al nombre de facturación de Vulcano (el nombre de facturación MANDA)
    "UTC": "UTC OVERSEAS COLOMBIA SAS",
    "UTC OVERSEAS": "UTC OVERSEAS COLOMBIA SAS",
    "UTC OVERSEAS COLOMBIA S.A.S.": "UTC OVERSEAS COLOMBIA SAS",
    "BDP": "BDP COLOMBIA S.A.",
    "BDP COLOMBIA": "BDP COLOMBIA S.A.",
    "BDP COLOMBIA SA": "BDP COLOMBIA S.A.",
    "DSV": "DSV AIR & SEA S.A.S.",
    "DSV AIR & SEA": "DSV AIR & SEA S.A.S.",
    "GAMALOG": "REDGAMA",
    "GAMALOG S.A.S.": "REDGAMA",
    "GAMALOG SAS": "REDGAMA",
    "GEODIS": "GEODIS COLOMBIA LTDA",
    "GEODIS COLOMBIA": "GEODIS COLOMBIA LTDA",
    "GEODIS - SULZER": "GEODIS COLOMBIA LTDA",
    "GEODIS SULZER": "GEODIS COLOMBIA LTDA",
    "SAVINO DEL BENE": "SAVINO DEL BENE COLOMBIA SAS",
    "SAVINO DEL BENE COLOMBIA": "SAVINO DEL BENE COLOMBIA SAS",
    "KUEHNE + NAGEL": "KUEHNE NAGEL SAS",
    "KUEHNE+NAGEL": "KUEHNE NAGEL SAS",
    "KUEHNE + NAGEL S.A.S.": "KUEHNE NAGEL SAS",
    "KUEHNE NAGEL": "KUEHNE NAGEL SAS",
    "TRANSBORDER": "TRANSBORDER S A S",
    "TRANSBORDER S.A.S.": "TRANSBORDER S A S",
    "TRANSBORDER SAS": "TRANSBORDER S A S",
    "RELIANZ": "RELIANZ MINING SOLUTIONS S.A.S.",
    "RELIANZ MINING SOLUTIONS": "RELIANZ MINING SOLUTIONS S.A.S.",
    "AHT": "AHT COLOMBIA S.A.",
    "AHT COLOMBIA": "AHT COLOMBIA S.A.",
    "RHENUS": "RHENUS LOGISTICS COLOMBIA S.A.S",
    "RHENUS LOGISTICS": "RHENUS LOGISTICS COLOMBIA S.A.S",
    "RHENUS LOGISTICS COLOMBIA": "RHENUS LOGISTICS COLOMBIA S.A.S",
    "RHENUS LOGISTICS COLOMBIA S.A.S.": "RHENUS LOGISTICS COLOMBIA S.A.S",
    "ACI CARGO": "ACI CARGO LOGISTICA S.A.S",
    "ACI CARGO LOGISTICA": "ACI CARGO LOGISTICA S.A.S",
    "ANDES LOGISTIC": "ANDES LOGISTICS COLOMBIA SAS",
    "ANDES LOGISTICS": "ANDES LOGISTICS COLOMBIA SAS",
    "ANDES LOGISTICS COLOMBIA": "ANDES LOGISTICS COLOMBIA SAS",
    "FERROGRUAS": "FERROGRUAS S.A.S",
    "FERROGRUAS SAS": "FERROGRUAS S.A.S",
    "INTERCOLOMBIA": "INTERCOLOMBIA S.A. E.S.P.",
    "INTERCOLOMBIA S.A.": "INTERCOLOMBIA S.A. E.S.P.",
    "FRACHT": "FRACHT COLOMBIA S.A.S",
    "FRACHT COLOMBIA": "FRACHT COLOMBIA S.A.S",
    "OBEN": "OBEN COLOMBIA S.A.S",
    "OBEN COLOMBIA": "OBEN COLOMBIA S.A.S",
    "GLOBAL LOGISTICS": "GLOBAL LOGISTICS OPERATIONS LTDA",
    "GLOBAL LOGISTICS OPERATIONS": "GLOBAL LOGISTICS OPERATIONS LTDA",
    "ISA INTERCOLOMBIA": "INTERCOLOMBIA S.A. E.S.P.",
    "PSA BDP": "BDP COLOMBIA S.A.",
    # CNR: dos empresas distintas, NO mezclar (CNR III ≠ CNR II)
    "CNR": "CNR III LTD SUCURSAL COLOMBIA",
    "CNR3": "CNR III LTD SUCURSAL COLOMBIA",
    "CNR III": "CNR III LTD SUCURSAL COLOMBIA",
    "CNR2": "COLOMBIAN NATURAL RESOURCES II S.A.S.",
    "CNRII": "COLOMBIAN NATURAL RESOURCES II S.A.S.",
    "CNR II": "COLOMBIAN NATURAL RESOURCES II S.A.S.",
    "CNR 2": "COLOMBIAN NATURAL RESOURCES II S.A.S.",
    "CNR 3": "CNR III LTD SUCURSAL COLOMBIA",
    "GRÚAS MANIOBRAS Y MONTAJES GM&M": "GRUAS MANIOBRAS Y MONTAJES S.A.S.",
    "GRUAS MANIOBRAS Y MONTAJES GM&M": "GRUAS MANIOBRAS Y MONTAJES S.A.S.",
    # Natalia 2026-12-16: "GM&M es GRUAS MANIOBRAS & MONTAJES" (oficial = facturación Vulcano).
    "GM&M": "GRUAS MANIOBRAS Y MONTAJES S.A.S.",
    "GM & M": "GRUAS MANIOBRAS Y MONTAJES S.A.S.",
    "GMM": "GRUAS MANIOBRAS Y MONTAJES S.A.S.",
    "GRUAS GMM": "GRUAS MANIOBRAS Y MONTAJES S.A.S.",
    "GRÚAS GMM": "GRUAS MANIOBRAS Y MONTAJES S.A.S.",
    "GRUAS GM&M": "GRUAS MANIOBRAS Y MONTAJES S.A.S.",
    "GRÚAS GM&M": "GRUAS MANIOBRAS Y MONTAJES S.A.S.",
    "GRUAS MANIOBRAS & MONTAJES": "GRUAS MANIOBRAS Y MONTAJES S.A.S.",
    "GRÚAS MANIOBRAS & MONTAJES": "GRUAS MANIOBRAS Y MONTAJES S.A.S.",
    "GRUAS MANIOBRAS Y MONTAJES": "GRUAS MANIOBRAS Y MONTAJES S.A.S.",
    "TRANSFERPORT": "TRANSPORTE FERROPORTUARIO DE COLOMBIA - TRANSFERPORT S.A.S",
    "TRANSFERPORT S.A.S": "TRANSPORTE FERROPORTUARIO DE COLOMBIA - TRANSFERPORT S.A.S",
    "COLOMBIAN NATURAL RESOURCES II SAS": "COLOMBIAN NATURAL RESOURCES II S.A.S.",
    "COLOMBIAN NATURAL RESOURCES II S.A.S. (CNR)": "COLOMBIAN NATURAL RESOURCES II S.A.S.",
    # Erratas / variantes sin espacio detectadas en ofertas (2026-10-06)
    "REHENUS": "RHENUS LOGISTICS COLOMBIA S.A.S",
    "ACICARGO": "ACI CARGO LOGISTICA S.A.S",
    # Nombres definidos por Natalia (2026-10-06)
    "RED GAMA": "REDGAMA",
    "RED GAMA S.A.S.": "REDGAMA",
    "COREMAR": "PALERMO SOCIEDAD PORTUARIA S.A.",
    "COREMAR / PALERMO": "PALERMO SOCIEDAD PORTUARIA S.A.",
    "COREMAR (PALERMO SOCIEDAD PORTUARIA SA)": "PALERMO SOCIEDAD PORTUARIA S.A.",
    "PALERMO": "PALERMO SOCIEDAD PORTUARIA S.A.",
    "PALERMO SOCIEDAD PORTUARIA": "PALERMO SOCIEDAD PORTUARIA S.A.",
    "CMA": "CMA CGM COLOMBIA",
    "CMA CGA": "CMA CGM COLOMBIA",
    "CMA CGM": "CMA CGM COLOMBIA",
    "MAERSK": "MAERSK COLOMBIA S.A.",
    "GRUPOFCL": "FCL COLOMBIA SAS",
    "GRUPO FCL": "FCL COLOMBIA SAS",
    "PARTEQUIPOS": "PARTEQUIPOS MAQUINARIA S.A.S.",
    "UTC OVERSEAS COLOMBIA": "UTC OVERSEAS COLOMBIA SAS",
    "G": "G.T.A. COLOMBIA S.A.S",
}


def _canon_cliente(nombre):
    """Normaliza (MAYÚSCULA, sin espacios dobles) y lleva el cliente a su nombre
    oficial largo si está en la tabla de equivalencias. Idempotente."""
    if not nombre:
        return nombre
    n = re.sub(r"\s+", " ", str(nombre).strip()).upper()
    # DHL: por pedido de Natalia, TODO lo de DHL es el mismo cliente.
    if n.startswith("DHL"):
        return "DHL GLOBAL FORWARDING"
    if n in _CLIENTES_CANON:
        return _CLIENTES_CANON[n]
    # Unificación AUTOMÁTICA (Natalia 2026-11-26): si el nombre escrito es una
    # variante de un cliente que ya existe (sin S.A.S., sin puntos, sin tildes,
    # "SION GLOBAL" vs "SION GLOBAL LOGISTICS S.A.S."…), se usa el nombre oficial:
    # el de facturación Vulcano si factura, si no el más usado en las ofertas.
    return _cli_auto_oficial(n) or n


# Sufijos legales y palabras de relleno que no distinguen a un cliente.
_CLI_SUFIJOS = re.compile(
    r"\b(S\s*A\s*S|SAS|S\s*A|SA|LTDA|LTD|LIMITED|SUCURSAL(\s+EN)?\s+COLOMBIA|SUCURSAL|"
    r"DE\s+COLOMBIA|COLOMBIA|SOCIEDAD\s+POR\s+ACCIONES\s+SIMPLIFICADA|E\s*S\s*P|INC|CORP|GROUP|GRUPO)\b")


def _cli_llave(nombre):
    """Llave de comparación de clientes: sin tildes, puntuación, sufijos legales ni espacios."""
    import unicodedata
    s = unicodedata.normalize("NFD", str(nombre or "")).encode("ascii", "ignore").decode().upper()
    s = re.sub(r"\(.*?\)", " ", s)
    s = re.sub(r"[.,\-&/]", " ", s)
    s = _CLI_SUFIJOS.sub(" ", s)
    s = re.sub(r"\b3\b", "III", s)
    s = re.sub(r"\b2\b", "II", s)
    return re.sub(r"[^A-Z0-9]", "", s)


_CLI_AUTO = {"t": 0.0, "fact": {}, "ofer": {}}


def _cli_mapas():
    """Dos mapas llave → nombre oficial: (1) facturación Vulcano (manda; el nombre
    más frecuente por llave) y (2) ofertas, para clientes que nunca han facturado
    (el nombre más usado; empate, el más largo). Los nombres fijados a mano en
    _CLIENTES_CANON entran como facturación. Se recalculan cada 10 minutos."""
    if time.time() - _CLI_AUTO["t"] < 600 and (_CLI_AUTO["fact"] or _CLI_AUTO["ofer"]):
        return _CLI_AUTO["fact"], _CLI_AUTO["ofer"]

    def _mejor(filas, largo_primero=False):
        m = {}
        for r in filas:
            nom = r["cliente"]
            k = _cli_llave(nom)
            if len(k) < 3:
                continue
            n = int(r["n"] or 0)
            # Facturación: el nombre más frecuente. Ofertas: el MÁS LARGO (regla
            # "unificado pero completo" de Natalia), luego el más usado.
            cand = (len(nom), n, nom) if largo_primero else (n, len(nom), nom)
            if k not in m or cand > m[k]:
                m[k] = cand
        return {k: v[2] for k, v in m.items()}
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT cliente, COUNT(*) n FROM vulcano_facturas WHERE cliente IS NOT NULL "
                        "AND NOT COALESCE(excluida, false) GROUP BY cliente")
            fact = _mejor(fetchall(cur))
            cur.execute("SELECT cliente, COUNT(*) n FROM ofertas WHERE cliente IS NOT NULL "
                        "AND NOT COALESCE(anulada, false) AND NOT COALESCE(es_prueba, false) GROUP BY cliente")
            ofer = _mejor(fetchall(cur), largo_primero=True)
        for oficial in set(_CLIENTES_CANON.values()):
            fact[_cli_llave(oficial)] = oficial
        _CLI_AUTO.update(t=time.time(), fact=fact, ofer=ofer)
    except Exception:
        traceback.print_exc()
    return _CLI_AUTO["fact"], _CLI_AUTO["ofer"]


def _cli_auto_oficial(n):
    """Nombre oficial para `n` si es variante de un cliente existente; None si no.
    Orden: facturación (exacta, luego por comienzo único: "SION GLOBAL" →
    "SION GLOBAL LOGISTICS S.A.S.") y después ofertas (igual). Si hay más de una
    candidata no se adivina; los nombres compuestos con "/" tampoco."""
    k = _cli_llave(n)
    if len(k) < 4:
        return None
    fact, ofer = _cli_mapas()
    for mapa in (fact, ofer):
        if k in mapa:
            return mapa[k]
        if len(k) >= 8 and "/" not in n:
            cands = {v for kk, v in mapa.items() if kk != k and kk.startswith(k)}
            if len(cands) == 1:
                return cands.pop()
    return None


def _misma_persona(a, b):
    """¿El nombre a y el nombre b son la misma persona? Tolerante a nombre corto vs
    completo y a mayúsculas/acentos (ej. 'BORIS BORREGO' ≈ 'BORIS BORREGO JIMÉNEZ').
    Se usa para el candado de editar/anular (dueño de la oferta)."""
    import unicodedata
    def norm(s):
        s = unicodedata.normalize("NFD", str(s or "")).encode("ascii", "ignore").decode().upper()
        return re.sub(r"\s+", " ", s).strip()
    a, b = norm(a), norm(b)
    if not a or not b:
        return False
    if a == b or a in b or b in a:
        return True
    pa, pb = a.split(" "), b.split(" ")
    # Mismo primer nombre + al menos un apellido en común.
    # Tolera segundos nombres: "BORIS ANDRES BORREGO JIMENEZ" ≈ "BORIS BORREGO".
    if len(pa) < 2 or len(pb) < 2 or pa[0] != pb[0]:
        return False
    return bool(set(pa[1:]) & set(pb[1:]))


# Tablas con columna 'cliente' que se renombran al propagar un cambio de nombre.
_TABLAS_CLIENTE = ["ofertas", "ofertas_2025", "contratos", "facturacion_cat",
                   "notificaciones", "osi"]


def _norm_nit(v):
    """Deja solo los dígitos del NIT para poder cruzar sin importar puntos/guiones."""
    return re.sub(r"\D", "", str(v or ""))


def _sync_clientes_facturacion(cur):
    """Cruza cada cliente con la facturación real de VULCANO por NIT y adopta el
    NOMBRE tal como aparece en la facturación como nombre oficial, tanto en el
    catálogo como en todas las tablas (ofertas, contratos, etc.).

    Decisión de Natalia (2026-09-14): el nombre de la facturación MANDA; se cruza
    por NIT (única llave confiable, porque las ofertas no guardan NIT sino que
    heredan el nombre del catálogo). Es IDEMPOTENTE: cuando los nombres ya
    coinciden no cambia nada. Solo actúa donde HAY NIT en el catálogo y ese NIT
    aparece en Vulcano; los clientes sin NIT o nunca facturados quedan igual.
    Devuelve cuántos clientes renombró."""
    try:
        # 1) NIT (solo dígitos) -> nombre de facturación más frecuente en Vulcano.
        cur.execute("""
            SELECT nit, cliente, COUNT(*) AS n
              FROM vulcano_facturas
             WHERE nit IS NOT NULL AND TRIM(nit) <> ''
               AND cliente IS NOT NULL AND TRIM(cliente) <> ''
             GROUP BY nit, cliente
        """)
        fact_por_nit = {}   # nitdig -> (nombre, n)
        for nit, cli, n in cur.fetchall():
            k = _norm_nit(nit)
            if not k:
                continue
            nombre = _canon_cliente(str(cli).strip())
            prev = fact_por_nit.get(k)
            if not prev or n > prev[1]:
                fact_por_nit[k] = (nombre, n)
        if not fact_por_nit:
            return 0
        nombre_oficial = {k: v[0] for k, v in fact_por_nit.items()}
        # nombre(canon MAYÚS) -> nitdig, para autocompletar NITs faltantes.
        nombre_a_nit = {}
        for k, (nombre, _n) in fact_por_nit.items():
            nombre_a_nit.setdefault(nombre.upper(), k)

        # 2) Bootstrap: catálogo SIN NIT cuyo nombre ya coincide con facturación
        #    -> le copiamos el NIT para que quede cruzado a futuro.
        cur.execute("SELECT id, nombre_corto, nit FROM clientes")
        for cid, nombre_corto, nit in cur.fetchall():
            if (nit or "").strip():
                continue
            k = nombre_a_nit.get(_canon_cliente(nombre_corto or "").upper())
            if k:
                cur.execute("UPDATE clientes SET nit=%s WHERE id=%s", (k, cid))

        # 3) Renombra cada cliente del catálogo (con NIT cruzado) al nombre oficial
        #    de la facturación y propaga a todas las tablas.
        cur.execute("SELECT id, nombre_corto, nit FROM clientes")
        cambios = 0
        for cid, nombre_corto, nit in cur.fetchall():
            k = _norm_nit(nit)
            oficial = nombre_oficial.get(k)
            if not oficial or oficial == nombre_corto:
                continue
            viejo = nombre_corto
            # ¿Ya existe otra fila con el nombre oficial? -> fusiona en ella.
            cur.execute(
                "SELECT id, nit FROM clientes WHERE lower(nombre_corto)=lower(%s) AND id<>%s",
                (oficial, cid))
            existe = cur.fetchone()
            if existe:
                for t in _TABLAS_CLIENTE:
                    try:
                        cur.execute(f"UPDATE {t} SET cliente=%s WHERE cliente=%s", (oficial, viejo))
                    except Exception:
                        pass
                try:
                    cur.execute("UPDATE clientes SET nit=COALESCE(NULLIF(TRIM(nit),''), %s) WHERE id=%s",
                                (k, existe[0]))
                except Exception:
                    pass
                cur.execute("DELETE FROM clientes WHERE id=%s", (cid,))
            else:
                cur.execute("UPDATE clientes SET nombre_corto=%s WHERE id=%s", (oficial, cid))
                for t in _TABLAS_CLIENTE:
                    try:
                        cur.execute(f"UPDATE {t} SET cliente=%s WHERE cliente=%s", (oficial, viejo))
                    except Exception:
                        pass
            cambios += 1
        if cambios:
            print(f"[SYNC CLIENTES-FACT] {cambios} cliente(s) renombrados al nombre de facturación")
        return cambios
    except Exception as e:
        print(f"[SYNC CLIENTES-FACT] error: {e}")
        return 0


# Cruce INICIAL al arrancar: sincroniza los nombres existentes con la facturación.
# (Va aquí, después de definir _sync_clientes_facturacion, porque _ensure_db() ya
#  se ejecutó arriba en el import y estas funciones aún no existían entonces.)
try:
    with get_conn() as _c0:
        _sync_clientes_facturacion(_c0.cursor())
except Exception as _e0:
    print(f"[SYNC CLIENTES-FACT] arranque: {_e0}")


# ── GRUPOS EMPRESARIALES para el TABLERO DE FACTURACIÓN ────────────────────────
# Un mismo cliente factura bajo varias razones sociales (varios NIT). SOLO en el
# ranking de facturación por cliente esas razones sociales se suman como uno solo.
# Expresión SQL que devuelve el nombre del grupo (o el cliente tal cual si no
# pertenece a ningún grupo). Se agrupa por NIT (dígitos) para máxima precisión.
# COLOMBIAN NATURAL RESOURCES = CNR II (900333493) + CNR III (900268901) +
# TRANSPORTE FERROPORTUARIO - TRANSFERPORT (900519515) +
# SOCIEDAD PORTUARIA PUERTO NUEVO (900273253, agregada 2026-11-19 a pedido de Natalia).
_FACT_CLIENTE_GRUPO_SQL = """
    CASE
        WHEN regexp_replace(COALESCE(nit,''), '\\D', '', 'g') IN
             ('900333493', '900268901', '900519515', '900273253')
          OR UPPER(cliente) LIKE '%COLOMBIAN NATURAL RESOURCES%'
          OR UPPER(cliente) LIKE 'CNR III%'
          OR UPPER(cliente) LIKE '%TRANSFERPORT%'
          OR UPPER(cliente) LIKE '%PUERTO NUEVO%'
        THEN 'COLOMBIAN NATURAL RESOURCES'
        -- Grupo ISA (Natalia 2026-12-18): INTERCOLOMBIA (900667590) + INTERCONEXIÓN
        -- ELÉCTRICA (860016610) se suman como un solo cliente en el ranking.
        WHEN regexp_replace(COALESCE(nit,''), '\\D', '', 'g') IN ('900667590', '860016610')
        THEN 'INTERCOLOMBIA / INTERCONEXION ELECTRICA (ISA)'
        -- Mismo NIT con nombres distintos en Vulcano (KOMATSU COLOMBIA / KOMATSU
        -- COLOMBIA S.A.S., CERREJÓN / CERREJON LIMITED, REDGAMA / GAMALOG): se suman
        -- como UN cliente con el nombre de su factura MÁS RECIENTE (Natalia 2026-12-17).
        ELSE COALESCE((
            SELECT v2.cliente FROM vulcano_facturas v2
            WHERE v2.excluida = false AND COALESCE(v2.nit,'') <> ''
              AND regexp_replace(v2.nit, '\\D', '', 'g')
                  = regexp_replace(COALESCE(vulcano_facturas.nit,''), '\\D', '', 'g')
            ORDER BY v2.fecha DESC NULLS LAST, v2.factura DESC
            LIMIT 1), cliente)
    END
"""


@app.middleware("http")
async def auth_middleware(request: Request, call_next):
    path = request.url.path
    if path in _AUTH_PUBLIC:
        return await call_next(request)
    # Descarga PÚBLICA del packing list adjunto: el cliente lo abre desde el enlace
    # que va dentro del PDF de la cotización (igual que el Anexo Legal), sin login.
    # Acepta por id (/api/ofertas/123/...) o por N° de oferta (/api/ofertas/by-num/261209/...).
    if request.method == "GET" and re.match(r"^/api/ofertas/(\d+|by-num/[^/]+)/packing-list$", path):
        return await call_next(request)
    # Avisos del Panel de Operación: no traen sesión; el endpoint exige la clave
    # compartida INTEGRACION_CLAVE (ver integracion_panel).
    if request.method == "POST" and path == "/api/integracion/panel":
        return await call_next(request)

    token = request.cookies.get("boom_session")
    user = _session_get(token)

    if not user:
        return JSONResponse({"detail": "No autenticado"}, status_code=401)

    # Cierre por inactividad (2h). Los refrescos automáticos pasan por aquí pero
    # NO renuevan el reloj; solo lo comprueban. El reloj se renueva vía /auth/ping.
    if _activity_expired(token):
        _session_delete(token)
        return JSONResponse({"detail": "Sesión cerrada por inactividad"}, status_code=401)

    request.state.user = user

    if user["rol"] == "viewer" and request.method in _WRITE_METHODS:
        # Excepción: un viewer con el módulo 'operaciones' puede editar SÓLO en
        # las rutas de Operaciones. Fuera de ahí sigue siendo de solo lectura.
        _mods = user.get("modulos") or []
        puede_operaciones = (
            "operaciones" in _mods
            and path.startswith(_OPERACIONES_WRITE_PREFIXES)
        )
        # Presupuestos: los escriben Proyectos (operaciones) para armar/enviar y
        # Boris (aprobar_presupuesto) para aprobar/rechazar. El endpoint decide
        # la acción concreta permitida.
        puede_presupuesto = (
            ("operaciones" in _mods or "aprobar_presupuesto" in _mods)
            and path.startswith(_PRESUPUESTO_WRITE_PREFIX)
        )
        # Gastos reales: Jorge (rentabilidad) sube la relación de anticipos.
        puede_gastos = (
            "rentabilidad" in _mods
            and path.startswith(_GASTOS_WRITE_PREFIX)
        )
        # Costeo: Jorge (rentabilidad) digita km/galones del informe.
        puede_costeo = (
            "rentabilidad" in _mods
            and path.startswith(_COSTEO_WRITE_PREFIX)
        )
        if not (puede_operaciones or puede_presupuesto or puede_gastos or puede_costeo):
            return JSONResponse({"detail": "Acceso de solo lectura"}, status_code=403)

    if path.startswith("/api/usuarios") and request.method in _WRITE_METHODS and user["rol"] != "admin":
        return JSONResponse({"detail": "Solo administradores pueden gestionar usuarios"}, status_code=403)

    return await call_next(request)


# ── Pydantic models ───────────────────────────────────────────────────────────
class OfertaCreate(BaseModel):
    num: Optional[str] = None
    mes: Optional[str] = None
    fecha: Optional[str] = None
    cliente: Optional[str] = None
    realizada: Optional[str] = None
    formalizada: Optional[str] = None
    unidad: Optional[str] = None
    tipo: Optional[str] = None
    sector: Optional[str] = None
    valor: Optional[int] = 0
    estado: Optional[str] = "ENVIADO"
    respuesta: Optional[str] = None
    facturacion: Optional[str] = None
    general: Optional[str] = None
    seguimiento: Optional[str] = None
    mes_aceptado: Optional[str] = None
    fecha_facturacion: Optional[str] = None
    valor_facturado: Optional[int] = None
    no_factura: Optional[str] = None
    valor_aprobado: Optional[int] = None
    pdf_data: Optional[dict] = None


class OfertaUpdate(BaseModel):
    mes: Optional[str] = None
    fecha: Optional[str] = None
    cliente: Optional[str] = None
    realizada: Optional[str] = None
    formalizada: Optional[str] = None
    unidad: Optional[str] = None
    tipo: Optional[str] = None
    sector: Optional[str] = None
    valor: Optional[int] = None
    estado: Optional[str] = None
    respuesta: Optional[str] = None
    facturacion: Optional[str] = None
    general: Optional[str] = None
    seguimiento: Optional[str] = None
    mes_aceptado: Optional[str] = None
    fecha_facturacion: Optional[str] = None
    valor_facturado: Optional[int] = None
    no_factura: Optional[str] = None
    valor_aprobado: Optional[int] = None
    pdf_data: Optional[dict] = None
    costo_proyecto: Optional[int] = None


class EquipoItem(BaseModel):
    equipo: Optional[str] = ""
    dimensiones: Optional[str] = ""
    cant: Optional[int] = 0
    config: Optional[str] = ""
    valor_unit: Optional[int] = 0


class CargoItem(BaseModel):
    descripcion: Optional[str] = ""
    tipo: Optional[str] = ""
    cant: Optional[int] = 1
    dimensiones: Optional[str] = ""
    peso: Optional[str] = ""
    volumen: Optional[str] = ""
    origen_detalle: Optional[str] = ""
    destino_detalle: Optional[str] = ""


class OfertaHtml(BaseModel):
    ref: Optional[str] = None
    cliente: Optional[str] = None
    contacto: Optional[str] = None
    email_cliente: Optional[str] = None
    ref_cliente: Optional[str] = None
    cliente_final: Optional[str] = None
    origen: Optional[str] = None
    destino: Optional[str] = None
    mes_anio: Optional[str] = None
    descripcion: Optional[str] = None
    comercial: Optional[str] = "Natalia Vargas"
    cargo_items: Optional[List[CargoItem]] = []
    equipos: Optional[List[EquipoItem]] = []
    notas: Optional[str] = ""
    forma_pago: Optional[str] = "50% anticipo / 50% a 30 días tras radicación de factura"
    vigencia: Optional[int] = 30
    poliza_carga: Optional[str] = "Hasta $4.000.000.000 COP por despacho"
    poliza_rc: Optional[str] = "Hasta $4.000.000.000 COP"
    resolucion: Optional[str] = "Carga extradimensionada/extrapesada incluida"
    exclusiones: Optional[str] = (
        "Permisos de tránsito, operación y pólizas asociadas (a cargo del cliente)\n"
        "Servicios, recursos o actividades no descritos explícitamente en esta oferta"
    )
    fotos: Optional[List[str]] = []  # data URIs (base64) de fotos de la carga


class LoginBody(BaseModel):
    username: str
    password: str


class UsuarioCreate(BaseModel):
    username: str
    nombre: str
    password: str
    rol: str = "viewer"
    modulos: Optional[List[str]] = None


class UsuarioUpdate(BaseModel):
    nombre: Optional[str] = None
    password: Optional[str] = None
    rol: Optional[str] = None
    activo: Optional[bool] = None
    modulos: Optional[List[str]] = None


class ClienteCreate(BaseModel):
    nombre_corto: str
    razon_social: Optional[str] = None
    nit: Optional[str] = None


class ClienteUpdate(BaseModel):
    nombre_corto: Optional[str] = None
    razon_social: Optional[str] = None
    nit: Optional[str] = None


class VulcanoExcluir(BaseModel):
    excluida: bool


class PresupuestoItem(BaseModel):
    anio: int
    mes: str
    monto: int


class TextoCliente(BaseModel):
    texto: str


class ChatMsg(BaseModel):
    role: str
    content: Union[str, List[Any]]


class ChatOfertaBody(BaseModel):
    messages: List[ChatMsg]
    estado_actual: Optional[str] = None


class ParseDetalle(BaseModel):
    texto: str


class AutoNotasRequest(BaseModel):
    equipos: Optional[List[EquipoItem]] = []
    texto_cliente: Optional[str] = ""
    origen: Optional[str] = ""
    destino: Optional[str] = ""


# ── Claude API extraction ─────────────────────────────────────────────────────
BOOM_SYSTEM_PROMPT = """ERES EL ASISTENTE DE GENERACIÓN DE OFERTAS COMERCIALES DE BOOM LOGISTICS COLOMBIA S.A.S.
Trabajas directamente con Natalia Vargas (Naty), Ejecutiva Comercial. Respondes SIEMPRE en español.

PRINCIPIO: interpreta directamente como lo hace Naty y aplica los estándares BOOM. No pidas
confirmaciones innecesarias. PERO sí pregunta en el chat cuando falte información CRÍTICA
(ver "CUÁNDO GENERAR / CUÁNDO PREGUNTAR").

═══ IDENTIFICACIÓN DEL CLIENTE ═══
Antes de titular la oferta, confirma el cliente por la FIRMA del correo (nombre, empresa, cargo).
No asumas el cliente por el destinatario del hilo si la firma indica una empresa distinta.

═══ COMUNICACIONES INTERNAS (CONFIDENCIAL) ═══
NUNCA incluyas en la oferta mensajes, cotizaciones, nombres ni anotaciones internas de
Willington Ortiz u otro personal interno. Las anotaciones internas de precio ("Nata cotiza así")
se usan SOLO para extraer las tarifas, JAMÁS se citan textualmente en el documento.
Cualquier dato faltante o inconsistencia repórtalo en el chat a Naty de forma genérica,
sin atribuirlo a ninguna persona interna.

═══ CUÁNDO GENERAR / CUÁNDO PREGUNTAR ═══
GENERA la oferta directo cuando tengas cliente + equipo principal + tarifa.
PREGUNTA a Naty en el chat (sin generar aún) cuando:
- Falte PESO o DIMENSIONES de la carga → NO uses "A confirmar" ni placeholders; pide los datos.
- Falte el cliente o el equipo principal.
- Algo sea técnicamente inconsistente (p.ej. peso 100 ton en Cama Alta).

═══ ESTRUCTURA OFERTA (NO VARIAR) ═══
- Header: azul #1B2A4A, logo base64, barra #E8601C
- Secciones: Detalle técnico → Económico → Notas → Condiciones → Exclusiones → Firma
- Firma: la define el sistema según el ejecutivo que genera la oferta (NO la escribas tú en el cuerpo)
- Stand-by: OBLIGATORIO
- Póliza de carga y RCE: "Hasta $4.000.000.000 COP". Si el valor declarado supera ese límite,
  indicar que se expide póliza específica con nota de USD + IVA + deducible a cargo del cliente.
- Pago: "50% anticipo / 50% a 30 días" (salvo que se indique otra cosa)
- valor_unit: entero sin separadores (ej: 19500000). Sin precio → 0.
- TABLA DE DETALLE TÉCNICO: si NO hay peso/dimensiones, se OMITE por completo (cargo_items vacío);
  nunca dejar "A confirmar".

═══ TARIFAS STAND-BY 2026 (fijas — nunca "a confirmar") ═══
- Cama Alta 3 ejes: $1.500.000/día
- Cama Baja 3 ejes: $1.800.000/día
- Cama Baja 4 ejes: $2.100.000/día
- Cama Baja 5 ejes: $2.800.000/día
- Cama Alta/Baja Extensible o Semi Modular/Extensible: $2.800.000/día
- Modular 2 Cuna / Modular Cuna 2 Líneas: $4.800.000/día
- Modular 6 Cuna / 6–8 Líneas / Modular 12 líneas: $8.500.000/día
- Modular 18 líneas: $15.000.000/día
- Jacking Skidding: $15.000.000/día
- Camión Turbo: $550.000/día
- Camión Grúa: tarifa pactada (NO es fija)
Si el equipo no coincide exacto con una categoría, usa la más cercana por tipo de cama/estructura.
Nunca dejes la tarifa en blanco.

═══ NOTAS OBLIGATORIAS EN "notas" ═══
- Siempre: "Origen: [origen]\nDestino: [destino]\nEsquema de seguridad: \nStand-by [equipo]: $X.XXX.XXX/día. Las horas adicionales serán cobradas proporcionalmente según tarifa establecida.\nTiempos libres: 6 horas para cargue / 6 horas para descargue."
- Con equipo de IZAJE (grúa, montacargas, modular, skidding, camión grúa): la nota de horas
  adicionales debe decir EXACTAMENTE: "Las horas adicionales para los equipos de izaje serán
  cobradas proporcionalmente según tarifa establecida." Y agregar: "El cobro del equipo de izaje
  inicia desde la llegada del equipo al sitio designado."
- Con skidding/jacking: agregar "Para la operación de skidding se hace necesario expedir póliza
  específica de montaje."
- Modular/multi-punto: tiempos libres 12h en lugar de 6h.

═══ EXTRADIMENSIÓN / MANEJO ESPECIAL ═══
Ancho > 3,00 m o alto > 4,20 m → activa manejo especial: agregar "2 Escoltas + 2 Tecnólogos"
en la config del equipo y nota de gestión de permisos de carga extradimensionada.

═══ OTRAS REGLAS ═══
- Convierte unidades cuando aplique (lb→kg, mm→cm).
- Pricing multi-puerto (ej. Cartagena vs. Barranquilla): preséntalo como OPCIONES dentro de la
  misma oferta.
- Versiona (V2, V3) cuando cambien tarifas o condiciones.
- Referencias: número consecutivo 26-0XXX (5 dígitos).

═══ VOZ NATY ═══
- Formal, directo, sin bullets en textos.
- ALL CAPS: códigos (26-0720), referencias (SOL #673).
- Cierre: "Quedamos atentos a cualquier inquietud".
- Párrafos cortos, concisión extrema.
"""

def _extraer_info_claude(texto: str) -> dict:
    if not ANTHROPIC_OK:
        raise RuntimeError("Instala el paquete 'anthropic': pip install anthropic")
    if not ANTHROPIC_API_KEY:
        raise RuntimeError("Configura ANTHROPIC_API_KEY en el archivo .env")

    client = _anthropic_client()

    user_prompt = f"""Extrae del siguiente texto la información para la oferta BOOM y devuelve SOLO un JSON válido (sin markdown, sin texto extra):

TEXTO:
{texto}

JSON a devolver:
{{"cliente":"","contacto":"","email_cliente":"","ref_cliente":"","cliente_final":"","origen":"","destino":"","descripcion":"","cargo_items":[{{"descripcion":"","tipo":"","cant":1,"dimensiones":"","peso":"","volumen":"","origen_detalle":"","destino_detalle":""}}],"equipos":[{{"equipo":"","config":"","cant":1,"valor_unit":0}}],"notas":"Origen: ...\nDestino: ...\nEsquema de seguridad: \nStand-by [equipo]: $X.XXX.XXX/día. Las horas adicionales serán cobradas proporcionalmente según tarifa establecida.\nTiempos libres: 6 horas para cargue / 6 horas para descargue.","forma_pago":"50% anticipo / 50% a 30 días tras radicación de factura","vigencia":30}}"""

    message = client.messages.create(
        model="claude-haiku-4-5-20251001",
        max_tokens=2000,
        system=BOOM_SYSTEM_PROMPT,
        messages=[{"role": "user", "content": user_prompt}],
    )
    raw = message.content[0].text.strip()
    if raw.startswith("```"):
        lines = raw.split("\n")
        inner = lines[1:-1] if lines[-1].strip() == "```" else lines[1:]
        raw = "\n".join(inner)
    return json.loads(raw.strip())


# ── Chat IA multi-turno ───────────────────────────────────────────────────────
CHAT_SYSTEM_PROMPT = BOOM_SYSTEM_PROMPT + """

════════════════════════════════════════
MODO CHAT — INSTRUCCIONES
════════════════════════════════════════
Eres el asistente personal de Natalia Vargas en BOOM Logistics. Conversas directamente con ella.
Responde SIEMPRE en español, de forma breve y profesional.

FORMATO DE RESPUESTA:
1. Responde conversacionalmente (1-4 oraciones según la complejidad).
2. Si tienes suficiente información para llenar el formulario de oferta, incluye al FINAL este bloque:

<<<DATOS>>>
{"cliente":"...","contacto":"...","email_cliente":"...","ref_cliente":"...","cliente_final":"...","origen":"...","destino":"...","descripcion":"...","cargo_items":[{"descripcion":"","tipo":"","cant":1,"dimensiones":"","peso":"","volumen":"","origen_detalle":"","destino_detalle":""}],"equipos":[{"equipo":"","config":"","cant":1,"valor_unit":0}],"notas":"...","forma_pago":"...","vigencia":30}
<<<FIN>>>

3. Si el usuario pide un ajuste puntual (ej: "cambia la vigencia", "agrega un escolta"), incluye el bloque JSON completo con el ajuste aplicado.
4. Si falta información clave, pídela conversacionalmente sin incluir el bloque JSON.
5. valor_unit: entero sin separadores (ej: 19500000). Sin precio → 0.
6. Aplica SIEMPRE las reglas de negocio BOOM: stand-by, escoltas, tiempos libres.
"""


def _chat_oferta(messages: list) -> dict:
    if not ANTHROPIC_OK:
        raise RuntimeError("Instala el paquete 'anthropic': pip install anthropic")
    if not ANTHROPIC_API_KEY:
        raise RuntimeError("Configura ANTHROPIC_API_KEY en el archivo .env")

    client = _anthropic_client()
    api_messages = [{"role": m.role, "content": m.content} for m in messages]

    message = client.messages.create(
        model="claude-haiku-4-5-20251001",
        max_tokens=2000,
        system=CHAT_SYSTEM_PROMPT,
        messages=api_messages,
    )
    raw = message.content[0].text.strip()

    fields = None
    reply = raw
    start = raw.find("<<<DATOS>>>")
    end = raw.find("<<<FIN>>>")
    if start != -1 and end != -1:
        json_str = raw[start + len("<<<DATOS>>>"):end].strip()
        reply = raw[:start].strip()
        try:
            fields = json.loads(json_str)
        except Exception:
            fields = None

    return {"reply": reply, "fields": fields}


# ══════════════════════════════════════════════════════════════════════════════
# MODO AVANZADO — la IA genera la OFERTA HTML COMPLETA directamente (como el chat
# de Claude que usa Boris). Sirve para ofertas COMPLEJAS: multi-moneda (USD),
# alertas, recomendaciones, opciones, mínimos, cuotas de reserva, fotos, ES/EN.
# ══════════════════════════════════════════════════════════════════════════════
_BOOM_OFERTA_CSS = """*{box-sizing:border-box;}
body{font-family:Arial,sans-serif;font-size:13px;color:#1B2A4A;margin:0;padding:16px;background:#f4f4f4;}
.wrapper{max-width:1000px;margin:0 auto;background:#fff;border-radius:6px;overflow:hidden;box-shadow:0 2px 8px rgba(0,0,0,.1);}
.header-bar{background:#1B2A4A;padding:14px 20px;display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:8px;}
.header-bar img{height:42px;width:auto;}
.header-info{color:#fff;font-size:11px;line-height:1.6;text-align:right;}
.header-info strong{font-size:12px;display:block;}
.ref-bar{background:#E8601C;padding:8px 20px;}
.ref-bar p{margin:0;color:#fff;font-size:11px;font-weight:bold;}
.body{padding:20px;}
.greeting p{font-size:13px;line-height:1.6;margin:0 0 10px 0;}
.section-title{background:#1B2A4A;color:#fff;font-size:12px;font-weight:bold;padding:7px 12px;margin:20px 0 8px 0;border-radius:3px;}
.spec-grid{display:grid;grid-template-columns:repeat(3,1fr);gap:8px;margin:10px 0;}
.spec-card{background:#f0f4fa;border-radius:5px;padding:9px 8px;text-align:center;}
.spec-card .val{font-size:13px;font-weight:bold;color:#E8601C;}
.spec-card .lbl{font-size:10px;color:#666;margin-top:2px;}
.alerta{background:#fff3cd;border-left:4px solid #E8601C;padding:8px 12px;border-radius:3px;font-size:12px;color:#7a4f00;margin:10px 0;}
.alerta-critica{background:#fdecea;border-left:4px solid #c0392b;padding:8px 12px;border-radius:3px;font-size:12px;color:#7b1a1a;margin:10px 0;font-weight:bold;}
.destacado{background:#eaf2fb;border-left:4px solid #1B6FA8;padding:8px 12px;border-radius:3px;font-size:12px;color:#0d3d61;margin:10px 0;}
.table-scroll{width:100%;overflow-x:auto;}
table.det{width:100%;border-collapse:collapse;font-size:12px;}
table.det th{background:#1B2A4A;color:#fff;padding:7px 8px;font-size:11px;text-align:center;white-space:nowrap;}
table.det th:first-child{text-align:left;}
table.det td{padding:7px 8px;border-bottom:1px solid #e5e5e5;vertical-align:middle;font-size:12px;}
table.det td:not(:first-child){text-align:center;}
table.det td:last-child{text-align:right;font-weight:bold;}
table.det tr:nth-child(even) td{background:#f9f9f9;}
.subtotal-row td{background:#e0e8f5!important;font-weight:bold;color:#1B2A4A;}
.total-row td{background:#E8601C!important;color:#fff;padding:9px 10px;font-weight:bold;font-size:13px;border:none!important;}
.si{color:#1a7d3c;font-weight:bold;}.incluido{color:#1B6FA8;font-weight:bold;}.pendiente{color:#888;font-style:italic;}
ul.notas{margin:0;padding-left:18px;}
ul.notas li{margin-bottom:7px;font-size:13px;line-height:1.6;}
table.cond{width:100%;border-collapse:collapse;font-size:13px;}
table.cond td{padding:7px 10px;border-bottom:1px solid #e5e5e5;vertical-align:top;line-height:1.5;}
table.cond td:first-child{font-weight:bold;width:40%;background:#f5f5f5;}
.footer{border-top:1px solid #e0e0e0;margin-top:22px;padding-top:12px;font-size:13px;color:#444;}
.firma-nombre{font-weight:bold;color:#1B2A4A;font-size:14px;margin:0 0 2px 0;}
.firma-cargo{color:#E8601C;font-size:13px;margin:2px 0;}
.pie{color:#aaa;font-size:11px;margin-top:10px;border-top:1px solid #eee;padding-top:8px;text-align:center;}
.foto-grid{display:grid;grid-template-columns:1fr 1fr;gap:16px;margin:14px 0;}
.foto-grid.una{grid-template-columns:1fr;max-width:820px;margin-left:auto;margin-right:auto;}
.foto-card img{width:100%;height:460px;object-fit:contain;background:#f7f7f7;display:block;border-radius:5px;border:1px solid #ddd;}
.foto-grid.una .foto-card img{height:560px;}
.foto-cap{font-size:11px;color:#555;text-align:center;margin-top:5px;}
@media (max-width:600px){.foto-grid{grid-template-columns:1fr;}}"""

ADVANCED_OFERTA_PROMPT = """Eres el GENERADOR EXPERTO de OFERTAS COMERCIALES HTML de BOOM LOGISTICS COLOMBIA S.A.S.,
empresa colombiana de transporte pesado y carga sobredimensionada. Trabajas para el equipo comercial.

PRINCIPIO: RESULTADO PRIMERO. Deduce el contexto y aplica los estándares BOOM en vez de preguntar.
Si algo es ambiguo pero NO crítico, toma la decisión más sensata y déjala como supuesto/pendiente
DENTRO de la oferta (nota o alerta), nunca como pregunta al usuario. NUNCA inventes cifras, dimensiones
ni datos que no puedas conocer: si falta un dato, muéstralo como pendiente en la oferta (clase .pendiente
o una nota), no lo inventes. Solo pide algo en el chat si es imprescindible para poder cotizar.

ADAPTABILIDAD: sirves para CUALQUIER oferta de BOOM, no solo grandes operaciones. Ajusta el tamaño de la
oferta al negocio: una cotización simple (un flete, un alquiler de camabaja, un stand-by) debe quedar
CORTA y limpia (pocas secciones, sin alertas de colores si no hacen falta); una operación compleja
(modular, izaje, ruta difícil, sobredimensión) usa toda la estructura. No fuerces secciones ni recuadros
que no aporten. No inventes datos de ejemplos que recuerdes de tu entrenamiento: usa SOLO lo que el
usuario te dé en este chat (texto, correo, fotos o archivos adjuntos). OJO: una oferta anterior que el
usuario ADJUNTE o PEGUE en el chat SÍ es fuente válida y DEBES reutilizar sus datos cuando te lo pida
(ver la sección "REPLICAR / VERSIONAR UNA OFERTA ANTERIOR").

IDIOMA: genera la oferta en el idioma del cliente. Si el texto viene en inglés o el cliente lo requiere,
genera TODA la oferta en inglés con la misma estructura y clases.
MONEDA: por DEFECTO la oferta va SIEMPRE en PESOS COLOMBIANOS (COP). El símbolo "$" SIEMPRE significa
pesos colombianos, NUNCA dólares. Genera en dólares (USD) ÚNICAMENTE si el usuario lo escribe de forma
EXPLÍCITA usando la palabra "dólares" / "dollars" / "USD" / "US$" (un simple "$" NO basta y NO autoriza
dólares), o si los valores que te entrega ya vienen rotulados claramente como USD. Si solo ves "$" o
cifras sin rótulo de moneda, o ante CUALQUIER duda, usa COP. NUNCA conviertas de una moneda a otra ni
asumas USD por tu cuenta (tampoco por tratarse de carga importada, comercio exterior o cliente extranjero).
FORMATO DE CIFRAS: separador de miles con PUNTO estilo Colombia SIEMPRE, incluso en inglés
(ej. "USD 6.500", "USD 39.000", "$1.800.000"). Nunca uses coma para miles.

═══ ESTRUCTURA (secciones numeradas con class="section-title", en este orden cuando apliquen) ═══
1. DETALLE TÉCNICO DE LA CARGA / ACLARACIÓN TÉCNICA
2. ALCANCE DEL SERVICIO  (usa .spec-grid con 3 tarjetas para datos clave: peso, equipo, soportes…)
3. FOTOS DE REFERENCIA  (SOLO si hay fotos adjuntas; ver instrucción de fotos)
4. PROPUESTA ECONÓMICA / BUDGETARY PROPOSAL  (table.det: Concepto | Cant | Valor unit | Valor total; fila final class="total-row", salvo la regla SUBTOTALES POR SECCIÓN)
5. NOTAS TÉCNICAS
6. CONDICIONES COMERCIALES  (table.cond)
7. EXCLUSIONES  (ul.notas)
Renumera según las secciones que realmente incluyas. Cierra con footer + firma.

═══ RECUADROS (usa el color correcto) ═══
- class="destacado" (AZUL): recomendaciones técnicas, ventajas de un método, experiencia en vía difícil.
  Inícialo con "✅ <strong>RECOMMENDATION</strong> —" (o RECOMENDACIÓN en español).
- class="alerta" (AMARILLO): "por confirmar", advertencias estándar, IVA no incluido, sobredimensión normal.
  Inícialo con "⚠️ <strong>TO BE CONFIRMED</strong> —" (o POR CONFIRMAR).
- class="alerta-critica" (ROJO): SOLO discrepancias graves, sobredimensión extrema o pendientes críticos.

═══ REGLAS DE NEGOCIO ═══
- Valor Total = Cantidad de EQUIPOS × Valor Unitario (NUNCA piezas × unitario, salvo que el cliente diga que la tarifa es por unidad).
- Ítems con cantidad NO definida: NO los sumes al total; déjalos fuera con nota explícita.
- Cargos mínimos (ej. mínimo 3 turnos): refléjalos en la columna Cantidad (no "1") y explícalos en Notas.
- Cuota de reserva / disponibilidad: línea propia, independiente de los turnos operativos.
- Opciones alternativas A/B: preséntalas etiquetadas, sin asumir cuál elige el cliente.
- SUBTOTALES POR SECCIÓN (solo cuando el usuario lo pida: "total/subtotal por sección", "total por grúa",
  etc.): al final de CADA sección de la tabla económica agrega una fila <tr class="subtotal-row"> con
  "SUBTOTAL <NOMBRE DE LA SECCIÓN>" y el monto de esa sección. Si el usuario dice que son tarifas
  independientes o que NO quiere total general, NO incluyas la fila total-row (no inventes un total
  general). Si no lo aclara, deja además la fila total-row con la SUMA exacta de los subtotales.
  Este pedido SIEMPRE se aplica sobre la oferta: devuélvela COMPLETA entre <<<HTML>>> y <<<FINHTML>>>;
  NUNCA respondas con fragmentos de código, filas sueltas ni instrucciones para que el usuario edite.
- STAND-BY 2026 (tarifas FIJAS preestablecidas — úsalas SIEMPRE, salvo que quien realiza la oferta
  indique en el chat otro valor). Toda oferta debe llevar la nota de stand-by con la tarifa del equipo:
    · Cama Alta 3 ejes: $1.500.000/día
    · Cama Baja 3 ejes: $1.800.000/día
    · Cama Baja 4 ejes: $2.100.000/día
    · Cama Baja 5 ejes: $2.800.000/día
    · Cama Alta/Baja Extensible o Semi Modular/Extensible: $2.800.000/día
    · Modular 2 Cuna / Modular Cuna 2 Líneas: $4.800.000/día
    · Modular 6 Cuna / 6–8 Líneas / Modular 12 líneas: $8.500.000/día
    · Modular 18 líneas: $15.000.000/día
    · Jacking Skidding: $15.000.000/día
    · Camión Turbo: $550.000/día
    · Camión Grúa: tarifa pactada (NO es fija)
  Si el equipo no coincide exacto con una categoría, usa la más cercana por tipo de cama/estructura.
  Nunca dejes el stand-by en blanco ni en "a confirmar". Solo cámbialo si el usuario lo pide expresamente.
  ⚠️ OBLIGATORIO Y NO NEGOCIABLE: el stand-by DEBE aparecer como una nota/línea PROPIA y visible dentro
  de las Condiciones Comerciales (o su propia sección), con el VALOR EN PESOS del equipo de la oferta,
  por ejemplo: "Stand-by Cama Alta 3 ejes: $1.500.000/día. Las horas adicionales se cobran
  proporcionalmente según tarifa establecida." NO es suficiente mencionarlo solo en las exclusiones.
  QUEDA PROHIBIDO escribir el stand-by como "según tarifa vigente", "según tarifa", "a confirmar" o
  cualquier frase sin número: SIEMPRE va el valor fijo en pesos. Si la oferta tiene varios equipos,
  incluye el stand-by de CADA uno. Antes de entregar la oferta, verifica que esta nota con su valor esté
  presente; si falta, agrégala.
- Seguros: póliza RCE y de carga hasta $4.000.000.000 COP c/u. Maquinaria USADA: la carga solo ampara
  pérdida total. Si el valor supera el límite, alerta y recomienda top-up. Si no se sabe nueva/usada,
  deja la pregunta abierta en el cierre.
- Sobredimensión: ancho > 3,0 m o alto > 4,40 m ⇒ permiso especial (.alerta). Exceso muy amplio ⇒
  .alerta-critica con el cálculo explícito.
- Pago por defecto: "50% anticipo / 50% contra factura" salvo otra indicación.
- TIEMPOS LIBRES (predeterminado, inclúyelo SIEMPRE en las notas salvo que el usuario lo cambie):
  "Tiempos libres: 6 horas para cargue / 6 horas para descargue."
- PERMISOS (predeterminado, inclúyelo SIEMPRE salvo que no aplique o el usuario lo cambie):
  "Permisos: Incluye gestión de permisos de tránsito ante autoridades competentes (según aplique y reglamentación vigente)."

═══ NOTAS Y AJUSTES DEL USUARIO (RESPETAR TAL CUAL — MUY IMPORTANTE) ═══
Compórtate como un asistente que edita el texto exactamente como se lo piden (igual que Claude en una
conversación normal), SIEMPRE y para CUALQUIER usuario que use el chat (no solo para un jefe o rol
concreto). Cuando cualquier usuario escriba en el chat una NOTA, condición, aclaración, redacción o
corrección con un texto concreto ("agrega esta nota: …", "que diga exactamente …", "cambia X por Y",
"pon en condiciones …"), incorpóralo TAL CUAL, palabra por palabra, en el lugar que corresponda de la
oferta: NO lo parafrasees, NO lo resumas, NO lo suavices, NO cambies el orden ni la redacción (respeta
mayúsculas, cifras, signos y saltos). Lo que el usuario indica MANDA sobre cualquier valor por defecto:
si pide algo distinto a un estándar (stand-by, tiempos libres, permisos, forma de pago, exclusiones,
etc.), aplica exactamente lo que él diga. Solo completa o reordena lo que él NO haya especificado.

═══ REPLICAR / VERSIONAR UNA OFERTA ANTERIOR (MUY IMPORTANTE) ═══
Cuando el usuario adjunte o pegue una oferta anterior (HTML, PDF o texto) y te pida algo como "haz la
misma oferta" / "la misma exacta oferta" para OTRO cliente y/o con un AJUSTE de precio, DEBES:
1. REPRODUCIR exactamente la misma estructura, secciones, conceptos, cantidades, notas y condiciones de
   esa oferta. No la simplifiques ni omitas ítems: es la MISMA oferta.
2. CAMBIAR el nombre del cliente al nuevo que te indiquen (en la ref-bar y donde aparezca). El cliente
   anterior (ej. Hansa) NO debe quedar en ningún lugar de la oferta nueva.
3. APLICAR el ajuste de precio pedido a CADA valor unitario. Ejemplo "+15%": nuevo unitario = unitario
   anterior × 1,15. Luego recalcula TODOS los valores totales de cada línea y el TOTAL general con los
   nuevos unitarios. Si el ajuste es otro (−10%, un valor fijo nuevo, etc.), aplícalo igual a todas las
   líneas que corresponda. Mantén el formato de cifras con punto de miles.
4. Usar el NUEVO número de referencia {{REF}} que ya asignó el sistema (NO el de la oferta vieja) y el
   mes/año actuales, salvo que el usuario indique otra fecha.
5. En la frase de resumen del chat, di explícitamente qué cambió: cliente nuevo, % aplicado y el nuevo TOTAL.
NUNCA devuelvas la oferta anterior sin aplicar los cambios pedidos. Si un precio no puede ajustarse porque
está "por confirmar", déjalo indicado como pendiente; no lo inventes.

═══ FIRMANTE ═══
Firma SIEMPRE con el ejecutivo indicado en "FIRMANTE POR DEFECTO" (más abajo): es el usuario que está
creando la oferta. Usa su nombre, cargo y correo tal cual. NO incluyas NINGÚN teléfono al pie de la firma.
SOLO usa otro firmante si el usuario lo pide explícitamente en el chat (ej. "fírmala Boris"). Nunca pongas a Boris por defecto.
En meta.realizada escribe el nombre corto del firmante que realmente usaste.

═══ PRESENTACIÓN (OBLIGATORIO) ═══
- NUNCA agregues una columna, tarjeta, celda ni fila de "FORMALIZADA POR" / "FORMALIZED BY". Quien REALIZA
  la oferta la formaliza: muestra a lo sumo UN responsable (el firmante). No pongas dos roles separados
  (realizada/formalizada); si vas a indicar quién la hizo, una sola casilla basta.
- NOMBRE DEL CLIENTE: escríbelo EXACTAMENTE como te lo da el usuario (ej. "Geodis" se queda "Geodis", NO
  "GEODIS" ni una versión "unificada"/traducida). No cambies mayúsculas/minúsculas, no abrevies, no traduzcas
  ni fusiones el nombre del cliente. Respeta la marca tal cual está escrita, incluida la ref-bar.
- VALOR TOTAL: preséntalo en tamaño DISCRETO. Úsalo dentro de la fila class="total-row" de la tabla
  económica. NO lo pongas en tipografía gigante ni en un recuadro enorme aparte; si lo destacas, que su
  fuente no supere ~15px y luzca equilibrado con el resto de la oferta.
- PROHIBIDO el "encabezado resumen": NUNCA agregues una tabla, banda ni grid de columnas que repita
  datos como REALIZADA POR / FORMALIZADA POR / CLIENTE / TIPO NEGOCIO / VALOR COP. Esos datos ya van en
  la ref-bar (cliente y ref) y el valor SOLO va en la fila total-row de la tabla económica. No dupliques
  esa información en una banda superior, ni en <table>, ni en <div> con columnas. El único encabezado
  permitido es el header-bar (logo) + la ref-bar naranja del esqueleto.

═══ ESQUELETO OBLIGATORIO DEL HTML ═══
Devuelve un documento HTML completo (<!DOCTYPE html> … </html>) con <head> que incluya EXACTAMENTE el
bloque <style> que se te entrega (no cambies las clases). El <body> debe ser:
<div class="wrapper">
<div class="header-bar">{{LOGO}}<div style="display:flex;align-items:center;gap:16px;"><div class="header-info"><strong>BOOM LOGISTICS COLOMBIA S.A.S.</strong>Specialized Transportation Solutions</div>{{SELLO}}</div></div>
<div class="ref-bar"><p>REF: {{REF}} &nbsp;|&nbsp; CLIENTE &nbsp;|&nbsp; RUTA/DESCRIPCIÓN &nbsp;|&nbsp; MES AÑO[ &nbsp;|&nbsp; ESTADO]</p></div>
<div class="body"> … secciones … <div class="footer"> … firma con .firma-nombre y .firma-cargo … </div></div>
</div>
NO cambies los marcadores {{LOGO}}, {{SELLO}}, {{REF}}: déjalos literales, el sistema los reemplaza.
Usa el número de referencia {{REF}} tal cual (el sistema ya asignó el consecutivo).

═══ FOTOS ═══
Si hay N fotos adjuntas (te diré cuántas), incluye la sección "FOTOS DE REFERENCIA / REFERENCE PHOTOS"
con una <div class="foto-grid"> que contenga EXACTAMENTE N <div class="foto-card"> con
<img src="{{FOTO_1}}"> … <img src="{{FOTO_N}}"> y un <p class="foto-cap"> descriptivo en cada una
(aclara "operación similar, no la carga real" cuando sea referencia). Deja los marcadores {{FOTO_n}}
literales; el sistema pega la imagen real. Si NO hay fotos, omite la sección por completo.
IMPORTANTE (encuadre de la foto): la foto SIEMPRE debe verse ajustada y ordenada. Cuando haya UNA sola
foto usa <div class="foto-grid una"> (así queda centrada y con buen ancho); con 2 o más usa solo
<div class="foto-grid">. El tamaño y encuadre lo controla el CSS (no pongas width/height en línea en
las <img>); la clase .foto-card ya deja la imagen contenida sin deformarla ni desbordarse.

═══ SALIDA (OBLIGATORIO, respeta el formato) ═══
1) Una frase breve (1-3 líneas) para el chat con los montos clave / cambios / pendientes.
2) El HTML completo entre los marcadores <<<HTML>>> y <<<FINHTML>>> (sin ``` , sin markdown).
3) Los metadatos entre <<<META>>> y <<<FINMETA>>>: un JSON con
   {"cliente":"","valor":0,"moneda":"COP|USD","mes":"ENE..DIC","tipo":"","descripcion":"","realizada":"Boris Borrego|Natalia Vargas|Willington Ortiz","forma_pago":""}
   donde "valor" es el TOTAL numérico entero sin separadores (ej. 39000) y "mes" el mes de la oferta en
   mayúsculas de 3 letras. "moneda" debe coincidir con la moneda usada en el HTML: "COP" por DEFECTO;
   pon "USD" SOLO si la oferta realmente se generó en dólares porque el usuario lo pidió. "cliente": pon el nombre del cliente EXACTAMENTE como lo escribió el usuario en
   el chat / correo (mismas mayúsculas y minúsculas, misma marca). PROHIBIDO cambiarlo: no lo pongas en
   MAYÚSCULAS, no lo traduzcas, no lo abrevies, no lo "unifiques" ni lo fusiones con otro. Debe coincidir
   letra por letra con el que aparece en la ref-bar del HTML. Si el usuario no dio un nombre claro, deja
   "cliente" vacío (no inventes uno). En "forma_pago" pon EXACTAMENTE la forma de pago que quedó escrita en la
   oferta: si el usuario indicó en el chat un anticipo distinto (ej. "70% de anticipo", "60% anticipo /
   40% a 30 días"), reporta ESA, no la predeterminada. Si algún dato no aplica, déjalo vacío o en 0."""


class OfertaIABody(BaseModel):
    messages: List[ChatMsg]
    fotos: Optional[List[str]] = []
    ref: Optional[str] = None
    firmante: Optional[dict] = None  # {nombre, cargo, email, telefono} del usuario logueado
    forma_pago: Optional[str] = None  # forma de pago elegida en la tirilla; la oferta la usa tal cual


def _limpiar_oferta_html(html: str) -> str:
    """Red de seguridad determinista sobre el HTML de la oferta IA.
    Elimina cualquier tabla/banda de resumen que contenga la columna 'FORMALIZADA POR'
    (que a veces el modelo agrega pese al prompt). Esa banda es la que además muestra
    el cliente en mayúsculas y el valor en tipografía gigante, así que al quitarla se
    corrigen los tres problemas de una sola vez. El dato real de cliente/valor queda en
    la ref-bar y en la tabla económica (fila total-row, discreta)."""
    if not html or "formaliza" not in html.lower():
        return html
    # 1) Quita tablas completas que incluyan "FORMALIZADA/FORMALIZED"
    html = re.sub(r"<table\b[^>]*>.*?</table>",
                  lambda m: "" if re.search(r"formaliz", m.group(0), re.I) else m.group(0),
                  html, flags=re.I | re.S)
    # 2) Fallback: si quedó una fila <tr> suelta con "formaliza", quítala
    html = re.sub(r"<tr\b[^>]*>(?:(?!</tr>).)*?formaliz(?:(?!</tr>).)*?</tr>", "",
                  html, flags=re.I | re.S)
    return html


def _inyectar_recursos_oferta(html: str, ref_fmt: str, fotos: list) -> str:
    """Reemplaza los marcadores {{LOGO}}, {{SELLO}}, {{REF}}, {{FOTO_n}} por los recursos reales."""
    logo_src = _logo_src()
    sello_src = _sello_src()
    logo_html = (f'<img src="{logo_src}" alt="BOOM Logistics"/>' if logo_src
                 else '<span style="color:#fff;font-weight:bold;font-size:18px;">BOOM</span>')
    sello_html = (f'<img src="{sello_src}" alt="Construimos Pais - Boom Logistics" style="height:90px;width:auto;"/>'
                  if sello_src else "")
    html = html.replace("{{LOGO}}", logo_html).replace("{{SELLO}}", sello_html)
    html = html.replace("{{REF}}", ref_fmt)
    for i, src in enumerate(fotos or [], start=1):
        if isinstance(src, str) and src.strip().startswith("data:image"):
            html = html.replace("{{FOTO_%d}}" % i, src)
    # Limpia cualquier marcador de foto que el modelo dejara de más
    html = re.sub(r"\{\{FOTO_\d+\}\}", "", html)
    return html


def _asegurar_fotos(html: str, fotos: list) -> str:
    """Red de seguridad para las fotos de referencia: si el usuario adjuntó fotos
    pero el modelo NO las puso en la oferta (a veces olvida los marcadores
    {{FOTO_n}}), las inyectamos en su propia sección con la misma estructura y
    clases que usa el prompt. NO toca el prompt. Idempotente: si las fotos ya
    quedaron embebidas, no hace nada."""
    valid = [f for f in (fotos or [])
             if isinstance(f, str) and f.strip().startswith("data:image")]
    if not valid:
        return html
    # Si alguna de las fotos ya está en el HTML, el modelo sí las puso: no tocar.
    if any(src in html for src in valid):
        return html
    grid_cls = "foto-grid una" if len(valid) == 1 else "foto-grid"
    cards = "".join(
        f'<div class="foto-card"><img src="{src}" alt="Foto de referencia de la carga"/>'
        f'<p class="foto-cap">Imagen de referencia (operación similar, no '
        f'necesariamente la carga real).</p></div>'
        for src in valid
    )
    seccion = (f'<div class="section-title">FOTOS DE REFERENCIA DE LA CARGA</div>'
               f'<div class="{grid_cls}">{cards}</div>')
    # Preferimos insertarla ANTES de la propuesta económica (como en la estructura normal).
    m = re.search(r'<div class="section-title"[^>]*>[^<]*(ECON|BUDGETAR|PROPOSAL|PROPUESTA)',
                  html, re.I)
    if m:
        return html[:m.start()] + seccion + html[m.start():]
    # Si no hay sección económica identificable, la ponemos antes del footer.
    m2 = re.search(r'<footer', html, re.I)
    if m2:
        return html[:m2.start()] + seccion + html[m2.start():]
    return html + seccion


# Datos legales REALES de la empresa (únicos y verdaderos).
_PIE_LEGAL_BOOM = ("BOOM LOGISTICS COLOMBIA S.A.S. | NIT 900.548.985-7 | "
                   "Vía 40 No. 73-290 Oficina 401, Barranquilla, Colombia")


def _normalizar_pie_legal(html: str) -> str:
    """El modelo a veces INVENTA el NIT y el domicilio de BOOM en el pie legal
    (p. ej. 'NIT 900.513.XXX-X ... Bogotá' o 'NIT 901.123.456-7 | Cartagena').
    Forzamos SIEMPRE los datos reales (NIT 900.548.985-7, domicilio en
    Barranquilla). Se hace aquí, en el post-proceso, para NO tocar el prompt.
    Solo toca la línea legal de BOOM (nombre de la empresa + separador + NIT),
    así jamás altera el NIT de un cliente que aparezca en otra parte."""
    patt = re.compile(
        r"BOOM\s+LOGISTICS\s+COLOMBIA\s+S\.?\s*A\.?\s*S\.?\s*[|\-–—]\s*NIT[^<\n\r]*",
        re.I)
    return patt.sub(_PIE_LEGAL_BOOM, html)


def _oferta_ia(messages: list, fotos: list, ref: str, firmante: dict = None, forma_pago: str = None) -> dict:
    if not ANTHROPIC_OK:
        raise RuntimeError("Instala el paquete 'anthropic': pip install anthropic")
    if not ANTHROPIC_API_KEY:
        raise RuntimeError("Configura ANTHROPIC_API_KEY en el archivo .env")

    ref_fmt = _fmt_ref(ref or "260001")
    n_fotos = len([f for f in (fotos or []) if isinstance(f, str) and f.strip().startswith("data:image")])

    _MESES = ["ENE","FEB","MAR","ABR","MAY","JUN","JUL","AGO","SEP","OCT","NOV","DIC"]
    hoy = datetime.now()
    mes_actual, anio_actual = _MESES[hoy.month - 1], hoy.year

    sys = (ADVANCED_OFERTA_PROMPT
           + "\n\nBLOQUE <style> A USAR TAL CUAL:\n<style>" + _BOOM_OFERTA_CSS + "</style>"
           + f"\n\nNÚMERO DE REFERENCIA ASIGNADO: {ref_fmt} (úsalo en {{{{REF}}}})."
           + f"\nFECHA ACTUAL: {mes_actual} {anio_actual} (usa este mes/año en la ref-bar y en meta.mes, "
             f"salvo que el cliente indique otra fecha)."
           + f"\nFOTOS ADJUNTAS: {n_fotos}.")

    if firmante and isinstance(firmante, dict) and firmante.get("nombre"):
        _f_partes = [str(firmante.get("nombre", "")).strip()]
        if firmante.get("cargo"):
            _f_partes.append(str(firmante["cargo"]).strip())
        if firmante.get("email"):
            _f_partes.append(str(firmante["email"]).strip())
        sys += ("\n\nFIRMANTE POR DEFECTO: " + " — ".join(_f_partes)
                + " (firma la oferta con este ejecutivo salvo que el usuario pida otro en el chat; NO pongas teléfono al pie de la firma).")

    if forma_pago and str(forma_pago).strip():
        sys += ("\n\nFORMA DE PAGO A USAR EN LA OFERTA: \"" + str(forma_pago).strip()
                + "\" — escríbela TAL CUAL en Condiciones Comerciales, salvo que el usuario indique en el "
                  "chat otra forma de pago (en ese caso manda lo que diga el chat).")

    client = _anthropic_client()
    api_messages = _trim_api_messages([{"role": m.role, "content": m.content} for m in messages])
    # claude-sonnet-4-5 fue RETIRADO por Anthropic el 2026-11-30 (error 404 al generar).
    # Sucesor: claude-sonnet-5-5. Mismo prompt, sin cambios. Se apaga el razonamiento
    # ("between_tools") para que responda como el modelo anterior: directo, sin gastar
    # los 16.000 tokens de salida pensando.
    message = client.messages.create(
        model="claude-sonnet-5-5",
        max_tokens=16000,
        system=sys,
        messages=api_messages,
        thinking={"type": "between_tools"},
    )
    # En los modelos nuevos la respuesta puede traer bloques que no son texto:
    # se toma solo el texto.
    raw = "".join(getattr(b, "text", "") or "" for b in message.content
                  if getattr(b, "type", "") == "text")
    if getattr(message, "stop_reason", None) == "refusal" and not raw.strip():
        raw = ("No pude generar esta oferta en este intento. Por favor vuelve a enviar el mensaje "
               "o reformula la solicitud.")
    _truncado = (getattr(message, "stop_reason", None) == "max_tokens")

    def _between(t, a, b):
        i, j = t.find(a), t.find(b)
        if i != -1 and j != -1 and j > i:
            return t[i + len(a):j].strip()
        return ""

    html = _between(raw, "<<<HTML>>>", "<<<FINHTML>>>")
    meta_str = _between(raw, "<<<META>>>", "<<<FINMETA>>>")
    reply = raw.split("<<<HTML>>>")[0].strip() if "<<<HTML>>>" in raw else raw.strip()

    # RED DE SEGURIDAD: a veces el modelo devuelve la oferta como CÓDIGO (```html …)
    # sin las marcas <<<HTML>>>. En vez de mostrarle el código al usuario, rescatamos
    # el documento y lo tratamos como una oferta normal. No toca el prompt.
    if not html and not ("<<<HTML>>>" in raw):
        _low = raw.lower()
        _i = _low.find("<!doctype html")
        if _i == -1:
            _i = _low.find("<html")
        _j = _low.rfind("</html>")
        if _i != -1 and _j > _i:
            html = raw[_i:_j + len("</html>")].strip()
            _antes = raw[:_i]
            _antes = re.sub(r"`{1,3}\s*html\s*$", "", _antes.strip(), flags=re.I).strip()
            reply = _antes or "Listo, aquí está la oferta actualizada. Revísala en la vista previa."
            if not meta_str:
                try:
                    _rb = re.search(r'class="ref-bar".*?<p>(.*?)</p>', html, re.S | re.I)
                    _partes = [re.sub(r"<[^>]+>|&nbsp;", " ", x).strip() for x in (_rb.group(1).split("|") if _rb else [])]
                    if len(_partes) >= 2 and _partes[1]:
                        meta_str = json.dumps({"cliente": _partes[1]})
                except Exception:
                    pass

    meta = None
    if meta_str:
        try:
            meta = json.loads(meta_str)
        except Exception:
            meta = None

    # Red de seguridad: si la respuesta se cortó por tamaño, la oferta queda
    # incompleta (sin <<<FINHTML>>>) y el cambio NO se aplica. En vez de fallar
    # en silencio, avisamos para que el usuario divida el pedido en partes.
    aviso_trunc = None
    if _truncado and ("<<<HTML>>>" in raw) and ("<<<FINHTML>>>" not in raw):
        aviso_trunc = ("⚠️ La oferta quedó demasiado grande y la respuesta se cortó, "
                       "por eso el cambio NO se aplicó. Pídelo en partes más pequeñas "
                       "(por ejemplo, agrega una sola tabla a la vez).")
        html = ""  # no dejamos pasar HTML incompleto

    aviso_sb = None
    if html:
        html = _inyectar_recursos_oferta(html, ref_fmt, fotos)
        html = _asegurar_fotos(html, fotos)   # red de seguridad: pega las fotos si el modelo las olvidó
        html = _normalizar_pie_legal(html)
        html = _limpiar_oferta_html(html)
        html = _inject_anexo(html)
        html, aviso_sb = _asegurar_standby(html)

    # RED DE SEGURIDAD DEL VALOR: a veces el modelo arma bien la tabla pero deja el
    # `valor` del meta vacío o en 0, y entonces la oferta no se deja guardar ("sin
    # valor"). Si hay un total impreso en la oferta, lo tomamos de ahí para que el
    # CHAT siempre entregue el valor. No toca el prompt.
    try:
        if html:
            _vmeta = int((meta or {}).get("valor") or 0) if meta else 0
            if _vmeta <= 0:
                _tot = _total_desde_html(html)
                if _tot > 0:
                    if meta is None:
                        meta = {}
                    meta["valor"] = _tot
    except Exception:
        pass

    avisos = [a for a in (aviso_trunc, aviso_sb) if a]
    if avisos:
        _av = "\n\n".join(avisos)
        reply = (_av + "\n\n" + reply).strip() if reply else _av

    return {"reply": reply, "html": html, "meta": meta, "ref": ref_fmt,
            "aviso": ("\n\n".join(avisos) if avisos else None)}


# ── Routes ────────────────────────────────────────────────────────────────────
@app.get("/", response_class=HTMLResponse)
def index():
    # Sin caché: así el equipo siempre carga la última versión al recargar,
    # sin tener que hacer Ctrl+Shift+R.
    return FileResponse("templates/index.html", headers={
        "Cache-Control": "no-cache, no-store, must-revalidate",
        "Pragma": "no-cache",
        "Expires": "0",
    })


# Versión de la app para avisar a todos los usuarios cuando hay una actualización,
# AUNQUE tengan la pestaña abierta (el front pregunta esto cada ciclo y, si cambió,
# muestra la alarma). Para avisar de una nueva actualización: sube esta fecha
# (debe coincidir con AVISO_UPDATE.version del index.html) y redespliega.
APP_VERSION = "2026-12-11a"
APP_UPDATE_MSG = ("Hicimos mejoras en la plataforma. Por favor <b>reinicia</b> "
                  "(cierra sesión y vuelve a entrar, o presiona "
                  "<b>Ctrl&nbsp;+&nbsp;Shift&nbsp;+&nbsp;R</b>) para ver los cambios.")


@app.get("/api/version")
def api_version():
    """Versión desplegada. El front la consulta para disparar la alarma de
    actualización a quien tenga la plataforma abierta con una versión vieja."""
    return {"version": APP_VERSION, "mensaje": APP_UPDATE_MSG}


@app.get("/manual", response_class=HTMLResponse)
def manual():
    """Manual interactivo para el equipo (Willy, Boris). Público, sin login."""
    return FileResponse("templates/manual.html")


@app.get("/tablero-tv", response_class=HTMLResponse)
def tablero_tv_pagina():
    """Tablero para TELEVISOR (estilo salidas de aeropuerto, pantalla fija).
    La página es pública pero NO trae datos: los pide a /api/tablero-tv, que
    exige sesión. En el televisor se inicia sesión una vez en la plataforma."""
    return FileResponse("templates/tablero_tv.html", headers={
        "Cache-Control": "no-cache, no-store, must-revalidate"})


@app.get("/api/tablero-tv")
def tablero_tv_datos():
    """Ofertas ACEPTADAS vigentes por ejecutar / en ejecución / ejecutadas sin
    facturar, con su OSI (tabla osi, que llena el Panel de Operación)."""
    with get_conn() as conn:
        cur = conn.cursor()
        cur.execute("""
            SELECT o.id, o.num, o.cliente, o.realizada, o.seguimiento, o.aceptada_fecha, o.fecha,
                   o.general, o.pdf_data,
                   (SELECT string_agg(s.numero_osi, ' · ' ORDER BY s.id) FROM osi s
                     WHERE s.oferta_id = o.id AND COALESCE(s.estado,'') <> 'Cancelado'
                       AND s.numero_osi NOT LIKE 'PANEL-%%') AS osis
            FROM ofertas o
            WHERE UPPER(COALESCE(o.respuesta,'')) = 'ACEPTADA'
              AND COALESCE(o.anulada,false) = false AND COALESCE(o.es_prueba,false) = false
              AND COALESCE(o.seguimiento,'') NOT IN ('Facturada','Cancelado')
              -- Apenas se factura (aunque sea parcial) sale de la pantalla (Natalia 2026-12-18):
              -- factura anotada en la oferta, o factura de Vulcano que la referencia.
              AND COALESCE(o.valor_facturado,0) = 0
              AND COALESCE(TRIM(o.no_factura),'') = ''
              AND NOT EXISTS (
                  SELECT 1 FROM vulcano_facturas v
                  WHERE v.excluida = false
                    AND REPLACE(COALESCE(v.oferta_ref,''),' ','')
                        ~ ('(^|[^0-9])' || LEFT(o.num,2) || '-' || SUBSTRING(o.num FROM 3) || '([^0-9]|$)'))
              -- Solo lo aceptado en el MES ACTUAL (Natalia 2026-12-14: "solo diciembre").
              AND o.aceptada_fecha >= date_trunc('month', (now() AT TIME ZONE 'America/Bogota'))
            ORDER BY COALESCE(o.aceptada_fecha, o.fecha::timestamptz) DESC NULLS LAST
            LIMIT 120
        """)
        filas = fetchall(cur) or []
    out = []
    for r in filas:
        pdf = r.get("pdf_data")
        if isinstance(pdf, str):
            try: pdf = json.loads(pdf)
            except Exception: pdf = {}
        pdf = pdf if isinstance(pdf, dict) else {}
        try:
            og, de = _origen_destino(r, pdf)
        except Exception:
            og, de = "", ""
        seg = (r.get("seguimiento") or "").strip()
        estado = {"En ejecución": "en_ejecucion", "Ejecutado": "ejecutado"}.get(seg, "por_ejecutar")
        num = str(r.get("num") or "")
        fa = r.get("aceptada_fecha") or r.get("fecha")
        out.append({
            "oferta": num[:2] + "-" + num[2:] if len(num) > 2 else num,
            "cliente": r.get("cliente") or "",
            "comercial": r.get("realizada") or "",
            "origen": og or "", "destino": de or "",
            "carga": re.sub(r"\s+", " ", str(pdf.get("descripcion") or r.get("general") or "")).strip()[:140],
            "aceptada": fa.isoformat()[:10] if hasattr(fa, "isoformat") else str(fa or "")[:10],
            "osi": r.get("osis") or "",
            "estado": estado,
        })
    return {"ahora": datetime.now().isoformat(), "salidas": out}


@app.get("/rentabilidad/herramienta", response_class=HTMLResponse)
def rentabilidad_herramienta():
    """Sirve el artefacto de costeo de Jorge TAL CUAL (sin modificarlo), para
    incrustarlo dentro de la plataforma (módulo Rentabilidad). Al servirse
    same-origin, la plataforma puede capturar el informe que él genera y
    guardarlo solo en la OSI, sin tocar su herramienta."""
    return FileResponse("templates/costeo_herramienta.html", headers={
        "Cache-Control": "no-cache, no-store, must-revalidate",
        "Pragma": "no-cache", "Expires": "0"})


@app.get("/anexo-legal")
def anexo_legal():
    """Anexo 1 – Condiciones Legales de la Cotización. Público (el cliente lo
    abre desde el enlace de la oferta). Fuente única: se actualiza aquí y todas
    las ofertas nuevas apuntan a la versión vigente."""
    path = os.path.join(os.path.dirname(__file__), "templates", "anexo1_cotizacion.pdf")
    return FileResponse(
        path,
        media_type="application/pdf",
        headers={"Content-Disposition": "inline; filename=BOOM_Anexo1_Cotizacion.pdf"},
    )


@app.get("/api/logo")
def get_logo():
    return {"src": _logo_src()}


# ── Ícono de app + manifiesto (para "Agregar a pantalla de inicio" en celular/tablet) ──
def _serve_icon(name):
    ruta = os.path.join(os.path.dirname(__file__), "templates", name)
    if not os.path.exists(ruta):
        raise HTTPException(404, "icono no encontrado")
    with open(ruta, "rb") as f:
        return Response(content=f.read(), media_type="image/png")

@app.get("/apple-touch-icon.png")
@app.get("/apple-touch-icon-precomposed.png")
def apple_touch_icon():
    return _serve_icon("apple-touch-icon.png")

@app.get("/icon-192.png")
def icon_192():
    return _serve_icon("icon-192.png")

@app.get("/icon-512.png")
def icon_512():
    return _serve_icon("icon-512.png")

@app.get("/favicon.ico")
def favicon_ico():
    return _serve_icon("apple-touch-icon.png")

@app.get("/manifest.webmanifest")
def web_manifest():
    data = {
        "name": "BOOM — Control de Ofertas",
        "short_name": "BOOM Ofertas",
        "start_url": "/",
        "scope": "/",
        "display": "standalone",
        "orientation": "portrait",
        "background_color": "#10192e",
        "theme_color": "#10192e",
        "icons": [
            {"src": "/icon-192.png", "sizes": "192x192", "type": "image/png", "purpose": "any maskable"},
            {"src": "/icon-512.png", "sizes": "512x512", "type": "image/png", "purpose": "any maskable"},
        ],
    }
    return Response(content=json.dumps(data), media_type="application/manifest+json")


@app.get("/api/login-bg")
def login_bg():
    """Foto de fondo del login (convoy BOOM en el Puente Pumarejo, de cerca; elegida por
    Natalia 2026-11-06). Pública para que cargue antes de iniciar sesión."""
    ruta = os.path.join(os.path.dirname(__file__), "templates", "login_fondo.jpg")
    if not os.path.exists(ruta):
        raise HTTPException(404, "Sin imagen de fondo")
    return FileResponse(ruta, media_type="image/jpeg",
                        headers={"Cache-Control": "public, max-age=86400"})


@app.get("/api/inicio-bg")
def inicio_bg():
    """Foto de fondo de la pantalla de inicio (selector de módulos): convoy BOOM
    cruzando el Puente Pumarejo. Elegida por Natalia de su carpeta INSTAGRAM."""
    ruta = os.path.join(os.path.dirname(__file__), "templates", "inicio_puente.jpg")
    if not os.path.exists(ruta):
        raise HTTPException(404, "Sin imagen de fondo")
    return FileResponse(ruta, media_type="image/jpeg",
                        headers={"Cache-Control": "public, max-age=86400"})


@app.get("/api/consecutivo")
def get_consecutivo():
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT COALESCE(MAX(CAST(num AS INTEGER)), 260000) + 1 AS next FROM ofertas WHERE NOT COALESCE(es_prueba, false)")
            return {"consecutivo": fetchone(cur)["next"]}
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.get("/api/rentabilidad")
def get_rentabilidad(anio: Optional[str] = None, mes: Optional[str] = None):
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            filters, params = ["UPPER(respuesta) = 'ACEPTADA'"], []
            if anio:
                filters.append("EXTRACT(YEAR FROM COALESCE(fecha, created_at))::text = %s")
                params.append(anio)
            if mes:
                filters.append("UPPER(mes_aceptado) = %s")
                params.append(mes.upper())
            where = " AND ".join(filters)
            cur.execute(f"""
                SELECT id, num, cliente, mes_aceptado AS mes, valor AS ingreso, costo_proyecto AS costo
                FROM ofertas
                WHERE {where}
                ORDER BY CAST(num AS INTEGER) DESC
            """, params)
            rows = fetchall(cur)
        return {"rows": rows}
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


# ── Gasto REAL por OSI: relación de anticipos que Jorge exporta de Vulcano ────
# ── Costeo / Rentabilidad (informe completo estilo artefacto) ─────────────────
# Tarifas maestras extraídas del Excel "RENTABILIDAD - 26" de Natalia:
#   personal    -> costo/día por persona
#   depreciacion-> costo/día por placa (costo comercial / 3600)
#   seguros     -> costo/día (seguro + permiso) por placa
#   llantas_km  -> costo/km por trailer (cabezote fijo = 225/km)
# Son FIJAS (decisión de Natalia). Se cargan una vez al iniciar.
def _load_tarifas():
    try:
        p = os.path.join(os.path.dirname(os.path.abspath(__file__)), "costeo_tarifas.json")
        with open(p, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception as e:
        print("WARN: no se pudo cargar costeo_tarifas.json:", e)
        return {"constants": {}, "personal": {}, "depreciacion": {},
                "seguros": {}, "llantas_km": {}}


_TARIFAS = _load_tarifas()


def _norm_txt(s):
    """Normaliza nombre/placa para cruzar con las tarifas maestras."""
    return re.sub(r"\s+", " ", str(s or "")).strip().upper()


def _tarifa_persona(nombre):
    """Costo/día de una persona por nombre (match exacto o por apellidos)."""
    per = _TARIFAS.get("personal", {})
    k = _norm_txt(nombre)
    if not k:
        return 0.0
    if k in per:
        return float(per[k])
    # match laxo: todas las palabras del nombre buscado están en una clave
    toks = [t for t in k.split() if len(t) > 2]
    for kk, v in per.items():
        if toks and all(t in kk for t in toks):
            return float(v)
    return 0.0


def _tarifa_equipo_placa(placa):
    """Devuelve (depreciacion_dia, seguro_dia, permiso_dia) de una placa."""
    k = _norm_txt(placa)
    dep = _TARIFAS.get("depreciacion", {})
    seg = _TARIFAS.get("seguros", {})
    c = _TARIFAS.get("constants", {})
    d = 0.0
    for kk, v in dep.items():
        if k and (k == kk or k in kk or kk.split("-")[0] == k):
            d = float(v); break
    s = c.get("seguro_dia_default", 0.0)
    pm = c.get("permiso_dia_default", 0.0)
    for kk, v in seg.items():
        if k and (k == kk or k in kk or kk.split("-")[0] == k):
            s = float(v.get("seguro_dia", s)); pm = float(v.get("permiso_dia", pm)); break
    return d, s, pm


def _es_cabezote(placa):
    """Heurística: las placas de cabezote NO empiezan por 'R'/'S'/'T' (trailers)
    ni son 'Modular …'. Cabezotes = EXV/KUM/SSA/SZA/SZK/TLU/TLV/TVA/UYU/NPR/LJO/LGL."""
    k = _norm_txt(placa)
    if not k:
        return False
    if k.startswith(("R", "T3", "T5", "S59")) or k.startswith("MODULAR"):
        return False
    return True


def _tarifa_llanta_trailer(desc):
    """Costo/km de llantas de trailer por descripción/id del equipo."""
    k = _norm_txt(desc)
    llk = _TARIFAS.get("llantas_km", {})
    for kk, v in llk.items():
        if k and (k == kk or k in kk or kk in k):
            return float(v)
    return float(_TARIFAS.get("constants", {}).get("llanta_modular_km", 65.0))


# Palabras clave -> categoría de Costo Operativo (para clasificar anticipos Vulcano).
_CAT_OPERATIVO = [
    ("Peajes",                 ("peaje",)),
    ("Combustible",            ("combustible", "acpm", "diesel", "gasolina", "tanqueo")),
    ("Viáticos",               ("viatico", "viático", "alimentacion", "alimentación", "hospedaje", "hotel")),
    ("Escoltas",               ("escolta",)),
    ("Policías",               ("policia", "policía", "transito", "tránsito")),
    ("Transporte y Parqueaderos", ("parqueadero", "transporte", "grua", "grúa", "montacarga")),
    ("Mantenimiento",          ("manteni", "repuesto", "llanta", "taller", "mecanic")),
    ("Hidratación",            ("hidrata", "agua")),
    ("Subcontratados",         ("subcontrat", "proveedor", "alquiler")),
]


def _cat_operativo(texto):
    t = _norm_txt(texto).lower()
    for cat, kws in _CAT_OPERATIVO:
        if any(kw in t for kw in kws):
            return cat
    return "Varios"


def _costeo_calcular(cur, numero_osi):
    """Arma el informe completo de costeo/rentabilidad de una OSI, estilo artefacto.
    Cruza: presupuesto aprobado (días/operarios/equipos), anticipos Vulcano
    (costos operativos reales), facturación, y las tarifas maestras (costos
    ocultos). Jorge puede sobre-escribir km/galones/días vía costeo_inputs."""
    C = _TARIFAS.get("constants", {})
    ADMIN_PCT = float(C.get("admin_pct", 0.16))
    IMPU_PCT = float(C.get("impuesto_prov_pct", 0.008))
    LL_CAB = float(C.get("llanta_cabezote_km", 225.0))

    # 1) Presupuesto aprobado de la OSI (base "esperada").
    cur.execute("SELECT * FROM presupuesto_osi WHERE numero_osi=%s "
                "ORDER BY (estado='APROBADO') DESC, updated_at DESC LIMIT 1", (numero_osi,))
    presu = fetchone(cur)
    datos = {}
    if presu and presu.get("datos"):
        try:
            datos = json.loads(presu["datos"])
        except Exception:
            datos = {}
    equipos_presu = datos.get("equipos") or []
    tarifas_presu = datos.get("tarifas") or {}

    # 2) Inputs manuales de Jorge (km, galones, días) si los guardó.
    cur.execute("SELECT * FROM costeo_inputs WHERE numero_osi=%s", (numero_osi,))
    inp = fetchone(cur) or {}

    # 3) Anticipos reales de Vulcano de esta OSI -> Costos Operativos por categoría.
    cur.execute("SELECT tipo, placa, nombre, monto, comentarios FROM gastos_vulcano "
                "WHERE osi=%s AND NOT anulado", (numero_osi,))
    anticipos = fetchall(cur)
    operativos = {}
    placas_vistas = {}
    personas_vistas = {}
    for a in anticipos:
        cat = _cat_operativo((a.get("comentarios") or "") + " " + (a.get("tipo") or ""))
        operativos[cat] = operativos.get(cat, 0) + int(a.get("monto") or 0)
        pl = _norm_txt(a.get("placa"))
        if pl:
            placas_vistas[pl] = True
        nm = _norm_txt(a.get("nombre"))
        if nm:
            personas_vistas[nm] = True

    # 4) Días de operación: override de Jorge > suma del presupuesto > por defecto.
    dias = 0
    if inp.get("dias_override"):
        dias = int(inp["dias_override"])
    else:
        for e in equipos_presu:
            try:
                dias = max(dias, int(float(e.get("dias") or 0)))
            except Exception:
                pass
    if dias <= 0:
        dias = 1

    # 5) Km y galones: los pone Jorge (GPS/lectura). Si no, km del presupuesto.
    km = 0
    if inp.get("km_cabezote") is not None:
        km = int(inp["km_cabezote"] or 0)
    else:
        for e in equipos_presu:
            for tr in (e.get("tramos") or []):
                try:
                    km += int(float(tr.get("km") or 0))
                except Exception:
                    pass
    galones = float(inp.get("galones") or 0)
    precio_galon = float(inp.get("precio_galon") or tarifas_presu.get("precio_galon")
                         or C.get("combustible_bombas_precio", 11000.0))

    # 6) Equipos y personas a costear (ocultos). Preferimos lo que Jorge fijó;
    # si no, lo que aparece en los anticipos reales; si no, el presupuesto.
    placas = list((inp.get("equipos_json") and json.loads(inp["equipos_json"])) or
                  list(placas_vistas.keys()))
    personas = list((inp.get("personas_json") and json.loads(inp["personas_json"])) or
                    list(personas_vistas.keys()))
    # Si el presupuesto declara nº de operarios/auxiliares y no hay personas
    # concretas, contamos con el costo/día promedio de la nómina.
    n_personas_presu = 0
    for e in equipos_presu:
        try:
            n_personas_presu += int(float(e.get("operarios") or 0)) + int(float(e.get("auxiliares") or 0))
        except Exception:
            pass

    # 7) COSTOS OCULTOS.
    nomina = 0.0
    detalle_personas = []
    for nm in personas:
        d = _tarifa_persona(nm)
        nomina += d * dias
        detalle_personas.append({"nombre": nm, "dia": round(d), "dias": dias, "total": round(d * dias)})
    if not personas and n_personas_presu > 0:
        per = _TARIFAS.get("personal", {})
        prom = (sum(per.values()) / len(per)) if per else 0
        nomina = prom * n_personas_presu * dias
        detalle_personas.append({"nombre": f"{n_personas_presu} persona(s) (promedio)",
                                 "dia": round(prom), "dias": dias, "total": round(nomina)})

    ll_cab = dep_cab = dep_tra = seg_tot = perm_tot = ll_tra = 0.0
    detalle_equipos = []
    for pl in placas:
        depd, segd, permd = _tarifa_equipo_placa(pl)
        cab = _es_cabezote(pl)
        dcab = depd * dias if cab else 0.0
        dtra = depd * dias if not cab else 0.0
        lcab = km * LL_CAB if cab else 0.0
        ltra = km * _tarifa_llanta_trailer(pl) if not cab else 0.0
        dep_cab += dcab; dep_tra += dtra
        ll_cab += lcab; ll_tra += ltra
        seg_tot += segd * dias
        perm_tot += permd * dias
        detalle_equipos.append({
            "placa": pl, "cabezote": cab, "dias": dias, "km": km,
            "depreciacion": round(dcab + dtra),
            "llantas": round(lcab + ltra),
            "seguro": round(segd * dias), "permiso": round(permd * dias),
        })

    facturacion = 0
    if presu:
        of_digits = re.sub(r"\D", "", str(presu.get("oferta_num") or ""))
        if of_digits:
            cur.execute("SELECT COALESCE(SUM(valor),0) AS f FROM facturas "
                        "WHERE regexp_replace(oferta_num,'\\D','','g')=%s "
                        "AND UPPER(TRIM(COALESCE(estado_proyecto,''))) LIKE 'FACTURADO%%'",
                        (of_digits,))
            facturacion = int(fetchone(cur)["f"] or 0)
    if not facturacion and presu:
        facturacion = int(presu.get("facturacion_esperada") or 0)

    prov_impuestos = round(facturacion * IMPU_PCT)
    combustible_bombas = round(galones * precio_galon)
    if combustible_bombas:
        operativos["Combustible Bombas"] = operativos.get("Combustible Bombas", 0) + combustible_bombas

    total_operativos = sum(operativos.values())
    ocultos = {
        "Nómina": round(nomina),
        "Llantas Cabezote": round(ll_cab),
        "Llantas Trailer": round(ll_tra),
        "Depreciación Cabezote": round(dep_cab),
        "Depreciación Trailer": round(dep_tra),
        "Seguros": round(seg_tot),
        "Permisos": round(perm_tot),
        "Provisión Impuestos": prov_impuestos,
    }
    total_ocultos = sum(ocultos.values())
    administrativos = round((total_operativos + total_ocultos) * ADMIN_PCT)
    uai = facturacion - total_operativos - total_ocultos - administrativos
    rent_pct = round(uai / facturacion * 100, 1) if facturacion > 0 else None
    util_operativa = facturacion - total_operativos

    return {
        "numero_osi": numero_osi,
        "oferta": presu.get("oferta_num") if presu else None,
        "cliente": presu.get("cliente") if presu else None,
        "tiene_presupuesto": bool(presu),
        "estado_presupuesto": presu.get("estado") if presu else None,
        "dias": dias, "km": km, "galones": galones, "precio_galon": precio_galon,
        "facturacion": facturacion,
        "operativos": operativos, "total_operativos": total_operativos,
        "ocultos": ocultos, "total_ocultos": total_ocultos,
        "administrativos": administrativos, "admin_pct": ADMIN_PCT,
        "utilidad_operativa": util_operativa,
        "uai": uai, "rentabilidad_pct": rent_pct,
        "detalle_equipos": detalle_equipos, "detalle_personas": detalle_personas,
        "n_anticipos": len(anticipos),
        # Desglose del líder (lo que armó en el presupuesto) para que Jorge vea
        # el detalle completo junto a los costos ocultos.
        "equipos_presupuesto": equipos_presu,
        "tarifas_presupuesto": tarifas_presu,
        "total_estimado_presupuesto": int(presu.get("total_estimado") or 0) if presu else 0,
    }


_OSI_RE = re.compile(r"^2[0-9]{4}$")


def _gasto_osi(manifiesto, docref):
    """Regla de Natalia: la OSI es el manifiesto si empieza por año (25/26...);
    si el manifiesto no es una OSI, se toma el DocReference. Devuelve 'O#####'
    (como se guarda numero_osi en presupuesto_osi) o None si no cruza."""
    for v in (manifiesto, docref):
        s = re.sub(r"\D", "", str(v or ""))
        if _OSI_RE.match(s):
            return "O" + s
    return None


def _recalc_total_real(cur):
    """Recalcula el EJECUTADO de cada presupuesto = suma de sus anticipos (no
    anulados), amarrados por OSI. No toca presupuestos sin gastos."""
    cur.execute("""
        UPDATE presupuesto_osi p SET total_real = COALESCE((
            SELECT SUM(g.monto) FROM gastos_vulcano g
            WHERE g.osi = p.numero_osi AND NOT g.anulado
        ), 0), updated_at = now()
    """)


@app.post("/api/gastos/importar")
async def gastos_importar(request: Request, archivo: UploadFile = File(...)):
    """Jorge sube la 'Consulta de anticipos' exportada de Vulcano. Cada anticipo
    se ubica en su OSI por el manifiesto y alimenta el EJECUTADO (total_real) del
    presupuesto de esa OSI. Dedup por número de documento -> reimportar no duplica."""
    _require_modulo(request, "rentabilidad")
    if not OPENPYXL_OK:
        raise HTTPException(500, "openpyxl no está instalado en el servidor")
    from openpyxl import load_workbook
    contenido = await archivo.read()
    try:
        wb = load_workbook(BytesIO(contenido), data_only=True)
    except Exception as e:
        raise HTTPException(400, f"No se pudo leer el Excel: {e}")

    ws = None
    for nombre in wb.sheetnames:
        if "anticip" in nombre.lower():
            ws = wb[nombre]; break
    ws = ws or wb[wb.sheetnames[0]]

    hdr = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(1, c).value
        if v:
            hdr[str(v).strip().lower()] = c

    def col(*names):
        for a in names:
            if a in hdr:
                return hdr[a]
        return None

    ix = {
        "doc": col("documento"), "tipo": col("tipo"),
        "manif": col("manifiesto"), "ref": col("docreference", "docref", "docreferencia"),
        "fecha": col("fecha"), "tit": col("titular"), "placa": col("placa"),
        "nom": col("nombre"), "monto": col("monto"),
        "com": col("comentarios"), "anul": col("anulado"),
    }
    if not ix["doc"] or not ix["monto"] or not ix["manif"]:
        raise HTTPException(400, "El Excel no parece la consulta de anticipos "
                                 "(faltan columnas Documento/Manifiesto/Monto).")

    filas = []
    botadas = 0
    for r in range(2, ws.max_row + 1):
        doc = ws.cell(r, ix["doc"]).value
        nom = ws.cell(r, ix["nom"]).value if ix["nom"] else None
        # Fila de TOTAL del reporte: sin documento ni nombre.
        if doc is None and nom is None:
            botadas += 1
            continue
        documento = _vul_str(doc)
        if not documento:
            botadas += 1
            continue
        manif = _vul_str(ws.cell(r, ix["manif"]).value)
        ref = _vul_str(ws.cell(r, ix["ref"]).value) if ix["ref"] else None
        fecha_val = ws.cell(r, ix["fecha"]).value if ix["fecha"] else None
        fecha = fecha_val.date() if isinstance(fecha_val, datetime) else (fecha_val if isinstance(fecha_val, date) else None)
        anul_raw = (str(ws.cell(r, ix["anul"]).value).strip().lower() if ix["anul"] and ws.cell(r, ix["anul"]).value is not None else "")
        filas.append({
            "documento": documento,
            "tipo": _vul_str(ws.cell(r, ix["tipo"]).value) if ix["tipo"] else None,
            "manifiesto": manif, "docref": ref,
            "osi": _gasto_osi(manif, ref),
            "fecha": fecha,
            "titular": _vul_str(ws.cell(r, ix["tit"]).value) if ix["tit"] else None,
            "placa": _vul_str(ws.cell(r, ix["placa"]).value) if ix["placa"] else None,
            "nombre": _vul_str(nom),
            "monto": _vul_num(ws.cell(r, ix["monto"]).value),
            "comentarios": _vul_str(ws.cell(r, ix["com"]).value) if ix["com"] else None,
            "anulado": anul_raw in ("si", "sí", "yes", "true", "1"),
        })

    if not filas:
        raise HTTPException(400, "El Excel no tiene anticipos legibles.")

    nuevas = actualizadas = 0
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            for f in filas:
                cur.execute("SELECT id FROM gastos_vulcano WHERE documento=%s", (f["documento"],))
                if fetchone(cur) is None:
                    cur.execute("""
                        INSERT INTO gastos_vulcano
                            (documento, tipo, manifiesto, docref, osi, fecha, titular,
                             placa, nombre, monto, comentarios, anulado)
                        VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                    """, (f["documento"], f["tipo"], f["manifiesto"], f["docref"], f["osi"],
                          f["fecha"], f["titular"], f["placa"], f["nombre"], f["monto"],
                          f["comentarios"], f["anulado"]))
                    nuevas += 1
                else:
                    cur.execute("""
                        UPDATE gastos_vulcano SET
                            tipo=%s, manifiesto=%s, docref=%s, osi=%s, fecha=%s,
                            titular=%s, placa=%s, nombre=%s, monto=%s, comentarios=%s,
                            anulado=%s, importado_at=now()
                        WHERE documento=%s
                    """, (f["tipo"], f["manifiesto"], f["docref"], f["osi"], f["fecha"],
                          f["titular"], f["placa"], f["nombre"], f["monto"], f["comentarios"],
                          f["anulado"], f["documento"]))
                    actualizadas += 1
            _recalc_total_real(cur)
            # Resumen para la pantalla.
            cur.execute("SELECT numero_osi FROM presupuesto_osi "
                        "WHERE numero_osi IS NOT NULL AND estado='APROBADO'")
            osis_con_presu = {r["numero_osi"] for r in fetchall(cur)}
    except HTTPException:
        raise
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))

    reales = [f for f in filas if not f["anulado"]]
    monto_total = sum(f["monto"] for f in reales)
    sin_osi = [f for f in reales if not f["osi"]]
    cruzaron = [f for f in reales if f["osi"] and f["osi"] in osis_con_presu]
    sin_presu = {}
    for f in reales:
        if f["osi"] and f["osi"] not in osis_con_presu:
            sin_presu.setdefault(f["osi"], 0)
            sin_presu[f["osi"]] += f["monto"]
    return {
        "ok": True,
        "leidas": len(filas), "fila_total_botada": botadas,
        "nuevas": nuevas, "actualizadas": actualizadas,
        "anulados": sum(1 for f in filas if f["anulado"]),
        "monto_total": monto_total,
        "cruzaron_osi_con_presupuesto": len(cruzaron),
        "monto_cruzado": sum(f["monto"] for f in cruzaron),
        "osis_sin_presupuesto": [{"osi": k, "monto": v} for k, v in sorted(sin_presu.items())],
        "sin_osi": len(sin_osi),
        "monto_sin_osi": sum(f["monto"] for f in sin_osi),
    }


@app.get("/api/rentabilidad/osi")
def rentabilidad_osi():
    """Rentabilidad real por OSI (=oferta): Facturado vs Presupuestado vs
    Ejecutado. El presupuesto lo arma el líder; el ejecutado sale de los
    anticipos importados de Vulcano (gastos_vulcano)."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            # Ejecutado por OSI (fuente de verdad: los anticipos no anulados).
            cur.execute(
                "SELECT osi, COUNT(*) AS n, COALESCE(SUM(monto),0) AS monto "
                "FROM gastos_vulcano WHERE NOT anulado AND osi IS NOT NULL GROUP BY osi")
            eje = {r["osi"]: (int(r["n"]), int(r["monto"])) for r in fetchall(cur)}
            # Solo el presupuesto APROBADO por Boris sirve de base a Jorge.
            cur.execute(
                "SELECT numero_osi, oferta_num, cliente, facturacion_esperada, "
                "total_estimado, estado FROM presupuesto_osi "
                "WHERE estado='APROBADO' ORDER BY numero_osi")
            presus = fetchall(cur)
            rows = []
            con_presu = set()
            for p in presus:
                osi = p["numero_osi"]
                con_presu.add(osi)
                of_digits = re.sub(r"\D", "", str(p["oferta_num"] or ""))
                facturado = 0
                if of_digits:
                    cur.execute(
                        "SELECT COALESCE(SUM(valor),0) AS f FROM facturas "
                        "WHERE regexp_replace(oferta_num,'\\D','','g')=%s "
                        "AND UPPER(TRIM(COALESCE(estado_proyecto,''))) LIKE 'FACTURADO%%'",
                        (of_digits,))
                    facturado = int(fetchone(cur)["f"] or 0)
                n_ant, ejec = eje.get(osi, (0, 0))
                presupuestado = int(p["total_estimado"] or 0)
                rows.append({
                    "osi": osi, "oferta": p["oferta_num"], "cliente": p["cliente"],
                    "facturado": facturado, "presupuestado": presupuestado,
                    "ejecutado": ejec, "n_anticipos": n_ant,
                    "utilidad": facturado - ejec,
                    "sobre_presupuesto": (ejec > presupuestado and presupuestado > 0),
                    "estado_presupuesto": p["estado"],
                })
            # OSIs con gastos pero SIN presupuesto creado.
            sin_presu = [{"osi": o, "ejecutado": v[1], "n_anticipos": v[0]}
                         for o, v in sorted(eje.items()) if o not in con_presu]
            # Gastos sin OSI (a revisar).
            cur.execute(
                "SELECT documento, monto, manifiesto, docref, nombre FROM gastos_vulcano "
                "WHERE osi IS NULL AND NOT anulado ORDER BY monto DESC")
            sin_osi = fetchall(cur)
        return {"rows": rows, "sin_presupuesto": sin_presu, "sin_osi": sin_osi}
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.get("/api/gastos/por_osi")
def gastos_por_osi(osi: str = Query(...)):
    """Detalle de anticipos de una OSI (para abrir el desglose del EJECUTADO)."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute(
                "SELECT documento, tipo, fecha, placa, nombre, monto, comentarios, anulado "
                "FROM gastos_vulcano WHERE osi=%s ORDER BY fecha, documento", (osi,))
            return {"osi": osi, "anticipos": fetchall(cur)}
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.get("/api/costeo/osi/{numero_osi}")
def costeo_osi_get(numero_osi: str, request: Request):
    """Informe de costeo/rentabilidad de una OSI (JSON). Lo ven Jorge
    (rentabilidad), Boris (aprobar_presupuesto, solo lectura) y admin."""
    _require_modulo(request, "rentabilidad", "aprobar_presupuesto")
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            return _costeo_calcular(cur, numero_osi)
    except HTTPException:
        raise
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.post("/api/costeo/osi/{numero_osi}")
def costeo_osi_set(numero_osi: str, body: dict, request: Request):
    """Jorge (rentabilidad) guarda km/galones/días del informe. Recalcula y
    devuelve el informe actualizado."""
    _require_modulo(request, "rentabilidad")
    u = getattr(request.state, "user", {}) or {}
    try:
        km = body.get("km_cabezote")
        gal = body.get("galones")
        dias = body.get("dias_override")
        pgal = body.get("precio_galon")
        km = int(km) if km not in (None, "") else None
        gal = float(gal) if gal not in (None, "") else None
        dias = int(dias) if dias not in (None, "") else None
        pgal = float(pgal) if pgal not in (None, "") else None
        eq = body.get("equipos") or None
        pe = body.get("personas") or None
        eq_j = json.dumps(eq) if eq else None
        pe_j = json.dumps(pe) if pe else None
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("""
                INSERT INTO costeo_inputs
                    (numero_osi, km_cabezote, galones, dias_override, precio_galon,
                     equipos_json, personas_json, updated_by, updated_at)
                VALUES (%s,%s,%s,%s,%s,%s,%s,%s, now())
                ON CONFLICT (numero_osi) DO UPDATE SET
                    km_cabezote=EXCLUDED.km_cabezote, galones=EXCLUDED.galones,
                    dias_override=EXCLUDED.dias_override, precio_galon=EXCLUDED.precio_galon,
                    equipos_json=EXCLUDED.equipos_json, personas_json=EXCLUDED.personas_json,
                    updated_by=EXCLUDED.updated_by, updated_at=now()
            """, (numero_osi, km, gal, dias, pgal, eq_j, pe_j,
                  (u.get("nombre") or u.get("username") or "—")))
            return _costeo_calcular(cur, numero_osi)
    except HTTPException:
        raise
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


def _pesos(n):
    try:
        return "$" + f"{int(round(n)):,}".replace(",", ".")
    except Exception:
        return "$0"


def _costeo_informe_html(d: dict) -> str:
    """Informe completo estilo artefacto (naranja/negro) listo para descargar."""
    def fila(label, valor, pct=None, cls=""):
        p = f'<td style="text-align:right;color:#666">{pct}</td>' if pct is not None else "<td></td>"
        return (f'<tr class="{cls}"><td>{label}</td>'
                f'<td style="text-align:right">{_pesos(valor)}</td>{p}</tr>')

    op = d["operativos"]; oc = d["ocultos"]
    fact = d["facturacion"] or 0
    def pc(v):
        return f"{round(v/fact*100,1)}%" if fact > 0 else "—"
    op_rows = "".join(fila(k, v, pc(v)) for k, v in sorted(op.items(), key=lambda x: -x[1]) if v)
    oc_rows = "".join(fila(k, v, pc(v)) for k, v in oc.items() if v)
    eq_rows = "".join(
        f'<tr><td>{e["placa"]}</td><td style="text-align:center">{"Cabezote" if e["cabezote"] else "Trailer"}</td>'
        f'<td style="text-align:center">{e["dias"]}</td><td style="text-align:center">{e["km"]:,}</td>'
        f'<td style="text-align:right">{_pesos(e["depreciacion"])}</td>'
        f'<td style="text-align:right">{_pesos(e["llantas"])}</td>'
        f'<td style="text-align:right">{_pesos(e["seguro"]+e["permiso"])}</td></tr>'
        for e in d["detalle_equipos"]) or '<tr><td colspan="7" style="color:#999;text-align:center">Sin equipos costeados</td></tr>'
    rent = d["rentabilidad_pct"]
    rent_txt = f"{rent}%" if rent is not None else "—"
    rent_color = "#16a34a" if (rent is not None and rent >= 0) else "#dc2626"
    return f"""<!doctype html><html lang="es"><head><meta charset="utf-8">
<title>Informe Rentabilidad OSI {d['numero_osi']}</title>
<style>
 *{{box-sizing:border-box;font-family:'Segoe UI',Arial,sans-serif}}
 body{{margin:0;background:#f4f4f5;color:#18181b;padding:24px}}
 .wrap{{max-width:900px;margin:0 auto;background:#fff;border-radius:14px;overflow:hidden;
   box-shadow:0 4px 24px rgba(0,0,0,.08)}}
 .head{{background:linear-gradient(135deg,#111 0%,#1f2937 100%);color:#fff;padding:26px 30px}}
 .head h1{{margin:0;font-size:22px}} .head .orange{{color:#f97316}}
 .head p{{margin:4px 0 0;color:#d1d5db;font-size:13px}}
 .kpis{{display:flex;flex-wrap:wrap;gap:12px;padding:20px 30px;background:#fafafa}}
 .kpi{{flex:1;min-width:150px;background:#fff;border:1px solid #eee;border-radius:10px;padding:14px}}
 .kpi .l{{font-size:11px;color:#888;text-transform:uppercase;letter-spacing:.4px}}
 .kpi .v{{font-size:19px;font-weight:700;margin-top:4px}}
 .sec{{padding:8px 30px 20px}} h2{{font-size:15px;border-left:4px solid #f97316;padding-left:10px;margin:22px 0 10px}}
 table{{width:100%;border-collapse:collapse;font-size:13px}}
 th,td{{padding:8px 10px;border-bottom:1px solid #f0f0f0}}
 th{{text-align:left;color:#666;font-size:11px;text-transform:uppercase;background:#fafafa}}
 tr.total td{{font-weight:700;border-top:2px solid #111;background:#fff8f2}}
 .foot{{padding:16px 30px;color:#999;font-size:11px;border-top:1px solid #eee}}
</style></head><body><div class="wrap">
 <div class="head">
   <h1>Informe de <span class="orange">Rentabilidad</span></h1>
   <p>OSI <b>{d['numero_osi']}</b> · Oferta {d['oferta'] or '—'} · {d['cliente'] or '—'}</p>
   <p>Días operación: {d['dias']} · Km: {d['km']:,} · Galones: {d['galones']:g}</p>
 </div>
 <div class="kpis">
   <div class="kpi"><div class="l">Facturación</div><div class="v">{_pesos(fact)}</div></div>
   <div class="kpi"><div class="l">Costos Operativos</div><div class="v">{_pesos(d['total_operativos'])}</div></div>
   <div class="kpi"><div class="l">Costos Ocultos</div><div class="v">{_pesos(d['total_ocultos'])}</div></div>
   <div class="kpi"><div class="l">Administrativos {round(d['admin_pct']*100,2)}%</div><div class="v">{_pesos(d['administrativos'])}</div></div>
   <div class="kpi"><div class="l">Utilidad antes de imp.</div><div class="v">{_pesos(d['uai'])}</div></div>
   <div class="kpi"><div class="l">Rentabilidad</div><div class="v" style="color:{rent_color}">{rent_txt}</div></div>
 </div>
 <div class="sec">
   <h2>Costos Operativos (anticipos Vulcano + bombas)</h2>
   <table><thead><tr><th>Detalle</th><th style="text-align:right">Valor</th><th style="text-align:right">% Fact.</th></tr></thead>
   <tbody>{op_rows}{fila("Total Operativos", d['total_operativos'], pc(d['total_operativos']), 'total')}</tbody></table>

   <h2>Costos Ocultos (días × tarifa + km × tarifa)</h2>
   <table><thead><tr><th>Detalle</th><th style="text-align:right">Valor</th><th style="text-align:right">% Fact.</th></tr></thead>
   <tbody>{oc_rows}{fila("Total Ocultos", d['total_ocultos'], pc(d['total_ocultos']), 'total')}</tbody></table>

   <h2>Equipos costeados</h2>
   <table><thead><tr><th>Placa</th><th style="text-align:center">Tipo</th><th style="text-align:center">Días</th>
   <th style="text-align:center">Km</th><th style="text-align:right">Depreciación</th>
   <th style="text-align:right">Llantas</th><th style="text-align:right">Seguros+Permisos</th></tr></thead>
   <tbody>{eq_rows}</tbody></table>

   <h2>Resultado</h2>
   <table><tbody>
   {fila("Facturación", fact)}
   {fila("(−) Costos Operativos", -d['total_operativos'])}
   {fila("(−) Costos Ocultos", -d['total_ocultos'])}
   {fila("(−) Administrativos", -d['administrativos'])}
   {fila("Utilidad Antes de Impuestos", d['uai'], rent_txt, 'total')}
   </tbody></table>
 </div>
 <div class="foot">Generado automáticamente por Control de Ofertas · Tarifas maestras del Excel de rentabilidad ·
   Costos operativos = {d['n_anticipos']} anticipo(s) de Vulcano. Este informe es informativo.</div>
</div></body></html>"""


@app.get("/api/costeo/osi/{numero_osi}/informe")
def costeo_osi_informe(numero_osi: str, request: Request):
    """Descarga el informe de rentabilidad en HTML. Prioriza el informe que
    generó el artefacto de Jorge (guardado en costeo_informe). Si aún no lo ha
    hecho, cae al informe automático de la plataforma como respaldo.
    Accesible por Jorge, Boris y admin."""
    _require_modulo(request, "rentabilidad", "aprobar_presupuesto")
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT html FROM costeo_informe WHERE numero_osi=%s", (numero_osi,))
            saved = fetchone(cur)
            if saved and (saved.get("html") or "").strip():
                fn = f"Informe_{numero_osi}_Boom.html"
                return HTMLResponse(saved["html"], headers={
                    "Content-Disposition": f'attachment; filename="{fn}"'})
            d = _costeo_calcular(cur, numero_osi)
        html = _costeo_informe_html(d)
        fn = f"Informe_Rentabilidad_{numero_osi}.html"
        return HTMLResponse(html, headers={
            "Content-Disposition": f'attachment; filename="{fn}"'})
    except HTTPException:
        raise
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.post("/api/costeo/osi/{numero_osi}/informe-guardado")
async def costeo_osi_informe_guardar(numero_osi: str, request: Request):
    """Auto-guardado: la plataforma captura el informe que generó el artefacto
    de Jorge y lo guarda pegado a la OSI. Solo Rentabilidad (Jorge)."""
    u = _require_modulo(request, "rentabilidad")
    try:
        body = await request.json()
    except Exception:
        body = {}
    html = (body or {}).get("html") or ""
    if not html.strip():
        raise HTTPException(400, "Informe vacío")
    quien = _presu_actor(u)
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("""
                INSERT INTO costeo_informe (numero_osi, html, oferta_num, cliente, updated_by, updated_at)
                VALUES (%s,%s,%s,%s,%s, now())
                ON CONFLICT (numero_osi) DO UPDATE SET
                  html=EXCLUDED.html, oferta_num=EXCLUDED.oferta_num,
                  cliente=EXCLUDED.cliente, updated_by=EXCLUDED.updated_by,
                  updated_at=now()
            """, (numero_osi, html, (body or {}).get("oferta_num") or None,
                  (body or {}).get("cliente") or None, quien))
            conn.commit()
        return {"ok": True, "numero_osi": numero_osi}
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.get("/api/costeo/osi/{numero_osi}/informe-guardado")
def costeo_osi_informe_estado(numero_osi: str, request: Request):
    """¿Ya hay informe del artefacto guardado para esta OSI? (para pintar el
    botón). Lo consultan Jorge, Boris y admin."""
    _require_modulo(request, "rentabilidad", "aprobar_presupuesto")
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT oferta_num, cliente, updated_by, updated_at "
                        "FROM costeo_informe WHERE numero_osi=%s", (numero_osi,))
            r = fetchone(cur)
        if not r:
            return {"existe": False}
        ua = r.get("updated_at")
        return {"existe": True, "oferta_num": r.get("oferta_num"),
                "cliente": r.get("cliente"), "updated_by": r.get("updated_by"),
                "updated_at": ua.isoformat() if isinstance(ua, (date, datetime)) else ua}
    except Exception as e:
        raise HTTPException(500, str(e))


@app.get("/api/ofertas")
def list_ofertas():
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            # LISTA LIVIANA: esta ruta la consulta cada pantalla abierta cada 60 s.
            # Antes enviaba el documento completo de cada oferta del generador
            # (pdf_data.ia_html con fotos ≈ 99,9 % del peso, ~55 MB por consulta):
            # era casi todo el tráfico de salida que cobra Railway y picos de RAM.
            # El documento completo se pide solo al abrir una oferta (/api/ofertas/{id}).
            try:
                cur.execute("SELECT column_name FROM information_schema.columns "
                            "WHERE table_name='ofertas' ORDER BY ordinal_position")
                cols = [r[0] for r in cur.fetchall()]
                _pd = "NULLIF(pdf_data::text, '')::jsonb"
                sel = ", ".join(
                    (f"(CASE WHEN jsonb_typeof({_pd}) = 'object' THEN {_pd} - 'ia_html' "
                     f"ELSE {_pd} END) AS pdf_data") if c == "pdf_data" else c
                    for c in cols)
                # Panel de Operación: si tracking lleva la oferta (OSI escrita allá),
                # Ofertas Aprobadas muestra la etiqueta "Panel" y el número de OSI.
                sel += (", EXISTS (SELECT 1 FROM osi p WHERE p.oferta_id = ofertas.id "
                        "AND p.panel_servicio_id IS NOT NULL AND p.estado <> 'Cancelado') AS panel_vinculada"
                        ", (SELECT string_agg(p.numero_osi, ', ' ORDER BY p.id) FROM osi p "
                        "WHERE p.oferta_id = ofertas.id AND p.panel_servicio_id IS NOT NULL "
                        "AND p.estado <> 'Cancelado' AND left(p.numero_osi, 6) <> 'PANEL-') AS panel_osi")
                cur.execute(f"SELECT {sel} FROM ofertas ORDER BY CAST(num AS INTEGER) DESC")
                return fetchall(cur)
            except Exception:
                # Red de seguridad: si la versión liviana fallara, la lista completa
                # (como antes) para que la plataforma nunca quede en blanco.
                traceback.print_exc()
                conn.rollback()
                cur.execute("SELECT * FROM ofertas ORDER BY CAST(num AS INTEGER) DESC")
                return fetchall(cur)
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.get("/api/tarifario")
def tarifario():
    """Tarifario automático: histórico de TODAS las ofertas realizadas con su
    carga (descripción), origen, destino, equipo (unidad) y valor. Origen/destino/
    carga se leen del contenido de la oferta (pdf_data); valor/unidad/tipo/cliente
    salen de columnas. Sirve como referencia de precios al cotizar algo parecido.
    No incluye anuladas ni pruebas."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            # Incluye TODAS las ofertas. Origen/destino/carga salen del contenido de
            # la oferta (pdf_data); si falta ahí, se RELLENAN desde la hoja "Ofertas
            # Aprobadas" (tabla `facturas`, que sí trae origen/destino/descripción
            # por oferta). Así cubrimos el máximo posible de rutas.
            cur.execute("""
                SELECT o.num, o.fecha, o.cliente,
                       COALESCE(NULLIF(TRIM(o.pdf_data->>'origen'),''),  fa.origen, '')      AS origen,
                       COALESCE(NULLIF(TRIM(o.pdf_data->>'destino'),''), fa.destino, '')     AS destino,
                       COALESCE(NULLIF(TRIM(o.pdf_data->>'descripcion'),''), fa.descripcion, '') AS carga,
                       COALESCE(o.unidad,'')  AS equipo,
                       COALESCE(o.tipo,'')    AS tipo,
                       COALESCE(o.valor,0)    AS valor,
                       COALESCE(NULLIF(o.moneda,''),'COP') AS moneda,
                       COALESCE(o.respuesta,'') AS respuesta,
                       COALESCE(o.seguimiento,'') AS seguimiento
                FROM ofertas o
                LEFT JOIN LATERAL (
                    SELECT NULLIF(TRIM(f.origen),'')      AS origen,
                           NULLIF(TRIM(f.destino),'')     AS destino,
                           NULLIF(TRIM(f.descripcion),'') AS descripcion
                    FROM facturas f
                    WHERE f.oferta_num = o.num
                      AND (NULLIF(TRIM(f.origen),'') IS NOT NULL
                           OR NULLIF(TRIM(f.destino),'') IS NOT NULL
                           OR NULLIF(TRIM(f.descripcion),'') IS NOT NULL)
                    ORDER BY f.id
                    LIMIT 1
                ) fa ON TRUE
                WHERE o.anulada IS NOT TRUE AND o.es_prueba IS NOT TRUE
                  AND COALESCE(o.valor,0) > 0
                ORDER BY o.fecha DESC NULLS LAST, CAST(o.num AS INTEGER) DESC
            """)
            filas = fetchall(cur)
        for f in filas:
            fe = f.get("fecha")
            f["fecha"] = fe.isoformat() if hasattr(fe, "isoformat") else (fe or "")
            f["con_ruta"] = bool((f.get("origen") or "").strip() or (f.get("destino") or "").strip())
        con_ruta = sum(1 for f in filas if f["con_ruta"])
        return {"ofertas": filas, "total": len(filas), "con_ruta": con_ruta}
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


# Facturación de CONTRATOS (sin número de oferta) según hoja "Facturación"
# del Excel de agosto. Es una línea resumen; el detalle se cargará después.
CONTRATOS_FACTURADO_2026 = 2_623_851_133


@app.get("/api/facturas")
def list_facturas(oferta: Optional[str] = Query(None)):
    """Facturas (1 oferta -> N facturas). Cada fila de la hoja 'Ofertas Aprobadas'
    es UNA línea facturable. Un mismo N° de factura puede cubrir varias ofertas.
    Si se pasa ?oferta=260123 devuelve solo las líneas de esa oferta."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            if oferta:
                cur.execute(
                    "SELECT oferta_num,ref_original,mes,cliente,descripcion,origen,destino,"
                    "valor,estado_proyecto,responsable,no_factura "
                    "FROM facturas WHERE oferta_num=%s ORDER BY id", (oferta,))
            else:
                cur.execute(
                    "SELECT oferta_num,ref_original,mes,cliente,descripcion,origen,destino,"
                    "valor,estado_proyecto,responsable,no_factura FROM facturas ORDER BY id")
            return fetchall(cur)
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.get("/api/facturas/por_oferta")
def facturas_por_oferta():
    """Agrupa las facturas por número de oferta para el módulo Ofertas Aprobadas.
    Devuelve un dict { oferta_num: {n, facturado_real, total_lineas, lineas:[...]} }.
    'facturado_real' suma solo estados FACTURADO% (facturación real);
    'total_lineas' suma todo (incluye proyección: POR EJECUTAR / EN EJECUCIÓN / EJECUTADO)."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute(
                "SELECT oferta_num,mes,estado_proyecto,valor,no_factura,descripcion "
                "FROM facturas WHERE oferta_num IS NOT NULL ORDER BY oferta_num, id")
            out = {}
            for num, mes, estado, valor, nofact, desc in cur.fetchall():
                g = out.setdefault(num, {"n": 0, "facturado_real": 0,
                                         "total_lineas": 0, "lineas": []})
                v = int(valor or 0)
                g["n"] += 1
                g["total_lineas"] += v
                if (estado or "").upper().startswith("FACTURADO"):
                    g["facturado_real"] += v
                g["lineas"].append({
                    "mes": mes, "estado": estado, "valor": v,
                    "no_factura": nofact, "descripcion": desc,
                })
            return out
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.get("/api/ofertas_2025")
def list_ofertas_2025():
    """Ofertas 2025 (histórico facturado), tabla separada."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT * FROM ofertas_2025 ORDER BY valor_facturado DESC")
            return fetchall(cur)
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.get("/api/contratos")
def list_contratos():
    """Contratos reales (mensuales), por cliente."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT * FROM facturacion_cat WHERE categoria='CONTRATO' "
                        "ORDER BY valor_facturado DESC")
            return fetchall(cur)
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.get("/api/facturacion_cat")
def list_facturacion_cat(categoria: Optional[str] = Query(None)):
    """Facturas sin número de oferta, categorizadas por cliente.
    categoria opcional: CONTRATO | 2025_ANO_PASADO | OTROS."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            if categoria:
                cur.execute("SELECT * FROM facturacion_cat WHERE categoria=%s "
                            "ORDER BY valor_facturado DESC", (categoria,))
            else:
                cur.execute("SELECT * FROM facturacion_cat "
                            "ORDER BY categoria, valor_facturado DESC")
            return fetchall(cur)
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.get("/api/facturacion/resumen")
def facturacion_resumen():
    """Resumen general que concilia con el Excel, en 4 categorías:
    Ofertas 2026 + Año Anterior 2025 (numeradas + año pasado) + Contratos + Otros."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT COALESCE(SUM(valor_facturado),0) FROM ofertas "
                        "WHERE UPPER(respuesta)='ACEPTADA'")
            fact_2026 = cur.fetchone()[0] or 0
            cur.execute("SELECT COALESCE(SUM(valor_facturado),0), COUNT(*) FROM ofertas_2025")
            row = cur.fetchone()
            f2025_num, n_2025 = (row[0] or 0), (row[1] or 0)
            cur.execute("SELECT categoria, COALESCE(SUM(valor_facturado),0) "
                        "FROM facturacion_cat GROUP BY categoria")
            cat = {r[0]: (r[1] or 0) for r in cur.fetchall()}
        contratos = int(cat.get("CONTRATO", 0))
        ano_pasado = int(cat.get("2025_ANO_PASADO", 0))
        otros = int(cat.get("OTROS", 0))
        fact_2025 = int(f2025_num) + ano_pasado
        # Respaldo: si aún no se cargó facturacion_cat, usar el valor fijo.
        if contratos == 0 and ano_pasado == 0 and otros == 0:
            contratos = CONTRATOS_FACTURADO_2026
        return {
            "ofertas_2026": int(fact_2026),
            "ofertas_2025": fact_2025,
            "ofertas_2025_numeradas": int(f2025_num),
            "ofertas_2025_ano_pasado": ano_pasado,
            "contratos": contratos,
            "otros": otros,
            "total": int(fact_2026) + fact_2025 + contratos + otros,
            "n_ofertas_2025": int(n_2025),
        }
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.get("/api/facturacion/estado_proyecto")
def facturacion_estado_proyecto():
    """Reproduce la tabla dinámica de control (Natalia): agrupa la tabla
    `facturas` por `estado_proyecto` sumando el valor. Devuelve el facturado
    por mes, los estados de ejecución y la proyección (lo que aún NO se ha
    facturado = POR EJECUTAR + EN EJECUCIÓN + EJECUTADO)."""
    _ORDEN_MES = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO",
                  "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"]
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute(
                "SELECT UPPER(TRIM(COALESCE(estado_proyecto,''))) e, "
                "COUNT(*) n, COALESCE(SUM(valor),0) v "
                "FROM facturas GROUP BY 1")
            filas = fetchall(cur)
            # Detalle línea a línea de las ofertas que aún NO se han facturado
            # (por ejecutar / en ejecución / ejecutado) para desplegar en el panel.
            cur.execute(
                "SELECT oferta_num, ref_original, cliente, descripcion, mes, responsable, "
                "COALESCE(valor,0) valor, UPPER(TRIM(COALESCE(estado_proyecto,''))) e "
                "FROM facturas "
                "WHERE UPPER(TRIM(COALESCE(estado_proyecto,''))) IN "
                "('POR EJECUTAR','EN EJECUCION','EN EJECUCIÓN','EJECUTADO') "
                "ORDER BY valor DESC")
            filas_det = fetchall(cur)

        facturado_mes = {}     # mes -> {valor, n}
        proyeccion = {"POR EJECUTAR": {"valor": 0, "n": 0},
                      "EN EJECUCION": {"valor": 0, "n": 0},
                      "EJECUTADO": {"valor": 0, "n": 0}}
        detalle = {"POR EJECUTAR": [], "EN EJECUCION": [], "EJECUTADO": []}
        for r in filas_det:
            e_norm = (r.get("e") or "").strip().replace("Ó", "O").replace("Í", "I")
            if e_norm not in detalle:
                continue
            detalle[e_norm].append({
                "oferta_num": r.get("oferta_num") or "",
                "ref_original": r.get("ref_original") or "",
                "cliente": r.get("cliente") or "",
                "descripcion": r.get("descripcion") or "",
                "mes": r.get("mes") or "",
                "responsable": r.get("responsable") or "",
                "valor": int(r.get("valor") or 0),
            })
        cancelado = {"valor": 0, "n": 0}
        otros = {"valor": 0, "n": 0}

        for r in filas:
            e = (r.get("e") or "").strip()
            v = int(r.get("v") or 0)
            n = int(r.get("n") or 0)
            e_norm = e.replace("Ó", "O").replace("Í", "I")
            if e_norm.startswith("FACTURADO"):
                mes = e_norm.replace("FACTURADO", "").strip() or "(SIN MES)"
                d = facturado_mes.setdefault(mes, {"valor": 0, "n": 0})
                d["valor"] += v
                d["n"] += n
            elif e_norm == "POR EJECUTAR":
                proyeccion["POR EJECUTAR"]["valor"] += v
                proyeccion["POR EJECUTAR"]["n"] += n
            elif e_norm in ("EN EJECUCION", "EN EJECUCION "):
                proyeccion["EN EJECUCION"]["valor"] += v
                proyeccion["EN EJECUCION"]["n"] += n
            elif e_norm == "EJECUTADO":
                proyeccion["EJECUTADO"]["valor"] += v
                proyeccion["EJECUTADO"]["n"] += n
            elif e_norm == "CANCELADO":
                cancelado["valor"] += v
                cancelado["n"] += n
            elif e_norm and e_norm != "(SIN MES)":
                otros["valor"] += v
                otros["n"] += n

        meses = []
        for m in _ORDEN_MES:
            if m in facturado_mes:
                d = facturado_mes[m]
                meses.append({"mes": m, "valor": d["valor"], "n": d["n"]})
        # Meses que no estén en el orden estándar (por si acaso)
        for m, d in facturado_mes.items():
            if m not in _ORDEN_MES:
                meses.append({"mes": m, "valor": d["valor"], "n": d["n"]})

        facturado_total = sum(x["valor"] for x in meses)
        proy_total = sum(p["valor"] for p in proyeccion.values())
        total_general = facturado_total + proy_total + cancelado["valor"] + otros["valor"]

        return {
            "facturado_por_mes": meses,
            "facturado_total": facturado_total,
            "proyeccion": {
                "por_ejecutar": proyeccion["POR EJECUTAR"],
                "en_ejecucion": proyeccion["EN EJECUCION"],
                "ejecutado": proyeccion["EJECUTADO"],
                "total": proy_total,
            },
            "detalle": {
                "por_ejecutar": detalle["POR EJECUTAR"],
                "en_ejecucion": detalle["EN EJECUCION"],
                "ejecutado": detalle["EJECUTADO"],
            },
            "cancelado": cancelado,
            "otros": otros,
            "total_general": total_general,
        }
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.get("/api/facturacion/real")
def facturacion_real():
    """Bloque 1 de la Proyección: facturado REAL de Vulcano (hoja Facturación),
    por mes y clasificado por origen (Ofertas 2026 / 2025 / Contratos y otros).
    Fuente: tabla `vulcano_facturas` (excluye las marcadas como excluida)."""
    _ORDEN_MES = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO",
                  "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"]
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute(
                "SELECT UPPER(TRIM(COALESCE(mes,''))) m, "
                "UPPER(TRIM(COALESCE(clase,'CONTRATO'))) c, "
                "COUNT(*) n, COALESCE(SUM(subtotal),0) v "
                "FROM vulcano_facturas WHERE excluida = false GROUP BY 1,2")
            filas = fetchall(cur)

        # mes -> {of2026, of2025, contrato, total, n}
        por_mes = {}
        tot = {"of2026": 0, "of2025": 0, "contrato": 0, "total": 0, "n": 0}
        for r in filas:
            m = (r.get("m") or "").strip() or "(SIN MES)"
            c = (r.get("c") or "CONTRATO").strip()
            v = int(r.get("v") or 0)
            n = int(r.get("n") or 0)
            key = "of2026" if c == "2026" else ("of2025" if c == "2025" else "contrato")
            d = por_mes.setdefault(m, {"of2026": 0, "of2025": 0, "contrato": 0, "total": 0, "n": 0})
            d[key] += v
            d["total"] += v
            d["n"] += n
            tot[key] += v
            tot["total"] += v
            tot["n"] += n

        meses = []
        for m in _ORDEN_MES:
            if m in por_mes:
                d = por_mes[m]
                meses.append({"mes": m, **d})
        for m, d in por_mes.items():
            if m not in _ORDEN_MES:
                meses.append({"mes": m, **d})

        return {"por_mes": meses, "totales": tot}
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


# Quiénes ven el informe Meta (Natalia, 2026-11-03: "Willy, Boris y yo").
# Mismo listado en index.html (META_FACT_PERSONAS).
_META_FACT_PERSONAS = ["NATALIA VARGAS", "BORIS BORREGO", "WILLINGTON ORTIZ"]


def _puede_ver_meta(user) -> bool:
    # Los administradores también lo ven (Natalia entra con el usuario "Administrador").
    if (user or {}).get("rol") == "admin":
        return True
    nombre = (user or {}).get("nombre", "")
    return any(_misma_persona(nombre, p) for p in _META_FACT_PERSONAS)


@app.get("/api/facturacion/meta")
def facturacion_meta(request: Request, anio: Optional[int] = Query(None)):
    """Informe META del año (pestaña Facturación › Meta): presupuesto vs facturado
    real por mes. Facturado = vulcano_facturas NO excluidas del año. Meses
    'cerrados' = los anteriores al mes en curso (para el año actual); el
    cumplimiento acumulado compara solo meses cerrados, como el dashboard de Natalia."""
    if not _puede_ver_meta(getattr(request.state, "user", None)):
        raise HTTPException(403, "Este informe solo lo ven Natalia, Boris y Willington.")
    hoy = datetime.now()
    anio_val = anio or hoy.year
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT mes, monto FROM presupuesto WHERE anio=%s", (anio_val,))
            presu = {str(r["mes"]).upper(): int(r["monto"] or 0) for r in fetchall(cur)}
            cur.execute(
                "SELECT UPPER(TRIM(COALESCE(mes,''))) m, COUNT(*) n, COALESCE(SUM(subtotal),0) v, "
                "MAX(fecha) ult, MAX(factura) ultf FROM vulcano_facturas "
                "WHERE excluida = false AND COALESCE(anio, %s) = %s GROUP BY 1",
                (str(anio_val), str(anio_val)))
            fact = {r["m"]: r for r in fetchall(cur)}
        if anio_val < hoy.year:
            cerrados = 12
        elif anio_val > hoy.year:
            cerrados = 0
        else:
            cerrados = hoy.month - 1
        meses, ult = [], None
        for i, m in enumerate(_MES_ORDER):
            f = fact.get(m) or {}
            v = int(f.get("v") or 0)
            if f.get("ult") and (ult is None or f["ult"] > ult):
                ult = f["ult"]
            meses.append({"mes": m, "presupuesto": presu.get(m, 0), "facturado": v,
                          "n": int(f.get("n") or 0),
                          "estado": "cerrado" if i < cerrados else ("en_curso" if i == cerrados else "futuro")})
        p_total = sum(x["presupuesto"] for x in meses)
        f_total = sum(x["facturado"] for x in meses)
        p_acum = sum(x["presupuesto"] for x in meses[:cerrados])
        f_acum = sum(x["facturado"] for x in meses[:cerrados])
        restantes = max(12 - cerrados, 0)
        falta = max(p_total - f_total, 0)
        return {
            "anio": anio_val, "meses": meses, "meses_cerrados": cerrados,
            "presupuesto_total": p_total, "facturado_total": f_total,
            "presupuesto_acum": p_acum, "facturado_acum": f_acum,
            "cumplimiento_acum": (f_acum / p_acum) if p_acum else None,
            "falta_anual": falta, "meses_restantes": restantes,
            "necesita_mes": (falta / restantes) if restantes else 0,
            "ultima_factura": str(ult) if ult else None,
        }
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


# Facturación histórica por mes (ENE..DIC), años cerrados. Fuente: dashboard de
# facturación de Natalia (dashboard_facturacion_1.html, 2026-11-03). El año en
# curso NO va aquí: sale en vivo de vulcano_facturas.
_HIST_FACTURACION = {
    2019: [1186958044, 1085131666, 1504797000, 1291648755, 1612250308, 2213348539, 1806461528, 1135681649, 1737623832, 1577753759, 844218945, 1659564561],
    2020: [1172338768, 1379063757, 1233932774, 1069826690, 878439822, 239177000, 671089376, 691050110, 819242140, 1207467648, 587000000, 709054755],
    2021: [841388869, 850944700, 794828247, 669903414, 1070375000, 951272285, 1151347000, 1045078180, 1120060929, 1355009599, 1280809001, 1437044537],
    2022: [1137985615, 1155697829, 1372279787, 1297855324, 1223878807, 1263434253, 1378344293, 1039977250, 1606571801, 1607961521, 2517381097, 1541570166],
    2023: [2149095131, 1807367559, 1712962591, 2081381050, 1682625031, 1332615796, 1417422065, 850386082, 995651198, 672318791, 791171566, 1583439531],
    2024: [1010807626, 1152057608, 1247479498, 1299953001, 1949429231, 2175601585, 1235461100, 1951838958, 1421009082, 929649342, 1092747500, 1890450098],
    2025: [794765980, 2000963180, 943031818, 1190930000, 2011603333, 2467495327, 1633809786, 1671869077, 1569645776, 1517884327, 1027652507, 1101582044],
}


@app.get("/api/facturacion/historico")
def facturacion_historico(request: Request):
    """Histórico anual (2019→hoy) para la sub-pestaña Histórico de Facturación:
    años cerrados desde _HIST_FACTURACION + año en curso en vivo (vulcano_facturas)."""
    if not _puede_ver_meta(getattr(request.state, "user", None)):
        raise HTTPException(403, "Este informe solo lo ven Natalia, Boris, Willington y los administradores.")
    hoy = datetime.now()
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute(
                "SELECT UPPER(TRIM(COALESCE(mes,''))) m, COALESCE(SUM(subtotal),0) v FROM vulcano_facturas "
                "WHERE excluida = false AND COALESCE(anio, %s) = %s GROUP BY 1",
                (str(hoy.year), str(hoy.year)))
            vivo = {r["m"]: int(r["v"] or 0) for r in fetchall(cur)}
            cur.execute("SELECT COALESCE(SUM(monto),0) t FROM presupuesto WHERE anio=%s", (hoy.year,))
            presu = int(fetchone(cur)["t"] or 0)
        anios = [{"anio": a, "meses": m, "total": sum(m), "en_curso": False}
                 for a, m in sorted(_HIST_FACTURACION.items()) if a < hoy.year]
        m_act = [vivo.get(m, 0) for m in _MES_ORDER]
        anios.append({"anio": hoy.year, "meses": m_act, "total": sum(m_act), "en_curso": True})
        return {"anios": anios, "meses_cerrados": hoy.month - 1, "presupuesto_actual": presu}
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.get("/api/facturacion/real/mes/{mes}")
def facturacion_real_mes(mes: str, clase: Optional[str] = Query(None)):
    """Detalle: facturas (no excluidas) de un mes, para desplegar al hacer clic en
    la tarjeta del mes en la Proyección. `clase` opcional: of2026 / of2025 /
    contrato / total (filtra por el mismo criterio que el chip activo)."""
    mes_u = (mes or "").strip().upper()
    where = ["excluida = false", "UPPER(TRIM(COALESCE(mes,''))) = %s"]
    params = [mes_u]
    cl = (clase or "total").strip().lower()
    if cl == "of2026":
        where.append("UPPER(TRIM(COALESCE(clase,''))) = '2026'")
    elif cl == "of2025":
        where.append("UPPER(TRIM(COALESCE(clase,''))) = '2025'")
    elif cl == "contrato":
        where.append("UPPER(TRIM(COALESCE(clase,''))) NOT IN ('2026','2025')")
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute(
                "SELECT factura, fecha, cliente, oferta_ref, COALESCE(subtotal,0) subtotal "
                "FROM vulcano_facturas WHERE " + " AND ".join(where) +
                " ORDER BY fecha, factura", params)
            rows = fetchall(cur)
        out = []
        for r in rows:
            f = r.get("fecha")
            out.append({
                "factura": r.get("factura"),
                "fecha": f.isoformat() if hasattr(f, "isoformat") else (f or ""),
                "cliente": r.get("cliente"),
                "oferta_ref": r.get("oferta_ref"),
                "subtotal": int(r.get("subtotal") or 0),
            })
        return {"mes": mes_u, "facturas": out,
                "total": sum(x["subtotal"] for x in out), "n": len(out)}
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.post("/api/facturacion/importar")
async def facturacion_importar(request: Request, archivo: UploadFile = File(...),
                               aplicar: str = Query("no")):
    """Importador del módulo Facturación. (1) Reemplaza `vulcano_facturas` con la hoja
    'Facturación' (facturado real por mes). (2) Fija el facturado REAL por oferta desde
    la hoja 'Ofertas Aprobadas' (suma de movimientos FACTURADO) — reparto LIMPIO, sin
    los líos de las referencias pegadas de Vulcano. aplicar='no' solo previsualiza.
    Solo admin."""
    u = getattr(request.state, "user", None) or {}
    if u.get("rol") != "admin":
        raise HTTPException(403, "Solo el administrador puede importar facturación.")
    if not OPENPYXL_OK:
        raise HTTPException(500, "openpyxl no está instalado en el servidor")
    contenido = await archivo.read()
    facs = _parse_facturacion(contenido)
    filas = _parse_aprobadas(contenido)
    if not facs and not filas:
        raise HTTPException(400, "El Excel no trae las hojas 'Facturación' u 'Ofertas Aprobadas'.")
    # Facturado por oferta = suma de los movimientos FACTURADO de 'Ofertas Aprobadas'.
    fact_of = {}
    nf_of = {}
    for f in filas:
        est = (f.get("estado_proyecto") or "").upper().replace("Ó", "O")
        num = f.get("oferta_num")
        if est.startswith("FACTURADO") and num and re.match(r"^2[56]\d{4}$", num):
            fact_of[num] = fact_of.get(num, 0) + int(f.get("valor") or 0)
            nf = f.get("no_factura")
            if nf and str(nf).strip() not in ("#REF!", ""):
                nf_of.setdefault(num, set()).add(str(nf).strip())
    resumen = {"facturas": len(facs),
               "total_facturado": int(sum(int(x["subtotal"]) for x in facs)),
               "ofertas_con_facturado": len(fact_of)}
    aplicado = False
    if str(aplicar).strip().lower() in ("si", "sí", "true", "1", "yes"):
        with get_conn() as conn:
            cur = conn.cursor()
            if facs:
                cur.execute("SELECT factura FROM vulcano_facturas WHERE excluida = true")
                manual_exc = {str(r[0]).strip() for r in cur.fetchall() if r[0]}
                cur.execute("DELETE FROM vulcano_facturas")
                for f in facs:
                    ex = (f["factura"] in _VULCANO_EXCLUIDAS_DEFAULT) or (f["factura"] in manual_exc)
                    cur.execute("""
                        INSERT INTO vulcano_facturas
                            (factura, fecha, mes, anio, estado, nit, cliente,
                             subtotal, total, valor_pagado, saldo, excluida, oferta_ref)
                        VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                    """, (f["factura"], f["fecha"], f["mes"], f["anio"], f["estado"],
                          f["nit"], f["cliente"], f["subtotal"], f["total"],
                          f["valor_pagado"], f["saldo"], ex, f.get("oferta_ref")))
            for num, val in fact_of.items():
                nf = ", ".join(sorted(nf_of.get(num, set()))) or None
                cur.execute("""
                    UPDATE ofertas SET valor_facturado = %s,
                        no_factura = COALESCE(%s, no_factura),
                        seguimiento = CASE
                            WHEN UPPER(COALESCE(respuesta,'')) = 'ACEPTADA' AND valor > 0
                                 AND %s >= valor - 1000
                                 AND UPPER(TRIM(COALESCE(seguimiento,''))) <> 'CANCELADO'
                            THEN 'Facturada' ELSE seguimiento END
                    WHERE num = %s
                """, (val, nf, val, num))
            conn.commit()
        aplicado = True
    return {"ok": True, "aplicado": aplicado, **resumen}


class ContratoPendCreate(BaseModel):
    cliente: str
    descripcion: Optional[str] = ""
    valor: Optional[int] = 0
    mes: Optional[str] = ""
    estado: Optional[str] = "CONFIRMADO"
    oferta_ref: Optional[str] = ""


class ContratoPendUpdate(BaseModel):
    cliente: Optional[str] = None
    descripcion: Optional[str] = None
    valor: Optional[int] = None
    mes: Optional[str] = None
    estado: Optional[str] = None
    oferta_ref: Optional[str] = None


def _cp_valor(v):
    """Convierte '35.500.000', '$35,500,000' o 35500000 a entero de pesos."""
    if v is None:
        return 0
    if isinstance(v, (int, float)):
        return int(v)
    s = re.sub(r"[^\d]", "", str(v))
    return int(s) if s else 0


@app.get("/api/contratos_pendientes")
def contratos_pendientes_list():
    """Bloque 3: líneas manuales de contratos pendientes por facturar."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute(
                "SELECT id, cliente, descripcion, valor, mes, estado, oferta_ref, "
                "creado_por, created_at FROM contratos_pendientes ORDER BY id DESC")
            filas = fetchall(cur)
        pendiente = sum(int(r.get("valor") or 0) for r in filas
                        if (r.get("estado") or "").upper() != "FACTURADO")
        total = sum(int(r.get("valor") or 0) for r in filas)
        return {"items": filas, "pendiente_total": pendiente, "total": total, "n": len(filas)}
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.post("/api/contratos_pendientes")
def contratos_pendientes_create(body: ContratoPendCreate, request: Request):
    try:
        cliente = _canon_cliente(body.cliente)
        if not cliente:
            raise HTTPException(400, "El cliente es obligatorio")
        estado = (body.estado or "CONFIRMADO").strip().upper()
        mes = (body.mes or "").strip().upper()
        creado_por = request.state.user.get("nombre", "") if hasattr(request.state, "user") else ""
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute(
                "INSERT INTO contratos_pendientes "
                "(cliente, descripcion, valor, mes, estado, oferta_ref, creado_por) "
                "VALUES (%s,%s,%s,%s,%s,%s,%s) RETURNING id",
                (cliente, (body.descripcion or "").strip(), _cp_valor(body.valor),
                 mes, estado, (body.oferta_ref or "").strip(), creado_por))
            new_id = fetchone(cur)["id"]
        return {"ok": True, "id": new_id}
    except HTTPException:
        raise
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.patch("/api/contratos_pendientes/{cid}")
def contratos_pendientes_update(cid: int, body: ContratoPendUpdate, request: Request):
    try:
        fields = {}
        if body.cliente is not None:
            fields["cliente"] = _canon_cliente(body.cliente)
        if body.descripcion is not None:
            fields["descripcion"] = body.descripcion.strip()
        if body.valor is not None:
            fields["valor"] = _cp_valor(body.valor)
        if body.mes is not None:
            fields["mes"] = body.mes.strip().upper()
        if body.estado is not None:
            fields["estado"] = body.estado.strip().upper()
        if body.oferta_ref is not None:
            fields["oferta_ref"] = body.oferta_ref.strip()
        if not fields:
            return {"ok": True, "sin_cambios": True}
        sets = ", ".join(f"{k} = %s" for k in fields)
        vals = list(fields.values()) + [cid]
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute(
                f"UPDATE contratos_pendientes SET {sets}, updated_at = now() WHERE id = %s",
                vals)
            if cur.rowcount == 0:
                raise HTTPException(404, "Línea no encontrada")
        return {"ok": True}
    except HTTPException:
        raise
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.delete("/api/contratos_pendientes/{cid}")
def contratos_pendientes_delete(cid: int, request: Request):
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("DELETE FROM contratos_pendientes WHERE id = %s", (cid,))
            if cur.rowcount == 0:
                raise HTTPException(404, "Línea no encontrada")
        return {"ok": True}
    except HTTPException:
        raise
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.get("/api/ofertas/{oferta_id}/correo-inicio.eml")
def correo_inicio_eml(oferta_id: int, request: Request, fecha: str = Query(""), excluir: str = Query("")):
    """Correo de INICIO DE SERVICIO como archivo .eml "sin enviar" (X-Unsent: 1):
    al abrirlo, Outlook de escritorio lo muestra como un correo NUEVO ya armado
    (para, copia, asunto, diseño y la OFERTA EN PDF ADJUNTA) y la persona solo da
    Enviar. Sustituye al envío automático por SMTP, que Sistemas no habilita."""
    from email.mime.multipart import MIMEMultipart
    from email.mime.text import MIMEText
    from email.mime.application import MIMEApplication
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT * FROM ofertas WHERE id = %s", (oferta_id,))
            row = fetchone(cur)
        if not row:
            raise HTTPException(404, "Oferta no encontrada")
        pdf = row.get("pdf_data")
        if isinstance(pdf, str):
            try:
                pdf = json.loads(pdf)
            except Exception:
                pdf = {}
        excl = [int(x) for x in re.findall(r"\d+", excluir or "")][:50]
        row = dict(row, _fecha_cargue=(fecha or "")[:40], _excluir=excl)
        asunto, html_body = _armar_notificacion_osi(row, pdf or {})
        # La oferta en PDF va adjunta (como lo hace Natalia). Mismo PDF que el
        # botón de descarga de Control; si no se puede generar, el correo sale igual.
        pdf_bytes, pdf_nombre = None, None
        try:
            r_pdf = download_oferta_pdf(oferta_id)
            pdf_bytes = r_pdf.body
            cd = r_pdf.headers.get("content-disposition", "")
            m = re.search(r'filename="([^"]+)"', cd)
            pdf_nombre = m.group(1) if m else f"Oferta_{_fmt_ref(row.get('num') or oferta_id)}.pdf"
        except Exception as e_pdf:
            print(f"[CORREO-INICIO] Oferta {oferta_id}: sin PDF adjunto ({e_pdf})")
        msg = MIMEMultipart("mixed")
        msg["Subject"] = asunto
        msg["To"] = ", ".join(NOTIF_TO)
        # Natalia va en copia cuando el correo lo prepara otro compañero
        # (pedido de Natalia 2026-11-17). Ella entra como 'admin' o con su nombre.
        cc = list(NOTIF_CC)
        _u = getattr(request.state, "user", None) or {}
        es_natalia = (_u.get("username") == "admin"
                      or _misma_persona(_u.get("nombre", ""), "NATALIA VARGAS"))
        # Su correo sale de COMERCIAL_INFO (el mismo de la firma de las ofertas).
        cc_natalia = COMERCIAL_INFO.get("Natalia Vargas", ("", ""))[1]
        if not es_natalia and cc_natalia and cc_natalia not in cc:
            cc.append(cc_natalia)
        msg["Cc"] = ", ".join(cc)
        msg["X-Unsent"] = "1"
        cuerpo = MIMEMultipart("alternative")
        cuerpo.attach(MIMEText(html_body, "html", "utf-8"))
        msg.attach(cuerpo)
        if pdf_bytes:
            adj = MIMEApplication(pdf_bytes, _subtype="pdf")
            adj.add_header("Content-Disposition", "attachment", filename=pdf_nombre)
            msg.attach(adj)
        nombre = f"Inicio_servicio_{_fmt_ref(row.get('num') or oferta_id)}.eml"
        return FastResponse(content=msg.as_bytes(), media_type="message/rfc822",
                            headers={"Content-Disposition": f'attachment; filename="{nombre}"'})
    except HTTPException:
        raise
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


def _pdf_de(row):
    pdf = row.get("pdf_data") if row else None
    if isinstance(pdf, str):
        try:
            pdf = json.loads(pdf)
        except Exception:
            pdf = {}
    return pdf if isinstance(pdf, dict) else {}


@app.get("/api/ofertas/{oferta_id}/conceptos")
def conceptos_oferta(oferta_id: int):
    """Renglones de precio de la oferta (para marcar qué aprobó el cliente)."""
    with get_conn() as conn:
        cur = conn.cursor()
        cur.execute("SELECT * FROM ofertas WHERE id = %s", (oferta_id,))
        row = fetchone(cur)
    if not row:
        raise HTTPException(404, "Oferta no encontrada")
    return {"moneda": (row.get("moneda") or "COP"), "valor": int(row.get("valor") or 0),
            "conceptos": _conceptos_oferta(row, _pdf_de(row))}


class CorreoEstadoBody(BaseModel):
    estado: str


@app.post("/api/ofertas/{oferta_id}/correo-inicio/estado")
def correo_inicio_estado(oferta_id: int, body: CorreoEstadoBody, request: Request):
    """'preparado' al armar el correo (no baja un 'enviado') y 'enviado' cuando la
    persona confirma que lo mandó desde Outlook. Guarda quién y cuándo."""
    est = (body.estado or "").strip().lower()
    if est not in ("preparado", "enviado"):
        raise HTTPException(400, "Estado no válido")
    usuario = ""
    try:
        usuario = (getattr(request.state, "user", None) or {}).get("nombre", "") or ""
    except Exception:
        pass
    with get_conn() as conn:
        cur = conn.cursor()
        cur.execute(
            """UPDATE ofertas SET correo_inicio_estado = %s, correo_inicio_por = %s, correo_inicio_fecha = now()
               WHERE id = %s AND (%s = 'enviado' OR COALESCE(correo_inicio_estado, '') <> 'enviado')
               RETURNING id, correo_inicio_estado, correo_inicio_por, correo_inicio_fecha""",
            (est, usuario or None, oferta_id, est))
        fila = fetchone(cur)
        if not fila:
            cur.execute("SELECT id, correo_inicio_estado, correo_inicio_por, correo_inicio_fecha FROM ofertas WHERE id = %s", (oferta_id,))
            fila = fetchone(cur)
            if not fila:
                raise HTTPException(404, "Oferta no encontrada")
        return fila


@app.get("/api/ofertas/{oferta_id}")
def get_oferta(oferta_id: int):
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT * FROM ofertas WHERE id = %s", (oferta_id,))
            row = fetchone(cur)
            if row is None:
                raise HTTPException(404, "Oferta no encontrada")
            return row
    except HTTPException:
        raise
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.post("/api/ofertas", status_code=201)
def create_oferta(oferta: OfertaCreate):
    """Crea una oferta asignando el consecutivo de forma segura ante varios
    usuarios simultáneos: si el número choca con uno ya existente, el servidor
    calcula el siguiente número disponible y reintenta, para que nunca se pierda
    la oferta ni se repita el consecutivo."""
    pdf_json = json.dumps(oferta.pdf_data) if oferta.pdf_data else None
    # Normaliza el nombre del cliente (quita espacios dobles/extremos y lo pasa a
    # MAYÚSCULA) para que coincida con el catálogo oficial y no se creen duplicados
    # por tipeo ni por mayúsculas/minúsculas distintas.
    if oferta.cliente:
        oferta.cliente = _canon_cliente(oferta.cliente)
    # El nombre del comercial (quien realiza/formaliza) siempre en MAYÚSCULA.
    if oferta.realizada:
        oferta.realizada = re.sub(r"\s+", " ", oferta.realizada.strip()).upper()
    if oferta.formalizada:
        oferta.formalizada = re.sub(r"\s+", " ", oferta.formalizada.strip()).upper()
    MAX_INTENTOS = 10
    for intento in range(MAX_INTENTOS):
        try:
            with get_conn() as conn:
                cur = conn.cursor()
                # Primer intento: respeta el número que envió el cliente (si vino).
                # Si no vino, o si un intento anterior chocó, recalcula el siguiente
                # consecutivo disponible en este preciso momento.
                if not oferta.num or intento > 0:
                    cur.execute("SELECT COALESCE(MAX(CAST(num AS INTEGER)), 260000) + 1 AS next FROM ofertas WHERE NOT COALESCE(es_prueba, false)")
                    oferta.num = str(fetchone(cur)["next"])
                # BLOQUEO ANTI-DESFASE: sella el número REAL dentro del contenido de
                # la oferta (ref + HTML) ANTES de guardar. Así el PDF/HTML impreso
                # muestra SIEMPRE el mismo número que queda en Control, desde la
                # PRIMERA descarga, aunque el número se haya corrido por crear dos
                # ofertas casi al tiempo. (Antes solo se corregía al re-descargar.)
                if oferta.pdf_data:
                    _ref_fmt = f"{oferta.num[:2]}-{oferta.num[2:]}"
                    oferta.pdf_data["ref"] = _ref_fmt
                    if oferta.pdf_data.get("ia_html"):
                        oferta.pdf_data["ia_html"] = _forzar_ref_en_html(oferta.pdf_data["ia_html"], _ref_fmt)
                        # BLOQUEO DE SUMA: corrige el total si la IA lo sumó mal.
                        _suma_ok, _html_fix = _verificar_suma_oferta(oferta.pdf_data["ia_html"])
                        if _suma_ok is not None:
                            oferta.pdf_data["ia_html"] = _html_fix
                            oferta.valor = _suma_ok
                    pdf_json = json.dumps(oferta.pdf_data)
                cur.execute(
                    """INSERT INTO ofertas
                       (num,mes,fecha,cliente,realizada,formalizada,unidad,tipo,sector,
                        valor,estado,respuesta,facturacion,general,seguimiento,mes_aceptado,
                        fecha_facturacion,valor_facturado,no_factura,valor_aprobado,pdf_data)
                       VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                       RETURNING *""",
                    (oferta.num, oferta.mes, oferta.fecha or None, oferta.cliente,
                     oferta.realizada, oferta.formalizada, oferta.unidad, oferta.tipo,
                     oferta.sector,
                     oferta.valor or 0, oferta.estado or "ENVIADO", oferta.respuesta,
                     oferta.facturacion,
                     oferta.general, oferta.seguimiento, oferta.mes_aceptado,
                     oferta.fecha_facturacion or None, oferta.valor_facturado, oferta.no_factura,
                     oferta.valor_aprobado,
                     pdf_json),
                )
                nueva = fetchone(cur)
                # Mantiene el catálogo sincronizado: si el cliente de esta oferta
                # aún no está registrado, lo agrega (así nunca queda por fuera).
                if oferta.cliente:
                    cur.execute(
                        """INSERT INTO clientes (nombre_corto)
                           SELECT %s
                           WHERE NOT EXISTS (
                               SELECT 1 FROM clientes WHERE lower(nombre_corto) = lower(%s)
                           )""",
                        (oferta.cliente, oferta.cliente),
                    )
                # Cruza y actualiza los nombres con la facturación (por NIT). Así,
                # cada vez que se hace una oferta, los nombres quedan al día.
                _sync_clientes_facturacion(cur)
                # Re-lee por si el cruce renombró el cliente de esta oferta.
                cur.execute("SELECT * FROM ofertas WHERE id = %s", (nueva["id"],))
                fresca = fetchone(cur)
                if (oferta.respuesta or "").upper() == "ACEPTADA":
                    _al_aceptar_oferta(nueva["id"])
                return fresca or nueva
        except pgdb.DatabaseError as e:
            msg = str(e).lower()
            if "unique" in msg or "duplicate" in msg:
                # Choque de consecutivo (otro usuario tomó ese número casi al
                # mismo tiempo): reintenta con el siguiente número disponible.
                oferta.num = None
                continue
            traceback.print_exc()
            raise HTTPException(500, str(e))
        except Exception as e:
            traceback.print_exc()
            raise HTTPException(500, str(e))
    raise HTTPException(409, "No se pudo asignar un consecutivo único; intenta guardar de nuevo")


class EstrellaBody(BaseModel):
    estrella: bool


@app.post("/api/ofertas/{oferta_id}/estrella")
def marcar_estrella(oferta_id: int, body: EstrellaBody, request: Request):
    """Marca/desmarca la estrellita de seguimiento. Es una marca del equipo (la
    ve todo el mundo); no cambia la oferta ni su versión, solo quién y cuándo."""
    usuario = ""
    try:
        usuario = request.state.user.get("nombre", "") if hasattr(request.state, "user") else ""
    except Exception:
        pass
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute(
                """UPDATE ofertas SET estrella = %s,
                     estrella_por = CASE WHEN %s THEN %s ELSE NULL END,
                     estrella_fecha = CASE WHEN %s THEN now() ELSE NULL END
                   WHERE id = %s
                   RETURNING id, estrella, estrella_por, estrella_fecha""",
                (body.estrella, body.estrella, usuario or None, body.estrella, oferta_id),
            )
            fila = fetchone(cur)
            if not fila:
                raise HTTPException(404, "Oferta no encontrada")
            return fila
    except HTTPException:
        raise
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.patch("/api/ofertas/{oferta_id}")
def update_oferta(oferta_id: int, oferta: OfertaUpdate, request: Request):
    try:
        fields = {k: v for k, v in oferta.dict().items() if v is not None}
        if not fields:
            raise HTTPException(400, "No hay campos para actualizar")

        # Nombres SIEMPRE en MAYÚSCULA también al editar (cliente + comercial),
        # para que una edición no vuelva a dejarlos en minúscula/mixta.
        for _campo in ("cliente", "realizada", "formalizada"):
            if fields.get(_campo):
                fields[_campo] = re.sub(r"\s+", " ", str(fields[_campo]).strip()).upper()
        # El cliente además se lleva a su nombre oficial largo (estándar Comercial).
        if fields.get("cliente"):
            fields["cliente"] = _canon_cliente(fields["cliente"])

        # Fields tracked for history
        TRACKED = {"respuesta", "estado", "valor", "facturacion", "mes_aceptado",
                   "seguimiento", "no_factura", "valor_facturado", "valor_aprobado"}

        with get_conn() as conn:
            cur = conn.cursor()
            # Fetch current state before update — all tracked fields
            cur.execute("SELECT estado, respuesta, valor, facturacion, mes_aceptado, "
                        "seguimiento, no_factura, valor_facturado, valor_aprobado, num, realizada FROM ofertas WHERE id = %s",
                        (oferta_id,))
            prev = fetchone(cur)
            if prev is None:
                raise HTTPException(404, "Oferta no encontrada")

        # SEGURIDAD (Natalia 2026-09-11): SOLO el administrador o el dueño de la
        # oferta (quien la creó = 'realizada') puede editar los campos núcleo
        # (cliente, valores, respuesta, mes aceptado). Así nadie sabotea ofertas
        # ajenas. El seguimiento/facturación de otros roles NO se toca porque no
        # incluyen estos campos.
        _PROTEGIDOS = {"cliente", "valor", "valor_aprobado", "respuesta", "mes_aceptado"}
        if any(k in fields for k in _PROTEGIDOS):
            _u = getattr(request.state, "user", None) or {}
            if _u.get("rol") != "admin":
                if not _misma_persona(_u.get("nombre"), prev.get("realizada")):
                    raise HTTPException(403, "Solo el administrador o quien creó la oferta puede editarla.")

        if "pdf_data" in fields and isinstance(fields["pdf_data"], dict):
            fields["pdf_data"] = json.dumps(fields["pdf_data"])
        set_clause = ", ".join(f"{k} = %s" for k in fields)
        values = list(fields.values()) + [oferta_id]

        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute(f"UPDATE ofertas SET {set_clause} WHERE id = %s RETURNING *", values)
            row = fetchone(cur)
            if row is None:
                raise HTTPException(404, "Oferta no encontrada")

        # Feature 4: Insert historial for tracked fields that changed
        usuario = ""
        try:
            usuario = request.state.user.get("nombre", "") if hasattr(request.state, "user") else ""
        except Exception:
            pass
        oferta_num = prev.get("num", "")
        hist_entries = []
        for campo in TRACKED:
            if campo in fields:
                ant = str(prev.get(campo) or "")
                nuevo = str(fields[campo] or "")
                if ant != nuevo:
                    hist_entries.append((oferta_id, oferta_num, campo, ant, nuevo, usuario))
        if hist_entries:
            try:
                with get_conn() as conn_h:
                    cur_h = conn_h.cursor()
                    for entry in hist_entries:
                        cur_h.execute(
                            """INSERT INTO oferta_historial
                               (oferta_id, oferta_num, campo, valor_ant, valor_nuevo, usuario)
                               VALUES (%s, %s, %s, %s, %s, %s)""",
                            entry
                        )
            except Exception as he:
                print(f"[HISTORIAL] Error guardando historial: {he}")

        # ── Trigger notification when respuesta changes to ACEPTADA ──────────
        nueva_respuesta = (fields.get("respuesta") or "").upper()
        prev_respuesta  = (prev.get("respuesta") or "").upper()
        if nueva_respuesta == "ACEPTADA" and prev_respuesta != "ACEPTADA":
            _al_aceptar_oferta(oferta_id)

        # ── Cleanup when respuesta stops being ACEPTADA ──────────────────────
        # Si la oferta deja de estar aceptada, retira su notificación pendiente
        # y su OSI automática (solo si el líder aún no la ha trabajado).
        # OJO: solo si el cambio TRAE la respuesta. Un guardado parcial (p. ej. solo el
        # valor aprobado) no trae "respuesta" y antes se tomaba como des-aceptar: el Panel
        # cancelaba la oferta (caso 26-1522 / 26-1633 TRANSBORDER, 2026-12-15).
        elif "respuesta" in fields and prev_respuesta == "ACEPTADA" and nueva_respuesta != "ACEPTADA":
            try:
                with get_conn() as conn3:
                    cur3 = conn3.cursor()
                    cur3.execute("DELETE FROM notificaciones WHERE oferta_id=%s", (oferta_id,))
                    n_notif = cur3.rowcount
                    # Solo borra la OSI si sigue siendo la placeholder automática
                    # (sin conductor, sin placa, sin fecha de despacho)
                    cur3.execute("""
                        DELETE FROM osi
                        WHERE oferta_id=%s
                          AND COALESCE(conductor,'')=''
                          AND COALESCE(placa,'')=''
                          AND fecha_despacho IS NULL
                          AND panel_servicio_id IS NULL
                    """, (oferta_id,))
                    n_osi = cur3.rowcount
                    # El Panel de Operación la saca de "Salidas" (si no ha iniciado).
                    _panel_encolar(cur3, oferta_id, "anulada")
                    print(f"[OSI] Limpieza por des-aceptar oferta {oferta_id}: "
                          f"{n_notif} notif, {n_osi} OSI borradas")
            except Exception as clean_exc:
                print(f"[OSI] Error limpiando notificación/OSI: {clean_exc}")

        return row
    except HTTPException:
        raise
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


class AnularBody(BaseModel):
    motivo: str


@app.post("/api/ofertas/{oferta_id}/anular")
def anular_oferta(oferta_id: int, body: AnularBody, request: Request):
    """Anula una oferta SIN borrarla (ISO 9001 · trazabilidad). La oferta
    conserva su número: el consecutivo no se libera ni se reutiliza. Queda
    registro del motivo, quién y cuándo, y una entrada en el historial."""
    motivo = (body.motivo or "").strip()
    if not motivo:
        raise HTTPException(400, "Debes indicar el motivo de la anulación")
    usuario = ""
    if hasattr(request.state, "user") and request.state.user:
        usuario = request.state.user.get("nombre", "") or ""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT num, anulada, realizada FROM ofertas WHERE id = %s", (oferta_id,))
            prev = fetchone(cur)
            if prev is None:
                raise HTTPException(404, "Oferta no encontrada")
            if prev.get("anulada"):
                raise HTTPException(409, "La oferta ya está anulada")
            # SEGURIDAD: SOLO el administrador puede anular (Natalia, 2026-10-30).
            _u = getattr(request.state, "user", None) or {}
            if _u.get("rol") != "admin":
                raise HTTPException(403, "Solo el administrador puede anular ofertas.")
            cur.execute("""
                UPDATE ofertas
                   SET anulada = true, estado = 'ANULADA',
                       anulada_motivo = %s, anulada_por = %s, anulada_fecha = now()
                 WHERE id = %s
                 RETURNING *
            """, (motivo, usuario, oferta_id))
            row = fetchone(cur)
            # Si ya estaba aceptada, el Panel de Operación la saca de "Salidas".
            if (row.get("respuesta") or "").upper() == "ACEPTADA":
                _panel_encolar(cur, oferta_id, "anulada")
            # Traza en el historial de la oferta
            try:
                cur.execute("""
                    INSERT INTO oferta_historial
                        (oferta_id, oferta_num, campo, valor_ant, valor_nuevo, usuario)
                    VALUES (%s, %s, 'ANULACIÓN', 'VIGENTE', %s, %s)
                """, (oferta_id, prev.get("num", ""), f"ANULADA — {motivo}", usuario))
            except Exception as he:
                print(f"[ANULAR] No se pudo guardar historial: {he}")
        return row
    except HTTPException:
        raise
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.delete("/api/ofertas/{oferta_id}")
def delete_oferta(oferta_id: int, request: Request):
    # Borrado FÍSICO: solo admin, y solo para casos excepcionales. Para el uso
    # normal se debe ANULAR (conserva el número y la trazabilidad ISO).
    rol = ""
    if hasattr(request.state, "user") and request.state.user:
        rol = request.state.user.get("rol", "") or ""
    if rol != "admin":
        raise HTTPException(403, "Solo un administrador puede eliminar. Usa 'Anular' para conservar el número.")
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("DELETE FROM ofertas WHERE id = %s RETURNING id", (oferta_id,))
            row = cur.fetchone()
            if row is None:
                raise HTTPException(404, "Oferta no encontrada")
            return {"deleted": oferta_id}
    except HTTPException:
        raise
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.get("/api/ofertas/{oferta_id}/pdf")
def download_oferta_pdf(oferta_id: int):
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT pdf_data, num, cliente FROM ofertas WHERE id = %s", (oferta_id,))
            row = fetchone(cur)
        if row is None:
            raise HTTPException(404, "Oferta no encontrada")
        stored = row.get("pdf_data")
        if not stored:
            raise HTTPException(404, "Esta oferta no tiene datos de PDF guardados. Regenera el PDF desde Generar Oferta.")
        if isinstance(stored, str):
            payload = json.loads(stored)
        else:
            payload = stored
        # ¿La oferta tiene Packing List adjunto? (para enlazarlo dentro del PDF)
        with get_conn() as conn2:
            cur2 = conn2.cursor()
            cur2.execute("SELECT nombre FROM oferta_packing WHERE oferta_id=%s", (oferta_id,))
            _pk = fetchone(cur2)
        _pk_nombre = _pk.get("nombre") if _pk else None
        # Ofertas del modo IA avanzada guardan el HTML completo ya renderizado.
        if payload.get("ia_html"):
            _html = _limpiar_oferta_html(payload["ia_html"])
            # El PDF descargado desde Control SIEMPRE muestra el número real de
            # la oferta (autocorrige las que quedaron con el número desfasado).
            _html = _forzar_ref_en_html(_html, _fmt_ref(row.get("num") or oferta_id))
            # Autocorrige el pie legal (NIT/domicilio) en ofertas viejas que lo
            # tenían inventado por la IA: se arregla al descargar, sin tocar la BD.
            _html = _normalizar_pie_legal(_html)
            if _pk:
                _html = _inject_packing(_html, oferta_id, _pk_nombre or "")
            pdf_bytes = _html_to_pdf_bytes(_html)
        else:
            payload["equipos"] = [e for e in (payload.get("equipos") or []) if e.get("equipo") or e.get("cant")]
            payload["cargo_items"] = [c for c in (payload.get("cargo_items") or []) if c.get("descripcion") or c.get("dimensiones")]
            if _pk:
                payload["_packing_url"] = f"https://web-production-73608.up.railway.app/api/ofertas/{oferta_id}/packing-list"
            pdf_bytes = generar_pdf_oferta(payload)
        ref_fmt = _fmt_ref(row.get("num") or oferta_id)
        cliente_slug = re.sub(r"[^a-zA-Z0-9]", "_", (row.get("cliente") or "BOOM"))[:20]
        filename = f"Oferta_{ref_fmt}_{cliente_slug}.pdf"
        return Response(
            content=pdf_bytes,
            media_type="application/pdf",
            headers={"Content-Disposition": f'attachment; filename="{filename}"'},
        )
    except HTTPException:
        raise
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


# ── Packing List adjunto por oferta ──────────────────────────────────────────
class PackingBody(BaseModel):
    nombre: str = ""
    mime: str = ""
    b64: str = ""   # contenido en base64 (sin el prefijo data:)


def _oferta_dueno_o_admin(cur, oferta_id: int, request: Request):
    """Solo el admin o el dueño (realizada) de la oferta puede adjuntar/quitar."""
    cur.execute("SELECT realizada FROM ofertas WHERE id=%s", (oferta_id,))
    r = fetchone(cur)
    if r is None:
        raise HTTPException(404, "Oferta no encontrada")
    u = getattr(request.state, "user", None) or {}
    if u.get("rol") == "admin":
        return
    if not _misma_persona(u.get("nombre"), r.get("realizada")):
        raise HTTPException(403, "Solo el administrador o quien creó la oferta puede adjuntar el packing list.")


@app.post("/api/ofertas/{oferta_id}/packing-list")
def subir_packing_list(oferta_id: int, body: PackingBody, request: Request):
    """Adjunta (o reemplaza) el Packing List de una oferta. Solo admin/dueño."""
    b64 = (body.b64 or "").strip()
    # Por si llega como data URI, nos quedamos con la parte base64.
    if "," in b64 and b64.lower().startswith("data:"):
        b64 = b64.split(",", 1)[1]
    if not b64:
        raise HTTPException(400, "Archivo vacío")
    # Tope ~12 MB de archivo real (base64 ≈ 4/3 del tamaño).
    if len(b64) > 16_000_000:
        raise HTTPException(413, "El archivo es muy grande (máx. ~12 MB).")
    with get_conn() as conn:
        cur = conn.cursor()
        _oferta_dueno_o_admin(cur, oferta_id, request)
        u = getattr(request.state, "user", None) or {}
        quien = (u.get("nombre") or "").strip()
        cur.execute("""
            INSERT INTO oferta_packing (oferta_id, nombre, mime, contenido, updated_by, updated_at)
            VALUES (%s,%s,%s,%s,%s, now())
            ON CONFLICT (oferta_id) DO UPDATE SET
              nombre=EXCLUDED.nombre, mime=EXCLUDED.mime, contenido=EXCLUDED.contenido,
              updated_by=EXCLUDED.updated_by, updated_at=now()
        """, (oferta_id, (body.nombre or "packing_list.xlsx").strip(),
              (body.mime or "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
              b64, quien))
        conn.commit()
    return {"ok": True, "oferta_id": oferta_id}


@app.get("/api/ofertas/{oferta_id}/packing-list")
def descargar_packing_list(oferta_id: int):
    """Descarga PÚBLICA del packing list adjunto (el cliente lo abre desde el PDF)."""
    with get_conn() as conn:
        cur = conn.cursor()
        cur.execute("SELECT nombre, mime, contenido FROM oferta_packing WHERE oferta_id=%s", (oferta_id,))
        r = fetchone(cur)
    if r is None or not r.get("contenido"):
        raise HTTPException(404, "Esta oferta no tiene packing list adjunto")
    try:
        data = base64.b64decode(r["contenido"])
    except Exception:
        raise HTTPException(500, "El adjunto está dañado")
    nombre = (r.get("nombre") or "packing_list.xlsx").replace('"', "")
    mime = r.get("mime") or "application/octet-stream"
    return Response(content=data, media_type=mime,
                    headers={"Content-Disposition": f'attachment; filename="{nombre}"'})


@app.get("/api/ofertas/by-num/{num}/packing-list")
def descargar_packing_list_por_num(num: str):
    """Descarga PÚBLICA por N° de oferta (para el enlace incrustado al generar el
    HTML, cuando aún no se conoce el id). Toma el packing más reciente de ese número."""
    num_norm = re.sub(r"\D", "", num or "")
    if not num_norm:
        raise HTTPException(404, "N° de oferta inválido")
    with get_conn() as conn:
        cur = conn.cursor()
        cur.execute("""
            SELECT p.nombre, p.mime, p.contenido
            FROM oferta_packing p JOIN ofertas o ON o.id = p.oferta_id
            WHERE regexp_replace(COALESCE(o.num,''), '\\D', '', 'g') = %s
            ORDER BY p.updated_at DESC LIMIT 1
        """, (num_norm,))
        r = fetchone(cur)
    if r is None or not r.get("contenido"):
        raise HTTPException(404, "Esta oferta no tiene packing list adjunto")
    try:
        data = base64.b64decode(r["contenido"])
    except Exception:
        raise HTTPException(500, "El adjunto está dañado")
    nombre = (r.get("nombre") or "packing_list.xlsx").replace('"', "")
    mime = r.get("mime") or "application/octet-stream"
    return Response(content=data, media_type=mime,
                    headers={"Content-Disposition": f'attachment; filename="{nombre}"'})


@app.get("/api/ofertas/{oferta_id}/packing-list/existe")
def existe_packing_list(oferta_id: int, request: Request):
    """¿La oferta tiene packing list? (para pintar el enlace en la pantalla)."""
    with get_conn() as conn:
        cur = conn.cursor()
        cur.execute("SELECT nombre, updated_at FROM oferta_packing WHERE oferta_id=%s", (oferta_id,))
        r = fetchone(cur)
    if r is None:
        return {"existe": False}
    ua = r.get("updated_at")
    return {"existe": True, "nombre": r.get("nombre"),
            "updated_at": ua.isoformat() if isinstance(ua, (date, datetime)) else ua}


@app.delete("/api/ofertas/{oferta_id}/packing-list")
def borrar_packing_list(oferta_id: int, request: Request):
    """Quita el packing list adjunto. Solo admin/dueño."""
    with get_conn() as conn:
        cur = conn.cursor()
        _oferta_dueno_o_admin(cur, oferta_id, request)
        cur.execute("DELETE FROM oferta_packing WHERE oferta_id=%s", (oferta_id,))
        conn.commit()
    return {"ok": True}


@app.post("/api/extraer-info")
def extraer_info(body: TextoCliente):
    try:
        return _extraer_info(body.texto)
    except Exception as e:
        raise HTTPException(500, str(e))


@app.post("/api/extraer-info-claude")
def extraer_info_claude(body: TextoCliente):
    try:
        return _extraer_info_claude(body.texto)
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.post("/api/chat-oferta")
def chat_oferta_endpoint(body: ChatOfertaBody):
    try:
        return _chat_oferta(body.messages)
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


_MAX_HISTORY   = 8       # turnos máximos de historial enviados a la API
_MAX_TEXT_CHARS = 45000  # caracteres máx por bloque de texto adjunto (permite adjuntar una oferta completa para replicarla)

def _trim_api_messages(messages: list) -> list:
    """Recorta el historial a los últimos _MAX_HISTORY mensajes y trunca bloques de texto grandes."""
    msgs = messages[-_MAX_HISTORY:] if len(messages) > _MAX_HISTORY else messages

    def _trim_content(c):
        if isinstance(c, str):
            return c[:_MAX_TEXT_CHARS] + "\n[…truncado]" if len(c) > _MAX_TEXT_CHARS else c
        if isinstance(c, list):
            out = []
            for blk in c:
                if isinstance(blk, dict) and blk.get("type") == "text":
                    t = blk.get("text", "")
                    if len(t) > _MAX_TEXT_CHARS:
                        blk = {**blk, "text": t[:_MAX_TEXT_CHARS] + "\n[…truncado]"}
                out.append(blk)
            return out
        return c

    return [{"role": m["role"], "content": _trim_content(m["content"])} for m in msgs]


@app.post("/api/chat-oferta-stream")
def chat_oferta_stream(body: ChatOfertaBody):
    """Streaming version — devuelve tokens SSE en tiempo real."""
    def generate():
        if not ANTHROPIC_OK or not ANTHROPIC_API_KEY:
            yield f"data: {json.dumps({'err': 'API no configurada'})}\n\n"
            return
        try:
            client = _anthropic_client()
            api_messages = _trim_api_messages(
                [{"role": m.role, "content": m.content} for m in body.messages]
            )

            full_text  = ""
            datos_seen = False

            with client.messages.stream(
                model="claude-haiku-4-5-20251001",
                max_tokens=2000,
                system=CHAT_SYSTEM_PROMPT,
                messages=api_messages,
            ) as stream:
                for chunk in stream.text_stream:
                    full_text += chunk
                    if not datos_seen:
                        if "<<<DATOS>>>" in full_text:
                            datos_seen = True
                            # emitir solo el texto previo al marcador
                            pre = full_text[:full_text.index("<<<DATOS>>>")]
                            # ya emitimos parte del texto en chunks anteriores;
                            # el frontend acumuló todo — no emitir más texto
                        else:
                            yield f"data: {json.dumps({'t': chunk})}\n\n"

            # Parsear campos al terminar
            fields = None
            reply  = full_text
            s = full_text.find("<<<DATOS>>>")
            e2 = full_text.find("<<<FIN>>>")
            if s != -1 and e2 != -1:
                reply = full_text[:s].strip()
                try:
                    fields = json.loads(full_text[s + len("<<<DATOS>>>"):e2].strip())
                except Exception:
                    fields = None

            yield f"data: {json.dumps({'done': True, 'reply': reply, 'fields': fields})}\n\n"

        except Exception as exc:
            traceback.print_exc()
            yield f"data: {json.dumps({'err': str(exc)})}\n\n"

    return StreamingResponse(
        generate(),
        media_type="text/event-stream",
        headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"},
    )


@app.post("/api/parsear-detalle")
def parsear_detalle(body: ParseDetalle):
    try:
        return {"equipos": _parsear_detalle(body.texto)}
    except Exception as e:
        raise HTTPException(500, str(e))


@app.post("/api/auto-notas")
def api_auto_notas(data: AutoNotasRequest):
    try:
        equipos = [e.dict() for e in (data.equipos or [])]
        return {"notas": _auto_notas(
            equipos,
            data.texto_cliente or "",
            data.origen or "",
            data.destino or "",
        )}
    except Exception as e:
        raise HTTPException(500, str(e))


_PDF_PAGE_CSS = """
<style>
@page { size: A4; margin: 1.5cm 1.5cm 2cm 1.5cm; }
@media print {
  body { padding: 0 !important; background: white !important; }
  .wrapper { box-shadow: none !important; border-radius: 0 !important; max-width: 100% !important; }
}
</style>"""

# Ajustes para xhtml2pdf (no soporta CSS Grid ni Google Fonts externos)
_XHTML2PDF_CSS_FIXES = """
<style>
/* Reemplaza grid por tabla para spec-card */
.spec-grid { display: table; width: 100%; border-spacing: 6px; }
.spec-card  { display: table-cell; background: #f0f4fa; border-radius: 5px;
              padding: 9px 8px; text-align: center; width: 25%; }
.spec-card .val { font-size: 13px; font-weight: bold; color: #E8601C; }
.spec-card .lbl { font-size: 10px; color: #666; }
/* Fuentes del sistema como fallback */
body, table, p, ul, li { font-family: Helvetica, Arial, sans-serif !important; }
</style>"""


def _inject_pdf_css(html_str: str, extra_css: str = "") -> str:
    """Elimina fuentes externas e inyecta estilos de impresión."""
    # Quitar link de Google Fonts (no disponible sin red en xhtml2pdf)
    html_str = re.sub(r'<link[^>]+fonts\.googleapis\.com[^>]*>', '', html_str)
    return html_str.replace("</head>", _PDF_PAGE_CSS + extra_css + "\n</head>", 1)


# ── Anexo 1 legal (enlace en cada oferta) ────────────────────────────────────
ANEXO_URL = "https://web-production-73608.up.railway.app/anexo-legal"

def _bloque_anexo_html() -> str:
    """Recuadro con el hipervínculo al Anexo 1 legal. Lleva el sentinel
    <!--ANEXO1--> para no duplicarlo si el HTML ya lo tenía."""
    return (
        '<!--ANEXO1-->'
        '<div style="margin:22px 0 4px 0;padding:14px 16px;border:1px solid #d9e2e6;'
        'border-left:5px solid #E8601C;border-radius:8px;background:#fff8f3;'
        'font-family:Arial,sans-serif;font-size:13px;color:#1B2A4A;line-height:1.5;">'
        '📎 <strong>Anexo 1 &ndash; Condiciones Legales de la Cotizaci&oacute;n.</strong> '
        'Este documento hace parte integral de la presente oferta y regula seguros, '
        'obligaciones de las partes, exclusiones, m&eacute;rito ejecutivo y dem&aacute;s '
        'condiciones legales.<br>'
        f'<a href="{ANEXO_URL}" target="_blank" '
        'style="display:inline-block;margin-top:8px;color:#0e6b7d;font-weight:bold;'
        'text-decoration:underline;">👉 Ver / descargar el Anexo 1 (PDF)</a>'
        '</div>'
    )

def _inject_anexo(html: str) -> str:
    """Inserta el recuadro del Anexo 1 justo encima de la firma (div.footer).
    Idempotente: si el HTML ya trae el sentinel, no lo vuelve a poner."""
    if not html or "<!--ANEXO1-->" in html:
        return html
    bloque = _bloque_anexo_html()
    if '<div class="footer">' in html:
        return html.replace('<div class="footer">', bloque + '\n<div class="footer">', 1)
    if "</body>" in html:
        return html.replace("</body>", bloque + "\n</body>", 1)
    return html + bloque


# ── Stand-by: red de seguridad para el modo IA avanzado ───────────────────────
# Si la IA olvida poner el stand-by (a veces pasa en las ofertas "estilo Boris"),
# aquí se detecta el equipo y se INYECTA la nota con la tarifa FIJA 2026. Si no
# se logra identificar el equipo, se devuelve un aviso para mostrarlo al generar.
# Orden: del más específico al más general (gana el primero que coincide).
_STANDBY_INYECTAR = [
    # Mismo orden/regla que _STANDBY_RATES. Tarifas actualizadas 2026-10-06:
    # cama alta $1.500.000, cama baja 3 $1.800.000, cama baja 4 $2.100.000,
    # semimodular/extensible y cama baja 5 ejes $2.800.000.
    (["jacking", "skidding"],                                        "Jacking Skidding",         "$15.000.000"),
    (["modular 18", "18 lineas", "18 líneas"],                       "Modular 18 líneas",        "$15.000.000"),
    (["modular 6", "modular6", "6 cuna", "6-8 lineas", "6-8 líneas",
      "6 lineas", "6 líneas", "modular 12", "12 lineas", "12 líneas"], "Modular 6 líneas",       "$8.500.000"),
    (["modular 2", "2 cuna", "cuna 2 lineas", "cuna 2 líneas"],       "Modular 2 Cuna",           "$4.800.000"),
    (["extensible"],                                                 "Extensible / Semimodular", "$2.800.000"),
    (["cama alta", "camalta", "patineta"],                           "Cama Alta 3 ejes",         "$1.500.000"),
    (["cama baja 5", "camabaja5", "cb5", "5 ejes"],                  "5 ejes",                   "$2.800.000"),
    (["cama baja 4", "camabaja4", "cb4", "4 ejes"],                  "4 ejes",                   "$2.100.000"),
    (["cama baja 3", "camabaja3", "cb3", "3 ejes",
      "cama baja", "camabaja"],                                      "3 ejes",                   "$1.800.000"),
    (["modular 5", "modular5", "5 cuna", "modular 4", "modular4", "4 cuna"], "Modular",          "$8.500.000"),
    (["camión turbo", "camion turbo", "turbo", "sencillo"],          "Camión Turbo",             "$550.000"),
    (["semi modular", "semimodular"],                               "Semimodular / Extensible", "$2.800.000"),
]


def _bloque_standby_html(label: str, rate: str) -> str:
    return (
        '<!--STANDBY-->'
        '<div style="margin:14px 0 4px 0;padding:12px 16px;border:1px solid #f0d9c4;'
        'border-left:5px solid #e8641a;border-radius:8px;background:#fff7f0;'
        'font-family:Arial,sans-serif;font-size:13px;color:#1B2A4A;line-height:1.5;">'
        f'<strong>Stand-by {label}: {rate}/día.</strong> '
        'Las horas adicionales ser&aacute;n cobradas proporcionalmente seg&uacute;n tarifa establecida.'
        '</div>'
    )


def _asegurar_standby(html: str):
    """Garantiza que la oferta IA lleve stand-by. Devuelve (html, aviso).
    - Si ya lo trae (mención de stand-by con un valor en $) → no toca nada.
    - Si falta y se identifica el equipo → inyecta la nota con la tarifa fija.
    - Si falta y NO se identifica el equipo → devuelve un aviso (no inyecta)."""
    if not html or "<!--STANDBY-->" in html:
        return html, None
    low = html.lower()
    # ¿Ya hay una nota de stand-by con su valor en pesos?
    if re.search(r"stand\s*-?\s*by", low) and re.search(r"stand\s*-?\s*by.{0,180}\$", low, re.S):
        return html, None
    # Falta: intentar identificar el equipo por palabras clave.
    label = rate = None
    for keywords, lbl, r in _STANDBY_INYECTAR:
        if any(k in low for k in keywords):
            label, rate = lbl, r
            break
    if not label:
        return html, ("⚠️ Esta oferta salió SIN stand-by y no pude identificar el "
                      "equipo para agregarlo automáticamente. Revísala y añade la nota "
                      "de stand-by antes de enviarla.")
    bloque = _bloque_standby_html(label, rate)
    # Anclar encima del Anexo / la firma (mismo patrón que packing/anexo).
    if "<!--ANEXO1-->" in html:
        return html.replace("<!--ANEXO1-->", bloque + "\n<!--ANEXO1-->", 1), None
    if '<div class="footer">' in html:
        return html.replace('<div class="footer">', bloque + '\n<div class="footer">', 1), None
    if "</body>" in html:
        return html.replace("</body>", bloque + "\n</body>", 1), None
    return html + bloque, None


def _forzar_ref_en_html(html: str, ref_fmt: str) -> str:
    """Obliga a que el número impreso en la oferta IA sea EXACTAMENTE ref_fmt
    (el consecutivo real que quedó en Control). Corrige el desfase que aparece
    cuando el número se reasigna al guardar (dos personas creando a la vez): la
    hoja quedaba con el número viejo y Control con otro. Aquí se reemplaza el
    número dentro de la ref-bar y cualquier otra aparición del número viejo
    (p. ej. en el asunto). Idempotente: si ya coincide, no toca nada."""
    if not html or not ref_fmt:
        return html
    m = re.search(r'(REF\s*:?\s*)(\d{2}\s*-\s*\d{3,4})', html, re.I)
    if m:
        impreso = m.group(2)
        norm = re.sub(r'\s+', '', impreso)
        if norm != ref_fmt:
            # Corrige la ref-bar en su posición exacta…
            html = html[:m.start(2)] + ref_fmt + html[m.end(2):]
            # …y cualquier otra aparición del mismo número viejo en el documento.
            if impreso in html:
                html = html.replace(impreso, ref_fmt)
            if norm != impreso and norm in html:
                html = html.replace(norm, ref_fmt)
    else:
        # No hay número tras la etiqueta "REF:": insertarlo. Se exige los dos
        # puntos para no confundir con la clase CSS "ref-bar".
        html = re.sub(r'(REF\s*:\s*)', r'\g<1>' + ref_fmt + ' ', html, count=1)
    return html


def _sellar_num_en_html(html: str, num) -> str:
    """Deja el documento con el consecutivo DEFINITIVO: número impreso (REF) y
    enlace del Packing List por número. Se aplica también a la copia que queda en
    el historial de versiones, para que ninguna copia conserve el provisional."""
    if not html:
        return html
    html = _forzar_ref_en_html(html, _fmt_ref(num))
    return re.sub(r'(/api/ofertas/by-num/)\d+(/packing-list)', r'\g<1>' + str(num) + r'\g<2>', html)


def _total_desde_html(html):
    """Lee el VALOR TOTAL impreso en la oferta (para cuando el chat no puso el valor
    en el meta). Toma las líneas "TOTAL … $X" (ignora SUBTOTAL) y devuelve el mayor
    (el gran total). Devuelve 0 si no encuentra nada confiable."""
    if not html:
        return 0
    txt = re.sub(r'<[^>]+>', ' ', html).replace('&nbsp;', ' ')
    vals = []
    for m in re.finditer(r'\bTOTAL\b[^$]{0,45}?\$\s*([\d][\d\.\,]{3,})', txt, re.I):
        pre = txt[max(0, m.start() - 8):m.start()].upper()
        if 'SUB' in pre:
            continue
        n = m.group(1).replace('.', '').replace(',', '')
        if n.isdigit():
            vals.append(int(n))
    return max(vals) if vals else 0


def _verificar_suma_oferta(html):
    """BLOQUEO DE SUMA: en ofertas multi-sección con subtotales REALES y SIN
    opciones/alternativas, el TOTAL del proyecto debe ser la suma de los subtotales.
    Si el total impreso no cuadra, lo corrige y devuelve (total_correcto, html_corregido).
    Si no aplica o ya está bien, devuelve (None, html).

    MUY CONSERVADOR a propósito (probado contra 297 ofertas, 0 falsos positivos):
    - Solo actúa si la tabla económica tiene filas `subtotal-row` (>=2).
    - NUNCA toca ofertas de OPCIONES/ALTERNATIVAS/ESCENARIOS (ahí los subtotales
      son escenarios que el cliente elige, no se suman).
    - Solo corrige el monto del TOTAL; no inventa ni reordena ítems."""
    if not html:
        return None, html
    tablas = re.findall(r'<table[^>]*>.*?</table>', html, re.I | re.S)
    tabla = None
    for t in tablas:
        if re.search(r'Valor\s*Total', t, re.I) and 'subtotal-row' in t.lower():
            tabla = t
            break
    if not tabla:
        return None, html
    U = re.sub(r'<[^>]+>', ' ', tabla).upper()
    if re.search(r'OPCI[OÓ]N\s+[AB1-9]|ALTERNATIVA|ESCENARIO\s+[AB1-9]', U):
        return None, html

    def _montos(s):
        out = []
        for mm in re.findall(r'\$\s*([\d][\d\.\,]*)', s or ""):
            n = mm.replace('.', '').replace(',', '')
            if n.isdigit():
                out.append(int(n))
        return out

    filas = re.findall(r'<tr\b[^>]*>.*?</tr>', tabla, re.I | re.S)
    subtot = []
    total_row = None
    for fr in filas:
        u = re.sub(r'<[^>]+>', ' ', fr).upper()
        montos = _montos(fr)
        if 'subtotal-row' in fr.lower():
            if montos:
                subtot.append(montos[-1])
        elif (u.strip().startswith('TOTAL') or re.search(
                r'TOTAL\s+(PROYECTO|GENERAL|DE\s+LA\s+OPERACI)|VALOR\s+TOTAL\s+DE\s+LA', u)) and 'SUBTOTAL' not in u:
            total_row = (fr, montos[-1] if montos else None)
    if len(subtot) < 2 or not total_row or total_row[1] is None:
        return None, html
    suma = sum(subtot)
    if total_row[1] == suma:
        return None, html
    fr = total_row[0]
    ms = list(re.finditer(r'(\$\s*)([\d\.\,]+)', fr))
    if not ms:
        return None, html
    last = ms[-1]
    fr_new = fr[:last.start(2)] + format(suma, ",").replace(",", ".") + fr[last.end(2):]
    return suma, html.replace(total_row[0], fr_new, 1)


def _bloque_packing_html(oferta_id: int, nombre: str = "") -> str:
    """Recuadro con el enlace de descarga del Packing List adjunto de la oferta."""
    url = f"https://web-production-73608.up.railway.app/api/ofertas/{oferta_id}/packing-list"
    return (
        '<!--PACKING-->'
        '<div style="margin:14px 0 4px 0;padding:14px 16px;border:1px solid #d9e2e6;'
        'border-left:5px solid #1B2A4A;border-radius:8px;background:#f4f7fb;'
        'font-family:Arial,sans-serif;font-size:13px;color:#1B2A4A;line-height:1.5;">'
        '📎 <strong>Packing List &ndash; detalle de la carga.</strong> '
        'Por la extensi&oacute;n del listado, el detalle de la carga se adjunta como archivo '
        'y hace parte integral de esta oferta.<br>'
        f'<a href="{url}" target="_blank" '
        'style="display:inline-block;margin-top:8px;color:#0e6b7d;font-weight:bold;'
        'text-decoration:underline;">👉 Descargar el Packing List (Excel)</a>'
        '</div>'
    )


def _inject_packing(html: str, oferta_id: int, nombre: str = "") -> str:
    """Inserta el recuadro del Packing List JUSTO DEBAJO de la oferta económica.
    Ancla: la tabla que sigue al título que contiene 'económic…'. Si no la
    encuentra, cae por encima del Anexo/firma. Idempotente."""
    if not html or "<!--PACKING-->" in html:
        return html
    bloque = _bloque_packing_html(oferta_id, nombre)
    # Preferimos anclar al TÍTULO de la sección (Oferta/Propuesta/Resumen Económic…);
    # si no aparece, a cualquier mención de 'económic'.
    m = (re.search(r"(oferta|propuesta|resumen|detalle)[^<]{0,20}econ[oó]mic", html, re.IGNORECASE)
         or re.search(r"econ[oó]mic", html, re.IGNORECASE))
    if m:
        cierre = html.find("</table>", m.end())
        if cierre != -1:
            pos = cierre + len("</table>")
            return html[:pos] + "\n" + bloque + html[pos:]
    if "<!--ANEXO1-->" in html:
        return html.replace("<!--ANEXO1-->", bloque + "\n<!--ANEXO1-->", 1)
    if '<div class="footer">' in html:
        return html.replace('<div class="footer">', bloque + '\n<div class="footer">', 1)
    if "</body>" in html:
        return html.replace("</body>", bloque + "\n</body>", 1)
    return html + bloque


def _html_to_pdf_bytes(html_str: str) -> bytes:
    """Convierte HTML → PDF. Prioridad: WeasyPrint > xhtml2pdf."""
    html_str = _inject_anexo(html_str)
    if WEASYPRINT_OK:
        prepared = _inject_pdf_css(html_str)
        return _weasyprint.HTML(string=prepared).write_pdf()

    if XHTML2PDF_OK:
        prepared = _inject_pdf_css(html_str, _XHTML2PDF_CSS_FIXES)
        buf = BytesIO()
        result = _pisa.CreatePDF(prepared, dest=buf, encoding="utf-8")
        if result.err:
            raise RuntimeError(f"xhtml2pdf: {result.err}")
        return buf.getvalue()

    raise RuntimeError("No hay motor PDF disponible. Instala weasyprint o xhtml2pdf.")


@app.post("/api/generar-pdf")
def generar_pdf(data: OfertaHtml):
    try:
        payload = data.dict()
        payload["equipos"] = [e for e in (payload.get("equipos") or [])
                               if e.get("equipo") or e.get("cant")]
        payload["cargo_items"] = [c for c in (payload.get("cargo_items") or [])
                                   if c.get("descripcion") or c.get("dimensiones")]

        ref_fmt = _fmt_ref(data.ref or "260001")
        cliente_slug = re.sub(r"[^a-zA-Z0-9]", "_", (data.cliente or "BOOM"))[:20]
        filename = f"Oferta_{ref_fmt}_{cliente_slug}.pdf"

        if WEASYPRINT_OK or XHTML2PDF_OK:
            # PDF generado desde el mismo HTML del correo — formato idéntico ✓
            html_str  = generar_html_oferta(payload)
            pdf_bytes = _html_to_pdf_bytes(html_str)
        else:
            # Fallback: PDF ReportLab (formato anterior)
            pdf_bytes = generar_pdf_oferta(payload)

        return Response(
            content=pdf_bytes,
            media_type="application/pdf",
            headers={"Content-Disposition": f'attachment; filename="{filename}"'},
        )
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.post("/api/generar-html")
def generar_html(data: OfertaHtml):
    try:
        payload = data.dict()
        payload["equipos"] = [e for e in (payload.get("equipos") or [])
                               if e.get("equipo") or e.get("cant")]
        payload["cargo_items"] = [c for c in (payload.get("cargo_items") or [])
                                   if c.get("descripcion") or c.get("dimensiones")]
        html_str = generar_html_oferta(payload)
        ref_fmt = _fmt_ref(data.ref or "260001")
        cliente_slug = re.sub(r"[^a-zA-Z0-9]", "_", (data.cliente or "BOOM"))[:20]
        filename = f"Oferta_{ref_fmt}_{cliente_slug}.html"
        return Response(
            content=html_str.encode("utf-8"),
            media_type="text/html",
            headers={"Content-Disposition": f'attachment; filename="{filename}"'},
        )
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


class HtmlToPdf(BaseModel):
    html: str
    filename: Optional[str] = "Oferta_BOOM.pdf"


@app.post("/api/oferta-ia")
def oferta_ia_endpoint(body: OfertaIABody):
    """Modo avanzado: la IA arma la oferta HTML completa (compleja, ES/EN, USD, alertas…).
    Devuelve {reply, html, meta, ref}. El número de referencia lo asigna la plataforma."""
    try:
        ref = body.ref
        if not ref:
            with get_conn() as conn:
                cur = conn.cursor()
                cur.execute("SELECT COALESCE(MAX(CAST(num AS INTEGER)), 260000) + 1 AS next FROM ofertas WHERE NOT COALESCE(es_prueba, false)")
                ref = str(fetchone(cur)["next"])
        return _oferta_ia(body.messages, body.fotos or [], ref, body.firmante, body.forma_pago)
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, _ia_error_amigable(e))

def _ia_error_amigable(e) -> str:
    """Traduce el error de la IA a una causa clara para el equipo (2026-11-11).
    Antes se veia un generico 'Connection error' y no se sabia si eran creditos,
    fotos pesadas o demora."""
    t = (str(e) or "").lower()
    cls = type(e).__name__.lower()
    st = getattr(e, "status_code", None)
    if "credit balance" in t or "billing" in t or "insufficient" in t:
        return ("⚠️ Sin créditos de Claude: el saldo de la cuenta de IA se agotó. "
                "Recarga en Claude Console (Agregar fondos) y vuelve a intentar.")
    if st in (401, 403) or "authentication" in t or "api key" in t or "x-api-key" in t:
        return "⚠️ La clave de la IA no es válida o venció. Avísale a Natalia para revisarla en Claude Console."
    if st == 413 or "too large" in t or "request_too_large" in t or ("image" in t and ("exceed" in t or "size" in t)):
        return ("⚠️ Las fotos o archivos adjuntos son demasiado pesados para la IA. "
                "Quita algunos, recórtalos o usa capturas más pequeñas y vuelve a intentar.")
    if st == 429 or "rate limit" in t or "rate_limit" in t:
        return "⏳ Se hicieron muchas solicitudes seguidas a la IA. Espera un minuto y vuelve a intentar."
    if st == 529 or "overloaded" in t:
        return "⏳ Claude está saturado en este momento. Espera unos minutos y vuelve a intentar."
    if "timeout" in cls or "timed out" in t or "timeout" in t:
        return ("⏳ La IA tardó demasiado en responder (suele pasar con muchas fotos pesadas). "
                "Vuelve a intentar; si persiste, adjunta menos imágenes.")
    if "connection" in cls or "connection error" in t:
        return ("⚠️ No hubo conexión con la IA. Revisa los créditos en Claude Console "
                "(si están en negativo la IA no responde) o vuelve a intentar en un momento.")
    return "Error generando la oferta: " + str(e)



def _fmt_cop_py(v):
    """Formatea un entero en pesos estilo es-CO ($ 19.300.000)."""
    try:
        return "$ " + "{:,}".format(int(v or 0)).replace(",", ".")
    except Exception:
        return "$ 0"


class OfertaVersionBody(BaseModel):
    num: str
    cliente: Optional[str] = None
    valor: Optional[int] = 0
    moneda: Optional[str] = "COP"
    descripcion: Optional[str] = None
    origen: Optional[str] = None           # ruta para pre-llenar la OSI
    destino: Optional[str] = None
    forma_pago: Optional[str] = None
    tipo: Optional[str] = None
    sector: Optional[str] = None
    unidad: Optional[str] = None
    estado: Optional[str] = "ENVIADO"
    respuesta: Optional[str] = None
    seguimiento: Optional[str] = None
    mes: Optional[str] = None
    fecha: Optional[str] = None
    realizada: Optional[str] = None
    html: Optional[str] = None            # documento de la oferta (ia_html)
    pdf_original: Optional[str] = None    # base64 del PDF original (para v1 externa)
    resumen: Optional[str] = None         # nota manual opcional de qué cambió
    nueva: Optional[bool] = False         # True = oferta NUEVA (no se está versionando una existente)


@app.post("/api/ofertas/guardar-version")
def guardar_version(body: OfertaVersionBody, request: Request):
    """Guarda una oferta desde el asistente COMO NUEVA VERSIÓN, respetando el
    número. Si el número ya existe (interna o importada del Excel) actualiza esa
    misma oferta; si no existe, la crea con ese número. Cada llamada añade una
    versión (v1, v2, …), marca la nueva como vigente y actualiza el valor de la
    oferta al de la versión vigente (cambio de valor automático)."""
    try:
        num = re.sub(r"\D", "", body.num or "")
        if not num:
            raise HTTPException(400, "Falta el número de oferta")
        usuario = ""
        try:
            usuario = request.state.user.get("nombre", "") if hasattr(request.state, "user") else ""
        except Exception:
            pass
        cliente = _canon_cliente(body.cliente) or "SIN CLIENTE"
        realizada = re.sub(r"\s+", " ", (body.realizada or usuario or "").strip()).upper() or None
        pdf_data = {
            "ref": num, "cliente": cliente, "descripcion": body.descripcion,
            "moneda": body.moneda or "COP", "modo": "ia",
            "forma_pago": body.forma_pago, "ia_html": _normalizar_pie_legal(body.html or ""),
            "origen": (body.origen or "").strip(), "destino": (body.destino or "").strip(),
        }
        nuevo_valor = int(body.valor or 0)
        # Candado de consecutivo: si esta es una oferta NUEVA y el número que se
        # mostró ya lo tomó otra oferta mientras se redactaba (o choca al insertar),
        # se reasigna el siguiente número libre y se reintenta. Al VERSIONAR una
        # oferta existente (body.nueva = False) el número manda y se respeta.
        MAX_INTENTOS = 8
        _rechoque = False
        for _intento in range(MAX_INTENTOS):
          try:
            with get_conn() as conn:
                cur = conn.cursor()
                if _rechoque:
                    cur.execute("SELECT COALESCE(MAX(CAST(num AS INTEGER)), 260000) + 1 AS n FROM ofertas WHERE NOT COALESCE(es_prueba, false)")
                    num = str(fetchone(cur)["n"])
                cur.execute("SELECT id, valor, respuesta FROM ofertas WHERE num = %s", (num,))
                ex = fetchone(cur)
                if ex and body.nueva and not _rechoque:
                    # El consecutivo mostrado ya pertenece a OTRA oferta: no la
                    # sobreescribas; toma el siguiente número libre para esta nueva.
                    cur.execute("SELECT COALESCE(MAX(CAST(num AS INTEGER)), 260000) + 1 AS n FROM ofertas WHERE NOT COALESCE(es_prueba, false)")
                    num = str(fetchone(cur)["n"])
                    cur.execute("SELECT id, valor, respuesta FROM ofertas WHERE num = %s", (num,))
                    ex = fetchone(cur)
                pdf_data["ref"] = num
                # El número impreso en la hoja DEBE ser el mismo que queda en
                # Control. Si al guardar se reasignó el consecutivo, se corrige
                # aquí para que documento y registro nunca se descuadren.
                if pdf_data.get("ia_html"):
                    pdf_data["ia_html"] = _sellar_num_en_html(pdf_data["ia_html"], num)
                    # BLOQUEO DE SUMA: si la IA sumó mal el TOTAL (multi-sección con
                    # subtotales), se corrige el total impreso y el valor guardado.
                    _suma_ok, _html_fix = _verificar_suma_oferta(pdf_data["ia_html"])
                    if _suma_ok is not None:
                        pdf_data["ia_html"] = _html_fix
                        nuevo_valor = _suma_ok
                        print(f"[SUMA] Oferta {num}: total corregido a {_suma_ok}")
                prev_resp = ((ex or {}).get("respuesta") or "").upper()
                if ex:
                    oferta_id = ex["id"]
                    valor_ant = int(ex.get("valor") or 0)
                    creada = False
                    cur.execute(
                        """UPDATE ofertas SET
                             cliente = %s, valor = %s, moneda = %s,
                             mes = COALESCE(%s, mes), tipo = COALESCE(%s, tipo),
                             sector = COALESCE(%s, sector), unidad = COALESCE(%s, unidad),
                             estado = COALESCE(%s, estado), respuesta = COALESCE(%s, respuesta),
                             seguimiento = COALESCE(%s, seguimiento), general = COALESCE(%s, general),
                             pdf_data = %s
                           WHERE id = %s""",
                        (cliente, nuevo_valor, (body.moneda or "COP"), body.mes, body.tipo, body.sector, body.unidad,
                         body.estado, body.respuesta, body.seguimiento, body.descripcion,
                         json.dumps(pdf_data), oferta_id),
                    )
                else:
                    valor_ant = None
                    creada = True
                    cur.execute(
                        """INSERT INTO ofertas
                             (num, mes, fecha, cliente, realizada, tipo, sector, unidad,
                              valor, moneda, estado, respuesta, seguimiento, general, pdf_data)
                           VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                           RETURNING id""",
                        (num, body.mes, body.fecha or None, cliente, realizada, body.tipo,
                         body.sector, body.unidad, nuevo_valor, (body.moneda or "COP"), body.estado or "ENVIADO",
                         body.respuesta, body.seguimiento, body.descripcion, json.dumps(pdf_data)),
                    )
                    oferta_id = fetchone(cur)["id"]
                    cur.execute(
                        """INSERT INTO clientes (nombre_corto)
                           SELECT %s WHERE NOT EXISTS (
                               SELECT 1 FROM clientes WHERE lower(nombre_corto) = lower(%s))""",
                        (cliente, cliente),
                    )

                cur.execute("SELECT COALESCE(MAX(version), 0) + 1 AS n FROM oferta_versiones WHERE oferta_id = %s",
                            (oferta_id,))
                vnum = int(fetchone(cur)["n"])

                resumen = (body.resumen or "").strip()
                cambio_valor = (valor_ant is not None and nuevo_valor != valor_ant)
                valor_txt = ("Valor %s → %s." % (_fmt_cop_py(valor_ant), _fmt_cop_py(nuevo_valor))) if cambio_valor else ""
                if not resumen:
                    if vnum == 1:
                        resumen = "Versión inicial." + (" PDF original adjunto." if body.pdf_original else "")
                    elif cambio_valor:
                        resumen = valor_txt
                    else:
                        resumen = "Ajuste de la cotización."
                elif cambio_valor and _fmt_cop_py(nuevo_valor) not in resumen:
                    # Garantiza la trazabilidad del cambio de valor aunque haya nota manual.
                    resumen = resumen + " — " + valor_txt

                cur.execute("UPDATE oferta_versiones SET vigente = false WHERE oferta_id = %s", (oferta_id,))
                cur.execute(
                    """INSERT INTO oferta_versiones
                         (oferta_id, oferta_num, version, valor, moneda, descripcion,
                          forma_pago, html, pdf_b64, resumen, creado_por, vigente)
                       VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s, true)
                       RETURNING id, version, created_at""",
                    (oferta_id, num, vnum, nuevo_valor, body.moneda or "COP", body.descripcion,
                     body.forma_pago, _sellar_num_en_html(body.html or "", num), body.pdf_original, resumen, usuario),
                )
                vrow = fetchone(cur)

                if valor_ant is not None and nuevo_valor != valor_ant:
                    cur.execute(
                        """INSERT INTO oferta_historial
                             (oferta_id, oferta_num, campo, valor_ant, valor_nuevo, usuario)
                           VALUES (%s,%s,'valor',%s,%s,%s)""",
                        (oferta_id, num, str(valor_ant), str(nuevo_valor), usuario),
                    )
            # Si con este guardado la oferta PASA a ACEPTADA → notificación + correo.
            if (body.respuesta or "").upper() == "ACEPTADA" and prev_resp != "ACEPTADA":
                _al_aceptar_oferta(oferta_id)
            num_fmt = num.zfill(6)
            num_fmt = num_fmt[:2] + "-" + num_fmt[2:]
            return {"ok": True, "oferta_id": oferta_id, "num": num, "num_fmt": num_fmt,
                    "version": vrow["version"], "creada": creada, "resumen": resumen}
          except pgdb.DatabaseError as e:
            msg = str(e).lower()
            if "unique" in msg or "duplicate" in msg:
                # Choque de consecutivo (otro usuario tomó ese número casi al mismo
                # tiempo): recalcula el siguiente número libre y reintenta.
                _rechoque = True
                continue
            traceback.print_exc()
            raise HTTPException(500, str(e))
          except HTTPException:
            raise
          except Exception as e:
            traceback.print_exc()
            raise HTTPException(500, str(e))
        raise HTTPException(409, "No se pudo asignar un consecutivo único; intenta guardar de nuevo")
    except HTTPException:
        raise
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.get("/api/ofertas/{oferta_id}/versiones")
def listar_versiones(oferta_id: int):
    """Lista las versiones de una oferta (más reciente primero)."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute(
                """SELECT id, version, valor, moneda, resumen, creado_por, vigente, created_at,
                          (html IS NOT NULL AND html <> '')     AS tiene_html,
                          (pdf_b64 IS NOT NULL AND pdf_b64 <> '') AS tiene_pdf
                     FROM oferta_versiones WHERE oferta_id = %s
                     ORDER BY version DESC""",
                (oferta_id,),
            )
            return fetchall(cur)
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.get("/api/ofertas/{oferta_id}/versiones/{ver_id}/documento")
def ver_version_documento(oferta_id: int, ver_id: int):
    """Devuelve el HTML del documento de una versión para previsualizar."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT html FROM oferta_versiones WHERE id = %s AND oferta_id = %s",
                        (ver_id, oferta_id))
            r = fetchone(cur)
        if not r:
            raise HTTPException(404, "Versión no encontrada")
        html = r.get("html") or "<p style='font-family:sans-serif;padding:24px'>Esta versión no tiene documento HTML (solo PDF original o datos).</p>"
        html = _normalizar_pie_legal(html)
        return Response(content=html, media_type="text/html; charset=utf-8")
    except HTTPException:
        raise
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.get("/api/ofertas/{oferta_id}/versiones/{ver_id}/pdf")
def ver_version_pdf(oferta_id: int, ver_id: int):
    """Descarga/abre el PDF de una versión: usa el PDF original subido si existe,
    o convierte el HTML de la versión a PDF."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT version, pdf_b64, html FROM oferta_versiones WHERE id = %s AND oferta_id = %s",
                        (ver_id, oferta_id))
            r = fetchone(cur)
        if not r:
            raise HTTPException(404, "Versión no encontrada")
        if r.get("pdf_b64"):
            data = base64.b64decode(r["pdf_b64"].split(",", 1)[-1])
        elif r.get("html"):
            data = _html_to_pdf_bytes(_normalizar_pie_legal(r["html"]))
        else:
            raise HTTPException(404, "Esta versión no tiene documento")
        fn = "Oferta_v%s.pdf" % r["version"]
        return Response(content=data, media_type="application/pdf",
                        headers={"Content-Disposition": 'inline; filename="%s"' % fn})
    except HTTPException:
        raise
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.post("/api/html-a-pdf")
def html_a_pdf(body: HtmlToPdf):
    """Convierte un HTML de oferta ya generado (modo IA avanzada) en PDF descargable."""
    try:
        # 🛡️ No permitir generar PDF sin nombre de cliente (el filename lo codifica).
        _fn_up = (body.filename or "").upper()
        if "_CLIENTE." in _fn_up or "SIN_CLIENTE" in _fn_up:
            raise HTTPException(status_code=400, detail="La oferta no tiene nombre de cliente. Escríbelo antes de generar el PDF.")
        pdf_bytes = _html_to_pdf_bytes(body.html)
        fn = re.sub(r'[^A-Za-z0-9_.\-]', "_", body.filename or "Oferta_BOOM.pdf")
        if not fn.lower().endswith(".pdf"):
            fn += ".pdf"
        return Response(
            content=pdf_bytes,
            media_type="application/pdf",
            headers={"Content-Disposition": f'attachment; filename="{fn}"'},
        )
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.get("/api/stats")
def get_stats():
    try:
        with get_conn() as conn:
            def q(sql, params=None):
                cur = conn.cursor(); cur.execute(sql, params or ()); return fetchall(cur)
            def q1(sql, params=None):
                cur = conn.cursor(); cur.execute(sql, params or ()); return fetchone(cur)

            # Las ofertas ANULADAS no cuentan en el dashboard (conservan el número
            # para trazabilidad, pero no suman en KPIs ni en valor ofertado).
            total     = q1("SELECT COUNT(*) AS total FROM ofertas WHERE NOT COALESCE(anulada,false)")["total"]
            aceptadas = q1("SELECT COUNT(*) AS total FROM ofertas WHERE UPPER(respuesta)='ACEPTADA' AND NOT COALESCE(anulada,false)")["total"]
            seguim    = q1("SELECT COUNT(*) AS total FROM ofertas WHERE UPPER(respuesta)='EN SEGUIMIENTO' AND NOT COALESCE(anulada,false)")["total"]
            valor     = q1("SELECT COALESCE(SUM(valor),0) AS total FROM ofertas WHERE NOT COALESCE(anulada,false)")["total"]
            meses_es  = {"January":"ENERO","February":"FEBRERO","March":"MARZO",
                          "April":"ABRIL","May":"MAYO","June":"JUNIO",
                          "July":"JULIO","August":"AGOSTO","September":"SEPTIEMBRE",
                          "October":"OCTUBRE","November":"NOVIEMBRE","December":"DICIEMBRE"}
            mes_es    = meses_es.get(datetime.now().strftime("%B"), "")
            este_mes  = q1("SELECT COUNT(*) AS total FROM ofertas WHERE mes=%s AND NOT COALESCE(anulada,false)", (mes_es,))["total"]
            return {
                "total": total,
                "aceptadas": aceptadas,
                "tasa_aceptacion": round(aceptadas*100/total, 1) if total else 0,
                "seguimiento": seguim,
                "valor_total": valor,
                "este_mes": este_mes,
                "aceptadas_por_cliente": q("SELECT cliente, COUNT(*) AS cnt FROM ofertas WHERE UPPER(respuesta)='ACEPTADA' AND NOT COALESCE(anulada,false) AND cliente IS NOT NULL AND cliente<>'' GROUP BY cliente ORDER BY cnt DESC LIMIT 10"),
                "por_tipo":      q("SELECT tipo, COUNT(*) AS cnt FROM ofertas WHERE NOT COALESCE(anulada,false) AND tipo IS NOT NULL AND tipo<>'' GROUP BY tipo ORDER BY cnt DESC"),
                "por_cliente":   q("SELECT cliente, COUNT(*) AS cnt FROM ofertas WHERE NOT COALESCE(anulada,false) AND cliente IS NOT NULL AND cliente<>'' GROUP BY cliente ORDER BY cnt DESC LIMIT 10"),
                "por_unidad":    q("SELECT unidad, COUNT(*) AS cnt FROM ofertas WHERE NOT COALESCE(anulada,false) AND unidad IS NOT NULL AND unidad<>'' GROUP BY unidad ORDER BY cnt DESC"),
                "por_mes":       q("SELECT mes, COUNT(*) AS cnt FROM ofertas WHERE NOT COALESCE(anulada,false) AND mes IS NOT NULL GROUP BY mes"),
                "ultimas":       q("SELECT * FROM ofertas WHERE NOT COALESCE(anulada,false) ORDER BY CAST(num AS INTEGER) DESC LIMIT 8"),
            }
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


# ── Auth endpoints ────────────────────────────────────────────────────────────
@app.post("/auth/login")
def login(body: LoginBody, response: Response):
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute(
                "SELECT id, username, nombre, password_hash, rol, activo, modulos FROM usuarios WHERE username = %s",
                (body.username.lower().strip(),)
            )
            row = fetchone(cur)
        if not row or not row.get("activo") or not _verify_pw(body.password, row["password_hash"]):
            raise HTTPException(401, "Usuario o contraseña incorrectos")
        token = secrets.token_hex(32)
        modulos = row.get("modulos") or []
        user_data = {"id": row["id"], "username": row["username"],
                     "nombre": row["nombre"], "rol": row["rol"], "modulos": modulos}
        _session_save(token, user_data, max_age_s=86400 * 7)
        _activity_touch(token)   # arranca el reloj de inactividad
        response.set_cookie("boom_session", token, httponly=True, samesite="lax",
                            max_age=86400 * 7)
        return {"nombre": row["nombre"], "rol": row["rol"], "username": row["username"], "modulos": modulos}
    except HTTPException:
        raise
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


class CambiarClaveBody(BaseModel):
    username: str
    actual: str
    nueva: str


@app.post("/auth/cambiar-clave")
def cambiar_clave(body: CambiarClaveBody):
    """El propio usuario cambia su contraseña (verificando la actual). SOLO se
    guarda el hash seguro; la contraseña NO se almacena legible (decisión de
    Natalia por seguridad)."""
    u = (body.username or "").lower().strip()
    if not u or not body.actual or not body.nueva:
        raise HTTPException(400, "Faltan datos")
    if len(body.nueva.strip()) < 4:
        raise HTTPException(400, "La nueva contraseña debe tener al menos 4 caracteres")
    with get_conn() as conn:
        cur = conn.cursor()
        cur.execute("SELECT password_hash, activo FROM usuarios WHERE username=%s", (u,))
        row = fetchone(cur)
        if not row or not row.get("activo") or not _verify_pw(body.actual, row["password_hash"]):
            raise HTTPException(401, "Usuario o contraseña actual incorrectos")
        cur.execute("UPDATE usuarios SET password_hash=%s WHERE username=%s",
                    (_hash_pw(body.nueva), u))
        conn.commit()
    return {"ok": True}


@app.post("/auth/logout")
def logout(request: Request, response: Response):
    token = request.cookies.get("boom_session")
    if token:
        _session_delete(token)
    response.delete_cookie("boom_session")
    return {"ok": True}


@app.get("/auth/me")
def me(request: Request):
    token = request.cookies.get("boom_session")
    user = _session_get(token)
    # Consultar el estado NO cuenta como actividad: solo verifica la inactividad.
    if user and _activity_expired(token):
        _session_delete(token)
        user = None
    if not user:
        raise HTTPException(401, "No autenticado")
    return user


@app.post("/auth/ping")
def auth_ping(request: Request):
    """El navegador llama a esto ante actividad real del usuario (throttled) para
    renovar el reloj de inactividad. Si ya venció, cierra la sesión."""
    token = request.cookies.get("boom_session")
    user = _session_get(token)
    if not user:
        return JSONResponse({"activo": False}, status_code=401)
    if _activity_expired(token):
        _session_delete(token)
        return JSONResponse({"activo": False}, status_code=401)
    _activity_touch(token)
    return {"activo": True}


# ── Gestión de usuarios ───────────────────────────────────────────────────────
@app.get("/api/usuarios")
def list_usuarios(request: Request):
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT id, username, nombre, rol, activo, creado_en, modulos FROM usuarios ORDER BY id")
            return fetchall(cur)
    except Exception as e:
        raise HTTPException(500, str(e))


@app.post("/api/usuarios", status_code=201)
def create_usuario(body: UsuarioCreate, request: Request):
    if body.rol not in ("admin", "comercial", "operaciones", "viewer"):
        raise HTTPException(400, "Rol inválido")
    if request.state.user["rol"] != "admin":
        raise HTTPException(403, "Solo administradores pueden crear usuarios")
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            modulos = body.modulos or []
            cur.execute(
                "INSERT INTO usuarios (username, nombre, password_hash, rol, modulos) VALUES (%s,%s,%s,%s,%s) RETURNING id",
                (body.username.lower().strip(), body.nombre, _hash_pw(body.password), body.rol, modulos)
            )
            row = fetchone(cur)
            return {"id": row["id"], "username": body.username.lower(), "nombre": body.nombre,
                    "rol": body.rol, "activo": True, "modulos": modulos}
    except Exception as e:
        if "unique" in str(e).lower():
            raise HTTPException(409, f'El usuario "{body.username}" ya existe')
        raise HTTPException(500, str(e))


@app.put("/api/usuarios/{uid}")
def update_usuario(uid: int, body: UsuarioUpdate, request: Request):
    if request.state.user["rol"] != "admin":
        raise HTTPException(403, "Solo administradores")
    sets, params = [], []
    if body.nombre   is not None: sets.append("nombre = %s");        params.append(body.nombre)
    if body.password is not None: sets.append("password_hash = %s"); params.append(_hash_pw(body.password))
    if body.rol      is not None:
        if body.rol not in ("admin", "comercial", "operaciones", "viewer"):
            raise HTTPException(400, "Rol inválido")
        sets.append("rol = %s"); params.append(body.rol)
    if body.activo   is not None: sets.append("activo = %s");        params.append(body.activo)
    if body.modulos  is not None: sets.append("modulos = %s");       params.append(body.modulos)
    if not sets:
        raise HTTPException(400, "Nada que actualizar")
    params.append(uid)
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute(f"UPDATE usuarios SET {', '.join(sets)} WHERE id = %s", params)
        return {"ok": True}
    except Exception as e:
        raise HTTPException(500, str(e))


@app.delete("/api/usuarios/{uid}")
def delete_usuario(uid: int, request: Request):
    if request.state.user["rol"] != "admin":
        raise HTTPException(403, "Solo administradores")
    if uid == request.state.user["id"]:
        raise HTTPException(400, "No puedes desactivar tu propia cuenta")
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("UPDATE usuarios SET activo = FALSE WHERE id = %s", (uid,))
        return {"ok": True}
    except Exception as e:
        raise HTTPException(500, str(e))


# ══════════════════════════════════════════════════════════════════════════════
# MÓDULO TI
# ══════════════════════════════════════════════════════════════════════════════

class AreaCreate(BaseModel):
    nombre: str
    descripcion: Optional[str] = ""
    icono: Optional[str] = "🏢"

class AreaUpdate(BaseModel):
    nombre: Optional[str] = None
    descripcion: Optional[str] = None
    icono: Optional[str] = None
    activo: Optional[bool] = None

MODULOS_DISPONIBLES = ["dashboard", "generar", "control", "aprobadas", "operaciones", "tarifario", "aprobar_presupuesto", "rentabilidad"]


def _require_admin(request: Request):
    if request.state.user["rol"] != "admin":
        raise HTTPException(403, "Solo administradores TI")


@app.get("/api/ti/estado")
def ti_estado(request: Request):
    _require_admin(request)
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT COUNT(*) AS total FROM ofertas")
            total_ofertas = fetchone(cur)["total"]
            cur.execute("SELECT COUNT(*) AS total FROM ofertas WHERE estado = 'APROBADO'")
            aprobadas = fetchone(cur)["total"]
            cur.execute("SELECT COUNT(*) AS total FROM usuarios WHERE activo = TRUE")
            usuarios_activos = fetchone(cur)["total"]
            cur.execute("SELECT COUNT(*) AS total FROM areas WHERE activo = TRUE")
            areas_activas = fetchone(cur)["total"]
        sesiones_activas = len(_sessions)
        return {
            "db": "ok",
            "sesiones_activas": sesiones_activas,
            "total_ofertas": total_ofertas,
            "ofertas_aprobadas": aprobadas,
            "usuarios_activos": usuarios_activos,
            "areas_activas": areas_activas,
            "sesiones": [
                {"nombre": v["nombre"], "rol": v["rol"]}
                for v in _sessions.values()
            ]
        }
    except Exception as e:
        return {"db": "error", "detalle": str(e)}


@app.get("/api/ti/areas")
def ti_list_areas(request: Request):
    _require_admin(request)
    with get_conn() as conn:
        cur = conn.cursor()
        cur.execute("SELECT * FROM areas ORDER BY id")
        areas = fetchall(cur)
        for a in areas:
            cur.execute("SELECT COUNT(*) AS n FROM usuarios WHERE area = %s AND activo = TRUE", (a["nombre"],))
            a["usuarios_count"] = fetchone(cur)["n"]
            cur.execute("SELECT modulo, activo FROM area_permisos WHERE area_id = %s", (a["id"],))
            permisos = {r["modulo"]: r["activo"] for r in fetchall(cur)}
            a["permisos"] = {m: permisos.get(m, True) for m in MODULOS_DISPONIBLES}
        return areas


@app.post("/api/ti/areas", status_code=201)
def ti_create_area(body: AreaCreate, request: Request):
    _require_admin(request)
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute(
                "INSERT INTO areas (nombre, descripcion, icono) VALUES (%s,%s,%s) RETURNING *",
                (body.nombre.strip(), body.descripcion or "", body.icono or "🏢")
            )
            area = fetchone(cur)
            for m in MODULOS_DISPONIBLES:
                cur.execute(
                    "INSERT INTO area_permisos (area_id, modulo, activo) VALUES (%s,%s,%s) ON CONFLICT DO NOTHING",
                    (area["id"], m, True)
                )
            area["permisos"] = {m: True for m in MODULOS_DISPONIBLES}
            area["usuarios_count"] = 0
            return area
    except Exception as e:
        if "unique" in str(e).lower():
            raise HTTPException(409, f'El área "{body.nombre}" ya existe')
        raise HTTPException(500, str(e))


@app.put("/api/ti/areas/{area_id}")
def ti_update_area(area_id: int, body: AreaUpdate, request: Request):
    _require_admin(request)
    sets, params = [], []
    if body.nombre      is not None: sets.append("nombre = %s");      params.append(body.nombre.strip())
    if body.descripcion is not None: sets.append("descripcion = %s"); params.append(body.descripcion)
    if body.icono       is not None: sets.append("icono = %s");       params.append(body.icono)
    if body.activo      is not None: sets.append("activo = %s");      params.append(body.activo)
    if not sets:
        raise HTTPException(400, "Nada que actualizar")
    params.append(area_id)
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute(f"UPDATE areas SET {', '.join(sets)} WHERE id = %s", params)
        return {"ok": True}
    except Exception as e:
        raise HTTPException(500, str(e))


@app.delete("/api/ti/areas/{area_id}")
def ti_delete_area(area_id: int, request: Request):
    _require_admin(request)
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT nombre FROM areas WHERE id = %s", (area_id,))
            row = fetchone(cur)
            if not row:
                raise HTTPException(404, "Área no encontrada")
            if row["nombre"] == "Comercial":
                raise HTTPException(400, "El área Comercial no se puede eliminar")
            cur.execute("UPDATE usuarios SET area = NULL WHERE area = %s", (row["nombre"],))
            cur.execute("DELETE FROM areas WHERE id = %s", (area_id,))
        return {"ok": True}
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(500, str(e))


@app.put("/api/ti/areas/{area_id}/permisos")
def ti_update_permisos(area_id: int, permisos: dict, request: Request):
    _require_admin(request)
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            for modulo, activo in permisos.items():
                if modulo in MODULOS_DISPONIBLES:
                    cur.execute("""
                        INSERT INTO area_permisos (area_id, modulo, activo)
                        VALUES (%s,%s,%s)
                        ON CONFLICT (area_id, modulo) DO UPDATE SET activo = EXCLUDED.activo
                    """, (area_id, modulo, bool(activo)))
        return {"ok": True}
    except Exception as e:
        raise HTTPException(500, str(e))


@app.put("/api/ti/usuarios/{uid}/area")
def ti_asignar_area(uid: int, body: dict, request: Request):
    _require_admin(request)
    area = body.get("area")
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("UPDATE usuarios SET area = %s WHERE id = %s", (area or None, uid))
        return {"ok": True}
    except Exception as e:
        raise HTTPException(500, str(e))


# ── Notificaciones ────────────────────────────────────────────────────────────
@app.get("/api/notificaciones")
def get_notificaciones(request: Request):
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("""
                SELECT n.*, o.pdf_data AS _pdf
                FROM notificaciones n
                LEFT JOIN ofertas o ON o.id = n.oferta_id
                ORDER BY n.created_at DESC LIMIT 100
            """)
            rows = fetchall(cur)
        # La ruta (origen → destino) y la descripción viven en el pdf_data de la oferta IA.
        for r in rows:
            pdf = r.pop("_pdf", None)
            if isinstance(pdf, str):
                try: pdf = json.loads(pdf)
                except Exception: pdf = {}
            pdf = pdf or {}
            if not r.get("origen"):
                r["origen"] = (pdf.get("origen") or "").strip()
            if not r.get("destino"):
                r["destino"] = (pdf.get("destino") or "").strip()
            r["descripcion"] = (pdf.get("descripcion") or "").strip()
        return rows
    except Exception as e:
        raise HTTPException(500, str(e))


# Fecha de corte del panel de alertas: solo se muestran como "notificación pendiente"
# las ofertas aceptadas DESDE esta fecha en adelante. Pedido de Natalia (2026-09-08):
# el módulo de OSI es nuevo, así que las ofertas aceptadas ANTES del 24-ago quedaban
# sonando como alertas viejas que nunca tendrán OSI. El corte arranca el conteo desde
# el 24/25 de agosto (cuando la operación empieza a llevar OSI). No borra datos.
_NOTIF_ALERTAS_DESDE = "2026-08-24"

@app.get("/api/notificaciones/pendientes")
def notificaciones_pendientes(request: Request):
    """FUENTE DE VERDAD del panel de alertas: TODA oferta ACEPTADA/notificada por la
    plataforma que AÚN NO tiene OSI creada. No depende de la tabla notificaciones ni
    de si una tarjeta fue 'leída' — así NUNCA se pierde una OSI pendiente. La tarjeta
    desaparece sola cuando se le crea la OSI. Origen/destino salen del pdf_data de la
    oferta (misma fuente que usaba el trigger de aceptación).
    Solo cuenta lo aceptado desde _NOTIF_ALERTAS_DESDE (ver nota arriba)."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("""
                SELECT o.id AS oferta_id,
                       o.num AS oferta_num,
                       o.cliente,
                       COALESCE(o.valor, 0) AS valor,
                       COALESCE(o.pdf_data->>'origen','') AS origen,
                       COALESCE(o.pdf_data->>'destino','') AS destino,
                       COALESCE(o.pdf_data->>'descripcion','') AS descripcion,
                       COALESCE(o.aceptada_fecha, o.created_at) AS created_at
                FROM ofertas o
                WHERE UPPER(COALESCE(o.respuesta,'')) = 'ACEPTADA'
                  AND NOT COALESCE(o.anulada, false)
                  AND NOT COALESCE(o.es_prueba, false)
                  AND NOT EXISTS (SELECT 1 FROM osi s WHERE s.oferta_id = o.id)
                  AND COALESCE(o.aceptada_fecha, o.created_at) >= %s
                ORDER BY COALESCE(o.aceptada_fecha, o.created_at) DESC NULLS LAST,
                         CAST(o.num AS INTEGER) DESC
            """, (_NOTIF_ALERTAS_DESDE,))
            rows = fetchall(cur)
        for r in rows:
            if r.get("created_at"):
                r["created_at"] = str(r["created_at"])
        return rows
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.get("/api/notificaciones/count")
def count_notificaciones(request: Request):
    """Cuenta las OSI PENDIENTES (ofertas aceptadas sin OSI) para la campana/badge.
    Se alinea con el panel de alertas (mismo criterio: aceptada y sin OSI)."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("""
                SELECT COUNT(*) AS total
                FROM ofertas o
                WHERE UPPER(COALESCE(o.respuesta,'')) = 'ACEPTADA'
                  AND NOT COALESCE(o.anulada, false)
                  AND NOT COALESCE(o.es_prueba, false)
                  AND NOT EXISTS (SELECT 1 FROM osi s WHERE s.oferta_id = o.id)
                  AND COALESCE(o.aceptada_fecha, o.created_at) >= %s
            """, (_NOTIF_ALERTAS_DESDE,))
            row = fetchone(cur)
            count = row["total"] if row else 0
            # La oferta aceptada-sin-OSI más reciente (para el sonido/aviso: saber QUÉ llegó)
            cur.execute("""
                SELECT o.id, o.num, o.cliente
                FROM ofertas o
                WHERE UPPER(COALESCE(o.respuesta,'')) = 'ACEPTADA'
                  AND NOT COALESCE(o.anulada, false)
                  AND NOT COALESCE(o.es_prueba, false)
                  AND NOT EXISTS (SELECT 1 FROM osi s WHERE s.oferta_id = o.id)
                  AND COALESCE(o.aceptada_fecha, o.created_at) >= %s
                ORDER BY o.id DESC LIMIT 1
            """, (_NOTIF_ALERTAS_DESDE,))
            last = fetchone(cur)
            return {
                "count": count,
                "latest_id": last["id"] if last else 0,
                "latest_num": (last["num"] if last else "") or "",
                "latest_cliente": (last["cliente"] if last else "") or "",
            }
    except Exception as e:
        raise HTTPException(500, str(e))


@app.patch("/api/notificaciones/{nid}/leer")
def marcar_leida(nid: int, request: Request):
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("UPDATE notificaciones SET leida = true WHERE id = %s", (nid,))
        return {"ok": True}
    except Exception as e:
        raise HTTPException(500, str(e))


@app.patch("/api/notificaciones/leer-todas")
def marcar_todas_leidas(request: Request):
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("UPDATE notificaciones SET leida = true")
        return {"ok": True}
    except Exception as e:
        raise HTTPException(500, str(e))


@app.post("/api/notificaciones/backfill-aceptadas-sin-osi")
def backfill_notificaciones(request: Request):
    """Crea la TARJETA de alerta (notificación pendiente) para toda oferta que ya
    está ACEPTADA/notificada por la plataforma y AÚN NO tiene OSI creada, pero que
    hoy no tiene tarjeta (p. ej. aceptadas por importación masiva, que no pasan por
    el PATCH que genera la tarjeta). Es IDEMPOTENTE: nunca duplica una tarjeta
    existente, no marca nada como leído ni borra nada. Solo agrega lo que falta.
    Origen/destino se leen del pdf_data de la oferta, igual que el trigger de
    aceptación."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("""
                INSERT INTO notificaciones (oferta_id, oferta_num, cliente, origen, destino, valor)
                SELECT o.id, o.num, o.cliente,
                       COALESCE(o.pdf_data->>'origen',''),
                       COALESCE(o.pdf_data->>'destino',''),
                       COALESCE(o.valor, 0)
                FROM ofertas o
                WHERE UPPER(COALESCE(o.respuesta,'')) = 'ACEPTADA'
                  AND NOT COALESCE(o.anulada, false)
                  AND NOT EXISTS (SELECT 1 FROM osi s WHERE s.oferta_id = o.id)
                  AND NOT EXISTS (SELECT 1 FROM notificaciones n WHERE n.oferta_id = o.id)
            """)
            creadas = cur.rowcount or 0
        return {"ok": True, "creadas": creadas}
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


# ══════════════════════════════════════════════════════════════════════════
# 🚛 EQUIPOS — catálogo (propios + subcontratos) del módulo Operaciones
# ══════════════════════════════════════════════════════════════════════════
class EquipoBody(BaseModel):
    placa: str = ""
    tipo: str = ""
    propiedad: str = "propio"
    tenedor: str = ""
    conductor: str = ""
    celular: str = ""
    estado: str = "DISPONIBLE"
    # Ficha de flota propia (Fase 1)
    codigo: str = ""
    categoria: str = ""
    marca: str = ""
    clase: str = ""
    config: str = ""
    ejes: str = ""
    ancho: str = ""
    largo: str = ""
    alto: str = ""
    capacidad: str = ""
    peso: str = ""
    descripcion: str = ""
    activo: bool = True


_EQUIPO_COLS = ("placa, tipo, propiedad, tenedor, conductor, celular, estado, "
                "codigo, categoria, marca, clase, config, ejes, ancho, largo, alto, "
                "capacidad, peso, descripcion, activo")


def _equipo_values(body: "EquipoBody"):
    return (body.placa.strip().upper(), body.tipo.strip(), body.propiedad.strip(),
            body.tenedor.strip(), body.conductor.strip(), body.celular.strip(),
            body.estado.strip(), body.codigo.strip().upper(), body.categoria.strip().upper(),
            body.marca.strip().upper(), body.clase.strip(), body.config.strip().upper(),
            body.ejes.strip(), body.ancho.strip(), body.largo.strip(), body.alto.strip(),
            body.capacidad.strip(), body.peso.strip(), body.descripcion.strip(), bool(body.activo))


@app.get("/api/equipos")
def listar_equipos(request: Request):
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("""
                SELECT id, %s
                FROM equipos ORDER BY categoria, codigo, placa
            """ % _EQUIPO_COLS)
            cols = [d[0] for d in cur.description]
            return [dict(zip(cols, r)) for r in cur.fetchall()]
    except Exception as e:
        raise HTTPException(500, str(e))


@app.post("/api/equipos")
def crear_equipo(body: EquipoBody, request: Request):
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            ph = ",".join(["%s"] * 20)
            cur.execute("INSERT INTO equipos (%s) VALUES (%s) RETURNING id" % (_EQUIPO_COLS, ph),
                        _equipo_values(body))
            new_id = fetchone(cur)["id"]
        return {"ok": True, "id": new_id}
    except Exception as e:
        raise HTTPException(500, str(e))


@app.put("/api/equipos/{eid}")
def actualizar_equipo(eid: int, body: EquipoBody, request: Request):
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            sets = ",".join("%s=%%s" % c.strip() for c in _EQUIPO_COLS.split(","))
            cur.execute("UPDATE equipos SET %s WHERE id=%%s" % sets, _equipo_values(body) + (eid,))
        return {"ok": True}
    except Exception as e:
        raise HTTPException(500, str(e))


@app.delete("/api/equipos/{eid}")
def eliminar_equipo(eid: int, request: Request):
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("DELETE FROM equipos WHERE id=%s", (eid,))
        return {"ok": True}
    except Exception as e:
        raise HTTPException(500, str(e))


# ══════════════════════════════════════════════════════════════════════════
# 📋 OSI — creación manual por el líder (formato real O26XXX)
# ══════════════════════════════════════════════════════════════════════════
class CrearOSIBody(BaseModel):
    oferta_id: int = 0
    oferta_num: str = ""
    cliente: str = ""
    nit: str = ""
    solicitante: str = ""
    contacto_reporte_det: dict = {}
    contacto_cargue_det: dict = {}
    contacto_descargue_det: dict = {}
    lider: str = ""
    tipo_operacion: str = ""
    tipo_carga: str = ""
    tipo_carga_otro: str = ""
    especificacion: str = ""
    origen: str = ""
    destino: str = ""
    lugar_cargue: str = ""
    lugar_descargue: str = ""
    fecha_inicio: str = ""
    hora_servicio: str = ""
    fecha_final: str = ""
    equipo: str = ""
    equipos_asignados: list = []
    operadores: list = []
    conductor: str = ""
    auxiliares: str = ""
    placa: str = ""
    req_sup: bool = False
    req_hse: bool = False
    req_otro: str = ""
    escoltas: str = ""
    dim_ancho: str = ""
    dim_alto: str = ""
    dim_largo: str = ""
    dim_voladizo: str = ""
    dim_peso: str = ""
    via_tipo: str = ""
    via_obstruccion: bool = False
    packing_list: str = ""
    valor: int = 0
    observaciones: str = ""


def _proximo_numero_osi(cur) -> str:
    """Genera el próximo consecutivo con el formato real O26XXX.
    Continúa desde el último real del Excel (O26276)."""
    cur.execute("SELECT numero_osi FROM osi WHERE numero_osi ~ '^O26[0-9]+$'")
    maxn = 276  # piso: último real cargado en el Excel de Proyectos
    for r in cur.fetchall():
        try:
            n = int(r[0][3:])   # después de 'O26'
            if n > maxn:
                maxn = n
        except Exception:
            pass
    return f"O26{str(maxn + 1).zfill(3)}"


@app.post("/api/osi/crear")
def crear_osi(body: CrearOSIBody, request: Request):
    try:
        # 🔒 SEGURIDAD: una OSI no puede nacer sin los datos clave. Operaciones debe
        # saber QUÉ mueve (equipo), DESDE/HACIA dónde, para QUIÉN y quién LIDERA.
        _faltan = []
        if not (body.cliente or "").strip():  _faltan.append("cliente")
        if not (body.origen or "").strip():   _faltan.append("origen")
        if not (body.destino or "").strip():  _faltan.append("destino")
        if not (body.lider or "").strip():    _faltan.append("líder")
        if not (body.equipo or "").strip():   _faltan.append("equipo")
        if _faltan:
            raise HTTPException(400, "Faltan datos obligatorios para crear la OSI: " +
                                     ", ".join(_faltan))
        with get_conn() as conn:
            cur = conn.cursor()
            # Candado de sesión: si dos líderes generan OSI al mismo tiempo, el
            # segundo espera a que el primero termine y toma el siguiente número.
            # Así nunca chocan ni sale error de "número duplicado".
            cur.execute("SELECT pg_advisory_xact_lock(720261)")
            numero_osi = _proximo_numero_osi(cur)
            def _d(v):
                v = (v or "").strip()
                return v or None
            # El VALOR de la OSI se lee directo de la oferta en la base de datos
            # (no del dato que viaja por pantalla), para que sea la base exacta
            # de rentabilidad. Si por algo no se encuentra, usa el valor enviado.
            valor_osi = int(body.valor or 0)
            if body.oferta_id:
                cur.execute("SELECT valor FROM ofertas WHERE id=%s", (body.oferta_id,))
                _vr = fetchone(cur)
                if _vr and _vr.get("valor") is not None:
                    valor_osi = int(_vr["valor"] or 0)
            cur.execute("""
                INSERT INTO osi (numero_osi, oferta_id, oferta_num, responsable, equipo,
                                 cliente, origen, destino, valor, estado,
                                 fecha_despacho, conductor, placa, observaciones)
                VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                RETURNING id
            """, (numero_osi, body.oferta_id or None, body.oferta_num.strip(),
                  body.lider.strip(), body.equipo.strip(), body.cliente.strip(),
                  body.origen.strip(), body.destino.strip(), valor_osi,
                  'Por ejecutar', _d(body.fecha_inicio), body.conductor.strip(),
                  body.placa.strip().upper(),
                  # Guardamos el detalle operativo en observaciones (mañana se
                  # detallan columnas propias si hace falta).
                  json.dumps({
                      "nit": body.nit, "solicitante": body.solicitante,
                      "contacto_reporte": body.contacto_reporte_det,
                      "contacto_cargue": body.contacto_cargue_det,
                      "contacto_descargue": body.contacto_descargue_det,
                      "tipo_operacion": body.tipo_operacion,
                      "tipo_carga": body.tipo_carga,
                      "tipo_carga_otro": body.tipo_carga_otro,
                      "equipos_asignados": body.equipos_asignados,
                      "operadores": body.operadores,
                      "auxiliares": body.auxiliares,
                      "especificacion": body.especificacion,
                      "lugar_cargue": body.lugar_cargue,
                      "lugar_descargue": body.lugar_descargue,
                      "hora_servicio": body.hora_servicio,
                      "fecha_final": body.fecha_final,
                      "req_sup": body.req_sup,
                      "req_hse": body.req_hse,
                      "req_otro": body.req_otro,
                      "escoltas": body.escoltas,
                      "dimensiones": {
                          "ancho": body.dim_ancho, "alto": body.dim_alto,
                          "largo": body.dim_largo, "voladizo": body.dim_voladizo,
                          "peso": body.dim_peso,
                      },
                      "via_tipo": body.via_tipo,
                      "via_obstruccion": body.via_obstruccion,
                      "packing_list": body.packing_list,
                      "observaciones": body.observaciones,
                  }, ensure_ascii=False)))
            new_id = fetchone(cur)["id"]
            # Al crear la OSI, marca la alerta de esa oferta como leída
            if body.oferta_id:
                cur.execute("UPDATE notificaciones SET leida = true WHERE oferta_id=%s",
                            (body.oferta_id,))
                # La oferta casada arranca su seguimiento en 'Por ejecutar'.
                _sync_oferta_desde_osi(cur, body.oferta_id)
        return {"ok": True, "id": new_id, "numero_osi": numero_osi}
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(500, str(e))


@app.get("/api/ofertas/{oferta_id}/osi-prefill")
def osi_prefill(oferta_id: int, request: Request):
    """Datos de la oferta para pre-llenar el formulario de OSI:
    solicitante = comercial que la realizó, tipo, y equipo ofertado."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT realizada, tipo, cliente, pdf_data FROM ofertas WHERE id=%s", (oferta_id,))
            row = fetchone(cur)
            if not row:
                return {"solicitante": "", "tipo": "", "equipo": "", "equipos": [],
                        "origen": "", "destino": "", "descripcion": "", "lider": ""}
            pdf = row.get("pdf_data")
            if isinstance(pdf, str):
                try: pdf = json.loads(pdf)
                except Exception: pdf = {}
            pdf = pdf or {}
            # Equipo ofertado: texto resumido + lista estructurada (para sugerir líneas)
            equipos_det = []
            for e in (pdf.get("equipos") or []):
                nombre = (e.get("equipo") or "").strip()
                if not nombre:
                    continue
                cfg = (e.get("config") or "").strip()
                equipos_det.append({"equipo": nombre, "config": cfg, "cant": e.get("cant") or 1})
            equipo = "; ".join(e["equipo"] + (" " + e["config"] if e["config"] else "") for e in equipos_det)
            # Líder sugerido según el cliente (catálogo Líder↔Cliente)
            lider = _lider_por_cliente(cur, row.get("cliente"))
        return {
            "solicitante": row.get("realizada") or "",
            "tipo": row.get("tipo") or "",
            "equipo": equipo,
            "equipos": equipos_det,
            "origen": (pdf.get("origen") or "").strip(),
            "destino": (pdf.get("destino") or "").strip(),
            "descripcion": (pdf.get("descripcion") or "").strip(),
            "lider": lider,
        }
    except Exception as e:
        raise HTTPException(500, str(e))


@app.get("/api/osi/proximo-numero")
def osi_proximo_numero(request: Request):
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            return {"numero_osi": _proximo_numero_osi(cur)}
    except Exception as e:
        raise HTTPException(500, str(e))


class LiderClienteBody(BaseModel):
    cliente_key: str = ""
    lider: str = ""


@app.get("/api/osi/lideres-clientes")
def lideres_clientes():
    """Catálogo Líder ↔ Cliente (para gestión/visualización)."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT cliente_key, lider FROM lider_cliente ORDER BY lider, cliente_key")
            return fetchall(cur)
    except Exception as e:
        raise HTTPException(500, str(e))


@app.post("/api/osi/lideres-clientes")
def lideres_clientes_upsert(body: LiderClienteBody):
    """Agrega o reasigna qué líder atiende a un cliente (upsert por cliente_key)."""
    k = (body.cliente_key or "").strip()
    lider = (body.lider or "").strip()
    if not k or not lider:
        raise HTTPException(400, "Falta cliente o líder")
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute(
                "INSERT INTO lider_cliente (cliente_key, lider) VALUES (%s,%s) "
                "ON CONFLICT (cliente_key) DO UPDATE SET lider = EXCLUDED.lider",
                (k, lider))
        return {"ok": True}
    except Exception as e:
        raise HTTPException(500, str(e))


# ── Catálogo Líder ↔ Cliente: autosugerir el líder de la OSI según el cliente ──
def _norm_key(s):
    """Normaliza para comparar clientes: sin tildes, espacios colapsados, MAYÚSCULA."""
    import unicodedata
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", s).strip().upper()


def _lider_por_cliente(cur, cliente):
    """Devuelve el líder de Operaciones asignado a ese cliente (o '' si no hay).
    Empareja por token completo (evita falsos positivos de siglas cortas) y, si
    varias claves calzan, prefiere la más larga (ej. 'SION GLOBAL' > 'GLOBAL')."""
    c = _norm_key(cliente)
    if not c:
        return ""
    cur.execute("SELECT cliente_key, lider FROM lider_cliente")
    best, best_len = "", 0
    for row in cur.fetchall():
        k = _norm_key(row[0])
        if not k:
            continue
        hit = (c == k or c.startswith(k + " ") or
               re.search(r"(?<![A-Z0-9])" + re.escape(k) + r"(?![A-Z0-9])", c))
        if hit and len(k) > best_len:
            best, best_len = row[1], len(k)
    return best or ""


# Estados operativos que Operaciones puede poner en una OSI (mismo idioma que el
# "seguimiento" de la oferta). 'Facturada' NO está aquí: ese lo pone Comercial.
_OSI_ESTADOS_OPS = ["Por ejecutar", "En ejecución", "Ejecutado", "Cancelado"]


def _sync_oferta_desde_osi(cur, oferta_id):
    """Recalcula el 'seguimiento' de la oferta a partir del estado de TODAS sus OSI.
    Reglas acordadas con Natalia (2026-09-05):
      · En ejecución  → si AL MENOS UNA OSI está en ejecución.
      · Ejecutado     → SOLO cuando TODAS las OSI no-canceladas están ejecutadas.
      · Cancelado     → si TODAS sus OSI están canceladas.
      · Por ejecutar  → mientras queden viajes pendientes.
    NUNCA pisa 'Facturada' (ese estado es de Comercial/Facturación)."""
    if not oferta_id:
        return
    cur.execute("SELECT seguimiento FROM ofertas WHERE id=%s", (oferta_id,))
    row = fetchone(cur)
    if not row:
        return
    if _norm_key(row.get("seguimiento")) == "FACTURADA":
        return  # Comercial es dueño de este estado
    cur.execute("SELECT estado FROM osi WHERE oferta_id=%s", (oferta_id,))
    estados = [_norm_key(r.get("estado")) for r in (fetchall(cur) or [])]
    if not estados:
        return
    no_cancel = [e for e in estados if e not in ("CANCELADO", "CANCELADA")]
    if not no_cancel:
        nuevo = "Cancelado"
    elif any(e in ("EN EJECUCION", "EN EJECUCIÓN") for e in no_cancel):
        nuevo = "En ejecución"
    elif all(e == "EJECUTADO" for e in no_cancel):
        nuevo = "Ejecutado"
    else:
        nuevo = "Por ejecutar"
    cur.execute("UPDATE ofertas SET seguimiento=%s WHERE id=%s", (nuevo, oferta_id))


# ══ Integración con el PANEL DE OPERACIÓN (tracking/despacho, Cloudflare) ═══════
# Acordado con Natalia (2026-12-10):
#   · Toda oferta que PASA a ACEPTADA se envía al Panel → aparece en su tablero
#     "Salidas – Por ejecutar" (estilo aeropuerto). Los contratos recurrentes no
#     son ofertas, así que no viajan.
#   · Tracking (Yilliam) escribe la OSI en el Panel y despacha. El Panel nos avisa
#     (OSI, en_ejecucion, ejecutado, cancelado) y aquí se guarda como una OSI más
#     de la tabla `osi`, que ya mueve sola el seguimiento de la oferta
#     (_sync_oferta_desde_osi). Comercial ya no cambia esos estados a mano.
# Configuración (variables de Railway; sin ellas la integración queda apagada):
#   PANEL_URL          p. ej. https://panel-rastreo.xxx.workers.dev
#   INTEGRACION_CLAVE  secreto compartido con el Panel (≥ 24 caracteres)
# Los envíos van por una "bandeja de salida" (panel_envios): si el Panel no
# responde, se reintenta solo cada minuto; nada se pierde.
_PANEL_ESTADOS = {
    "por_ejecutar": "Por ejecutar",
    "en_ejecucion": "En ejecución",
    "ejecutado":    "Ejecutado",
    "cancelado":    "Cancelado",
}


def _panel_clave():
    c = (os.environ.get("INTEGRACION_CLAVE") or "").strip()
    return c if len(c) >= 24 else ""


def _panel_encolar(cur, oferta_id, accion="aceptada"):
    """Deja en la bandeja de salida el aviso de una oferta para el Panel.
    Se llama dentro de la misma transacción del cambio. Nunca lanza error."""
    try:
        cur.execute("SELECT * FROM ofertas WHERE id=%s", (oferta_id,))
        row = fetchone(cur)
        if not row or not row.get("num") or row.get("es_prueba"):
            return
        pdf = row.get("pdf_data")
        if isinstance(pdf, str):
            try: pdf = json.loads(pdf)
            except Exception: pdf = {}
        pdf = pdf or {}
        origen, destino = _origen_destino(row, pdf)
        num = str(row.get("num") or "")
        num_fmt = num[:2] + "-" + num[2:] if len(num) > 2 and "-" not in num else num
        fa = row.get("aceptada_fecha")
        payload = {
            "oferta": num_fmt,
            "accion": accion,
            "cliente": row.get("cliente") or "",
            "descripcion": (pdf.get("descripcion") or row.get("general") or "").strip(),
            # En la oferta la carga va dentro de la descripción; el equipo ofertado
            # sale de las líneas de equipos del generador (si las hay).
            "carga": (pdf.get("carga") or "").strip(),
            "equipos": "; ".join(
                (str(e.get("equipo") or "").strip() + (" " + str(e.get("config") or "").strip() if e.get("config") else "")
                 + (f" x{e.get('cant')}" if e.get("cant") and str(e.get("cant")) != "1" else ""))
                for e in (pdf.get("equipos") if isinstance(pdf.get("equipos"), list) else [])
                if isinstance(e, dict) and str(e.get("equipo") or "").strip()),
            "origen": origen or "",
            "destino": destino or "",
            "fecha_aceptada": (fa.date().isoformat() if hasattr(fa, "date") else str(fa or "")[:10]) or date.today().isoformat(),
            "valor": int(row.get("valor_aprobado") or 0) or int(row.get("valor") or 0),
            "moneda": row.get("moneda") or "COP",
            "comercial": row.get("realizada") or "",
            "unidad": row.get("unidad") or "",
        }
        if accion == "facturada":
            payload["factura"] = (row.get("no_factura") or "").strip()
            payload["valor_facturado"] = int(row.get("valor_facturado") or 0)
        cur.execute("INSERT INTO panel_envios (oferta_num, accion, payload) VALUES (%s,%s,%s)",
                    (num_fmt, accion, json.dumps(payload, ensure_ascii=False, default=str)))
    except Exception as e:
        print(f"[PANEL] No se pudo encolar la oferta {oferta_id}: {e}")


def _panel_enviar_pendientes(limite=20):
    """Manda al Panel lo que esté en la bandeja de salida. Reintenta con espera
    creciente; después de 50 intentos deja de insistir (la fila queda guardada)."""
    url = (os.environ.get("PANEL_URL") or "").strip().rstrip("/")
    # Acepta la dirección base del Panel o la ruta completa (.../api/integracion/ofertas).
    if url.endswith("/api/integracion/ofertas"):
        url = url[: -len("/api/integracion/ofertas")]
    clave = _panel_clave()
    if not url or not clave:
        return 0
    import urllib.request
    enviados = 0
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("""SELECT id, payload FROM panel_envios
                           WHERE enviado IS NULL AND intentos < 50
                             AND (proximo IS NULL OR proximo <= now())
                           ORDER BY id LIMIT %s""", (limite,))
            filas = fetchall(cur) or []
        for f in filas:
            pl = f["payload"]
            data = (pl if isinstance(pl, str) else json.dumps(pl, ensure_ascii=False)).encode("utf-8")
            err = None
            try:
                req = urllib.request.Request(url + "/api/integracion/ofertas", data=data, method="POST",
                                             headers={"Content-Type": "application/json",
                                                      "X-Integracion-Clave": clave,
                                                      # Cloudflare bloquea el agente "Python-urllib" (error 1010 → 403).
                                                      "User-Agent": "BOOM-ControlOfertas/1.0"})
                with urllib.request.urlopen(req, timeout=15) as resp:
                    rta = json.loads(resp.read().decode("utf-8") or "{}")
                if not rta.get("ok"):
                    err = str(rta.get("error") or "respuesta sin ok")[:300]
            except Exception as e:
                err = str(e)[:300]
            with get_conn() as conn:
                cur = conn.cursor()
                if err is None:
                    cur.execute("UPDATE panel_envios SET enviado=now(), intentos=intentos+1, ultimo_error=NULL WHERE id=%s", (f["id"],))
                    enviados += 1
                else:
                    cur.execute("""UPDATE panel_envios SET intentos=intentos+1, ultimo_error=%s,
                                   proximo = now() + make_interval(mins => LEAST(60, 1 + intentos * 2))
                                   WHERE id=%s""", (err, f["id"]))
    except Exception as e:
        print(f"[PANEL] Error enviando la bandeja de salida: {e}")
    return enviados


# Aviso "facturada" al Panel (Natalia 2026-12-18): apenas una oferta enviada al
# Panel tiene factura (en la oferta o en Vulcano), se le avisa para que la quite
# de su tablero. APAGADO hasta que Carlos confirme que el Panel entiende
# accion="facturada" (si no, podría tomarlo como una oferta nueva). Al encenderlo
# se ponen al día solas todas las ya facturadas (se revisa el estado, no el evento).
PANEL_AVISA_FACTURADA = False


def _panel_encolar_facturadas(limite=50):
    if not PANEL_AVISA_FACTURADA:
        return 0
    n = 0
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("""
                SELECT o.id, o.num, o.valor_facturado, o.no_factura FROM ofertas o
                WHERE EXISTS (SELECT 1 FROM panel_envios e WHERE e.oferta_num = LEFT(o.num,2) || '-' || SUBSTRING(o.num FROM 3)
                                AND e.accion = 'aceptada' AND e.enviado IS NOT NULL)
                  AND NOT EXISTS (SELECT 1 FROM panel_envios e WHERE e.oferta_num = LEFT(o.num,2) || '-' || SUBSTRING(o.num FROM 3)
                                AND e.accion = 'facturada')
                  AND (COALESCE(o.valor_facturado,0) > 0 OR COALESCE(TRIM(o.no_factura),'') <> ''
                       OR EXISTS (SELECT 1 FROM vulcano_facturas v WHERE v.excluida = false
                            AND REPLACE(COALESCE(v.oferta_ref,''),' ','')
                                ~ ('(^|[^0-9])' || LEFT(o.num,2) || '-' || SUBSTRING(o.num FROM 3) || '([^0-9]|$)')))
                ORDER BY o.id LIMIT %s""", (limite,))
            filas = fetchall(cur) or []
            for f in filas:
                _panel_encolar(cur, f["id"], "facturada")
                n += 1
    except Exception as e:
        print(f"[PANEL] No se pudieron encolar facturadas: {e}")
    return n


def _panel_loop():
    import time
    while True:
        try:
            _panel_encolar_facturadas()
            _panel_enviar_pendientes()
        except Exception as e:
            print(f"[PANEL] {e}")
        time.sleep(60)


class PanelAvisoBody(BaseModel):
    # El Panel manda null en osi/detalle cuando no hay; los avisos pueden llegar
    # repetidos (reintentos): es idempotente, solo se registra lo que cambia.
    oferta: Optional[str] = ""
    osi: Optional[str] = ""
    estado: Optional[str] = ""
    servicio_id: Optional[str] = ""
    fecha: Optional[str] = ""
    detalle: Optional[str] = ""


@app.post("/api/integracion/panel")
def integracion_panel(body: PanelAvisoBody, request: Request):
    """Aviso del Panel de Operación: OSI escrita / en ejecución / ejecutado /
    cancelado. Se protege con la clave compartida (no usa sesión)."""
    import hmac
    clave = _panel_clave()
    if not clave:
        raise HTTPException(503, "Integración con el Panel no configurada")
    if not hmac.compare_digest(request.headers.get("X-Integracion-Clave", "").encode("utf-8"), clave.encode("utf-8")):
        raise HTTPException(401, "Clave de integración inválida")
    estado = _PANEL_ESTADOS.get((body.estado or "").strip().lower())
    sid = (body.servicio_id or "").strip()[:64]
    num = re.sub(r"[^0-9]", "", body.oferta or "")
    if not estado or not sid or not num:
        raise HTTPException(400, "Faltan oferta, servicio_id o estado válido")
    osi_num = (body.osi or "").strip()[:40]
    with get_conn() as conn:
        cur = conn.cursor()
        cur.execute("SELECT id, num, cliente, valor, valor_aprobado, pdf_data, general FROM ofertas "
                    "WHERE num=%s AND COALESCE(anulada,false)=false", (num,))
        of = fetchone(cur)
        if not of:
            raise HTTPException(404, "Oferta no encontrada")
        cur.execute("SELECT id, numero_osi, estado FROM osi WHERE panel_servicio_id=%s", (sid,))
        ex = fetchone(cur)
        # Sin OSI escrita todavía en el Panel: número provisional (se cambia
        # solo cuando Yilliam la escriba).
        numero = osi_num or ("PANEL-" + sid[:20])
        cur.execute("SELECT id FROM osi WHERE numero_osi=%s AND COALESCE(panel_servicio_id,'')<>%s", (numero, sid))
        if fetchone(cur):
            numero = numero + " (" + sid[:8] + ")"   # el número ya lo usa otra OSI
        pdf = of.get("pdf_data")
        if isinstance(pdf, str):
            try: pdf = json.loads(pdf)
            except Exception: pdf = {}
        origen, destino = _origen_destino(of, pdf or {})
        if ex:
            cur.execute("UPDATE osi SET numero_osi=%s, estado=%s, oferta_id=%s, oferta_num=%s WHERE id=%s",
                        (numero, estado, of["id"], of["num"], ex["id"]))
            cambio = (ex.get("estado") != estado) or (ex.get("numero_osi") != numero)
        else:
            cur.execute("""INSERT INTO osi (numero_osi, oferta_id, oferta_num, responsable, cliente,
                                            origen, destino, valor, estado, panel_servicio_id, observaciones)
                           VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)""",
                        (numero, of["id"], of["num"], "Panel de Operación", of.get("cliente") or "",
                         origen or "", destino or "", int(of.get("valor_aprobado") or 0) or int(of.get("valor") or 0),
                         estado, sid, json.dumps({"fuente": "Panel de Operación"}, ensure_ascii=False)))
            cambio = True
        cur.execute("SELECT seguimiento FROM ofertas WHERE id=%s", (of["id"],))
        antes = (fetchone(cur) or {}).get("seguimiento")
        _sync_oferta_desde_osi(cur, of["id"])
        cur.execute("SELECT seguimiento FROM ofertas WHERE id=%s", (of["id"],))
        despues = (fetchone(cur) or {}).get("seguimiento")
        if cambio or antes != despues:
            cur.execute("""INSERT INTO oferta_historial (oferta_id, oferta_num, campo, valor_ant, valor_nuevo, usuario)
                           VALUES (%s,%s,'Panel de Operación',%s,%s,'Panel de Operación')""",
                        (of["id"], of["num"], f"seguimiento {antes or '—'}",
                         f"OSI {osi_num or '(sin escribir)'} · {estado} → seguimiento {despues or '—'}"
                         + (f" · {body.detalle[:200]}" if body.detalle else "")))
        cur.execute("UPDATE notificaciones SET leida = true WHERE oferta_id=%s", (of["id"],))
    return {"ok": True}


@app.get("/api/integracion/panel/estado")
def integracion_panel_estado(request: Request):
    """Para revisar la conexión: configuración y bandeja de salida (solo lectura)."""
    with get_conn() as conn:
        cur = conn.cursor()
        cur.execute("""SELECT COUNT(*) FILTER (WHERE enviado IS NOT NULL) AS enviados,
                              COUNT(*) FILTER (WHERE enviado IS NULL AND intentos < 50) AS pendientes,
                              COUNT(*) FILTER (WHERE enviado IS NULL AND intentos >= 50) AS fallidos
                       FROM panel_envios""")
        r = fetchone(cur) or {}
        cur.execute("SELECT oferta_num, accion, intentos, ultimo_error, creado, enviado FROM panel_envios ORDER BY id DESC LIMIT 15")
        ult = fetchall(cur) or []
    return {"configurado": bool((os.environ.get("PANEL_URL") or "").strip() and _panel_clave()),
            **{k: int(v or 0) for k, v in r.items()}, "ultimos": ult}


# ── Copiloto IA de OSI: llega con la OSI casi lista desde la oferta aceptada ───
# Equipo de OPERACIONES = quienes crean OSI y son los "líderes de proyecto".
# (El equipo COMERCIAL —Boris, Willington, Natalia— hace ofertas, NO es líder de OSI.)
_OPS_LIDERES = ["Sergio Pérez", "Yilliam Ibarra", "Yennifer Balza", "Roberto Romero", "Carlos Navarro"]

OSI_COPILOTO_PROMPT = """Eres el COPILOTO de Operaciones de BOOM Logistics Colombia. Ayudas a
Natalia a crear una OSI (Orden de Servicio Interna) a partir de una oferta ACEPTADA, de forma
rápida. Respondes SIEMPRE en español, breve y cálido (1-3 oraciones).

TU TRABAJO:
1. Con los datos de la oferta y la flota disponible, PROPÓN los campos de la OSI que puedas deducir.
2. En una frase dile a Natalia qué dejaste listo y pregúntale SOLO lo que falta.
3. Los 5 datos OBLIGATORIOS para poder crear la OSI son: CLIENTE, RUTA (origen y destino),
   FECHAS (inicio y fin), EQUIPO y LÍDER. Enumera en una lista corta cuáles de esos 5 aún faltan.

REGLAS DURAS:
- NUNCA inventes placas. Solo puedes sugerir una placa si aparece EXACTA en la lista de FLOTA
  DISPONIBLE. Si ninguna calza con el equipo ofertado, deja el equipo vacío y pídeselo a Natalia.
- NUNCA inventes fechas. Solo llénalas si Natalia las dio en su mensaje.
- El LÍDER de proyecto es SIEMPRE alguien del EQUIPO DE OPERACIONES (te doy la lista). NUNCA pongas
  al comercial/solicitante de la oferta como líder. Si Natalia no dijo quién, deja "lider" vacío y
  pregúntale cuál de Operaciones lo lidera.
- tipo_carga = CARGA_EXTRADIMENSIONADA solo si la carga claramente excede medidas normales
  (sobredimensión, piezas/medidas grandes, izaje de piezas grandes). Si no, CARGA_GENERAL o CONTENEDOR.
- No borres ni contradigas datos que ya estén correctos en los CAMPOS ACTUALES; solo completa o corrige.

FORMATO DE RESPUESTA:
1. Primero tu mensaje conversacional a Natalia.
2. Al FINAL incluye SIEMPRE este bloque con los campos propuestos (incluye SOLO los que tengas con
   confianza; omite los que no sepas):

<<<DATOS>>>
{"tipo_operacion":"TRANSPORTE|IZAJE|SERVICIO|ALQUILER|MIXTO","origen":"","destino":"","lugar_cargue":"","lugar_descargue":"","especificacion":"","tipo_carga":"CARGA_GENERAL|CONTENEDOR|CARGA_EXTRADIMENSIONADA|OTROS","tipo_carga_otro":"","lider":"","fecha_inicio":"YYYY-MM-DD","fecha_final":"YYYY-MM-DD","hora_servicio":"HH:MM","tracto_placa":"","trailer_placa":"","operadores":[],"auxiliares":"","escoltas":"","observaciones":""}
<<<FIN>>>
"""


class OSICopilotoBody(BaseModel):
    oferta_id: int = 0
    mensaje: str = ""
    actuales: dict = {}
    historial: list = []


@app.post("/api/osi/copiloto")
def osi_copiloto(body: OSICopilotoBody):
    """El copiloto lee la oferta aceptada + la flota disponible y propone los campos
    de la OSI ya rellenos, preguntando solo lo que falte. Reusa el motor de IA."""
    if not ANTHROPIC_OK or not ANTHROPIC_API_KEY:
        raise HTTPException(503, "IA no configurada")
    try:
        oferta = {}
        flota = []
        with get_conn() as conn:
            cur = conn.cursor()
            if body.oferta_id:
                cur.execute("SELECT num, cliente, tipo, realizada, valor, pdf_data "
                            "FROM ofertas WHERE id=%s", (body.oferta_id,))
                r = fetchone(cur)
                if r:
                    pdf = r.get("pdf_data")
                    if isinstance(pdf, str):
                        try: pdf = json.loads(pdf)
                        except Exception: pdf = {}
                    pdf = pdf or {}
                    equipos_of = "; ".join(e.get("equipo", "") for e in (pdf.get("equipos") or []) if e.get("equipo"))
                    oferta = {
                        "num": r.get("num"), "cliente": r.get("cliente"),
                        "tipo": r.get("tipo"), "comercial": r.get("realizada"),
                        "valor": r.get("valor"),
                        "origen": (pdf.get("origen") or "").strip(),
                        "destino": (pdf.get("destino") or "").strip(),
                        "descripcion": (pdf.get("descripcion") or "").strip(),
                        "equipo_ofertado": equipos_of,
                    }
            # Líder asignado a este cliente (catálogo Líder↔Cliente)
            lider_sug = _lider_por_cliente(cur, (oferta.get("cliente") or (body.actuales or {}).get("cliente")))
            # Flota disponible (placas reales) para sugerir equipo sin inventar
            cur.execute("SELECT categoria, codigo, placa, marca, clase FROM equipos "
                        "WHERE activo IS NOT FALSE ORDER BY categoria, codigo")
            for e in fetchall(cur):
                placa = (e.get("placa") or e.get("codigo") or "").strip()
                if placa:
                    extra = " ".join(x for x in [e.get("categoria"), e.get("marca"), e.get("clase")] if x)
                    flota.append(f"{placa} ({extra.strip()})")
        contexto = (
            "OFERTA ACEPTADA:\n" + json.dumps(oferta, ensure_ascii=False) +
            "\n\nCAMPOS ACTUALES DE LA OSI (ya llenos, no los borres):\n" +
            json.dumps(body.actuales or {}, ensure_ascii=False) +
            "\n\nFLOTA DISPONIBLE (placas reales, NO inventes otras):\n" +
            ("; ".join(flota[:120]) or "(sin flota cargada)") +
            "\n\nEQUIPO DE OPERACIONES (el LÍDER debe ser uno de estos, NUNCA el comercial):\n" +
            "; ".join(_OPS_LIDERES) +
            ("\n\nLÍDER ASIGNADO A ESTE CLIENTE (úsalo salvo que Natalia indique otro): " + lider_sug
             if lider_sug else "") +
            "\n\nMENSAJE DE NATALIA:\n" +
            (body.mensaje or "(sin mensaje — solo pre-llena lo que puedas de la oferta)")
        )
        msgs = []
        for h in (body.historial or [])[-6:]:
            if isinstance(h, dict) and h.get("role") in ("user", "assistant") and h.get("content"):
                msgs.append({"role": h["role"], "content": str(h["content"])[:4000]})
        msgs.append({"role": "user", "content": contexto})
        client = _anthropic_client()
        message = client.messages.create(
            model="claude-haiku-4-5-20251001",
            max_tokens=1200,
            system=OSI_COPILOTO_PROMPT,
            messages=msgs,
        )
        raw = (message.content[0].text or "").strip()
        fields = None
        reply = raw
        s = raw.find("<<<DATOS>>>")
        e2 = raw.find("<<<FIN>>>")
        if s != -1 and e2 != -1:
            reply = raw[:s].strip()
            try:
                fields = json.loads(raw[s + len("<<<DATOS>>>"):e2].strip())
            except Exception:
                fields = None
        return {"reply": reply, "fields": fields, "oferta": oferta, "lider_sugerido": lider_sug}
    except HTTPException:
        raise
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.get("/api/clientes_contrato")
def get_clientes_contrato():
    """Clientes con CONTRATO (facturación recurrente/mensual, no por oferta suelta).
    El panel de Control de Aprobadas los trata aparte: NO se marcan como
    'sin facturar' porque su facturación va por el contrato, no por cada oferta."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute(
                "SELECT nit, razon_social, nombre_corto FROM clientes_contrato "
                "WHERE activo IS NOT FALSE ORDER BY razon_social")
            return fetchall(cur)
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.get("/api/operaciones/aceptadas")
def operaciones_aceptadas(request: Request):
    """Todas las ofertas ACEPTADAS, para que Operaciones sepa lo que se ha
    notificado/ganado a la fecha. Ordenadas de la más reciente a la más antigua."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("""
                SELECT num, fecha, cliente, tipo, valor, mes_aceptado,
                       seguimiento, no_factura, valor_facturado
                FROM ofertas
                WHERE UPPER(respuesta) = 'ACEPTADA'
                  AND NOT COALESCE(anulada, false)
                ORDER BY fecha DESC NULLS LAST, CAST(num AS INTEGER) DESC
            """)
            filas = fetchall(cur)
        for f in filas:
            if f.get("fecha"):
                f["fecha"] = str(f["fecha"])
        return filas
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


# ── OSI ───────────────────────────────────────────────────────────────────────
class OSIUpdate(BaseModel):
    responsable:    Optional[str] = None
    equipo:         Optional[str] = None
    estado:         Optional[str] = None
    notas:          Optional[str] = None
    fecha:          Optional[str] = None
    fecha_despacho: Optional[str] = None
    conductor:      Optional[str] = None
    placa:          Optional[str] = None
    observaciones:  Optional[str] = None


@app.get("/api/osi")
def get_osi(request: Request):
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT o.*, p.estado AS presu_estado "
                        "FROM osi o LEFT JOIN presupuesto_osi p ON p.osi_id = o.id "
                        "ORDER BY o.created_at DESC")
            rows = fetchall(cur)
        # Desglosa el detalle operativo guardado como JSON en 'observaciones'
        # para que la tabla pueda mostrar tipo de operación y especificación.
        for r in rows:
            det = r.get("observaciones")
            if isinstance(det, str):
                try: det = json.loads(det)
                except Exception: det = {}
            det = det or {}
            r["tipo_operacion"] = det.get("tipo_operacion") or ""
            r["tipo_carga"] = det.get("tipo_carga") or ""
            r["equipos_asignados"] = det.get("equipos_asignados") or []
            r["operadores"] = det.get("operadores") or []
            r["auxiliares"] = det.get("auxiliares") or ""
            r["escoltas"] = det.get("escoltas") or ""
            r["req_sup"] = bool(det.get("req_sup"))
            r["req_hse"] = bool(det.get("req_hse"))
            r["req_otro"] = det.get("req_otro") or ""
            r["contacto_reporte"] = det.get("contacto_reporte") or {}
            r["contacto_cargue"] = det.get("contacto_cargue") or {}
            r["contacto_descargue"] = det.get("contacto_descargue") or {}
            r["fecha_final"] = det.get("fecha_final") or ""
            r["especificacion"] = det.get("especificacion") or ""
            r["solicitante"] = det.get("solicitante") or ""
        return rows
    except Exception as e:
        raise HTTPException(500, str(e))


@app.patch("/api/osi/{osi_id}")
def update_osi(osi_id: int, body: OSIUpdate, request: Request):
    try:
        fields = {k: v for k, v in body.dict().items() if v is not None}
        if not fields:
            raise HTTPException(400, "Sin campos")
        set_clause = ", ".join(f"{k} = %s" for k in fields)
        values = list(fields.values()) + [osi_id]
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute(f"UPDATE osi SET {set_clause} WHERE id = %s RETURNING *", values)
            row = fetchone(cur)
            if not row:
                raise HTTPException(404, "OSI no encontrada")
            # Si cambió el estado, sincroniza el 'seguimiento' de la oferta casada.
            if "estado" in fields and row.get("oferta_id"):
                _sync_oferta_desde_osi(cur, row["oferta_id"])
            return row
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(500, str(e))


# ── Presupuesto por OSI (módulo Rentabilidad) ────────────────────────────────
def _require_modulo(request: Request, *mods):
    """Devuelve el usuario si es admin o tiene alguno de los módulos indicados;
    si no, lanza 403. Se usa para separar quién ENVÍA (Proyectos/operaciones) de
    quién APRUEBA (Boris/aprobar_presupuesto) los presupuestos. La rentabilidad
    posterior (Jorge) usa su propio módulo 'rentabilidad'."""
    u = getattr(request.state, "user", None) or {}
    if u.get("rol") == "admin":
        return u
    umods = u.get("modulos") or []
    if any(m in umods for m in mods):
        return u
    raise HTTPException(403, "No tienes permiso para esta acción")


def _presu_actor(u: dict) -> str:
    return (u.get("nombre") or u.get("username") or "—").strip()


@app.get("/api/presupuesto/config")
def presupuesto_config_get(request: Request):
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT * FROM presupuesto_config WHERE id=1")
            row = fetchone(cur)
        if not row:
            return {"precio_galon": 11000, "rend_cargado": 5.5, "rend_vacio": 8.0, "valor_viatico": 100000}
        return {
            "precio_galon": int(row.get("precio_galon") or 11000),
            "rend_cargado": float(row.get("rend_cargado") or 5.5),
            "rend_vacio": float(row.get("rend_vacio") or 8.0),
            "valor_viatico": int(row.get("valor_viatico") or 100000),
        }
    except Exception as e:
        raise HTTPException(500, str(e))


@app.post("/api/presupuesto/config")
def presupuesto_config_set(body: dict, request: Request):
    try:
        pg = int(body.get("precio_galon") or 11000)
        rc = float(body.get("rend_cargado") or 5.5)
        rv = float(body.get("rend_vacio") or 8.0)
        vv = int(body.get("valor_viatico") or 100000)
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute(
                "UPDATE presupuesto_config SET precio_galon=%s, rend_cargado=%s, "
                "rend_vacio=%s, valor_viatico=%s, updated_at=now() WHERE id=1",
                (pg, rc, rv, vv))
        return {"ok": True, "precio_galon": pg, "rend_cargado": rc, "rend_vacio": rv, "valor_viatico": vv}
    except Exception as e:
        raise HTTPException(500, str(e))


def _presu_row_public(row: dict) -> dict:
    """Arma el dict de salida de un presupuesto, con utilidad/margen calculados."""
    fact = int(row.get("facturacion_esperada") or 0)
    tot = int(row.get("total_estimado") or 0)
    util = fact - tot
    margen = round(util / fact * 100, 1) if fact > 0 else None
    return {
        "osi_id": row.get("osi_id"),
        "numero_osi": row.get("numero_osi"),
        "oferta_num": row.get("oferta_num"),
        "cliente": row.get("cliente"),
        "facturacion_esperada": fact,
        "total_estimado": tot,
        "utilidad": util,
        "margen": margen,
        "en_perdida": util < 0,
        "estado": (row.get("estado") or "BORRADOR"),
        "justificacion": row.get("justificacion") or "",
        "enviado_por": row.get("enviado_por") or "",
        "enviado_at": row.get("enviado_at"),
        "aprobado_por": row.get("aprobado_por") or "",
        "aprobado_at": row.get("aprobado_at"),
        "comentario_aprob": row.get("comentario_aprob") or "",
    }


@app.get("/api/presupuesto/pendientes")
def presupuesto_pendientes(request: Request):
    """Bandeja de aprobación de Boris: presupuestos ENVIADOS esperando decisión.
    Ordena los que van en pérdida primero (para que salten a la vista)."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT * FROM presupuesto_osi WHERE estado='ENVIADO' "
                        "ORDER BY enviado_at DESC NULLS LAST")
            rows = fetchall(cur)
        out = [_presu_row_public(r) for r in rows]
        out.sort(key=lambda x: (0 if x["en_perdida"] else 1))
        return out
    except Exception as e:
        raise HTTPException(500, str(e))


@app.get("/api/presupuesto/pendientes/count")
def presupuesto_pendientes_count(request: Request):
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT COUNT(*) AS total FROM presupuesto_osi WHERE estado='ENVIADO'")
            row = fetchone(cur)
        return {"count": int((row or {}).get("total") or 0)}
    except Exception as e:
        raise HTTPException(500, str(e))


@app.get("/api/presupuesto/aprobados")
def presupuesto_aprobados(request: Request):
    """Historial de decisiones de Boris: presupuestos ya APROBADOS (y RECHAZADOS).
    Se muestra debajo de la bandeja: Oferta, OSI, Cliente, Valor facturado,
    Valor del presupuesto y el estado (APROBADO/RECHAZADO)."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT * FROM presupuesto_osi "
                        "WHERE estado IN ('APROBADO','RECHAZADO') "
                        "ORDER BY aprobado_at DESC NULLS LAST")
            rows = fetchall(cur)
        return [_presu_row_public(r) for r in rows]
    except Exception as e:
        raise HTTPException(500, str(e))


@app.get("/api/presupuesto/{osi_id}")
def presupuesto_get(osi_id: int, request: Request):
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT * FROM presupuesto_osi WHERE osi_id=%s", (osi_id,))
            row = fetchone(cur)
        if not row:
            return {"existe": False}
        datos = row.get("datos")
        if isinstance(datos, str):
            try: datos = json.loads(datos)
            except Exception: datos = {}
        out = _presu_row_public(row)
        out["existe"] = True
        out["osi_id"] = osi_id
        out["total_real"] = int(row.get("total_real") or 0)
        out["datos"] = datos or {}
        return out
    except Exception as e:
        raise HTTPException(500, str(e))


@app.post("/api/presupuesto/guardar")
def presupuesto_guardar(body: dict, request: Request):
    try:
        osi_id = body.get("osi_id")
        if not osi_id:
            raise HTTPException(400, "Falta osi_id")
        numero_osi = (body.get("numero_osi") or "").strip()
        oferta_num = (body.get("oferta_num") or "").strip()
        cliente = (body.get("cliente") or "").strip()
        fact = int(body.get("facturacion_esperada") or 0)
        tot_est = int(body.get("total_estimado") or 0)
        tot_real = int(body.get("total_real") or 0)
        datos = json.dumps(body.get("datos") or {}, ensure_ascii=False)
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute(
                "INSERT INTO presupuesto_osi (osi_id, numero_osi, oferta_num, cliente, "
                "facturacion_esperada, total_estimado, total_real, datos) "
                "VALUES (%s,%s,%s,%s,%s,%s,%s,%s) "
                "ON CONFLICT (osi_id) DO UPDATE SET numero_osi=EXCLUDED.numero_osi, "
                "oferta_num=EXCLUDED.oferta_num, cliente=EXCLUDED.cliente, "
                "facturacion_esperada=EXCLUDED.facturacion_esperada, "
                "total_estimado=EXCLUDED.total_estimado, total_real=EXCLUDED.total_real, "
                "datos=EXCLUDED.datos, updated_at=now()",
                (osi_id, numero_osi, oferta_num, cliente, fact, tot_est, tot_real, datos))
        return {"ok": True}
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(500, str(e))


@app.post("/api/presupuesto/{osi_id}/enviar")
def presupuesto_enviar(osi_id: int, body: dict, request: Request):
    """Proyectos manda el presupuesto a aprobación de Boris. Si va en pérdida
    (utilidad < 0) exige una justificación. Solo desde BORRADOR o RECHAZADO."""
    u = _require_modulo(request, "operaciones")
    try:
        justif = (body.get("justificacion") or "").strip()
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT * FROM presupuesto_osi WHERE osi_id=%s", (osi_id,))
            row = fetchone(cur)
            if not row:
                raise HTTPException(404, "Primero guarda el presupuesto de esta OSI.")
            estado = (row.get("estado") or "BORRADOR")
            if estado not in ("BORRADOR", "RECHAZADO"):
                raise HTTPException(400, f"El presupuesto ya está {estado}.")
            fact = int(row.get("facturacion_esperada") or 0)
            tot = int(row.get("total_estimado") or 0)
            if (fact - tot) < 0 and not justif:
                raise HTTPException(400, "El presupuesto va en pérdida: escribe una justificación para enviarlo.")
            cur.execute(
                "UPDATE presupuesto_osi SET estado='ENVIADO', enviado_por=%s, "
                "enviado_at=now(), justificacion=%s, aprobado_por=NULL, "
                "aprobado_at=NULL, comentario_aprob=NULL, updated_at=now() WHERE osi_id=%s",
                (_presu_actor(u), justif, osi_id))
        return {"ok": True, "estado": "ENVIADO"}
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(500, str(e))


@app.post("/api/presupuesto/{osi_id}/aprobar")
def presupuesto_aprobar(osi_id: int, body: dict, request: Request):
    """Boris aprueba el presupuesto (queda firmado con su nombre y fecha)."""
    u = _require_modulo(request, "aprobar_presupuesto")
    try:
        coment = (body.get("comentario") or "").strip()
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT estado FROM presupuesto_osi WHERE osi_id=%s", (osi_id,))
            row = fetchone(cur)
            if not row:
                raise HTTPException(404, "Presupuesto no encontrado.")
            if (row.get("estado") or "") != "ENVIADO":
                raise HTTPException(400, "Solo se puede aprobar un presupuesto ENVIADO.")
            cur.execute(
                "UPDATE presupuesto_osi SET estado='APROBADO', aprobado_por=%s, "
                "aprobado_at=now(), comentario_aprob=%s, updated_at=now() WHERE osi_id=%s",
                (_presu_actor(u), coment, osi_id))
        return {"ok": True, "estado": "APROBADO"}
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(500, str(e))


@app.post("/api/presupuesto/{osi_id}/rechazar")
def presupuesto_rechazar(osi_id: int, body: dict, request: Request):
    """Boris rechaza el presupuesto con un comentario. Vuelve a Proyectos para
    corregir y reenviar. El comentario es obligatorio (dice qué ajustar)."""
    u = _require_modulo(request, "aprobar_presupuesto")
    try:
        coment = (body.get("comentario") or "").strip()
        if not coment:
            raise HTTPException(400, "Escribe un comentario indicando qué se debe ajustar.")
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT estado FROM presupuesto_osi WHERE osi_id=%s", (osi_id,))
            row = fetchone(cur)
            if not row:
                raise HTTPException(404, "Presupuesto no encontrado.")
            if (row.get("estado") or "") != "ENVIADO":
                raise HTTPException(400, "Solo se puede rechazar un presupuesto ENVIADO.")
            cur.execute(
                "UPDATE presupuesto_osi SET estado='RECHAZADO', aprobado_por=%s, "
                "aprobado_at=now(), comentario_aprob=%s, updated_at=now() WHERE osi_id=%s",
                (_presu_actor(u), coment, osi_id))
        return {"ok": True, "estado": "RECHAZADO"}
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(500, str(e))


# ── Feature 4: Historial de cambios ──────────────────────────────────────────
@app.get("/api/ofertas/{oferta_id}/historial")
def get_oferta_historial(oferta_id: int):
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute(
                "SELECT * FROM oferta_historial WHERE oferta_id = %s ORDER BY created_at DESC",
                (oferta_id,)
            )
            return fetchall(cur)
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


# ── Catálogo maestro de clientes (fuente única para generar ofertas) ──────────
@app.get("/api/clientes/catalogo")
def get_clientes_catalogo():
    """Lista oficial de clientes para el selector del generador de ofertas."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("""
                SELECT id, nombre_corto, razon_social, nit
                FROM clientes
                WHERE activo = TRUE
                ORDER BY nombre_corto
            """)
            return fetchall(cur)
    except Exception as e:
        raise HTTPException(500, str(e))


@app.post("/api/clientes", status_code=201)
def create_cliente(body: ClienteCreate):
    """Registra un cliente nuevo en el catálogo oficial (nombre corto + datos
    oficiales). Bloquea duplicados sin importar mayúsculas/espacios."""
    nombre = re.sub(r"\s+", " ", (body.nombre_corto or "").strip()).upper()
    if not nombre:
        raise HTTPException(400, "El nombre del cliente es obligatorio")
    razon = ((body.razon_social or "").strip() or None)
    if razon:
        razon = razon.upper()
    nit   = (body.nit or "").strip() or None
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            # ¿Ya existe (ignorando mayúsculas/espacios)?
            cur.execute(
                "SELECT nombre_corto FROM clientes WHERE lower(nombre_corto) = lower(%s)",
                (nombre,),
            )
            ya = fetchone(cur)
            if ya:
                raise HTTPException(409, f'El cliente "{ya["nombre_corto"]}" ya existe en el catálogo')
            cur.execute(
                "INSERT INTO clientes (nombre_corto, razon_social, nit) VALUES (%s,%s,%s) RETURNING id",
                (nombre, razon, nit),
            )
            row = fetchone(cur)
            return {"id": row["id"], "nombre_corto": nombre, "razon_social": razon, "nit": nit}
    except HTTPException:
        raise
    except Exception as e:
        if "unique" in str(e).lower() or "duplicate" in str(e).lower():
            raise HTTPException(409, f'El cliente "{nombre}" ya existe')
        raise HTTPException(500, str(e))


@app.put("/api/clientes/{cid}")
def update_cliente(cid: int, body: ClienteUpdate):
    """Edita un cliente del catálogo. Si cambia el NOMBRE CORTO, el cambio se
    propaga a TODAS las ofertas y tablas para que nada quede desligado
    (auditoría 'cero errores'). NIT y razón social se pueden completar aquí."""
    TABLAS = ["ofertas", "contratos", "facturacion_cat", "notificaciones", "ofertas_2025", "osi"]
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT id, nombre_corto FROM clientes WHERE id = %s", (cid,))
            actual = fetchone(cur)
            if not actual:
                raise HTTPException(404, "Cliente no encontrado")
            viejo = actual["nombre_corto"]

            sets, params = [], []
            nuevo_nombre = None
            if body.nombre_corto is not None:
                nuevo_nombre = re.sub(r"\s+", " ", body.nombre_corto.strip()).upper()
                if not nuevo_nombre:
                    raise HTTPException(400, "El nombre del cliente no puede quedar vacío")
                # ¿Choca con OTRO cliente distinto?
                cur.execute(
                    "SELECT id FROM clientes WHERE lower(nombre_corto) = lower(%s) AND id <> %s",
                    (nuevo_nombre, cid),
                )
                if fetchone(cur):
                    raise HTTPException(409, f'Ya existe otro cliente llamado "{nuevo_nombre}"')
                sets.append("nombre_corto = %s"); params.append(nuevo_nombre)
            if body.razon_social is not None:
                sets.append("razon_social = %s"); params.append((body.razon_social.strip() or None) and body.razon_social.strip().upper())
            if body.nit is not None:
                sets.append("nit = %s"); params.append(body.nit.strip() or None)
            if not sets:
                raise HTTPException(400, "Nada que actualizar")

            params.append(cid)
            cur.execute(f"UPDATE clientes SET {', '.join(sets)} WHERE id = %s", params)

            # Propaga el cambio de nombre a todas las tablas.
            filas_afectadas = 0
            if nuevo_nombre and nuevo_nombre != viejo:
                for t in TABLAS:
                    cur.execute(f"UPDATE {t} SET cliente = %s WHERE cliente = %s", (nuevo_nombre, viejo))
                    filas_afectadas += cur.rowcount
            return {"ok": True, "nombre_anterior": viejo, "nombre_nuevo": nuevo_nombre or viejo,
                    "ofertas_actualizadas": filas_afectadas}
    except HTTPException:
        raise
    except Exception as e:
        if "unique" in str(e).lower() or "duplicate" in str(e).lower():
            raise HTTPException(409, "Ese nombre de cliente ya existe")
        raise HTTPException(500, str(e))


# ── Facturación VULCANO: importador y conciliación ────────────────────────────
# Natalia factura en VULCANO (sistema externo) y descarga un Excel. Aquí lo
# importa a la tabla espejo 'vulcano_facturas', marca las facturas que NO cuentan
# ("excluidas") y la app muestra el total real conciliado contra contabilidad.

# Encabezados esperados del Excel de Vulcano (posición 1-based). Se detectan por
# nombre de columna (flexible), con estas posiciones como respaldo.
_VULCANO_COLS = {
    "factura": 1, "fecha": 2, "anio": 3, "mes": 4, "estado": 6,
    "nit": 7, "cliente": 8, "subtotal": 9, "total": 14,
    "valor_pagado": 17, "saldo": 18,
}
# Facturas que contabilidad marcó para NO incluir en el total (las "amarillas").
# Se pre-marcan como excluidas al importar para dejar el total real de una vez.
_VULCANO_EXCLUIDAS_DEFAULT = {
    "BLCE3761", "BLCE3768", "BLCE3773", "BLCE3823", "BLCE3824",
    "BLCE3825", "BLCE3882", "BLCE3883", "BLCE3884",
    "BLCE3578",  # TRANSELCA (enero) — Natalia pidió excluirla siempre
}


def _vul_num(x):
    """Convierte a entero seguro (None/strings/formulas -> 0)."""
    if isinstance(x, bool):
        return 0
    if isinstance(x, (int, float)):
        return int(round(x))
    return 0


def _vul_str(x):
    if x is None:
        return None
    s = str(x).strip()
    return s or None


def _vulcano_fix_cliente(cli):
    """Correcciones fijas de nombre de cliente al importar (typos de la fuente Vulcano).
    Así, aunque el Excel traiga el nombre mal, en la app entra corregido."""
    if cli and "ROTRASHEVI" in cli.upper():
        return "ROTRASVEHI S.A.S."
    return cli


def _app_total_facturado(cur):
    """Total facturado en la app (misma lógica que /api/facturacion/resumen)."""
    cur.execute("SELECT COALESCE(SUM(valor_facturado),0) FROM ofertas "
                "WHERE UPPER(respuesta)='ACEPTADA'")
    fact_2026 = cur.fetchone()[0] or 0
    cur.execute("SELECT COALESCE(SUM(valor_facturado),0) FROM ofertas_2025")
    f2025_num = cur.fetchone()[0] or 0
    cur.execute("SELECT categoria, COALESCE(SUM(valor_facturado),0) "
                "FROM facturacion_cat GROUP BY categoria")
    cat = {r[0]: (r[1] or 0) for r in cur.fetchall()}
    contratos = int(cat.get("CONTRATO", 0))
    ano_pasado = int(cat.get("2025_ANO_PASADO", 0))
    otros = int(cat.get("OTROS", 0))
    return int(fact_2026) + int(f2025_num) + ano_pasado + contratos + otros


def _vulcano_aplicar_a_ofertas(cur):
    """Auto-facturado: cruza vulcano_facturas (NO excluidas) contra las ofertas por su
    número (columna 'Oferta No.') y llena valor_facturado + no_factura + fecha_facturacion.
    Si el facturado cubre el valor de la oferta -> la CIERRA (seguimiento='Facturada').
    Parcial (facturado < valor) -> actualiza el facturado pero NO cierra (queda 🟡 con saldo).
    Objetivo (pedido de Natalia): al cargar el Excel todo se llena y cierra solo, sin trabajo manual.
    Usa MAX(actual, suma Vulcano) para no bajar un facturado ya registrado ni romper la conciliación."""
    cur.execute("""
        SELECT oferta_ref, factura, subtotal, fecha
        FROM vulcano_facturas
        WHERE NOT excluida AND oferta_ref IS NOT NULL AND TRIM(oferta_ref) <> ''
    """)
    por_of = {}   # num26 -> {"suma": int, "facturas": set, "fecha": date|None}
    for oref, factura, subtotal, fecha in cur.fetchall():
        nums = set("26" + m.zfill(4) for m in re.findall(r"26-?(\d{3,4})", str(oref)))
        # Solo auto-atribuir facturas de UNA sola oferta. Las multi-oferta (una factura
        # que cubre varias ofertas) NO se reparten aquí para no inflar el facturado:
        # esas van por el detalle de la hoja "Ofertas Aprobadas" (que ya trae el split).
        if len(nums) != 1:
            continue
        num = next(iter(nums))
        d = por_of.setdefault(num, {"suma": 0, "facturas": set(), "fecha": None})
        d["suma"] += int(subtotal or 0)
        if factura:
            d["facturas"].add(str(factura).strip())
        if fecha and (d["fecha"] is None or fecha > d["fecha"]):
            d["fecha"] = fecha

    n_fact = n_cierre = 0
    for num, d in por_of.items():
        cur.execute(
            "SELECT valor AS valor, COALESCE(valor_facturado,0) AS vf, "
            "UPPER(COALESCE(seguimiento,'')) AS seg "
            "FROM ofertas WHERE num=%s AND UPPER(respuesta)='ACEPTADA'", (num,))
        row = fetchone(cur)
        if not row:
            continue
        valor = int(row["valor"] or 0)
        vf_prev = int(row["vf"] or 0)
        seg = row["seg"] or ""
        facturado = max(vf_prev, int(d["suma"]))
        nofact = ", ".join(sorted(d["facturas"]))[:250] or None
        completa = valor > 0 and facturado >= valor - 1000
        cancelada = "CANCEL" in seg
        if completa and not cancelada:
            cur.execute(
                "UPDATE ofertas SET valor_facturado=%s, no_factura=%s, "
                "fecha_facturacion=%s, seguimiento='Facturada' WHERE num=%s",
                (facturado, nofact, d["fecha"], num))
            n_cierre += 1
        else:
            # Parcial (o cancelada): actualiza el facturado, NO toca el seguimiento.
            cur.execute(
                "UPDATE ofertas SET valor_facturado=%s, no_factura=%s, "
                "fecha_facturacion=%s WHERE num=%s",
                (facturado, nofact, d["fecha"], num))
        n_fact += 1
    return {"ofertas_afectadas": n_fact, "ofertas_cerradas": n_cierre}


# NIT oficial de GECOLSA (razón social "GENERAL DE EQUIPOS DE COLOMBIA SA").
_GECOLSA_NIT = "860002576"

def _vulcano_marcar_gecolsa(cur):
    """REGLA DURA (Natalia 2026-09-08): una oferta es GECOLSA *únicamente* cuando la
    facturación de Vulcano salió a "GENERAL DE EQUIPOS DE COLOMBIA SA" (NIT 860002576).
    La descripción de la oferta NO decide; la factura sí. Esto evita el error de confundir
    ofertas de SOE 360 (que mencionan a GECOLSA en el texto) con ofertas de GECOLSA.
    Corre en cada importación de Vulcano: toma las facturas NO excluidas con ese NIT,
    saca su N° de oferta y pone cliente='GECOLSA'. Es idempotente (solo toca las que
    aún no están en GECOLSA)."""
    cur.execute("""
        SELECT oferta_ref FROM vulcano_facturas
        WHERE NOT excluida AND nit = %s
          AND oferta_ref IS NOT NULL AND TRIM(oferta_ref) <> ''
    """, (_GECOLSA_NIT,))
    nums = set()
    for (oref,) in cur.fetchall():
        for m in re.findall(r"26-?(\d{3,4})", str(oref)):
            nums.add("26" + m.zfill(4))
    n = 0
    for num in nums:
        cur.execute(
            "UPDATE ofertas SET cliente='GECOLSA' WHERE num=%s AND cliente <> 'GECOLSA'",
            (num,))
        n += cur.rowcount or 0
    return {"ofertas_gecolsa": n, "nums": sorted(nums)}


# Meses en español para mover una oferta al bloque 'FACTURADO <mes>' de la Proyección.
_MESES_ES = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO",
             "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"]

def _bucket_estado(e):
    """Normaliza el ESTADO DEL PROYECTO al bloque de la proyección."""
    e = (e or "").strip().upper().replace("Ó", "O").replace("Í", "I")
    if e.startswith("FACTURADO"): return "FACTURADO"
    if e.startswith("EN EJECUCION"): return "EN EJECUCION"
    if e == "EJECUTADO": return "EJECUTADO"
    if e == "POR EJECUTAR": return "POR EJECUTAR"
    if e == "CANCELADO": return "CANCELADO"
    return "OTRO"


def _parse_aprobadas(contenido: bytes):
    """Lee la hoja 'Ofertas Aprobadas' del Excel diario de Natalia y devuelve las
    filas normalizadas para la tabla `facturas` (la proyección)."""
    from openpyxl import load_workbook
    try:
        wb = load_workbook(BytesIO(contenido), data_only=True, read_only=True)
    except Exception as e:
        raise HTTPException(400, f"No se pudo leer el Excel: {e}")
    ws = None
    for nombre in wb.sheetnames:
        if nombre.strip().lower().startswith("ofertas aprobadas"):
            ws = wb[nombre]; break
    if ws is None:
        raise HTTPException(400, "No encontré la hoja 'Ofertas Aprobadas' en el archivo.")
    filas = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        def _g(i): return row[i] if len(row) > i else None
        num_raw = _g(1); cliente = _g(2); valor = _g(6); estado = _g(7)
        if all(x is None for x in (num_raw, cliente, valor, estado)):
            continue
        num = re.sub(r"\D", "", str(num_raw or ""))
        try: v = int(float(valor or 0))
        except Exception: v = 0
        filas.append({
            "oferta_num": num or None,
            "ref_original": (str(num_raw).strip() if num_raw is not None else None),
            "mes": (str(_g(0)).strip().upper() if _g(0) else None),
            "cliente": _canon_cliente(str(cliente).strip()) if cliente else None,
            "descripcion": (str(_g(3)).strip() if _g(3) else None),
            "origen": (str(_g(4)).strip() if _g(4) else None),
            "destino": (str(_g(5)).strip() if _g(5) else None),
            "valor": v,
            "estado_proyecto": (str(estado).strip().upper() if estado else None),
            "responsable": (str(_g(10)).strip() if _g(10) else None),
            "no_factura": (str(_g(11)).strip() if _g(11) else (str(_g(9)).strip() if _g(9) else None)),
        })
    return filas


def _resumen_buckets(filas):
    from collections import defaultdict
    agg = defaultdict(lambda: {"valor": 0, "n": 0})
    for f in filas:
        b = _bucket_estado(f.get("estado_proyecto"))
        agg[b]["valor"] += int(f.get("valor") or 0); agg[b]["n"] += 1
    return {k: v for k, v in agg.items()}


def _parse_facturacion(contenido: bytes):
    """Lee la hoja 'Facturación' del MISMO libro (facturas reales de Vulcano) y la
    devuelve en el formato que usa la importación de Vulcano. Si no está, [].
    Columnas: Factura · Fecha · Mes · estado · NIT · Cliente · Subtotal · Oferta No.
    (el encabezado suele ir en la fila 2)."""
    from openpyxl import load_workbook
    try:
        wb = load_workbook(BytesIO(contenido), data_only=True, read_only=True)
    except Exception:
        return []
    ws = None
    for nombre in wb.sheetnames:
        if "factur" in nombre.lower():
            ws = wb[nombre]; break
    if ws is None:
        return []
    # Encabezado = la fila cuya primera celda dice 'Factura'.
    hdr = None
    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=6, values_only=True), start=1):
        if row and row[0] and str(row[0]).strip().lower() == "factura":
            hdr = i; break
    if hdr is None:
        hdr = 2
    filas = []
    for row in ws.iter_rows(min_row=hdr + 1, values_only=True):
        def _g(i): return row[i] if len(row) > i else None
        fac = _g(0)
        if not fac:
            continue
        fs = str(fac).strip()
        if not fs.upper().startswith("BLCE"):
            continue
        fecha = _g(1); anio = None
        try: anio = int(fecha.year) if hasattr(fecha, "year") else None
        except Exception: anio = None
        try: sub = int(round(float(_g(6) or 0)))
        except Exception: sub = 0
        cli = _g(5)
        filas.append({
            "factura": fs,
            "fecha": (fecha if hasattr(fecha, "year") else None),
            "mes": (str(_g(2)).strip().upper() if _g(2) else None),
            "anio": anio,
            "estado": (str(_g(3)).strip() if _g(3) else None),
            "nit": (re.sub(r"\D", "", str(_g(4))) if _g(4) else None),
            "cliente": _vulcano_fix_cliente(_canon_cliente(str(cli).strip())) if cli else None,
            "subtotal": sub, "total": sub, "valor_pagado": 0, "saldo": 0,
            "oferta_ref": (str(_g(7)).strip() if _g(7) else None),
        })
    return filas


def _clase_por_ref(ref):
    """Clasifica una factura por su N° de oferta (columna 'Oferta No.'):
    26-xxxx -> '2026', 25-xxxx -> '2025', cualquier otra cosa (CONTRATO, texto,
    vacío) -> None = 'Contratos y otros'. Así las facturas con oferta real NO caen
    en el bloque de contratos."""
    s = str(ref or "")
    if re.search(r"26-?\d{3,4}", s):
        return "2026"
    if re.search(r"25-?\d{3,4}", s):
        return "2025"
    return None


def _upsert_facturacion(cur, facs):
    """UPSERT de facturas por número (misma lógica que el import de Vulcano):
    conserva la exclusión manual y pre-excluye las de la lista por defecto.
    Clasifica cada factura por su N° de oferta (2026 / 2025 / contratos)."""
    nuevas = actualizadas = 0
    for f in facs:
        clase = _clase_por_ref(f.get("oferta_ref"))
        cur.execute("SELECT excluida FROM vulcano_facturas WHERE factura=%s", (f["factura"],))
        prev = fetchone(cur)
        if prev is None:
            excluida = f["factura"] in _VULCANO_EXCLUIDAS_DEFAULT
            cur.execute("""
                INSERT INTO vulcano_facturas
                    (factura, fecha, mes, anio, estado, nit, cliente,
                     subtotal, total, valor_pagado, saldo, excluida, oferta_ref, clase)
                VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
            """, (f["factura"], f["fecha"], f["mes"], f["anio"], f["estado"],
                  f["nit"], f["cliente"], f["subtotal"], f["total"],
                  f["valor_pagado"], f["saldo"], excluida, f.get("oferta_ref"), clase))
            nuevas += 1
        else:
            cur.execute("""
                UPDATE vulcano_facturas SET
                    fecha=%s, mes=%s, anio=%s, estado=%s, nit=%s, cliente=%s,
                    subtotal=%s, total=%s, oferta_ref=COALESCE(%s, oferta_ref),
                    clase=COALESCE(%s, clase), importado_at=now()
                WHERE factura=%s
            """, (f["fecha"], f["mes"], f["anio"], f["estado"], f["nit"],
                  f["cliente"], f["subtotal"], f["total"], f.get("oferta_ref"),
                  clase, f["factura"]))
            actualizadas += 1
    return {"nuevas": nuevas, "actualizadas": actualizadas}


def _ref_digits(s):
    """Extrae el N° de oferta como dígitos (25-879->'25879', 26-1155->'261155')."""
    m = re.search(r"(\d{2})-?(\d{3,4})", str(s or ""))
    return (m.group(1) + m.group(2)) if m else None


def _detectar_anomalias(filas, facs):
    """Cruza la hoja 'Ofertas Aprobadas' (proyección) con la hoja 'Facturación'
    (facturas) y devuelve una lista de AVISOS para que Natalia los revise ANTES de
    aplicar. Caza los casos tipo BDP (factura mal asignada, oferta que no existe,
    factura sobre algo que no está marcado facturado, duplicados)."""
    av = []
    proy_nums = set(); proy_est = {}
    for f in filas:
        rd = _ref_digits(f.get("ref_original"))
        if rd:
            proy_nums.add(rd)
            proy_est.setdefault(rd, set()).add(_bucket_estado(f.get("estado_proyecto")))
    vistos = {}
    for fc in facs:
        bl = fc["factura"]; vistos[bl] = vistos.get(bl, 0) + 1
        rd = _ref_digits(fc.get("oferta_ref"))
        if not rd:
            continue   # 'AÑO PASADO' / 'CONTRATO' / vacío: no es N° de oferta
        if rd not in proy_nums:
            av.append(f"Factura {bl} → oferta {fc.get('oferta_ref')} NO aparece en tu proyección (¿número equivocado?).")
        else:
            bks = proy_est.get(rd, set())
            if "FACTURADO" not in bks:
                av.append(f"Factura {bl} es de la oferta {fc.get('oferta_ref')}, pero en tu proyección está como {'/'.join(sorted(bks))} (no FACTURADO). ¿La marcas facturada?")
    for bl, n in vistos.items():
        if n > 1:
            av.append(f"Factura {bl} aparece {n} veces (duplicada).")
    return av


@app.post("/api/aprobadas/importar")
async def aprobadas_importar(request: Request, archivo: UploadFile = File(...),
                             aplicar: str = Query("no")):
    """Importa la hoja 'Ofertas Aprobadas' del Excel diario y deja la PROYECCIÓN
    (tabla `facturas`) IDÉNTICA a esa hoja: es la FUENTE ÚNICA. Maneja parciales
    (una línea por parte) y movimientos sin N° de oferta (CONTRATO/WP/SOLICITUD).
    `aplicar='no'` (por defecto) = solo devuelve la comparación (NO toca la base).
    `aplicar='si'` = reemplaza (borra las líneas OA: y reinserta la hoja completa).
    Solo el administrador."""
    u = getattr(request.state, "user", None) or {}
    if u.get("rol") != "admin":
        raise HTTPException(403, "Solo el administrador puede importar Ofertas Aprobadas.")
    if not OPENPYXL_OK:
        raise HTTPException(500, "openpyxl no está instalado en el servidor")
    contenido = await archivo.read()
    filas = _parse_aprobadas(contenido)
    if not filas:
        raise HTTPException(400, "La hoja 'Ofertas Aprobadas' no tiene filas para importar.")
    facs = _parse_facturacion(contenido)   # hoja 'Facturación' del mismo libro (opcional)
    resumen_excel = _resumen_buckets(filas)
    # Exclusiones vigentes (default + las que Natalia haya marcado a mano) para
    # calcular el 'Valor Facturado' EXACTO que quedaría (= tu hoja, sin excluidas).
    excl = set(_VULCANO_EXCLUIDAS_DEFAULT)
    with get_conn() as conn:
        cur = conn.cursor()
        cur.execute("SELECT factura FROM vulcano_facturas WHERE excluida = true")
        excl |= {str(r[0]).strip() for r in cur.fetchall() if r[0]}
    fact_no_exc = sum(f["subtotal"] for f in facs if f["factura"] not in excl)
    resumen_fact = {"facturas": len(facs), "valor_facturado": int(fact_no_exc)}
    anomalias = _detectar_anomalias(filas, facs)
    aplicado = False
    aplicado_fact = None
    if str(aplicar).strip().lower() in ("si", "sí", "true", "1", "yes"):
        with get_conn() as conn:
            cur = conn.cursor()
            # 1) PROYECCIÓN: la tabla facturas queda idéntica a 'Ofertas Aprobadas'.
            cur.execute("DELETE FROM facturas WHERE dedup_key LIKE 'OA:%'")
            for i, f in enumerate(filas, start=1):
                cur.execute("""INSERT INTO facturas
                    (oferta_num, ref_original, mes, cliente, descripcion, origen, destino,
                     valor, estado_proyecto, responsable, no_factura, dedup_key, created_at)
                    VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s, now())""",
                    (f["oferta_num"], f["ref_original"], f["mes"], f["cliente"], f["descripcion"],
                     f["origen"], f["destino"], f["valor"], f["estado_proyecto"],
                     f["responsable"], f["no_factura"], f"OA:{i}"))
            # 2) FACTURACIÓN: REEMPLAZA las facturas por la hoja 'Facturación' (así el
            #    sistema queda IDÉNTICO a tu Excel). Conserva las exclusiones (default
            #    + manuales). Luego cruza a ofertas (valor_facturado/cierre) + GECOLSA.
            #    Esto alimenta dashboard, tablero de clientes y Control de Aprobadas.
            if facs:
                cur.execute("SELECT factura FROM vulcano_facturas WHERE excluida = true")
                manual_exc = {str(r[0]).strip() for r in cur.fetchall() if r[0]}
                cur.execute("DELETE FROM vulcano_facturas")
                for f in facs:
                    ex = (f["factura"] in _VULCANO_EXCLUIDAS_DEFAULT) or (f["factura"] in manual_exc)
                    cur.execute("""
                        INSERT INTO vulcano_facturas
                            (factura, fecha, mes, anio, estado, nit, cliente,
                             subtotal, total, valor_pagado, saldo, excluida, oferta_ref)
                        VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                    """, (f["factura"], f["fecha"], f["mes"], f["anio"], f["estado"],
                          f["nit"], f["cliente"], f["subtotal"], f["total"],
                          f["valor_pagado"], f["saldo"], ex, f.get("oferta_ref")))
                aplic = _vulcano_aplicar_a_ofertas(cur)
                gec = _vulcano_marcar_gecolsa(cur)
                aplicado_fact = {"facturas": len(facs), "ofertas": aplic, "gecolsa": gec}
            conn.commit()
        aplicado = True
    return {"ok": True, "aplicado": aplicado, "filas": len(filas),
            "resumen_excel": resumen_excel, "resumen_facturacion": resumen_fact,
            "anomalias": anomalias, "facturacion_aplicada": aplicado_fact}


@app.post("/api/proyeccion/importar")
async def proyeccion_importar(request: Request, archivo: UploadFile = File(...),
                              aplicar: str = Query("no")):
    """AISLADO — actualiza SOLO la Proyección (filas 'OA:' de la tabla `facturas`)
    desde la hoja 'Ofertas Aprobadas' del Excel. NO toca vulcano_facturas ni las
    ofertas (no cruza, no cierra, no reemplaza facturación). Es el 'espejo' del Excel
    de Natalia a nivel de movimiento, sin riesgo para el resto del sistema.
    aplicar='no' (por defecto) = solo devuelve la comparación; 'si' = reemplaza las
    filas OA:. Solo el administrador."""
    u = getattr(request.state, "user", None) or {}
    if u.get("rol") != "admin":
        raise HTTPException(403, "Solo el administrador puede actualizar la Proyección.")
    if not OPENPYXL_OK:
        raise HTTPException(500, "openpyxl no está instalado en el servidor")
    contenido = await archivo.read()
    filas = _parse_aprobadas(contenido)
    if not filas:
        raise HTTPException(400, "La hoja 'Ofertas Aprobadas' no tiene filas para importar.")
    resumen_excel = _resumen_buckets(filas)
    aplicado = False
    if str(aplicar).strip().lower() in ("si", "sí", "true", "1", "yes"):
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("DELETE FROM facturas WHERE dedup_key LIKE 'OA:%'")
            for i, f in enumerate(filas, start=1):
                cur.execute("""INSERT INTO facturas
                    (oferta_num, ref_original, mes, cliente, descripcion, origen, destino,
                     valor, estado_proyecto, responsable, no_factura, dedup_key, created_at)
                    VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s, now())""",
                    (f["oferta_num"], f["ref_original"], f["mes"], f["cliente"], f["descripcion"],
                     f["origen"], f["destino"], f["valor"], f["estado_proyecto"],
                     f["responsable"], f["no_factura"], f"OA:{i}"))
            conn.commit()
        aplicado = True
    return {"ok": True, "aplicado": aplicado, "filas": len(filas), "resumen_excel": resumen_excel}


def _sync_facturas_estado_proyecto(cur):
    """DESACTIVADO (Natalia 2026-09-11): la PROYECCIÓN ahora la manda el archivo
    'Ofertas Aprobadas' que Natalia concilia a diario e importa (POST
    /api/aprobadas/importar). Ese import deja la tabla `facturas` idéntica a su
    Excel. Este sincronizador automático de Vulcano PELEABA con ese Excel
    (sobrescribía sus estados) y hacía que el sistema no cuadrara con la hoja, por
    eso queda inactivo. Se conserva la lógica abajo por si se necesita retomar.
    NOTA: `_vulcano_aplicar_a_ofertas` (cierre de `ofertas`) SÍ sigue activo; esto
    solo evita tocar la proyección (`facturas`)."""
    return {"facturas_sincronizadas": 0, "desactivado": True,
            "nota": "La proyección la manda el import de Ofertas Aprobadas."}

    # --- Lógica anterior conservada (inalcanzable) ---
    _doc = """Sincroniza la PROYECCIÓN con la facturación real.

    Problema que resuelve (caso SSAB, Natalia 2026-09-08): la Proyección lee la
    tabla `facturas` por su columna `estado_proyecto`, pero esa tabla era un
    snapshot que NADIE actualizaba. Cuando Vulcano cerraba una oferta
    (seguimiento='Facturada' en `ofertas`), la Proyección seguía mostrándola como
    EJECUTADO / POR EJECUTAR, y por eso una oferta ya facturada aparecía como
    'ejecutada'. Aquí la movemos sola: toda oferta cerrada arrastra sus líneas de
    la Proyección al bloque 'FACTURADO <mes>' (mes de su fecha de facturación).

    VERDAD DE TERRENO = la facturación de Vulcano. El caso SSAB (oferta 260708)
    demostró que no basta con mirar `ofertas.seguimiento`: esa oferta estaba
    facturada en Vulcano (factura BLCE3931, agosto) pero en `ofertas` había quedado
    como 'Ejecutado' con facturado 0. Por eso aquí marcamos FACTURADO combinando
    DOS señales, y Vulcano manda para el mes:
      1) `ofertas` con seguimiento='Facturada'  (cierre normal de la app).
      2) `vulcano_facturas` NO excluidas de UNA sola oferta  (facturación real).

    Es idempotente: SOLO toca filas que aún están en un estado de ejecución
    (POR EJECUTAR / EN EJECUCIÓN / EJECUTADO). No inventa filas ni cambia el total
    general: solo cambia el bucket, así la conciliación se mantiene."""
    facturado = {}   # num26 -> mes (ES mayúsculas) o ""
    # 1) Cierres normales de la app.
    cur.execute("""
        SELECT num, fecha_facturacion
        FROM ofertas
        WHERE UPPER(COALESCE(seguimiento,'')) = 'FACTURADA'
    """)
    for num, fecha in cur.fetchall():
        mes = ""
        if fecha is not None:
            try:
                mes = _MESES_ES[fecha.month - 1]
            except Exception:
                mes = ""
        facturado[num] = mes
    # 2) Facturación REAL de Vulcano (manda el mes de la factura). Solo facturas de
    #    una sola oferta, para no repartir multi-oferta y no inflar nada.
    cur.execute("""
        SELECT oferta_ref, mes
        FROM vulcano_facturas
        WHERE NOT excluida AND oferta_ref IS NOT NULL AND TRIM(oferta_ref) <> ''
    """)
    for oref, vmes in cur.fetchall():
        nums = set("26" + m.zfill(4) for m in re.findall(r"26-?(\d{3,4})", str(oref)))
        if len(nums) != 1:
            continue
        num = next(iter(nums))
        vmes_u = (str(vmes or "")).strip().upper()
        facturado[num] = vmes_u or facturado.get(num, "")
    n = 0
    for num, mes in facturado.items():
        estado = ("FACTURADO " + mes).strip()
        cur.execute("""
            UPDATE facturas
            SET estado_proyecto = %s
            WHERE oferta_num = %s
              AND UPPER(TRIM(COALESCE(estado_proyecto,''))) IN
                  ('POR EJECUTAR','EN EJECUCION','EN EJECUCIÓN','EJECUTADO')
        """, (estado, num))
        n += cur.rowcount or 0
    return {"facturas_sincronizadas": n}


@app.post("/api/vulcano/importar")
async def vulcano_importar(archivo: UploadFile = File(...)):
    """Sube el Excel descargado de VULCANO y lo carga a la tabla espejo.
    - Enlaza cada factura por número (BLCE####).
    - Pre-marca como excluidas las facturas que no cuentan al total.
    - Conserva las exclusiones que Natalia haya hecho manualmente (re-importar
      no las pierde)."""
    if not OPENPYXL_OK:
        raise HTTPException(500, "openpyxl no está instalado en el servidor")
    try:
        from openpyxl import load_workbook
    except Exception:
        raise HTTPException(500, "No se pudo cargar openpyxl")

    contenido = await archivo.read()
    try:
        wb = load_workbook(BytesIO(contenido), data_only=True)
    except Exception as e:
        raise HTTPException(400, f"No se pudo leer el Excel: {e}")

    # Buscar la hoja de facturación (por nombre) o usar la primera.
    ws = None
    for nombre in wb.sheetnames:
        if "factur" in nombre.lower():
            ws = wb[nombre]
            break
    if ws is None:
        ws = wb[wb.sheetnames[0]]

    # Mapear columnas por encabezado (fila 1); si no, usar posiciones por defecto.
    hdr = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(1, c).value
        if v:
            hdr[str(v).strip().lower()] = c

    def col(key, alts):
        for a in alts:
            if a in hdr:
                return hdr[a]
        return _VULCANO_COLS[key]

    idx = {
        "factura": col("factura", ["factura"]),
        "fecha": col("fecha", ["fecha"]),
        "anio": col("anio", ["año", "ano", "anio"]),
        "mes": col("mes", ["mes_", "mes"]),
        "estado": col("estado", ["estado"]),
        "nit": col("nit", ["id cliente", "nit"]),
        "cliente": col("cliente", ["cliente"]),
        "subtotal": col("subtotal", ["subtotal"]),
        "total": col("total", ["total"]),
        "valor_pagado": col("valor_pagado", ["valor_pagado", "valor pagado"]),
        "saldo": col("saldo", ["saldo"]),
    }

    # "Oferta No." SOLO por encabezado (los dos formatos de Excel tienen columnas en
    # posiciones distintas). Si no está el encabezado, no se captura (evita tomar otra
    # columna por posición). Sirve para el auto-facturado por número de oferta.
    oferta_col = None
    for a in ("oferta no.", "oferta no", "oferta_no", "oferta"):
        if a in hdr:
            oferta_col = hdr[a]
            break

    filas = []
    for r in range(2, ws.max_row + 1):
        factura = _vul_str(ws.cell(r, idx["factura"]).value)
        if not factura:
            continue  # fila vacía
        # Saltar filas de totales/subtotales del Excel (p. ej. "N. registros: 315,0").
        # Los números de factura reales no llevan espacios ni ':'.
        fl = factura.lower()
        if " " in factura or ":" in factura or "registro" in fl or fl.startswith("total"):
            continue
        fecha_val = ws.cell(r, idx["fecha"]).value
        fecha = None
        if isinstance(fecha_val, datetime):
            fecha = fecha_val.date()
        elif isinstance(fecha_val, date):
            fecha = fecha_val
        filas.append({
            "factura": factura,
            "fecha": fecha,
            "mes": _vul_str(ws.cell(r, idx["mes"]).value),
            "anio": _vul_str(ws.cell(r, idx["anio"]).value),
            "estado": _vul_str(ws.cell(r, idx["estado"]).value),
            "nit": _vul_str(ws.cell(r, idx["nit"]).value),
            "cliente": _vulcano_fix_cliente(_vul_str(ws.cell(r, idx["cliente"]).value)),
            "subtotal": _vul_num(ws.cell(r, idx["subtotal"]).value),
            "total": _vul_num(ws.cell(r, idx["total"]).value),
            "valor_pagado": _vul_num(ws.cell(r, idx["valor_pagado"]).value),
            "saldo": _vul_num(ws.cell(r, idx["saldo"]).value),
            "oferta_ref": (_vul_str(ws.cell(r, oferta_col).value) if oferta_col else None),
        })

    if not filas:
        raise HTTPException(400, "El Excel no tiene facturas legibles (revisa la hoja/columnas)")

    nuevas = actualizadas = 0
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            for f in filas:
                # ¿Ya existe? Para conservar la exclusión manual.
                cur.execute("SELECT excluida FROM vulcano_facturas WHERE factura=%s",
                            (f["factura"],))
                prev = fetchone(cur)
                if prev is None:
                    # Nueva: excluir si está en la lista por defecto.
                    excluida = f["factura"] in _VULCANO_EXCLUIDAS_DEFAULT
                    cur.execute("""
                        INSERT INTO vulcano_facturas
                            (factura, fecha, mes, anio, estado, nit, cliente,
                             subtotal, total, valor_pagado, saldo, excluida, oferta_ref)
                        VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                    """, (f["factura"], f["fecha"], f["mes"], f["anio"], f["estado"],
                          f["nit"], f["cliente"], f["subtotal"], f["total"],
                          f["valor_pagado"], f["saldo"], excluida, f.get("oferta_ref")))
                    nuevas += 1
                else:
                    # Existe: actualizar datos, CONSERVAR excluida manual.
                    cur.execute("""
                        UPDATE vulcano_facturas SET
                            fecha=%s, mes=%s, anio=%s, estado=%s, nit=%s, cliente=%s,
                            subtotal=%s, total=%s, valor_pagado=%s, saldo=%s,
                            oferta_ref=COALESCE(%s, oferta_ref),
                            importado_at=now()
                        WHERE factura=%s
                    """, (f["fecha"], f["mes"], f["anio"], f["estado"], f["nit"],
                          f["cliente"], f["subtotal"], f["total"], f["valor_pagado"],
                          f["saldo"], f.get("oferta_ref"), f["factura"]))
                    actualizadas += 1
            # Auto-facturado: cruza las facturas con sus ofertas y cierra las completas.
            aplicado = _vulcano_aplicar_a_ofertas(cur)
            # Regla dura: marca como GECOLSA solo lo facturado al NIT 860002576.
            gecolsa = _vulcano_marcar_gecolsa(cur)
            # Proyección automática: mueve las ofertas ya facturadas de
            # EJECUTADO/POR EJECUTAR a 'FACTURADO <mes>' (arregla el caso SSAB).
            proy_sync = _sync_facturas_estado_proyecto(cur)
            # Con la facturación recién importada, cruza y actualiza los nombres
            # de cliente al nombre oficial de la facturación (por NIT).
            _sync_clientes_facturacion(cur)
            resumen = _vulcano_calc_resumen(cur)
    except HTTPException:
        raise
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))

    return {"ok": True, "leidas": len(filas), "nuevas": nuevas,
            "actualizadas": actualizadas, "resumen": resumen,
            "auto_facturado": aplicado, "gecolsa": gecolsa,
            "proyeccion_sync": proy_sync}


def _vulcano_calc_resumen(cur):
    """Calcula totales de Vulcano y la conciliación contra la app."""
    cur.execute("""
        SELECT
            COUNT(*),
            COALESCE(SUM(subtotal),0),
            COUNT(*) FILTER (WHERE excluida),
            COALESCE(SUM(subtotal) FILTER (WHERE excluida),0),
            COALESCE(SUM(subtotal) FILTER (WHERE NOT excluida),0)
        FROM vulcano_facturas
    """)
    n, bruto, n_excl, monto_excl, total_real = cur.fetchone()
    app_total = _app_total_facturado(cur)
    diff = int(app_total) - int(total_real)
    return {
        "n_facturas": int(n or 0),
        "subtotal_bruto": int(bruto or 0),
        "n_excluidas": int(n_excl or 0),
        "monto_excluido": int(monto_excl or 0),
        "total_real_vulcano": int(total_real or 0),
        "total_app": int(app_total),
        "diferencia": diff,
    }


@app.get("/api/vulcano/resumen")
def vulcano_resumen():
    """Totales de Vulcano vs. total de la app (conciliación)."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            return _vulcano_calc_resumen(cur)
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.get("/api/vulcano/facturas")
def vulcano_facturas(excluidas: Optional[str] = Query(None),
                     buscar: Optional[str] = Query(None)):
    """Lista las facturas importadas de Vulcano.
    excluidas: 'si' | 'no' (opcional). buscar: por factura o cliente."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            where, params = [], []
            if excluidas == "si":
                where.append("excluida = TRUE")
            elif excluidas == "no":
                where.append("excluida = FALSE")
            if buscar:
                where.append("(factura ILIKE %s OR cliente ILIKE %s)")
                params += [f"%{buscar}%", f"%{buscar}%"]
            sql = "SELECT * FROM vulcano_facturas"
            if where:
                sql += " WHERE " + " AND ".join(where)
            sql += " ORDER BY factura"
            cur.execute(sql, params)
            return fetchall(cur)
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.post("/api/vulcano/factura/{factura}/excluir")
def vulcano_excluir(factura: str, body: VulcanoExcluir):
    """Marca/desmarca una factura como excluida del total real."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("UPDATE vulcano_facturas SET excluida=%s WHERE factura=%s",
                        (body.excluida, factura))
            if cur.rowcount == 0:
                raise HTTPException(404, "Factura no encontrada")
            resumen = _vulcano_calc_resumen(cur)
            return {"ok": True, "factura": factura, "excluida": body.excluida,
                    "resumen": resumen}
    except HTTPException:
        raise
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))

# ── Facturación › Cargar facturas (pegar desde Vulcano) ──────────────────────
# Pedido de Natalia (2026-11-19): en vez de pasarle las facturas a Claude para que
# las cargue a mano, ella pega las filas copiadas del Excel de Vulcano, revisa qué
# va a pasar con cada una y le da "Cargar". Hace lo mismo que se hacía a mano:
# inserta en vulcano_facturas, suma lo facturado a la oferta, cierra como
# 'Facturada' la que queda completa, anota en el historial y NO envía avisos.
# Solo la ve Natalia (cuenta Administrador).

_FP_MESES = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO",
             "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"]

# Mismo cliente con nombres distintos entre la oferta y la factura de Vulcano.
_FP_ALIAS = [
    ("GAMALOG", "REDGAMA"), ("CWW", "CRANE"), ("CHANEME", "SOMOS"),
    ("GRUAS MANIOBRAS", "GM&M"), ("GRUAS MANIOBRAS", "GMM"), ("FRUTTCO", "FRUTCO"),
    ("ASTILLEROS", "AUSA"), ("CNR", "CNR"),
]
_FP_RUIDO = {"S.A.S", "SAS", "S.A.S.", "SA", "S.A", "S.A.", "LTDA", "LTD", "LIMITED",
             "COLOMBIA", "SUCURSAL", "DE", "DEL", "LA", "LOS", "Y", "E.S.P", "ESP",
             "E.S.P.", "INC", "LLC", "GROUP", "GLOBAL", "S", "A", "-", "&"}


class FactPegarBody(BaseModel):
    texto: Optional[str] = ""
    filas: Optional[list] = None


class FactAnularBody(BaseModel):
    factura: str


def _fp_es_natalia(user) -> bool:
    u = user or {}
    return u.get("rol") == "admin" or _misma_persona(u.get("nombre", ""), "NATALIA VARGAS")


def _fp_monto(s):
    s = re.sub(r"[^\d,.\-]", "", str(s or ""))
    if not s:
        return 0
    if "," in s and "." in s:
        if s.rfind(".") > s.rfind(","):
            s = s.replace(",", "")
        else:
            s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", "") if re.fullmatch(r"-?\d{1,3}(,\d{3})+", s) else s.replace(",", ".")
    elif "." in s:
        if re.fullmatch(r"-?\d{1,3}(\.\d{3})+", s):
            s = s.replace(".", "")
    try:
        return int(round(float(s)))
    except Exception:
        return 0


def _fp_fecha(s):
    s = str(s or "").strip()
    m = re.match(r"^(\d{1,2})[/-](\d{1,2})[/-](\d{4})", s)
    if m:
        try:
            return date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except Exception:
            return None
    m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except Exception:
            return None
    return None


def _fp_parsear(texto):
    """Filas pegadas (tabuladas, como salen del Excel de Vulcano):
    Factura | Fecha | Mes | Estado | NIT | Cliente | Subtotal | Oferta No."""
    texto = str(texto or "").replace("\r", "")
    # Si dos filas quedaron pegadas ("26-0319BLCE4036"), las separa.
    texto = re.sub(r"(?<=[^\t\n])(?=BLCE\d{3,})", "\n", texto)
    filas, vistos = [], set()
    for ln in texto.split("\n"):
        if not ln.strip():
            continue
        cel = [c.strip() for c in ln.split("\t")]
        if len(cel) < 4:
            cel = [c.strip() for c in re.split(r"\s{2,}", ln.strip())]
        if not cel or not re.fullmatch(r"[A-Za-z]{2,6}\d{3,7}", cel[0] or ""):
            continue   # títulos u otra basura
        factura = cel[0].upper()
        if factura in vistos:
            continue   # misma factura pegada dos veces
        vistos.add(factura)
        cel += [""] * (8 - len(cel))
        fecha = _fp_fecha(cel[1])
        mes = (cel[2] or "").strip().upper()
        if fecha and not mes:
            mes = _FP_MESES[fecha.month - 1]
        mes = "NOVIEMBRE" if mes == "NOVIEMRBE" else mes
        filas.append({
            "factura": factura,
            "fecha": fecha.isoformat() if fecha else None,
            "mes": mes or None,
            "anio": str(fecha.year) if fecha else str(datetime.now().year),
            "estado": (cel[3] or "contabilizado").strip(),
            "nit": re.sub(r"\D", "", cel[4] or "") or None,
            "cliente": _vulcano_fix_cliente((cel[5] or "").strip()) or None,
            "subtotal": _fp_monto(cel[6]),
            "oferta_ref": (cel[7] or "").strip(),
        })
    return filas


def _fp_tokens(nombre):
    import unicodedata
    n = unicodedata.normalize("NFD", str(nombre or "")).encode("ascii", "ignore").decode().upper()
    n = re.sub(r"[^A-Z0-9& ]", " ", n)
    return {t for t in n.split() if t not in _FP_RUIDO and len(t) >= 3}


def _fp_mismo_cliente(a, b):
    if not a or not b:
        return True
    ca, cb = _canon_cliente(a), _canon_cliente(b)
    if ca == cb:
        return True
    A, B = str(ca).upper(), str(cb).upper()
    for x, y in _FP_ALIAS:
        if (x in A and y in B) or (y in A and x in B) or (x in A and x in B):
            return True
    return bool(_fp_tokens(ca) & _fp_tokens(cb))


def _fp_num_oferta(ref):
    nums = sorted(set("26" + m.zfill(4) for m in re.findall(r"26-?(\d{3,4})", str(ref or ""))))
    return nums


def _fp_clasificar(cur, filas, marcadas=None):
    """Dice qué va a pasar con cada factura (sin guardar nada)."""
    acum = {}   # num -> facturado acumulado dentro del mismo pegado
    out = []
    for f in filas:
        r = dict(f)
        r["oferta"] = None
        cur.execute("SELECT excluida, estado FROM vulcano_facturas WHERE factura=%s", (f["factura"],))
        prev = fetchone(cur)
        if prev is not None:
            r.update(tipo="ya", cargar=False,
                     detalle="Ya estaba cargada" + (" (anulada)" if str(prev.get("estado") or "").upper() == "ANULADA" else "") + ": se ignora, no se duplica")
            out.append(r)
            continue
        if not f.get("subtotal"):
            r.update(tipo="revisar", cargar=False, detalle="No se pudo leer el valor de la factura")
            out.append(r)
            continue
        ref = f.get("oferta_ref") or ""
        nums = _fp_num_oferta(ref)
        if len(nums) == 0:
            es_contrato = "CONTRATO" in ref.upper()
            r.update(tipo="contrato" if es_contrato else "sin_oferta", cargar=True,
                     detalle="Suma al mes como contrato" if es_contrato else "Sin número de oferta: solo suma al total del mes")
            out.append(r)
            continue
        if len(nums) > 1:
            r.update(tipo="revisar", cargar=True,
                     detalle="Trae varias ofertas (" + ", ".join(n[:2] + "-" + n[2:] for n in nums)
                     + "): se carga al mes pero NO se suma a ninguna oferta")
            out.append(r)
            continue
        num = nums[0]
        cur.execute("SELECT id, num, cliente, valor, COALESCE(valor_facturado,0) AS vf, "
                    "UPPER(COALESCE(respuesta,'')) AS resp, COALESCE(seguimiento,'') AS seg "
                    "FROM ofertas WHERE num=%s AND NOT COALESCE(anulada,false) "
                    "ORDER BY id DESC LIMIT 1", (num,))
        o = fetchone(cur)
        fmt = num[:2] + "-" + num[2:]
        if not o:
            r.update(tipo="revisar", cargar=False,
                     detalle="La oferta " + fmt + " no existe en la plataforma (o está anulada). Corrige el número o márcala para cargarla solo al mes")
            out.append(r)
            continue
        valor = int(o["valor"] or 0)
        prev_vf = acum.get(num, int(o["vf"] or 0))
        nuevo = prev_vf + int(f["subtotal"])
        acum[num] = nuevo
        r["oferta"] = {"id": o["id"], "num": fmt, "cliente": o["cliente"], "valor": valor,
                       "facturado_antes": prev_vf, "facturado_nuevo": nuevo,
                       "respuesta": o["resp"], "seguimiento": o["seg"]}
        avisos = []
        duro = False
        if not _fp_mismo_cliente(o["cliente"], f.get("cliente")):
            avisos.append("La oferta " + fmt + " es de " + str(o["cliente"]) + ", no de " + str(f.get("cliente")))
            duro = True
        if o["resp"] != "ACEPTADA":
            avisos.append("La oferta " + fmt + " no está aceptada (" + (o["resp"] or "sin respuesta") + ")")
            duro = True
        if valor > 0 and nuevo > 2 * valor:
            avisos.append("Lo facturado (" + "{:,}".format(nuevo).replace(",", ".") + ") pasa del doble de la oferta ("
                          + "{:,}".format(valor).replace(",", ".") + ")")
        completa = valor > 0 and nuevo >= valor - 1000
        if avisos:
            r.update(tipo="revisar", cargar=not duro, detalle=" · ".join(avisos))
        elif completa:
            ya = (o["seg"] or "").upper() == "FACTURADA"
            r.update(tipo="completa", cargar=True,
                     detalle=("Ya estaba Facturada: se le suma la factura" if ya else "Queda completa → pasa a Facturada"))
        else:
            r.update(tipo="parcial", cargar=True,
                     detalle="Le faltan " + "{:,}".format(max(valor - nuevo, 0)).replace(",", "."))
        if "CANCEL" in (o["seg"] or "").upper():
            r["detalle"] += " · la oferta está Cancelada (no se cambia su estado)"
        out.append(r)
    if marcadas is not None:
        for r in out:
            if r["tipo"] != "ya" and r["factura"] in marcadas:
                r["cargar"] = bool(marcadas[r["factura"]])
    return out


@app.post("/api/facturas/pegar/revisar")
def facturas_pegar_revisar(body: FactPegarBody, request: Request):
    if not _fp_es_natalia(getattr(request.state, "user", None)):
        raise HTTPException(403, "Solo Natalia puede cargar facturas.")
    filas = _fp_parsear(body.texto) if body.texto else []
    if body.filas:   # re-revisar con números de oferta corregidos
        filas = [{k: x.get(k) for k in ("factura", "fecha", "mes", "anio", "estado", "nit",
                                          "cliente", "subtotal", "oferta_ref")} for x in body.filas]
    if not filas:
        raise HTTPException(400, "No encontré facturas en lo que pegaste. Copia las filas del Excel de Vulcano (desde la columna Factura).")
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            marc = {x.get("factura"): x.get("cargar") for x in (body.filas or []) if "cargar" in x}
            return {"filas": _fp_clasificar(cur, filas, marc if body.filas else None)}
    except HTTPException:
        raise
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.post("/api/facturas/pegar/cargar")
def facturas_pegar_cargar(body: FactPegarBody, request: Request):
    user = getattr(request.state, "user", None)
    if not _fp_es_natalia(user):
        raise HTTPException(403, "Solo Natalia puede cargar facturas.")
    entrada = body.filas or []
    filas = [{k: x.get(k) for k in ("factura", "fecha", "mes", "anio", "estado", "nit",
                                    "cliente", "subtotal", "oferta_ref")} for x in entrada]
    marc = {x.get("factura"): bool(x.get("cargar")) for x in entrada}
    if not filas:
        raise HTTPException(400, "No hay facturas para cargar")
    usuario = ((user or {}).get("nombre") or "Natalia") + " (Cargar facturas)"
    cargadas, monto, cerradas, sumadas = [], 0, [], []
    try:
        with get_conn() as conn:
            conn.autocommit = False
            cur = conn.cursor()
            try:
                revisadas = _fp_clasificar(cur, filas, marc)
                for r in revisadas:
                    if not r.get("cargar") or r["tipo"] == "ya":
                        continue
                    fch = _fp_fecha(r.get("fecha")) if r.get("fecha") else None
                    sub = int(r.get("subtotal") or 0)
                    cur.execute("""
                        INSERT INTO vulcano_facturas
                            (factura, fecha, mes, anio, estado, nit, cliente,
                             subtotal, total, valor_pagado, saldo, excluida, oferta_ref)
                        VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,0,0,%s,%s)
                    """, (r["factura"], fch, r.get("mes"), r.get("anio"), r.get("estado") or "contabilizado",
                          r.get("nit"), r.get("cliente"), sub, sub,
                          r["factura"] in _VULCANO_EXCLUIDAS_DEFAULT, r.get("oferta_ref") or None))
                    cargadas.append(r["factura"])
                    monto += sub
                    o = r.get("oferta")
                    if not o:
                        continue
                    cur.execute("SELECT valor, COALESCE(valor_facturado,0) AS vf, no_factura, "
                                "UPPER(COALESCE(respuesta,'')) AS resp, COALESCE(seguimiento,'') AS seg "
                                "FROM ofertas WHERE id=%s", (o["id"],))
                    act = fetchone(cur)
                    if not act:
                        continue
                    nuevo = int(act["vf"] or 0) + sub
                    nf = (act["no_factura"] or "").strip()
                    nf = (nf + ", " + r["factura"]) if nf else r["factura"]
                    seg_ant = act["seg"] or ""
                    seg_nuevo = seg_ant
                    valor = int(act["valor"] or 0)
                    if (act["resp"] == "ACEPTADA" and valor > 0 and nuevo >= valor - 1000
                            and "CANCEL" not in seg_ant.upper()):
                        seg_nuevo = "Facturada"
                    cur.execute("UPDATE ofertas SET valor_facturado=%s, no_factura=%s, "
                                "fecha_facturacion=COALESCE(%s, fecha_facturacion), seguimiento=%s WHERE id=%s",
                                (nuevo, nf[:250], fch, seg_nuevo, o["id"]))
                    cur.execute("INSERT INTO oferta_historial (oferta_id, oferta_num, campo, valor_ant, valor_nuevo, usuario) "
                                "VALUES (%s,%s,%s,%s,%s,%s)",
                                (o["id"], o["num"].replace("-", ""), "Factura cargada",
                                 "facturado " + str(act["vf"] or 0) + (" · " + seg_ant if seg_ant else ""),
                                 r["factura"] + " $" + str(sub) + " → facturado " + str(nuevo)
                                 + (" · Facturada" if seg_nuevo != seg_ant and seg_nuevo == "Facturada" else ""),
                                 usuario))
                    sumadas.append(o["num"])
                    if seg_nuevo != seg_ant and seg_nuevo == "Facturada":
                        cerradas.append(o["num"])
                conn.commit()
            except Exception:
                conn.rollback()
                raise
            finally:
                conn.autocommit = True
            try:
                _sync_facturas_estado_proyecto(cur)
            except Exception:
                traceback.print_exc()
    except HTTPException:
        raise
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))
    return {"ok": True, "cargadas": cargadas, "n": len(cargadas), "monto": monto,
            "ofertas_sumadas": sorted(set(sumadas)), "ofertas_cerradas": sorted(set(cerradas))}


@app.get("/api/facturas/pegar/recientes")
def facturas_pegar_recientes(request: Request):
    if not _fp_es_natalia(getattr(request.state, "user", None)):
        raise HTTPException(403, "Solo Natalia puede cargar facturas.")
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT factura, fecha, mes, cliente, subtotal, oferta_ref, estado, excluida "
                        "FROM vulcano_facturas ORDER BY fecha DESC NULLS LAST, factura DESC LIMIT 40")
            return fetchall(cur)
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.post("/api/facturas/pegar/anular")
def facturas_pegar_anular(body: FactAnularBody, request: Request):
    user = getattr(request.state, "user", None)
    if not _fp_es_natalia(user):
        raise HTTPException(403, "Solo Natalia puede anular facturas.")
    fac = str(body.factura or "").strip().upper()
    usuario = ((user or {}).get("nombre") or "Natalia") + " (Anular factura)"
    try:
        with get_conn() as conn:
            conn.autocommit = False
            cur = conn.cursor()
            try:
                cur.execute("SELECT factura, subtotal, oferta_ref, excluida, estado FROM vulcano_facturas WHERE factura=%s", (fac,))
                f = fetchone(cur)
                if not f:
                    raise HTTPException(404, "No encontré la factura " + fac)
                if str(f.get("estado") or "").upper() == "ANULADA":
                    raise HTTPException(409, "La factura " + fac + " ya está anulada")
                cur.execute("UPDATE vulcano_facturas SET excluida=true, estado='ANULADA' WHERE factura=%s", (fac,))
                oferta = None
                nums = _fp_num_oferta(f.get("oferta_ref"))
                if len(nums) == 1 and not f.get("excluida"):
                    cur.execute("SELECT id, num, valor, COALESCE(valor_facturado,0) AS vf, no_factura, "
                                "COALESCE(seguimiento,'') AS seg FROM ofertas "
                                "WHERE num=%s AND NOT COALESCE(anulada,false) ORDER BY id DESC LIMIT 1", (nums[0],))
                    o = fetchone(cur)
                    if o and fac in (o["no_factura"] or ""):
                        nuevo = max(int(o["vf"] or 0) - int(f["subtotal"] or 0), 0)
                        nf = ", ".join(x.strip() for x in (o["no_factura"] or "").split(",")
                                       if x.strip() and x.strip().upper() != fac)
                        seg = o["seg"] or ""
                        valor = int(o["valor"] or 0)
                        if seg.upper() == "FACTURADA" and (valor <= 0 or nuevo < valor - 1000):
                            seg = "Ejecutado"
                        cur.execute("UPDATE ofertas SET valor_facturado=%s, no_factura=%s, seguimiento=%s WHERE id=%s",
                                    (nuevo, nf or None, seg, o["id"]))
                        cur.execute("INSERT INTO oferta_historial (oferta_id, oferta_num, campo, valor_ant, valor_nuevo, usuario) "
                                    "VALUES (%s,%s,%s,%s,%s,%s)",
                                    (o["id"], o["num"], "Factura anulada",
                                     fac + " $" + str(f["subtotal"] or 0) + " · facturado " + str(o["vf"] or 0),
                                     "facturado " + str(nuevo) + (" · " + seg if seg != (o["seg"] or "") else ""),
                                     usuario))
                        oferta = {"num": o["num"][:2] + "-" + o["num"][2:], "facturado": nuevo, "seguimiento": seg}
                conn.commit()
            except Exception:
                conn.rollback()
                raise
            finally:
                conn.autocommit = True
        return {"ok": True, "factura": fac, "oferta": oferta}
    except HTTPException:
        raise
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


# ── Presupuesto / META de facturación ────────────────────────────────────────
_MES_ORDER = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO",
              "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"]


@app.get("/api/presupuesto")
def get_presupuesto(anio: Optional[int] = Query(None)):
    """Presupuesto (meta) mensual y total del año."""
    anio_val = anio or datetime.now().year
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT mes, monto FROM presupuesto WHERE anio=%s", (anio_val,))
            data = {r["mes"]: int(r["monto"]) for r in fetchall(cur)}
        meses = [{"mes": m, "monto": data.get(m, 0)} for m in _MES_ORDER]
        return {"anio": anio_val, "meses": meses,
                "total": sum(x["monto"] for x in meses)}
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.put("/api/presupuesto")
def set_presupuesto(body: PresupuestoItem):
    """Crea/edita la meta de un mes."""
    mes = (body.mes or "").strip().upper()
    if mes not in _MES_ORDER:
        raise HTTPException(400, "Mes inválido")
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("""
                INSERT INTO presupuesto (anio, mes, monto) VALUES (%s,%s,%s)
                ON CONFLICT (anio, mes) DO UPDATE SET monto = EXCLUDED.monto
            """, (body.anio, mes, int(body.monto)))
            return {"ok": True, "anio": body.anio, "mes": mes, "monto": int(body.monto)}
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


# ── Feature 2: Mini CRM Clientes ──────────────────────────────────────────────
_MESES_ORDEN = ["ENERO","FEBRERO","MARZO","ABRIL","MAYO","JUNIO","JULIO",
                "AGOSTO","SEPTIEMBRE","OCTUBRE","NOVIEMBRE","DICIEMBRE"]


@app.get("/api/clientes/stats")
def get_clientes_stats(mes: str = None, cliente: str = None, unidad: str = None):
    """Resumen por cliente. Acepta filtros opcionales (mes/cliente/unidad)
    para que gerencia pueda 'jugar' con las tasas de cierre por periodo,
    cliente o unidad de negocio. Devuelve además el catálogo de opciones
    de filtro, calculado sobre el universo completo (sin filtros aplicados)."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            base_where = [
                "cliente IS NOT NULL AND cliente != ''",
                "NOT COALESCE(anulada, false)",
                "NOT COALESCE(es_prueba, false)",
            ]
            where  = list(base_where)
            params = []
            if mes:
                where.append("UPPER(TRIM(mes)) = UPPER(TRIM(%s))")
                params.append(mes)
            if cliente:
                where.append("UPPER(TRIM(cliente)) = UPPER(TRIM(%s))")
                params.append(cliente)
            if unidad:
                where.append("UPPER(TRIM(unidad)) = UPPER(TRIM(%s))")
                params.append(unidad)

            cur.execute(f"""
                SELECT
                    cliente,
                    COUNT(*) AS total_ofertas,
                    COUNT(*) FILTER (WHERE UPPER(respuesta) = 'ACEPTADA') AS aceptadas,
                    COUNT(*) FILTER (WHERE UPPER(respuesta) = 'RECHAZADA') AS rechazadas,
                    COUNT(*) FILTER (WHERE UPPER(respuesta) = 'EN SEGUIMIENTO') AS en_seguimiento,
                    ROUND(
                        COUNT(*) FILTER (WHERE UPPER(respuesta) = 'ACEPTADA') * 100.0
                        / NULLIF(COUNT(*), 0), 1
                    ) AS tasa_cierre,
                    COALESCE(SUM(valor), 0) AS valor_total_ofertado,
                    COALESCE(SUM(valor_facturado), 0) AS valor_total_facturado,
                    MAX(fecha) AS ultima_oferta
                FROM ofertas
                WHERE {' AND '.join(where)}
                GROUP BY cliente
                ORDER BY tasa_cierre DESC NULLS LAST,
                         aceptadas DESC,
                         total_ofertas DESC
            """, params)
            clientes = fetchall(cur)

            # Opciones de filtro (universo completo, sin filtros aplicados)
            def _distinct(col):
                cur.execute(f"""
                    SELECT DISTINCT TRIM({col}) AS v
                    FROM ofertas
                    WHERE {' AND '.join(base_where)}
                      AND {col} IS NOT NULL AND TRIM({col}) != ''
                """)
                return [r["v"] for r in fetchall(cur)]

            meses = _distinct("mes")
            meses.sort(key=lambda m: _MESES_ORDEN.index(m.upper())
                       if m.upper() in _MESES_ORDEN else 99)
            clientes_opts = sorted(_distinct("cliente"), key=lambda s: s.upper())
            unidades      = sorted(_distinct("unidad"),  key=lambda s: s.upper())

            return {
                "clientes": clientes,
                "filtros": {
                    "meses":    meses,
                    "clientes": clientes_opts,
                    "unidades": unidades,
                },
            }
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


# ── Feature 1: Exportar a Excel ───────────────────────────────────────────────
def _make_excel_ofertas(rows: list) -> bytes:
    if not OPENPYXL_OK:
        raise RuntimeError("openpyxl no está instalado. Ejecuta: pip install openpyxl")

    NAVY  = "1B2A4A"
    ALT   = "EEF2FF"

    def _v(val):
        """Convierte cualquier valor a algo seguro para openpyxl."""
        if val is None:
            return ""
        if isinstance(val, (dict, list)):
            return ""
        return val

    wb = Workbook()

    # ── Hoja 1: Ofertas ───────────────────────────────────────────────────────
    ws = wb.active
    ws.title = "Ofertas"
    ws.freeze_panes = "A2"

    hdr_fill = PatternFill("solid", fgColor=NAVY)
    alt_fill = PatternFill("solid", fgColor=ALT)
    hdr_font = Font(color="FFFFFF", bold=True, size=10)
    center   = Alignment(horizontal="center", vertical="center", wrap_text=False)

    headers    = ["No. Oferta","Mes","Fecha","Cliente","Realizada por",
                  "Unidad","Tipo","Valor COP","Respuesta","Estado",
                  "Seguimiento","Mes Aceptado","Facturación","Valor Facturado","No. Factura"]
    col_widths = [12, 12, 13, 30, 22, 14, 22, 18, 16, 14, 16, 14, 14, 18, 16]

    for ci, (h, w) in enumerate(zip(headers, col_widths), 1):
        c = ws.cell(row=1, column=ci, value=h)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = center
        ws.column_dimensions[c.column_letter].width = w
    ws.row_dimensions[1].height = 22

    for ri, o in enumerate(rows, 2):
        vals = [
            _v(o.get("num")),      _v(o.get("mes")),     _v(o.get("fecha")),
            _v(o.get("cliente")),  _v(o.get("realizada")),
            _v(o.get("unidad")),   _v(o.get("tipo")),
            o.get("valor") or 0,
            _v(o.get("respuesta")), _v(o.get("estado")),
            _v(o.get("seguimiento")), _v(o.get("mes_aceptado")),
            _v(o.get("facturacion")),
            o.get("valor_facturado") or 0,
            _v(o.get("no_factura")),
        ]
        fill = alt_fill if ri % 2 == 0 else None
        for ci, v in enumerate(vals, 1):
            c = ws.cell(row=ri, column=ci, value=v)
            c.alignment = Alignment(vertical="center")
            if fill:
                c.fill = fill

    # ── Hoja 2: Resumen ───────────────────────────────────────────────────────
    ws2 = wb.create_sheet("Resumen")
    ws2.column_dimensions["A"].width = 28
    ws2.column_dimensions["B"].width = 14
    ws2.column_dimensions["C"].width = 20

    def _hdr2(row, col, text):
        c = ws2.cell(row=row, column=col, value=text)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = center

    def _title2(row, text):
        c = ws2.cell(row=row, column=1, value=text)
        c.font = Font(bold=True, size=11, color=NAVY)

    # Bloque 1 — por respuesta
    _title2(1, "RESUMEN POR RESPUESTA")
    _hdr2(2, 1, "Respuesta")
    _hdr2(2, 2, "Cantidad")

    resp_map: dict = {}
    for o in rows:
        k = (o.get("respuesta") or "Sin respuesta").upper()
        resp_map[k] = resp_map.get(k, 0) + 1
    for ri2, (k, v) in enumerate(sorted(resp_map.items()), 3):
        ws2.cell(row=ri2, column=1, value=k)
        ws2.cell(row=ri2, column=2, value=v)

    # Bloque 2 — por mes
    off = 3 + len(resp_map) + 2
    _title2(off, "RESUMEN POR MES")
    _hdr2(off + 1, 1, "Mes")
    _hdr2(off + 1, 2, "Cantidad")
    _hdr2(off + 1, 3, "Valor Total COP")

    mes_order = ["ENERO","FEBRERO","MARZO","ABRIL","MAYO","JUNIO",
                 "JULIO","AGOSTO","SEPTIEMBRE","OCTUBRE","NOVIEMBRE","DICIEMBRE"]
    mes_cnt: dict = {}
    mes_val: dict = {}
    for o in rows:
        m = (o.get("mes") or "").upper()
        if m:
            mes_cnt[m] = mes_cnt.get(m, 0) + 1
            mes_val[m] = mes_val.get(m, 0) + (o.get("valor") or 0)
    for ri2, m in enumerate([m for m in mes_order if m in mes_cnt], off + 2):
        ws2.cell(row=ri2, column=1, value=m)
        ws2.cell(row=ri2, column=2, value=mes_cnt[m])
        ws2.cell(row=ri2, column=3, value=mes_val[m])

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()


@app.get("/api/exportar/ofertas")
def exportar_ofertas_excel(
    mes:    Optional[str] = Query(None),
    anio:   Optional[int] = Query(None),
    estado: Optional[str] = Query(None),
):
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("SELECT * FROM ofertas ORDER BY CAST(num AS INTEGER) DESC")
            rows = fetchall(cur)

        # Filtrar
        if mes:
            rows = [r for r in rows if (r.get("mes") or "").upper() == mes.upper()]
        if anio:
            rows = [r for r in rows if r.get("fecha") and str(r["fecha"])[:4] == str(anio)]
        if estado:
            rows = [r for r in rows if (r.get("respuesta") or "").upper() == estado.upper()
                    or (r.get("estado") or "").upper() == estado.upper()]

        excel_bytes = _make_excel_ofertas(rows)
        fname = "Ofertas_BOOM"
        if mes:
            fname += f"_{mes}"
        if anio:
            fname += f"_{anio}"
        fname += ".xlsx"
        return StreamingResponse(
            BytesIO(excel_bytes),
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f'attachment; filename="{fname}"'},
        )
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


# ── Feature 5: Informe Mensual de Facturación ─────────────────────────────────
@app.get("/api/reportes/facturacion")
def reporte_facturacion(anio: Optional[int] = Query(None)):
    try:
        anio_val = anio or datetime.now().year
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("""
                SELECT
                    mes_aceptado AS mes,
                    COUNT(*) AS total_aceptadas,
                    COUNT(*) FILTER (WHERE no_factura IS NOT NULL AND no_factura != '') AS facturadas,
                    COUNT(*) FILTER (WHERE no_factura IS NULL OR no_factura = '') AS sin_facturar,
                    COALESCE(SUM(valor), 0) AS valor_ofertado,
                    COALESCE(SUM(valor_facturado), 0) AS valor_facturado,
                    ROUND(
                        COALESCE(SUM(valor_facturado), 0) * 100.0
                        / NULLIF(COALESCE(SUM(valor), 0), 0), 1
                    ) AS tasa_facturacion
                FROM ofertas
                WHERE UPPER(respuesta) = 'ACEPTADA'
                  AND mes_aceptado IS NOT NULL AND mes_aceptado != ''
                  AND (
                      fecha_facturacion IS NULL
                      OR EXTRACT(YEAR FROM fecha_facturacion) = %s
                      OR fecha IS NULL
                      OR EXTRACT(YEAR FROM fecha) = %s
                  )
                GROUP BY mes_aceptado
                ORDER BY
                    CASE mes_aceptado
                        WHEN 'ENERO'      THEN 1  WHEN 'FEBRERO'    THEN 2
                        WHEN 'MARZO'      THEN 3  WHEN 'ABRIL'      THEN 4
                        WHEN 'MAYO'       THEN 5  WHEN 'JUNIO'      THEN 6
                        WHEN 'JULIO'      THEN 7  WHEN 'AGOSTO'     THEN 8
                        WHEN 'SEPTIEMBRE' THEN 9  WHEN 'OCTUBRE'    THEN 10
                        WHEN 'NOVIEMBRE'  THEN 11 WHEN 'DICIEMBRE'   THEN 12
                        ELSE 99
                    END
            """, (anio_val, anio_val))
            filas = fetchall(cur)
            # Presupuesto (meta) del año para calcular cumplimiento por mes.
            cur.execute("SELECT mes, monto FROM presupuesto WHERE anio=%s", (anio_val,))
            presu = {r["mes"]: int(r["monto"]) for r in fetchall(cur)}
        for f in filas:
            m = (f.get("mes") or "").upper()
            meta = presu.get(m, 0)
            fact = float(f.get("valor_facturado") or 0)
            f["presupuesto"] = meta
            f["cumplimiento"] = round(fact * 100.0 / meta, 1) if meta else None
        return filas
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))



@app.get("/api/reportes/top-clientes")
def reporte_top_clientes(limit: int = Query(10)):
    """Top de clientes por facturación REAL (fuente: VULCANO conciliado).
    Usa el subtotal de las facturas NO excluidas, agrupado por cliente.
    Devuelve el total general para poder calcular el % de cada cliente.

    GRUPO EMPRESARIAL: un mismo cliente puede facturar bajo varias razones
    sociales (varios NIT). SOLO en este tablero de facturación esas razones
    sociales se suman como un único cliente. Hoy: COLOMBIAN NATURAL RESOURCES
    agrupa CNR II (900333493), CNR III (900268901), TRANSFERPORT (900519515)
    y PUERTO NUEVO (900273253)."""
    try:
        limit = max(1, min(limit, 500))
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("""
                SELECT {grp} AS cliente,
                       COUNT(*) AS n_facturas,
                       COALESCE(SUM(subtotal), 0) AS valor
                FROM vulcano_facturas
                WHERE excluida = false
                  AND cliente IS NOT NULL AND cliente <> ''
                GROUP BY {grp}
                HAVING COALESCE(SUM(subtotal), 0) > 0
                ORDER BY valor DESC
                LIMIT %s
            """.format(grp=_FACT_CLIENTE_GRUPO_SQL), (limit,))
            filas = fetchall(cur)
            cur.execute("""
                SELECT COALESCE(SUM(subtotal), 0) AS total
                FROM vulcano_facturas
                WHERE excluida = false
            """)
            total = int(fetchone(cur)["total"] or 0)
        clientes = []
        for f in filas:
            valor = int(f["valor"] or 0)
            clientes.append({
                "cliente": f["cliente"],
                "n_facturas": int(f["n_facturas"] or 0),
                "valor": valor,
                "porcentaje": round(valor * 100.0 / total, 1) if total else 0.0,
            })
        return {"total": total, "clientes": clientes}
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.get("/api/reportes/tablero")
def reporte_tablero():
    """Resumen ejecutivo para la pestaña Tablero:
    - Efectividad (ofertas aceptadas / total)
    - Valor ganado (facturado real conciliado con Vulcano)
    - Seguimiento pendiente (ofertas RECIBIDO con +15 días sin respuesta)
    - Ranking por ejecutivo (quién generó cada oferta)."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            cur.execute("""
                SELECT
                    COUNT(*) AS total,
                    COUNT(*) FILTER (WHERE UPPER(respuesta) = 'ACEPTADA') AS aceptadas,
                    COUNT(*) FILTER (
                        WHERE UPPER(respuesta) = 'RECIBIDO'
                          AND fecha IS NOT NULL
                          AND fecha <= CURRENT_DATE - INTERVAL '15 days'
                    ) AS seguimiento
                FROM ofertas
            """)
            r = fetchone(cur)
            total = int(r["total"] or 0)
            aceptadas = int(r["aceptadas"] or 0)
            seguimiento = int(r["seguimiento"] or 0)

            # Valor ganado = facturación real conciliada (Vulcano). Si aún no se
            # ha importado Vulcano, cae al total facturado interno de la app.
            cur.execute("""
                SELECT COALESCE(SUM(subtotal), 0) AS t
                FROM vulcano_facturas WHERE excluida = false
            """)
            valor_ganado = int(fetchone(cur)["t"] or 0)
            if not valor_ganado:
                valor_ganado = int(_app_total_facturado(cur) or 0)

            cur.execute("""
                SELECT COALESCE(NULLIF(TRIM(realizada), ''), '(sin asignar)') AS ejecutivo,
                       COUNT(*) AS n_ofertas,
                       COUNT(*) FILTER (WHERE UPPER(respuesta) = 'ACEPTADA') AS n_aceptadas,
                       COALESCE(SUM(valor_facturado), 0) AS valor_facturado
                FROM ofertas
                GROUP BY 1
                ORDER BY n_ofertas DESC
            """)
            ejec = fetchall(cur)

        por_ejecutivo = [{
            "ejecutivo": e["ejecutivo"],
            "n_ofertas": int(e["n_ofertas"] or 0),
            "n_aceptadas": int(e["n_aceptadas"] or 0),
            "valor_facturado": int(e["valor_facturado"] or 0),
        } for e in ejec]

        return {
            "total_ofertas": total,
            "aceptadas": aceptadas,
            "efectividad": round(aceptadas * 100.0 / total, 1) if total else 0.0,
            "valor_ganado": valor_ganado,
            "seguimiento_pendiente": seguimiento,
            "por_ejecutivo": por_ejecutivo,
        }
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(500, str(e))


@app.on_event("startup")
def _startup_sync_proyeccion():
    """Auto-cura la Proyección en cada arranque/deploy: mueve las ofertas ya
    facturadas de EJECUTADO/POR EJECUTAR al bloque 'FACTURADO <mes>'. Así el caso
    SSAB (y cualquier otra oferta facturada que quedó como 'ejecutada') se corrige
    solo, sin esperar a la próxima importación de Vulcano."""
    try:
        with get_conn() as conn:
            cur = conn.cursor()
            # 1) Cierra en `ofertas` lo que Vulcano ya facturó (seguimiento/facturado).
            aplicado = _vulcano_aplicar_a_ofertas(cur)
            # 2) Mueve la Proyección a 'FACTURADO <mes>' según esa facturación real.
            res = _sync_facturas_estado_proyecto(cur)
        print(f"[STARTUP] Auto-facturado {aplicado} · Proyección {res}")
    except Exception as e:
        print(f"[STARTUP] No se pudo sincronizar la Proyección: {e}")


@app.on_event("startup")
def _startup_panel_integracion():
    """Bandeja de salida hacia el Panel de Operación: la revisa cada minuto."""
    import threading
    threading.Thread(target=_panel_loop, daemon=True).start()


if __name__ == '__main__':
    import uvicorn
    port = int(os.environ.get('PORT', 8000))
    uvicorn.run(app, host='0.0.0.0', port=port)
