import re
import sys
import time
import io
import logging
from typing import List, Dict, Tuple

import requests
import pandas as pd
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

import streamlit as st

# =============================================================================
# CONFIGURACIÓN
# =============================================================================

BASE_URL = "https://www.boletinoficial.gob.ar"
SECCION_URL = f"{BASE_URL}/seccion/segunda"
PAUSA_ENTRE_REQUESTS = 0.8

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/122.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "es-AR,es;q=0.9,en;q=0.8",
}

TARGET_SECTIONS = {
    "SOCIEDADES ANONIMAS - CONSTITUCION SA": "SA",
    "SOC. DE RESPONSABILIDAD LIMITADA - CONTRATO SRL": "SRL",
    "SOCIEDADES POR ACCION SIMPLIFICADA - CONSTITUCION SAS": "SAS",
}

# =============================================================================
# EXPRESIONES REGULARES
# =============================================================================

RE_FECHA_PORTAL = re.compile(
    r"Edición del\s+(\d{1,2}\s+de\s+\w+\s+de\s+\d{4})",
    re.IGNORECASE
)

RE_DNI = re.compile(
    r"\bD\.?\s*N\.?\s*I\.?\s*"
    r"(?:[Nn][°º]?\s*)?"
    r":?\s*"
    r"(\d{1,2}\.?\d{3}\.?\d{3}|\d{7,8})\b",
    re.IGNORECASE,
)

RE_DOC_NACIONAL = re.compile(
    r"\bDocumento\s+Nacional\s+de\s+Identidad\s*"
    r"(?:[Nn][°º]?\s*)?"
    r":?\s*"
    r"(\d{1,2}\.?\d{3}\.?\d{3}|\d{7,8})\b",
    re.IGNORECASE,
)

RE_DOC = re.compile(
    r"\bdocumento\s*"
    r"(?:[Nn][°º]?\s*)?"
    r":?\s*"
    r"(\d{1,2}\.?\d{3}\.?\d{3}|\d{7,8})\b",
    re.IGNORECASE,
)

RE_LE_LC = re.compile(
    r"\b(?:LE|LC)\s*"
    r"(?:[Nn][°º]?\s*)?"
    r":?\s*"
    r"(\d{1,2}\.?\d{3}\.?\d{3}|\d{7,8})\b",
    re.IGNORECASE,
)

RE_PASAPORTE = re.compile(
    r"\bPasaporte\s+(?:[Nn][°º]?\s*|[Nn]ro?\.?\s*)?([A-Z0-9]{6,15})\b",
    re.IGNORECASE,
)

RE_CUIT = re.compile(r"\b\d{2}-\d{8}-\d\b")

RE_TIPO_NOMBRE = re.compile(
    r"\bS\.?\s*A\.?\s*S\.?\b"
    r"|\bS\.?\s*R\.?\s*L\.?\b"
    r"|\bS\.?\s*A\.?\s*U\.?\b"
    r"|\bS\.?\s*A\.?\b",
    re.IGNORECASE,
)

RE_SOCIEDAD_FALLBACK = {
    "SA": re.compile(r"\b([A-ZÁÉÍÓÚÜÑ0-9&'.,()/\- ]+?\sS\.A(?:\.|\.U\.)?)\b"),
    "SRL": re.compile(r"\b([A-ZÁÉÍÓÚÜÑ0-9&'.,()/\- ]+?\sS\.R\.L\.?)\b"),
    "SAS": re.compile(r"\b([A-ZÁÉÍÓÚÜÑ0-9&'.,()/\- ]+?\sS\.A\.S\.?)\b"),
}


# =============================================================================
# FUNCIONES AUXILIARES
# =============================================================================

def normalize_spaces(text: str) -> str:
    if not text:
        return ""
    text = text.replace("\xa0", " ")
    text = text.replace("\r", "\n")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n[ \t]+", "\n", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()

def abs_url(href: str) -> str:
    if href.startswith("http://") or href.startswith("https://"):
        return href
    if href.startswith("/"):
        return BASE_URL + href
    return BASE_URL + "/" + href

def is_probable_dni(value: str) -> bool:
    v = value.replace(".", "").strip()
    if not v.isdigit(): return False
    if len(v) not in (7, 8): return False
    if v in {"0000000", "00000000", "11111111", "99999999"}: return False
    return True

def unique_preserve_order(values: List[str]) -> List[str]:
    seen = set()
    out = []
    for v in values:
        if v not in seen:
            seen.add(v)
            out.append(v)
    return out

def clean_company_name(name: str) -> str:
    name = normalize_spaces(name)
    name = re.sub(r"^BOLETIN OFICIAL REPUBLICA ARGENTINA\s*[-–]\s*", "", name, flags=re.I)
    return name.strip(" -:\n\t")

def detect_tipo_from_name(name: str) -> str:
    m = RE_TIPO_NOMBRE.search(name or "")
    if not m: return "OTRO"
    raw = re.sub(r"[.\s]", "", m.group().upper())
    if raw == "SAS": return "SAS"
    if raw in ("SRL", "SA", "SAU"): return raw[:2] if raw.startswith("SA") else "SRL"
    return "OTRO"


# =============================================================================
# SCRAPING LOGIC
# =============================================================================

def get_home(session: requests.Session) -> BeautifulSoup:
    resp = session.get(SECCION_URL, headers=HEADERS, timeout=30)
    resp.raise_for_status()
    return BeautifulSoup(resp.text, "html.parser")

def extract_fecha_visible(soup: BeautifulSoup) -> str:
    text = normalize_spaces(soup.get_text(" ", strip=True))
    m = RE_FECHA_PORTAL.search(text)
    return m.group(1) if m else ""

def collect_notice_links_from_home(soup: BeautifulSoup) -> List[Dict]:
    results = []
    all_nodes = soup.find_all(["h5", "a"])
    current_section = None

    for node in all_nodes:
        if node.name == "h5":
            header_text = normalize_spaces(node.get_text(" ", strip=True)).upper()
            if header_text in TARGET_SECTIONS:
                current_section = header_text
            else:
                current_section = None
            continue

        if node.name == "a" and current_section:
            href = node.get("href", "").strip()
            label = normalize_spaces(node.get_text(" ", strip=True))
            if not href or not label: continue
            if "detalleAviso/segunda" in href:
                results.append({
                    "seccion": current_section,
                    "tipo_objetivo": TARGET_SECTIONS[current_section],
                    "titulo_link": label,
                    "url": abs_url(href),
                })
    
    dedup = []
    seen = set()
    for item in results:
        if item["url"] not in seen:
            seen.add(item["url"])
            dedup.append(item)
    return dedup

def extract_docs(texto: str) -> Tuple[List[str], List[str]]:
    texto_limpio = RE_CUIT.sub("CUIT_REMOVIDO", texto)
    dnis, pasaportes = [], []
    for pattern in [RE_DNI, RE_DOC_NACIONAL, RE_DOC, RE_LE_LC]:
        for m in pattern.finditer(texto_limpio):
            raw = m.group(1)
            if is_probable_dni(raw):
                dnis.append(raw.replace(".", ""))

    for m in RE_PASAPORTE.finditer(texto_limpio):
        pasaportes.append(m.group(1).upper().strip())

    return unique_preserve_order(dnis), unique_preserve_order(pasaportes)

def parse_notice(url: str, session: requests.Session, tipo_objetivo: str, titulo_link: str) -> Dict:
    resp = session.get(url, headers=HEADERS, timeout=30)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "html.parser")

    empresa = ""
    h1 = soup.find("h1")
    if h1: empresa = clean_company_name(h1.get_text(" ", strip=True))
    if not empresa:
        title_tag = soup.find("title")
        if title_tag: empresa = clean_company_name(title_tag.get_text(" ", strip=True))

    candidates = []
    for tag_name in ["article", "main", "section", "div"]:
        for tag in soup.find_all(tag_name):
            txt = normalize_spaces(tag.get_text(" ", strip=True))
            if len(txt) >= 250: candidates.append(txt)
            
    texto = max(candidates, key=len) if candidates else normalize_spaces(soup.get_text(" ", strip=True))
    texto = normalize_spaces(re.sub(r"[\w\s.#:-]+\{[^}]+\}", " ", texto))

    if not empresa:
        m = RE_SOCIEDAD_FALLBACK[tipo_objetivo].search(texto)
        if m: empresa = clean_company_name(m.group(1))

    tipo_detectado = detect_tipo_from_name(empresa)
    if tipo_detectado == "OTRO": tipo_detectado = tipo_objetivo

    dnis, pasaportes = extract_docs(texto)

    return {
        "empresa": empresa or titulo_link,
        "tipo": tipo_detectado,
        "url": url,
        "texto": texto,
        "dnis": dnis,
        "pasaportes": pasaportes,
        "titulo_link": titulo_link,
    }


# =============================================================================
# EXCEL GENERATION (to memory buffer instead of file)
# =============================================================================

def create_excel_buffer(registros: List[Dict], fecha_visible: str) -> io.BytesIO:
    rows = []
    for r in registros:
        dnis = r.get("dnis", [])
        pasaportes = r.get("pasaportes", [])
        rows.append({
            "Tipo": r["tipo"],
            "Empresa": r["empresa"],
            "DNIs": ", ".join(dnis),
            "Pasaportes": ", ".join(pasaportes),
            "Cant. DNIs": len(dnis),
            "Cant. Pasaportes": len(pasaportes),
            "Tiene Docs": "Sí" if (dnis or pasaportes) else "No",
            "URL": r["url"],
            "Titulo Link": r.get("titulo_link", ""),
            "Texto Resumen": (r.get("texto", "")[:1000] + "...") if len(r.get("texto", "")) > 1000 else r.get("texto", ""),
        })

    df_all = pd.DataFrame(rows)
    df_sa = df_all[df_all["Tipo"] == "SA"].reset_index(drop=True)
    df_srl = df_all[df_all["Tipo"] == "SRL"].reset_index(drop=True)
    df_sas = df_all[df_all["Tipo"] == "SAS"].reset_index(drop=True)
    df_docs = df_all[df_all["Tiene Docs"] == "Sí"].reset_index(drop=True)

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_all.to_excel(writer, sheet_name="Todas", index=False)
        df_sa.to_excel(writer, sheet_name="SA", index=False)
        df_srl.to_excel(writer, sheet_name="SRL", index=False)
        df_sas.to_excel(writer, sheet_name="SAS", index=False)
        df_docs.to_excel(writer, sheet_name="Con_Docs", index=False)

    buffer.seek(0)
    wb = load_workbook(buffer)

    HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
    HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
    ALT_FILL = PatternFill("solid", fgColor="DCE6F1")
    GREEN_FILL = PatternFill("solid", fgColor="C6EFCE")
    RED_FILL = PatternFill("solid", fgColor="FFCCCC")
    THIN = Side(style="thin", color="BFBFBF")
    BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

    for ws in wb.worksheets:
        for cell in ws[1]:
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = BORDER
            
        ws.row_dimensions[1].height = 28
        headers = [c.value for c in ws[1]]
        td_idx = headers.index("Tiene Docs") if "Tiene Docs" in headers else -1

        for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
            td_val = row[td_idx].value if td_idx >= 0 else None
            for ci, cell in enumerate(row):
                cell.border = BORDER
                if row_idx % 2 == 0: cell.fill = ALT_FILL

            if td_idx >= 0:
                td = row[td_idx]
                td.fill = GREEN_FILL if td_val == "Sí" else RED_FILL
                td.font = Font(bold=True)

    final_buffer = io.BytesIO()
    wb.save(final_buffer)
    final_buffer.seek(0)
    return final_buffer


# =============================================================================
# STREAMLIT APP LOGIC
# =============================================================================

st.set_page_config(page_title="Extractor Boletín Oficial", layout="centered")

st.title("📄 Extractor del Boletín Oficial (Sociedades)")
st.write("Esta herramienta escanea la última edición del Boletín Oficial, extrae contratos de SA, SRL y SAS, e identifica los DNIs y Pasaportes intervinientes.")

if st.button("🚀 Comenzar Extracción"):
    session = requests.Session()
    session.headers.update(HEADERS)
    
    with st.spinner("Conectando con el Boletín Oficial..."):
        soup = get_home(session)
        fecha_visible = extract_fecha_visible(soup)
        links = collect_notice_links_from_home(soup)
        
    if not links:
        st.error("No se encontraron avisos de sociedades en la última edición.")
    else:
        st.success(f"✅ Se encontraron {len(links)} avisos correspondientes al {fecha_visible or 'último boletín'}.")
        
        progress_bar = st.progress(0)
        status_text = st.empty()
        
        registros = []
        for i, item in enumerate(links, 1):
            status_text.text(f"Procesando ({i}/{len(links)}): {item['empresa'] if 'empresa' in item else item['titulo_link'][:40]}...")
            try:
                parsed = parse_notice(item["url"], session, item["tipo_objetivo"], item["titulo_link"])
                registros.append(parsed)
            except Exception as e:
                pass # Ignorar errores individuales en la app web
            
            progress_bar.progress(i / len(links))
            time.sleep(PAUSA_ENTRE_REQUESTS)
            
        status_text.text("¡Extracción terminada! Generando archivo Excel...")
        
        if registros:
            excel_buffer = create_excel_buffer(registros, fecha_visible)
            
            fecha_limpia = re.sub(r"[^\w]", "_", fecha_visible) if fecha_visible else "ultima_edicion"
            nombre_archivo = f"constituciones_{fecha_limpia}.xlsx"
            
            st.balloons()
            st.success("¡Archivo listo para descargar!")
            st.download_button(
                label="⬇️ Descargar Excel",
                data=excel_buffer,
                file_name=nombre_archivo,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
        else:
            st.warning("No se pudieron extraer datos de los enlaces encontrados.")
