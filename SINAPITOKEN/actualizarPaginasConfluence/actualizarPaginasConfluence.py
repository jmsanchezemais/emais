# ────────────────────────────────────────────────────────────
# Este script actualiza páginas de Confluence con datos de Jira basándose en un listado de URLs.
# Para cada página, se hace un backup local y en Confluence antes de modificarla.
# ────────────────────────────────────────────────────────────

import os
import requests
import json
import sys
from bs4 import BeautifulSoup
from urllib.parse import urlparse
from datetime import datetime
import re

# ────────────────────────────────────────────────────────────
# CONFIGURACIÓN
# ────────────────────────────────────────────────────────────
EMAIL = os.getenv("JIRA_EMAIL", "TU_EMAIL").strip()
API_TOKEN = os.getenv("JIRA_API_TOKEN", "TU_API_TOKEN").strip()
SITE = os.getenv("ATLASSIAN_SITE", "https://emais.atlassian.net").rstrip("/")

BACKUP_FOLDER = "backups"
os.makedirs(BACKUP_FOLDER, exist_ok=True)

CONFLUENCE_BACKUP_PAGE_ID = "961249281"  # Carpeta/Parent de backup en Confluence

CONFLUENCE_PAGES = [
    "https://emais.atlassian.net/wiki/spaces/PMO/pages/856031233/Tailor-EMAIS-2026-001+Requerimientos+Saneamiento+t+cnico",
    "https://emais.atlassian.net/wiki/spaces/PMO/pages/864845825/Tailor-EMAIS-2026-002+Siniestros+Saneamiento+t+cnico",
    "https://emais.atlassian.net/wiki/spaces/PMO/pages/864845833/Tailor-EMAIS-2026-003-Mis+Tareas",
    "https://emais.atlassian.net/wiki/spaces/PMO/pages/824836097/TAIL-DOVALUE-2026-001+Mantenimiento+Formalizaciones+MyClossing",
    "https://emais.atlassian.net/wiki/spaces/PMO/pages/825262081/TAIL-BC-2026-001+Agile+BDC+Mantenimiento+evolutivo+Tailor",
    "https://emais.atlassian.net/wiki/spaces/PMO/pages/860553217/TAIL-BC-2026-002+PROY-802+Implementaci+n+Herramienta+Scoring+Reputacional+BC",
    "https://emais.atlassian.net/wiki/spaces/PMO/pages/933396481/TAIL-BC-2026-003+PROY-914+Soporte+Migraci+n+S+4+Hana",
    "https://emais.atlassian.net/wiki/spaces/PMO/pages/860749825/FARO-SVH-2025-001-PROY-2241+Adaptaci+n+FARO+para+adecuaciones+Promociones+VSyA+Fase+3",
    "https://emais.atlassian.net/wiki/spaces/PMO/pages/861896705/FARO-SVH-2025-002-Incidencias+de+Proyectos+en+Garant+a",
    "https://emais.atlassian.net/wiki/spaces/PMO/pages/897024027/FARO-SVH-2025-003-PROY-2267-Estados+contextuales+proceso+presupuesto+y+facturaci+n+de+estos+procesos",
    "https://emais.atlassian.net/wiki/spaces/PMO/pages/898203650/FARO-SVH-2025-004-PROY-2268-Campo+observaciones+proceso+presupuesto",
    "https://emais.atlassian.net/wiki/spaces/PMO/pages/904069123/FARO-SVH-2026-002-PROY-2150+Privacidad+-+FARO",
    "https://emais.atlassian.net/wiki/spaces/PMO/pages/903806977/FARO-SVH-2026-001-PROY-2306-Modificar+Tarifario+en+FARO+para+grandes+adecuaciones",
    "https://emais.atlassian.net/wiki/spaces/PMO/pages/868122625/JIRA-EMAIS-2025-000-Sincronizador+Jira",
    "https://emais.atlassian.net/wiki/spaces/PMO/pages/839712795/JIRA-EMAIS-2025-005-Gesti+n+de+Ausencias",
    "https://emais.atlassian.net/wiki/spaces/PMO/pages/839548935/JIRA-EMAIS-2025-006-Jira+para+Sistemas",
    "https://emais.atlassian.net/wiki/spaces/PMO/pages/895025153/JIRA-EMAIS-2026-007-Gesti+n+de+la+demanda+jira+y+Confluence",
    "https://emais.atlassian.net/wiki/spaces/PMO/pages/904232962/HerramientaDelEmpleado-EMAIS-2026-008",
    "https://emais.atlassian.net/wiki/spaces/PMO/pages/904364033/JIRA-EMAIS-2026-009-Gesti+n+de+Proyectos+Jira+y+Confluence",
    "https://emais.atlassian.net/wiki/spaces/PMO/pages/909213697/JIRA+CDMdePBI-Emais-2026-010-+Desarrollo+para+Control+presupuestario",
]

AUTH = (EMAIL, API_TOKEN)
HEADERS = {
    "Content-Type": "application/json",
    "Accept": "application/json",
}

# ────────────────────────────────────────────────────────────
# Funciones auxiliares
# ────────────────────────────────────────────────────────────
def get_page_id(url):
    return url.rstrip("/").split("/")[-2]

def normalize_label(label):
    return re.sub(r"\s+", " ", label or "").strip().lower().rstrip(":")

def extract_issue_key_from_ppm_cell(cell):
    # Caso 1: enlace HTML clásico
    a_tag = cell.find("a")
    if a_tag and a_tag.get("href"):
        href = a_tag["href"]
        match = re.search(r"/browse/([A-Z][A-Z0-9]+-\d+)", href)
        if match:
            return match.group(1)
        candidate = href.rstrip("/").split("/")[-1]
        if re.fullmatch(r"[A-Z][A-Z0-9]+-\d+", candidate):
            return candidate

    # Caso 2: macro de Confluence/Jira (ac:structured-macro -> ac:parameter name="key")
    for param in cell.find_all("ac:parameter"):
        if (param.get("ac:name") or "").strip().lower() == "key":
            key = param.get_text(strip=True)
            if re.fullmatch(r"[A-Z][A-Z0-9]+-\d+", key):
                return key

    # Caso 3: fallback por patrón en el texto visible de la celda
    text = cell.get_text(" ", strip=True)
    match = re.search(r"\b([A-Z][A-Z0-9]+-\d+)\b", text)
    if match:
        return match.group(1)

    return None

def find_issue_key_in_page(soup):
    # 1) Buscar por fila etiquetada como PPM en cualquier tabla
    for row in soup.find_all("tr"):
        cols = row.find_all(["td", "th"])
        if len(cols) < 2:
            continue
        label = normalize_label(cols[0].get_text(" ", strip=True))
        if label == "ppm":
            issue_key = extract_issue_key_from_ppm_cell(cols[1])
            if issue_key:
                return issue_key, "fila PPM"

    # 2) Buscar macro Jira con parámetro key en todo el contenido
    for param in soup.find_all("ac:parameter"):
        if (param.get("ac:name") or "").strip().lower() == "key":
            key = param.get_text(strip=True)
            if re.fullmatch(r"[A-Z][A-Z0-9]+-\d+", key):
                return key, "macro Jira"

    # 3) Buscar enlaces /browse/KEY en cualquier parte
    for a_tag in soup.find_all("a"):
        href = a_tag.get("href") or ""
        match = re.search(r"/browse/([A-Z][A-Z0-9]+-\d+)", href)
        if match:
            return match.group(1), "enlace browse"

    # 4) Fallback: detectar patrón KEY-123 en el texto completo
    text = soup.get_text(" ", strip=True)
    match = re.search(r"\b([A-Z][A-Z0-9]+-\d+)\b", text)
    if match:
        return match.group(1), "texto"

    return None, None

def format_jira_value(value):
    if value is None:
        return ""
    if isinstance(value, str):
        return value
    if isinstance(value, (int, float, bool)):
        return str(value)
    if isinstance(value, dict):
        for key in ("name", "value", "displayName"):
            if key in value and value[key] is not None:
                return str(value[key])
        return json.dumps(value, ensure_ascii=False)
    if isinstance(value, list):
        parts = [format_jira_value(v) for v in value]
        parts = [p for p in parts if p]
        return ", ".join(parts)
    return str(value)

def validate_confluence_access():
    """Fail fast if credentials are valid but user cannot access Confluence."""
    test_url = f"{SITE}/wiki/rest/api/user/current"
    try:
        r = requests.get(test_url, auth=AUTH, headers=HEADERS, timeout=30)
        r.raise_for_status()
        return
    except requests.exceptions.HTTPError as e:
        status = e.response.status_code if e.response is not None else "?"
        detail = ""
        if e.response is not None:
            try:
                payload = e.response.json()
                detail = payload.get("message", "")
            except ValueError:
                detail = (e.response.text or "").strip()
        print("No se pudo validar acceso a Confluence.")
        print(f"HTTP {status} en {test_url}")
        if detail:
            print(f"Detalle: {detail}")
        print("Revisa que el API token pertenezca a un usuario con licencia/acceso de Confluence.")
        print("También puedes exportar JIRA_EMAIL y JIRA_API_TOKEN para forzar credenciales actuales.")
        sys.exit(1)

def backup_local(page_id, content):
    with open(f"{BACKUP_FOLDER}/page_{page_id}.html", "w", encoding="utf-8") as f:
        f.write(content)

def backup_confluence(page_title, content):
    safe_title = re.sub(r'[<>:"/\\|?*]', '_', page_title)
    timestamp = datetime.now().strftime("%Y%m%d%H%M%S")
    backup_title = f"Backup - {safe_title} - {timestamp}"

    data = {
        "type": "page",
        "title": backup_title,
        "ancestors": [{"id": CONFLUENCE_BACKUP_PAGE_ID}],
        "space": {"key": "PMO"},
        "body": {"storage": {"value": content, "representation": "storage"}}
    }
    url = f"{SITE}/wiki/rest/api/content/"
    try:
        r = requests.post(url, auth=AUTH, headers=HEADERS, data=json.dumps(data))
        r.raise_for_status()
        print(f"Backup en Confluence creado para '{page_title}'")
    except requests.exceptions.HTTPError as e:
        print(f"No se pudo crear backup en Confluence para '{page_title}': {e}")

def get_page_content(page_id):
    url = f"{SITE}/wiki/rest/api/content/{page_id}?expand=body.storage,version,title"
    r = requests.get(url, auth=AUTH, headers=HEADERS)
    r.raise_for_status()
    return r.json()

def update_page(page_id, new_content, version):
    url = f"{SITE}/wiki/rest/api/content/{page_id}"
    data = {
        "id": page_id,
        "type": "page",
        "title": new_content['title'],
        "body": {"storage": {"value": new_content['body'], "representation": "storage"}},
        "version": {"number": version + 1}
    }
    r = requests.put(url, auth=AUTH, headers=HEADERS, data=json.dumps(data))
    r.raise_for_status()
    print(f"Página {page_id} actualizada con éxito")

def get_jira_data(issue_key):
    url = f"{SITE}/rest/api/2/issue/{issue_key}"
    r = requests.get(url, auth=AUTH, headers=HEADERS)
    r.raise_for_status()
    return r.json()

# ────────────────────────────────────────────────────────────
# Función principal para procesar cada página
# ────────────────────────────────────────────────────────────
def process_page(url):
    page_id = get_page_id(url)
    print(f"Procesando página {page_id} ...")

    try:
        page_data = get_page_content(page_id)
        html_content = page_data['body']['storage']['value']

        backup_local(page_id, html_content)
        backup_confluence(page_data['title'], html_content)

        soup = BeautifulSoup(html_content, "html.parser")
        table = soup.find("table")
        if not table:
            print(f"No se encontró tabla en {page_id}")
            return

        # Buscar issue_key en toda la página para cubrir variaciones de estructura
        issue_key, source = find_issue_key_in_page(soup)

        jira_data = None
        if issue_key:
            jira_data = get_jira_data(issue_key)
            print(f"Datos Jira obtenidos para {issue_key} ({source})")
        else:
            print(f"No se encontró issue key de Jira en {page_id} (ni en fila PPM ni en macros/enlaces)")

        # Campos a actualizar
        campos = [
            ("PROY - COD. Interno", "customfield_12664"),
            ("Resumen", "summary"),
            ("PROY - Área", "customfield_12620"),
            ("PROY - Año", "customfield_12622"),
            ("PROY - COD. Cliente", "customfield_12665"),
            ("Descripción", "description"),
            ("PROY - Inicio previsto", "customfield_12625"),
            ("PROY - Fin previsto", "customfield_12626"),
            ("PROY - Pág. Proyecto", "customfield_12627"),
            ("PROY - Proyecto Jira", "customfield_12628"),
            ("PROY - Presupuesto", "customfield_12663"),
            ("Estado", "status")
        ]

        existing_labels = [td.get_text(strip=True) for td in table.find_all("td")[::2]]

        for label, field in campos:
            row = None
            for r in table.find_all("tr"):
                cols = r.find_all("td")
                if len(cols) >= 2 and cols[0].get_text(strip=True) == label:
                    row = cols
                    break

            value = ""
            if jira_data:
                if field == "status":
                    value = jira_data.get("fields", {}).get("status", {}).get("name", "")
                elif field in ["summary", "description"]:
                    value = jira_data.get("fields", {}).get(field, "")
                else:
                    value = jira_data.get("fields", {}).get(field, "")

            value_text = format_jira_value(value)

            if row:
                row[1].clear()
                row[1].append(value_text)
            else:
                new_row = soup.new_tag("tr")
                td_label = soup.new_tag("td")
                td_label.string = label
                td_value = soup.new_tag("td")
                td_value.string = value_text
                new_row.append(td_label)
                new_row.append(td_value)
                table.append(new_row)

        new_html = str(soup)
        update_page(page_id, {"title": page_data['title'], "body": new_html}, page_data['version']['number'])

    except requests.exceptions.HTTPError as e:
        print(f"Error procesando {url}: {e}")

# ────────────────────────────────────────────────────────────
# Ejecutar script para todas las páginas
# ────────────────────────────────────────────────────────────
validate_confluence_access()
for page_url in CONFLUENCE_PAGES:
    process_page(page_url)