# ────────────────────────────────────────────────────────────
# Este script recorre todas las páginas dentro de la carpeta raíz determinada por la página de referencia,
# busca la tabla con los datos del proyecto, extrae el número de issue del PPM, 
# obtiene los datos actualizados desde Jira y actualiza la tabla en Confluence si hay cambios.
# ────────────────────────────────────────────────────────────


import os
import requests
import json
import sys
from bs4 import BeautifulSoup
import re

# ────────────────────────────────────────────────────────────
# CONFIGURACIÓN
# ────────────────────────────────────────────────────────────
EMAIL = os.getenv("JIRA_EMAIL", "TU_EMAIL").strip()
API_TOKEN = os.getenv("JIRA_API_TOKEN", "TU_API_TOKEN").strip()
SITE = os.getenv("ATLASSIAN_SITE", "https://emais.atlassian.net").rstrip("/")

REFERENCE_PAGE_ID = "960266260"  # Página de referencia dentro de la carpeta padre

AUTH = (EMAIL, API_TOKEN)
HEADERS = {
    "Content-Type": "application/json",
    "Accept": "application/json",
}

# ────────────────────────────────────────────────────────────
# UTILIDADES
# ────────────────────────────────────────────────────────────
def normalize(text):
    return re.sub(r"\s+", " ", text or "").strip()

def normalize_label(label):
    return normalize(label).lower().rstrip(":")

def format_jira_value(value):
    if value is None:
        return ""
    if isinstance(value, str):
        return value
    if isinstance(value, (int, float, bool)):
        return str(value)
    if isinstance(value, dict):
        for key in ("name", "value", "displayName"):
            if key in value and value[key]:
                return str(value[key])
        return ""
    if isinstance(value, list):
        return ", ".join(filter(None, [format_jira_value(v) for v in value]))
    return str(value)

# ────────────────────────────────────────────────────────────
# CONFLUENCE
# ────────────────────────────────────────────────────────────
def get_page_ancestors(page_id):
    url = f"{SITE}/wiki/rest/api/content/{page_id}?expand=ancestors,title"
    r = requests.get(url, auth=AUTH, headers=HEADERS)
    r.raise_for_status()
    return r.json().get("ancestors", [])

def get_traversal_root_id(reference_page_id):
    ancestors = get_page_ancestors(reference_page_id)
    if ancestors:
        return str(ancestors[-1].get("id"))
    return reference_page_id

def fetch_child_items(content_id, child_type):
    items = []
    url = f"{SITE}/wiki/rest/api/content/{content_id}/child/{child_type}?limit=100"

    while url:
        r = requests.get(url, auth=AUTH, headers=HEADERS)
        r.raise_for_status()
        data = r.json()
        items.extend(data.get("results", []))

        next_link = data.get("_links", {}).get("next")
        url = SITE + next_link if next_link else None

    return items

def get_all_pages_recursive(root_id):
    """Obtiene todas las páginas dentro de una carpeta raíz y sus subcarpetas."""
    all_pages = []
    stack = [str(root_id)]
    seen_folders = set()

    while stack:
        folder_id = stack.pop()
        if folder_id in seen_folders:
            continue
        seen_folders.add(folder_id)

        for page in fetch_child_items(folder_id, "page"):
            all_pages.append(page)

        for child_folder in fetch_child_items(folder_id, "folder"):
            child_folder_id = str(child_folder.get("id", ""))
            if child_folder_id:
                stack.append(child_folder_id)

    return all_pages

def get_page_content(page_id):
    url = f"{SITE}/wiki/rest/api/content/{page_id}?expand=body.storage,version,title"
    r = requests.get(url, auth=AUTH, headers=HEADERS)
    r.raise_for_status()
    return r.json()

def update_page(page_id, title, body, version):
    url = f"{SITE}/wiki/rest/api/content/{page_id}"
    data = {
        "id": page_id,
        "type": "page",
        "title": title,
        "body": {
            "storage": {
                "value": body,
                "representation": "storage"
            }
        },
        "version": {"number": version + 1}
    }
    r = requests.put(url, auth=AUTH, headers=HEADERS, data=json.dumps(data))
    r.raise_for_status()

# ────────────────────────────────────────────────────────────
# JIRA
# ────────────────────────────────────────────────────────────
def get_jira_data(issue_key):
    url = f"{SITE}/rest/api/2/issue/{issue_key}"
    r = requests.get(url, auth=AUTH, headers=HEADERS)
    r.raise_for_status()
    return r.json()

# ────────────────────────────────────────────────────────────
# EXTRAER ISSUE DESDE PPM (ÚNICA FUENTE)
# ────────────────────────────────────────────────────────────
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

    # Caso 2: macro Jira en Confluence dentro de la celda PPM
    for param in cell.find_all("ac:parameter"):
        if (param.get("ac:name") or "").strip().lower() == "key":
            key = param.get_text(strip=True)
            if re.fullmatch(r"[A-Z][A-Z0-9]+-\d+", key):
                return key

    # Caso 3: patrón en texto visible de la celda PPM
    text = cell.get_text(" ", strip=True)
    match = re.search(r"\b([A-Z][A-Z0-9]+-\d+)\b", text)
    if match:
        return match.group(1)

    return None

def find_issue_key_from_ppm_in_page(soup):
    for row in soup.find_all("tr"):
        cols = row.find_all(["td", "th"])
        if len(cols) < 2:
            continue

        label = normalize_label(cols[0].get_text(" ", strip=True))
        if label == "ppm":
            return extract_issue_key_from_ppm_cell(cols[1])

    return None

# ────────────────────────────────────────────────────────────
# MAPEO CAMPOS
# ────────────────────────────────────────────────────────────
CAMPOS = [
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
    ("Estado", "status"),
]

# ────────────────────────────────────────────────────────────
# PROCESAR PÁGINA
# ────────────────────────────────────────────────────────────
def process_page(page):
    page_id = page["id"]

    if page_id == REFERENCE_PAGE_ID:
        return

    print(f"Procesando {page_id}...")

    data = get_page_content(page_id)
    html = data["body"]["storage"]["value"]

    soup = BeautifulSoup(html, "html.parser")
    table = soup.find("table")

    if not table:
        print("  → Sin tabla, se omite")
        return

    issue_key = find_issue_key_from_ppm_in_page(soup)
    if not issue_key:
        print("  → Sin PPM, se omite")
        return

    jira = get_jira_data(issue_key)
    changed = False

    for label, field in CAMPOS:
        for row in table.find_all("tr"):
            cols = row.find_all("td")
            if len(cols) < 2:
                continue

            if normalize(cols[0].get_text()) == label:
                if field == "status":
                    new_value = format_jira_value(jira["fields"]["status"]["name"])
                else:
                    new_value = format_jira_value(jira["fields"].get(field))

                current_value = normalize(cols[1].get_text())
                if current_value != normalize(new_value):
                    cols[1].clear()
                    cols[1].append(new_value)
                    changed = True
                    print(f"  → Cambio en '{label}'")

    if changed:
        update_page(page_id, data["title"], str(soup), data["version"]["number"])
        print("  ✅ Página actualizada")
    else:
        print("  ✓ Sin cambios")

# ────────────────────────────────────────────────────────────
# MAIN
# ────────────────────────────────────────────────────────────
def main():
    print("Obteniendo páginas...")
    root_id = get_traversal_root_id(REFERENCE_PAGE_ID)
    pages = [page for page in get_all_pages_recursive(root_id) if page.get("id") != REFERENCE_PAGE_ID]
    print(f"Raíz de recorrido: {root_id}")
    print(f"Total páginas: {len(pages)}\n")

    for page in pages:
        process_page(page)

if __name__ == "__main__":
    main()