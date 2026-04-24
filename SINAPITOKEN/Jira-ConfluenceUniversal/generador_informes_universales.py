"""Generador Universal de Informes Inteligentes: Jira → Confluence

Script completamente genérico que genera informes ejecutivos profesionales
para CUALQUIER proyecto Jira, usando análisis inteligente con Azure OpenAI
y publicando en Confluence con estructura obligatoria (plantilla).

SOLO EDITA ESTOS PARÁMETROS para cambiar de proyecto:
    ├─ PROJECT_KEY: Clave del proyecto en Jira (ej: VP, PA20, BP)
    ├─ CONFLUENCE_SPACE: ID del espacio Confluence donde publicar
    └─ Opcionalmente: CONFLUENCE_TEMPLATE_PAGE_ID, CONFLUENCE_HOMEPAGE_ID

Uso:
    python generador_informes_universales.py
    python generador_informes_universales.py --title "Mi Proyecto - Informe Final"
    python generador_informes_universales.py --max-issues 3000 --max-changelog-issues 500
"""

import argparse
import html
import json
import os
import re
from collections import Counter, defaultdict
from datetime import datetime

import requests
from requests.auth import HTTPBasicAuth


# ═══════════════════════════════════════════════════════════════════════════
# 🔧 CONFIGURACIÓN: EDITA ESTOS VALORES PARA CAMBIAR DE PROYECTO
# ═══════════════════════════════════════════════════════════════════════════

# Credenciales Jira/Confluence (no cambiar, se usan variables de entorno)
EMAIL = os.getenv("JIRA_EMAIL", "TU_EMAIL").strip()
API_TOKEN = os.getenv(
    "JIRA_API_TOKEN",
    "TU_API_TOKEN",
)
SITE = os.getenv("ATLASSIAN_SITE", "https://emais.atlassian.net")

# ════════════════════════════════════════════════════════════════════════════
# PARÁMETROS PRINCIPALES A CAMBIAR POR PROYECTO
# ════════════════════════════════════════════════════════════════════════════
PROJECT_KEY = os.getenv("JIRA_PROJECT_KEY", "PA20")  # ← CAMBIAR AQUÍ
CONFLUENCE_SPACE = os.getenv("CONFLUENCE_SPACE", "~712020e5c607c90bd746759341887953fb572b")  # ← CAMBIAR AQUÍ

# Parámetros opcionales (tienen valores por defecto razonables)
CONFLUENCE_HOMEPAGE_ID = os.getenv("CONFLUENCE_HOMEPAGE_ID", "25035266")
CONFLUENCE_TEMPLATE_PAGE_ID = os.getenv("CONFLUENCE_TEMPLATE_PAGE_ID", "836042769")

# ════════════════════════════════════════════════════════════════════════════
# CONFIGURACIÓN AZURE OPENAI
# ════════════════════════════════════════════════════════════════════════════
AZURE_OPENAI_API_KEY = os.getenv("AZURE_OPENAI_API_KEY", "")
AZURE_OPENAI_ENDPOINT = os.getenv("AZURE_OPENAI_ENDPOINT", "")
AZURE_OPENAI_DEPLOYMENT = os.getenv("AZURE_OPENAI_DEPLOYMENT", "")
AZURE_OPENAI_API_VERSION = os.getenv("AZURE_OPENAI_API_VERSION", "2024-06-01")
AZURE_MAX_OUTPUT_TOKENS = int(os.getenv("AZURE_MAX_OUTPUT_TOKENS", "6000"))

# ════════════════════════════════════════════════════════════════════════════
# CONFIGURACIÓN AVANZADA (no cambiar normalmente)
# ════════════════════════════════════════════════════════════════════════════
DEFAULT_TITLE = f"Proyecto {PROJECT_KEY} - Informe Ejecutivo Inteligente ({datetime.now():%Y-%m-%d})"

AUTH = HTTPBasicAuth(EMAIL, API_TOKEN)
HEADERS = {
    "Accept": "application/json",
    "Content-Type": "application/json",
}

DONE_STATUSES = {
    "done", "closed", "resolved", "hecho", "finalizado", "cerrado", "completado",
}

APPROVAL_KEYWORDS = ("valid", "aprob", "pm", "rrhh", "rechaz")
EVENT_KEYWORDS = ("cliente", "demo", "uat", "golive", "go-live", "formacion", "formación", "reunion", "reunión")
RISK_KEYWORDS = ("riesgo", "risk", "impacto", "mitig")


# ═══════════════════════════════════════════════════════════════════════════
# FUNCIONES AUXILIARES
# ═══════════════════════════════════════════════════════════════════════════

def issue_url(issue_key):
    return f"{SITE}/browse/{issue_key}"


def truncate_text(value, max_chars):
    if not value:
        return ""
    if len(value) <= max_chars:
        return value
    return value[:max_chars] + "\n...[truncado]"


def extract_adf_text(adf):
    if not adf:
        return ""
    chunks = []
    def walk(node):
        if isinstance(node, dict):
            if node.get("type") == "text" and node.get("text"):
                chunks.append(node["text"])
            for val in node.values():
                walk(val)
        elif isinstance(node, list):
            for item in node:
                walk(item)
    walk(adf)
    return " ".join(chunks).strip()


# ═══════════════════════════════════════════════════════════════════════════
# EXTRACCIÓN DE DATOS DESDE JIRA
# ═══════════════════════════════════════════════════════════════════════════

def get_issues(max_issues=1000):
    """Obtiene todos los issues del proyecto desde Jira API v3."""
    url = f"{SITE}/rest/api/3/search/jql"
    fields = [
        "summary", "description", "issuetype", "status", "priority",
        "created", "updated", "duedate", "issuelinks", "labels",
        "parent", "assignee", "reporter", "components", "resolutiondate",
    ]

    all_issues = []
    next_page_token = None
    page_size = 100

    while len(all_issues) < max_issues:
        payload = {
            "jql": f"project = {PROJECT_KEY} ORDER BY created ASC",
            "maxResults": page_size,
            "fields": fields,
        }
        if next_page_token:
            payload["nextPageToken"] = next_page_token

        resp = requests.post(url, headers=HEADERS, auth=AUTH, data=json.dumps(payload), timeout=60)
        if resp.status_code != 200:
            raise RuntimeError(f"Error obteniendo issues: {resp.text}")

        data = resp.json()
        page_issues = data.get("issues", [])
        all_issues.extend(page_issues)

        next_page_token = data.get("nextPageToken")
        if not page_issues or not next_page_token:
            break

    return all_issues[:max_issues]


def get_issue_changelog(issue_key):
    """Obtiene el historial de cambios de un issue."""
    url = f"{SITE}/rest/api/3/issue/{issue_key}/changelog"
    start_at = 0
    changelog = []

    while True:
        params = {"startAt": start_at, "maxResults": 100}
        resp = requests.get(url, headers=HEADERS, auth=AUTH, params=params, timeout=60)
        if resp.status_code != 200:
            return changelog

        data = resp.json()
        values = data.get("values", [])
        changelog.extend(values)

        if start_at + len(values) >= data.get("total", 0) or not values:
            break
        start_at += len(values)

    return changelog


def infer_blocking_relation(link):
    """Detecta si un vínculo es de bloqueo."""
    link_type = (link.get("type") or {}).get("name", "").lower()
    if "block" in link_type:
        return True
    outward_desc = (link.get("type") or {}).get("outward", "").lower()
    inward_desc = (link.get("type") or {}).get("inward", "").lower()
    return "block" in outward_desc or "block" in inward_desc


# ═══════════════════════════════════════════════════════════════════════════
# ANÁLISIS INTELIGENTE DEL PROYECTO
# ═══════════════════════════════════════════════════════════════════════════

def build_intelligence_context(issues, max_changelog_issues=300):
    """Construye contexto inteligente del proyecto: flujos, riesgos, bloqueantes, etc."""
    status_counts = Counter()
    type_counts = Counter()
    assignee_counts = Counter()
    reporter_counts = Counter()
    priority_counts = Counter()

    links_all = []
    blockers = []
    risks = []
    events = []
    timeline = []

    project_start = None
    project_end = None
    children_by_parent = defaultdict(list)

    # Análisis por issue
    for issue in issues:
        key = issue.get("key", "")
        fields = issue.get("fields", {})

        summary = fields.get("summary", "")
        summary_lower = summary.lower()
        desc_text = extract_adf_text(fields.get("description"))
        full_text_lower = f"{summary} {desc_text} {' '.join(fields.get('labels', []))}".lower()

        status_name = (fields.get("status") or {}).get("name", "Desconocido")
        type_name = (fields.get("issuetype") or {}).get("name", "Desconocido")
        priority_name = (fields.get("priority") or {}).get("name", "Sin prioridad")

        status_counts[status_name] += 1
        type_counts[type_name] += 1
        priority_counts[priority_name] += 1

        assignee_name = ((fields.get("assignee") or {}).get("displayName") or "Sin asignar").strip()
        reporter_name = ((fields.get("reporter") or {}).get("displayName") or "Sin reportero").strip()
        assignee_counts[assignee_name] += 1
        reporter_counts[reporter_name] += 1

        created = fields.get("created")
        due = fields.get("duedate")
        resolution_date = fields.get("resolutiondate")

        if created:
            if not project_start or created < project_start:
                project_start = created
            timeline.append(f"{created[:10]} | {key} | {summary} | estado: {status_name} | {issue_url(key)}")

        if due:
            if not project_end or due > project_end:
                project_end = due
            timeline.append(f"{due} | {key} | Vencimiento | {issue_url(key)}")

        if resolution_date:
            resolution_day = resolution_date[:10]
            if not project_end or resolution_day > project_end:
                project_end = resolution_day

        parent = (fields.get("parent") or {}).get("key")
        if parent:
            children_by_parent[parent].append(key)

        # Vínculos
        for link in fields.get("issuelinks", []):
            outward = (link.get("outwardIssue") or {}).get("key")
            inward = (link.get("inwardIssue") or {}).get("key")
            relation_name = (link.get("type") or {}).get("name", "relacionado")

            if outward:
                links_all.append(f"{key} -> {outward} ({relation_name})")
            if inward:
                links_all.append(f"{inward} -> {key} ({relation_name})")

            if infer_blocking_relation(link):
                if outward:
                    blockers.append(f"{key} bloquea {outward} | {issue_url(key)}")
                if inward:
                    blockers.append(f"{inward} bloquea {key} | {issue_url(inward)}")

        if any(k in full_text_lower for k in RISK_KEYWORDS) or "riesgo" in type_name.lower():
            risks.append(f"{key} | {summary} | {issue_url(key)}")

        if any(k in summary_lower for k in EVENT_KEYWORDS):
            events.append(f"{key} | {summary} | {issue_url(key)}")

    # Progreso por tipología
    progress_by_type = []
    for issue_type in sorted(type_counts.keys()):
        total = sum(1 for i in issues if (i.get("fields", {}).get("issuetype") or {}).get("name", "") == issue_type)
        done = sum(1 for i in issues 
                   if ((i.get("fields", {}).get("issuetype") or {}).get("name", "") == issue_type and 
                       ((i.get("fields", {}).get("status") or {}).get("name", "")).lower() in DONE_STATUSES))
        pct = round((done / total) * 100, 1) if total else 0
        progress_by_type.append(f"{issue_type}: {done}/{total} ({pct}%)")

    # Flujos y validadores
    flow_transitions = Counter()
    validators = Counter()
    approvals_per_type = defaultdict(Counter)

    analyzed = 0
    for issue in issues:
        if analyzed >= max_changelog_issues:
            break
        issue_key = issue.get("key", "")
        issue_type = ((issue.get("fields", {}).get("issuetype") or {}).get("name", "Desconocido"))
        changelog = get_issue_changelog(issue_key)
        analyzed += 1

        for entry in changelog:
            author = ((entry.get("author") or {}).get("displayName") or "Desconocido").strip()
            for item in entry.get("items", []):
                if item.get("field") != "status":
                    continue
                from_str = item.get("fromString") or "(origen)"
                to_str = item.get("toString") or "(destino)"
                flow_transitions[f"{from_str} -> {to_str}"] += 1

                if any(k in to_str.lower() for k in APPROVAL_KEYWORDS):
                    validators[author] += 1
                    approvals_per_type[issue_type][author] += 1

    # Compilar contexto
    summary = {
        "issues_total": len(issues),
        "status_counts": dict(status_counts),
        "type_counts": dict(type_counts),
        "priority_counts": dict(priority_counts),
        "project_start": project_start[:10] if project_start else "N/A",
        "project_end": project_end if project_end else "N/A",
        "top_assignees": assignee_counts.most_common(15),
        "top_reporters": reporter_counts.most_common(15),
    }

    context_parts = {
        "resumen": json.dumps(summary, ensure_ascii=False, indent=2),
        "progress_by_type": "\n".join(progress_by_type),
        "parent_child": "\n".join([f"{p} -> hijos: {', '.join(children)} | {issue_url(p)}" for p, children in children_by_parent.items()]) or "Sin relaciones parent-child.",
        "links": "\n".join(sorted(set(links_all))[:300]) or "Sin vínculos detectados.",
        "flows": "\n".join([f"{k}: {v}" for k, v in flow_transitions.most_common(120)]) or "Sin transiciones detectadas.",
        "validators": "\n".join([f"{name}: {count} aprobaciones" for name, count in validators.most_common(25)]) or "Sin validadores detectados.",
        "validators_by_type": "\n".join([f"{t}: {', '.join([f'{n} ({v})' for n, v in c.most_common(5)])}" for t, c in approvals_per_type.items()]) or "Sin validadores por tipología.",
        "risks": "\n".join(sorted(set(risks))[:120]) or "Sin riesgos detectados.",
        "blockers": "\n".join(sorted(set(blockers))[:120]) or "Sin bloqueantes detectados.",
        "events": "\n".join(sorted(set(events))[:120]) or "Sin eventos cliente detectados.",
        "timeline": "\n".join(sorted(set(timeline))[:240]) or "Sin hitos detectados.",
    }

    return context_parts


# ═══════════════════════════════════════════════════════════════════════════
# GENERACIÓN CON AZURE OPENAI
# ═══════════════════════════════════════════════════════════════════════════

def extract_ai_content(response_json):
    """Extrae contenido de respuesta Azure OpenAI."""
    output = response_json.get("output", [])
    if isinstance(output, list):
        parts = []
        for block in output:
            if isinstance(block, dict):
                for item in block.get("content", []) or []:
                    if isinstance(item, dict) and item.get("type") in ("output_text", "text"):
                        if item.get("text"):
                            parts.append(item["text"])
        if parts:
            return "\n".join(parts).strip()

    choices = response_json.get("choices", [])
    if choices and choices[0].get("message", {}).get("content"):
        content = choices[0]["message"]["content"]
        return content.strip() if isinstance(content, str) else "\n".join(str(c.get("text", "")) for c in content if isinstance(c, dict))

    return ""


def get_template_page_storage(page_id):
    """Lee la plantilla de Confluence."""
    url = f"{SITE}/wiki/rest/api/content/{page_id}"
    resp = requests.get(url, headers=HEADERS, auth=AUTH, params={"expand": "title,body.storage"}, timeout=60)
    if resp.status_code != 200:
        raise RuntimeError(f"No se pudo leer plantilla {page_id}: {resp.text}")
    data = resp.json()
    return {"title": data.get("title", "Plantilla"), "html": data.get("body", {}).get("storage", {}).get("value", "")}


def extract_template_headings(template_html):
    """Extrae encabezados de la plantilla."""
    if not template_html:
        return []
    matches = re.findall(r"<h[1-6][^>]*>(.*?)</h[1-6]>", template_html, flags=re.IGNORECASE | re.DOTALL)
    headings = []
    for raw in matches:
        text = re.sub(r"<[^>]+>", "", raw)
        text = html.unescape(text).replace("\xa0", " ")
        text = re.sub(r"\s+", " ", text).strip()
        if text:
            headings.append(text)
    return list(dict.fromkeys(headings))


def call_ai(prompt):
    """Llama a Azure OpenAI para generar informe."""
    if not all([AZURE_OPENAI_API_KEY, AZURE_OPENAI_ENDPOINT, AZURE_OPENAI_DEPLOYMENT]):
        raise RuntimeError("Falta configuración Azure OpenAI.")

    endpoint = AZURE_OPENAI_ENDPOINT.rstrip("/")
    headers_ai = {"api-key": AZURE_OPENAI_API_KEY, "Content-Type": "application/json"}

    if endpoint.endswith("/openai/v1"):
        url = f"{endpoint}/responses"
        payload = {
            "model": AZURE_OPENAI_DEPLOYMENT,
            "input": prompt,
            "temperature": 0.1,
            "max_output_tokens": AZURE_MAX_OUTPUT_TOKENS,
        }
    else:
        url = f"{endpoint}/openai/deployments/{AZURE_OPENAI_DEPLOYMENT}/chat/completions?api-version={AZURE_OPENAI_API_VERSION}"
        payload = {
            "model": AZURE_OPENAI_DEPLOYMENT,
            "messages": [{"role": "user", "content": prompt}],
            "temperature": 0.1,
            "max_completion_tokens": AZURE_MAX_OUTPUT_TOKENS,
        }

    response = requests.post(url, headers=headers_ai, json=payload, timeout=180)
    if response.status_code != 200:
        raise RuntimeError(f"Error Azure: {response.text}")

    content = extract_ai_content(response.json())
    if not content:
        raise RuntimeError("Azure devolvió contenido vacío.")
    return content


def build_ai_prompt(project_key, context_parts, template_headings):
    """Construye prompt para Azure OpenAI."""
    template_block = "\n".join([f"- {h}" for h in template_headings]) or "- Sin encabezados"
    return f"""
Eres consultor senior en gestión de proyectos Jira.
Genera informe PROFESIONAL e INTELIGENTE del proyecto {project_key}, basado en datos Jira.

CONTEXTO:
[RESUMEN]
{truncate_text(context_parts['resumen'], 12000)}

[PROGRESO POR TIPOLOGÍA]
{truncate_text(context_parts['progress_by_type'], 8000)}

[PARENT-CHILD]
{truncate_text(context_parts['parent_child'], 12000)}

[VÍNCULOS]
{truncate_text(context_parts['links'], 22000)}

[FLUJOS]
{truncate_text(context_parts['flows'], 20000)}

[VALIDADORES]
{truncate_text(context_parts['validators'], 8000)}

[VALIDADORES POR TIPO]
{truncate_text(context_parts['validators_by_type'], 12000)}

[RIESGOS]
{truncate_text(context_parts['risks'], 14000)}

[BLOQUEANTES]
{truncate_text(context_parts['blockers'], 14000)}

[EVENTOS CLIENTE]
{truncate_text(context_parts['events'], 14000)}

[CRONOGRAMA]
{truncate_text(context_parts['timeline'], 22000)}

[ESTRUCTURA PLANTILLA]
{truncate_text(template_block, 12000)}

REQUISITOS:
1. HTML válido para Confluence (sin markdown, sin escapes)
2. Respeta estructura plantilla exactamente
3. Análisis ejecutivo: relaciones, dependencias, patrones
4. Trazabilidad con enlaces Jira: <a href="URL">KEY</a>
5. Si sin evidencia: indica "Sin evidencia en Jira"
6. Semáforo Rojo/Amarillo/Verde con justificación
7. Recomendaciones accionables (quick wins + estratégicas)
8. No inventes datos
""".strip()


# ═══════════════════════════════════════════════════════════════════════════
# PUBLICACIÓN EN CONFLUENCE
# ═══════════════════════════════════════════════════════════════════════════

def normalize_and_sanitize_html(content, title_hint):
    """Normaliza HTML y lo hace compatible con Confluence."""
    raw = (content or "").strip()
    if raw.startswith("```"):
        raw = re.sub(r"^```[a-zA-Z]*\s*", "", raw)
        raw = re.sub(r"\s*```$", "", raw).strip()

    for _ in range(3):
        decoded = html.unescape(raw).strip()
        if not decoded or decoded == raw:
            break
        raw = decoded

    wrapped_escaped = raw.lower().startswith("<p>&lt;") and ("&lt;h1&gt;" in raw.lower() or "&lt;h2&gt;" in raw.lower())
    if wrapped_escaped:
        raw = raw[3:-4] if raw.startswith("<p>") and raw.endswith("</p>") else raw
        raw = raw.replace("<br />", "\n").replace("<br/>", "\n")
        for _ in range(6):
            next_decoded = html.unescape(raw).strip()
            if next_decoded == raw:
                break
            raw = next_decoded

    if not raw:
        return f"<h1>{html.escape(title_hint)}</h1><p>Sin contenido.</p>"

    has_html = bool(re.search(r"<\s*(h1|h2|h3|p|table|ul|ol|li|div|section|span|a|strong|em|br)\b", raw, flags=re.IGNORECASE))
    if has_html:
        # Sanitización
        raw = re.sub(r"<\s*(script|style|iframe|object|embed|svg|math)[^>]*>.*?<\s*/\s*\1\s*>", "", raw, flags=re.IGNORECASE | re.DOTALL)
        raw = re.sub(r"</?\s*[a-zA-Z0-9_-]+:[^>]*>", "", raw)
        raw = re.sub(r"</?\s*(html|head|body|meta|link|title)[^>]*>", "", raw, flags=re.IGNORECASE)
        return raw

    return f"<p>{html.escape(raw).replace(chr(10), '<br/>')}</p>"


def ensure_template_sections(storage_html, template_headings):
    """Asegura que todas las secciones obligatorias están presentes."""
    if not storage_html or not template_headings:
        return storage_html

    content_lower = storage_html.lower()
    missing = [h for h in template_headings if not re.search(rf"<h[1-6][^>]*>\s*{re.escape(h.lower())}\s*</h[1-6]>", content_lower, flags=re.IGNORECASE)]

    if not missing:
        return storage_html

    appendix = ["<h2>Secciones automáticas</h2>"]
    for section in missing:
        appendix.append(f"<h2>{html.escape(section)}</h2><p>Sin evidencia en Jira.</p>")
    return storage_html + "\n" + "\n".join(appendix)


def find_page_by_title(title):
    """Busca página en Confluence por título."""
    url = f"{SITE}/wiki/rest/api/content"
    params = {"spaceKey": CONFLUENCE_SPACE, "title": title, "expand": "version"}
    resp = requests.get(url, headers=HEADERS, auth=AUTH, params=params, timeout=30)
    return resp.json().get("results", [])[0] if resp.status_code == 200 else None


def update_page(page_id, title, content, current_version, parent_id=None):
    """Actualiza página en Confluence."""
    storage_html = normalize_and_sanitize_html(content, title)
    url = f"{SITE}/wiki/rest/api/content/{page_id}"
    payload = {
        "id": page_id, "type": "page", "title": title, "space": {"key": CONFLUENCE_SPACE},
        "version": {"number": current_version + 1},
        "body": {"storage": {"value": storage_html, "representation": "storage"}},
    }
    if parent_id:
        payload["ancestors"] = [{"id": parent_id}]

    resp = requests.put(url, headers=HEADERS, auth=AUTH, json=payload, timeout=60)
    if resp.status_code != 200:
        raise RuntimeError(f"Error actualizando: {resp.text}")
    print(f"✓ Página actualizada: {title}")
    return resp.json().get("id")


def create_or_update_page(title, content, parent_id=None, template_headings=None):
    """Crea o actualiza página en Confluence."""
    storage_html = normalize_and_sanitize_html(content, title)
    storage_html = ensure_template_sections(storage_html, template_headings or [])
    url = f"{SITE}/wiki/rest/api/content"
    payload = {
        "type": "page", "title": title, "space": {"key": CONFLUENCE_SPACE},
        "body": {"storage": {"value": storage_html, "representation": "storage"}},
    }
    if parent_id:
        payload["ancestors"] = [{"id": parent_id}]

    resp = requests.post(url, headers=HEADERS, auth=AUTH, json=payload, timeout=60)
    if resp.status_code in (200, 201):
        page_id = resp.json().get("id")
        print(f"✓ Página creada: {title} (ID {page_id})")
        return page_id

    if "same TITLE" in resp.text or "already exists" in resp.text:
        existing = find_page_by_title(title)
        if existing:
            return update_page(existing.get("id"), title, content, existing.get("version", {}).get("number", 1), parent_id)

    raise RuntimeError(f"Error creando: {resp.text}")


# ═══════════════════════════════════════════════════════════════════════════
# INTERFAZ CLI
# ═══════════════════════════════════════════════════════════════════════════

def parse_args():
    parser = argparse.ArgumentParser(
        description=f"Generador universal de informes inteligentes (Proyecto activo: {PROJECT_KEY})",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument("--title", default=DEFAULT_TITLE, help="Título de la página")
    parser.add_argument("--parent-id", default=CONFLUENCE_HOMEPAGE_ID, help="ID página padre")
    parser.add_argument("--max-issues", type=int, default=1200, help="Máximo issues a analizar")
    parser.add_argument("--max-changelog-issues", type=int, default=300, help="Máximo issues para changelog")
    parser.add_argument("--template-page-id", default=CONFLUENCE_TEMPLATE_PAGE_ID, help="ID página plantilla")
    return parser.parse_args()


def main():
    args = parse_args()

    print(f"═══ GENERADOR UNIVERSAL DE INFORMES ═══")
    print(f"Proyecto: {PROJECT_KEY}")
    print(f"Espacio Confluence: {CONFLUENCE_SPACE}")
    print()

    print(f"1. Cargando plantilla Confluence (ID {args.template_page_id})...")
    template = get_template_page_storage(args.template_page_id)
    template_headings = extract_template_headings(template["html"])
    if not template_headings:
        raise RuntimeError("No se detectaron encabezados en plantilla.")
    print(f"   ✓ Secciones detectadas: {len(template_headings)}")

    print(f"2. Obteniendo issues de {PROJECT_KEY}...")
    issues = get_issues(max_issues=args.max_issues)
    if not issues:
        raise RuntimeError("No se encontraron issues.")
    print(f"   ✓ Issues obtenidos: {len(issues)}")

    print(f"3. Analizando vínculos, flujos y contexto...")
    context = build_intelligence_context(issues, max_changelog_issues=args.max_changelog_issues)
    print(f"   ✓ Análisis completado")

    print(f"4. Generando contenido con Azure OpenAI...")
    prompt = build_ai_prompt(PROJECT_KEY, context, template_headings)
    html_content = call_ai(prompt)
    print(f"   ✓ Contenido generado ({len(html_content)} caracteres)")

    print(f"5. Publicando en Confluence...")
    page_id = create_or_update_page(args.title, html_content, args.parent_id, template_headings)

    print()
    print(f"═══ ✓ PROCESO COMPLETADO ═══")
    print(f"Page ID: {page_id}")
    print(f"URL: {SITE}/wiki/spaces/{CONFLUENCE_SPACE.replace('~', '')}/pages/{page_id}")


if __name__ == "__main__":
    main()
