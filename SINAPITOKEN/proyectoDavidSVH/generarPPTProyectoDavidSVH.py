# -*- coding: utf-8 -*-
"""
Genera un PPT de seguimiento SVH usando como origen un issue raiz de Jira
(ej. SVHGRAL3-2733) y sus tareas vinculadas.

La maquetacion reutiliza la plantilla SVH existente:
- ../pptSeguimiento/plantillaSVH.pptx
"""

import os
import re
import math
from turtle import left
import unicodedata
from collections import Counter, defaultdict
from copy import deepcopy
from datetime import datetime
from pathlib import Path

import requests
from requests.auth import HTTPBasicAuth
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.opc.constants import RELATIONSHIP_TARGET_MODE as RTM
from pptx.opc.constants import RELATIONSHIP_TYPE
from pptx.opc.package import _Relationship
from pptx.util import Inches, Pt


EMAIL = os.getenv("JIRA_EMAIL", "TU_EMAIL").strip()
API_TOKEN = os.getenv(
    "JIRA_API_TOKEN",
    "TU_API_TOKEN",
).strip()
SITE = os.getenv("ATLASSIAN_SITE", "https://emais.atlassian.net").rstrip("/")

ROOT_ISSUE_KEY = os.getenv("SVH_ROOT_ISSUE", "SVHGRAL3-2733").strip()
ADVANCES_ISSUE_KEY = "P20-383"  # Issue para obtener los avances significativos
START_DATE = "customfield_10625"
EPIC_LINK = "customfield_10000"

HEADERS = {"Accept": "application/json", "Content-Type": "application/json"}
AUTH = HTTPBasicAuth(EMAIL, API_TOKEN)


def issue_url(issue_key):
    return f"{SITE}/browse/{issue_key}"


def get_issue(issue_key):
    fields = [
        "summary",
        "assignee",
        "duedate",
        "priority",
        "issuetype",
        "status",
        "issuelinks",
        "subtasks",
        "parent",
        EPIC_LINK,
        START_DATE,
    ]
    response = requests.get(
        f"{SITE}/rest/api/3/issue/{issue_key}",
        headers=HEADERS,
        params={"fields": ",".join(fields)},
        auth=AUTH,
        timeout=60,
    )
    response.raise_for_status()
    return response.json()


def search_issues_by_jql(jql, fields):
    issues = []
    next_page_token = None

    while True:
        payload = {
            "jql": jql,
            "maxResults": 100,
            "fields": fields,
        }
        if next_page_token:
            payload["nextPageToken"] = next_page_token

        response = requests.post(
            f"{SITE}/rest/api/3/search/jql",
            headers=HEADERS,
            json=payload,
            auth=AUTH,
            timeout=60,
        )

        if response.status_code == 410:
            break

        response.raise_for_status()
        data = response.json()
        issues.extend(data.get("issues", []))
        next_page_token = data.get("nextPageToken")
        if not next_page_token:
            return issues

    start_at = 0
    while True:
        response = requests.post(
            f"{SITE}/rest/api/3/search",
            headers=HEADERS,
            json={
                "jql": jql,
                "startAt": start_at,
                "maxResults": 100,
                "fields": fields,
            },
            auth=AUTH,
            timeout=60,
        )
        response.raise_for_status()
        data = response.json()
        batch = data.get("issues", [])
        issues.extend(batch)
        if not batch or start_at + len(batch) >= data.get("total", 0):
            break
        start_at += len(batch)

    return issues


def extract_related_keys(root_issue):
    keys = set()

    for subtask in root_issue.get("fields", {}).get("subtasks", []) or []:
        key = subtask.get("key")
        if key:
            keys.add(key)

    for link in root_issue.get("fields", {}).get("issuelinks", []) or []:
        outward = (link.get("outwardIssue") or {}).get("key")
        inward = (link.get("inwardIssue") or {}).get("key")
        if outward:
            keys.add(outward)
        if inward:
            keys.add(inward)

    return sorted(keys)


def get_related_issues(root_issue_key, root_issue):
    fields = [
        "summary",
        "assignee",
        "duedate",
        "priority",
        "issuetype",
        "status",
        "issuelinks",
        "subtasks",
        START_DATE,
        EPIC_LINK,
    ]

    issues_by_key = {}

    for key in extract_related_keys(root_issue):
        try:
            issue = get_issue(key)
            issues_by_key[issue.get("key")] = issue
        except requests.HTTPError:
            pass

    parent_key = ((root_issue.get("fields") or {}).get("parent") or {}).get("key")
    epic_key = (root_issue.get("fields") or {}).get(EPIC_LINK)

    anchor_keys = [root_issue_key]
    if parent_key:
        anchor_keys.append(parent_key)
    if epic_key:
        anchor_keys.append(epic_key)

    jql_queries = []
    for anchor in dict.fromkeys(anchor_keys):
        jql_queries.extend(
            [
                f'issue in linkedIssues("{anchor}")',
                f'parent = "{anchor}"',
                f'cf[10000] = "{anchor}"',
            ]
        )

    for jql in jql_queries:
        try:
            for issue in search_issues_by_jql(jql, fields):
                key = issue.get("key")
                if key and key != root_issue_key:
                    issues_by_key[key] = issue
        except requests.HTTPError:
            pass

    return list(issues_by_key.values())


def classify_issue(issue):
    fields = issue.get("fields", {})
    issue_type = ((fields.get("issuetype") or {}).get("name") or "").strip().lower()
    priority = ((fields.get("priority") or {}).get("name") or "").strip().lower()
    status_category = (((fields.get("status") or {}).get("statusCategory") or {}).get("name") or "").strip().lower()
    status_name = ((fields.get("status") or {}).get("name") or "").strip().lower()
    summary = (fields.get("summary") or "").strip().lower()
    labels = " ".join(fields.get("labels") or []).lower()

    searchable = f"{summary} {status_name} {labels} {issue_type}"

    is_risk = "riesgo" in issue_type
    is_blocker = "bloqueante" in issue_type or priority == "blocker"
    is_in_progress = status_category == "in progress"
    is_test = any(token in searchable for token in (" test", "qa", "uat", "prueba", "validaci"))
    is_live = any(token in searchable for token in ("live", "produccion", "producción", "deploy", "release", "go-live", "golive"))
    is_significant = status_category in ("in progress", "done")

    if "bloque" in status_name:
        is_blocker = True

    if "riesgo" in searchable:
        is_risk = True

    return is_risk, is_blocker, is_in_progress, is_test, is_live, is_significant


def strip_pm_from_title(title, pm_name):
    """Remove middle title segments that match PM name tokens."""
    if not title or not pm_name or ":" not in title:
        return title

    parts = [part.strip() for part in title.split(":")]
    if len(parts) < 3:
        return title

    def normalized_tokens(value):
        normalized = unicodedata.normalize("NFKD", value or "")
        no_accents = "".join(ch for ch in normalized if not unicodedata.combining(ch))
        cleaned = "".join(ch if ch.isalnum() else " " for ch in no_accents.lower())
        return [word for word in cleaned.split() if word]

    pm_words = normalized_tokens(pm_name)
    if not pm_words:
        return title

    pm_word_set = set(pm_words)
    pm_text = " ".join(pm_words)

    def segment_matches_pm(segment):
        segment_words = normalized_tokens(segment)
        if not segment_words:
            return False
        segment_text = " ".join(segment_words)
        return (
            segment_text in pm_text
            or (len(segment_words) == 1 and segment_words[0] in pm_word_set)
            or (len(segment_words) > 1 and all(word in pm_word_set for word in segment_words))
        )

    removable_indexes = [
        index for index in range(1, len(parts) - 1) if segment_matches_pm(parts[index])
    ]
    if not removable_indexes:
        return title

    cleaned = ": ".join(
        part for index, part in enumerate(parts) if index not in removable_indexes and part
    )
    return cleaned or title


def build_project_data(root_issue, related_issues, advances_related_issues=None):
    root_fields = root_issue.get("fields", {})
    assignee = root_fields.get("assignee")
    pm_name = assignee.get("displayName") if assignee else "Sin asignar"
    raw_title = root_fields.get("summary") or ROOT_ISSUE_KEY

    data = {
        "titulo": strip_pm_from_title(raw_title, pm_name),
        "pm": pm_name,
        "inicio": root_fields.get(START_DATE) or "No aplica",
        "fin": root_fields.get("duedate") or "No aplica",
        "riesgos": [],
        "bloqueantes": [],
        "en_progreso": [],
        "avances_significativos": [],
        "a_test": [],
        "a_live": [],
        "vinculadas": [],
        "por_tipologia": defaultdict(list),
        "status_counts": Counter(),
        "type_counts": Counter(),
    }

    def build_issue_item(issue):
        issue_key = issue.get("key", "")
        issue_fields = issue.get("fields", {}) or {}
        summary = issue_fields.get("summary", "")
        status_name = ((issue_fields.get("status") or {}).get("name") or "Sin estado").strip()
        issue_type_name = ((issue_fields.get("issuetype") or {}).get("name") or "Sin tipologia").strip()
        return {
            "summary": f"[{issue_key}] [{status_name}] [{issue_type_name}] {summary}".strip(),
            "url": issue_url(issue_key),
            "status": status_name,
            "type": issue_type_name,
        }

    def filter_issues_by_typology(issues, typology, substring=False):
        normalized_typology = (typology or "").strip().lower()
        filtered = []
        for issue in issues or []:
            item = build_issue_item(issue)
            issue_type_name = (item["type"] or "").strip().lower()
            if substring:
                if normalized_typology in issue_type_name:
                    filtered.append(item)
            elif issue_type_name == normalized_typology:
                filtered.append(item)
        return sorted({(i["summary"], i["url"]): i for i in filtered}.values(), key=lambda x: x["summary"].lower())

    for issue in related_issues:
        item = build_issue_item(issue)

        data["vinculadas"].append(item)
        data["status_counts"][item["status"]] += 1
        data["type_counts"][item["type"]] += 1
        data["por_tipologia"][item["type"]].append(item)

        is_risk, is_blocker, is_in_progress, is_test, is_live, is_significant = classify_issue(issue)

        if is_risk:
            data["riesgos"].append(item)
        if is_blocker:
            data["bloqueantes"].append(item)
        if is_in_progress:
            data["en_progreso"].append(item)
        if is_test:
            data["a_test"].append(item)
        if is_live:
            data["a_live"].append(item)
        # No agregamos avances_significativos desde related_issues
        # Los obtenemos de advances_related_issues

    data["avances_significativos"] = filter_issues_by_typology(advances_related_issues, "avance significativo", substring=True)
    data["bloqueantes"] = filter_issues_by_typology(advances_related_issues, "PROY - Bloqueantes")
    data["riesgos"] = filter_issues_by_typology(advances_related_issues, "PROY - Riesgo En Proyecto")

    data["vinculadas"].sort(key=lambda x: x["summary"].lower())
    for key in ("riesgos", "bloqueantes", "en_progreso", "a_test", "a_live", "avances_significativos"):
        data[key] = sorted({(i["summary"], i["url"]): i for i in data[key]}.values(), key=lambda x: x["summary"].lower())

    return data


def style_paragraph_run(run, font_name=None, font_size=None, bold=None, color=None, underline=None, italic=None):
    # Usar Neue Haas Grotesk como fuente principal corporativa
    run.font.name = font_name if font_name is not None else "Neue Haas Grotesk"
    if font_size is not None:
        run.font.size = Pt(font_size)
    if bold is not None:
        run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color
    if underline is not None:
        run.font.underline = underline
    if italic is not None:
        run.font.italic = italic


def set_paragraph_text(paragraph, text, font_name=None, font_size=None, bold=None, color=None, underline=None, italic=None, hyperlink=None):
    paragraph.text = text
    if paragraph.runs:
        run = paragraph.runs[0]
        # Color por defecto para títulos: gris oscuro #353c45
        default_color = RGBColor(0x35, 0x3c, 0x45)
        style_paragraph_run(
            run,
            font_name=font_name,
            font_size=font_size,
            bold=bold,
            color=color if color is not None else default_color,
            underline=underline,
            italic=italic,
        )
        if hyperlink:
            run.hyperlink.address = hyperlink
            # URLs en gris y subrayadas
            run.font.color.rgb = RGBColor(0x35, 0x3c, 0x45)
            run.font.underline = True


def add_bulleted_item_with_link(text_frame, text, url):
    """Add a bulleted item with a clickable hyperlink in corporate gray."""
    p = text_frame.add_paragraph()

    # Bullet symbol
    run_bullet = p.add_run()
    run_bullet.text = "• "
    run_bullet.font.name = "Neue Haas Grotesk"
    run_bullet.font.size = Pt(12)
    run_bullet.font.color.rgb = RGBColor(0x35, 0x3c, 0x45)

    # Clickable text
    run_text = p.add_run()
    run_text.text = text
    run_text.font.name = "Neue Haas Grotesk"
    run_text.font.size = Pt(10)
    run_text.hyperlink.address = url
    run_text.font.color.rgb = RGBColor(0x35, 0x3c, 0x45)
    run_text.font.underline = True


def add_link(paragraph, text, url, font_size=12, color=RGBColor(0x35, 0x3c, 0x45)):
    run = paragraph.add_run()
    run.text = text

    # 👇 PRIMERO el link
    run.hyperlink.address = url

    # 👇 DESPUÉS el estilo
    run.font.size = Pt(font_size)
    run.font.color.rgb = color
    run.font.underline = True


def style_paragraph_run(run, font_name=None, font_size=None, bold=None, color=None, underline=None, italic=None):
    run.font.name = font_name if font_name is not None else "Neue Haas Grotesk"
    if font_size is not None:
        run.font.size = Pt(font_size)
    if bold is not None:
        run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color
    if underline is not None:
        run.font.underline = underline
    if italic is not None:
        run.font.italic = italic


def get_title_shape(slide):
    for shape in slide.shapes:
        if shape.has_text_frame and shape.name.startswith("Google Shape"):
            return shape

    if slide.shapes.title is not None:
        return slide.shapes.title

    text_shapes = [shape for shape in slide.shapes if shape.has_text_frame]
    if not text_shapes:
        return None

    return min(text_shapes, key=lambda s: (s.top, s.left))


def get_pm_shape(slide):
    for shape in slide.shapes:
        if shape.has_text_frame and shape.name.startswith("Marcador de texto"):
            return shape

    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        text = (shape.text_frame.text or "").upper()
        if "PM SVH" in text:
            return shape

    return None


def get_content_shape(slide):
    for shape in slide.shapes:
        if shape.has_text_frame and not shape.is_placeholder and shape.name.startswith("CuadroTexto 36"):
            return shape

    for shape in slide.shapes:
        if not shape.has_text_frame or shape.is_placeholder:
            continue
        text = shape.text_frame.text or ""
        if "Riesgos" in text or "Fechas" in text or "Comentarios" in text:
            return shape

    return None


def update_slide_number(slide, number):
    for shape in slide.shapes:
        if shape.has_text_frame and shape.name.startswith("Marcador de numero de diapositiva"):
            shape.text_frame.text = str(number)
            return


def fit_title_to_placeholder(title_shape, title_text):
    title_shape.text = title_text
    # Ampliar el ancho del cuadro de título para evitar saltos innecesarios
    safe_right_edge = Inches(12.5)  # antes 11.2
    if title_shape.left + title_shape.width < safe_right_edge:
        title_shape.width = safe_right_edge - title_shape.left

    # Dynamic height avoids title/PM overlap on long section names.
    title_len = len(title_text or "")
    if title_len > 90:
        title_size = 16
        chars_per_line = 38
    elif title_len > 65:
        title_size = 18
        chars_per_line = 44
    else:
        title_size = 20
        chars_per_line = 50

    estimated_lines = max(1, min(5, math.ceil(title_len / chars_per_line)))
    title_shape.height = Pt(24 * estimated_lines)
    title_shape.text_frame.word_wrap = True
    if title_shape.text_frame.paragraphs and title_shape.text_frame.paragraphs[0].runs:
        run = title_shape.text_frame.paragraphs[0].runs[0]
        run.font.name = "Neue Haas Grotesk"
        run.font.size = Pt(title_size)
        run.font.bold = False
        run.font.color.rgb = RGBColor(0x00, 0x97, 0x61)  # verde corporativo


def style_pm_placeholder(pm_shape, pm_text, title_shape=None):
    pm_shape.text = pm_text
    pm_shape.text_frame.margin_top = Pt(6)

    if title_shape is not None:
        # Keep a generous gap to avoid overlap with wrapped titles.
        pm_shape.top = title_shape.top + title_shape.height + Pt(14)

    paragraph = pm_shape.text_frame.paragraphs[0]
    if not paragraph.runs:
        return

    run = paragraph.runs[0]
    run.font.name = "Neue Haas Grotesk"
    run.font.size = Pt(10)
    run.font.bold = True
    run.font.color.rgb = RGBColor(0x35, 0x3c, 0x45)


def ensure_content_below_pm(content_shape, pm_shape):
    if content_shape is None or pm_shape is None:
        return
    min_top = pm_shape.top + pm_shape.height + Pt(10)
    if content_shape.top < min_top:
        content_shape.top = min_top


def remove_template_icons(slide):
    for shape in list(slide.shapes):
        is_google_icon_shape = (
            "Google Shape" in shape.name
            and shape.width < 300000
            and shape.height < 300000
        )
        is_small_icon_picture = (
            shape.shape_type == 13
            and shape.width < 300000
            and shape.height < 300000
            and shape.left > 6000000
        )

        if is_google_icon_shape or is_small_icon_picture:
            shape.element.getparent().remove(shape.element)


def remove_static_template_sections(slide):
    for shape in list(slide.shapes):
        if not shape.has_text_frame:
            continue

        text = shape.text_frame.text or ""

        if "Estado:" in text:
            shape.element.getparent().remove(shape.element)

        if "Aceptacion OT/VAL" in text or "Aprobacion DF" in text or "Pendiente aprobacion OT/VAL" in text:
            shape.text_frame.clear()

        if "Calendario:" in text:
            shape.text_frame.clear()


def remove_click_blocker_overlays(slide):
    """Remove empty overlay rectangles that can block hyperlink clicks."""
    for shape in list(slide.shapes):
        name = (shape.name or "").lower()

        # Known blocker shape in this template.
        if name == "cuadrotexto 1":
            shape.element.getparent().remove(shape.element)
            continue

        # Keep logo/title/pm/slide number areas untouched.
        if "marcador de numero de diapositiva" in name or "google shape" in name:
            continue

        # Right panel only; avoid removing decorative image area on the left.
        if shape.left < Inches(5.0) or shape.top < Inches(1.6):
            continue

        # Target medium/large empty text overlays, usually transparent rectangles from template.
        is_large = shape.width > Inches(3.2) and shape.height > Inches(0.8)
        if not is_large:
            continue

        if not shape.has_text_frame:
            continue

        if getattr(shape, "is_placeholder", False):
            continue

        if (shape.text_frame.text or "").strip() != "":
            continue

        shape.element.getparent().remove(shape.element)


def remove_non_content_right_panel_textboxes(slide, keep_shapes):
    """Remove right-panel text boxes that are not title/PM/content and may block clicks."""
    keep_ids = {id(shape.element) for shape in keep_shapes if shape is not None}

    for shape in list(slide.shapes):
        if id(shape.element) in keep_ids:
            continue

        if shape.left < Inches(5.0):
            continue

        if not shape.has_text_frame:
            continue

        text = (shape.text_frame.text or "").strip()
        lower_text = text.lower()
        name = (shape.name or "").lower()

        # Keep confidentiality watermark if present in template.
        if "confidencial" in lower_text:
            continue

        # Remove known template overlays and empty text containers.
        if text == "" or name.startswith("cuadrotexto") or "cuadro de texto" in name:
            shape.element.getparent().remove(shape.element)


def clone_slide(prs, source_slide):
    new_slide = prs.slides.add_slide(source_slide.slide_layout)

    for shape in list(new_slide.shapes):
        shape.element.getparent().remove(shape.element)

    for shape in source_slide.shapes:
        new_element = deepcopy(shape.element)
        new_slide.shapes._spTree.insert_element_before(new_element, "p:extLst")

    source_rels = source_slide.part.rels
    target_rels = new_slide.part.rels

    for r_id, rel in source_rels.items():
        if rel.reltype.endswith("/slideLayout") or rel.reltype.endswith("/notesSlide"):
            continue

        target = rel.target_ref if rel.is_external else rel.target_part
        target_rels._rels[r_id] = _Relationship(
            target_rels._base_uri,
            r_id,
            rel.reltype,
            RTM.EXTERNAL if rel.is_external else RTM.INTERNAL,
            target,
        )

    return new_slide


def write_followup_body(text_frame, section_title, items, data):
    text_frame.clear()
    text_frame.word_wrap = True

    set_paragraph_text(text_frame.paragraphs[0], "")

    if section_title == "Avances significativos":
        set_paragraph_text(
            text_frame.add_paragraph(),
            "Avances significativos",
            font_name="Neue Haas Grotesk",
            font_size=10,
            bold=True,
            color=RGBColor(0x28, 0x77, 0x68),  # #287768
        )
        if data.get("avances_significativos"):
            visible_advances = data["avances_significativos"][:3]
            for item in visible_advances:
                add_bulleted_item_with_link(text_frame, item["summary"], item["url"])

            hidden_advances = len(data["avances_significativos"]) - len(visible_advances)
            if hidden_advances > 0:
                set_paragraph_text(
                    text_frame.add_paragraph(),
                    f"... (+{hidden_advances} mas)",
                    font_name="Neue Haas Grotesk",
                    font_size=8,
                    italic=True,
                    color=RGBColor(0xc5, 0xc5, 0xc5),  # gris claro
                )
        else:
            set_paragraph_text(
                text_frame.add_paragraph(),
                "No existen",
                font_name="Neue Haas Grotesk",
                font_size=8,
                color=RGBColor(0xc5, 0xc5, 0xc5),
            )
        set_paragraph_text(text_frame.add_paragraph(), "")
    elif section_title in ("Bloqueantes", "Riesgos"):
        title_color = RGBColor(0xc0, 0xc0, 0x6b) if section_title == "Bloqueantes" else RGBColor(0xd3, 0x26, 0x4a)
        set_paragraph_text(
            text_frame.add_paragraph(),
            section_title,
            font_name="Neue Haas Grotesk",
            font_size=10,
            bold=True,
            color=title_color,
        )
        if items:
            for item in items:
                add_bulleted_item_with_link(text_frame, item["summary"], item["url"])
        else:
            set_paragraph_text(
                text_frame.add_paragraph(),
                "No existen",
                font_name="Neue Haas Grotesk",
                font_size=8,
                color=RGBColor(0xc5, 0xc5, 0xc5),
            )
        set_paragraph_text(text_frame.add_paragraph(), "")
    else:
        # Título secundario
        set_paragraph_text(
            text_frame.add_paragraph(),
            "Tareas vinculadas (todas):",
            font_name="Neue Haas Grotesk",
            font_size=10,
            bold=True,
            color=RGBColor(0x35, 0x3c, 0x45),  # gris oscuro
        )
        # Contenido
        if items:
            for item in items:
                add_bulleted_item_with_link(text_frame, item["summary"], item["url"])
        else:
            set_paragraph_text(
                text_frame.add_paragraph(),
                "Sin tareas vinculadas detectadas",
                font_name="Neue Haas Grotesk",
                font_size=8,
                color=RGBColor(0xc5, 0xc5, 0xc5),  # gris claro
            )
        set_paragraph_text(text_frame.add_paragraph(), "")

    set_paragraph_text(
        text_frame.add_paragraph(),
        "Fechas / contexto",
        font_name="Neue Haas Grotesk",
        font_size=10,
        bold=True,
        color=RGBColor(0x35, 0x3c, 0x45),  # gris oscuro
    )
    set_paragraph_text(text_frame.add_paragraph(), f"Inicio: {data['inicio']} | Cierre previsto: {data['fin']}", font_name="Neue Haas Grotesk", font_size=8, color=RGBColor(0x35, 0x3c, 0x45))
    set_paragraph_text(text_frame.add_paragraph(), f"Total vinculadas: {len(data['vinculadas'])}", font_name="Neue Haas Grotesk", font_size=8, color=RGBColor(0x35, 0x3c, 0x45))


def maybe_shift_content_up(content_shape, data):
    total_lines = len(data.get("vinculadas", [])) + len(data.get("avances_significativos", []))

    # Keep body globally a bit higher after introducing an extra section.
    base_shift_pt = 18
    extra_shift_pt = min(24, max(0, total_lines - 10) * 2)
    content_shape.top -= Pt(base_shift_pt + extra_shift_pt)


def add_clickable_summary_line(slide, left, top, width, height, text, target_slide=None, bold=False, color=None, font_size=10):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = text
    if p.runs:
        run = p.runs[0]
        # Si es título secundario (negrita), Neue Haas Grotesk 11 y gris oscuro, si no Neue Haas Grotesk 8 y gris oscuro
        if bold:
            run.font.name = "Neue Haas Grotesk"
            run.font.size = Pt(10)
            run.font.color.rgb = RGBColor(0x35, 0x3c, 0x45)  # gris oscuro
        else:
            run.font.name = "Neue Haas Grotesk"
            run.font.size = Pt(10)
            run.font.color.rgb = RGBColor(0x35, 0x3c, 0x45)  # gris oscuro
        run.font.bold = bold
        if target_slide is not None:
            run.font.underline = True

    if target_slide is not None:
        box.click_action.target_slide = target_slide
        # Forzar color gris después de asignar el enlace interno
        run.font.color.rgb = RGBColor(0x35, 0x3c, 0x45)


def write_summary_body(slide, content_shape, data, section_first_slide_index, generated_slides, pm_shape=None):
    content_shape.text_frame.clear()

    left = content_shape.left
    # Lift summary content a bit to avoid touching the bottom edge on dense summaries.
    top = content_shape.top - Pt(14)
    if pm_shape is not None:
        min_top = pm_shape.top + pm_shape.height + Pt(6)
        if top < min_top:
            top = min_top
    width = content_shape.width
    line_h = Pt(19)
    cursor = top

    def target_for(section_title):
        idx = section_first_slide_index.get(section_title)
        if not idx:
            return None
        return generated_slides[idx - 1]

    # Título secundario
    add_clickable_summary_line(slide, left, cursor, width, line_h, "Resumen para seguimiento", bold=True, font_size=10)
    cursor += line_h

    metric_lines = [
        (f"Total vinculadas: {len(data['vinculadas'])}", "Todas las vinculadas"),
        (f"Avances significativos: {len(data['avances_significativos'])}", "Avances significativos"),
        (f"Bloqueantes: {len(data['bloqueantes'])}", "Bloqueantes"),
        (f"Riesgos: {len(data['riesgos'])}", "Riesgos"),
        (f"A test/UAT: {len(data['a_test'])}", "A test/UAT"),
        (f"A live/produccion: {len(data['a_live'])}", "A live/produccion"),
    ]

    # --- COLUMNAS ---
    gap = Inches(0.15)  # espacio entre columnas
    col_width = (width - gap) / 2  # 👈 ancho real de cada columna

    cursor_start = cursor  # guardamos inicio común

    for i, (text, section_title) in enumerate(metric_lines):
        col = i // 3          # 0 o 1
        row = i % 3           # 0,1,2

        current_left = left + col * (col_width + gap)
        current_top = cursor_start + row * line_h

        add_clickable_summary_line(
            slide,
            current_left,
            current_top,
            col_width,   # 👈 usar ancho de columna, no width
            line_h,
            text,
            target_for(section_title),
            bold=False,
            font_size=8
        )

    # 🔑 mover cursor debajo del bloque completo (3 filas)
    cursor = cursor_start + 3 * line_h

    # --- RESTO DE SECCIONES ---

    cursor += Pt(4)
    add_clickable_summary_line(slide, left, cursor, width, line_h, "Tipologias detectadas", bold=True, font_size=0)
    cursor += line_h

    if data["type_counts"]:
        for issue_type, count in data["type_counts"].most_common(8):
            section_title = f"Tipologia: {issue_type}"
            add_clickable_summary_line(
                slide,
                left,
                cursor,
                width,
                line_h,
                f"- {issue_type}: {count}",
                target_for(section_title),
                bold=False,
                font_size=8,
            )
            cursor += line_h
    else:
        add_clickable_summary_line(slide, left, cursor, width, line_h, "Sin tipologias", bold=False, font_size=8)
        cursor += line_h

    cursor += Pt(2)
    add_clickable_summary_line(slide, left, cursor, width, line_h, "Estados principales", bold=True, font_size=10)
    cursor += line_h

    if data["status_counts"]:
        target_all = target_for("Todas las vinculadas")
        for status, count in data["status_counts"].most_common(8):
            add_clickable_summary_line(
                slide,
                left,
                cursor,
                width,
                line_h,
                f"- {status}: {count}",
                target_all,
                bold=False,
                font_size=10
            )
            cursor += line_h
    else:
        add_clickable_summary_line(slide, left, cursor, width, line_h, "Sin estados", bold=False, font_size=8)


def resolve_template_path():
    current_dir = Path(__file__).resolve().parent
    template_path = current_dir / "plantillaSVH.pptx"
    if not template_path.exists():
        raise FileNotFoundError(f"No se encontro plantillaSVH.pptx en {template_path}")
    return template_path


def update_cover_date(prs):
    today = datetime.now().strftime("%d/%m/%Y")
    first_slide = prs.slides[0] if prs.slides else None
    if not first_slide:
        return

    for shape in first_slide.shapes:
        if shape.name == "CuadroTexto 4" and shape.has_text_frame:
            shape.text_frame.text = today
            return


def chunked(items, size):
    for i in range(0, len(items), size):
        yield items[i:i + size]


def generate_ppt(project_data):
    template_path = resolve_template_path()
    prs = Presentation(str(template_path))
    
    # Modificar el tema para hyperlinks en gris
    theme_rel = prs.part.rels.get(RELATIONSHIP_TYPE.THEME)
    if theme_rel:
        theme_part = theme_rel.target_part
        theme_xml = theme_part.blob.decode('utf-8')
        # Cambiar el color de hyperlinks a gris (#808080)
        import re
        theme_xml = re.sub(r'<a:hlinkClr[^>]*>.*?</a:hlinkClr>', '<a:hlinkClr><a:srgbClr val="808080"/></a:hlinkClr>', theme_xml)
        # También cambiar followed hyperlinks si existe
        theme_xml = re.sub(r'<a:folHlinkClr[^>]*>.*?</a:folHlinkClr>', '<a:folHlinkClr><a:srgbClr val="808080"/></a:folHlinkClr>', theme_xml)
        theme_part.blob = theme_xml.encode('utf-8')
    
    update_cover_date(prs)

    donor_slide_index = 6 if len(prs.slides) > 6 else 0
    donor_slide = prs.slides[donor_slide_index]
    sections = []
    sections.append(("Resumen", [None]))

    # Keep this order aligned with the summary slide order.
    categorized = [
        ("Todas las vinculadas", project_data["vinculadas"]),
        ("Avances significativos", project_data["avances_significativos"]),
        ("Bloqueantes", project_data["bloqueantes"]),
        ("Riesgos", project_data["riesgos"]),
        ("A test/UAT", project_data["a_test"]),
        ("A live/produccion", project_data["a_live"]),
    ]

    for title, items in categorized:
        chunks = list(chunked(items, 7)) if items else [[]]
        for chunk in chunks:
            sections.append((title, chunk))

    # Match the same order shown in summary: top typologies first.
    ordered_typologies = [issue_type for issue_type, _ in project_data["type_counts"].most_common()]
    for issue_type in ordered_typologies:
        items = project_data["por_tipologia"].get(issue_type, [])
        chunks = list(chunked(items, 7)) if items else [[]]
        for chunk in chunks:
            sections.append((f"Tipologia: {issue_type}", chunk))

    total_slides = len(sections)
    generated_slides = [clone_slide(prs, donor_slide) for _ in range(total_slides)]

    section_first_slide_index = {}
    for idx, (section_title, _) in enumerate(sections, start=1):
        if section_title not in section_first_slide_index:
            section_first_slide_index[section_title] = idx

    for slide in generated_slides:
        remove_template_icons(slide)
        remove_static_template_sections(slide)
        remove_click_blocker_overlays(slide)

    for idx in range(len(prs.slides) - len(generated_slides) - 1, 0, -1):
        slide_id = prs.slides._sldIdLst[idx]
        rel_id = slide_id.rId
        prs.part.drop_rel(rel_id)
        del prs.slides._sldIdLst[idx]

    section_page_counter = Counter()

    for idx, (slide, (section_title, section_items)) in enumerate(zip(generated_slides, sections), start=1):
        title_shape = get_title_shape(slide)
        content_shape = get_content_shape(slide)
        pm_shape = get_pm_shape(slide)

        section_page_counter[section_title] += 1
        section_total_pages = sum(1 for t, _ in sections if t == section_title)

        if title_shape is not None:
            if section_title == "Resumen":
                fit_title_to_placeholder(title_shape, f"{project_data['titulo']} - Resumen ({idx}/{total_slides})")
            elif section_total_pages > 1:
                current_page = section_page_counter[section_title]
                fit_title_to_placeholder(
                    title_shape,
                    f"{project_data['titulo']} - {section_title} ({current_page}/{section_total_pages})",
                )
            else:
                fit_title_to_placeholder(title_shape, f"{project_data['titulo']} - {section_title}")

        if pm_shape is not None:
            style_pm_placeholder(pm_shape, project_data["pm"], title_shape)

        if content_shape is None:
            content_shape = slide.shapes.add_textbox(Inches(0.7), Inches(1.9), Inches(11.5), Inches(5.0))

        remove_non_content_right_panel_textboxes(slide, [title_shape, pm_shape, content_shape])

        ensure_content_below_pm(content_shape, pm_shape)
        maybe_shift_content_up(content_shape, project_data)
        ensure_content_below_pm(content_shape, pm_shape)

        if section_title == "Resumen":
            write_summary_body(slide, content_shape, project_data, section_first_slide_index, generated_slides, pm_shape)
        else:
            write_followup_body(content_shape.text_frame, section_title, section_items, project_data)
        update_slide_number(slide, idx + 1)

    output_candidates = [
        Path(__file__).resolve().parent / "Seguimiento Proyecto David Glez.pptx",
        Path(__file__).resolve().parent / "Seguimiento Proyecto David Glez_generado.pptx",
        Path(__file__).resolve().parent / f"Seguimiento Proyecto David Glez_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pptx",
    ]

    for output_path in output_candidates:
        try:
            prs.save(str(output_path))
            print(f"Guardado: {output_path}")
            return
        except PermissionError:
            continue

    raise PermissionError("No se pudo guardar el PPT porque los archivos de salida estan bloqueados.")


def main():
    print(f"Jira: cargando issue raiz {ROOT_ISSUE_KEY}...")
    root_issue = get_issue(ROOT_ISSUE_KEY)

    related_issues = get_related_issues(ROOT_ISSUE_KEY, root_issue)
    print(f"Tareas vinculadas detectadas: {len(related_issues)}")

    # Obtener avances significativos del issue específico
    print(f"Jira: cargando issue para avances significativos {ADVANCES_ISSUE_KEY}...")
    advances_issue = get_issue(ADVANCES_ISSUE_KEY)
    advances_related_issues = get_related_issues(ADVANCES_ISSUE_KEY, advances_issue)
    print(f"Tareas detectadas en {ADVANCES_ISSUE_KEY}: {len(advances_related_issues)}")

    project_data = build_project_data(root_issue, related_issues, advances_related_issues)

    print(f"Total vinculadas (mostramos todo): {len(project_data['vinculadas'])}")
    print(f"Riesgos: {len(project_data['riesgos'])}")
    print(f"Bloqueantes: {len(project_data['bloqueantes'])}")
    print(f"En progreso: {len(project_data['en_progreso'])}")
    print(f"Avances significativos: {len(project_data['avances_significativos'])}")

    print("Generando PPT...")
    generate_ppt(project_data)
    print("PPT generado")


if __name__ == "__main__":
    main()
