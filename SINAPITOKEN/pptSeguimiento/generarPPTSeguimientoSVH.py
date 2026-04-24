# ────────────────────────────────────────────────────────────
# Este archivo se conecta a Jira, obtiene los PROYECTOS SVH,
# recupera sus incidencias hijas abiertas y genera un PPT de seguimiento.
# ────────────────────────────────────────────────────────────


import os
import math
import re
import unicodedata
from copy import deepcopy
from datetime import datetime
from pathlib import Path
import requests
from requests.auth import HTTPBasicAuth
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.opc.constants import RELATIONSHIP_TARGET_MODE as RTM
from pptx.opc.package import _Relationship
from pptx.util import Inches, Pt

# --- CONFIG ---
EMAIL = os.getenv("JIRA_EMAIL", "TU_EMAIL").strip()
API_TOKEN = os.getenv("JIRA_API_TOKEN", "TU_API_TOKEN").strip()
SITE = os.getenv("ATLASSIAN_SITE", "https://emais.atlassian.net").rstrip("/")

JQL_SVH_SOURCE = 'project = "Interno: PPM" AND summary ~ "SVH" AND statusCategory in ("To Do", "In Progress") ORDER BY assignee ASC, updated DESC, reporter DESC'
HEADERS = {"Accept": "application/json"}
 
# --- CAMPOS ---
EPIC_LINK = "customfield_10000"
EPIC_NAME = "customfield_10002"
START_DATE = "customfield_10625"

# --- JIRA ---
def search_issues_by_jql(jql, fields):
    issues = []
    next_page_token = None

    # Preferred endpoint in Jira Cloud. Uses nextPageToken pagination.
    while True:
        payload = {
            "jql": jql,
            "maxResults": 100,
            "fields": fields,
        }
        if next_page_token:
            payload["nextPageToken"] = next_page_token

        r = requests.post(
            f"{SITE}/rest/api/3/search/jql",
            headers={"Accept": "application/json", "Content-Type": "application/json"},
            json=payload,
            auth=HTTPBasicAuth(EMAIL, API_TOKEN),
        )

        if r.status_code == 410:
            issues = []
            break

        r.raise_for_status()
        data = r.json()
        issues.extend(data.get("issues", []))
        next_page_token = data.get("nextPageToken")
        if not next_page_token:
            return issues

    # Fallback endpoint. Uses startAt pagination.
    start_at = 0
    while True:
        r = requests.post(
            f"{SITE}/rest/api/3/search",
            headers={"Accept": "application/json", "Content-Type": "application/json"},
            json={
                "jql": jql,
                "startAt": start_at,
                "maxResults": 100,
                "fields": fields,
            },
            auth=HTTPBasicAuth(EMAIL, API_TOKEN),
        )
        r.raise_for_status()
        data = r.json()
        batch = data.get("issues", [])
        issues.extend(batch)

        if not batch or start_at + len(batch) >= data.get("total", 0):
            break

        start_at += len(batch)

    return issues


def get_svh_projects():
    fields = [
        "summary",
        "assignee",
        "duedate",
        "priority",
        "issuetype",
        EPIC_LINK,
        EPIC_NAME,
        "issuetype",
        START_DATE,
    ]

    # 1) Base set: open issues whose summary contains SVH.
    base_issues = search_issues_by_jql(JQL_SVH_SOURCE, fields)

    # 2) Expand set: include open children related to those projects/epics
    # when the issue text itself references SVH.
    related_project_keys = set()
    for issue in base_issues:
        related_project_keys.add(issue["key"])
        epic_link = issue.get("fields", {}).get(EPIC_LINK)
        if epic_link:
            related_project_keys.add(epic_link)

    expanded_issues = []
    if related_project_keys:
        quoted_keys = ", ".join(f'"{key}"' for key in sorted(related_project_keys))
        jql_children = (
            'project = "Interno: PPM" '
            'AND statusCategory in ("To Do", "In Progress") '
            'AND text ~ "SVH" '
            f'AND cf[10000] in ({quoted_keys}) '
            'ORDER BY assignee ASC, updated DESC, reporter DESC'
        )
        expanded_issues = search_issues_by_jql(jql_children, fields)

    # 3) Include explicit SVH items in "Forzar Cierre" that appear in timeline filters.
    closing_issues = search_issues_by_jql(
        'project = "Interno: PPM" AND summary ~ "SVH" AND status = "PROY - Forzar Cierre" '
        'ORDER BY assignee ASC, updated DESC, reporter DESC',
        fields,
    )

    # 4) Merge without duplicates, preserving order.
    merged = []
    seen = set()
    for issue in base_issues + expanded_issues + closing_issues:
        key = issue.get("key")
        if key and key not in seen:
            merged.append(issue)
            seen.add(key)

    return merged


def get_issue_by_key(issue_key):
    r = requests.get(
        f"{SITE}/rest/api/3/issue/{issue_key}",
        headers=HEADERS,
        params={"fields": f"summary,assignee,duedate,{START_DATE}"},
        auth=HTTPBasicAuth(EMAIL, API_TOKEN),
    )
    r.raise_for_status()
    return r.json()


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

# --- AGRUPAR ---
def group_data(issues):
    """Agrupa issues por EPIC_LINK o usa su propia clave si no tienen epic_link."""
    projects = {}

    for issue in issues:
        fields = issue["fields"]
        project_key = fields.get(EPIC_LINK) or issue["key"]
        pm_name = fields["assignee"]["displayName"] if fields["assignee"] else "Sin asignar"
        raw_title = fields.get(EPIC_NAME) or project_key

        if project_key not in projects:
            projects[project_key] = {
                "titulo": strip_pm_from_title(raw_title, pm_name),
                "pm": pm_name,
                "inicio": fields.get(START_DATE, "No aplica"),
                "fin": fields.get("duedate", "No aplica"),
                "riesgos": [],
                "bloqueantes": [],
                "avances_significativos": [],
            }

        issue_info = {
            "summary": fields["summary"],
            "url": f"{SITE}/browse/{issue['key']}",
        }

        issue_type = (fields.get("issuetype") or {}).get("name", "")
        priority_name = ((fields.get("priority") or {}).get("name", "") or "").strip().lower()

        if issue_type == "PROY - Riesgo En Proyecto":
            projects[project_key]["riesgos"].append(issue_info)

        if issue_type == "PROY - Bloqueantes" or priority_name == "blocker":
            projects[project_key]["bloqueantes"].append(issue_info)

        if "avance significativo" in issue_type.lower():
            projects[project_key]["avances_significativos"].append(issue_info)

    for project_key, data in list(projects.items()):
        if project_key.startswith("P20-") and "-" in project_key:
            try:
                project_issue = get_issue_by_key(project_key)
                project_fields = project_issue.get("fields", {})

                assignee = project_fields.get("assignee")
                resolved_pm = assignee.get("displayName") if assignee else data["pm"]
                data["pm"] = resolved_pm
                updated_title = project_fields.get("summary") or data["titulo"]
                data["titulo"] = strip_pm_from_title(updated_title, resolved_pm)
                data["inicio"] = project_fields.get(START_DATE) or data["inicio"]
                data["fin"] = project_fields.get("duedate") or data["fin"]
            except requests.HTTPError:
                # Keep source-derived data when parent issue is not accessible.
                pass

    propagate_activity_to_related_phases(projects)

    return projects


def _family_key_from_title(title):
    """Build a normalized family key to link titles like '... Fase 1' and '... Fase 2'."""
    normalized = (title or "").strip().lower()
    normalized = re.sub(r"\s+", " ", normalized)
    normalized = re.sub(r"\bfase\s*\d+\b", "", normalized, flags=re.IGNORECASE)
    normalized = normalized.strip(" -:;,.\t")
    return normalized


def _dedupe_issue_items(items):
    deduped = []
    seen = set()
    for item in items:
        key = (item.get("summary", ""), item.get("url", ""))
        if key in seen:
            continue
        seen.add(key)
        deduped.append(item)
    return deduped


def propagate_activity_to_related_phases(projects):
    """
    If two project slides represent different phases of the same initiative,
    propagate risks/blockers into empty phase slides to avoid missing updates.
    """
    families = {}
    for project_key, data in projects.items():
        family_key = _family_key_from_title(data.get("titulo", ""))
        if not family_key:
            continue
        families.setdefault(family_key, []).append(project_key)

    for _, project_keys in families.items():
        if len(project_keys) < 2:
            continue

        family_riesgos = []
        family_bloqueantes = []
        family_avances = []
        for key in project_keys:
            family_riesgos.extend(projects[key].get("riesgos", []))
            family_bloqueantes.extend(projects[key].get("bloqueantes", []))
            family_avances.extend(projects[key].get("avances_significativos", []))

        family_riesgos = _dedupe_issue_items(family_riesgos)
        family_bloqueantes = _dedupe_issue_items(family_bloqueantes)
        family_avances = _dedupe_issue_items(family_avances)

        for key in project_keys:
            if not projects[key].get("riesgos") and family_riesgos:
                projects[key]["riesgos"] = list(family_riesgos)
            if not projects[key].get("bloqueantes") and family_bloqueantes:
                projects[key]["bloqueantes"] = list(family_bloqueantes)
            if not projects[key].get("avances_significativos") and family_avances:
                projects[key]["avances_significativos"] = list(family_avances)

# --- UTIL: añadir texto con link ---
def add_bulleted_item_with_link(text_frame, text, url):
    """Añade un item con viñeta y hyperlink. El punto no tiene subrayado, solo el texto."""
    p = text_frame.add_paragraph()
    
    # Punto sin especial formato
    run_bullet = p.add_run()
    run_bullet.text = "• "
    run_bullet.font.name = "Neue Haas Grotesk"
    run_bullet.font.size = Pt(12)
    run_bullet.font.color.rgb = RGBColor(0x35, 0x3c, 0x45)
    # Texto con hyperlink
    run_text = p.add_run()
    run_text.text = text
    run_text.font.name = "Neue Haas Grotesk"
    run_text.font.size = Pt(10)
    run_text.font.color.rgb = RGBColor(0x00, 0x97, 0x61)
    run_text.hyperlink.address = url
    run_text.font.underline = True


def add_link(paragraph, text, url):
    run = paragraph.add_run()
    run.text = text
    run.font.size = Pt(12)

    # Link clicable
    run.hyperlink.address = url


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


def set_paragraph_text(paragraph, text, font_name=None, font_size=None, bold=None, color=None, underline=None, italic=None, hyperlink=None):
    paragraph.text = text
    if paragraph.runs:
        run = paragraph.runs[0]
        # Color por defecto para títulos secundarios: gris oscuro #353c45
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
            # URLs en verde corporativo y subrayadas
            run.font.color.rgb = RGBColor(0x00, 0x97, 0x61)
            run.font.underline = True


def update_slide_number(slide, number):
    for shape in slide.shapes:
        if shape.has_text_frame and shape.name.startswith("Marcador de número de diapositiva"):
            shape.text_frame.text = str(number)
            return


def style_pm_placeholder(pm_shape, pm_text, title_shape=None):
    pm_shape.text = pm_text
    pm_shape.text_frame.margin_top = Pt(6)
    if title_shape is not None:
        title_text = title_shape.text_frame.text
        # Calculate the number of lines in the title
        line_count = title_text.count("\n") + 1
        # Adjust PM position based on the number of lines in the title
        pm_shape.top = title_shape.top + Pt(67)
        pm_shape.left = title_shape.left
        pm_shape.width = title_shape.width
    paragraph = pm_shape.text_frame.paragraphs[0]
    paragraph.alignment = None
    paragraph.space_before = None
    paragraph.space_after = None
    paragraph.line_spacing = None

    if not paragraph.runs:
        return

    run = paragraph.runs[0]
    run.font.name = "Neue Haas Grotesk"
    run.font.size = Pt(18)
    run.font.bold = True
    run.font.color.rgb = RGBColor(0x35, 0x3c, 0x45)


def fit_title_to_placeholder(title_shape, title_text):
    title_shape.text = title_text
    # Restaurar comportamiento original: no modificar ancho, solo color y fuente
    if title_shape.text_frame.paragraphs and title_shape.text_frame.paragraphs[0].runs:
        run = title_shape.text_frame.paragraphs[0].runs[0]
        run.font.name = "Neue Haas Grotesk"
        run.font.size = Pt(32)  # tamaño original típico de título
        run.font.bold = False
        run.font.color.rgb = RGBColor(0x00, 0x97, 0x61)


def get_slide_text_frame(slide):
    # Preferred body placeholder id in many templates.
    for placeholder in slide.placeholders:
        if placeholder.has_text_frame and placeholder.placeholder_format.idx == 1:
            return placeholder.text_frame

    # Fallback to the first non-title placeholder with text support.
    for placeholder in slide.placeholders:
        if placeholder.has_text_frame and placeholder != slide.shapes.title:
            return placeholder.text_frame

    # Last fallback for custom layouts without body placeholders.
    textbox = slide.shapes.add_textbox(Inches(0.7), Inches(1.7), Inches(12), Inches(5))
    return textbox.text_frame


def clone_slide(prs, source_slide):
    new_slide = prs.slides.add_slide(source_slide.slide_layout)

    for shape in list(new_slide.shapes):
        shape.element.getparent().remove(shape.element)

    for shape in source_slide.shapes:
        new_element = deepcopy(shape.element)
        new_slide.shapes._spTree.insert_element_before(new_element, "p:extLst")

    source_rels = source_slide.part.rels
    target_rels = new_slide.part.rels

    for rId, rel in source_rels.items():
        if rel.reltype.endswith("/slideLayout") or rel.reltype.endswith("/notesSlide"):
            continue

        target = rel.target_ref if rel.is_external else rel.target_part
        target_rels._rels[rId] = _Relationship(
            target_rels._base_uri,
            rId,
            rel.reltype,
            RTM.EXTERNAL if rel.is_external else RTM.INTERNAL,
            target,
        )

    return new_slide


def remove_template_icons(slide):
    # The template contains a decorative icon shape that should not appear in generated decks.
    for shape in list(slide.shapes):
        is_google_icon_shape = "Google Shape" in shape.name
        is_small_icon_picture = (
            shape.shape_type == 13  # MSO_SHAPE_TYPE.PICTURE
            and shape.width < 300000
            and shape.height < 300000
            and shape.left > 6000000
        )

        if is_google_icon_shape or is_small_icon_picture:
            shape.element.getparent().remove(shape.element)


def get_content_shape(slide):
    for shape in slide.shapes:
        if shape.has_text_frame and not shape.is_placeholder and shape.name.startswith("CuadroTexto"):
            return shape

    for shape in slide.shapes:
        if not shape.has_text_frame or shape.is_placeholder:
            continue
        text = shape.text_frame.text or ""
        if "Riesgos" in text or "Fechas" in text or "Comentarios" in text:
            return shape

    return None


def get_content_text_frame(slide):
    content_shape = get_content_shape(slide)
    if content_shape is not None:
        return content_shape.text_frame
    return get_slide_text_frame(slide)


def maybe_shift_content_up(content_shape, data):
    total_lines = (
        len(data["riesgos"])
        + len(data["bloqueantes"])
        + len(data.get("avances_significativos", []))
    )

    # Always move the body up because the new section adds vertical pressure.
    # Add extra progressive shift for slides with many items.
    base_shift_pt = 24
    extra_shift_pt = min(42, max(0, total_lines - 3) * 6)
    shift_pt = base_shift_pt + extra_shift_pt
    content_shape.top -= Pt(shift_pt)


def write_followup_body(text_frame, epic_key, data):
    text_frame.clear()
    text_frame.word_wrap = True

    # Eliminar "BDC" como primer elemento
    set_paragraph_text(text_frame.paragraphs[0], "")

    # Riesgos
    set_paragraph_text(
        text_frame.add_paragraph(),
        "Riesgos: ",
        font_name="Neue Haas Grotesk",
        font_size=10,
        bold=True,
        color=RGBColor(0xd3, 0x26, 0x4a),  # #d3264a
    )
    if data["riesgos"]:
        for item in data["riesgos"]:
            add_bulleted_item_with_link(text_frame, item["summary"], item["url"])
    else:
        set_paragraph_text(
            text_frame.add_paragraph(),
            "No existen",
            font_name="Calibri",
            font_size=8,
        )

    set_paragraph_text(text_frame.add_paragraph(), "")

    # Bloqueantes
    set_paragraph_text(
        text_frame.add_paragraph(),
        "Bloqueantes: ",
        font_name="Neue Haas Grotesk",
        font_size=10,
        bold=True,
        color=RGBColor(0xc0, 0xc0, 0x6b),  # #c0c06b
    )
    if data["bloqueantes"]:
        for item in data["bloqueantes"]:
            add_bulleted_item_with_link(text_frame, item["summary"], item["url"])
    else:
        set_paragraph_text(
            text_frame.add_paragraph(),
            "No existen",
            font_name="Calibri",
            font_size=8,
        )

    set_paragraph_text(text_frame.add_paragraph(), "")

    # Avances significativos
    set_paragraph_text(
        text_frame.add_paragraph(),
        "Avances significativos",
        font_name="Neue Haas Grotesk",
        font_size=10,
        bold=True,
        color=RGBColor(0x28, 0x77, 0x68),  # #287768
    )
    if data.get("avances_significativos"):
        for item in data["avances_significativos"]:
            add_bulleted_item_with_link(text_frame, item["summary"], item["url"])
    else:
        set_paragraph_text(
            text_frame.add_paragraph(),
            "No existen",
            font_name="Calibri",
            font_size=8,
        )

    set_paragraph_text(text_frame.add_paragraph(), "")

    # Comentarios del proyecto
    set_paragraph_text(
        text_frame.add_paragraph(),
        "Comentarios del proyecto: ",
        font_name="Neue Haas Grotesk",
        font_size=10,
        bold=True,
    )
    set_paragraph_text(text_frame.add_paragraph(), "")

    # Fechas
    set_paragraph_text(
        text_frame.add_paragraph(),
        "Fechas ",
        font_name="Neue Haas Grotesk",
        font_size=10,
        bold=True,
    )
    set_paragraph_text(text_frame.add_paragraph(), "")
    set_paragraph_text(text_frame.add_paragraph(), f"Inicio: {data['inicio']}", font_name="Calibri", font_size=8)
    set_paragraph_text(text_frame.add_paragraph(), f"Cierre previsto: {data['fin']}", font_name="Calibri", font_size=8)


def clear_all_slides(prs):
    for idx in range(len(prs.slides) - 1, -1, -1):
        slide_id = prs.slides._sldIdLst[idx]
        rel_id = slide_id.rId
        prs.part.drop_rel(rel_id)
        del prs.slides._sldIdLst[idx]


def update_cover_date(prs):
    today = datetime.now().strftime("%d/%m/%Y")
    if not prs.slides:
        return
    cover_slide = prs.slides[0]
    for shape in cover_slide.shapes:
        if shape.has_text_frame and shape.name == "CuadroTexto 4":
            shape.text = today
            return
    for shape in cover_slide.shapes:
        if shape.has_text_frame and "31/03/2025" in (shape.text or ""):
            shape.text = today
            return


def add_issue_list(text_frame, section_title, issues):
    p = text_frame.add_paragraph()
    p.text = section_title
    p.level = 0

    if not issues:
        p = text_frame.add_paragraph()
        p.text = "No existen"
        p.level = 1
        return

    for item in issues:
        p = text_frame.add_paragraph()
        p.level = 1
        p.add_run().text = "- "
        add_link(p, item["summary"], item["url"])

# --- GENERAR PPT ---
def generate_ppt(epics):
    prs = Presentation("plantilla.pptx")
    update_cover_date(prs)

    donor_slide_index = 6 if len(prs.slides) > 6 else 0
    donor_slide = prs.slides[donor_slide_index]

    sorted_epics = sorted(epics.items(), key=lambda x: x[1]["titulo"].lower())

    generated_slides = [clone_slide(prs, donor_slide) for _ in sorted_epics]

    for slide in generated_slides:
        remove_template_icons(slide)

    for idx in range(len(prs.slides) - len(generated_slides) - 1, 0, -1):
        slide_id = prs.slides._sldIdLst[idx]
        rel_id = slide_id.rId
        prs.part.drop_rel(rel_id)
        del prs.slides._sldIdLst[idx]

    for slide_number, (slide, (epic_key, data)) in enumerate(zip(generated_slides, sorted_epics), start=2):

        title = slide.shapes.title
        content_shape = get_content_shape(slide)
        text_frame = content_shape.text_frame if content_shape is not None else get_content_text_frame(slide)

        # --- TÍTULO ---
        fit_title_to_placeholder(title, data["titulo"])

        pm_placeholder = None
        for shape in slide.shapes:
            if shape.has_text_frame and shape.name.startswith("Marcador de texto"):
                pm_placeholder = shape
                break
        if pm_placeholder:
            style_pm_placeholder(pm_placeholder, data["pm"], title)

        if content_shape is not None:
            maybe_shift_content_up(content_shape, data)

        write_followup_body(text_frame, epic_key, data)

        update_slide_number(slide, slide_number)

    output_candidates = [
        Path("seguimiento_proyectos_SVH.pptx"),
        Path("seguimiento_proyectos_SVH_generado.pptx"),
        Path(f"seguimiento_proyectos_SVH_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pptx"),
    ]

    for candidate in output_candidates:
        try:
            prs.save(candidate)
            print(f"📄 Guardado: {candidate}")
            break
        except PermissionError:
            continue
    else:
        raise PermissionError("No se pudo guardar el PPT porque todos los archivos de salida están bloqueados.")

# --- MAIN ---
if __name__ == "__main__":
    print("🔄 Jira...")
    issues = get_svh_projects()
    print(f"📥 Incidencias fuente SVH: {len(issues)}")

    epics = group_data(issues)
    print(f"📌 Proyectos detectados: {len(epics)}")

    print("📊 Generando PPT SVH...")
    generate_ppt(epics)

    print("✅ PPT SVH generado")