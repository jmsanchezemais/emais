"""Genera un PDF con formato corporativo a partir de una página de Confluence.

Requisitos:
- python-docx
- requests
- beautifulsoup4
- lxml
- xhtml2pdf (o weasyprint con dependencias)

Ejemplo:
    python confluence_page_to_pdf.py 987627524 --output reporte.pdf
"""

import argparse
import contextlib
import os
import re
import shutil
import sys
import tempfile
from pathlib import Path
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup
from docx import Document

try:
    with open(os.devnull, "w") as devnull:
        with contextlib.redirect_stderr(devnull):
            from weasyprint import HTML
    WEASYPRINT_AVAILABLE = True
except Exception:
    HTML = None
    WEASYPRINT_AVAILABLE = False

DEFAULT_EMAIL = "TU_EMAIL"
DEFAULT_API_TOKEN = (
    "TU_API_TOKEN"
)
EMAIL = os.getenv("JIRA_EMAIL", DEFAULT_EMAIL).strip()
API_TOKEN = os.getenv("JIRA_API_TOKEN", DEFAULT_API_TOKEN).strip()
SITE = os.getenv("ATLASSIAN_SITE", "https://emais.atlassian.net").rstrip("/")
AUTH = (EMAIL, API_TOKEN)
HEADERS = {
    "Content-Type": "application/json",
    "Accept": "application/json",
}

TEMPLATE_PATH = Path(__file__).resolve().parent / "plantilla_técnica_Emais_2024_provisional_v2.3.docx"
LOGO_PATH = Path(__file__).resolve().parent / "logo.jpg"


def _get_style_attr(style, attr_name):
    value = getattr(style.font, attr_name, None)
    if value is not None:
        return value
    if style.base_style is not None:
        return getattr(style.base_style.font, attr_name, None)
    return None


def _style_to_dict(style):
    name = _get_style_attr(style, "name")
    size = _get_style_attr(style, "size")
    color = getattr(_get_style_attr(style, "color"), "rgb", None)
    return {
        "font": name,
        "size_pt": float(size.pt) if size is not None else None,
        "color": f"#{color}" if color is not None else None,
    }


def load_branding_from_docx(template_path: Path) -> dict:
    doc = Document(template_path)
    style_map = {
        "normal": ["Normal"],
        "h1": ["Heading 1", "Título 1"],
        "h2": ["Heading 2", "Título 2"],
        "h3": ["Heading 3", "Título 3"],
        "h4": ["Heading 4", "Título 4"],
        "caption": ["Caption", "Subtle Emphasis"],
    }
    result = {}
    for key, names in style_map.items():
        style = None
        for name in names:
            try:
                style = doc.styles[name]
                break
            except KeyError:
                continue
        if style is None:
            result[key] = None
            continue
        result[key] = _style_to_dict(style)
    return result


def _font_family(font_name: str | None) -> str:
    if not font_name:
        return "Roboto, Arial, sans-serif"
    normalized = font_name.strip().lower()
    if "roboto" in normalized:
        return "Roboto, Arial, sans-serif"
    if "arial" in normalized:
        return "Arial, sans-serif"
    return f"'{font_name}', Arial, sans-serif"


def build_corporate_css(branding: dict, logo_base64: str = "", cover_image_base64: str = "") -> str:
    """Construye CSS con tipografía corporativa y colores Emais compatible con xhtml2pdf."""

    logo_style = ""
    if logo_base64:
        # Logo en la parte superior derecha del documento
        logo_style = f"""
.page-header {{
  position: relative;
  text-align: right;
  margin-bottom: 10px;
}}

.page-logo {{
  width: 110px;
  height: auto;
}}
"""
        
    cover_style = ""
    if cover_image_base64:
        # Portada con imagen y texto superpuesto - simplificado para xhtml2pdf
        cover_style = """
.cover-page {
  width: 100%;
  height: 755px;
  margin: 0 !important;
  padding: 0 !important;
  page-break-after: always;
  position: relative;
  text-align: center;
  display: block;
  background-size: cover;
  background-position: center;
}

.cover-page img {
  width: 100%;
  height: 755px;
  display: block;
  margin: 0;
  padding: 0;
}

.cover-text-container {
  position: absolute;
  bottom: 40px;
  right: 40px;
  z-index: 10;
}

.cover-text {
  background-color: rgba(255, 255, 255, 0.95);
  padding: 15px 25px;
  border-radius: 5px;
  font-size: 18pt;
  font-weight: bold;
  color: #2D2D2D;
  white-space: nowrap;
  box-shadow: 0 2px 8px rgba(0, 0, 0, 0.15);
}
"""
    else:
        # Portada vacía sin imagen (fallback)
        cover_style = """
.cover-page {
  width: 100%;
  height: 755px;
  margin: 0 !important;
  padding: 0 !important;
  page-break-after: always;
  background-color: white;
}

.cover-text-container {
  position: absolute;
  bottom: 40px;
  right: 40px;
  z-index: 10;
}

.cover-text {
  background-color: rgba(255, 255, 255, 0.95);
  padding: 15px 25px;
  border-radius: 5px;
  font-size: 18pt;
  font-weight: bold;
  color: #2D2D2D;
  white-space: nowrap;
}
"""

    return f"""
{logo_style}
{cover_style}

body {{
  font-family: Roboto Light;
  font-size: 10pt;
  line-height: 1.6;
  color: #2D2D2D;
  padding: 20px;
  background-color: #FFFFFF;
}}

.confluence-page {{
  max-width: none;
}}

h1 {{
  font-family: Roboto Medium;
  font-size: 14pt;
  font-weight: bold;
  color: black;
  margin: 1em 0 0.4em;
}}

h2 {{
  font-family: Roboto Medium;
  font-size: 12pt;
  font-weight: bold;
  color: black;
  margin: 0.9em 0 0.3em;
}}

h3 {{
  font-family: Roboto Medium;
  font-size: 12pt;
  font-weight: bold;
  color: black;
  margin: 0.8em 0 0.25em;
}}

h4 {{
  font-family: Roboto Medium;
  font-size: 11pt;
  font-weight: bold;
  color: black;
  margin: 0.6em 0 0.2em;
}}

h1, h2, h3, h4 {{
  page-break-after: avoid;
  page-break-inside: avoid;
  break-inside: avoid;
  break-after: avoid;
  widows: 2;
  orphans: 2;
}}

h1 + *, h2 + *, h3 + *, h4 + * {{
  page-break-before: avoid;
  break-before: avoid;
}}

p {{
  font-family: Roboto Light;
  font-size: 10pt;
  margin: 0 0 0.8em;
}}

ul, ol {{
  font-family: Roboto Light;
  font-size: 10pt;
  margin: 0 0 0.4em 1.5em;
  padding-left: 1.5em;
  list-style-position: outside;
}}

ul {{
  list-style-type: disc;
}}

ol {{
  list-style-type: decimal;
}}

li {{
  display: list-item;
  margin: 0.1em 0;
  padding: 0;
}}

.warning-box {{
  background-color: #FFF3BF;
  border: 1px solid #FFD324;
  padding: 0.85em 1em;
  margin: 0.8em 0;
  color: #4F3D03;
  border-radius: 4px;
}}

.warning-box p {{
  margin: 0;
}}

a {{
  color: #004B2F;
  text-decoration: none;
}}

.toc-list {{
  list-style: none;
  padding-left: 0;
  margin: 0.5em 0 0 0;
}}

.toc-item {{
  display: block;
  margin: 0.25em 0;
}}

.toc-item.level-2 {{
  margin-left: 1.5em;
}}

.toc-item.level-3 {{
  margin-left: 3em;
}}

a:hover {{
  text-decoration: underline;
}}

blockquote {{
  border-left: 4px solid #D1D1D1;
  padding: 0.6em 1em;
  color: #5E5E5E;
  background-color: #F8F8F8;
  margin: 0.8em 0;
}}

pre, code {{
  background: #F3F3F3;
  color: #2D2D2D;
  font-family: 'Courier New', monospace;
  font-size: 9pt;
}}

pre {{
  padding: 0.8em;
  margin: 0.8em 0;
}}

code {{
  padding: 0.2em 0.4em;
}}

table {{
  width: 100%;
  border-collapse: collapse;
  margin: 1em 0;
  font-size: 10pt;
  page-break-inside: avoid;
}}

th {{
  background-color: #353c45;
  border: 1px solid #D1D1D1;
  padding: 0.8em;
  text-align: center;
  font-weight: bold;
  color: white;
}}

td {{
  border: 1px solid #D1D1D1;
  padding: 0.8em;
  vertical-align: top;
  text-align: center;
}}

tbody tr:nth-child(even) {{
  background-color: #FAFAFA;
}}

img {{
  max-width: 100%;
  height: auto;
  display: block;
}}

hr {{
  border: none;
  border-top: 1px solid #D1D1D1;
  margin: 1.5em 0;
}}

.toc {{
  
  padding: 1.2em;
  margin: 1.5em 0;
  page-break-inside: avoid;
}}

.toc-title {{
  font-size: 12pt;
  font-weight: bold;
  color: black;
  margin-bottom: 0.8em;
}}

.toc-list {{
  list-style: none;
  padding: 0;
}}

.toc-item {{
  margin: 0.4em 0;
}}

.toc-item a {{
  color: black;
  text-decoration: none;
}}

.toc-item.level-2 {{
  margin-left: 1.5em;
}}

.toc-item.level-3 {{
  margin-left: 3em;
}}

@media print {{
  h1, h2, h3, h4 {{
    page-break-after: avoid;
  }}
  table {{
    page-break-inside: avoid;
  }}
}}
"""


def validate_auth(email: str | None = None, token: str | None = None, site: str | None = None) -> None:
    global EMAIL, API_TOKEN, SITE, AUTH

    if email:
        EMAIL = email.strip()
    if token:
        API_TOKEN = token.strip()
    if site:
        SITE = site.rstrip("/")

    AUTH = (EMAIL, API_TOKEN)

    if not EMAIL or not API_TOKEN:
        raise RuntimeError(
            "No se han configurado las credenciales de Confluence. "
            "Define JIRA_EMAIL y JIRA_API_TOKEN en las variables de entorno o usa --email y --token."
        )

    if EMAIL == DEFAULT_EMAIL or API_TOKEN == DEFAULT_API_TOKEN:
        print(
            "AVISO: se están usando los valores por defecto para JIRA_EMAIL/JIRA_API_TOKEN. "
            "Comprueba tus variables de entorno y cámbialas si es necesario."
        )


def fetch_confluence_page_data(page_id: str) -> dict:
    """Obtiene el contenido completo de la página incluyendo attachments."""
    url = f"{SITE}/wiki/rest/api/content/{page_id}?expand=body.storage,version,title,metadata.properties,children.attachment"
    response = requests.get(url, auth=AUTH, headers=HEADERS, timeout=30)
    try:
        response.raise_for_status()
    except requests.HTTPError as exc:
        if response.status_code == 403:
            raise RuntimeError(
                "403 Forbidden: el token o el usuario no tienen acceso a la página de Confluence. "
                "Comprueba JIRA_EMAIL, JIRA_API_TOKEN y los permisos del usuario en el espacio BI."
            ) from exc
        raise
    return response.json()


def get_known_image_urls(page_id: str) -> dict:
    """Retorna URLs conocidas de imágenes para page_ids específicos."""
    known_urls_map = {
        "987627524": {
            "image-20260420-144337.png": "https://emais.atlassian.net/wiki/download/attachments/987627524/image-20260420-144337.png",
            "image-20260420-144439.png": "https://emais.atlassian.net/wiki/download/attachments/987627524/image-20260420-144439.png", 
            "image-20260422-064145.png": "https://emais.atlassian.net/wiki/download/attachments/987627524/image-20260422-064145.png",
            "image-20260420-144625.png": "https://emais.atlassian.net/wiki/download/attachments/987627524/image-20260420-144625.png",
            "image-20260420-145406.png": "https://emais.atlassian.net/wiki/download/attachments/987627524/image-20260420-145406.png"
        }
    }
    return known_urls_map.get(page_id, {})
    """Descarga un attachment de Confluence y retorna la ruta local."""
    url = f"{SITE}/wiki/rest/api/content/{attachment_id}/download"
    response = requests.get(url, auth=AUTH, headers={}, timeout=30)
    response.raise_for_status()
    
    file_path = temp_dir / filename
    with open(file_path, "wb") as f:
        f.write(response.content)
    
    return str(file_path)


def download_confluence_image(image_url: str, temp_dir: Path, page_id: str = "") -> str:
    """Descarga una imagen desde una URL de Confluence y retorna la ruta local."""
    try:
        # Si es solo un filename, construir URL completa usando page_id
        if page_id and '/' not in image_url and not image_url.startswith('http'):
            known_urls = get_known_image_urls(page_id)
            if image_url in known_urls:
                image_url = known_urls[image_url]
            else:
                # Intentar URL estándar para otros archivos
                image_url = f"{SITE}/wiki/download/attachments/{page_id}/{image_url}"
        
        # Si es una URL relativa, convertirla a absoluta
        if image_url.startswith('/'):
            image_url = f"{SITE}{image_url}"
        elif not image_url.startswith('http'):
            # URL relativa sin barra inicial
            image_url = f"{SITE}/wiki/{image_url}"
        
        response = requests.get(image_url, auth=AUTH, headers={}, timeout=30)
        response.raise_for_status()
        
        # Extraer nombre del archivo de la URL
        filename = image_url.split('/')[-1].split('?')[0]
        if not filename or '.' not in filename:
            filename = f"image_{hash(image_url) % 10000}.png"
        
        file_path = temp_dir / filename
        with open(file_path, "wb") as f:
            f.write(response.content)
        
        return str(file_path)
    except Exception as e:
        print(f"AVISO: No se pudo descargar imagen {image_url}: {e}")
        return ""


def process_confluence_html_for_pdf(html: str, page_data: dict, temp_dir: Path) -> str:
    """Procesa el HTML de Confluence para PDF, descargando imágenes y procesando macros."""
    soup = BeautifulSoup(html, "html.parser")
    page_id = page_data.get("id", "")
    
    for tag in soup(["script", "style", "link"]):
        tag.decompose()

    for macro in soup.find_all("ac:structured-macro"):
        macro_name = macro.get("ac:name", "").lower()
        body = macro.find("ac:rich-text-body") or macro.find("ac:plain-text-body")
        if body is not None:
            body_html = BeautifulSoup(body.decode_contents(), "html.parser")
            if macro_name == "warning":
                wrapper = soup.new_tag("div", **{"class": "warning-box"})
                for child in list(body_html.contents):
                    wrapper.append(child)
                macro.replace_with(wrapper)
            else:
                macro.insert_after(body_html)
                macro.decompose()
        else:
            macro.decompose()
    
    # Procesar imágenes en elementos ac:image con ri:attachment
    for img in soup.find_all("ac:image"):
        attachment = img.find("ri:attachment")
        if attachment:
            filename = attachment.get("ri:filename", "")
            if filename:
                try:
                    # Intentar descargar usando URL directa de attachment
                    local_path = download_confluence_image(filename, temp_dir, page_id)
                    if local_path:
                        new_img = soup.new_tag("img", src=local_path)
                        if img.get("ac:width"):
                            width_px = str(int(img.get("ac:width", 400)))
                            new_img["style"] = f"max-width:{width_px}px; height:auto;"
                        img.replace_with(new_img)
                    else:
                        # Fallback: intentar con attachment API
                        attachments = page_data.get("children", {}).get("attachment", {}).get("results", [])
                        attachment_map = {att.get("title"): att.get("id") for att in attachments}
                        if filename in attachment_map:
                            local_path = download_confluence_attachment(
                                attachment_map[filename], filename, temp_dir
                            )
                            new_img = soup.new_tag("img", src=local_path)
                            if img.get("ac:width"):
                                width_px = str(int(img.get("ac:width", 400)))
                                new_img["style"] = f"max-width:{width_px}px; height:auto;"
                            img.replace_with(new_img)
                except Exception as e:
                    print(f"AVISO: No se pudo descargar {filename}: {e}")
    
    # Buscar todas las URLs de imágenes en el HTML (incluso en atributos data- o style)
    for element in soup.find_all(True):
        for attr_name, attr_value in element.attrs.items():
            if isinstance(attr_value, str) and ('atlassian.net' in attr_value or attr_value.startswith('/')):
                # Buscar patrones de URLs de imágenes
                if any(pattern in attr_value.lower() for pattern in ['download', 'attachments', 'thumbnail', '.png', '.jpg', '.jpeg', '.gif', '.svg']):
                    if not attr_value.startswith('blob:'):
                        try:
                            local_path = download_confluence_image(attr_value, temp_dir, page_id)
                            if local_path:
                                if attr_name == 'src':
                                    element[attr_name] = local_path
                                elif attr_name == 'data-src':
                                    element['src'] = local_path
                                    del element[attr_name]
                        except Exception as e:
                            print(f"AVISO: Error procesando imagen desde atributo {attr_name}: {e}")
    
    # Procesar imágenes directas en elementos img
    for img in soup.find_all("img"):
        src = img.get("src", "")
        if src:
            # Saltar URLs blob (no se pueden descargar)
            if src.startswith("blob:"):
                print(f"AVISO: Saltando imagen blob (no descargable): {src[:100]}...")
                img.decompose()  # Remover la imagen ya que no se puede mostrar en PDF
                continue
            
            # Intentar descargar imágenes de Confluence
            if "atlassian.net" in src or src.startswith("/"):
                try:
                    local_path = download_confluence_image(src, temp_dir, page_id)
                    if local_path:
                        img["src"] = local_path
                    else:
                        img.decompose()  # Remover si no se pudo descargar
                except Exception as e:
                    print(f"AVISO: Error procesando imagen {src[:100]}...: {e}")
                    img.decompose()
    
    # Limpiar atributos no deseados
    for element in soup.find_all(True):
        if element.has_attr("style"):
            del element["style"]
        if element.has_attr("ac:align"):
            del element["ac:align"]
        if element.has_attr("ac:layout"):
            del element["ac:layout"]
    
    # Remover elementos ri:attachment restantes
    for ri_attachment in soup.find_all("ri:attachment"):
        ri_attachment.decompose()
    
    return str(soup)


def generate_table_of_contents(html: str) -> tuple[str, str]:
    """Genera un índice en HTML basado en los headings del contenido."""
    soup = BeautifulSoup(html, "html.parser")
    headings = soup.find_all(["h1", "h2", "h3", "h4"])
    
    if not headings:
        return "", html
    
    toc_html = '<div class="toc"><div class="toc-title">Índice</div><ul class="toc-list">'
    
    for idx, heading in enumerate(headings):
        level = int(heading.name[1])
        heading_id = f"heading-{idx}"
        heading["id"] = heading_id
        
        text = heading.get_text(strip=True)
        if not text:
            continue
        
        level_class = f"level-{level}"
        toc_html += f'<li class="toc-item {level_class}"><a href="#{heading_id}">{text}</a></li>'
    
    toc_html += '</ul></div>'
    
    return toc_html, soup.prettify()


def load_logo_as_base64(logo_path: Path) -> str:
    """Carga el logo como base64 para incrustarlo en CSS."""
    if not logo_path.exists():
        return ""
    try:
        import base64
        with open(logo_path, "rb") as f:
            return base64.b64encode(f.read()).decode("utf-8")
    except Exception as e:
        print(f"AVISO: No se pudo cargar el logo: {e}")
        return ""


def render_pdf(html: str, output_path: Path) -> None:
    if WEASYPRINT_AVAILABLE and HTML is not None:
        HTML(string=html, base_url=SITE).write_pdf(str(output_path))
        return

    pdfkit = None
    try:
        import pdfkit
    except ImportError:
        pdfkit = None

    if pdfkit is not None and shutil.which("wkhtmltopdf") is not None:
        pdfkit.from_string(html, str(output_path))
        return

    try:
        from xhtml2pdf import pisa
    except Exception as exc:
        if pdfkit is not None:
            raise RuntimeError(
                "Se encontró pdfkit pero no wkhtmltopdf. Instala wkhtmltopdf y asegúrate de que esté en el PATH, "
                "o instala 'weasyprint' con sus dependencias, o instala 'xhtml2pdf'."
            ) from exc
        raise RuntimeError(
            "No se encontró un motor PDF compatible. Instala 'weasyprint' con sus dependencias, "
            "o instala 'pdfkit' y 'wkhtmltopdf', o 'xhtml2pdf'."
        ) from exc

    with open(output_path, "wb") as output_file:
        pisa_status = pisa.CreatePDF(html, dest=output_file)
    if pisa_status.err:
        raise RuntimeError(f"Error generando el PDF con xhtml2pdf: {pisa_status.err}")
    
    # Verificar que el archivo se creó correctamente
    if output_path.exists():
        size = output_path.stat().st_size
        if size == 0:
            raise RuntimeError("El PDF generado tiene 0 bytes - posible error en la conversión")
    else:
        raise RuntimeError("El archivo PDF no se creó")


def generate_pdf(page_id: str, output_path: Path, template_path: Path | None = None) -> Path:
    if template_path is None:
        template_path = TEMPLATE_PATH
    
    branding = load_branding_from_docx(template_path)
    logo_base64 = load_logo_as_base64(LOGO_PATH)
    
    page_data = fetch_confluence_page_data(page_id)
    title = page_data.get("title", f"page_{page_id}")
    storage_html = page_data.get("body", {}).get("storage", {}).get("value", "")
    
    if not storage_html:
        raise ValueError(f"No HTML content found for Confluence page {page_id}.")
    
    with tempfile.TemporaryDirectory() as temp_dir:
        temp_path = Path(temp_dir)
        processed_html = process_confluence_html_for_pdf(storage_html, page_data, temp_path)
        
        toc_html, processed_html_with_ids = generate_table_of_contents(processed_html)
        
        css = build_corporate_css(branding, logo_base64)
        
        body_content = f"{toc_html}\n{processed_html_with_ids}"
        
        # Agregar logo si está disponible
        logo_html = ""
        if logo_base64:
            logo_html = f'<div class="page-header"><img src="data:image/jpeg;base64,{logo_base64}" alt="Logo Emais" class="page-logo" /></div>'
        
        final_html = f"""<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>{title}</title>
  <style>{css}</style>
</head>
<body>
  <article class="confluence-page">
    {logo_html}
    <h1>{title}</h1>
    {body_content}
  </article>
</body>
</html>
"""
        
        output_path.parent.mkdir(parents=True, exist_ok=True)
        render_pdf(final_html, output_path)
    
    return output_path


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Genera un PDF con estilo corporativo a partir de una página de Confluence."
    )
    parser.add_argument("page_id", help="ID de la página de Confluence (por ejemplo 987627524)")
    parser.add_argument(
        "--output",
        help="Ruta de salida del PDF. Por defecto usa page_<ID>.pdf en el directorio actual.",
        default=None,
    )
    parser.add_argument(
        "--template",
        help="Ruta opcional a la plantilla DOCX de identidad corporativa.",
        default=None,
    )
    parser.add_argument(
        "--email",
        help="Email del usuario de Confluence/Jira. Si se omite, se usa JIRA_EMAIL.",
        default=None,
    )
    parser.add_argument(
        "--token",
        help="Token de API de Confluence/Jira. Si se omite, se usa JIRA_API_TOKEN.",
        default=None,
    )
    parser.add_argument(
        "--site",
        help="URL base de Atlassian. Si se omite, se usa ATLASSIAN_SITE.",
        default=None,
    )
    args = parser.parse_args()

    try:
        validate_auth(email=args.email, token=args.token, site=args.site)
        output = Path(args.output) if args.output else Path.cwd() / f"page_{args.page_id}.pdf"
        template = Path(args.template) if args.template else TEMPLATE_PATH

        result_path = generate_pdf(args.page_id, output, template)
        print(f"PDF generado: {result_path}")
    except Exception as exc:
        print(f"ERROR: {exc}")
        sys.exit(1)


if __name__ == "__main__":
    main()
