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