"""Elimina páginas de Confluence en el espacio PMO cuyo título empieza por `Backup-`.

El script trabaja en modo seguro por defecto: primero lista las páginas candidatas
y solo las borra si se ejecuta con `--execute`.

Por seguridad:
- limita la búsqueda al espacio `PMO`
- filtra por prefijo exacto de título `Backup-`
- evita borrar páginas que tengan descendientes no coincidentes
- borra de abajo arriba cuando hay jerarquía de páginas coincidentes
"""

from __future__ import annotations

import argparse
import os
import re
import sys
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Set, Tuple

import requests
from requests.auth import HTTPBasicAuth


EMAIL = os.getenv("JIRA_EMAIL", "TU_EMAIL").strip()
API_TOKEN = os.getenv(
    "JIRA_API_TOKEN",
    "TU_API_TOKEN",
).strip()
SITE = os.getenv("ATLASSIAN_SITE", "https://emais.atlassian.net").rstrip("/")

DEFAULT_SPACE_KEY = "PMO"
DEFAULT_TITLE_PREFIX = "Backup"
DEFAULT_HOMEPAGE_ID = "2457602"

AUTH = HTTPBasicAuth(EMAIL, API_TOKEN)
HEADERS = {
    "Accept": "application/json",
    "Content-Type": "application/json",
}


@dataclass
class PageInfo:
    page_id: str
    title: str
    space_key: str
    webui_link: str
    parent_id: Optional[str] = None
    depth: int = 0
    children_ids: List[str] = field(default_factory=list)
    has_non_matching_descendant: bool = False


def build_webui_link(space_key: str, page_id: str) -> str:
    return f"{SITE}/wiki/spaces/{space_key}/pages/{page_id}"


def title_matches_backup_prefix(title: str) -> bool:
    return bool(re.match(r"^Backup\s*-\s*", title or "", flags=re.IGNORECASE))


def validate_confluence_access() -> None:
    url = f"{SITE}/wiki/rest/api/user/current"
    response = requests.get(url, auth=AUTH, headers=HEADERS, timeout=30)
    if response.status_code == 200:
        return

    detail = response.text.strip()
    try:
        payload = response.json()
        detail = payload.get("message") or payload.get("error") or detail
    except ValueError:
        pass

    raise RuntimeError(
        f"No se pudo validar acceso a Confluence. HTTP {response.status_code}. {detail}"
    )


def search_pages(space_key: str, title_prefix: str, limit: int = 200) -> List[PageInfo]:
    url = f"{SITE}/wiki/rest/api/content"
    start = 0
    matches: Dict[str, PageInfo] = {}
    page_num = 0

    while True:
        page_num += 1
        print(f"   - Consultando lote {page_num} (start={start}, limit={limit})...", flush=True)
        params = {
            "spaceKey": space_key,
            "type": "page",
            "limit": limit,
            "start": start,
            "expand": "space,ancestors",
        }
        response = requests.get(url, auth=AUTH, headers=HEADERS, params=params, timeout=60)
        if response.status_code != 200:
            raise RuntimeError(f"Error buscando páginas: HTTP {response.status_code} - {response.text}")

        data = response.json()
        results = data.get("results", [])
        print(f"   - Lote {page_num}: {len(results)} resultados crudos", flush=True)
        if not results:
            break

        for item in results:
            title = item.get("title", "")
            if not title_matches_backup_prefix(title):
                continue

            page_id = str(item.get("id", ""))
            if not page_id:
                continue

            ancestors = item.get("ancestors", []) or []
            parent_id = str(ancestors[-1].get("id")) if ancestors else None
            matches[page_id] = PageInfo(
                page_id=page_id,
                title=title,
                space_key=(item.get("space") or {}).get("key", space_key),
                webui_link=build_webui_link((item.get("space") or {}).get("key", space_key), page_id),
                parent_id=parent_id,
                depth=len(ancestors),
            )

        if len(results) < limit:
            break
        start += len(results)

    print(f"   - Filtradas por prefijo {title_prefix}: {len(matches)}", flush=True)
    return list(matches.values())


def get_child_pages(page_id: str, limit: int = 200) -> List[dict]:
    url = f"{SITE}/wiki/rest/api/content/{page_id}/child/page"
    start = 0
    children: List[dict] = []

    while True:
        params = {"limit": limit, "start": start}
        response = requests.get(url, auth=AUTH, headers=HEADERS, params=params, timeout=60)
        if response.status_code != 200:
            raise RuntimeError(
                f"Error obteniendo hijos de {page_id}: HTTP {response.status_code} - {response.text}"
            )

        data = response.json()
        results = data.get("results", [])
        children.extend(results)

        if not results or len(results) < limit:
            break
        start += len(results)

    return children


def build_page_tree(pages: List[PageInfo]) -> Dict[str, PageInfo]:
    tree: Dict[str, PageInfo] = {page.page_id: page for page in pages}
    for page in pages:
        children = get_child_pages(page.page_id)
        page.children_ids = []
        for child in children:
            child_id = str(child.get("id", ""))
            if child_id:
                page.children_ids.append(child_id)
    return tree


def mark_non_matching_descendants(tree: Dict[str, PageInfo], title_prefix: str) -> None:
    def visit(page_id: str, path: Set[str]) -> bool:
        page = tree.get(page_id)
        if page is None:
            return True
        if page_id in path:
            return True

        new_path = set(path)
        new_path.add(page_id)

        for child_id in page.children_ids:
            child = tree.get(child_id)
            if child is None:
                page.has_non_matching_descendant = True
                return True

            if not title_matches_backup_prefix(child.title):
                page.has_non_matching_descendant = True
                return True

            if visit(child_id, new_path):
                page.has_non_matching_descendant = True
                return True

        page.has_non_matching_descendant = False
        return False

    for page_id in list(tree.keys()):
        visit(page_id, set())


def delete_page(page_id: str) -> None:
    url = f"{SITE}/wiki/rest/api/content/{page_id}"
    response = requests.delete(url, auth=AUTH, headers=HEADERS, timeout=60)
    if response.status_code not in (200, 204):
        raise RuntimeError(f"Error eliminando {page_id}: HTTP {response.status_code} - {response.text}")


def ask_for_confirmation(total_pages: int, deletable_pages: int) -> bool:
    print()
    print(f"Total de candidatas detectadas: {total_pages}")
    print(f"Páginas seguras para eliminar: {deletable_pages}")
    if deletable_pages == 0:
        return False

    total_answer = input(f"Escribe {total_pages} para confirmar el total: ").strip()
    if total_answer != str(total_pages):
        return False

    delete_answer = input("Escribe ELIMINAR para continuar: ").strip()
    return delete_answer == "ELIMINAR"


def ask_yes_no_delete() -> bool:
    answer = input("Quieres eliminar ahora las páginas candidatas? (S/N): ").strip().upper()
    return answer == "S"


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Elimina páginas de Confluence en PMO cuyo título empieza por Backup-.",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument("--space-key", default=DEFAULT_SPACE_KEY, help="Clave del espacio Confluence")
    parser.add_argument("--title-prefix", default=DEFAULT_TITLE_PREFIX, help="Prefijo exacto del título")
    parser.add_argument("--execute", action="store_true", help="Borra realmente las páginas. Sin esta bandera solo lista coincidencias.")
    return parser.parse_args()


def main() -> int:
    args = parse_args()

    print("═══ LIMPIEZA DE PÁGINAS CONFLUENCE ═══")
    print(f"Sitio: {SITE}")
    print(f"Espacio: {args.space_key}")
    print(f"Prefijo: {args.title_prefix}")
    print()

    validate_confluence_access()

    print("1. Buscando páginas candidatas...")
    pages = search_pages(args.space_key, args.title_prefix)
    if not pages:
        print("   No se han encontrado páginas que cumplan el filtro.")
        return 0

    print(f"   ✓ Coincidencias encontradas: {len(pages)}")
    tree = build_page_tree(pages)
    mark_non_matching_descendants(tree, args.title_prefix)

    candidates = sorted(
        pages,
        key=lambda page: (page.depth, page.title.lower(), page.page_id),
        reverse=True,
    )

    print()
    print("Páginas detectadas:")
    for page in candidates:
        safety = "bloqueada" if page.has_non_matching_descendant else "lista"
        print(f"- {page.title} | {page.page_id} | {safety} | {page.webui_link}")

    to_delete = [page for page in candidates if not page.has_non_matching_descendant]
    blocked = [page for page in candidates if page.has_non_matching_descendant]

    if not args.execute:
        print()
        if not ask_yes_no_delete():
            print("Modo simulación: no se ha eliminado nada.")
            return 0

    if not ask_for_confirmation(len(pages), len(to_delete)):
        print()
        print("Operación cancelada por el usuario.")
        return 0

    print()
    if blocked:
        print("Aviso: algunas páginas se omiten porque tienen descendientes no coincidentes:")
        for page in blocked:
            print(f"- {page.title} | {page.page_id}")
        print("Estas páginas no se borran para evitar eliminar contenido fuera del prefijo Backup-.")
        print()

    if not to_delete:
        print("No hay páginas seguras para eliminar.")
        return 0

    print(f"2. Eliminando {len(to_delete)} páginas seguras...")
    deleted = 0
    for page in to_delete:
        delete_page(page.page_id)
        deleted += 1
        print(f"   ✓ Eliminada: {page.title} | {page.page_id}")

    print()
    print("═══ PROCESO COMPLETADO ═══")
    print(f"Eliminadas: {deleted}")
    if blocked:
        print(f"Omitidas por seguridad: {len(blocked)}")

    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise SystemExit(1)
