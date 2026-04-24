# =========================
# Este script automatiza la creación de una HU en Jira para el control presupuestario de un proyecto, junto con tareas derivadas y su vinculación.
# =========================

import requests
from requests.auth import HTTPBasicAuth
from datetime import datetime, timedelta
import json

# =========================
# 🔧 CONFIGURACIÓN
# =========================
EMAIL = "TU_EMAIL".strip()
API_TOKEN = "TU_API_TOKEN".strip()
SITE = "https://emais.atlassian.net"
PROJECT_KEY = "https://emais.atlassian.net/jira/software/c/projects/JOSE/"

days_per_HU = 3
hours_per_day = 8

auth = HTTPBasicAuth(EMAIL, API_TOKEN)
headers = {
    "Accept": "application/json",
    "Content-Type": "application/json"
}

# =========================
# 1️⃣ Obtener accountId
# =========================
def get_account_id():
    url = f"{SITE}/rest/api/3/myself"
    response = requests.get(url, headers=headers, auth=auth)
    
    if response.status_code == 200:
        account_id = response.json()["accountId"]
        print(f"✅ accountId obtenido: {account_id}")
        return account_id
    else:
        print(f"❌ Error obteniendo accountId: {response.text}")
        exit()

# =========================
# 2️⃣ Obtener campo Start Date
# =========================
def get_start_date_field():
    url = f"{SITE}/rest/api/3/field"
    response = requests.get(url, headers=headers, auth=auth)
    
    if response.status_code == 200:
        fields = response.json()
        for field in fields:
            if "start date" in field["name"].lower():
                print(f"✅ Campo Start Date encontrado: {field['id']}")
                return field["id"]
    print("❌ No se encontró campo Start Date")
    exit()

# =========================
# 🧠 Generador ADF
# =========================
def create_adf_description(title, objetivo, extra_sections):
    def paragraph(text, bold_words=None):
        content = []
        for word in text.split(" "):
            if bold_words and word.strip(":").lower() in bold_words:
                content.append({
                    "type": "text",
                    "text": word + " ",
                    "marks": [{"type": "strong"}]
                })
            else:
                content.append({
                    "type": "text",
                    "text": word + " "
                })
        return {
            "type": "paragraph",
            "content": content
        }

    adf = {
        "type": "doc",
        "version": 1,
        "content": [
            paragraph(f"Objetivo: {objetivo}", ["objetivo"]),
            {"type": "paragraph", "content": [{"type": "text", "text": ""}]}
        ]
    }

    for section in extra_sections:
        adf["content"].append(paragraph(section, ["flujo", "roles", "entradas", "salidas", "sla"]))

    return adf

# =========================
# 📅 Fechas y estimación
# =========================
def get_dates_and_estimate():
    start_date = datetime.now().date()
    due_date = start_date + timedelta(days=days_per_HU)
    estimate = days_per_HU * hours_per_day * 3600

    return start_date.isoformat(), due_date.isoformat(), estimate

# =========================
# 3️⃣ Crear HU
# =========================
def create_user_story(account_id, start_field):
    start_date, due_date, estimate = get_dates_and_estimate()

    objetivo = "Como Jefe de Proyecto quiero controlar el presupuesto del proyecto para garantizar la viabilidad económica y la toma de decisiones"

    extra_sections = [
        "Flujo de trabajo: recogida de horas desde Jira, actualización en Excel, cierre mensual y análisis de desviaciones",
        "Roles: PM, PMO, Financial Controller, Sponsor y Steering Committee",
        "Entradas: presupuesto aprobado, horas imputadas y tarifas",
        "Salidas: control presupuestario actualizado, previsión a cierre y facturación",
        "SLA: actualización mensual en los primeros 5 días hábiles"
    ]

    adf = create_adf_description("HU Control Presupuestario", objetivo, extra_sections)

    url = f"{SITE}/rest/api/3/issue"

    payload = {
        "fields": {
            "project": {"key": PROJECT_KEY},
            "summary": "HU - Control presupuestario y financiero del proyecto",
            "issuetype": {"name": "Story"},
            "description": adf,
            "assignee": {"id": account_id},
            "timetracking": {
                "originalEstimateSeconds": estimate
            },
            start_field: start_date,
            "duedate": due_date
        }
    }

    response = requests.post(url, headers=headers, auth=auth, data=json.dumps(payload))

    if response.status_code == 201:
        issue_key = response.json()["key"]
        print(f"✅ HU creada: {issue_key}")
        return issue_key
    else:
        print(f"❌ Error creando HU: {response.text}")
        exit()

# =========================
# 4️⃣ Crear tareas
# =========================
def create_task(summary, description_text, account_id, start_field):
    start_date, due_date, estimate = get_dates_and_estimate()

    adf = create_adf_description(
        summary,
        description_text,
        ["Tarea derivada del flujo de control presupuestario"]
    )

    url = f"{SITE}/rest/api/3/issue"

    payload = {
        "fields": {
            "project": {"key": PROJECT_KEY},
            "summary": summary,
            "issuetype": {"name": "Task"},
            "description": adf,
            "assignee": {"id": account_id},
            "timetracking": {
                "originalEstimateSeconds": estimate
            },
            start_field: start_date,
            "duedate": due_date
        }
    }

    response = requests.post(url, headers=headers, auth=auth, data=json.dumps(payload))

    if response.status_code == 201:
        issue_key = response.json()["key"]
        print(f"✅ Tarea creada: {issue_key}")
        return issue_key
    else:
        print(f"❌ Error creando tarea: {response.text}")
        return None

# =========================
# 5️⃣ Vincular tareas
# =========================
def link_issue(blocker, blocked):
    url = f"{SITE}/rest/api/3/issueLink"

    payload = {
        "type": {"name": "Blocks"},
        "inwardIssue": {"key": blocker},
        "outwardIssue": {"key": blocked}
    }

    response = requests.post(url, headers=headers, auth=auth, data=json.dumps(payload))

    if response.status_code == 201:
        print(f"🔗 Vinculación creada: {blocker} bloquea {blocked}")
    else:
        print(f"❌ Error vinculando: {response.text}")

# =========================
# 🚀 MAIN
# =========================
if __name__ == "__main__":
    account_id = get_account_id()
    start_field = get_start_date_field()

    hu_key = create_user_story(account_id, start_field)

    tasks = [
        ("Recogida de horas desde Jira", "Como PM quiero obtener las horas imputadas en Jira para calcular costes reales"),
        ("Actualización Excel presupuestario", "Como PM quiero actualizar el Excel corporativo para reflejar costes y desviaciones"),
        ("Cierre económico mensual", "Como PM quiero cerrar mensualmente el estado económico para tener control actualizado"),
        ("Gestión de hitos de facturación", "Como PM quiero registrar y validar hitos para permitir facturación"),
        ("Análisis de desviaciones", "Como PM quiero analizar desviaciones para aplicar acciones correctivas"),
        ("Reporting a stakeholders", "Como PM quiero reportar el estado económico para informar a Sponsor y PMO")
    ]

    for summary, desc in tasks:
        task_key = create_task(summary, desc, account_id, start_field)
        if task_key:
            link_issue(task_key, hu_key)

    print("🎯 Proceso completado")