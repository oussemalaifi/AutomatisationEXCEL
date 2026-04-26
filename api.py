from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.staticfiles import StaticFiles
from fastapi.responses import FileResponse
from pydantic import BaseModel
from typing import Optional
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import json, os, datetime

app = FastAPI(title="Gestion Clients")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

DATA_FILE = "clients.json"
EXCEL_FILE = "clients.xlsx"

STATUTS = ["En cours", "Permis obtenu", "Abandon", "En attente", "Suspendu"]

class Client(BaseModel):
    id: Optional[int] = None
    nom: str
    prenom: str
    telephone: str
    email: str
    date_inscription: str
    moniteur: str
    heures_conduites: int
    statut: str
    notes: Optional[str] = ""

def load_clients():
    if not os.path.exists(DATA_FILE):
        return init_default_clients()
    with open(DATA_FILE, "r", encoding="utf-8") as f:
        return json.load(f)

def save_clients(clients):
    with open(DATA_FILE, "w", encoding="utf-8") as f:
        json.dump(clients, f, ensure_ascii=False, indent=2)
    export_excel(clients)

def init_default_clients():
    clients = [
        {"id": 1, "nom": "Martin", "prenom": "Sophie", "telephone": "06 12 34 56 78", "email": "sophie.martin@email.fr", "date_inscription": "2024-01-15", "moniteur": "M. Dupont", "heures_conduites": 35, "statut": "Permis obtenu", "notes": "Reçue du premier coup"},
        {"id": 2, "nom": "Bernard", "prenom": "Lucas", "telephone": "07 23 45 67 89", "email": "lucas.bernard@email.fr", "date_inscription": "2024-02-03", "moniteur": "Mme Leroy", "heures_conduites": 22, "statut": "En cours", "notes": "Travaille sur le créneau"},
        {"id": 3, "nom": "Dubois", "prenom": "Camille", "telephone": "06 34 56 78 90", "email": "camille.dubois@email.fr", "date_inscription": "2024-01-28", "moniteur": "M. Dupont", "heures_conduites": 18, "statut": "En cours", "notes": ""},
        {"id": 4, "nom": "Thomas", "prenom": "Hugo", "telephone": "07 45 67 89 01", "email": "hugo.thomas@email.fr", "date_inscription": "2023-11-10", "moniteur": "Mme Petit", "heures_conduites": 40, "statut": "Permis obtenu", "notes": "Excellent élève"},
        {"id": 5, "nom": "Robert", "prenom": "Manon", "telephone": "06 56 78 90 12", "email": "manon.robert@email.fr", "date_inscription": "2024-03-01", "moniteur": "M. Dupont", "heures_conduites": 8, "statut": "En attente", "notes": "Code non encore obtenu"},
        {"id": 6, "nom": "Richard", "prenom": "Nathan", "telephone": "07 67 89 01 23", "email": "nathan.richard@email.fr", "date_inscription": "2023-12-05", "moniteur": "Mme Leroy", "heures_conduites": 30, "statut": "Abandon", "notes": "Arrêt temporaire"},
        {"id": 7, "nom": "Petit", "prenom": "Léa", "telephone": "06 78 90 12 34", "email": "lea.petit@email.fr", "date_inscription": "2024-02-20", "moniteur": "Mme Petit", "heures_conduites": 15, "statut": "En cours", "notes": "Progrès rapides"},
        {"id": 8, "nom": "Moreau", "prenom": "Tom", "telephone": "07 89 01 23 45", "email": "tom.moreau@email.fr", "date_inscription": "2024-01-08", "moniteur": "M. Dupont", "heures_conduites": 28, "statut": "Suspendu", "notes": "Reprise prévue en avril"},
        {"id": 9, "nom": "Simon", "prenom": "Emma", "telephone": "06 90 12 34 56", "email": "emma.simon@email.fr", "date_inscription": "2024-03-15", "moniteur": "Mme Leroy", "heures_conduites": 5, "statut": "En cours", "notes": "Début de formation"},
        {"id": 10, "nom": "Laurent", "prenom": "Théo", "telephone": "07 01 23 45 67", "email": "theo.laurent@email.fr", "date_inscription": "2023-10-22", "moniteur": "Mme Petit", "heures_conduites": 42, "statut": "Permis obtenu", "notes": "Mention très bien"},
    ]
    save_clients(clients)
    return clients

def statut_color(statut):
    colors = {
        "Permis obtenu": "C6EFCE",
        "En cours":      "FFEB9C",
        "En attente":    "DDEBF7",
        "Abandon":       "FFC7CE",
        "Suspendu":      "E2EFDA",
    }
    return colors.get(statut, "FFFFFF")

def export_excel(clients):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Clients"

    # Header style
    header_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill("solid", start_color="1F4E79")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers = ["ID", "Nom", "Prénom", "Téléphone", "Email", "Date Inscription",
               "Moniteur", "Heures Conduites", "Statut", "Notes"]
    col_widths = [5, 15, 15, 18, 28, 18, 18, 18, 16, 30]

    # Title row
    ws.merge_cells("A1:J1")
    ws["A1"] = f"📋 Gestion des Élèves — Auto-école  |  Mis à jour : {datetime.datetime.now().strftime('%d/%m/%Y %H:%M')}"
    ws["A1"].font = Font(name="Arial", bold=True, size=13, color="1F4E79")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    # Headers row 2
    for col, (h, w) in enumerate(zip(headers, col_widths), 1):
        cell = ws.cell(row=2, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = border
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.row_dimensions[2].height = 22

    # Data rows
    data_align = Alignment(horizontal="left", vertical="center", wrap_text=False)
    center_align = Alignment(horizontal="center", vertical="center")

    for row_idx, c in enumerate(clients, 3):
        color = statut_color(c["statut"])
        row_fill = PatternFill("solid", start_color=color)
        values = [
            c["id"], c["nom"], c["prenom"], c["telephone"], c["email"],
            c["date_inscription"], c["moniteur"], c["heures_conduites"],
            c["statut"], c.get("notes", "")
        ]
        for col, val in enumerate(values, 1):
            cell = ws.cell(row=row_idx, column=col, value=val)
            cell.font = Font(name="Arial", size=10)
            cell.fill = row_fill
            cell.border = border
            cell.alignment = center_align if col in (1, 8) else data_align
        ws.row_dimensions[row_idx].height = 18

    # Summary sheet
    ws2 = wb.create_sheet("Résumé")
    ws2["A1"] = "Statistiques"
    ws2["A1"].font = Font(name="Arial", bold=True, size=13, color="1F4E79")
    ws2.merge_cells("A1:B1")

    stats = {}
    for c in clients:
        stats[c["statut"]] = stats.get(c["statut"], 0) + 1

    ws2["A2"] = "Statut"
    ws2["B2"] = "Nombre"
    for cell in [ws2["A2"], ws2["B2"]]:
        cell.font = Font(name="Arial", bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", start_color="1F4E79")
        cell.alignment = Alignment(horizontal="center")

    for i, (statut, count) in enumerate(stats.items(), 3):
        ws2.cell(row=i, column=1, value=statut).font = Font(name="Arial", size=10)
        ws2.cell(row=i, column=2, value=count).font = Font(name="Arial", size=10)
        c_fill = PatternFill("solid", start_color=statut_color(statut))
        ws2.cell(row=i, column=1).fill = c_fill
        ws2.cell(row=i, column=2).fill = c_fill

    total_row = 3 + len(stats)
    ws2.cell(row=total_row, column=1, value="TOTAL").font = Font(name="Arial", bold=True)
    ws2.cell(row=total_row, column=2, value=f'=SUM(B3:B{total_row-1})').font = Font(name="Arial", bold=True)
    ws2.column_dimensions["A"].width = 18
    ws2.column_dimensions["B"].width = 12

    wb.save(EXCEL_FILE)

# ---- Routes ----

@app.get("/clients")
def get_clients():
    return load_clients()

@app.post("/clients")
def create_client(client: Client):
    clients = load_clients()
    new_id = max((c["id"] for c in clients), default=0) + 1
    client.id = new_id
    clients.append(client.model_dump())
    save_clients(clients)
    return client

@app.put("/clients/{client_id}")
def update_client(client_id: int, client: Client):
    clients = load_clients()
    for i, c in enumerate(clients):
        if c["id"] == client_id:
            client.id = client_id
            clients[i] = client.model_dump()
            save_clients(clients)
            return client
    raise HTTPException(status_code=404, detail="Client non trouvé")

@app.delete("/clients/{client_id}")
def delete_client(client_id: int):
    clients = load_clients()
    new_clients = [c for c in clients if c["id"] != client_id]
    if len(new_clients) == len(clients):
        raise HTTPException(status_code=404, detail="Client non trouvé")
    save_clients(new_clients)
    return {"message": "Client supprimé"}

@app.get("/download-excel")
def download_excel():
    if not os.path.exists(EXCEL_FILE):
        clients = load_clients()
        export_excel(clients)
    return FileResponse(
        EXCEL_FILE,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename="clients_autoecole.xlsx"
    )

app.mount("/", StaticFiles(directory="frontend", html=True), name="frontend")
