# 🚗 Gestion Clients — Auto-école

Application web de gestion des élèves avec synchronisation automatique vers Excel.

## 📦 Installation

```bash
pip install fastapi uvicorn openpyxl
```

## 🚀 Lancement

```bash
cd gestion_clients
bash lancer.sh
```

Puis ouvrir http://localhost:8000 dans le navigateur.

## 🔁 Fonctionnement

| Action sur le site | Résultat Excel |
|---|---|
| ✏️ Modifier un client | Ligne mise à jour automatiquement |
| ➕ Ajouter un client | Nouvelle ligne ajoutée |
| 🗑️ Supprimer un client | Ligne supprimée |
| 📊 Télécharger | Fichier `clients_autoecole.xlsx` téléchargé |

## 📁 Fichiers

- `api.py` — Serveur FastAPI (backend)
- `frontend/index.html` — Interface web
- `clients.json` — Base de données locale
- `clients.xlsx` — Fichier Excel (mis à jour automatiquement)
- `lancer.sh` — Script de démarrage

## 🏗️ Architecture

```
Navigateur (HTML/JS)
       ↕ API REST (HTTP)
  FastAPI (api.py)
       ↕
  clients.json  →  clients.xlsx (openpyxl)
```
