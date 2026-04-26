#!/bin/bash
# Lance le serveur de gestion des élèves
cd "$(dirname "$0")"
echo ""
echo "  🚗  Gestion Clients — Auto-école"
echo "  ================================"
echo "  ✅  Serveur démarré !"
echo "  🌐  Ouvrez votre navigateur sur : http://localhost:8000"
echo "  📊  Le fichier Excel se met à jour automatiquement"
echo "  ⏹   Ctrl+C pour arrêter"
echo ""
uvicorn api:app --host 0.0.0.0 --port 8000 --reload
