#!/data/data/com.termux/files/usr/bin/bash
# EDILPA — Script de lancement
cd "$(dirname "$0")"

echo "╔══════════════════════════════════════════╗"
echo "║  ✝  EDILPA — Gestion des Membres         ║"
echo "╚══════════════════════════════════════════╝"

# Installer les dépendances si nécessaire
pip install -r requirements.txt -q --break-system-packages 2>/dev/null || true

echo "→ Démarrage sur http://127.0.0.1:5000"
python app.py
