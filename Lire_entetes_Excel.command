#!/bin/bash

SCRIPT_DIR="$(cd -- "$(dirname -- "$0")" && pwd)"
cd "$SCRIPT_DIR" || exit 1

if ! command -v python3 >/dev/null 2>&1; then
    echo "Python 3 est introuvable. Installez Python 3, puis relancez ce fichier."
    read -r -p "Appuyez sur Entrée pour fermer cette fenêtre."
    exit 1
fi

if [ ! -x ".venv/bin/python" ]; then
    echo "Préparation de l'environnement Python..."
    if ! python3 -m venv .venv; then
        echo "Impossible de créer l'environnement Python."
        read -r -p "Appuyez sur Entrée pour fermer cette fenêtre."
        exit 1
    fi
fi

if ! .venv/bin/python -c "import openpyxl" >/dev/null 2>&1; then
    echo "Installation des dépendances (une seule fois)..."
    if ! .venv/bin/python -m pip install -r requirements.txt; then
        echo "L'installation des dépendances a échoué. Vérifiez votre connexion Internet."
        read -r -p "Appuyez sur Entrée pour fermer cette fenêtre."
        exit 1
    fi
fi

exec .venv/bin/python lire_entetes_excel.py
