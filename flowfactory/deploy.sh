#!/bin/bash
# Script de déploiement FlowFactory
# Usage : bash deploy.sh

set -e
DIST="$(dirname "$0")/dist"
SRC="$(dirname "$0")"

echo "Copie des fichiers vers dist/..."
cp "$SRC/Code.gs"                    "$DIST/Code.gs"
cp "$SRC/Auth.gs"                    "$DIST/Auth.gs"
cp "$SRC/DataService.gs"             "$DIST/DataService.gs"
cp "$SRC/index.html"                 "$DIST/index.html"
cp "$SRC/css/styles.html"            "$DIST/css_styles.html"
cp "$SRC/js/components.html"         "$DIST/js_components.html"
cp "$SRC/js/app.html"                "$DIST/js_app.html"
cp "$SRC/js/page-dashboard.html"     "$DIST/js_page-dashboard.html"
cp "$SRC/js/page-gantt.html"         "$DIST/js_page-gantt.html"
cp "$SRC/js/page-produits.html"      "$DIST/js_page-produits.html"
cp "$SRC/js/page-incidents.html"     "$DIST/js_page-incidents.html"
cp "$SRC/js/page-ateliers.html"      "$DIST/js_page-ateliers.html"
cp "$SRC/js/page-roles.html"         "$DIST/js_page-roles.html"
cp "$SRC/js/page-config.html"        "$DIST/js_page-config.html"

echo "Push vers Apps Script..."
cd "$DIST"
clasp push --force

echo ""
echo "Création d'une nouvelle version de déploiement..."
clasp deploy --deploymentId "AKfycbwnFu3BdaA4lgN8zqfNi0CMDnLLa9KtXKeucXBmEkrwK-O9u6v8N0jJrtgkcNiDvu5TWQ"

echo ""
echo "OK. Déploiement mis à jour."
echo "URL webapp : https://script.google.com/macros/s/AKfycbwnFu3BdaA4lgN8zqfNi0CMDnLLa9KtXKeucXBmEkrwK-O9u6v8N0jJrtgkcNiDvu5TWQ/exec"
