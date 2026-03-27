#!/bin/bash
# ============================================================
# deploy.sh — Aplatie les fichiers src/ vers dist/ et pousse vers Apps Script
# Usage : bash deploy.sh
# ============================================================

set -e

SRC="$(dirname "$0")"
DIST="$SRC/dist"

echo "==> Nettoyage de dist/..."
find "$DIST" -name "*.gs" -o -name "*.html" -o -name "*.json" | grep -v ".clasp.json" | xargs rm -f 2>/dev/null || true

echo "==> Copie des fichiers .gs..."
for f in "$SRC"/*.gs; do
  [ -f "$f" ] && cp "$f" "$DIST/"
done

echo "==> Copie appsscript.json..."
cp "$SRC/appsscript.json" "$DIST/"

echo "==> Transformation index.html (chemins include aplatis)..."
# Remplace include('css/styles') → include('css_styles') et include('js/xxx') → include('js_xxx')
sed "s|include('css/styles')|include('css_styles')|g; s|include('js/\([^']*\)')|include('js_\1')|g" \
  "$SRC/index.html" > "$DIST/index.html"

echo "==> Aplatissement des fichiers CSS et JS..."
# css/styles.html → css_styles.html
cp "$SRC/css/styles.html" "$DIST/css_styles.html"

# js/*.html → js_*.html (remplace / par _)
for f in "$SRC/js/"*.html; do
  name=$(basename "$f")
  cp "$f" "$DIST/js_$name"
done

echo "==> Push vers Apps Script..."
cd "$DIST"
clasp push

echo ""
echo "✓ Déploiement terminé."
echo "  Pour créer une nouvelle version : clasp deploy --description 'v2.x'"
