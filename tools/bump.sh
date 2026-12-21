#!/bin/sh
# Stamp a new version on every script/style URL so browsers fetch the new files
# right after a deploy (GitHub Pages lets browsers cache them for 10 minutes).
V=$(date +%Y%m%d%H%M)
cd "$(dirname "$0")/.."
sed -i -E "s#(style\.css|js/app\.js|vendor/jszip\.min\.js)(\?v=[0-9]+)?\"#\1?v=$V\"#g" index.html
sed -i -E "s#'\./(engine|render|script)\.js(\?v=[0-9]+)?'#'./\1.js?v=$V'#g" js/*.js
echo "version $V"
