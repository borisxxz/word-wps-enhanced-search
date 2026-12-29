#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
PLUGIN_NAME="EnhancedSearch"
PLUGIN_VER="1.0.0"
SRC_DIR="${SCRIPT_DIR}/../dist/wps-js/${PLUGIN_NAME}_${PLUGIN_VER}"

if [ ! -d "$SRC_DIR" ]; then
  echo "[ERROR] Missing built WPS JSAPI package: $SRC_DIR"
  echo "Please run build.ps1 first or ensure dist/wps-js/${PLUGIN_NAME}_${PLUGIN_VER} exists."
  exit 1
fi

OS="$(uname -s)"
if [ "$OS" = "Darwin" ]; then
  ADDONS_DIR="$HOME/Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons"
else
  ADDONS_DIR="$HOME/.local/share/Kingsoft/wps/jsaddons"
fi

mkdir -p "$ADDONS_DIR"
TARGET_DIR="$ADDONS_DIR/${PLUGIN_NAME}_${PLUGIN_VER}"
rm -rf "$TARGET_DIR"
cp -R "$SRC_DIR" "$TARGET_DIR"

PUBLISH_XML="$ADDONS_DIR/publish.xml"
ENTRY="<jsplugin name=\"${PLUGIN_NAME}\" version=\"${PLUGIN_VER}\" type=\"wps\" url=\"file://\" enable=\"enable_dev\" />"

python3 - "$PUBLISH_XML" "$PLUGIN_NAME" "$ENTRY" <<'PY'
import os, re, sys
xml_path, name, entry = sys.argv[1], sys.argv[2], sys.argv[3]
if os.path.exists(xml_path):
    with open(xml_path, "r", encoding="utf-8") as f:
        content = f.read()
else:
    content = '<?xml version="1.0" encoding="UTF-8"?>\n<jsplugins>\n</jsplugins>\n'

pattern = re.compile(r'\s*<jsplugin\b[^>]*\bname="' + re.escape(name) + r'"[^>]*/?>')
content = pattern.sub('', content)
if '</jsplugins>' in content:
    content = content.replace('</jsplugins>', f'  {entry}\n</jsplugins>')
else:
    content = f'<?xml version="1.0" encoding="UTF-8"?>\n<jsplugins>\n  {entry}\n</jsplugins>\n'

with open(xml_path, "w", encoding="utf-8") as f:
    f.write(content)
PY

echo "[OK] Installed ${PLUGIN_NAME}_${PLUGIN_VER} to $TARGET_DIR"
echo "     Updated $PUBLISH_XML"
echo "     Please completely quit and restart WPS Office."
