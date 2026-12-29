#!/usr/bin/env bash
set -euo pipefail

PLUGIN_NAME="EnhancedSearch"
PLUGIN_VER="1.0.0"

OS="$(uname -s)"
if [ "$OS" = "Darwin" ]; then
  ADDONS_DIR="$HOME/Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons"
else
  ADDONS_DIR="$HOME/.local/share/Kingsoft/wps/jsaddons"
fi

rm -rf "$ADDONS_DIR/${PLUGIN_NAME}_${PLUGIN_VER}"
PUBLISH_XML="$ADDONS_DIR/publish.xml"
if [ -f "$PUBLISH_XML" ]; then
  python3 - "$PUBLISH_XML" "$PLUGIN_NAME" <<'PY'
import re, sys
xml_path, name = sys.argv[1], sys.argv[2]
with open(xml_path, "r", encoding="utf-8") as f:
    content = f.read()
content = re.sub(r'\s*<jsplugin\b[^>]*\bname="' + re.escape(name) + r'"[^>]*/?>', '', content)
with open(xml_path, "w", encoding="utf-8") as f:
    f.write(content)
PY
fi

echo "[OK] Uninstalled ${PLUGIN_NAME} from $ADDONS_DIR"
