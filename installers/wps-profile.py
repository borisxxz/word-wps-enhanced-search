"""Install only the named WPS payload files, with the shared XML updated last."""
import os
from pathlib import Path
import sys
import tempfile
from xml.dom import minidom


HERE = Path(__file__).resolve().parent
NAME = "EnhancedSearch"
VERSION = "1.0.0"
FOLDER = NAME + "_" + VERSION
SOURCE = HERE.parent / "dist" / "wps-js" / FOLDER
DESTINATIONS = {
    "Darwin": "Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons",
    "Linux": ".local/share/Kingsoft/wps/jsaddons",
}


def check_path(base, path):
    path.relative_to(base)
    while path != base:
        if path.is_symlink():
            raise ValueError("Refusing to follow a link: " + str(path))
        path = path.parent


def update_xml(original, install):
    if original is None:
        doc = minidom.parseString(b"<jsplugins/>")
    else:
        doc = minidom.parseString(original)
    root = doc.documentElement
    if doc.doctype or root.tagName != "jsplugins":
        raise ValueError("Unexpected publish.xml format")
    matches = [node for node in root.childNodes if node.nodeType == node.ELEMENT_NODE
               and node.tagName == "jsplugin" and node.getAttribute("name") == NAME
               and node.getAttribute("version") == VERSION and node.getAttribute("type") in ("", "wps")]
    enabled = matches[0].getAttribute("enable") if matches else ""
    for node in matches:
        root.removeChild(node)
    if install:
        entry = doc.createElement("jsplugin")
        for key, value in (("name", NAME), ("version", VERSION), ("type", "wps"),
                           ("url", "file://"), ("enable", enabled or "enable_dev")):
            entry.setAttribute(key, value)
        root.appendChild(entry)
    return bool(matches), doc.toxml(encoding="utf-8")


def replace_file(path, content):
    if content is None:
        path.unlink()
        return
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=".enhanced-search-", dir=str(path.parent))
    try:
        with os.fdopen(fd, "wb") as stream:
            stream.write(content)
        if path.exists():
            os.chmod(tmp, path.stat().st_mode & 0o777)
        os.replace(tmp, str(path))
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)


def configure(system, install):
    home = Path(os.environ["HOME"])
    if not home.is_absolute() or home.parent == home:
        raise ValueError("Invalid home directory")
    base = home / DESTINATIONS[system]
    xml = base / "publish.xml"
    target = base / FOLDER
    check_path(home, xml)
    check_path(home, target)
    original = xml.read_bytes() if xml.exists() else None
    registered, updated = update_xml(original, install)
    if not install and not registered:
        print("[OK] No matching WPS registration.")
        return

    changes = []
    parents = set()
    names = (HERE / "wps-files.txt").read_text(encoding="utf-8").splitlines()
    if len(set(names)) != len(names) or not {"taskpane.html", "ribbon.xml", "main.js"}.issubset(names):
        raise ValueError("Incomplete WPS file list")
    for name in names:
        if not name or name.startswith("/") or ".." in name.split("/") or "\\" in name:
            raise ValueError("Invalid WPS file name")
        src = SOURCE / name
        dest = target / name
        check_path(SOURCE, src)
        check_path(home, dest)
        old = dest.read_bytes() if dest.exists() else None
        if install:
            new = src.read_bytes()
            if old is not None and not registered and old != new:
                raise ValueError("Unregistered file with the same name: " + name)
        else:
            new = None
            if old is not None and (not src.is_file() or old != src.read_bytes()):
                print("[KEEP] Changed or unverified file:", name)
                continue
        if new != old:
            changes.append((dest, old, new))
        parent = dest.parent
        while parent != base:
            parents.add(parent)
            parent = parent.parent

    written = []
    try:
        for dest, old, new in changes:
            replace_file(dest, new)
            written.append((dest, old))
        current = xml.read_bytes() if xml.exists() else None
        if current != original:
            raise RuntimeError("publish.xml changed. Quit WPS and retry.")
        if updated != original:
            replace_file(xml, updated)
    except BaseException:
        for dest, old in reversed(written):
            replace_file(dest, old)
        raise
    if not install:
        for folder in sorted(parents, key=lambda p: len(p.parts), reverse=True):
            try:
                folder.rmdir()  # Leave non-empty directories alone.
            except OSError:
                pass
    print("[OK]", "Installed" if install else "Uninstalled", FOLDER, "in", base)


if __name__ == "__main__":
    try:
        action, operating_system = sys.argv[1:]
        if action not in ("install", "uninstall") or operating_system not in DESTINATIONS:
            raise ValueError("Use install-wps-js.sh or uninstall-wps-js.sh on macOS or Linux.")
        configure(operating_system, action == "install")
    except Exception as error:
        sys.exit("[ERROR] " + str(error))
