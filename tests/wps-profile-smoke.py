#!/usr/bin/env python3
"""Exercise the actual shell installers with disposable homes. Does not start WPS."""
import argparse
import hashlib
import os
import platform
from pathlib import Path
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET

TEST_ROOT = Path(__file__).resolve().parents[1]
ROOT = TEST_ROOT
NAME, VERSION = "EnhancedSearch", "1.0.0"
FOLDER = NAME + "_" + VERSION
PROFILES = {
    "Darwin": "Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons",
    "Linux": ".local/share/Kingsoft/wps/jsaddons",
}


def check(ok, message):
    if not ok:
        raise RuntimeError(message)


def verify_manifest(release):
    manifest = ROOT / ("SHA256SUMS.txt" if release else "ACCEPTANCE.sha256")
    if not manifest.is_file():
        check(not release and (ROOT / "build.ps1").is_file(), "Missing " + manifest.name)
        return
    seen = set()
    for line in manifest.read_text(encoding="utf-8").splitlines():
        expected, name = line.split("  ", 1)
        path = (ROOT / name).resolve()
        check(name not in seen and ROOT in path.parents, "Invalid manifest path: " + name)
        check(hashlib.sha256(path.read_bytes()).hexdigest() == expected, "Checksum mismatch: " + name)
        seen.add(name)
    if release:
        check(seen == {p.relative_to(ROOT).as_posix() for p in ROOT.rglob("*") if p.is_file() and p != manifest},
              "Unexpected files in WPS package")
        # Compare the executable scripts with this kit before invoking either of them.
        for name in ("install-wps-js.sh", "uninstall-wps-js.sh", "wps-profile.py", "wps-files.txt"):
            relative = "installers/" + name
            check(relative in seen and (ROOT / relative).read_bytes() == (TEST_ROOT / relative).read_bytes(),
                  "WPS installer differs from the test build: " + relative)
        check(fingerprint(PACKAGE) == fingerprint(TEST_ROOT / "dist" / "wps-js" / FOLDER),
              "WPS payload differs from the test build")
        print("PASS Bash installers, Python helper and payload match this build")
    else:
        check("tests/wps-profile-smoke.py" in seen, "Incomplete manifest")
    print("PASS", len(seen), "package checksums")


def fingerprint(folder):
    return {p.relative_to(folder): hashlib.sha256(p.read_bytes()).digest()
            for p in folder.rglob("*") if p.is_file()}


def run_trial(system):
    with tempfile.TemporaryDirectory(prefix="es-profile-") as tmp:
        sandbox = Path(tmp).resolve()
        home = sandbox / "合成 用户"
        home.mkdir()
        tools = sandbox / "bin"
        tools.mkdir()
        # Only the uname used by the two installers is simulated, never the WPS application.
        simulated = system != platform.system()
        if simulated:
            uname = tools / "uname"
            uname.write_text("#!/bin/sh\necho " + system + "\n", encoding="ascii")
            uname.chmod(0o700)
        env = {
            "PATH": os.pathsep.join([str(tools), str(Path(sys.executable).parent), "/usr/bin", "/bin"]),
            "HOME": str(home), "TMPDIR": str(sandbox), "PYTHONUTF8": "1",
            "LC_ALL": "C", "PYTHONDONTWRITEBYTECODE": "1",
        }
        profile = home / PROFILES[system]
        target = profile / FOLDER
        xml = profile / "publish.xml"

        def run(action, success=True):
            script = ROOT / "installers" / (action + "-wps-js.sh")
            result = subprocess.run(["/bin/bash", str(script)], cwd=str(sandbox), env=env,
                                    stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=60)
            check((result.returncode == 0) == success,
                  action + " returned " + str(result.returncode) + "\n" + result.stdout.decode("utf-8", "replace"))
            for key, directory in PROFILES.items():
                if key != system:
                    check(not (home / directory).exists(), "Wrong platform directory was touched")

        def entries():
            return ET.parse(str(xml)).getroot().findall("jsplugin")

        def verify_installed():
            ours = [p for p in entries() if p.get("name") == NAME]
            check(len(ours) == 1 and ours[0].get("version") == VERSION and
                  ours[0].get("type") == "wps" and ours[0].get("enable") == "enable_dev",
                  "Wrong registration or duplicate entry")
            check(target.is_dir() and fingerprint(target) == fingerprint(PACKAGE), "Installed files differ")

        run("install")
        verify_installed()
        bad = b"<jsplugins><jsplugin name='Broken'></jsplugins>"
        before = xml.read_bytes()
        payload = fingerprint(target)
        for invalid in (bad, b"<other/>", b"", b"<!DOCTYPE jsplugins><jsplugins/>"):
            xml.write_bytes(invalid)
            for action in ("install", "uninstall"):
                run(action, False)
                check(xml.read_bytes() == invalid and fingerprint(target) == payload, "Invalid XML was overwritten")
        xml.write_bytes(before)
        print("PASS", system, "corrupt, empty, unexpected root and DTD XML left untouched")
        other = profile / "Other_1.0"
        other.mkdir()
        marker = other / "unchanged"
        marker.write_bytes(b"keep")
        tree = ET.parse(str(xml))
        ET.SubElement(tree.getroot(), "jsplugin", name="Other", version="1.0", type="wps", enable="disable")
        tree.write(str(xml), encoding="utf-8", xml_declaration=True)
        (target / "main.js").write_bytes(b"obsolete")
        run("install")
        run("install")
        verify_installed()
        run("uninstall")
        run("uninstall")
        check(not target.exists(), "Plugin files remain")
        records = entries()
        check(len(records) == 1 and records[0].get("name") == "Other" and
              records[0].get("enable") == "disable" and marker.read_bytes() == b"keep",
              "Other plugin changed")
        print("PASS", system, "(simulated path)" if simulated else "(native path)",
              "install, repair, repeat, uninstall and unrelated plugin")

        # Neither an unregistered directory nor a symlink is evidence of file ownership.
        target.mkdir()
        (target / "app.txt").write_bytes(b"keep")
        (target / "main.js").write_bytes(b"foreign")
        original = xml.read_bytes()
        run("install", False)
        run("uninstall")
        check((target / "main.js").read_bytes() == b"foreign" and xml.read_bytes() == original, "Foreign file changed")
        (target / "main.js").unlink()
        (target / "core").symlink_to(other, target_is_directory=True)
        run("install", False)
        check(xml.read_bytes() == original and list(other.iterdir()) == [marker], "Linked folder changed")
        (target / "core").unlink()
        xml.write_text("""<?xml version='1.0' encoding='utf-8'?>
<jsplugins><!--keep--><jsplugin version='1.0.0' type='wps' name='EnhancedSearch' enable='disable'></jsplugin>
<jsplugin name="EnhancedSearch" version="1.0.0" type="wps"/>
<jsplugin name='EnhancedSearch' version='1.0.0' type='et'/><custom data='keep'/></jsplugins>""", encoding="utf-8")
        run("install")
        selected = [e for e in entries() if e.get("type") == "wps"]
        check(len(selected) == 1 and selected[0].get("enable") == "disable", "Duplicate or re-enabled registration")
        (target / "main.js").write_bytes(b"local edit")
        run("uninstall")
        check((target / "main.js").read_bytes() == b"local edit" and (target / "app.txt").read_bytes() == b"keep",
              "Mixed folder contents lost")
        check(len(entries()) == 1 and entries()[0].get("type") == "et" and b"<!--keep-->" in xml.read_bytes()
              and ET.parse(str(xml)).getroot().find("custom").get("data") == "keep", "Unrelated XML changed")
        check(not list(profile.rglob(".enhanced-search-*")), "Temporary files remain")
        print("PASS", system, "collision, symlink, duplicate, disabled state, shared XML and edited payload")


if __name__ == "__main__":
    check(os.name == "posix", "Use macOS, Linux or WSL with Bash and Python 3")
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--package-root", type=Path, help="Root of a freshly extracted WPS JS distribution")
    args = parser.parse_args()
    if args.package_root:
        ROOT = args.package_root.resolve()
    PACKAGE = ROOT / "dist" / "wps-js" / FOLDER
    verify_manifest(bool(args.package_root))
    for entry in ("index.html", "taskpane.html", "main.js", "ribbon.xml", "wps-search-adapter.js"):
        check((PACKAGE / entry).is_file(), "Missing WPS package file: " + entry)
    print("Actual system:", platform.system(), "| WPS not started")
    for profile_name in PROFILES:
        run_trial(profile_name)
    print("PASS disposable home directories removed")
