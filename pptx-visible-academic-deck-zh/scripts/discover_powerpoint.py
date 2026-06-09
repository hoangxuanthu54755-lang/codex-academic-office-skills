#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Discover a local Microsoft PowerPoint installation for visible COM automation.

This script is intentionally non-destructive. By default it searches registry
and common Office paths. With --check-com it briefly creates a COM object and
quits it to verify automation availability.
"""

from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys
from pathlib import Path

try:
    import winreg
except ImportError:  # pragma: no cover - non-Windows fallback
    winreg = None


APP_NAME = "Microsoft PowerPoint"
EXE_NAME = "POWERPNT.EXE"
COM_PROGIDS = ["PowerPoint.Application"]


def existing(path: str | os.PathLike[str] | None) -> str | None:
    if not path:
        return None
    p = Path(path).expanduser()
    return str(p) if p.is_file() else None


def registry_value(root, subkey: str, value: str = "") -> str | None:
    if winreg is None:
        return None
    try:
        with winreg.OpenKey(root, subkey) as key:
            data, _ = winreg.QueryValueEx(key, value)
            return str(data)
    except OSError:
        return None


def app_paths() -> list[str]:
    if winreg is None:
        return []
    roots = [winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE]
    subkeys = [
        rf"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\{EXE_NAME}",
        rf"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\{EXE_NAME}",
    ]
    paths: list[str] = []
    for root in roots:
        for subkey in subkeys:
            val = registry_value(root, subkey, "")
            if val:
                paths.append(val)
    return paths


def click_to_run_paths() -> list[str]:
    if winreg is None:
        return []
    roots = [winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER]
    subkeys = [
        r"SOFTWARE\Microsoft\Office\ClickToRun\Configuration",
        r"SOFTWARE\WOW6432Node\Microsoft\Office\ClickToRun\Configuration",
    ]
    installs: list[str] = []
    for root in roots:
        for subkey in subkeys:
            for value in ["InstallPath", "ClientFolder"]:
                val = registry_value(root, subkey, value)
                if val:
                    installs.append(val)
    candidates: list[str] = []
    for base in installs:
        root = Path(base)
        candidates.extend(
            [
                str(root / "Office16" / EXE_NAME),
                str(root / "root" / "Office16" / EXE_NAME),
            ]
        )
    return candidates


def common_paths() -> list[str]:
    env_roots = [
        os.environ.get("ProgramFiles"),
        os.environ.get("ProgramFiles(x86)"),
        os.environ.get("ProgramW6432"),
    ]
    candidates: list[str] = []
    for base in filter(None, env_roots):
        root = Path(base)
        for office_dir in ["root/Office16", "Office16", "Office15", "Office14"]:
            candidates.append(str(root / "Microsoft Office" / office_dir / EXE_NAME))
    return candidates


def where_paths() -> list[str]:
    if os.name != "nt":
        return []
    try:
        proc = subprocess.run(
            ["where.exe", EXE_NAME],
            check=False,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="ignore",
        )
    except OSError:
        return []
    return [line.strip() for line in proc.stdout.splitlines() if line.strip()]


def uninstall_records() -> list[dict]:
    if winreg is None:
        return []
    roots = [winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE]
    subkeys = [
        r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall",
        r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall",
    ]
    rows: list[dict] = []
    for root in roots:
        for subkey in subkeys:
            try:
                with winreg.OpenKey(root, subkey) as parent:
                    count = winreg.QueryInfoKey(parent)[0]
                    for idx in range(count):
                        child_name = winreg.EnumKey(parent, idx)
                        with winreg.OpenKey(parent, child_name) as child:
                            try:
                                display, _ = winreg.QueryValueEx(child, "DisplayName")
                            except OSError:
                                continue
                            name = str(display).lower()
                            if "powerpoint" not in name and "office" not in name and "microsoft 365" not in name:
                                continue
                            row = {"display_name": str(display)}
                            for value in ["DisplayVersion", "InstallLocation", "Publisher"]:
                                try:
                                    row[value] = str(winreg.QueryValueEx(child, value)[0])
                                except OSError:
                                    pass
                            rows.append(row)
            except OSError:
                continue
    return rows


def check_com() -> dict:
    result: dict[str, object] = {"checked": True, "available": False, "progids": []}
    try:
        import win32com.client as win32
    except Exception as exc:  # noqa: BLE001
        result["error"] = f"pywin32 unavailable: {exc}"
        return result
    for progid in COM_PROGIDS:
        app = None
        try:
            app = win32.DispatchEx(progid)
            info = {"progid": progid, "ok": True}
            for attr in ["Name", "Version", "Path"]:
                try:
                    info[attr.lower()] = str(getattr(app, attr))
                except Exception:  # noqa: BLE001
                    pass
            result["progids"].append(info)
            result["available"] = True
        except Exception as exc:  # noqa: BLE001
            result["progids"].append({"progid": progid, "ok": False, "error": str(exc)})
        finally:
            try:
                if app is not None:
                    app.Quit()
            except Exception:  # noqa: BLE001
                pass
    return result


def main() -> int:
    parser = argparse.ArgumentParser(description=f"Discover {APP_NAME} for local automation.")
    parser.add_argument("--check-com", action="store_true", help="Briefly instantiate COM to verify automation.")
    parser.add_argument("--out", type=Path, help="Optional UTF-8 JSON output path.")
    args = parser.parse_args()

    raw_candidates = app_paths() + click_to_run_paths() + common_paths() + where_paths()
    seen: set[str] = set()
    candidates: list[str] = []
    for item in raw_candidates:
        path = existing(item)
        if path and path.lower() not in seen:
            seen.add(path.lower())
            candidates.append(path)

    payload = {
        "app": APP_NAME,
        "platform": sys.platform,
        "exe_name": EXE_NAME,
        "found_executables": candidates,
        "preferred_executable": candidates[0] if candidates else None,
        "uninstall_records": uninstall_records(),
        "com": check_com() if args.check_com else {"checked": False, "progids": COM_PROGIDS},
        "visible_automation_rule": "Use PowerPoint.Application with Visible=True and GotoSlide for every generated slide.",
    }
    text = json.dumps(payload, ensure_ascii=False, indent=2)
    if args.out:
        args.out.parent.mkdir(parents=True, exist_ok=True)
        args.out.write_text(text, encoding="utf-8")
    print(text)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
