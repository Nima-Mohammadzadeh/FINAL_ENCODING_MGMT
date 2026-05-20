"""
config.py — Central path and settings loader
=============================================
Reads config.ini from the same directory as this file.
Works on Windows, Mac, and Linux.
If config.ini is absent or paths are unreachable, falls back to
local directories next to app.py so the app always starts.

IMPORTANT — update safety:
  config.ini is NEVER shipped in update zips.
  config.ini.example is the template. On first run, if config.ini does not
  exist, it is created from config.ini.example automatically.
  Existing config.ini files are never touched by updates.
"""

import os
import platform
import configparser
import shutil
from pathlib import Path

_HERE       = os.path.dirname(os.path.abspath(__file__))
_CONFIG_INI = os.path.join(_HERE, "config.ini")
_CONFIG_EX  = os.path.join(_HERE, "config.ini.example")
_SYSTEM     = platform.system()   # "Windows", "Darwin", "Linux"

# Auto-create config.ini from example on first run — never overwrites existing
if not os.path.isfile(_CONFIG_INI) and os.path.isfile(_CONFIG_EX):
    try:
        shutil.copy2(_CONFIG_EX, _CONFIG_INI)
        print(f"  [CFG]  Created config.ini from config.ini.example")
    except Exception as e:
        print(f"  [CFG]  Could not create config.ini: {e}")

_cfg = configparser.ConfigParser()
_cfg.read(_CONFIG_INI, encoding="utf-8")


def _get(section: str, key: str, fallback: str) -> str:
    return _cfg.get(section, key, fallback=fallback).strip()


def _local(name: str) -> str:
    """Return a path inside the app directory — used as fallback."""
    return os.path.join(_HERE, name)


def _reachable(path: str) -> bool:
    """True if the directory for this path exists and is accessible."""
    if not path:
        return False
    d = os.path.dirname(path) if not os.path.isdir(path) else path
    return bool(d) and os.path.isdir(d)


# ── Raw configured values ─────────────────────────────────────────────────────
_cfg_db       = _get("paths", "database",        "")
_cfg_registry = _get("paths", "serial_registry", "")
_cfg_zdrive   = _get("paths", "z_drive_base",    "")
_cfg_checklist= _get("paths", "checklist_pdf",   "")

# ── Resolve to actual paths — fall back to local if not reachable ─────────────
# On Mac/Linux, normalise Windows backslash paths to forward slashes
def _norm(p: str) -> str:
    if _SYSTEM != "Windows" and p:
        p = p.replace("\\", "/").replace("\\\\", "/")
        # Convert drive letter prefix e.g. Z:/... to just /Volumes/... hint
        # but leave it as-is; the reachability check will catch it.
    return p

_cfg_db        = _norm(_cfg_db)
_cfg_registry  = _norm(_cfg_registry)
_cfg_zdrive    = _norm(_cfg_zdrive)
_cfg_checklist = _norm(_cfg_checklist)

# Database
if _cfg_db and _reachable(_cfg_db):
    DB_PATH = _cfg_db
else:
    DB_PATH = _local("local.db")

# Serial registry
if _cfg_registry and _reachable(os.path.dirname(_cfg_registry) or _cfg_registry):
    SERIAL_REGISTRY_DIR = _cfg_registry
else:
    SERIAL_REGISTRY_DIR = _local("serial_registry")

# Z: drive base (customer folders)
if _cfg_zdrive and _reachable(_cfg_zdrive):
    Z_DRIVE_BASE = _cfg_zdrive
else:
    # On Mac/Linux, default to ~/Documents/JobManager/Customers for local testing
    home = str(Path.home())
    Z_DRIVE_BASE = os.path.join(home, "Documents", "JobManager", "Customers")

# Checklist PDF
CHECKLIST_PDF = _cfg_checklist if _cfg_checklist else ""

# ── Server ────────────────────────────────────────────────────────────────────
HOST = _get("server", "host", "0.0.0.0")
PORT = int(_get("server", "port", "5050"))

# ── Startup validation + directory creation ───────────────────────────────────
def validate_and_prepare():
    """
    Called once at startup. Creates required data directories.
    Never raises — startup should always proceed.
    """
    print("=" * 60)
    print(f"  Job Manager — {_SYSTEM}")
    print("=" * 60)
    print(f"  Config      : {_CONFIG_INI}")
    print(f"  Database    : {DB_PATH}")
    print(f"  Serial reg. : {SERIAL_REGISTRY_DIR}")
    print(f"  Job folders : {Z_DRIVE_BASE}")
    print(f"  Server      : http://{HOST}:{PORT}")

    if not os.path.isfile(_CONFIG_INI):
        print("  [WARN] config.ini not found — using built-in defaults.")

    for label, path in [
        ("Database dir",    os.path.dirname(DB_PATH)),
        ("Serial registry", SERIAL_REGISTRY_DIR),
        ("Job folders",     Z_DRIVE_BASE),
    ]:
        if not path:
            continue
        try:
            os.makedirs(path, exist_ok=True)
            print(f"  [OK]   {label}: {path}")
        except Exception as e:
            print(f"  [WARN] {label} not writable: {e}")

    print("=" * 60)
    print()
