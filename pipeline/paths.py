"""Config-driven folder resolution.

Every folder the pipeline reads or writes resolves from config/recon_config.json:

    "base_dir": "sample_data/workspace",      # absolute, or relative to this repo
    "folders":  {"phone_files": "Phone File", ...}

so the same code runs against the bundled synthetic workspace or a real one by
editing one file. Stdlib only and safe to import from anywhere.
"""
import json
import re
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]          # repo root (this file is pipeline/paths.py)
CONFIG_PATH = REPO / "config" / "recon_config.json"

DEFAULT_FOLDERS = {
    "phone_files": "Phone File",
    "accessory_orders": "Accessory Orders",
    "acc_forecasting": "Accessory Orders/Acc Forecasting",
    "portal_exports": "Portal Export Folder",
    "portal_filed_exports": "Portal Export Folder/Filed Exports",
}


def _config() -> dict:
    raw = CONFIG_PATH.read_text(encoding="utf-8")
    raw = re.sub(r'"_comment"\s*:\s*"[^"]*"\s*,?\s*', "", raw)
    raw = re.sub(r",\s*}", "}", raw)
    return json.loads(raw)


def base_dir() -> Path:
    """The workspace root. A relative base_dir is taken relative to this repo."""
    p = Path(_config().get("base_dir", "sample_data/workspace"))
    return p if p.is_absolute() else (REPO / p).resolve()


def folder(name: str) -> Path:
    """A named workspace folder, e.g. folder("phone_files")."""
    rel = {**DEFAULT_FOLDERS, **_config().get("folders", {})}[name]
    return base_dir() / rel
