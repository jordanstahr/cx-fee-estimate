"""Shared config loader for the cx-fee-estimate skill."""
from pathlib import Path
import yaml

SKILL_DIR = Path(__file__).resolve().parent.parent
CONFIG_DIR = SKILL_DIR / "config"
TEMPLATE_DIR = SKILL_DIR / "templates"

def load(name: str) -> dict:
    with open(CONFIG_DIR / f"{name}.yaml", encoding="utf-8") as f:
        return yaml.safe_load(f)

def equipment_rows() -> list:
    """Return the equipment_map rows as a list of dicts."""
    data = load("equipment_map")
    return data["rows"]

def equipment_by_key() -> dict:
    return {r["key"]: r for r in equipment_rows() if r.get("key")}
