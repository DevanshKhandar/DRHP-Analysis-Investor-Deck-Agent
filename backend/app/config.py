"""
Configuration module for DRHP-to-Deck Agent.
Loads environment variables and sets application parameters.
"""

import os
from pathlib import Path
from dotenv import load_dotenv

# Base project directories
APP_DIR = Path(__file__).resolve().parent
BACKEND_DIR = APP_DIR.parent
PROJECT_ROOT = BACKEND_DIR.parent

# Load .env file
dotenv_path = PROJECT_ROOT / ".env"
load_dotenv(dotenv_path=dotenv_path)

# API Configurations
GEMINI_API_KEY: str = os.getenv("GEMINI_API_KEY", "")
DEFAULT_MODEL: str = os.getenv("DEFAULT_MODEL", "gemini-3.1-flash-lite")
DEMO_MODE: bool = os.getenv("DEMO_MODE", "false").lower() in ("true", "1", "yes")

# Storage directories
UPLOAD_DIR: Path = Path(os.getenv("UPLOAD_DIR", str(BACKEND_DIR / "uploads")))
EXPORT_DIR: Path = Path(os.getenv("EXPORT_DIR", str(BACKEND_DIR / "exports")))
DATA_DIR: Path = Path(os.getenv("DATA_DIR", str(BACKEND_DIR / "data")))
TEMPLATES_DIR: Path = APP_DIR / "render" / "templates"

# Ensure directories exist
UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
EXPORT_DIR.mkdir(parents=True, exist_ok=True)
DATA_DIR.mkdir(parents=True, exist_ok=True)
TEMPLATES_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Branding & Color Palette (Hex values)
COLOR_NAVY: str = "#13233F"
COLOR_OXBLOOD: str = "#8C2F39"
COLOR_WHITE: str = "#FFFFFF"
COLOR_LIGHT_BG: str = "#F8F9FA"
COLOR_CARD_BG: str = "#F1F4F8"
COLOR_TEXT_PRIMARY: str = "#13233F"
COLOR_TEXT_MUTED: str = "#606F7B"
COLOR_BORDER: str = "#DCE2E6"
COLOR_ACCENT_GOLD: str = "#C49A45"

# DRHP Known Offset Defaults (Printed page to PDF page offset)
DEFAULT_PAGE_OFFSET: int = 4
