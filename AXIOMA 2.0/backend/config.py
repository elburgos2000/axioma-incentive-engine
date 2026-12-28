import os
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
BACKEND_DIR = BASE_DIR / "backend"
FRONTEND_DIR = BASE_DIR / "frontend"
DATA_DIR = BASE_DIR / "data"

# Archivos de datos locales
CATALOGO_KPIS_FILE = DATA_DIR / "catalogo_maestro_kpis.json"
CONFIG_REGLAS_FILE = DATA_DIR / "config_reglas.json"
AGENTES_ROSTER_FILE = DATA_DIR / "agentes_cargados.json"
LOBS_SUBLOBS_FILE = DATA_DIR / "catalogo_lobs_sublobs.json"
DATABASE_MODELOS_FILE = DATA_DIR / "database_modelos.json"
CUSTOM_MODELS_FILE = DATA_DIR / "custom_models.json"
NOVEDADES_FILE = DATA_DIR / "novedades.json"

HISTORIAL_DIR = DATA_DIR / "historial"
HISTORIAL_DB_FILE = DATA_DIR / "axioma_historial.db"
UPLOADS_DIR = DATA_DIR / "uploads"
EXPORTS_DIR = DATA_DIR / "exports"

HISTORIAL_DIR.mkdir(parents=True, exist_ok=True)
UPLOADS_DIR.mkdir(parents=True, exist_ok=True)
EXPORTS_DIR.mkdir(parents=True, exist_ok=True)

# Endpoint remoto/local de nómina
DEFAULT_AGENTES_ENDPOINT = "http://127.0.0.1:8000/"
