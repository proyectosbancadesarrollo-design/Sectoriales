"""Configuración compartida de los scripts ETL (lee secretos desde .env)."""
import os
from pathlib import Path

from dotenv import load_dotenv

# Busca el .env en la raíz del proyecto (un nivel arriba de scripts/)
load_dotenv(Path(__file__).resolve().parent.parent / ".env")

TOKENS_INEGI = [t.strip() for t in os.getenv("INEGI_TOKENS", "").split(",") if t.strip()]

if not TOKENS_INEGI:
    raise RuntimeError(
        "No se encontraron tokens de INEGI. Define INEGI_TOKENS en el archivo .env "
        "(ver .env.example)."
    )
