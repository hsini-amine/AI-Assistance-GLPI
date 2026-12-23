"""Configuration de l'application, lue dans les variables d'environnement ou le fichier .env."""

import os

from dotenv import load_dotenv

load_dotenv()

API_URL = os.getenv("GLPI_API_URL", "http://localhost/glpi/apirest.php").rstrip("/")
TICKET_URL = os.getenv("GLPI_TICKET_URL", "http://localhost/glpi/front/ticket.form.php?id=")
APP_TOKEN = os.getenv("GLPI_APP_TOKEN", "")
GLPI_USER = os.getenv("GLPI_USER", "")
GLPI_PASSWORD = os.getenv("GLPI_PASSWORD", "")
OLLAMA_MODEL = os.getenv("OLLAMA_MODEL", "mistral")
