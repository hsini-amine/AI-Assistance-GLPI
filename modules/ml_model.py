"""Prédiction de la priorité d'un ticket à partir de son sujet et de son texte."""

import html
import os
import re

import joblib

MODEL_PATH = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "ticket_classifier.joblib")
model = joblib.load(MODEL_PATH)


def clean_text(text):
    """Retire les balises HTML que GLPI ajoute dans le contenu des tickets."""
    return re.sub(r"<[^>]+>", " ", html.unescape(text or "")).strip()


def predict_ticket_priority(subject, body=""):
    return model.predict([f"{clean_text(subject)} {clean_text(body)}"])[0]
