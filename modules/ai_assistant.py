"""Assistant de discussion : mode classique (règles) et mode IA (modèle local avec Ollama)."""

import random
from html import escape

import ollama

from config import OLLAMA_MODEL, TICKET_URL
from modules.ml_model import clean_text
from modules.summarizer import (
    get_glpi_entities,
    get_glpi_tickets_by_entity,
    get_ticket_priority,
    get_ticket_status,
)

SALUTATIONS = {"bonjour", "salut", "hello", "salam", "cc"}


def ask_ollama(prompt):
    """Interroge le modèle local et renvoie du texte sans HTML actif."""
    try:
        response = ollama.chat(model=OLLAMA_MODEL, messages=[{"role": "user", "content": prompt}])
    except Exception as e:
        print("[OLLAMA ERROR]", e)
        return "Le modèle IA n'est pas disponible. Vérifiez qu'Ollama est lancé."
    return escape(response["message"]["content"]).replace("\n", "<br>")


def find_entity(message, session_token):
    """Cherche dans le message le nom d'une entité GLPI (le plus long d'abord)."""
    message = message.lower()
    entities = sorted(get_glpi_entities(session_token), key=lambda e: len(e.get("name", "")), reverse=True)
    return next((e for e in entities if e.get("name") and e["name"].lower() in message), None)


def list_tickets(entity, session_token):
    name = escape(entity["name"])
    data = get_glpi_tickets_by_entity(entity["id"], session_token)
    if "error" in data:
        return f"❌ Erreur lors de la récupération des tickets pour <b>{name}</b>."
    if not data["tickets"]:
        return f"❌ Aucun ticket trouvé pour <b>{name}</b>."

    parts = [f"<h3>Tickets pour <b>{name}</b> :</h3>"]
    for idx, ticket in enumerate(data["tickets"], start=1):
        parts.append(f"""
        <div style="margin: 8px 0; padding: 10px; background-color: #eef5f3; border-radius: 6px;">
            <strong>{idx}. {escape(ticket.get("name") or "Sans titre")}</strong><br>
            Statut : {get_ticket_status(ticket.get("status"))} | Priorité : {get_ticket_priority(ticket.get("priority"))}<br>
            <a href="{escape(TICKET_URL)}{int(ticket["id"])}" target="_blank" rel="noopener">Voir le ticket</a>
        </div>""")
    return "".join(parts)


def simple_ai_response(user_message, session_token):
    message = user_message.lower().strip()

    if "entités" in message or "entites" in message:
        entities = get_glpi_entities(session_token)
        if not entities:
            return "❌ Aucune entité disponible ou erreur d'authentification."
        return "<h3>Entités disponibles :</h3>" + "<br>".join(f"• {escape(e['name'])}" for e in entities)

    if "ticket" in message:
        entity = find_entity(message, session_token)
        if entity is None:
            return "❗ Merci de préciser une entité (exemple : « tickets de Client A »)."
        return list_tickets(entity, session_token)

    if SALUTATIONS & set(message.replace(",", " ").replace("!", " ").split()):
        return random.choice(["Bonjour ! Comment puis-je vous aider ?", "Salut ! Prêt à travailler sur les tickets ?"])

    return generate_response(user_message, session_token)


def generate_response(message, session_token):
    entity = find_entity(message, session_token)
    if entity is None:
        return ask_ollama(message)

    data = get_glpi_tickets_by_entity(entity["id"], session_token)
    if "error" in data:
        return f"Erreur en récupérant les tickets de {escape(entity['name'])}."
    if not data["tickets"]:
        return f"Aucun ticket trouvé pour {escape(entity['name'])}."
    return ask_ollama(build_prompt_from_tickets(data["tickets"], entity["name"]))


def build_prompt_from_tickets(tickets, entity_name):
    lines = [f"Voici une liste de tickets GLPI pour l'entité « {entity_name} » :\n"]
    for idx, ticket in enumerate(tickets, start=1):
        description = clean_text(ticket.get("content")) or "Pas de description fournie."
        if len(description) > 300:
            description = description[:300] + "..."
        lines.append(f"{idx}. [Nom : {ticket.get('name', 'Sans titre')}] - Description : {description}")
    lines.append(
        "\nFais un résumé numéroté, ligne par ligne, des problèmes les plus fréquents "
        "rencontrés par les utilisateurs dans ces tickets."
    )
    return "\n".join(lines)
