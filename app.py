"""Application Flask : tickets GLPI, priorité prédite, rapport PowerPoint et assistant."""

import os

import requests
from flask import Flask, jsonify, render_template, request, send_from_directory

from config import API_URL, APP_TOKEN, GLPI_PASSWORD, GLPI_USER
from modules.ai_assistant import generate_response, simple_ai_response
from modules.ml_model import predict_ticket_priority
from modules.summarizer import (
    TIMEOUT,
    create_pptx_from_glpi,
    get_glpi_entities,
    get_glpi_tickets_by_entity,
    get_users_by_entity,
    init_glpi_session,
)

app = Flask(__name__)
REPORT_FOLDER = os.path.join(app.root_path, "rapports")
os.makedirs(REPORT_FOLDER, exist_ok=True)


def glpi_session():
    return init_glpi_session(GLPI_USER, GLPI_PASSWORD)


@app.route("/", methods=["GET", "POST"])
def index():
    """Page d'accueil et génération du PowerPoint d'une entité."""
    session_token = glpi_session()
    entities = get_glpi_entities(session_token) if session_token else []
    error = "" if session_token else "Connexion à GLPI impossible. Vérifiez le fichier .env."

    if request.method == "POST" and session_token:
        entity = next((e for e in entities if str(e.get("id")) == request.form.get("entity_id")), None)
        if entity is None:
            error = "Veuillez sélectionner une entité."
        else:
            data = get_glpi_tickets_by_entity(entity["id"], session_token)
            if "error" in data:
                error = data["error"]
            else:
                filename = f"rapport_{int(entity['id'])}.pptx"
                try:
                    create_pptx_from_glpi(
                        data,
                        os.path.join(REPORT_FOLDER, filename),
                        entity_name=entity["name"],
                        users_list=get_users_by_entity(entity["id"], session_token),
                    )
                    return send_from_directory(REPORT_FOLDER, filename, as_attachment=True)
                except Exception as e:
                    error = f"Erreur lors de la génération du PowerPoint : {e}"

    return render_template("index.html", error=error, entities=entities)


@app.route("/chat", methods=["POST"])
def chat():
    """Assistant : mode classique ou mode IA (Mistral)."""
    message = (request.form.get("message") or "").strip()
    if not message:
        return jsonify({"response": "Aucun message reçu."}), 400

    session_token = glpi_session()
    if request.form.get("mode") == "mistral":
        return jsonify({"response": generate_response(message, session_token)})
    return jsonify({"response": simple_ai_response(message, session_token)})


@app.route("/check_sla", methods=["POST"])
def check_sla():
    """Liste les tickets auxquels un SLA est associé."""
    session_token = glpi_session()
    alerts = []
    for entity in get_glpi_entities(session_token):
        for ticket in get_glpi_tickets_by_entity(entity["id"], session_token).get("tickets", []):
            if ticket.get("slas_id_ttr") or ticket.get("slas_id_tto"):
                alerts.append({"ticket_id": ticket["id"], "name": ticket.get("name") or "Sans titre", "entity": entity["name"]})
    return jsonify({"alerts": alerts})


@app.route("/predict", methods=["POST"])
def predict():
    subject = request.form.get("subject") or ""
    body = request.form.get("body") or ""
    if not (subject or body).strip():
        return jsonify({"error": "Sujet ou texte requis."}), 400
    return jsonify({"priority": predict_ticket_priority(subject, body)})


@app.route("/api/tickets/<int:entity_id>")
def api_tickets(entity_id):
    data = get_glpi_tickets_by_entity(entity_id, glpi_session())
    return jsonify([{"id": t.get("id"), "subject": t.get("name") or "Sans titre"} for t in data.get("tickets", [])])


@app.route("/api/predict_priority/<int:ticket_id>")
def api_predict_priority(ticket_id):
    headers = {"App-Token": APP_TOKEN, "Session-Token": glpi_session()}
    try:
        response = requests.get(f"{API_URL}/Ticket/{ticket_id}", headers=headers, timeout=TIMEOUT)
    except requests.RequestException:
        return jsonify({"error": "GLPI ne répond pas"}), 502
    if response.status_code != 200:
        return jsonify({"error": "Ticket non trouvé"}), 404
    ticket = response.json()
    return jsonify({"priority": predict_ticket_priority(ticket.get("name"), ticket.get("content"))})


if __name__ == "__main__":
    app.run(debug=os.getenv("FLASK_DEBUG") == "1")
