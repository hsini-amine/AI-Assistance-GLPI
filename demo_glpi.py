"""Faux serveur GLPI, avec des données inventées, pour essayer l'application sans GLPI.

Lancer `python demo_glpi.py`, puis `python app.py` avec GLPI_API_URL=http://127.0.0.1:8081/apirest.php
"""

from flask import Flask, abort, jsonify

app = Flask(__name__)

ENTITIES = [{"id": 1, "name": "Client A"}, {"id": 2, "name": "Client B"}]
USERS = [
    {"id": 1, "name": "utilisateur_a1", "entities_id": 1},
    {"id": 2, "name": "utilisateur_a2", "entities_id": 1},
    {"id": 3, "name": "utilisateur_b1", "entities_id": 2},
]


def ticket(id_, entity, name, content, status, priority, created, taken, modified, sla=0):
    return {
        "id": id_, "entities_id": entity, "name": name, "content": f"<p>{content}</p>",
        "status": status, "priority": priority, "date": created, "date_creation": created,
        "takeintoaccountdate": taken, "date_mod": modified, "slas_id_ttr": sla, "slas_id_tto": 0,
    }


TICKETS = [
    ticket(1, 1, "Messagerie indisponible", "Aucun utilisateur ne peut envoyer de courriel depuis ce matin.",
           6, 5, "2026-01-12 08:10:00", "2026-01-12 08:25:00", "2026-01-12 11:40:00", 1),
    ticket(2, 1, "Imprimante hors ligne", "L'imprimante du premier étage ne répond plus.",
           5, 2, "2026-01-20 14:00:00", "2026-01-20 15:30:00", "2026-01-21 09:15:00"),
    ticket(3, 1, "Lenteur du VPN", "La connexion VPN est très lente l'après-midi.",
           2, 3, "2026-02-03 09:30:00", "2026-02-03 10:05:00", "2026-02-04 16:20:00", 1),
    ticket(4, 1, "Création d'un compte", "Merci de créer un compte pour un nouvel arrivant.",
           1, 1, "2026-02-10 10:00:00", None, "2026-02-10 10:00:00"),
    ticket(5, 2, "Serveur de fichiers plein", "Le disque est saturé, les sauvegardes échouent.",
           2, 4, "2026-02-05 07:50:00", "2026-02-05 08:40:00", "2026-02-05 12:00:00", 1),
    ticket(6, 2, "Mise à jour d'un logiciel", "Demande de mise à jour de la suite bureautique.",
           4, 2, "2026-02-11 11:20:00", "2026-02-11 11:50:00", "2026-02-12 08:30:00"),
]


@app.post("/apirest.php/initSession")
def init_session():
    return jsonify({"session_token": "demo"})


@app.get("/apirest.php/Entity")
def entities():
    return jsonify(ENTITIES)


@app.get("/apirest.php/User")
def users():
    return jsonify(USERS)


@app.get("/apirest.php/Ticket")
def tickets():
    return jsonify(TICKETS)


@app.get("/apirest.php/Ticket/<int:ticket_id>")
def ticket_detail(ticket_id):
    found = next((t for t in TICKETS if t["id"] == ticket_id), None)
    return jsonify(found) if found else abort(404)


if __name__ == "__main__":
    app.run(port=8081)
