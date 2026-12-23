# AI-Assistance

Application web Flask qui aide un Service Delivery Manager (SDM) à suivre les tickets de **GLPI** : rapport PowerPoint automatique, assistant relié aux tickets et prédiction de la priorité.

Projet de stage de [Mohammed Amine Hsini](https://github.com/hsini-amine). Cette version publique ne contient aucune donnée d'entreprise : le modèle de présentation est neutre et les tickets de démonstration sont inventés.

## Fonctionnalités

- **Rapport PowerPoint** : pour une entité, l'application crée un fichier `.pptx` avec les statuts et priorités, le détail des tickets, les comptes, le suivi mensuel et le respect des délais (SLA).
- **Assistant GLPI**, avec deux modes :
  - *Classique* : liste les entités et les tickets (exemple : « tickets de Client A ») ;
  - *IA* : résume les problèmes les plus fréquents avec Mistral, exécuté en local par Ollama.
- **Prédiction de la priorité** (P1, P2 ou P3) à partir du sujet et du texte d'un ticket.
- **Vérification SLA** : liste les tickets auxquels un SLA est associé.

Délais de prise en charge utilisés : 30 minutes pour P1, 1 heure pour P2 et P3.

## Essayer sans GLPI

Python 3.11 ou plus récent est nécessaire.

```bash
git clone https://github.com/hsini-amine/AI-Assistance-GLPI.git
cd AI-Assistance-GLPI
pip install -r requirements.txt
```

1. Copier `env.exemple` sous le nom `.env`.
2. Dans `.env`, mettre `GLPI_API_URL=http://127.0.0.1:8081/apirest.php`.
3. Lancer le faux serveur GLPI dans un premier terminal : `python demo_glpi.py`
4. Lancer l'application dans un second terminal : `python app.py`
5. Ouvrir <http://127.0.0.1:5000>.

## Utiliser avec GLPI

Activer l'API REST dans GLPI, puis remplir `.env` avec l'adresse, le jeton d'application et les identifiants. Le fichier `.env` ne doit jamais être publié.

Pour le mode IA, installer [Ollama](https://ollama.com), puis lancer `ollama pull mistral`.

## Modèle de priorité

Le texte est vectorisé avec TF-IDF, puis classé par un LinearSVC. Le modèle est entraîné sur 20 000 tickets en anglais et en allemand, dont 20 % gardés pour le test.

| Méthode | Exactitude (test) |
|---|---|
| Toujours la classe la plus fréquente | 40,7 % |
| Modèle | 55,2 % |

La priorité est donc une **indication**, pas une décision automatique. Le modèle n'a pas appris le français : ses réponses sur des tickets en français ne sont pas fiables.

Une première version affichait 99,9 %, car la priorité à prédire figurait par erreur dans le texte d'entrée. Cette fuite de données est corrigée.

Pour réentraîner le modèle avec un fichier CSV contenant `subject`, `body` et `priority`, par exemple tiré de [customer-support-tickets](https://huggingface.co/datasets/Tobi-Bueck/customer-support-tickets) :

```bash
python train_model.py tickets.csv
```

## Structure

| Fichier | Rôle |
|---|---|
| `app.py` | Application Flask et routes |
| `config.py`, `env.exemple` | Configuration |
| `modules/summarizer.py` | API GLPI, calculs SLA et PowerPoint |
| `modules/ai_assistant.py` | Assistant |
| `modules/ml_model.py`, `train_model.py` | Prédiction et entraînement |
| `demo_glpi.py` | Faux serveur GLPI pour la démonstration |

## Suite

- Ajouter des tickets en français au jeu de données
- Ajouter des tests automatiques
