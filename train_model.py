"""Entraînement du modèle de priorité.

La priorité est la valeur à prédire : elle ne doit jamais figurer dans le texte d'entrée.

Utilisation : python train_model.py chemin/vers/tickets.csv
"""

import argparse

import joblib
import pandas as pd
from sklearn.dummy import DummyClassifier
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics import accuracy_score, classification_report
from sklearn.model_selection import train_test_split
from sklearn.pipeline import make_pipeline
from sklearn.svm import LinearSVC

LABELS = {"high": "P1", "medium": "P2", "low": "P3"}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("csv", help="fichier CSV avec les colonnes subject, body et priority")
    args = parser.parse_args()

    df = pd.read_csv(args.csv, encoding="utf-8").fillna("")
    X = df["subject"] + " " + df["body"]
    y = df["priority"].map(LABELS)

    X_train, X_test, y_train, y_test = train_test_split(
        X, y, test_size=0.2, random_state=42, stratify=y
    )

    baseline = DummyClassifier(strategy="most_frequent").fit(X_train, y_train)
    model = make_pipeline(
        TfidfVectorizer(ngram_range=(1, 2), min_df=3, max_features=40000, sublinear_tf=True),
        LinearSVC(C=0.5, class_weight="balanced"),
    ).fit(X_train, y_train)

    print(f"Référence (classe la plus fréquente) : {accuracy_score(y_test, baseline.predict(X_test)):.3f}")
    y_pred = model.predict(X_test)
    print(f"Modèle                               : {accuracy_score(y_test, y_pred):.3f}")
    print(classification_report(y_test, y_pred))

    joblib.dump(model, "ticket_classifier.joblib", compress=3)
    print("Modèle enregistré dans ticket_classifier.joblib")


if __name__ == "__main__":
    main()
