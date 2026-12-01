# Annuaire d'entreprises autour de Montpellier

Script Python qui construit automatiquement une liste d'entreprises à contacter dans un rayon de 30 km autour de Montpellier, à partir des données publiques de l'État.

**Outils :** Python (bibliothèque standard uniquement) · API REST · CSV / Excel
**Contexte :** projet personnel, pour cibler les entreprises à démarcher pour mon alternance en data analyse.

---

## Le problème

Chercher des entreprises une par une sur internet prend des heures, et on en oublie. Je voulais une liste complète, filtrée et triée, que je puisse ouvrir dans Excel.

## Ce que fait le script

1. Il interroge l'**API Recherche d'entreprises** ([recherche-entreprises.api.gouv.fr](https://recherche-entreprises.api.gouv.fr)), construite sur la base SIRENE de l'INSEE. Elle est gratuite et ne demande aucune clé.
2. Pour chaque secteur (grande distribution, banque et assurance, énergie, santé, marketing, e-commerce, industrie, logistique, secteur public, tech…), il cherche les établissements à moins de 30 km du centre de Montpellier.
3. Il garde les établissements **actifs** d'au moins **10 salariés** (3 pour les secteurs prioritaires : tech et e-commerce).
4. Il supprime les doublons, calcule la distance et attribue une priorité.
5. Il exporte le tout en CSV, lisible dans Excel, avec un lien vers la fiche de chaque entreprise (dirigeants, site web…).

**Résultat : 888 entreprises**, prêtes à être contactées.

## Lancer le script

```bash
python annuaire_entreprises_montpellier.py
```

Aucune installation nécessaire : seulement Python 3. Le centre, le rayon, les secteurs et l'effectif minimum se règlent en haut du fichier.

## Les colonnes du fichier

`priorite`, `secteur`, `entreprise`, `enseigne`, `activite_libelle`, `effectif`, `adresse`, `commune`, `distance_km`, `siren`, `siret`, `siege`, `date_creation`, `lien_annuaire`, `latitude`, `longitude`…

## Limites

La base SIRENE ne contient ni téléphone ni email. Le lien vers l'annuaire des entreprises permet de retrouver le site web et les dirigeants pour préparer la prise de contact.

## Contenu du dépôt

| Fichier | Description |
|---|---|
| `annuaire_entreprises_montpellier.py` | Le script |
| `annuaire_entreprises_montpellier.csv` | La liste obtenue (888 entreprises) |
| `annuaire_entreprises_montpellier.xlsx` | La même liste, mise en forme pour Excel |
