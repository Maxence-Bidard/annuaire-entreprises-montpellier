#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Annuaire d'entreprises autour de Montpellier (rayon 30 km)
==========================================================

Objectif : construire un annuaire d'entreprises a contacter pour une
alternance en data analyse, dans plusieurs secteurs (grande distribution,
banque/assurance, energie, sante, marketing, e-commerce, industrie,
logistique, secteur public, tech/SaaS...).

Source des donnees : API publique "Recherche d'entreprises" de l'Etat
    https://recherche-entreprises.api.gouv.fr
Cette API est construite au-dessus de la base SIRENE de l'INSEE
(le repertoire officiel des entreprises francaises). Elle est GRATUITE
et ne demande AUCUNE cle d'API : le script fonctionne directement.

Ce que le script fait :
  1. Cherche, pour chaque secteur, les etablissements situes dans un rayon
     de 30 km autour du centre de Montpellier (endpoint /near_point).
  2. Garde uniquement les etablissements ACTIFS et (par defaut) ceux qui ont
     au moins 10 salaries -> des entreprises "contactables".
  3. Deduplique et exporte le tout dans un fichier CSV lisible dans Excel.

/!\\ Limite importante : la base SIRENE ne contient PAS les numeros de
telephone ni les e-mails. Le script ajoute pour chaque entreprise un lien
"lien_annuaire" vers annuaire-entreprises.data.gouv.fr : en cliquant tu
retrouves les dirigeants, le site web, etc. pour preparer ta prise de contact.

Utilisation :
    python annuaire_entreprises_montpellier.py

Aucune installation necessaire : uniquement la bibliotheque standard de Python 3.
"""

import csv
import http.client
import json
import math
import time
from collections import Counter
import urllib.parse
import urllib.request
from urllib.error import HTTPError, URLError

# ===========================================================================
#  PARAMETRES A REGLER (modifie ces valeurs si besoin)
# ===========================================================================

# Centre de la recherche : Montpellier (latitude, longitude)
CENTRE_LAT = 43.6109
CENTRE_LON = 3.8772

# Rayon de recherche en km (maximum autorise par l'API = 50)
RAYON_KM = 30

# Nombre minimum de salaries pour garder une entreprise.
#   0   -> on garde tout (y compris auto-entrepreneurs, tres nombreux)
#   10  -> uniquement les entreprises de 10 salaries et plus (recommande)
#   20 / 50 -> pour se concentrer sur les plus grosses structures
EFFECTIF_MINIMUM = 10

# Seuil abaisse pour les secteurs prioritaires (Tech/SaaS, e-commerce) :
# les startups tres data-driven sont souvent petites, on veut les capter aussi.
EFFECTIF_MINIMUM_PRIORITAIRE = 3

# Secteurs a mettre en avant (demande de l'utilisateur).
SECTEURS_PRIORITAIRES = {"Tech / SaaS", "E-commerce / vente a distance"}

# Nombre maximum de pages lues par secteur (25 resultats par page).
# 40 pages = 1000 entreprises max par secteur : largement suffisant car
# l'API renvoie d'abord les plus grosses entreprises.
MAX_PAGES_PAR_SECTEUR = 40

# Fichiers de sortie
FICHIER_SORTIE = "annuaire_entreprises_montpellier.csv"
FICHIER_XLSX = "annuaire_entreprises_montpellier.xlsx"

# Noms d'onglets Excel (les noms de secteur contiennent des "/" interdits par Excel
# et sont limites a 31 caracteres : on donne un nom court a chaque onglet).
ONGLETS = {
    "Tech / SaaS": "Tech SaaS",
    "E-commerce / vente a distance": "E-commerce",
    "Marketing / communication": "Marketing",
    "Banque / assurance": "Banque assurance",
    "Energie / utilities": "Energie utilities",
    "Sante": "Sante",
    "Grande distribution / retail": "Grande distribution",
    "Logistique / transport": "Logistique",
    "Secteur public / collectivites": "Secteur public",
    "Industrie": "Industrie",
}

# Petite pause entre deux appels pour rester poli avec l'API (secondes)
PAUSE = 0.15

# ===========================================================================
#  DEFINITION DES SECTEURS
#  Chaque secteur est defini soit par une liste de codes NAF/APE precis,
#  soit par une "section" NAF entiere (une lettre).
#  L'ordre compte : si une entreprise correspond a plusieurs secteurs,
#  elle est classee dans le premier de la liste.
# ===========================================================================

SECTEURS = [
    {
        "nom": "Sante",
        # Hopitaux, cliniques, medecine, laboratoires + industrie pharmaceutique
        "codes": [
            "86.10Z", "86.21Z", "86.22A", "86.22B", "86.22C", "86.23Z",
            "86.90A", "86.90B", "86.90C", "86.90D", "86.90E", "86.90F",
            "87.10A", "87.10B", "87.10C",
            "21.10Z", "21.20Z",
        ],
    },
    {
        "nom": "Tech / SaaS",
        # Programmation, conseil informatique, hebergement, edition de logiciels, telecom
        "codes": [
            "62.01Z", "62.02A", "62.02B", "62.03Z", "62.09Z",
            "63.11Z", "63.12Z",
            "58.21Z", "58.29A", "58.29B", "58.29C",
            "61.10Z", "61.20Z", "61.30Z", "61.90Z",
        ],
    },
    {
        "nom": "Marketing / communication",
        # Agences de pub, regie, etudes de marche, relations publiques, centres d'appels
        "codes": ["73.11Z", "73.12Z", "73.20Z", "70.21Z", "82.20Z"],
    },
    {
        "nom": "Banque / assurance",
        # Section K = activites financieres et d'assurance
        "section": "K",
    },
    {
        "nom": "Energie / utilities",
        # Section D = electricite/gaz ; Section E = eau/dechets (type Veolia, EDF)
        "sections": ["D", "E"],
    },
    {
        "nom": "E-commerce / vente a distance",
        "codes": ["47.91A", "47.91B", "47.99A", "47.99B"],
    },
    {
        "nom": "Grande distribution / retail",
        # Commerce de detail (division 47), hors vente a distance deja traitee
        "codes": [
            "47.11B", "47.11C", "47.11D", "47.11E", "47.11F",
            "47.19A", "47.19B",
            "47.21Z", "47.22Z", "47.23Z", "47.24Z", "47.25Z", "47.26Z", "47.29Z",
            "47.30Z", "47.41Z", "47.43Z",
            "47.51Z", "47.52A", "47.52B", "47.53Z", "47.54Z", "47.59A", "47.59B",
            "47.61Z", "47.62Z", "47.63Z", "47.64Z", "47.65Z",
            "47.71Z", "47.72A", "47.72B", "47.73Z", "47.74Z", "47.75Z", "47.76Z",
            "47.77Z", "47.78A", "47.78B", "47.78C", "47.79Z",
        ],
    },
    {
        "nom": "Logistique / transport",
        # Section H = transports et entreposage
        "section": "H",
    },
    {
        "nom": "Secteur public / collectivites",
        # Section O = administration publique
        "section": "O",
    },
    {
        "nom": "Industrie",
        # Section C = industrie manufacturiere
        "section": "C",
    },
]

# ===========================================================================
#  LIBELLES LISIBLES DES CODES NAF (pour rendre le CSV comprehensible)
# ===========================================================================

# Libelles precis pour certains codes (secteurs definis par liste de codes)
LIBELLES_CODES = {
    "86.10Z": "Activites hospitalieres", "86.21Z": "Medecine generale",
    "86.22A": "Radiodiagnostic et radiotherapie", "86.22B": "Medecine specialisee (autre)",
    "86.22C": "Autres specialites medicales", "86.23Z": "Pratique dentaire",
    "86.90A": "Ambulances", "86.90B": "Laboratoires d'analyses medicales",
    "86.90C": "Centres de collecte / banques d'organes", "86.90D": "Activites des infirmiers/sages-femmes",
    "86.90E": "Reeducation / appareillage", "86.90F": "Sante humaine (autres)",
    "87.10A": "Hebergement medicalise pour personnes agees",
    "87.10B": "Hebergement medicalise (enfants handicapes)",
    "87.10C": "Hebergement medicalise (adultes)",
    "21.10Z": "Fabrication de produits pharmaceutiques de base",
    "21.20Z": "Fabrication de preparations pharmaceutiques",
    "62.01Z": "Programmation informatique", "62.02A": "Conseil en systemes informatiques",
    "62.02B": "Tierce maintenance de systemes", "62.03Z": "Gestion d'installations informatiques",
    "62.09Z": "Autres activites informatiques", "63.11Z": "Traitement de donnees / hebergement",
    "63.12Z": "Portails Internet", "58.21Z": "Edition de jeux electroniques",
    "58.29A": "Edition de logiciels systeme", "58.29B": "Edition de logiciels outils",
    "58.29C": "Edition de logiciels applicatifs", "61.10Z": "Telecoms filaires",
    "61.20Z": "Telecoms sans fil", "61.30Z": "Telecoms par satellite",
    "61.90Z": "Autres activites de telecommunication",
    "73.11Z": "Agences de publicite", "73.12Z": "Regie publicitaire de medias",
    "73.20Z": "Etudes de marche et sondages", "70.21Z": "Conseil en relations publiques / communication",
    "82.20Z": "Centres d'appels",
    "47.91A": "Vente a distance sur catalogue general",
    "47.91B": "Vente a distance sur catalogue specialise",
    "47.99A": "Vente a domicile", "47.99B": "Vente par automates / hors magasin",
    "47.11C": "Superettes", "47.11D": "Supermarches", "47.11E": "Magasins multi-commerces",
    "47.11F": "Hypermarches", "47.19A": "Grands magasins",
    "47.19B": "Commerce de detail en magasin non specialise",
}

# Libelles par division (2 premiers chiffres) : sert de repli pour les
# secteurs definis par section entiere (industrie, banque, energie...).
LIBELLES_DIVISIONS = {
    "10": "Industries alimentaires", "11": "Fabrication de boissons",
    "13": "Textile", "14": "Habillement", "15": "Cuir/chaussure",
    "16": "Travail du bois", "17": "Papier/carton", "18": "Imprimerie",
    "20": "Industrie chimique", "21": "Industrie pharmaceutique",
    "22": "Caoutchouc/plastique", "23": "Produits mineraux non metalliques",
    "24": "Metallurgie", "25": "Produits metalliques", "26": "Produits informatiques/electroniques",
    "27": "Equipements electriques", "28": "Fabrication de machines", "29": "Industrie automobile",
    "30": "Autres materiels de transport", "31": "Fabrication de meubles",
    "32": "Autres industries manufacturieres", "33": "Reparation/installation de machines",
    "35": "Production/distribution d'electricite et de gaz",
    "36": "Captage/traitement/distribution d'eau", "37": "Collecte/traitement des eaux usees",
    "38": "Collecte/traitement des dechets", "39": "Depollution",
    "46": "Commerce de gros", "47": "Commerce de detail",
    "49": "Transports terrestres", "50": "Transports par eau", "51": "Transports aeriens",
    "52": "Entreposage / services auxiliaires de transport", "53": "Poste et courrier",
    "64": "Services financiers (banque)", "65": "Assurance",
    "66": "Auxiliaires financiers et d'assurance",
    "84": "Administration publique",
}

# Tranches d'effectif INSEE : code -> (borne basse, libelle)
TRANCHES_EFFECTIF = {
    "00": (0, "0 salarie"), "01": (1, "1 ou 2 salaries"), "02": (3, "3 a 5 salaries"),
    "03": (6, "6 a 9 salaries"), "11": (10, "10 a 19 salaries"), "12": (20, "20 a 49 salaries"),
    "21": (50, "50 a 99 salaries"), "22": (100, "100 a 199 salaries"),
    "31": (200, "200 a 249 salaries"), "32": (250, "250 a 499 salaries"),
    "41": (500, "500 a 999 salaries"), "42": (1000, "1000 a 1999 salaries"),
    "51": (2000, "2000 a 4999 salaries"), "52": (5000, "5000 a 9999 salaries"),
    "53": (10000, "10000 salaries et plus"),
}


# ===========================================================================
#  FONCTIONS UTILITAIRES
# ===========================================================================

def distance_km(lat1, lon1, lat2, lon2):
    """Distance en km entre deux points (formule de haversine)."""
    r = 6371.0
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dphi = math.radians(lat2 - lat1)
    dlmb = math.radians(lon2 - lon1)
    a = math.sin(dphi / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dlmb / 2) ** 2
    return round(r * 2 * math.asin(math.sqrt(a)), 1)


def section_naf(code):
    """Retourne la lettre de section NAF d'un code (ex: '62.01Z' -> 'J')."""
    if not code or len(code) < 2 or not code[:2].isdigit():
        return ""
    div = int(code[:2])
    tranches = [
        (1, 3, "A"), (5, 9, "B"), (10, 33, "C"), (35, 35, "D"), (36, 39, "E"),
        (41, 43, "F"), (45, 47, "G"), (49, 53, "H"), (55, 56, "I"), (58, 63, "J"),
        (64, 66, "K"), (68, 68, "L"), (69, 75, "M"), (77, 82, "N"), (84, 84, "O"),
        (85, 85, "P"), (86, 88, "Q"), (90, 93, "R"), (94, 96, "S"), (97, 98, "T"),
    ]
    for lo, hi, lettre in tranches:
        if lo <= div <= hi:
            return lettre
    return ""


def libelle_naf(code):
    """Libelle lisible d'un code NAF (precis si connu, sinon par division)."""
    if code in LIBELLES_CODES:
        return LIBELLES_CODES[code]
    if code and len(code) >= 2:
        return LIBELLES_DIVISIONS.get(code[:2], code)
    return code


def libelle_effectif(code):
    """Libelle de la tranche d'effectif salarie."""
    if code in TRANCHES_EFFECTIF:
        return TRANCHES_EFFECTIF[code][1]
    return "Effectif non renseigne"


def effectif_suffisant(code, minimum):
    """True si la tranche d'effectif atteint le minimum demande."""
    if minimum <= 0:
        return True
    if code not in TRANCHES_EFFECTIF:
        return False  # effectif inconnu -> ecarte quand on demande un minimum
    return TRANCHES_EFFECTIF[code][0] >= minimum


# --- Calcul de la priorite d'une entreprise -------------------------------
# "Intensite data" du secteur : a quel point l'activite genere naturellement
# des donnees a analyser (note de 1 = faible a 4 = tres fort).
INTENSITE_DATA = {
    "Tech / SaaS": 4,
    "E-commerce / vente a distance": 4,
    "Banque / assurance": 3,
    "Marketing / communication": 3,
    "Grande distribution / retail": 3,
    "Energie / utilities": 2,
    "Sante": 2,
    "Secteur public / collectivites": 2,
    "Logistique / transport": 2,
    "Industrie": 1,
}

ORDRE_PRIORITE = {"Haute": 0, "Moyenne": 1, "Faible": 2}


def bonus_taille(borne):
    """Points selon la taille de l'etablissement local (plus c'est gros, plus il y a de donnees)."""
    if borne >= 250:
        return 3
    if borne >= 50:
        return 2
    if borne >= 20:
        return 1
    return 0


def calcul_priorite(secteur, borne, est_siege):
    """Priorite d'appel : Haute / Moyenne / Faible.

    On combine 3 idees : le secteur est-il data-intensif, l'etablissement est-il
    assez gros, et est-ce un siege (= centre de decision, embauche locale).
    Les secteurs prioritaires (Tech/SaaS, e-commerce) recoivent un bonus.
    """
    score = INTENSITE_DATA.get(secteur, 1) + bonus_taille(borne)
    if est_siege:
        score += 2
    if secteur in SECTEURS_PRIORITAIRES:
        score += 2
    if score >= 6:
        return "Haute"
    if score >= 4:
        return "Moyenne"
    return "Faible"


def conseil_depot_cv(borne, est_siege):
    """Le depot de CV sur place / la candidature directe a-t-elle des chances ?"""
    if not est_siege:
        # Simple etablissement/agence : la data (et le recrutement) se pilote
        # au siege national -> mieux vaut passer par le site carrieres.
        return "Non - postuler en ligne (data pilotee au siege national)"
    if borne >= 250:
        # Gros siege local : on passe plutot par le service RH.
        return "Possible - siege local, contacter les RH"
    # PME/ETI dont le siege est ici : c'est la que se presenter marche le mieux.
    return "Oui - siege local : se presenter / deposer le CV en direct"


def appel_api(params, essais=4):
    """Appelle l'API et renvoie le JSON. Gere les erreurs et les reessais."""
    url = "https://recherche-entreprises.api.gouv.fr/near_point?" + urllib.parse.urlencode(params)
    for i in range(essais):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "annuaire-alternance/1.0"})
            with urllib.request.urlopen(req, timeout=30) as reponse:
                return json.loads(reponse.read().decode("utf-8"))
        except HTTPError as e:
            # 400 = souvent la limite des 10 000 resultats -> on lit le message et on arrete
            if e.code in (400, 404):
                try:
                    return json.loads(e.read().decode("utf-8"))
                except Exception:
                    return {"erreur": "HTTP %s" % e.code}
            if e.code in (429, 500, 502, 503, 504):
                time.sleep(2 * (i + 1))
                continue
            raise
        except (URLError, TimeoutError, ConnectionError, http.client.HTTPException, OSError):
            # Coupure reseau passagere (l'API ferme parfois la connexion) : on reessaie.
            time.sleep(2 * (i + 1))
            continue
    return {"erreur": "echec apres plusieurs tentatives"}


def pages_du_secteur(secteur):
    """Genere les etablissements bruts d'un secteur, page par page."""
    # Un secteur = soit une liste de codes NAF, soit une (des) section(s)
    if "codes" in secteur:
        requetes = [{"activite_principale": ",".join(secteur["codes"])}]
    elif "sections" in secteur:
        requetes = [{"section_activite_principale": s} for s in secteur["sections"]]
    else:
        requetes = [{"section_activite_principale": secteur["section"]}]

    for filtre in requetes:
        page = 1
        while page <= min(MAX_PAGES_PAR_SECTEUR, 400):  # 400 = limite dure de l'API
            params = {
                "lat": CENTRE_LAT, "long": CENTRE_LON, "radius": RAYON_KM,
                "per_page": 25, "page": page,
            }
            params.update(filtre)
            data = appel_api(params)

            if "erreur" in data:
                # La limite des 10 000 resultats est normale (on s'arrete sans bruit).
                # Toute autre erreur (ex: code NAF invalide) est signalee a l'utilisateur.
                if "restreint" not in str(data["erreur"]):
                    print("  /!\\ Avertissement (%s) : %s" % (secteur["nom"], str(data["erreur"])[:120]))
                break  # limite atteinte ou erreur : on passe a la requete suivante
            resultats = data.get("results", [])
            if not resultats:
                break

            for entreprise in resultats:
                for etab in entreprise.get("matching_etablissements", []):
                    yield entreprise, etab

            total_pages = data.get("total_pages") or 1
            if page >= total_pages:
                break
            page += 1
            time.sleep(PAUSE)


def secteur_accepte_code(secteur, code):
    """Verifie qu'un etablissement appartient bien au secteur (precision)."""
    if "codes" in secteur:
        return code in secteur["codes"]
    sections = secteur.get("sections") or [secteur["section"]]
    return section_naf(code) in sections


# ===========================================================================
#  EXPORT EXCEL (.xlsx) : un onglet par secteur + un onglet de synthese
# ===========================================================================

def exporter_xlsx(lignes, colonnes):
    """Cree un fichier Excel avec un onglet par secteur. Necessite openpyxl."""
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment
        from openpyxl.utils import get_column_letter
    except ImportError:
        print("\n(Excel non genere : installe openpyxl avec  ->  pip install openpyxl)")
        return

    POLICE = "Arial"
    entete_font = Font(name=POLICE, bold=True, color="FFFFFF")
    entete_fill = PatternFill("solid", fgColor="1F4E78")
    lien_font = Font(name=POLICE, color="0563C1", underline="single")
    normal_font = Font(name=POLICE)
    # Couleurs de fond selon la priorite
    fond_priorite = {
        "Haute": PatternFill("solid", fgColor="C6EFCE"),    # vert
        "Moyenne": PatternFill("solid", fgColor="FFEB9C"),  # ambre
        "Faible": PatternFill("solid", fgColor="F2F2F2"),   # gris clair
    }
    # Largeur de chaque colonne
    largeurs = {
        "priorite": 9, "depot_cv_sur_place": 46, "secteur": 22, "entreprise": 40,
        "enseigne": 22, "activite_code": 12, "activite_libelle": 34, "effectif": 20,
        "adresse": 46, "code_postal": 11, "commune": 22, "distance_km": 11,
        "siren": 12, "siret": 16, "siege": 7, "date_creation": 13,
        "lien_annuaire": 30, "latitude": 11, "longitude": 11,
    }
    idx_lien = colonnes.index("lien_annuaire")
    idx_prio = colonnes.index("priorite")

    # Ordre des onglets : secteurs prioritaires (Tech/SaaS, e-commerce) en premier.
    secteurs_ordonnes = ([s for s in SECTEURS if s["nom"] in SECTEURS_PRIORITAIRES]
                         + [s for s in SECTEURS if s["nom"] not in SECTEURS_PRIORITAIRES])

    def remplir_feuille(ws, entete, donnees):
        ws.append(entete)
        for c in range(1, len(entete) + 1):
            cell = ws.cell(row=1, column=c)
            cell.font = entete_font
            cell.fill = entete_fill
            cell.alignment = Alignment(vertical="center")
        for ligne in donnees:
            ws.append([ligne.get(col, "") for col in entete])
            r = ws.max_row
            for c in range(1, len(entete) + 1):
                ws.cell(row=r, column=c).font = normal_font
            # Couleur selon la priorite
            ws.cell(row=r, column=idx_prio + 1).fill = fond_priorite.get(ligne["priorite"])
            # Lien cliquable vers l'annuaire officiel
            cell_lien = ws.cell(row=r, column=idx_lien + 1)
            if cell_lien.value:
                cell_lien.hyperlink = cell_lien.value
                cell_lien.value = "fiche entreprise"
                cell_lien.font = lien_font
        # Mise en forme : largeurs, fige l'entete, filtres
        for c, col in enumerate(entete, start=1):
            ws.column_dimensions[get_column_letter(c)].width = largeurs.get(col, 16)
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = "A1:%s%d" % (get_column_letter(len(entete)), ws.max_row)

    wb = Workbook()

    # --- Onglet de synthese ---
    synth = wb.active
    synth.title = "Synthese"
    synth.append(["Annuaire entreprises - Montpellier + %d km" % RAYON_KM])
    synth["A1"].font = Font(name=POLICE, bold=True, size=14)
    synth.append([])
    entete_synth = ["Secteur", "Total", "Priorite Haute", "Priorite Moyenne",
                    "Priorite Faible", "Depot CV sur place conseille"]
    synth.append(entete_synth)
    for c in range(1, len(entete_synth) + 1):
        cell = synth.cell(row=3, column=c)
        cell.font = entete_font
        cell.fill = entete_fill
    for secteur in secteurs_ordonnes:
        nom = secteur["nom"]
        sous = [x for x in lignes if x["secteur"] == nom]
        c = Counter(x["priorite"] for x in sous)
        depot = sum(1 for x in sous if x["depot_cv_sur_place"].startswith("Oui"))
        synth.append([nom, len(sous), c["Haute"], c["Moyenne"], c["Faible"], depot])
        for col in range(1, len(entete_synth) + 1):
            synth.cell(row=synth.max_row, column=col).font = normal_font
    # Ligne total
    total_row = ["TOTAL", len(lignes),
                 sum(1 for x in lignes if x["priorite"] == "Haute"),
                 sum(1 for x in lignes if x["priorite"] == "Moyenne"),
                 sum(1 for x in lignes if x["priorite"] == "Faible"),
                 sum(1 for x in lignes if x["depot_cv_sur_place"].startswith("Oui"))]
    synth.append(total_row)
    for col in range(1, len(entete_synth) + 1):
        synth.cell(row=synth.max_row, column=col).font = Font(name=POLICE, bold=True)
    widths_synth = [32, 8, 15, 17, 15, 30]
    for i, w in enumerate(widths_synth, start=1):
        synth.column_dimensions[get_column_letter(i)].width = w

    # --- Un onglet par secteur (prioritaires en premier) ---
    for secteur in secteurs_ordonnes:
        nom = secteur["nom"]
        sous = [x for x in lignes if x["secteur"] == nom]
        ws = wb.create_sheet(title=ONGLETS.get(nom, nom[:31]))
        remplir_feuille(ws, colonnes, sous)

    wb.save(FICHIER_XLSX)
    print("Excel genere : %s (1 onglet par secteur + synthese)" % FICHIER_XLSX)


# ===========================================================================
#  PROGRAMME PRINCIPAL
# ===========================================================================

def main():
    print("Annuaire entreprises - Montpellier + %d km" % RAYON_KM)
    print("Effectif minimum : %d salaries (%d pour Tech/SaaS et e-commerce)\n"
          % (EFFECTIF_MINIMUM, EFFECTIF_MINIMUM_PRIORITAIRE))

    lignes = []
    sirets_vus = set()  # pour ne pas mettre deux fois le meme etablissement

    for secteur in SECTEURS:
        nom_secteur = secteur["nom"]
        avant = len(lignes)
        # Seuil d'effectif abaisse pour les secteurs prioritaires (petites startups data)
        mini = (EFFECTIF_MINIMUM_PRIORITAIRE if nom_secteur in SECTEURS_PRIORITAIRES
                else EFFECTIF_MINIMUM)

        for entreprise, etab in pages_du_secteur(secteur):
            siret = etab.get("siret")
            code = etab.get("activite_principale") or ""

            # Filtres de qualite
            if not siret or siret in sirets_vus:
                continue
            if etab.get("etat_administratif") != "A":       # etablissement actif seulement
                continue
            if not secteur_accepte_code(secteur, code):      # bon secteur seulement
                continue
            if not effectif_suffisant(etab.get("tranche_effectif_salarie"), mini):
                continue

            sirets_vus.add(siret)

            # Distance depuis le centre de Montpellier
            dist = ""
            if etab.get("latitude") and etab.get("longitude"):
                dist = distance_km(CENTRE_LAT, CENTRE_LON,
                                   float(etab["latitude"]), float(etab["longitude"]))

            # Enseigne / nom commercial (souvent plus parlant que la raison sociale)
            enseignes = etab.get("liste_enseignes") or []
            enseigne = enseignes[0] if enseignes else (etab.get("nom_commercial") or "")

            siren = entreprise.get("siren", "")
            borne = TRANCHES_EFFECTIF.get(etab.get("tranche_effectif_salarie"), (0, ""))[0]
            est_siege = bool(etab.get("est_siege"))
            lignes.append({
                "priorite": calcul_priorite(nom_secteur, borne, est_siege),
                "depot_cv_sur_place": conseil_depot_cv(borne, est_siege),
                "secteur": nom_secteur,
                "entreprise": entreprise.get("nom_complet", ""),
                "enseigne": enseigne,
                "activite_code": code,
                "activite_libelle": libelle_naf(code),
                "effectif": libelle_effectif(etab.get("tranche_effectif_salarie")),
                "_effectif_borne": borne,
                "_prioritaire": 0 if nom_secteur in SECTEURS_PRIORITAIRES else 1,
                "adresse": etab.get("adresse", ""),
                "code_postal": etab.get("code_postal", ""),
                "commune": etab.get("libelle_commune", ""),
                "distance_km": dist,
                "siren": siren,
                "siret": siret,
                "siege": "oui" if etab.get("est_siege") else "non",
                "date_creation": etab.get("date_creation", ""),
                "lien_annuaire": "https://annuaire-entreprises.data.gouv.fr/entreprise/%s" % siren,
                "latitude": etab.get("latitude", ""),
                "longitude": etab.get("longitude", ""),
            })

        print("  %-32s : %4d entreprises" % (nom_secteur, len(lignes) - avant))

    # Tri : priorite d'appel, puis secteurs prioritaires (Tech/e-commerce) en tete,
    # puis des plus gros effectifs aux plus petits.
    lignes.sort(key=lambda x: (ORDRE_PRIORITE[x["priorite"]], x["_prioritaire"],
                               -x["_effectif_borne"], x["secteur"]))

    # Ecriture du CSV (separateur ';' + encodage compatible Excel francais)
    colonnes = [
        "priorite", "depot_cv_sur_place", "secteur", "entreprise", "enseigne",
        "activite_code", "activite_libelle", "effectif",
        "adresse", "code_postal", "commune", "distance_km",
        "siren", "siret", "siege", "date_creation", "lien_annuaire",
        "latitude", "longitude",
    ]
    with open(FICHIER_SORTIE, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=colonnes, delimiter=";", extrasaction="ignore")
        writer.writeheader()
        writer.writerows(lignes)

    # Export Excel : un onglet par secteur + une synthese
    exporter_xlsx(lignes, colonnes)

    # Recapitulatif par priorite
    compte = Counter(x["priorite"] for x in lignes)
    print("\nPriorite d'appel :  Haute=%d  |  Moyenne=%d  |  Faible=%d"
          % (compte["Haute"], compte["Moyenne"], compte["Faible"]))
    print("Termine : %d entreprises enregistrees dans %s" % (len(lignes), FICHIER_SORTIE))
    print("Astuce : trie par 'priorite', commence par les 'Haute'. La colonne")
    print("'depot_cv_sur_place' te dit ou te presenter en direct a des chances.")


if __name__ == "__main__":
    main()
