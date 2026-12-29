import io
import statistics
from datetime import datetime

import numpy as np
import openpyxl
import pytest

import app_olap as o

# Calculs de référence en Python pur, indépendants de Polars
FONCTIONS = {"Somme": sum, "Moyenne": statistics.fmean, "Médiane": statistics.median,
             "Nombre distinct": lambda v: len(set(v))}


@pytest.fixture(scope="module")
def ventes():
    noms, colonnes = o.donnees_exemple()
    return [dict(zip(noms, r)) for r in zip(*colonnes)]


@pytest.fixture(scope="module")
def jeu():
    return o.Jeu(*o.donnees_exemple())


@pytest.fixture
def client():
    return o.app.test_client()


def demande(lignes=(), colonnes=(), aggs=("Somme",), filtres=(), **reste):
    return {"plan": {"lignes": list(lignes), "colonnes": list(colonnes), "filtres": list(filtres),
                     "valeurs": [{"champ": "Coût", "agg": a} for a in aggs]}, **reste}


def classeur(lignes):
    w = openpyxl.Workbook()
    for ligne in lignes:
        w.active.append(ligne)
    sortie = io.BytesIO()
    w.save(sortie)
    sortie.seek(0)
    return sortie


CAS = [
    demande(["Pays"], ["Famille"], FONCTIONS),
    demande(["Pays", "Ville"], ["Famille", "Produit"], ("Somme", "Moyenne"), sousTotaux=True),
    demande(["Pays", "Ville", "Famille"], [], ("Médiane",), sousTotaux=True,
            replis=[["France", "Lyon"], ["Espagne"]]),
    demande([], ["Pays"]),
    demande(["Pays"], filtres=[{"champ": "Ville", "sauf": True, "valeurs": ["Paris"]}]),
]


@pytest.mark.parametrize("q", CAS)
def test_chaque_nombre_vient_des_lignes_sources(ventes, jeu, q):
    g = o.grille(jeu, q)
    source = [v for v, garde in zip(ventes, jeu.masque(q["plan"]["filtres"])) if garde]
    rangees = g["rangees"] + ([{"chemin": [], "v": g["total"]}] if g["total"] else [])
    for r in rangees:
        for f, valeur in zip(g["feuilles"], r["v"]):
            s = source
            for champ, x in [*zip(g["lignes"], r["chemin"]), *zip(g["colonnes"], f["chemin"])]:
                s = [v for v in s if v[champ] == x]
            if not s:
                assert valeur is None
            else:
                fonction = FONCTIONS[f["mesure"].split(" · ")[0]]
                assert np.isclose(valeur, fonction([v["Coût"] for v in s]))


@pytest.mark.parametrize("q", CAS)
def test_les_libelles_ne_se_repetent_pas(jeu, q):
    g = o.grille(jeu, q)
    occupe = [(r + a, c["col"] + b) for r, rangee in enumerate(g["rangees"])
              for c in rangee["cellules"] for a in range(c["haut"]) for b in range(c["larg"])]
    assert len(occupe) == len(set(occupe)) == len(g["rangees"]) * max(len(g["lignes"]), 1)


def test_vrai_et_1_ne_sont_pas_confondus(client):
    f = classeur([["Mixte", "Actif", "V"], [True, True, 1], [1, False, 1], ["1", None, 1], [1, True, 1],
                  [None, None, None]])
    r = client.post("/api/charger", data={"contenu": (f, "x.xlsx")}).get_json()
    plan = {"colonnes": [], "filtres": [], "valeurs": [{"champ": "V", "agg": "Somme"}]}

    def compter(champ):
        g = client.post("/api/grille", json={"jeu": r["jeu"], "plan": {**plan, "lignes": [champ]}}).get_json()
        return {x["chemin"][0]: x["v"][0] for x in g["rangees"]}
    assert compter("Mixte") == {"1": 3, "True": 1}
    assert compter("Actif") == {"False": 1, "True": 2, "(vide)": 1}


def test_les_types_sont_reconnus(client):
    f = classeur([["Jour", "Montant"], [datetime(2025, 5, 6), 1.5], [None, None], [None, 2]])
    r = client.post("/api/charger", data={"contenu": (f, "x.xlsx")}).get_json()
    champs = {c["nom"]: c for c in r["champs"]}
    assert champs["Jour"]["date"] and "Jour · mois" in champs and champs["Montant"]["mesure"]


def test_export(jeu):
    w = openpyxl.load_workbook(o.exporter(jeu, CAS[1]))
    assert w.sheetnames == ["Tableau croisé", "Lignes sources", "Contexte"]
    assert w["Tableau croisé"].merged_cells.ranges
    assert w["Lignes sources"].max_row == 3001


def test_seule_la_machine_locale_est_acceptee(client):
    assert client.get("/").status_code == 200
    assert client.get("/", headers={"Host": "evil.example"}).status_code == 403
    assert client.post("/api/charger", headers={"Origin": "http://evil.example"}).status_code == 403


def test_fichier_illisible(client):
    r = client.post("/api/charger", data={"contenu": (io.BytesIO(b"nul"), "x.xlsx")})
    assert r.status_code == 400 and "Lecture impossible" in r.get_json()["erreur"]
