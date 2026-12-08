"""
comparaison.py — Comparaison de deux exports (onglet « Historique »)
====================================================================

Règles pures (aucun affichage).

On compare l'export de la semaine PRÉCÉDENTE (le plus ancien) à l'export de la semaine
SUIVANTE (le plus récent). Pour une étape de contrôle (colonne Y) :
  - un lot est « à l'étape » dans un export si au moins une de ses lignes est à cette étape ;
  - un lot « sorti de l'étape » était à l'étape la semaine précédente et ne l'est plus la
    semaine suivante, y compris s'il a disparu de l'export (lot dissous ou supprimé).

Indicateurs demandés :
  - Lots passés en demande de coordonnées : lots sortis de « En cours de constitution » ;
  - Lots traités                          : lots sortis de « Lot restitué ».
Le même calcul est disponible pour les autres étapes.
"""
from __future__ import annotations

import pandas as pd

import regles
from regles import normaliser

ABSENT = "Absent de l'export"
SORTI, RESTE = "Sorti de l'étape", "Toujours à l'étape"

# Les deux indicateurs : clé, étape de départ, libellé
INDICATEURS = [
    ("coordonnees", regles.ETAPE_CONSTITUTION, "Lots passés en demande de coordonnées"),
    ("traites", regles.ETAPE_RESTITUE, "Lots traités"),
]
# Ordre d'affichage des étapes dans le menu
ORDRE_ETAPES = [regles.ETAPE_CONSTITUTION, regles.ETAPE_COORDONNEES, regles.ETAPE_CONTROLE,
                regles.ETAPE_RESTITUE, "Lot traité"]


def _uniques(valeurs) -> str:
    return ", ".join(sorted({str(v) for v in valeurs if str(v) not in ("", "nan")}))


def _lignes_avec_lot(df: pd.DataFrame) -> pd.DataFrame:
    return df[(df["lot"] != "") & (df["lot"].map(normaliser) != normaliser(regles.LOT_VIDE))]


def etapes_presentes(df: pd.DataFrame) -> list[str]:
    """Étapes des lots de l'export, dans l'ordre du processus, puis les autres par ordre alphabétique."""
    presentes = set(_lignes_avec_lot(df)["etape"]) - {""}
    connues = [e for e in ORDRE_ETAPES if e in presentes]
    return connues + sorted(presentes - set(connues))


def comparer(avant: pd.DataFrame, apres: pd.DataFrame, etape: str) -> pd.DataFrame:
    """
    Une ligne par lot qui était à `etape` dans l'export `avant`, avec sa situation dans
    l'export `apres`. Les lots sortis de l'étape sont en haut.
    """
    colonnes = ["lot", "fiche", "nb_ops_avant", "volume_avant", "etape_apres", "nb_ops_apres", "statut"]
    lignes_avant = _lignes_avec_lot(avant)
    cible = normaliser(etape)
    lots = lignes_avant.loc[lignes_avant["etape"].map(normaliser) == cible, "lot"].unique()
    if len(lots) == 0:
        return pd.DataFrame(columns=colonnes)

    a = lignes_avant[lignes_avant["lot"].isin(lots)]
    a = a.assign(volume_retenu=a["volume"].where(a["date_realisation"].notna(), 0.0))
    t = a.groupby("lot").agg(fiche=("fiche", _uniques), nb_ops_avant=("lot", "size"),
                             volume_avant=("volume_retenu", "sum")).reset_index()

    lignes_apres = _lignes_avec_lot(apres)
    b = lignes_apres[lignes_apres["lot"].isin(lots)]
    situation = b.groupby("lot").agg(etape_apres=("etape", _uniques), nb_ops_apres=("lot", "size"),
                                     encore=("etape", lambda s: (s.map(normaliser) == cible).any()))
    t = t.merge(situation, left_on="lot", right_index=True, how="left")
    t["etape_apres"] = t["etape_apres"].fillna(ABSENT)
    t["nb_ops_apres"] = t["nb_ops_apres"].fillna(0).astype(int)
    t["statut"] = t["encore"].fillna(False).astype(bool).map({True: RESTE, False: SORTI})
    t["volume_avant"] = t["volume_avant"].round().astype(int)
    return (t.sort_values(["statut", "etape_apres", "lot"], key=lambda c: c.map({SORTI: 0, RESTE: 1})
                          if c.name == "statut" else c)
            [colonnes].reset_index(drop=True))


def nouveaux_lots(avant: pd.DataFrame, apres: pd.DataFrame, etape: str) -> int:
    """Nombre de lots à `etape` dans l'export `apres` qui n'y étaient pas dans l'export `avant`."""
    cible = normaliser(etape)

    def a_l_etape(df):
        lignes = _lignes_avec_lot(df)
        return set(lignes.loc[lignes["etape"].map(normaliser) == cible, "lot"])

    return len(a_l_etape(apres) - a_l_etape(avant))


def resume(avant: pd.DataFrame, apres: pd.DataFrame) -> dict:
    """Les deux indicateurs : {clé: (lots sortis, opérations de ces lots, lots à l'étape avant)}."""
    resultat = {}
    for cle, etape, _ in INDICATEURS:
        t = comparer(avant, apres, etape)
        sortis = t[t["statut"] == SORTI]
        resultat[cle] = (len(sortis), int(sortis["nb_ops_avant"].sum()), len(t))
    return resultat


def tableau(t: pd.DataFrame, etape: str) -> pd.DataFrame:
    """Tableau à afficher / exporter, libellés en français."""
    return pd.DataFrame({
        "Lot de contrôle": t["lot"],
        "Situation": t["statut"],
        "Étape la semaine suivante": t["etape_apres"],
        "Étape la semaine précédente": etape,
        "Fiche CEE": t["fiche"],
        "Opérations (semaine précédente)": t["nb_ops_avant"].astype(int),
        "Opérations (semaine suivante)": t["nb_ops_apres"].astype(int),
        "Volume MWhc (semaine précédente)": t["volume_avant"].astype(int),
    })
