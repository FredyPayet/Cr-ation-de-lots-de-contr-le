"""
app.py — Interface Streamlit « Création des lots de contrôle CEE »
==================================================================

Lancer en local :      streamlit run app.py
Les calculs sont dans regles.py, les fichiers Excel dans exports.py,
la sauvegarde (réglages, archive, Google Sheet) dans stockage.py.

Organisation de ce fichier :
    1. Configuration de la page et styles
    2. Fonctions mises en cache (lecture du fichier, calculs)
    3. Barre latérale : fichier et réglages
    4. Onglet « Création des lots » (indicateurs, bureaux, parties 1, 2, 3)
    5. Bouton d'archivage (en haut de page)
    6. Onglet « Dépôt et actions sur les dossiers », puis onglet « Planning »
    7. Onglet « Historique »
"""
from __future__ import annotations

import hashlib
import io
import json
from datetime import date

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

import exports
import messagerie
import regles
import stockage

# Planning : si le fichier n'a pas été déposé sur GitHub, le reste de l'application fonctionne
try:
    import planning
except ImportError:
    planning = None
try:
    import depot
except ImportError:
    depot = None
try:
    import comparaison
except ImportError:
    comparaison = None
try:
    import planning_pdf
except ImportError:      # fichier absent, ou matplotlib / reportlab non installés
    planning_pdf = None

# Le rapport PDF a besoin de matplotlib et reportlab (requirements.txt). S'ils manquent,
# seul l'onglet « Rapport hebdomadaire » est indisponible : le reste de l'outil fonctionne.
try:
    import rapport_pdf
    ERREUR_PDF = None
except ImportError as _e:
    rapport_pdf = None
    ERREUR_PDF = str(_e)

# ============================================================================
# 1. CONFIGURATION DE LA PAGE
# ============================================================================

st.set_page_config(page_title="Création des lots de contrôle", page_icon="📦", layout="wide")

st.markdown("""
<style>
  html, body, [data-testid="stAppViewContainer"] { font-size: 16px; }
  .stButton button, .stDownloadButton button { min-height: 44px; font-weight: 600; }
  [data-testid="stMetricValue"] { font-size: 2rem; }
  [data-testid="stExpander"] summary p { font-size: 1.1rem; font-weight: 600; }
  .etape-vide { background:#F3F6FA; border-radius:12px; padding:1.5rem 2rem; line-height:1.9; }
</style>
""", unsafe_allow_html=True)

COULEURS = {"actuel": "#8A9BB0", "apres": "#1F5FAD", "objectif": "#E08A00", "audit": "#7C3AED"}
# « Rénovation globale audit », suivie à part (valeur de secours si regles.py est ancien :
# le contrôle de version plus bas affiche alors un message clair)
AUDIT = getattr(regles, "CATEGORIE_AUDIT", "Rénovation globale audit")
# Google Sheet « Création de lots » : l'archive va dans son onglet « Archives données exports »
URL_ARCHIVE_DEFAUT = "https://docs.google.com/spreadsheets/d/1_g1s7FYHFbV2tCML_h88iJBlBI5Lu-Vc00OL3lBrg3U/edit"
JOURS_FR = ["Lun", "Mar", "Mer", "Jeu", "Ven", "Sam", "Dim"]
FORMAT_DATE = "DD/MM/YYYY"


def fr(n) -> str:
    """1234 -> '1 234' (séparateur de milliers français)."""
    return f"{int(n):,}".replace(",", " ")


def date_fr(d) -> str:
    return pd.Timestamp(d).strftime("%d/%m/%Y") if pd.notna(d) else "-"


def periode_flux(ligne: dict) -> tuple[str, str]:
    """
    Quel flux afficher ? Entre deux exports (si un export précédent était archivé) :
    lots dont la date est >= date de l'export précédent ET <= date de l'export.
    Sinon : jour ouvré précédant l'export. Renvoie (préfixe des colonnes, libellé).
    """
    if ligne.get("periode_debut") and not pd.isna(ligne.get("flux_periode_lots_creation")):
        return ("flux_periode_", f"du {date_fr(ligne['periode_debut'])} au {date_fr(ligne['periode_fin'])} "
                                 "(dates des deux exports incluses)")
    jour = ligne.get("date_reference_flux")
    return "flux_", (f"du {date_fr(jour)} (jour ouvré précédent)" if jour else "—")


# ============================================================================
# 2. FONCTIONS MISES EN CACHE
# ============================================================================

# Empreinte du code des règles : quand regles.py, exports.py ou stockage.py change
# (nouvelle version déployée), les calculs gardés en mémoire sont automatiquement ignorés.
def _empreinte() -> str:
    """Empreinte des fichiers de calcul : change à chaque mise à jour, ce qui force le recalcul
    des résultats gardés en mémoire (sinon d'anciens résultats seraient réutilisés)."""
    modules = (regles, exports, stockage, planning, depot, messagerie, comparaison)
    return hashlib.md5(b"".join(open(m.__file__, "rb").read() for m in modules
                                if m is not None)).hexdigest()[:10]


VERSION_CODE = _empreinte()

# Vérification que tous les fichiers ont bien été mis à jour ensemble
def _fichiers_anciens() -> list[str]:
    """Noms des fichiers dont la version en mémoire est plus ancienne que celle attendue."""
    controles = [
        ("regles.py", hasattr(regles, "lignes_audit")
         and (planning is None or any(c[2] == "statut_controle" for c in regles.COLONNES))),
        ("stockage.py", hasattr(stockage, "sans_categories") and hasattr(stockage, "archiver_planning")
         and hasattr(stockage, "StockageSupabase") and hasattr(stockage, "lire_lots_suivi")),
        ("messagerie.py", hasattr(messagerie, "fichier_outlook") and "phrase_planning" in getattr(
            getattr(messagerie, "corps_par_defaut", None), "__code__", type("", (), {"co_varnames": ()})).co_varnames),
        ("exports.py", hasattr(exports, "excel_tableau")),
        ("rapport_pdf.py", rapport_pdf is None or hasattr(rapport_pdf, "AUDIT")),
        ("planning.py", planning is None or hasattr(planning, "resume")),
        ("regles.py", depot is None or any(c[2] == "stade" for c in regles.COLONNES)),
        ("regles.py", hasattr(regles, "resume_lots") and hasattr(regles, "activite_par_periode")),
    ]
    return [nom for nom, ok in controles if not ok]


if _fichiers_anciens():
    # Après une mise à jour sur GitHub, le serveur garde parfois les anciens fichiers en mémoire :
    # on les relit une fois depuis le disque avant de conclure qu'ils sont anciens.
    import importlib
    for _module in (regles, exports, stockage, messagerie, planning, rapport_pdf, planning_pdf, depot,
                    comparaison):
        if _module is not None:
            try:
                importlib.reload(_module)
            except Exception:
                pass
    st.cache_data.clear()
    st.cache_resource.clear()
    VERSION_CODE = _empreinte()

if _fichiers_anciens():
    st.error("⚠️ Mise à jour incomplète. Fichier(s) encore à l'ancienne version sur GitHub : "
             + ", ".join(_fichiers_anciens()) + ". "
             "Remplacez tous les fichiers de l'application (app.py, regles.py, exports.py, "
             "stockage.py, messagerie.py, rapport_pdf.py, planning.py, planning_pdf.py, depot.py, comparaison.py) "
             "par ceux de la "
             "dernière version. S'ils sont déjà à jour sur GitHub, redémarrez l'application : "
             "« Manage app » en bas à droite, puis ⋮ → « Reboot app ».")
    st.stop()


# max_entries : limite la mémoire utilisée (Streamlit Cloud gratuit ≈ 1 Go)
@st.cache_data(show_spinner="Lecture du fichier Excel… (quelques secondes pour un gros export)", max_entries=3)
def charger_export(contenu: bytes, version: str = VERSION_CODE) -> pd.DataFrame:
    return regles.lire_export(io.BytesIO(contenu))


@st.cache_data(show_spinner="Calcul des lots…", max_entries=4)
def calculer(_df: pd.DataFrame, cle_fichier: str, cle_params: str, _p: regles.Parametres,
             cle_ajouts: str, _ajouts: pd.DataFrame | None, version: str = VERSION_CODE) -> dict:
    # Les paramètres précédés de « _ » ne servent pas de clé : les clés texte suffisent.
    return regles.calculer(_df, _p, _ajouts)


@st.cache_data(ttl=600, show_spinner="Lecture du Google Sheet des clients…", max_entries=2)
def charger_clients(url: str) -> dict:
    return stockage.lire_clients_gsheet(url)


# ============================================================================
# 3. BARRE LATÉRALE : FICHIER ET RÉGLAGES
# ============================================================================

# --- Où enregistrer l'archive et les réglages ? -------------------------------
# Google Sheet si les secrets Streamlit contiennent [gcp_service_account],
# sinon dossier local (temporaire sur Streamlit Cloud). Voir README.md.

@st.cache_resource(show_spinner="Connexion au Google Sheet d'archive…")
def connexion_google(identifiants_json: str, url: str):
    return stockage.StockageGoogle(json.loads(identifiants_json), url)


CHAMPS_PLANNING = ["semaines_coordonnees", "semaines_envoi", "semaines_traitement", "mois_priorite"]


@st.cache_data(show_spinner=False, max_entries=4)
def calculer_planning(_df: pd.DataFrame, cle_fichier: str, date_export: date, date_jour: date,
                      reglages: tuple, version: str = VERSION_CODE) -> dict:
    return planning.charge(_df, date_export, date_jour, planning.Reglages(*reglages))


def reglages_planning() -> tuple:
    """Délais du planning : ceux affichés dans l'onglet, sinon ceux enregistrés, sinon ceux par défaut."""
    defaut, sauves_p = planning.Reglages(), stockage.charger_parametres().get("planning", {})
    return tuple(int(st.session_state.get(f"planning_{c}", sauves_p.get(c, getattr(defaut, c))))
                 for c in CHAMPS_PLANNING)


def planning_du_jour(df: pd.DataFrame, cle_fichier: str, date_export: date, res: dict) -> tuple[dict, dict]:
    """(listes du planning, chiffres résumés) pour l'export chargé."""
    r = reglages_planning()
    charge = calculer_planning(df, cle_fichier, date_export, date.today(), r)
    return charge, planning.resume(charge, len(res["lots"]), int(res["lots"]["nb_ops"].sum()),
                                   date_export, planning.Reglages(*r))


@st.cache_data(show_spinner="Préparation du PDF du planning…", max_entries=4)
def preparer_pdf_planning(_charge: dict, cle: str, _resume: dict, auteur: str,
                          version: str = VERSION_CODE) -> bytes:
    return planning_pdf.generer_pdf(_charge, _resume, auteur)


@st.cache_resource(show_spinner="Connexion à la base Supabase…")
def connexion_supabase(url: str, cle: str):
    return stockage.StockageSupabase(url, cle)


def secrets_supabase() -> tuple[str, str] | None:
    """Adresse du projet et clé secrète Supabase (section [supabase] des secrets Streamlit)."""
    try:
        if "supabase" in st.secrets:
            s = st.secrets["supabase"]
            return str(s.get("url", "")), str(s.get("cle_secrete", ""))
    except Exception:  # pas de fichier de secrets (utilisation en local)
        pass
    return None


def secrets_google() -> tuple[dict, str] | None:
    try:
        if "gcp_service_account" in st.secrets:
            # Lien du Google Sheet : celui des secrets s'il est indiqué, sinon « Création de lots »
            url = st.secrets["archive"].get("google_sheet_url", "") if "archive" in st.secrets else ""
            return dict(st.secrets["gcp_service_account"]), url or URL_ARCHIVE_DEFAUT
    except Exception:  # pas de fichier de secrets (utilisation en local)
        pass
    return None


erreur_stockage = None
config_google = secrets_google()
config_supabase = secrets_supabase()
if config_supabase:
    # Supabase est prioritaire ; le Google Sheet reste disponible pour le transfert
    try:
        stockage.utiliser(connexion_supabase(*config_supabase))
    except Exception as e:
        connexion_supabase.clear()          # réessayer au prochain chargement de page
        erreur_stockage = str(e)
        stockage.utiliser(stockage.StockageLocal())
elif config_google:
    try:
        stockage.utiliser(connexion_google(json.dumps(config_google[0]), config_google[1]))
        if not st.session_state.get("migration_faite"):
            st.session_state["migration_faite"] = True
            copiees = stockage.migrer_archive_locale()
            if copiees:
                st.toast(f"{copiees} archive(s) locale(s) copiée(s) dans le Google Sheet ✅")
    except Exception as e:
        erreur_stockage = str(e)
        stockage.utiliser(stockage.StockageLocal())

sauves = stockage.charger_parametres()

with st.sidebar:
    st.markdown("## 📦 Création des lots")
    infos = stockage.infos_stockage()
    if infos["mode"] == "supabase":
        st.caption(f"💾 Archive, réglages et clients enregistrés dans la "
                   f"[base Supabase]({infos['url']}) ✅")
    elif config_supabase and erreur_stockage:
        st.error(f"⚠️ Base Supabase inaccessible : {erreur_stockage} "
                 "L'archive est enregistrée temporairement en attendant.")
    elif infos["mode"] == "google":
        st.caption(f"💾 Archive et réglages enregistrés dans le "
                   f"[Google Sheet d'archive]({infos['url']}) (onglet « {stockage.ONGLET_SYNTHESE} ») ✅")
    elif erreur_stockage:
        st.error(f"⚠️ Google Sheet d'archive inaccessible : {erreur_stockage} "
                 "L'archive est enregistrée temporairement en attendant.")
    else:
        st.caption("⚠️ Archive temporaire : le Google Sheet n'est pas configuré "
                   "(voir le guide dans README.md). Téléchargez l'archive après chaque archivage.")
    st.markdown("### 1. Fichier à traiter")
    fichier = st.file_uploader(
        "Export ODICEE (.xlsx)", type=["xlsx"],
        help="Déposez le fichier « Export_Controle_lots_de_travaux_BS_AAAA-MM-JJ.xlsx » sans le modifier.")

df, erreur = None, None
if fichier is not None:
    contenu = fichier.getvalue()
    cle_fichier = hashlib.md5(contenu).hexdigest()
    try:
        df = charger_export(contenu, VERSION_CODE)
    except regles.ErreurFichier as e:
        erreur = str(e)

date_export = regles.date_export_depuis_nom(fichier.name) if fichier else None

with st.sidebar:
    if fichier is not None and df is not None and date_export is None:
        st.warning("La date d'export n'a pas été trouvée dans le nom du fichier. Indiquez-la :")
        date_export = st.date_input("Date de l'export", value=date.today(), format="DD/MM/YYYY")

    if df is not None:
        st.success(f"✅ {fr(len(df))} opérations chargées — export du {date_fr(date_export)}")

        st.markdown("### 2. Réglages de création")
        mode_libelle = st.radio(
            "Comment regrouper les lots ?",
            ["Par fiche CEE (toutes DCTS confondues)", "Par DCTS et fiche CEE"],
            help="Par fiche CEE : les régions sont mélangées pour remplir les lots jusqu'à 20 "
                 "opérations. Par DCTS : un lot ne contient que des dossiers d'une même région.")
        mode = "dcts_fiche" if mode_libelle.startswith("Par DCTS") else "fiche"

        toutes_dcts = sorted(d for d in df["dcts"].unique() if d)
        dcts_choisies = st.multiselect("Régions (DCTS) à inclure", toutes_dcts, default=toutes_dcts,
                                       placeholder="Choisissez au moins une région")
        if not dcts_choisies:
            st.error("Sélectionnez au moins une région pour créer des lots.")

        st.markdown("**Plage de DFT** — sans case cochée, aucun filtre n'est appliqué.")
        annee = st.number_input("Année de référence (N)", min_value=2019, max_value=2100,
                                value=date.today().year, step=1)
        bornes = regles.plages_dft(int(annee))
        fatal = st.checkbox(f"Fatal (réalisation du {date_fr(bornes['fatal'][0])} "
                            f"au {date_fr(bornes['fatal'][1])})")
        non_fatal = st.checkbox(f"Non fatal (réalisation après le {date_fr(bornes['non_fatal_apres'])})")

        st.markdown("### 3. Clients à lots réservés")
        clients_base = None
        if stockage.mode_stockage() == "supabase":
            try:
                clients_base = stockage.clients_enregistres()
            except Exception as e:
                clients_base = {}
                st.error(f"La liste des clients n'a pas pu être lue dans la base : {e}")
        if clients_base is not None:
            # --- Mode Supabase : la liste est enregistrée dans la base ---
            clients = {}
            fichier_clients = st.file_uploader(
                "Déposer une liste de clients (Excel ou CSV)", type=["xlsx", "csv"],
                key="fichier_clients",
                help="Colonnes attendues : « SIREN » et « Nom » (ou « Client »). Le fichier sert pour "
                     "ce calcul ; cliquez ensuite sur « Enregistrer » pour remplacer la liste de la base.")
            if fichier_clients is not None:
                try:
                    clients = stockage.lire_clients_fichier(fichier_clients)
                    st.caption(f"✅ {len(clients)} client(s) lus dans le fichier (utilisés pour ce calcul).")
                    if st.button("💾 Enregistrer cette liste dans la base", width="stretch",
                                 help="Remplace la liste enregistrée par celle du fichier."):
                        stockage.enregistrer_clients(clients)
                        st.toast(f"{len(clients)} client(s) enregistré(s) ✅")
                except ValueError as e:
                    st.error(str(e))
            else:
                clients = clients_base
                st.caption(f"✅ {len(clients)} client(s) enregistré(s) dans la base. Leurs dossiers auront "
                           "des lots réservés." if clients else
                           "Aucun client enregistré : ajoutez-en ci-dessous ou déposez une liste.")
            with st.expander(f"✏️ Modifier la liste ({len(clients_base)} clients)"):
                tableau_clients = pd.DataFrame(
                    [{"SIREN": s, "Nom du client": n} for s, n in clients_base.items()],
                    columns=["SIREN", "Nom du client"])
                modifie = st.data_editor(
                    tableau_clients, num_rows="dynamic", hide_index=True, width="stretch",
                    key="editeur_clients",
                    column_config={"SIREN": st.column_config.TextColumn(
                        "SIREN", help="9 chiffres", required=True, max_chars=11),
                        "Nom du client": st.column_config.TextColumn("Nom du client")})
                st.caption("Ajoutez une ligne en bas du tableau ; pour en retirer une, cochez-la puis "
                           "cliquez sur la corbeille. Rien n'est enregistré avant le bouton ci-dessous.")
                if st.button("💾 Enregistrer la liste", key="enregistrer_clients", width="stretch"):
                    nouveaux, invalides = {}, []
                    for _, l in modifie.iterrows():
                        brut = "" if pd.isna(l["SIREN"]) else str(l["SIREN"]).strip()
                        s = regles.normaliser_siren(brut)
                        if not s or len(s) > 9:
                            if brut:                      # ligne vide : simplement ignorée
                                invalides.append(brut)
                            continue
                        nom_c = "" if pd.isna(l["Nom du client"]) else str(l["Nom du client"]).strip()
                        nouveaux[s] = nom_c or f"SIREN {s}"
                    if invalides:
                        st.error("Ces SIREN ne sont pas valides (9 chiffres attendus) : "
                                 + ", ".join(invalides) + ". Corrigez-les puis réessayez.")
                    else:
                        try:
                            stockage.enregistrer_clients(nouveaux)
                            st.toast(f"Liste enregistrée : {len(nouveaux)} client(s) ✅")
                            st.rerun()
                        except Exception as e:
                            st.error(f"La liste n'a pas pu être enregistrée : {e}")
        else:
            url = st.text_input("Lien du Google Sheet (SIREN + nom du client)",
                                value=sauves.get("lien_gsheet", ""),
                                placeholder="https://docs.google.com/spreadsheets/d/…",
                                help="Lien de partage (« Tous les utilisateurs disposant du lien ») "
                                     "ou lien « Publier sur le Web ».")
            clients = {}
            fichier_clients = st.file_uploader(
                "… ou déposez la liste des clients (Excel ou CSV)", type=["xlsx", "csv"],
                key="fichier_clients",
                help="À utiliser si le Google Sheet ne peut pas être partagé publiquement. "
                     "Colonnes attendues : « SIREN » et « Nom » (ou « Client »). "
                     "Le fichier déposé est prioritaire sur le lien.")
            if fichier_clients is not None:
                try:
                    clients = stockage.lire_clients_fichier(fichier_clients)
                    st.caption(f"✅ {len(clients)} client(s) chargé(s) depuis le fichier. "
                               "Leurs dossiers auront des lots réservés.")
                except ValueError as e:
                    st.error(str(e))
            elif url.strip():
                try:
                    clients = charger_clients(url.strip())
                    st.caption(f"✅ {len(clients)} client(s) chargé(s). Leurs dossiers auront des lots réservés.")
                except ValueError as e:
                    st.error(str(e))
                c1, c2 = st.columns(2)
                if c1.button("Enregistrer le lien", width="stretch"):
                    stockage.enregistrer_parametres({"lien_gsheet": url.strip()})
                    st.toast("Lien enregistré ✅")
                if c2.button("Actualiser", width="stretch",
                             help="Relit le Google Sheet (utile si vous venez de le modifier)."):
                    charger_clients.clear()
                    st.rerun()

        st.markdown("### 4. Part de marché des bureaux (%)")
        bureaux = regles.liste_bureaux(df)
        pct_sauves = sauves.get("pourcentages", {})
        pourcentages = {}
        if not bureaux:
            st.info("Aucun bureau de contrôle trouvé dans la colonne AB du fichier.")
        for b in bureaux:
            pourcentages[b] = st.number_input(
                b, min_value=0, max_value=100, step=1, key=f"pct_{b}",
                value=int(pct_sauves.get(b, round(100 / len(bureaux)))))
        total_pct = sum(pourcentages.values())
        if bureaux:
            if total_pct == 100:
                st.caption("✅ Total : 100 %")
            else:
                st.warning(f"Total : {total_pct} %. Les lots seront répartis au prorata, "
                           "mais vérifiez vos chiffres.")
            if st.button("Enregistrer les pourcentages", width="stretch"):
                stockage.enregistrer_parametres({"pourcentages": {**pct_sauves, **pourcentages}})
                st.toast("Pourcentages enregistrés ✅")


# ============================================================================
# EN-TÊTE ET ONGLETS
# ============================================================================

zone_haut = st.container()
onglet_creation, onglet_planning, onglet_ecartes, onglet_historique, onglet_mail = st.tabs(
    ["📦 Création des lots", "🗓️ Planning", "📂 Dépôt et actions sur les dossiers", "📈 Historique",
     "📧 Rapport hebdomadaire"])

res = None

# ============================================================================
# 4. ONGLET « CRÉATION DES LOTS »
# ============================================================================

with onglet_creation:
    if fichier is None or df is None:
        if erreur:
            st.error(f"⚠️ {erreur}")
        st.markdown("""
<div class="etape-vide">
<b>Pour commencer :</b><br>
① Déposez l'export ODICEE dans le panneau de gauche (rubrique « 1. Fichier à traiter »).<br>
② Vérifiez les réglages : regroupement, régions, plage de DFT, parts des bureaux.<br>
③ Contrôlez les propositions ci-dessous puis téléchargez les fichiers Excel des lots.<br>
④ Archivez les résultats du jour avec le bouton en haut de page.
</div>""", unsafe_allow_html=True)
    else:
        p = regles.Parametres(
            date_jour=date.today(), mode=mode, dcts_retenues=dcts_choisies,
            fatal=fatal, non_fatal=non_fatal, annee_ref=int(annee),
            clients_specifiques=clients, pourcentages=pourcentages)
        cle_params = json.dumps({"m": mode, "d": dcts_choisies, "f": fatal, "nf": non_fatal,
                                 "a": int(annee), "c": clients, "p": pourcentages,
                                 "j": str(p.date_jour)}, sort_keys=True)

        # Premier calcul : toutes les propositions d'ajout aux lots existants
        base = calculer(df, cle_fichier, cle_params, p, "toutes", None, VERSION_CODE)

        zone_indicateurs = st.container()
        zone_bureaux = st.container()

        # ---------------- Partie 1 : compléter les lots existants ----------------
        props = base["propositions"]
        if "lots_lies" not in props.columns:   # sécurité si un ancien calcul est encore en mémoire
            props = props.assign(lots_lies="RAS")
        existants = base["lots_existants"]
        with st.expander(f"1. Compléter les lots « En cours de constitution » — "
                         f"{len(existants)} lot(s), {fr(props['nb_ops'].sum())} opération(s) proposée(s)"):
            if existants.empty:
                st.info("Aucun lot « En cours de constitution » dans ce fichier : rien à compléter.")
                ajouts = props
            elif props.empty:
                st.info("Aucun dossier ne correspond aux lots en cours de constitution "
                        "(même fiche CEE, même type de lot et place disponible jusqu'à 20 opérations).")
                ajouts = props
            else:
                st.caption("Dossiers proposés : même fiche CEE et même type de lot, les plus urgents "
                           "d'abord, sans dépasser 20 opérations. **Décochez** un dossier pour le "
                           "laisser aux nouveaux lots (partie 3).")
                vue = props.assign(
                    ajouter=True,
                    ecart=props["ecart_ok"].map({True: "✅ Oui", False: "⚠️ Non"}))
                edite = st.data_editor(
                    vue[["ajouter", "lot", "fiche", "type_lot", "bureau", "dossier", "nb_ops",
                         "lots_lies", "dcts", "drr_min", "delai_restant_mois", "ecart"]],
                    key=f"ajouts_{cle_fichier}_{hashlib.md5(cle_params.encode()).hexdigest()}",
                    hide_index=True, width="stretch",
                    disabled=["lot", "fiche", "type_lot", "bureau", "dossier", "dcts", "nb_ops",
                              "drr_min", "delai_restant_mois", "ecart", "lots_lies"],
                    column_config={
                        "ajouter": st.column_config.CheckboxColumn("Ajouter ?", width="small"),
                        "lot": "Lot existant", "fiche": "Fiche CEE", "type_lot": "Type de lot",
                        "bureau": "Bureau", "dossier": "N° dossier", "dcts": "DCTS",
                        "nb_ops": st.column_config.NumberColumn("Opérations", format="%d"),
                        "drr_min": st.column_config.DateColumn("Réalisation", format=FORMAT_DATE),
                        "delai_restant_mois": st.column_config.NumberColumn(
                            "Délai restant (mois)", format="%.1f",
                            help="Mois restants avant la date de réalisation + 12 mois."),
                        "ecart": st.column_config.TextColumn(
                            "Écart ≤ 4 mois", help="Les dates de réalisation du lot restent dans 4 mois."),
                        "lots_lies": st.column_config.TextColumn(
                            "Lots liés", width="medium",
                            help="Autres lots du même bureau contenant ce dossier (une autre fiche). "
                                 "RAS = aucun. ⚠️ = une autre fiche du dossier n'est pas complète "
                                 "(statut AH « Sans objet »). Un dossier n'est jamais proposé à un "
                                 "lot d'un autre bureau que celui de ses autres fiches."),
                    })
                ajouts = props[edite["ajouter"].values]

                bilan = existants.merge(
                    ajouts.groupby("lot")["nb_ops"].sum().rename("ajout").reset_index(),
                    on="lot", how="left").fillna({"ajout": 0})
                bilan["apres"] = bilan["nb_ops"] + bilan["ajout"]
                bilan = bilan.sort_values(["ajout", "lot"], ascending=[False, True])
                st.markdown("**Bilan par lot existant** (lots complétés en premier)")
                st.dataframe(
                    bilan[["lot", "fiche", "type_lot", "bureau", "nb_ops", "ajout", "apres"]],
                    hide_index=True, width="stretch",
                    column_config={
                        "lot": "Lot", "fiche": "Fiche CEE", "type_lot": "Type de lot", "bureau": "Bureau",
                        "nb_ops": st.column_config.NumberColumn("Opérations actuelles", format="%d"),
                        "ajout": st.column_config.NumberColumn("Ajoutées", format="%d"),
                        "apres": st.column_config.ProgressColumn(
                            "Après ajout (sur 20)", min_value=0, max_value=20, format="%d"),
                    })
            zone_export_p1 = st.empty()   # bouton d'export, rempli après le calcul final

        # Calcul final avec les ajouts retenus par l'utilisateur
        cle_ajouts = "|".join(sorted(f"{d}#{f}" for d, f in zip(ajouts["dossier"], ajouts["fiche"])))
        res = calculer(df, cle_fichier, cle_params, p, cle_ajouts, ajouts, VERSION_CODE)
        lots, affect = res["lots"], res["affectations"]
        ajouts = res["ajouts"]   # avec la colonne « Lots liés » recalculée

        if not ajouts.empty:
            zone_export_p1.download_button(
                "⬇️ Télécharger les dossiers à ajouter aux lots existants (Excel)",
                data=exports.excel_ajouts(ajouts, res["lots_existants"], date_export),
                file_name=f"Ajouts_lots_existants_{date_export:%Y-%m-%d}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary", width="stretch")

        # ---------------- Indicateurs ----------------
        with zone_indicateurs:
            c1, c2, c3, c4 = st.columns(4)
            c1.metric("Opérations à intégrer", fr(lots["nb_ops"].sum() + ajouts["nb_ops"].sum()),
                      border=True, help="Nouveaux lots + ajouts aux lots existants.")
            c2.metric("Nouveaux lots à créer", fr(len(lots)), border=True)
            c3.metric("Ajoutées aux lots existants", fr(ajouts["nb_ops"].sum()), border=True,
                      help="Nombre d'opérations ajoutées aux lots « En cours de constitution ».")
            c4.metric("Opérations écartées", fr(res["ecartes"]["nb_ops"].sum()), border=True,
                      help="Opérations éligibles sans lot qui ne peuvent pas être intégrées. Le détail des "
                           "motifs « délai de contrôle » et « Statut AH Sans objet » est dans l'onglet "
                           "« Dépôt et actions sur les dossiers ».")

        # ---------------- Répartition par bureau ----------------
        with zone_bureaux:
            st.markdown("#### Répartition des lots par bureau de contrôle")
            rep = regles.repartition_bureaux(res, pourcentages)
            if rep.empty:
                st.info("Aucun bureau de contrôle dans le fichier : la répartition ne peut pas être calculée.")
            else:
                g, d = st.container(), st.container()
                with g:
                    # Histogramme groupé : lots en cours / lots à créer ; objectif écrit au-dessus
                    fig = go.Figure()
                    for col, nom, coul in [("Lots en cours", "Lots en cours", COULEURS["actuel"]),
                                           ("Nouveaux lots", "Lots à créer", COULEURS["apres"])]:
                        fig.add_bar(x=rep["Bureau"], y=rep[col], name=nom, marker_color=coul,
                                    text=rep[col], textposition="outside",
                                    hovertemplate="%{x} — " + nom + " : %{y} lot(s)<extra></extra>")
                    haut = max(rep[["Lots en cours", "Nouveaux lots"]].values.max(), 1)
                    for _, r in rep.iterrows():
                        fig.add_annotation(
                            x=r["Bureau"], y=max(r["Lots en cours"], r["Nouveaux lots"]) + haut * 0.12,
                            text=f"<b>Objectif {r['% objectif']:.0f} %</b><br>"
                                 f"après création : {r['% après création']:.0f} %",
                            showarrow=False, yanchor="bottom", font=dict(size=13, color=COULEURS["objectif"]))
                    fig.update_layout(
                        barmode="group", bargap=0.3, height=440, margin=dict(l=0, r=0, t=10, b=0),
                        legend=dict(orientation="h", y=-0.15), yaxis_title="Nombre de lots",
                        font=dict(size=14, color="#1A202C"), plot_bgcolor="white",
                        xaxis=dict(tickfont=dict(size=14, color="#1A202C")),
                        yaxis=dict(gridcolor="#E5E9F0", range=[0, haut * 1.45]))
                    st.plotly_chart(fig, width="stretch")
                    st.caption("Lots en cours = lots uniques aux étapes « En cours de constitution », "
                               "« En demande de coordonnées » et « En cours de contrôle ». "
                               "Au-dessus de chaque bureau : la part de marché saisie (objectif) et la "
                               "part réelle une fois les nouveaux lots créés.")
                with d:
                    pb = res["par_bureau"].reindex(res["bureaux"], fill_value=0)
                    pb["Nouveaux lots"] = rep.set_index("Bureau")["Nouveaux lots"]
                    pb = pb.rename(columns={
                        "En cours de constitution": "Constitution",
                        "En demande de coordonnées": "Coordonnées",
                        "En cours de contrôle": "Contrôle",
                        "Total en cours": "Total", "Nouveaux lots": "Nouveaux"})
                    pb.index.name = "Bureau"
                    with st.expander("Détail des lots en cours par étape"):
                        st.dataframe(pb, width="stretch")

        # ---------------- Partie 2 : opérations intégrables ----------------
        with st.expander(f"2. Opérations intégrables par fiche CEE et par DCTS — "
                         f"{fr(res['restants']['nb_ops'].sum())} opération(s)"):
            st.caption("Hors dossiers ajoutés aux lots existants (partie 1).")
            tableau = regles.tableau_fiche_dcts(res["restants"])
            if tableau.empty:
                st.info("Aucune opération intégrable avec les réglages actuels. "
                        "Vérifiez les régions et la plage de DFT dans le panneau de gauche, ou consultez "
                        "l'onglet « Dépôt et actions sur les dossiers » (opérations écartées).")
            else:
                st.dataframe(tableau, width="stretch")

        # ---------------- Partie 3 : nouveaux lots ----------------
        st.markdown("### 3. Nouveaux lots à créer")
        st.caption(f"Regroupement : **{mode_libelle}**. Un lot = une fiche CEE et un type de lot. "
                   "Objectif : environ 20 opérations, dossiers les plus urgents d'abord, "
                   "écart de 4 mois maximum entre dates de réalisation si possible.")
        if lots.empty:
            st.info("Aucun nouveau lot à créer avec les réglages actuels. Essayez d'élargir les "
                    "régions ou de décocher la plage de DFT, ou consultez l'onglet « Dépôt et actions sur "
                    "les dossiers » (opérations écartées).")
        else:
            fiches = sorted(lots["fiche"].unique())
            filtre = st.multiselect("Afficher les fiches CEE", fiches, default=fiches,
                                    placeholder="Toutes les fiches")
            vue = lots[lots["fiche"].isin(filtre or fiches)].copy()
            vue["ecart_txt"] = [("✅ " if ok else "⚠️ ") + f"{e:.1f} mois".replace(".", ",")
                                for ok, e in zip(vue["ecart_ok"], vue["ecart_mois"])]
            st.dataframe(
                vue[["num_lot", "fiche", "type_lot", "nb_ops", "bureau", "lots_lies", "raison_bureau",
                     "nb_dossiers", "dcts", "client", "drr_min", "drr_max", "ecart_txt"]],
                hide_index=True, width="stretch", height=min(38 * (len(vue) + 1), 520),
                column_config={
                    "num_lot": st.column_config.NumberColumn("Lot", format="%d", width="small"),
                    "fiche": "Fiche CEE", "type_lot": "Type de lot", "dcts": "DCTS",
                    "client": "Client réservé", "bureau": "Bureau de contrôle",
                    "nb_dossiers": st.column_config.NumberColumn("Dossiers", format="%d"),
                    "nb_ops": st.column_config.ProgressColumn("Opérations (cible 20)", min_value=0,
                                                              max_value=20, format="%d"),
                    "drr_min": st.column_config.DateColumn("Réalisation du", format=FORMAT_DATE),
                    "drr_max": st.column_config.DateColumn("au", format=FORMAT_DATE),
                    "ecart_txt": st.column_config.TextColumn(
                        "Écart des dates", help="✅ = 4 mois ou moins ; ⚠️ = plus de 4 mois (non bloquant)."),
                    "raison_bureau": "Choix du bureau",
                    "lots_lies": st.column_config.TextColumn(
                        "Lots liés", width="large",
                        help="Lots du même bureau contenant une autre fiche d'un des dossiers. "
                             "RAS = bureau choisi selon les pourcentages. ⚠️ = une autre fiche du "
                             "dossier n'est pas complète (statut AH « Sans objet »)."),
                })

            with st.expander("🔎 Voir les dossiers d'un lot"):
                num = st.selectbox("Lot", vue["num_lot"].tolist(),
                                   format_func=lambda n: f"Lot {n} — " + " · ".join(
                                       lots.loc[lots["num_lot"] == n, ["fiche", "type_lot", "bureau"]]
                                       .iloc[0].astype(str)))
                st.dataframe(
                    affect[affect["num_lot"] == num][["dossier", "nb_ops", "dcts", "organisme",
                                                      "drr_min", "drr_max", "delai_restant_mois"]],
                    hide_index=True, width="stretch",
                    column_config={
                        "dossier": "N° dossier", "nb_ops": "Opérations", "dcts": "DCTS",
                        "organisme": "Bénéficiaire",
                        "drr_min": st.column_config.DateColumn("Réalisation du", format=FORMAT_DATE),
                        "drr_max": st.column_config.DateColumn("au", format=FORMAT_DATE),
                        "delai_restant_mois": st.column_config.NumberColumn("Délai restant (mois)",
                                                                            format="%.1f"),
                    })

            st.download_button(
                "⬇️ Télécharger les lots (ZIP : un fichier Excel par fiche CEE)",
                data=exports.zip_lots(lots, affect, ajouts, date_export),
                file_name=f"Lots_de_controle_{date_export:%Y-%m-%d}.zip",
                mime="application/zip", type="primary", width="stretch")
            st.caption("Chaque fichier contient un onglet « Synthèse » puis un onglet par lot "
                       "(numéros de dossiers et nombre d'opérations). Les ajouts aux lots existants "
                       "sont dans un fichier séparé.")


# ============================================================================
# 5. BOUTON D'ARCHIVAGE (EN HAUT DE PAGE)
# ============================================================================

@st.dialog("Archiver les résultats du jour", width="large")
def confirmer_archive(archive: dict, planning_archive: dict | None = None,
                      lots_archive: pd.DataFrame | None = None):
    s = archive["synthese"]
    ou = {"supabase": "dans la **base Supabase**", "google": "dans le **Google Sheet d'archive**"}.get(
        stockage.mode_stockage(), "**temporairement** (aucune base configurée)")
    st.markdown(f"Vous allez archiver l'export du **{date_fr(s['date_export'])}** "
                f"(semaine **{s['semaine_export']}**) {ou}.")
    g, d = st.columns(2)
    g.markdown(f"""
**Création des lots**
- **{fr(s['nb_operations_a_integrer'])}** opérations à intégrer
- **{fr(s['nb_lots_a_creer'])}** nouveaux lots à créer
- **{fr(s['nb_operations_ajoutees_lots_existants'])}** opérations ajoutées aux lots existants
- détail pour **{archive['detail']['beneficiaire'].nunique()}** bénéficiaire(s)
""")
    d.markdown(f"""
**Suivi du contrôle** (hors {AUDIT})
- **{fr(s['lots_en_constitution'])}** lots en constitution
- **{fr(s['lots_demande_coordonnees'])}** lots en demande de coordonnées
- **{fr(s['lots_en_controle'])}** lots en cours de contrôle ({fr(s['ops_en_controle'])} opé.),
  dont **{fr(s['lots_controle_plus_5_sem'])}** depuis plus de 5 semaines ({fr(s['ops_controle_plus_5_sem'])} opé.)
- **{fr(s['lots_restitues'])}** lots restitués
- Volumes : **{fr(s['vol_en_creation'])}** MWhc en création, **{fr(s['vol_en_controle'])}** MWhc en contrôle,
  **{fr(s['vol_restitues'])}** MWhc à traiter
- **{fr(s['ops_eligibles'])}** opérations éligibles, dont **{fr(s['ops_integrables_delai_2_mois'])}** intégrables (délai > 2 mois)
- dont sans date réelle de réalisation : **{fr(s['sd_ops_en_creation'] + s['sd_ops_en_controle'] + s['sd_ops_restitues'])}** opé. dans des lots, **{fr(s['sd_ops_eligibles'])}** opé. éligibles

**{AUDIT}** (BAR-TH-145 / 177 sans date réelle, suivie à part)
- **{fr(s['audit_lots_en_constitution'] + s['audit_lots_demande_coordonnees'])}** lots en création ({fr(s['audit_ops_en_creation'])} opé.),
  **{fr(s['audit_lots_en_controle'])}** en contrôle ({fr(s['audit_ops_en_controle'])} opé.),
  **{fr(s['audit_lots_restitues'])}** restitués ({fr(s['audit_ops_restitues'])} opé.)
- **{fr(s['audit_ops_eligibles'])}** opérations éligibles

**Flux {periode_flux(s)[1]}**
- 🆕 {fr(s[periode_flux(s)[0] + 'lots_creation'])} lots créés ({fr(s[periode_flux(s)[0] + 'ops_creation'])} opé.)
- 📤 {fr(s[periode_flux(s)[0] + 'lots_envoi'])} lots envoyés ({fr(s[periode_flux(s)[0] + 'ops_envoi'])} opé.)
- 📥 {fr(s[periode_flux(s)[0] + 'lots_retour'])} lots restitués ({fr(s[periode_flux(s)[0] + 'ops_retour'])} opé.)
""")
    st.caption("Une seule archive est possible par date d'export : vérifiez vos réglages avant de confirmer.")
    c1, c2 = st.columns(2)
    if c1.button("Confirmer l'archivage", type="primary", width="stretch"):
        try:
            with st.spinner("Enregistrement…"):
                ok, avertissement = stockage.archiver(archive)
        except Exception as e:
            st.error(f"L'archivage a échoué : {e}. Réessayez dans un instant ; si le problème "
                     "continue, téléchargez l'archive depuis l'onglet Historique.")
            return
        if ok:
            suite_planning = ""
            if planning is not None and planning_archive is not None:   # chiffres du planning, même date
                try:
                    stockage.archiver_planning(planning_archive)
                    suite_planning = " (avec les chiffres du planning)"
                except Exception as e:
                    suite_planning = f" — ⚠️ chiffres du planning non archivés ({e})"
            if lots_archive is not None and stockage.suivi_lots_disponible():   # suivi lot par lot
                try:
                    stockage.archiver_lots(lots_archive, s["date_export"])
                except Exception as e:
                    suite_planning += f" — ⚠️ suivi des lots non mis à jour ({e})"
            st.session_state["message_archive"] = (
                f"Résultats du {date_fr(s['date_export'])} archivés ✅{suite_planning}"
                + (f" — {avertissement}" if avertissement else ""))
        else:
            st.session_state["message_archive"] = "Cet export avait déjà été archivé : rien n'a été modifié."
        st.rerun()
    if c2.button("Annuler", width="stretch"):
        st.rerun()


with zone_haut:
    titre, bouton = st.columns([3, 1.3], vertical_alignment="center")
    titre.title("Création des lots de contrôle")
    if df is not None and res is not None:
        date_iso = date_export.isoformat()
        if stockage.date_deja_archivee(date_iso) and stockage.archive_incomplete(date_iso):
            # Export archivé avec une version précédente : on peut ajouter les indicateurs
            # de suivi sans modifier les chiffres déjà archivés.
            recalcul = stockage.sans_categories(date_iso)
            if bouton.button(f"➕ Compléter l'archive du {date_fr(date_export)}",
                             type="primary", width="stretch",
                             help=(f"Cet export a été archivé avant la catégorie « {AUDIT} » : ce bouton "
                                   "recalcule les indicateurs de suivi et les graphiques (la catégorie est "
                                   "isolée, les lignes sans date réelle sont séparées). "
                                   if recalcul else
                                   "Cet export a été archivé avant l'ajout de certains indicateurs : ce "
                                   "bouton les ajoute (ainsi que les graphiques). ")
                                  + "Les chiffres de création des lots déjà archivés ne sont pas modifiés."):
                # Délai de 5 semaines compté comme le jour de l'archivage d'origine
                archive_jour = regles.resume_archive(df, res, date_export,
                                                     stockage.date_archivage(date_iso) or date.today(),
                                                     stockage.date_precedente(date_iso))
                try:
                    with st.spinner("Ajout des indicateurs de suivi…"):
                        ok, avertissement = stockage.completer_archive(archive_jour)
                    st.session_state["message_archive"] = (
                        f"Archive du {date_fr(date_export)} complétée (indicateurs de suivi et flux) ✅"
                        + (f" — {avertissement}" if avertissement else ""))
                except Exception as e:
                    st.session_state["message_archive"] = f"⚠️ L'archive n'a pas pu être complétée : {e}"
                st.rerun()
        elif stockage.date_deja_archivee(date_iso):
            bouton.button(f"✅ Export du {date_fr(date_export)} déjà archivé", disabled=True,
                          width="stretch",
                          help="Une seule archive est possible par date d'export.")
        else:
            archive_jour = regles.resume_archive(df, res, date_export, date.today(),
                                                     stockage.date_precedente(date_iso))
            if bouton.button(f"🗄️ Archiver les résultats du {date_fr(date_export)}",
                             width="stretch",
                             help="Enregistre la création des lots, les indicateurs de suivi du "
                                  "contrôle, le détail par bénéficiaire et les chiffres du planning."):
                planning_jour = None
                if planning is not None:
                    try:
                        planning_jour = planning_du_jour(df, cle_fichier, date_export, res)[1]
                    except Exception:
                        planning_jour = None   # le planning ne doit jamais empêcher d'archiver
                confirmer_archive(archive_jour, planning_jour, regles.resume_lots(df))
    if "message_archive" in st.session_state:
        st.success(st.session_state.pop("message_archive"))


# ============================================================================
# 6. ONGLET « DÉPÔT ET ACTIONS SUR LES DOSSIERS »
#    1. Dépôt des lots (Période 4 / Période 5, recherche par plage de dates)
#    2. Actions sur les dossiers (menu déroulant par critère)
#    3. Opérations écartées : délai de contrôle et Statut AH « Sans objet »
# ============================================================================

@st.cache_data(show_spinner=False, max_entries=4)
def calculer_depot(_df: pd.DataFrame, cle_fichier: str, date_jour: date,
                   version: str = VERSION_CODE) -> tuple[pd.DataFrame, pd.DataFrame]:
    return depot.lots_depot(_df, date_jour), depot.dossiers_actions(_df, date_jour)


XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

with onglet_ecartes:
    if depot is None:
        st.error("⚠️ Le fichier « depot.py » est absent. Déposez-le sur GitHub avec les autres fichiers "
                 "de l'application, puis redémarrez-la.")
    elif res is None:
        st.info("Chargez un export (panneau de gauche) pour préparer le dépôt des lots et voir les actions "
                "à mener sur les dossiers.")
    else:
        aujourdhui = date.today()
        lots_dep, dossiers_act = calculer_depot(df, cle_fichier, aujourdhui)

        # ---------------- Plages de dates : une par période (parties 1 et 2) ----------------
        st.subheader("📅 Plages de dates")
        st.markdown("Une plage par période, saisie **une seule fois** : elle s'applique au dépôt des lots et aux "
                    "actions sur les dossiers (un dossier suit la période et la date urgente de son lot). Les "
                    "dates portent sur la **date de réalisation urgente du lot**. Une période sans dates est "
                    "affichée en entier.")
        with st.form("form_plages_depot", border=True):
            saisies = {}
            for periode in depot.PERIODES:
                cle_p = regles.normaliser(periode).replace(" ", "_")
                st.markdown(f"**{periode}**")
                c1, c2 = st.columns(2)
                saisies[periode] = (
                    c1.date_input(f"{periode} — du", value=None, format="DD/MM/YYYY", key=f"debut_{cle_p}"),
                    c2.date_input(f"{periode} — au (inclus)", value=None, format="DD/MM/YYYY", key=f"fin_{cle_p}"))
            cherche_p = st.form_submit_button("🔍 Rechercher", type="primary")
        if cherche_p:
            erreurs, nouvelles = [], {}
            for periode, (d1, d2) in saisies.items():
                if d1 is None and d2 is None:
                    nouvelles[periode] = None                       # toutes les dates de la période
                elif d1 is None or d2 is None:
                    erreurs.append(f"{periode} : indiquez une date de début et une date de fin, ou videz les deux.")
                elif d1 > d2:
                    erreurs.append(f"{periode} : la date de début doit être avant la date de fin.")
                else:
                    nouvelles[periode] = (d1, d2)
            if erreurs:
                st.error(" ".join(erreurs))
            else:
                st.session_state["plages_depot"] = nouvelles
        plages = st.session_state.get("plages_depot", {p: None for p in depot.PERIODES})
        filtre_actif = any(v is not None for v in plages.values())

        def texte_plage(p) -> str:
            v = plages.get(p)
            return f"du {v[0]:%d/%m/%Y} au {v[1]:%d/%m/%Y}" if v else "toutes dates"

        def suffixe(p=None) -> str:
            vals = [plages.get(p)] if p else [v for v in plages.values() if v]
            if not vals or vals[0] is None:
                return f"{date_export:%Y-%m-%d}"
            return "_".join(f"{v[0]:%Y-%m-%d}_au_{v[1]:%Y-%m-%d}" for v in vals)

        if filtre_actif:
            st.info("📅 Plages appliquées — " + " ; ".join(f"**{p}** : {texte_plage(p)}" for p in depot.PERIODES)
                    + ". Pour tout afficher, videz les dates puis cliquez sur Rechercher.")

        # ---------------- 1. Dépôt des lots ----------------
        st.subheader("1. Dépôt des lots")
        st.markdown(
            "Lots aux étapes « Lot traité », « En cours de contrôle », « En demande de coordonnées », "
            "« En cours de constitution » et « Lot restitué ». La **date de réalisation urgente** d'un lot est "
            "sa date réelle de réalisation la plus ancienne dont le délai de 12 mois n'est pas encore dépassé "
            f"au {date_fr(aujourdhui)}. **Période 4** : date réelle d'engagement jusqu'au 31/12/2021 ; "
            "**Période 5** : après.")
        if lots_dep.empty:
            st.success("Aucun lot à ces étapes dans cet export.")
        else:
            inconnus = int((lots_dep["periode"] == depot.PERIODE_INCONNUE).sum())
            if inconnus:
                st.warning(f"⚠️ {fr(inconnus)} lot(s) n'ont aucune date réelle d'engagement : ils ne sont "
                           "classés ni en Période 4 ni en Période 5.")
            colonnes_dates = {c: st.column_config.DateColumn(format="DD/MM/YYYY") for c in
                              ("Date de réalisation urgente du lot", "Échéance (+ 12 mois)",
                               "Date réelle d'engagement")}
            colonnes_dates["CUMAC MWhc TOTAL du lot"] = st.column_config.NumberColumn(format="%.3f")
            for periode in depot.PERIODES:
                tous = lots_dep[lots_dep["periode"] == periode]
                with st.container(border=True):
                    st.markdown(f"#### {periode}")
                    st.caption(f"{fr(len(tous))} lots, {fr(tous['nb_ops'].sum())} opérations au total.")
                    cle_p = regles.normaliser(periode).replace(" ", "_")   # « periode_4 » (sans accent)
                    if plages.get(periode):
                        trouves = depot.filtrer_lots(lots_dep, periode, *plages[periode])
                    else:
                        trouves = tous.reset_index(drop=True)
                    titre_plage = texte_plage(periode)
                    if not plages.get(periode):
                        titre_plage = f"({titre_plage})"
                    if trouves.empty:
                        st.info(f"Aucun lot de la {periode} avec une date de réalisation urgente {titre_plage}.")
                        continue
                    st.markdown(f"**{fr(len(trouves))} lots** {titre_plage} — "
                                f"{fr(trouves['nb_ops'].sum())} opérations, "
                                f"{fr(round(trouves['volume'].sum()))} MWhc cumac")
                    vue = depot.tableau_lots(trouves)
                    st.dataframe(vue.iloc[:, :5], hide_index=True, width="stretch",
                                 height=min(38 * (len(vue) + 1), 420), column_config=colonnes_dates)
                    depasses = int((trouves["statut_delai"] == depot.DELAI_DEPASSE).sum())
                    if depasses:
                        st.warning(f"⚠️ {fr(depasses)} lot(s) : délai de 12 mois dépassé pour toutes leurs "
                                   "opérations (la date la plus ancienne est affichée).")
                    st.download_button(
                        f"⬇️ Exporter ces {fr(len(trouves))} lots (Excel)", key=f"export_{cle_p}",
                        data=exports.excel_tableau({periode: vue}), mime=XLSX,
                        file_name=f"Depot_{cle_p}_{suffixe(periode)}.xlsx",
                        help="Les 5 colonnes affichées, plus l'échéance, la fiche CEE et la date "
                             "d'engagement de chaque lot.")
            st.caption("Volume : somme de la colonne J « CUMAC MWhc TOTAL » des opérations du lot qui ont une "
                       "date réelle de réalisation. Nombre d'opérations : toutes les lignes du lot.")

        # ---------------- 2. Actions sur les dossiers ----------------
        st.subheader("2. Actions sur les dossiers")
        st.markdown("Regroupement par **N° dossier et Fiche CEE** (opérations abandonnées exclues). "
                    "Un même dossier peut relever de plusieurs critères. Un dossier suit la **période** et la "
                    "**date de réalisation urgente de son lot** (mêmes règles qu'au point 1) : il est retenu si "
                    "l'un de ses lots est dans la plage de sa période.")

        # Mêmes plages que la partie 1 : chaque dossier suit la période et la date urgente de son lot
        plage_d = filtre_actif
        sans_lot = int(dossiers_act["date_urgente_lot"].isna().sum()) if len(dossiers_act) else 0
        if filtre_actif:
            dossiers_act = depot.filtrer_dossiers(df, dossiers_act, aujourdhui, plages)
            st.caption(f"Plages appliquées ({'; '.join(f'{p} : {texte_plage(p)}' for p in depot.PERIODES)}) : "
                       f"**{fr(len(dossiers_act))}** dossiers. Les {fr(sans_lot)} dossiers sans lot sont écartés.")
        else:
            st.caption(f"Toutes dates : tous les dossiers sont affichés, y compris {fr(sans_lot)} dossiers sans lot.")
        comptes = {cle: int(dossiers_act[cle].sum()) if len(dossiers_act) else 0 for cle, *_ in depot.CRITERES}
        icones = {depot.SUPERVISER: "👀", depot.INCOMPLET: "📝", depot.A_SCINDER: "✂️",
                  depot.PIECE_NC: "📄", depot.OPERATION_NC: "❌"}
        courts = {depot.SUPERVISER: "À superviser", depot.INCOMPLET: "Incomplets",
                  depot.A_SCINDER: "À scinder", depot.PIECE_NC: "Pièce non conforme",
                  depot.OPERATION_NC: "Opé. non conforme"}
        cartes = st.columns(5)
        for carte, (cle, libelle, _action) in zip(cartes, depot.CRITERES):
            carte.metric(courts[cle], fr(comptes[cle]), border=True, help=libelle)

        choix_critere = st.selectbox(
            "Critère à afficher", [None] + [c for c, *_ in depot.CRITERES],
            format_func=lambda c: (f"Tous les dossiers avec une action ({fr(len(dossiers_act))})" if c is None
                                   else f"{icones[c]} {dict((k, l) for k, l, _ in depot.CRITERES)[c]} "
                                        f"({fr(comptes[c])})"),
            key=f"critere_dossiers_{plages}")   # menu recréé quand la plage change (comptes à jour)
        liste = depot.liste_critere(dossiers_act, choix_critere)
        if liste.empty:
            st.success("Aucun dossier pour ce critère. 🎉")
        else:
            vue = depot.tableau_dossiers(liste)
            st.dataframe(vue, hide_index=True, width="stretch", height=min(38 * (len(vue) + 1), 460),
                         column_config={c: st.column_config.DateColumn(format="DD/MM/YYYY") for c in
                                        ("Date de réalisation urgente du lot",
                                         "Date réelle de réalisation la plus ancienne", "Échéance (+ 12 mois)")})
            st.caption("Les dates urgentes les plus proches sont en haut. Un dossier est « à scinder par le service "
                       "contrôle » s'il est incomplet et que son Statut AH est « Original reçu » ou « Attente "
                       "original ».")
            nom_liste = "Tous_les_dossiers" if choix_critere is None else courts[choix_critere].split(" (")[0]
            g, d = st.columns(2)
            g.download_button(f"⬇️ Exporter cette liste ({fr(len(vue))} lignes, Excel)", key="export_dossiers",
                              data=exports.excel_tableau({nom_liste[:31]: vue}), mime=XLSX, type="primary",
                              width="stretch",
                              file_name=f"Actions_{regles.normaliser(nom_liste).replace(' ', '_')}_{suffixe()}.xlsx")
        if len(dossiers_act):
            onglets_actions = {courts[c][:31]: depot.tableau_dossiers(depot.liste_critere(dossiers_act, c))
                               for c, *_ in depot.CRITERES}
            (d if not liste.empty else st).download_button(
                "⬇️ Exporter toutes les listes (un onglet par critère)", key="export_toutes_listes",
                data=exports.excel_tableau({"Tous les dossiers": depot.tableau_dossiers(dossiers_act),
                                            **onglets_actions}),
                mime=XLSX, width="stretch",
                file_name=f"Actions_sur_les_dossiers_{suffixe()}.xlsx")

        # ---------------- 3. Opérations écartées (2 motifs) ----------------
        st.subheader("3. Opérations écartées de la création des lots")
        motifs_gardes = [regles.MOTIF_DELAI, regles.MOTIF_SANS_OBJET]
        ec = res["ecartes"][res["ecartes"]["motif"].isin(motifs_gardes)]
        st.markdown("Opérations **Eligible** sans lot (NEANT) qui ne peuvent pas être intégrées pour l'un de ces "
                    "deux motifs : « " + " » et « ".join(motifs_gardes) + " ».")
        if ec.empty:
            st.success("Aucune opération écartée pour ces deux motifs. 🎉")
        else:
            c = st.columns(2)
            for col, motif in zip(c, motifs_gardes):
                sous = ec[ec["motif"] == motif]
                col.metric(motif, fr(sous["nb_ops"].sum()), border=True,
                           help=f"{fr(sous['dossier'].nunique())} dossiers concernés.")
            choix_motif = st.selectbox("Motif à afficher", [None] + motifs_gardes, key="motif_ecartes",
                                       format_func=lambda m: "Les deux motifs" if m is None else m)
            vue_ec = ec if choix_motif is None else ec[ec["motif"] == choix_motif]
            st.dataframe(vue_ec, hide_index=True, width="stretch", height=min(38 * (len(vue_ec) + 1), 420),
                         column_config={"dossier": "N° dossier", "fiche": "Fiche CEE", "dcts": "DCTS",
                                        "motif": "Motif", "nb_ops": st.column_config.NumberColumn(
                                            "Opérations", format="%d")})
            export_ec = vue_ec.rename(columns={"dossier": "N° dossier", "fiche": "Fiche CEE",
                                               "dcts": "DCTS", "motif": "Motif", "nb_ops": "Opérations"})
            export_ec.insert(0, "Date de l'export", date_fr(date_export))
            st.download_button(
                "⬇️ Télécharger ces opérations écartées (Excel)", key="export_ecartes",
                data=exports.excel_tableau({"Opérations écartées": export_ec}), mime=XLSX, width="stretch",
                file_name=f"Operations_ecartees_{date_export:%Y-%m-%d}.xlsx")


# ============================================================================
# 6 bis. ONGLET « PLANNING » (charge de travail de la semaine)
# ============================================================================

with onglet_planning:
    if planning is None:
        st.error("⚠️ Le fichier « planning.py » est absent. Déposez-le sur GitHub avec les autres "
                 "fichiers de l'application, puis redémarrez-la.")
    elif res is None:
        st.info("Chargez un export (panneau de gauche) pour voir la charge de travail de la semaine.")
    else:
        ICONES = {planning.PRIORITAIRE: "🔴 Prioritaire (échéance proche)", planning.DEPASSE: "🟠 Délai dépassé",
                  planning.A_PLANIFIER: "🟡 À planifier cette semaine", planning.DANS_DELAIS: "🟢 Dans les délais"}
        COULEURS_PRIORITE = {planning.PRIORITAIRE: "#B91C1C", planning.DEPASSE: "#C2410C",
                             planning.A_PLANIFIER: "#E08A00", planning.DANS_DELAIS: "#8A9BB0"}

        st.markdown(f"Charge de travail de l'équipe d'après l'export du **{date_fr(date_export)}**. "
                    "Chaque lot est classé par priorité : les lots **au planning de la semaine** sont ceux "
                    "dont l'échéance est proche, dont le délai est dépassé ou le sera dans la semaine.")

        # ---------------- Réglages des délais ----------------
        defaut = planning.Reglages()
        sauves_planning = stockage.charger_parametres().get("planning", {})
        with st.expander("⚙️ Modifier les délais"):
            c = st.columns(4)
            def reglage(col, champ, libelle, unite, aide):
                return col.number_input(f"{libelle} ({unite})", min_value=1, max_value=52, step=1,
                                        value=int(sauves_planning.get(champ, getattr(defaut, champ))),
                                        key=f"planning_{champ}", help=aide)
            sem_coord = reglage(c[0], "semaines_coordonnees", "Passage en demande de coordonnées", "semaines",
                                "Délai maximum entre la date de création du lot et la date de l'export, "
                                "pour un lot « En cours de constitution ».")
            sem_envoi = reglage(c[1], "semaines_envoi", "Envoi du lot", "semaines",
                                "Délai maximum entre la date de création du lot et la date de l'export, "
                                "pour un lot « En demande de coordonnées ».")
            sem_trait = reglage(c[2], "semaines_traitement", "Traitement du lot restitué", "semaines",
                                "Délai maximum entre la date de retour du lot et la date de l'export, "
                                "pour un lot « Lot restitué ».")
            mois_prio = reglage(c[3], "mois_priorite", "Échéance proche", "mois",
                                "Un lot est prioritaire si sa date réelle de réalisation la plus ancienne "
                                "+ 12 mois tombe dans ce nombre de mois ou moins.")
            choisis = {"semaines_coordonnees": sem_coord, "semaines_envoi": sem_envoi,
                       "semaines_traitement": sem_trait, "mois_priorite": mois_prio}
            if st.button("💾 Enregistrer ces délais", key="planning_enregistrer",
                         help="Ces délais seront repris à la prochaine ouverture de l'application."):
                try:
                    stockage.enregistrer_parametres({"planning": choisis})
                    st.toast("Délais enregistrés.", icon="✅")
                except Exception as e:
                    st.error(f"Les délais n'ont pas pu être enregistrés. (Détail : {e})")
            st.caption("Un lot « approche » de son délai quand il lui reste 7 jours ou moins.")

        r_plan = planning.Reglages(sem_coord, sem_envoi, sem_trait, mois_prio)
        charge = calculer_planning(df, cle_fichier, date_export, date.today(),
                                   (sem_coord, sem_envoi, sem_trait, mois_prio))
        delais = {"coordonnees": sem_coord, "envoi": sem_envoi, "traitement": sem_trait}

        # ---------------- Les 6 indicateurs ----------------
        st.subheader("Charge de la semaine")
        cartes = st.columns(3)
        noms_courts = {"coordonnees": "Lots à passer en demande de coordonnées", "envoi": "Lots à envoyer",
                       "traitement": "Lots à traiter"}
        for i, (cle, *_reste) in enumerate(planning.ACTIVITES):
            t = charge[cle]
            au_planning = t.loc[t["au_planning"].astype(bool)]   # masque booléen (sûr même vide)
            cartes[i].metric(noms_courts[cle], fr(len(au_planning)), border=True,
                             help=f"Lots au planning de la semaine. Délai : {delais[cle]} semaines.")
            cartes[i].caption(f"au planning, sur **{fr(len(t))}** lots · {fr(au_planning['nb_ops'].sum())} "
                              f"opérations au planning, {fr(t['nb_ops'].sum())} en tout")
        cartes = st.columns(3)
        cartes[0].metric("Dossiers à relancer sans AH", fr(len(charge["ah"])), border=True,
                         help="Dossiers avec au moins une opération au Statut AH « Attente AH ».")
        cartes[0].caption(f"{fr(charge['ah']['nb_ops'].sum())} opérations en attente d'AH")
        cartes[1].metric("Opérations non satisfaisantes à relancer", fr(len(charge["ko"])), border=True,
                         help="Opérations au Statut du contrôle « Contrôlé KO sur site ».")
        cartes[1].caption(f"dans {fr(charge['ko']['dossier'].nunique())} dossiers")
        cartes[2].metric("Lots à créer", fr(len(res["lots"])), border=True,
                         help="Nombre de nouveaux lots calculé dans l'onglet « Création des lots ».")
        cartes[2].caption(f"{fr(res['lots']['nb_ops'].sum())} opérations à intégrer dans ces lots")

        # ---------------- Graphique : lots par priorité ----------------
        fig = go.Figure()
        titres = [noms_courts[cle] for cle, *_ in planning.ACTIVITES][::-1]
        for prio in planning.PRIORITES:
            valeurs = [int((charge[cle]["priorite"] == prio).sum()) for cle, *_ in planning.ACTIVITES][::-1]
            fig.add_bar(y=titres, x=valeurs, name=ICONES[prio][2:], orientation="h",
                        marker_color=COULEURS_PRIORITE[prio],
                        text=[v if v else "" for v in valeurs], textposition="inside",
                        hovertemplate="%{y} — " + ICONES[prio][2:] + " : %{x} lot(s)<extra></extra>")
        fig.update_layout(barmode="stack", height=260, margin=dict(l=0, r=0, t=10, b=0), font=dict(size=14),
                          legend=dict(orientation="h", y=-0.25, traceorder="normal"), plot_bgcolor="white",
                          xaxis=dict(title="Nombre de lots", gridcolor="#E5E9F0"))
        st.plotly_chart(fig, width="stretch")

        # ---------------- Export complet ----------------
        resume = pd.DataFrame(
            [[noms_courts[cle], int(charge[cle]["au_planning"].sum()), len(charge[cle]),
              int(charge[cle]["nb_ops"].sum()), f"{delais[cle]} semaines"] for cle, *_ in planning.ACTIVITES]
            + [["Dossiers à relancer sans AH", len(charge["ah"]), len(charge["ah"]),
                int(charge["ah"]["nb_ops"].sum()), ""],
               ["Opérations non satisfaisantes à relancer", len(charge["ko"]), len(charge["ko"]),
                len(charge["ko"]), ""],
               ["Lots à créer", len(res["lots"]), len(res["lots"]), int(res["lots"]["nb_ops"].sum()), ""]],
            columns=["Activité", "Au planning de la semaine", "Total", "Opérations", "Délai"])
        onglets_planning = {"Charge de la semaine": resume,
                            "À passer en coordonnées": planning.tableau_lots(charge["coordonnees"], "coordonnees"),
                            "À envoyer": planning.tableau_lots(charge["envoi"], "envoi"),
                            "À traiter": planning.tableau_lots(charge["traitement"], "traitement"),
                            "Dossiers sans AH": planning.tableau_ah(charge["ah"]),
                            "Opérations KO": planning.tableau_ko(charge["ko"])}
        st.download_button("⬇️ Télécharger le planning complet (Excel)", type="primary",
                           data=exports.excel_tableau(onglets_planning),
                           file_name=f"Planning_{date_export:%Y-%m-%d}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           help="Un onglet par activité : tous les lots, triés par priorité, avec le nombre "
                                "d'opérations.")

        # ---------------- PDF du planning et archive des chiffres ----------------
        resume_jour = planning.resume(charge, len(res["lots"]), int(res["lots"]["nb_ops"].sum()),
                                      date_export, r_plan)
        g, d = st.columns(2)
        if planning_pdf is None:
            g.caption("PDF du planning indisponible : déposez « planning_pdf.py » sur GitHub et vérifiez "
                      "« requirements.txt » (matplotlib, reportlab).")
        else:
            try:
                pdf_planning = preparer_pdf_planning(
                    charge, f"{cle_fichier}_{date_export}_{date.today()}_{sem_coord}_{sem_envoi}_{sem_trait}_"
                            f"{mois_prio}_{len(res['lots'])}", resume_jour, "")
                g.download_button("⬇️ Télécharger le planning en PDF", data=pdf_planning, width="stretch",
                                  file_name=f"Planning_S{resume_jour['semaine_export']}_{date_export:%Y-%m-%d}.pdf",
                                  mime="application/pdf",
                                  help="Les 6 chiffres, le graphique et les lots au planning de la semaine. "
                                       "Ce PDF est aussi joint au mail de l'onglet « Rapport hebdomadaire ».")
            except Exception as e:
                g.error(f"Le PDF du planning n'a pas pu être créé : {e}")
        try:
            archive_p = stockage.charger_archive()["planning"]
        except Exception:
            archive_p = pd.DataFrame(columns=["date_export"])
        deja_p = archive_p[archive_p["date_export"] == date_export.isoformat()]
        if d.button(("🔄 Remplacer les chiffres archivés du planning" if len(deja_p)
                     else "🗄️ Archiver les chiffres du planning"), width="stretch", key="planning_archiver",
                    help="Une ligne par date d'export, pour suivre la charge d'une semaine à l'autre. "
                         "Les chiffres sont aussi archivés automatiquement avec le bouton « Archiver les "
                         "résultats » en haut de page."):
            try:
                remplace = stockage.archiver_planning(resume_jour)
                st.session_state["message_planning"] = (
                    f"Chiffres du planning du {date_fr(date_export)} "
                    + ("remplacés" if remplace else "archivés") + " ✅")
                st.rerun()
            except Exception as e:
                st.error(f"Les chiffres du planning n'ont pas pu être archivés : {e}. Réessayez dans un instant.")
        if "message_planning" in st.session_state:
            st.success(st.session_state.pop("message_planning"))
        elif len(deja_p):
            st.caption(f"🗄️ Chiffres du planning de cet export déjà archivés le {deja_p['date_archivage'].iloc[0]}. "
                       "Si vous avez changé les délais, utilisez « Remplacer » pour les mettre à jour.")

        # ---------------- Évolution de la charge (exports archivés) ----------------
        if len(archive_p) >= 2:
            st.subheader("Évolution de la charge")
            hist = archive_p.sort_values("date_export")
            x_p = pd.to_datetime(hist["date_export"]).dt.strftime("%d/%m/%Y")
            fig = go.Figure()
            for col, nom, coul, trait, marque in [
                    ("coordonnees_planning", "À passer en coordonnées (au planning)", COULEURS["apres"], "solid", "circle"),
                    ("envoi_planning", "À envoyer (au planning)", COULEURS["objectif"], "solid", "circle"),
                    ("traitement_planning", "À traiter (au planning)", "#2E7D32", "solid", "circle"),
                    ("ah_dossiers", "Dossiers à relancer sans AH", "#7C3AED", "dash", "square"),
                    ("ko_ops", "Opé. non satisfaisantes", "#B91C1C", "dash", "diamond"),
                    ("lots_a_creer", "Lots à créer", "#4A5568", "dot", "triangle-up")]:
                fig.add_scatter(x=x_p, y=hist[col].astype(float), name=nom, mode="lines+markers",
                                line=dict(color=coul, width=3, dash=trait), marker=dict(size=9, symbol=marque),
                                hovertemplate="%{x} — " + nom + " : %{y}<extra></extra>")
            fig.update_layout(height=340, margin=dict(l=0, r=0, t=10, b=0), font=dict(size=14),
                              legend=dict(orientation="h", y=-0.2), plot_bgcolor="white",
                              xaxis=dict(type="category"),
                              yaxis=dict(gridcolor="#E5E9F0", rangemode="tozero"))
            st.plotly_chart(fig, width="stretch")
            st.caption("Une valeur par export dont les chiffres du planning ont été archivés.")

        # ---------------- Détail des trois activités sur les lots ----------------
        for cle, titre, etape, _col, libelle_date, _champ in planning.ACTIVITES:
            t = charge[cle]
            st.subheader(titre)
            if t.empty:
                st.success(f"Aucun lot à l'étape « {etape} » dans cet export. 🎉")
                continue
            compte = t["priorite"].value_counts()
            st.markdown(
                f"**{fr(len(t))}** lots à l'étape « {etape} » ({fr(t['nb_ops'].sum())} opérations). "
                f"Délai : **{delais[cle]} semaines** après la {libelle_date.lower()}. "
                + " · ".join(f"{ICONES[p]} : **{int(compte.get(p, 0))}**" for p in planning.PRIORITES))
            vue = planning.tableau_lots(t, cle)
            vue["Priorité"] = t["priorite"].map(ICONES).values
            st.dataframe(vue.drop(columns=["Au planning de la semaine"]), hide_index=True, width="stretch",
                         height=min(38 * (len(vue) + 1), 420),
                         column_config={c: st.column_config.DateColumn(format="DD/MM/YYYY") for c in
                                        (libelle_date, "Date réelle de réalisation la plus ancienne",
                                         "Échéance (+ 12 mois)")})
            st.download_button(f"⬇️ Exporter ces {fr(len(t))} lots (Excel)", key=f"planning_export_{cle}",
                               data=exports.excel_tableau({titre[:31]: planning.tableau_lots(t, cle)}),
                               file_name=f"{titre.replace(' ', '_')}_{date_export:%Y-%m-%d}.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

        # ---------------- Dossiers à relancer sans AH ----------------
        st.subheader("Dossiers à relancer sans AH")
        if charge["ah"].empty:
            st.success("Aucun dossier au Statut AH « Attente AH ». 🎉")
        else:
            st.markdown(f"**{fr(len(charge['ah']))}** dossiers ont au moins une opération au Statut AH "
                        f"« Attente AH » ({fr(charge['ah']['nb_ops'].sum())} opérations). "
                        "Les échéances les plus proches sont en haut.")
            vue = planning.tableau_ah(charge["ah"])
            st.dataframe(vue, hide_index=True, width="stretch", height=min(38 * (len(vue) + 1), 420),
                         column_config={c: st.column_config.DateColumn(format="DD/MM/YYYY") for c in
                                        ("Date réelle de réalisation la plus ancienne du lot",
                                         "Échéance (+ 12 mois)")})
            st.download_button(f"⬇️ Exporter ces {fr(len(vue))} dossiers (Excel)", key="planning_export_ah",
                               data=exports.excel_tableau({"Dossiers sans AH": vue}),
                               file_name=f"Dossiers_a_relancer_sans_AH_{date_export:%Y-%m-%d}.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

        # ---------------- Opérations non satisfaisantes ----------------
        st.subheader("Opérations non satisfaisantes à relancer")
        if charge["ko"].empty:
            st.success("Aucune opération au Statut du contrôle « Contrôlé KO sur site ». 🎉")
        else:
            st.markdown(f"**{fr(len(charge['ko']))}** opérations au Statut du contrôle « Contrôlé KO sur "
                        f"site », dans {fr(charge['ko']['dossier'].nunique())} dossiers.")
            vue = planning.tableau_ko(charge["ko"])
            st.dataframe(vue, hide_index=True, width="stretch", height=min(38 * (len(vue) + 1), 420),
                         column_config={c: st.column_config.DateColumn(format="DD/MM/YYYY") for c in
                                        ("Date réelle de réalisation",
                                         "Date réelle de réalisation la plus ancienne du lot",
                                         "Échéance (+ 12 mois)")})
            st.download_button(f"⬇️ Exporter ces {fr(len(vue))} opérations (Excel)", key="planning_export_ko",
                               data=exports.excel_tableau({"Opérations KO": vue}),
                               file_name=f"Operations_non_satisfaisantes_{date_export:%Y-%m-%d}.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ============================================================================
# 7. ONGLET « HISTORIQUE »
# ============================================================================

LIBELLES = {t: dict(cols) for t, (_, cols) in stockage.TABLES.items()}


def valeur(ligne, colonne) -> str:
    """Nombre formaté, ou « — » si l'indicateur n'existait pas encore lors de l'archivage."""
    v = ligne.get(colonne)
    return "—" if v is None or pd.isna(v) else fr(v)


def couper(texte: str, largeur: int = 14) -> str:
    """Coupe un libellé long sur plusieurs lignes (axes des graphiques)."""
    lignes, courante = [], ""
    for mot in str(texte).split():
        if courante and len(courante) + 1 + len(mot) > largeur:
            lignes.append(courante)
            courante = mot
        else:
            courante = f"{courante} {mot}".strip()
    return "<br>".join(lignes + [courante])


def tableau_categories(ligne: dict) -> pd.DataFrame:
    """Lots et opérations : avec / sans date réelle de réalisation, total, et catégorie audit."""
    def somme(prefixe, cols):
        vals = [ligne.get(prefixe + c) for c in cols]
        return "—" if any(v is None or pd.isna(v) for v in vals) else fr(sum(int(v) for v in vals))

    lignes_t = [
        ("Lots en création (constitution + coordonnées)", ["lots_en_constitution", "lots_demande_coordonnees"]),
        ("   dont en cours de constitution", ["lots_en_constitution"]),
        ("   dont en demande de coordonnées", ["lots_demande_coordonnees"]),
        ("Opérations en création", ["ops_en_creation"]),
        ("Lots en cours de contrôle", ["lots_en_controle"]),
        ("   dont envoyés depuis plus de 5 semaines", ["lots_controle_plus_5_sem"]),
        ("Opérations en cours de contrôle", ["ops_en_controle"]),
        ("   dont depuis plus de 5 semaines", ["ops_controle_plus_5_sem"]),
        ("Lots restitués à traiter", ["lots_restitues"]),
        ("Opérations restituées à traiter", ["ops_restitues"]),
        ("Opérations éligibles", ["ops_eligibles"]),
        ("   dont intégrables dans un lot (délai > 2 mois)", ["ops_integrables_delai_2_mois"]),
    ]
    return pd.DataFrame(
        [[lib, somme("ad_", c), somme("sd_", c), somme("", c), somme("audit_", c)] for lib, c in lignes_t],
        columns=["Indicateur", "Avec date réelle", "Sans date réelle", "Total (hors audit)", AUDIT])


PALETTE_ETAPES = ["#1F5FAD", "#6A9BD8", "#E08A00", "#2E7D32", "#8A9BB0", "#7C3AED", "#0E7490", "#B45309"]


# Styles du schéma de flux (chaîne simple : pas d'accolades à doubler)
CSS_FLUX = """
<style>
.fx-zone { container-type: inline-size; }
.fx-carte { background: linear-gradient(135deg, #F8FAFD 0%, #EEF3FA 100%); border: 1px solid #E2E8F0;
  border-radius: 20px; padding: 20px 18px 18px; margin-bottom: 8px;
  font-variant-numeric: tabular-nums; }
.fx-entete { display: flex; justify-content: space-between; align-items: baseline; flex-wrap: wrap;
  gap: 6px; margin: 0 4px 16px; }
.fx-entete-titre { font-size: 15px; font-weight: 700; color: #1A202C; }
.fx-entete-jour { font-size: 13px; color: #4A5568; }
.fx-schema { display: flex; align-items: flex-start; justify-content: center; }

/* Étapes (carrés arrondis) */
.fx-etape { flex: 0 0 184px; display: flex; flex-direction: column; align-items: center; text-align: center; }
.fx-carre { width: 184px; min-height: 190px; box-sizing: border-box; border-radius: 18px;
  background: #FFFFFF; border: 2px solid var(--c); border-top-width: 8px;
  box-shadow: 0 10px 24px var(--ombre); padding: 12px 14px 12px;
  display: flex; flex-direction: column; align-items: center; }
.fx-nom { font-size: 12px; font-weight: 700; letter-spacing: .6px; text-transform: uppercase;
  color: var(--texte); line-height: 1.25; min-height: 30px; display: flex; align-items: center; gap: 6px; }
.fx-grand { font-size: 40px; font-weight: 800; color: #1A202C; line-height: 1.05; margin-top: 4px;
  letter-spacing: -.5px; }
.fx-unite { font-size: 13px; color: #4A5568; margin-bottom: 8px; }
.fx-stats { width: 100%; border-top: 1px solid #E2E8F0; padding-top: 8px; display: grid; gap: 3px; }
.fx-stat { display: flex; justify-content: space-between; font-size: 13px; color: #4A5568; }
.fx-stat b { color: #1A202C; font-weight: 700; }
.fx-detail { margin-top: 8px; font-size: 12.5px; color: #4A5568; line-height: 1.3; max-width: 184px; }
.fx-alerte { margin-top: 6px; font-size: 12.5px; font-weight: 700; color: #9A3412; background: #FFF4E5;
  border: 1px solid #F6C48A; border-radius: 999px; padding: 2px 10px; }

/* Flux (flèches animées) */
.fx-flux { flex: 1 1 112px; min-width: 100px; max-width: 150px; height: 190px; position: relative;
  display: flex; align-items: center; justify-content: center; }
.fx-badge { position: absolute; bottom: calc(50% + 14px); left: 50%; transform: translateX(-50%);
  background: #FFFFFF; border-radius: 12px; padding: 6px 10px; text-align: center; white-space: nowrap;
  box-shadow: 0 4px 14px rgba(26, 32, 44, .10); border: 1px solid #E2E8F0; }
.fx-badge-titre { font-size: 11px; font-weight: 700; color: #4A5568; text-transform: uppercase;
  letter-spacing: .6px; }
.fx-badge-chiffre { font-size: 18px; font-weight: 800; color: #1A202C; line-height: 1.2; }
.fx-badge-ops { font-size: 12px; color: #4A5568; line-height: 1.35; }
.fx-trait { stroke-dasharray: 7 6; animation: fx-defile 0.9s linear infinite; }
@keyframes fx-defile { to { stroke-dashoffset: -26; } }
@media (prefers-reduced-motion: reduce) { .fx-trait { animation: none; } }
.fx-v { display: none; }

/* Catégorie « Rénovation globale audit » (suivie à part) */
.fx-audit { margin-top: 18px; border: 2px solid #7C3AED; border-left-width: 8px; border-radius: 14px;
  background: #F6F1FF; padding: 12px 16px; display: flex; flex-wrap: wrap; gap: 10px 24px; align-items: center; }
.fx-audit-titre { flex: 1 1 220px; font-size: 13px; font-weight: 700; color: #5B21B6; text-transform: uppercase;
  letter-spacing: .5px; line-height: 1.3; }
.fx-audit-titre span { display: block; font-size: 12.5px; font-weight: 400; color: #4A5568;
  text-transform: none; letter-spacing: 0; }
.fx-audit-blocs { flex: 3 1 420px; display: grid; grid-template-columns: repeat(auto-fit, minmax(130px, 1fr)); gap: 10px; }
.fx-audit-bloc { background: #FFFFFF; border: 1px solid #DDD0FB; border-radius: 10px; padding: 8px 10px;
  text-align: center; font-size: 12.5px; color: #4A5568; line-height: 1.35; }
.fx-audit-bloc b { display: block; font-size: 17px; color: #1A202C; }
.fx-audit-bloc i { font-style: normal; color: #5B21B6; font-weight: 600; }

/* Zone étroite (tablette, mobile) : schéma de haut en bas */
@container (max-width: 900px) {
  .fx-schema { flex-direction: column; align-items: center; }
  .fx-flux { flex: 0 0 auto; height: auto; max-width: none; flex-direction: column; padding: 10px 0; }
  .fx-badge { position: static; transform: none; margin-bottom: 6px; }
  .fx-h { display: none; }
  .fx-v { display: block; }
}
</style>
"""

ETAPES_SCHEMA = {  # couleur principale, fond, ombre, couleur du titre
    "creation": ("#1F5FAD", "#E6EEFA", "rgba(31, 95, 173, .16)", "#1A4C8B"),
    "controle": ("#D97706", "#FDF0DC", "rgba(217, 119, 6, .16)", "#92400E"),
    "traiter": ("#2E7D32", "#E3F2E4", "rgba(46, 125, 50, .16)", "#1B5E20"),
}


def schema_flux(ligne: dict, jour_ref: str) -> str:
    """
    Schéma du flux du contrôle (HTML) : 3 carrés = stocks de lots (lots, opérations,
    volume CUMAC), flèches animées = flux de la période. De gauche à droite sur ordinateur,
    de haut en bas sur mobile.
      Lots créés → [Lots en création] → Lots envoyés → [En cours de contrôle]
                 → Lots restitués → [Lots à traiter]
    Volume = somme de la colonne J (MWhc), hors lignes sans date réelle de réalisation.
    """
    prefixe, periode = periode_flux(ligne)

    def nb(col):
        return valeur(ligne, col)

    def fleche(n, titre, icone, cle, de, vers):
        """Badge (lots, opérations, volume) posé sur une flèche dégradée et animée."""
        c1, c2 = ETAPES_SCHEMA[de][0] if de else "#94A3B8", ETAPES_SCHEMA[vers][0]
        return (
            f'<div class="fx-flux">'
            f'<div class="fx-badge"><div class="fx-badge-titre">{icone} {titre}</div>'
            f'<div class="fx-badge-chiffre">{nb(f"{prefixe}lots_{cle}")} lots</div>'
            f'<div class="fx-badge-ops">{nb(f"{prefixe}ops_{cle}")} opé.<br>'
            f'{nb(f"{prefixe}vol_{cle}")} MWhc</div></div>'
            # flèche horizontale
            f'<svg class="fx-h" width="100%" height="28" viewBox="0 0 130 28" preserveAspectRatio="none" aria-hidden="true">'
            f'<defs><linearGradient id="fxg{n}" gradientUnits="userSpaceOnUse" x1="4" y1="14" x2="112" y2="14">'
            f'<stop offset="0" stop-color="{c1}"/>'
            f'<stop offset="1" stop-color="{c2}"/></linearGradient></defs>'
            f'<line class="fx-trait" x1="4" y1="14" x2="112" y2="14" stroke="url(#fxg{n})" stroke-width="5" stroke-linecap="round"/>'
            f'<path d="M110 4 L127 14 L110 24 Z" fill="{c2}"/></svg>'
            # flèche verticale (mobile)
            f'<svg class="fx-v" width="28" height="64" viewBox="0 0 28 64" aria-hidden="true">'
            f'<defs><linearGradient id="fxv{n}" gradientUnits="userSpaceOnUse" x1="14" y1="2" x2="14" y2="48">'
            f'<stop offset="0" stop-color="{c1}"/>'
            f'<stop offset="1" stop-color="{c2}"/></linearGradient></defs>'
            f'<line class="fx-trait" x1="14" y1="2" x2="14" y2="48" stroke="url(#fxv{n})" stroke-width="5" stroke-linecap="round"/>'
            f'<path d="M4 46 L14 62 L24 46 Z" fill="{c2}"/></svg>'
            f'</div>')

    def carre(cle, icone, nom, lots, ops, vol, detail, extra=""):
        c, fond, ombre, texte = ETAPES_SCHEMA[cle]
        return (
            f'<div class="fx-etape" style="--c:{c};--fond:{fond};--ombre:{ombre};--texte:{texte}">'
            f'<div class="fx-carre" style="background:linear-gradient(180deg,{fond} 0%,#FFFFFF 70%)">'
            f'<div class="fx-nom"><span aria-hidden="true">{icone}</span>{nom}</div>'
            f'<div class="fx-grand">{lots}</div><div class="fx-unite">lots</div>'
            f'<div class="fx-stats">'
            f'<div class="fx-stat"><span>Opérations</span><b>{ops}</b></div>'
            f'<div class="fx-stat"><span>Volume</span><b>{vol} MWhc</b></div>'
            f'</div></div>'
            f'<div class="fx-detail">{detail}</div>{extra}</div>')

    lots_creation = "—"
    if not pd.isna(ligne.get("lots_en_constitution")) and not pd.isna(ligne.get("lots_demande_coordonnees")):
        lots_creation = fr(ligne["lots_en_constitution"] + ligne["lots_demande_coordonnees"])
    retard = ("" if pd.isna(ligne.get("lots_controle_plus_5_sem")) else
              f'<div class="fx-alerte">⏱️ {nb("lots_controle_plus_5_sem")} lots &gt; 5 semaines'
              f' · {nb("vol_controle_plus_5_sem")} MWhc</div>')

    # Bandeau « Rénovation globale audit » : stocks et activité de la période, comptés à part
    bandeau = ""
    if not pd.isna(ligne.get("audit_lots_en_controle")):
        lots_audit_creation = fr(ligne["audit_lots_en_constitution"] + ligne["audit_lots_demande_coordonnees"])

        def bloc(nom, lots, ops, cle=None, verbe=""):
            activite = (f'<br><i>{nb(f"{prefixe}audit_lots_{cle}")} {verbe} sur la période</i>' if cle else "")
            return (f'<div class="fx-audit-bloc">{nom}<b>{lots}</b>{ops}{activite}</div>')

        bandeau = (
            f'<div class="fx-audit" role="group" aria-label="{AUDIT}">'
            f'<div class="fx-audit-titre">🏠 {AUDIT}<span>Fiches BAR-TH-145 et BAR-TH-177 sans date réelle '
            f'de réalisation — suivies à part, non comptées dans les carrés ci-dessus</span></div>'
            f'<div class="fx-audit-blocs">'
            + bloc("En création", f"{lots_audit_creation} lots", f'{nb("audit_ops_en_creation")} opé.',
                   "creation", "créés")
            + bloc("En contrôle", f'{nb("audit_lots_en_controle")} lots', f'{nb("audit_ops_en_controle")} opé.',
                   "envoi", "envoyés")
            + bloc("À traiter", f'{nb("audit_lots_restitues")} lots', f'{nb("audit_ops_restitues")} opé.',
                   "retour", "restitués")
            + bloc("Éligibles", f'{nb("audit_ops_eligibles")} opé.', "sans lot")
            + '</div></div>')

    return CSS_FLUX.replace("\n", "") + (
        f'<div class="fx-zone"><div class="fx-carte" role="group" aria-label="Schéma du flux du contrôle">'
        f'<div class="fx-entete"><span class="fx-entete-titre">Stock de lots et activité</span>'
        f'<span class="fx-entete-jour">Flèches : activité <b>{periode}</b></span></div>'
        f'<div class="fx-schema">'
        + fleche(1, "Créés", "🆕", "creation", None, "creation")
        + carre("creation", "🧩", "Lots en création", lots_creation, nb("ops_en_creation"),
                nb("vol_en_creation"), "Constitution + demande de coordonnées")
        + fleche(2, "Envoyés", "📤", "envoi", "creation", "controle")
        + carre("controle", "🔍", "En cours de contrôle", nb("lots_en_controle"), nb("ops_en_controle"),
                nb("vol_en_controle"), "Chez les bureaux de contrôle", retard)
        + fleche(3, "Restitués", "📥", "retour", "controle", "traiter")
        + carre("traiter", "✅", "Lots à traiter", nb("lots_restitues"), nb("ops_restitues"),
                nb("vol_restitues"), "Étape « Lot restitué »")
        + '</div>' + bandeau + '</div></div>')


def graphique_etapes(etapes: pd.DataFrame) -> go.Figure:
    # La catégorie audit garde toujours la même couleur (violet, hachuré)
    autres = iter([c for c in PALETTE_ETAPES if c != COULEURS["audit"]] * 3)
    couleurs = [COULEURS["audit"] if e == AUDIT else next(autres) for e in etapes["etape"]]
    motifs = ["/" if e == AUDIT else "" for e in etapes["etape"]]
    fig = go.Figure(go.Pie(labels=etapes["etape"], values=etapes["nb_lots"], hole=0.35,
                           marker=dict(colors=couleurs, pattern=dict(shape=motifs),
                                       line=dict(color="white", width=2)),
                           textinfo="percent+value", sort=False,
                           hovertemplate="%{label} : %{value} lots (%{percent})<extra></extra>"))
    fig.update_layout(height=380, margin=dict(l=0, r=0, t=10, b=0), font=dict(size=14),
                      legend=dict(orientation="v"))
    return fig


def graphique_bureaux(bureaux: pd.DataFrame) -> go.Figure:
    fig = go.Figure()
    noms = [couper(b) for b in bureaux["bureau"]]
    bureaux = bureaux.assign(lots_audit=bureaux["lots_audit"].fillna(0))   # absent des anciennes archives
    for col, nom, coul, motif in [("lots_delai_ok", "Délai respecté (≤ 5 semaines)", COULEURS["apres"], ""),
                                  ("lots_plus_5_sem", "Plus de 5 semaines", "#C2410C", ""),
                                  ("lots_audit", AUDIT, COULEURS["audit"], "/")]:
        fig.add_bar(x=noms, y=bureaux[col], name=nom, marker_color=coul, marker_pattern_shape=motif,
                    text=[int(v) if v else "" for v in bureaux[col]], textposition="inside",
                    hovertemplate="%{x} — " + nom + " : %{y} lot(s)<extra></extra>")
    totaux = (bureaux["lots_delai_ok"].fillna(0) + bureaux["lots_plus_5_sem"].fillna(0)
              + bureaux["lots_audit"])
    fig.add_scatter(x=noms, y=totaux, mode="text", text=[f"<b>{int(t)}</b>" for t in totaux],
                    textposition="top center", showlegend=False, hoverinfo="skip")
    fig.update_layout(barmode="stack", height=380, margin=dict(l=0, r=0, t=20, b=0),
                      font=dict(size=14, color="#1A202C"), plot_bgcolor="white",
                      legend=dict(orientation="h", y=-0.25), yaxis_title="Lots en cours de contrôle",
                      xaxis=dict(tickangle=0, tickfont=dict(size=12, color="#1A202C")),
                      yaxis=dict(gridcolor="#E5E9F0", range=[0, max(totaux.max(), 1) * 1.25]))
    return fig


with onglet_historique:
    try:
        archive_h = stockage.charger_archive()
    except Exception as e:
        st.error(f"L'archive n'a pas pu être lue : {e}. Réessayez dans un instant.")
        archive_h = {t: pd.DataFrame(columns=list(LIBELLES[t])) for t in stockage.TABLES}
    synthese_h = archive_h["synthese"].sort_values("date_export").reset_index(drop=True)

    if stockage.mode_stockage() == "supabase":
        st.caption(f"💾 Archive enregistrée dans la [base Supabase]({stockage.infos_stockage()['url']}).")
    elif stockage.mode_stockage() == "google":
        st.caption(f"💾 Archive enregistrée dans le [Google Sheet d'archive]({stockage.infos_stockage()['url']}) "
                   "(onglet « Graphiques » mis à jour à chaque archivage).")
    else:
        st.warning("Archive temporaire : elle peut être effacée au redémarrage de l'application. "
                   "Configurez le Google Sheet (README.md) ou téléchargez l'archive après chaque archivage.")

    # ---------------- Activité par période : lots créés, envoyés, reçus, traités ----------------
    # Lu dans la base (table des lots mise à jour à chaque archivage) : aucun export à charger.
    st.markdown("#### Activité par période")
    try:
        lots_suivi = stockage.lire_lots_suivi()
    except Exception as e:
        lots_suivi = None
        st.error(f"Le suivi des lots n'a pas pu être lu dans la base : {e}")
    if lots_suivi is not None and not stockage.suivi_lots_disponible():
        st.info("Le suivi des lots n'est disponible qu'avec la base Supabase (voir README.md).")
    elif lots_suivi is not None:
        # Export chargé plus récent que le suivi : proposer de mettre la base à jour
        dernier_suivi = lots_suivi["dernier_export"].max() if len(lots_suivi) else pd.NaT
        if df is not None and (pd.isna(dernier_suivi) or pd.Timestamp(date_export) > dernier_suivi):
            texte = ("La base ne contient encore aucun lot." if lots_suivi.empty else
                     f"Le suivi des lots s'arrête à l'export du {date_fr(dernier_suivi.date())}.")
            g_m, d_m = st.columns([3, 2], vertical_alignment="center")
            g_m.info(f"{texte} L'export du {date_fr(date_export)} est chargé : enregistrez ses lots pour mettre "
                     "le graphique à jour (c'est aussi fait automatiquement à chaque archivage).")
            if d_m.button(f"📥 Enregistrer les lots de l'export du {date_fr(date_export)}", key="maj_suivi_lots",
                          width="stretch"):
                try:
                    with st.spinner("Enregistrement des lots…"):
                        n = stockage.archiver_lots(regles.resume_lots(df), date_export)
                    st.session_state["message_archive"] = f"Suivi des lots mis à jour : {fr(n)} lot(s) enregistré(s) ✅"
                    st.rerun()
                except Exception as e:
                    st.error(f"Les lots n'ont pas pu être enregistrés : {e}")
    if lots_suivi is not None and stockage.suivi_lots_disponible() and lots_suivi.empty:
        st.caption("Le graphique apparaîtra dès que les lots d'un export auront été enregistrés "
                   "(bouton ci-dessus ou archivage d'un export).")
    elif lots_suivi is not None and stockage.suivi_lots_disponible():
        c1, c2, c3 = st.columns([1.4, 1, 1], vertical_alignment="bottom")
        granularite = c1.radio("Regrouper par", list(regles.GRANULARITES),
                               format_func=regles.GRANULARITES.get, index=1, horizontal=True,
                               key="granularite_activite")
        d0_def, d1_def = regles.bornes_activite(lots_suivi, granularite, date.today())
        # Dates proposées selon le regroupement choisi (modifiables)
        debut_a = c2.date_input("Du", value=d0_def, format="DD/MM/YYYY", key=f"debut_activite_{granularite}")
        fin_a = c3.date_input("Au (inclus)", value=d1_def, format="DD/MM/YYYY", key=f"fin_activite_{granularite}")
        if debut_a is None or fin_a is None:
            st.info("Indiquez une date de début et une date de fin.")
        elif debut_a > fin_a:
            st.error("La date de début doit être avant la date de fin.")
        else:
            act = regles.activite_par_periode(lots_suivi, granularite, debut_a, fin_a)
            couleurs_act = {"creation": COULEURS["apres"], "envoi": COULEURS["objectif"],
                            "retour": "#2E7D32", "traitement": "#0E7490"}
            fig = go.Figure()
            for rang, (cle, _col, nom, _source) in enumerate(regles.INDICATEURS_ACTIVITE):
                fig.add_bar(x=act["libelle"], y=act[f"lots_{cle}"], name=nom, offsetgroup=cle, legendrank=rang,
                            marker_color=couleurs_act[cle],
                            text=[v if v else "" for v in act[f"lots_{cle}"]], textposition="inside",
                            customdata=act[[f"ops_{cle}"]].values,
                            hovertemplate="%{x} — " + nom + " : %{y} lot(s), %{customdata[0]} opération(s)"
                                          "<extra></extra>")
                # Rénovation globale audit : posée au-dessus, violette et hachurée
                fig.add_bar(x=act["libelle"], y=act[f"audit_lots_{cle}"], base=act[f"lots_{cle}"],
                            offsetgroup=cle, name=f"{AUDIT} (en plus)", legendgroup="audit", legendrank=99,
                            showlegend=(cle == "creation"), marker_color=COULEURS["audit"],
                            marker_pattern_shape="/", customdata=act[[f"audit_ops_{cle}"]].values,
                            hovertemplate="%{x} — " + nom + f" ({AUDIT}) : " + "%{y} lot(s), "
                                          "%{customdata[0]} opération(s)<extra></extra>")
            plus_haut = max([int((act[f"lots_{c}"] + act[f"audit_lots_{c}"]).max()) for c, *_ in
                             regles.INDICATEURS_ACTIVITE] + [1])
            fig.update_layout(barmode="group", height=420, margin=dict(l=0, r=0, t=10, b=0),
                              font=dict(size=14), plot_bgcolor="white",
                              legend=dict(orientation="h", y=-0.22),
                              xaxis=dict(type="category", tickangle=-35 if len(act) > 8 else 0),
                              yaxis=dict(title="Nombre de lots", gridcolor="#E5E9F0", rangemode="tozero",
                                         tickformat="d", dtick=1 if plus_haut <= 10 else None))
            st.plotly_chart(fig, width="stretch")

            totaux_act = {cle: int(act[f"lots_{cle}"].sum()) for cle, *_ in regles.INDICATEURS_ACTIVITE}
            st.caption(
                f"{fr(len(lots_suivi))} lots enregistrés dans la base. Du {debut_a:%d/%m/%Y} au {fin_a:%d/%m/%Y} "
                f"(hors {AUDIT}) : "
                + " · ".join(f"**{fr(totaux_act[cle])}** {nom.lower()}"
                             for cle, _c, nom, _s in regles.INDICATEURS_ACTIVITE)
                + ". Un lot est compté dans la période de sa date : "
                + ", ".join(f"{nom.lower()} = {source}" for _k, _c, nom, source in regles.INDICATEURS_ACTIVITE)
                + ".")
            premier_suivi = lots_suivi["premier_export"].min()
            st.caption(f"ℹ️ **Lots traités** : date de passage à Terminé (colonne AG) si elle est remplie ; sinon "
                       "date de l'export archivé où le lot apparaît pour la première fois à l'étape « Lot traité » "
                       "(le traitement a donc eu lieu dans la semaine qui précède). Suivi commencé avec l'export du "
                       f"{date_fr(premier_suivi.date())} : les lots déjà traités à cette date n'ont pas de date "
                       "de traitement.")

            # Tableau et export
            vue_act = pd.DataFrame({"Période": act["libelle"]})
            for cle, _col, nom, _s in regles.INDICATEURS_ACTIVITE:
                vue_act[nom] = act[f"lots_{cle}"]
                vue_act[f"{nom} : opérations"] = act[f"ops_{cle}"]
                vue_act[f"{nom} : audit"] = act[f"audit_lots_{cle}"]
            with st.expander("Voir le tableau"):
                st.dataframe(vue_act, hide_index=True, width="stretch")
                st.download_button(
                    "⬇️ Télécharger (Excel)", key="export_activite",
                    data=exports.excel_tableau({"Activité par période": vue_act}),
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    file_name=f"Activite_par_{granularite}_{debut_a:%Y-%m-%d}_au_{fin_a:%Y-%m-%d}.xlsx")
    st.divider()

    # ---------------- Comparaison avec l'export de la semaine précédente ----------------
    st.markdown("#### Comparaison de deux exports")
    if comparaison is None:
        st.error("⚠️ Le fichier « comparaison.py » est absent. Déposez-le sur GitHub avec les autres fichiers, "
                 "puis redémarrez l'application.")
    elif df is None:
        st.info("Chargez l'export de la semaine (panneau de gauche), puis déposez ici l'export de la semaine "
                "précédente pour voir les lots passés en demande de coordonnées et les lots traités.")
    else:
        st.markdown("Déposez l'**export de la semaine précédente**. Il est comparé à l'export chargé dans le "
                    "panneau de gauche : un lot compte s'il était à l'étape la semaine précédente et qu'il n'y "
                    "est plus la semaine suivante (même s'il a disparu de l'export).")
        fichier_avant = st.file_uploader("Export de la semaine précédente (.xlsx)", type=["xlsx"],
                                         key="export_comparaison",
                                         help="Fichier « Export_Controle_lots_de_travaux_BS_AAAA-MM-JJ.xlsx » "
                                              "d'une autre semaine, sans le modifier.")
        if fichier_avant is not None:
            try:
                df_autre = charger_export(fichier_avant.getvalue(), VERSION_CODE)
            except regles.ErreurFichier as e:
                df_autre = None
                st.error(f"Ce fichier n'a pas pu être lu : {e}")
            date_autre = regles.date_export_depuis_nom(fichier_avant.name)
            if df_autre is not None and date_autre is None:
                date_autre = st.date_input("Date de cet export (introuvable dans le nom du fichier)",
                                           value=None, format="DD/MM/YYYY", key="date_export_comparaison")
                if date_autre is None:
                    st.info("Indiquez la date de cet export pour lancer la comparaison.")
            if df_autre is not None and date_autre is not None:
                if date_autre == date_export:
                    st.error(f"Les deux exports sont du {date_fr(date_export)}. Déposez l'export d'une autre "
                             "semaine.")
                else:
                    # Le plus ancien est la semaine précédente, quel que soit l'ordre de dépôt
                    if date_autre < date_export:
                        df_avant, d_avant, df_apres, d_apres = df_autre, date_autre, df, date_export
                    else:
                        df_avant, d_avant, df_apres, d_apres = df, date_export, df_autre, date_autre
                        st.info(f"ℹ️ L'export déposé ({date_fr(date_autre)}) est plus récent que celui du "
                                f"panneau de gauche : c'est lui qui est pris comme semaine suivante.")
                    st.markdown(f"**Semaine précédente : export du {date_fr(d_avant)}** → "
                                f"**semaine suivante : export du {date_fr(d_apres)}**")

                    synthese_c = comparaison.resume(df_avant, df_apres)
                    cartes = st.columns(2)
                    for carte, (cle, etape_c, libelle) in zip(cartes, comparaison.INDICATEURS):
                        sortis, ops, total = synthese_c[cle]
                        carte.metric(libelle, fr(sortis), border=True,
                                     help=f"Lots « {etape_c} » à l'export du {date_fr(d_avant)} qui ne le sont "
                                          f"plus à l'export du {date_fr(d_apres)}.")
                        carte.caption(f"sur {fr(total)} lots « {etape_c} » la semaine précédente · "
                                      f"{fr(ops)} opérations")

                    # Détail : étape au choix (les deux indicateurs d'abord)
                    etapes_c = comparaison.etapes_presentes(df_avant)
                    noms_ind = {e: l for _, e, l in comparaison.INDICATEURS}
                    etape_choisie = st.selectbox(
                        "Étape de contrôle à comparer (colonne Y)", etapes_c, key="etape_comparaison",
                        index=etapes_c.index(regles.ETAPE_CONSTITUTION) if regles.ETAPE_CONSTITUTION in etapes_c else 0,
                        format_func=lambda e: f"{e} — {noms_ind[e]}" if e in noms_ind else e)
                    t_c = comparaison.comparer(df_avant, df_apres, etape_choisie)
                    if t_c.empty:
                        st.info(f"Aucun lot à l'étape « {etape_choisie} » dans l'export du {date_fr(d_avant)}.")
                    else:
                        sortis_c = t_c[t_c["statut"] == comparaison.SORTI]
                        absents = int((sortis_c["etape_apres"] == comparaison.ABSENT).sum())
                        entrants = comparaison.nouveaux_lots(df_avant, df_apres, etape_choisie)
                        st.markdown(
                            f"**{fr(len(sortis_c))}** lots sortis de « {etape_choisie} » "
                            f"({fr(sortis_c['nb_ops_avant'].sum())} opérations), dont {fr(absents)} absent(s) de "
                            f"l'export du {date_fr(d_apres)} · **{fr(len(t_c) - len(sortis_c))}** toujours à "
                            f"l'étape · **{fr(entrants)}** nouveaux lots arrivés à l'étape.")
                        # Où sont allés les lots sortis
                        if len(sortis_c):
                            destination = sortis_c["etape_apres"].value_counts()
                            fig = go.Figure(go.Bar(
                                x=destination.values, y=destination.index, orientation="h",
                                marker_color=COULEURS["apres"], text=destination.values, textposition="auto",
                                hovertemplate="%{y} : %{x} lot(s)<extra></extra>"))
                            fig.update_layout(height=60 + 42 * len(destination), margin=dict(l=0, r=0, t=30, b=0),
                                              font=dict(size=14), plot_bgcolor="white",
                                              title=dict(text="Étape des lots sortis, la semaine suivante",
                                                         font=dict(size=14)),
                                              xaxis=dict(title="Nombre de lots", gridcolor="#E5E9F0",
                                                         tickformat="d", rangemode="tozero",
                                                         dtick=1 if destination.max() <= 10 else None),
                                              yaxis=dict(autorange="reversed"))
                            st.plotly_chart(fig, width="stretch")
                        voir = st.radio("Lots à afficher", ["Sortis de l'étape", "Toujours à l'étape", "Tous"],
                                        horizontal=True, key="filtre_comparaison")
                        vue_c = (t_c if voir == "Tous" else
                                 t_c[t_c["statut"] == (comparaison.SORTI if voir.startswith("Sortis")
                                                       else comparaison.RESTE)])
                        vue_c = comparaison.tableau(vue_c, etape_choisie)
                        st.dataframe(vue_c, hide_index=True, width="stretch",
                                     height=min(38 * (len(vue_c) + 1), 420))
                        st.download_button(
                            f"⬇️ Exporter ces {fr(len(vue_c))} lots (Excel)", key="export_comparaison_xlsx",
                            data=exports.excel_tableau({"Comparaison": vue_c}),
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            file_name=f"Comparaison_{regles.normaliser(etape_choisie).replace(' ', '_')}_"
                                      f"{d_avant:%Y-%m-%d}_au_{d_apres:%Y-%m-%d}.xlsx")
    st.divider()

    if synthese_h.empty:
        st.info("Aucune archive pour le moment. Après avoir créé vos lots, cliquez sur "
                "« Archiver les résultats » en haut de page. Vous pouvez aussi réimporter "
                "une archive sauvegardée ci-dessous.")
    else:
        dates = synthese_h["date_export"].tolist()[::-1]   # plus récente d'abord

        # ---------------- Situation d'un export ----------------
        st.markdown("#### Situation d'un export archivé")
        choix_date = st.selectbox("Export", dates, format_func=lambda d: f"Export du {date_fr(d)}",
                                  key=f"date_situation_{dates[0]}")  # revient au plus récent après un archivage
        ligne = synthese_h[synthese_h["date_export"] == choix_date].iloc[0].to_dict()
        # Flux entre deux exports absent de l'archive : calculé à partir de l'export chargé
        precedent_h = max((d for d in dates if d < choix_date), default=None)
        if (precedent_h and pd.isna(ligne.get("flux_periode_lots_creation")) and df is not None
                and date_export is not None and date_export.isoformat() == choix_date):
            ligne.update(regles.indicateurs_flux_periode(df, precedent_h, choix_date))

        st.markdown("**Création des lots**")
        c = st.columns(4)
        c[0].metric("Archives enregistrées", fr(len(synthese_h)), border=True)
        c[1].metric("Opérations intégrées", valeur(ligne, "nb_operations_a_integrer"), border=True)
        c[2].metric("Lots créés", valeur(ligne, "nb_lots_a_creer"), border=True)
        c[3].metric("Ajoutées aux lots existants", valeur(ligne, "nb_operations_ajoutees_lots_existants"),
                    border=True)

        st.markdown(f"**Suivi du contrôle** — hors « {AUDIT} »")
        if not pd.isna(ligne.get("lots_en_constitution")) and pd.isna(ligne.get("audit_lots_en_controle")):
            st.warning(f"⚠️ L'export du {date_fr(choix_date)} a été archivé avant la catégorie « {AUDIT} » : "
                       "ses chiffres ci-dessous comptent encore cette catégorie avec le reste. Pour les "
                       f"recalculer, rechargez cet export (Export_Controle_lots_de_travaux_BS_{choix_date}.xlsx) "
                       "puis cliquez sur « ➕ Compléter l'archive » en haut de page.")
        if pd.isna(ligne.get("lots_en_constitution")):
            st.info(f"ℹ️ L'export du {date_fr(choix_date)} a été archivé avant l'ajout des indicateurs "
                    "de suivi, d'où les « — ». Pour les ajouter : rechargez ce même export "
                    f"(Export_Controle_lots_de_travaux_BS_{choix_date}.xlsx) dans le panneau de gauche, "
                    "puis cliquez sur « ➕ Compléter l'archive » en haut de page. Les chiffres déjà "
                    "archivés ne seront pas modifiés.")
        c = st.columns(4)
        c[0].metric("Lots en constitution", valeur(ligne, "lots_en_constitution"), border=True)
        c[1].metric("Lots en demande de coordonnées", valeur(ligne, "lots_demande_coordonnees"), border=True)
        c[2].metric("Lots en cours de contrôle", valeur(ligne, "lots_en_controle"), border=True,
                    help="Dont lots envoyés depuis plus de 5 semaines (date d'envoi du lot → date d'archivage).")
        c[3].metric("Lots restitués", valeur(ligne, "lots_restitues"), border=True)
        c = st.columns(4)
        c[0].metric("Lots en contrôle > 5 semaines", valeur(ligne, "lots_controle_plus_5_sem"), border=True)
        c[1].metric("Opé. en contrôle", valeur(ligne, "ops_en_controle"), border=True,
                    help="Nombre de lignes (N° dossier) à l'étape « En cours de contrôle ».")
        c[2].metric("Opé. en contrôle > 5 semaines", valeur(ligne, "ops_controle_plus_5_sem"), border=True)
        c[3].metric("Opé. éligibles / intégrables",
                    f"{valeur(ligne, 'ops_eligibles')} / {valeur(ligne, 'ops_integrables_delai_2_mois')}",
                    border=True,
                    help="Intégrables = date de réalisation (ou prévisionnelle) + 12 mois au-delà "
                         "d'aujourd'hui + 2 mois.")

        # Catégorie isolée : fiches BAR-TH-145 / BAR-TH-177 sans date réelle de réalisation
        st.markdown(f"**🏠 {AUDIT}** — fiches BAR-TH-145 et BAR-TH-177 sans date réelle de réalisation, "
                    "comptées à part")
        c = st.columns(4)
        audit_creation = "—"
        if not pd.isna(ligne.get("audit_lots_en_controle")):
            audit_creation = fr(ligne["audit_lots_en_constitution"] + ligne["audit_lots_demande_coordonnees"])
        c[0].metric("Audit : lots en création", audit_creation, border=True,
                    help=f"{valeur(ligne, 'audit_ops_en_creation')} opérations (constitution + demande de coordonnées).")
        c[1].metric("Audit : lots en contrôle", valeur(ligne, "audit_lots_en_controle"), border=True,
                    help=f"{valeur(ligne, 'audit_ops_en_controle')} opérations, dont "
                         f"{valeur(ligne, 'audit_lots_controle_plus_5_sem')} lots depuis plus de 5 semaines.")
        c[2].metric("Audit : lots restitués", valeur(ligne, "audit_lots_restitues"), border=True,
                    help=f"{valeur(ligne, 'audit_ops_restitues')} opérations.")
        c[3].metric("Audit : opé. éligibles", valeur(ligne, "audit_ops_eligibles"), border=True)

        st.markdown("**Lots et opérations : avec ou sans date réelle de réalisation**")
        st.dataframe(tableau_categories(ligne), hide_index=True, width="stretch", height=35 * 13 + 3,
                     column_config={"Indicateur": st.column_config.TextColumn(width="large")})
        st.caption("« Total (hors audit) » = avec + sans date réelle pour les opérations. Un lot qui contient "
                   "à la fois des lignes avec et sans date réelle est compté dans les deux colonnes. "
                   f"La colonne « {AUDIT} » n'est comprise dans aucune autre.")

        st.markdown("**Volume CUMAC (MWhc)** — colonne J, hors lignes sans date réelle de réalisation")
        c = st.columns(4)
        c[0].metric("Volume en création", valeur(ligne, "vol_en_creation"), border=True,
                    help="Étapes « En cours de constitution » et « En demande de coordonnées ».")
        c[1].metric("Volume en contrôle", valeur(ligne, "vol_en_controle"), border=True,
                    help=f"Dont {valeur(ligne, 'vol_controle_plus_5_sem')} MWhc en contrôle depuis plus de 5 semaines.")
        c[2].metric("Volume restitué à traiter", valeur(ligne, "vol_restitues"), border=True)
        c[3].metric("Volume éligible / intégrable",
                    f"{valeur(ligne, 'vol_eligibles')} / {valeur(ligne, 'vol_integrables_delai_2_mois')}",
                    border=True)

        etapes = archive_h["etapes"][archive_h["etapes"]["date_export"] == choix_date]
        bureaux_h = archive_h["bureaux"][archive_h["bureaux"]["date_export"] == choix_date]
        g, d = st.columns(2)
        with g:
            st.markdown("**Répartition des lots par étape de contrôle**")
            if etapes.empty:
                st.info("Pas de données pour cet export (archivé avec une version précédente).")
            else:
                st.plotly_chart(graphique_etapes(etapes), width="stretch")
        with d:
            st.markdown("**Lots en cours de contrôle par bureau**")
            if bureaux_h.empty:
                st.info("Pas de données pour cet export (archivé avec une version précédente).")
            else:
                st.plotly_chart(graphique_bureaux(bureaux_h), width="stretch")

        # ---------------- Flux du contrôle (schéma) ----------------
        st.markdown("#### Flux du contrôle")
        jour_ref = ligne.get("date_reference_flux") or ""
        if pd.isna(ligne.get("flux_lots_creation")) or pd.isna(ligne.get("ops_en_creation")):
            st.info(f"ℹ️ Le flux n'est pas complet pour l'export du {date_fr(choix_date)}. Rechargez cet "
                    "export puis cliquez sur « ➕ Compléter l'archive » en haut de page.")
        st.markdown(schema_flux(ligne, jour_ref), unsafe_allow_html=True)
        prefixe_choisi, libelle_periode = periode_flux(ligne)
        st.caption(f"Carrés : stock de lots dans l'export du {date_fr(choix_date)}. Flèches : lots "
                   f"créés, envoyés et restitués {libelle_periode}. Opé. = nombre de lignes "
                   "(opérations) de ces lots."
                   + ("" if prefixe_choisi == "flux_periode_" else
                      " Dès qu'un export précédent est archivé, les flèches couvrent toute la période "
                      "entre les deux exports."))

        # Graphique : les 20 derniers jours ouvrés (depuis l'export chargé, sinon depuis l'archive)
        unite = st.radio("Afficher le flux en", ["Lots", "Opérations"], horizontal=True,
                         key="unite_flux")
        prefixe = "lots" if unite == "Lots" else "ops"
        export_choisi_charge = (df is not None and date_export is not None
                                and date_export.isoformat() == choix_date)
        if export_choisi_charge and prefixe_choisi == "flux_periode_":
            # Même période que les flèches du schéma : de l'export précédent à celui-ci, inclus
            flux_t = regles.flux_jours_periode(df, ligne["periode_debut"], ligne["periode_fin"])
            source_flux = (f"Jour par jour du {date_fr(ligne['periode_debut'])} au "
                           f"{date_fr(ligne['periode_fin'])} (dates des deux exports incluses).")
        elif df is not None and date_export is not None:
            flux_t = regles.flux_par_jour(df, date_export, 20)
            source_flux = (f"Calculé à partir de l'export chargé (du {date_fr(date_export)}) : "
                           "20 derniers jours ouvrés.")
        else:
            arch_flux = synthese_h[synthese_h["flux_lots_creation"].notna()].copy()
            flux_t = pd.DataFrame({"jour": pd.to_datetime(arch_flux["date_reference_flux"])})
            for cle in ("creation", "envoi", "retour"):
                flux_t[f"lots_{cle}"] = arch_flux[f"flux_lots_{cle}"].values
                flux_t[f"ops_{cle}"] = arch_flux[f"flux_ops_{cle}"].values
                for u in ("lots", "ops"):   # audit : absent des anciennes archives -> 0
                    flux_t[f"audit_{u}_{cle}"] = arch_flux[f"flux_audit_{u}_{cle}"].fillna(0).astype(int).values
            source_flux = ("Calculé à partir des exports archivés (un jour par archive). Chargez un "
                           "export pour voir les 20 derniers jours ouvrés.")
        if flux_t.empty:
            st.info("Pas encore de flux à afficher.")
        else:
            fig = go.Figure()
            jours_x = [f"{JOURS_FR[j.weekday()]} {j:%d/%m}" for j in flux_t["jour"]]
            for cle, nom, coul in [("creation", "Lots créés", COULEURS["apres"]),
                                   ("envoi", "Lots envoyés", COULEURS["objectif"]),
                                   ("retour", "Lots restitués", "#2E7D32")]:
                fig.add_bar(
                    x=jours_x, y=flux_t[f"{prefixe}_{cle}"], offsetgroup=cle,
                    name=nom, marker_color=coul,
                    customdata=flux_t[[f"lots_{cle}", f"ops_{cle}"]].values,
                    hovertemplate="%{x} — " + nom + " : %{customdata[0]} lots, "
                                  "%{customdata[1]} opérations<extra></extra>")
                # Catégorie audit : posée au-dessus de la barre, violette et hachurée
                fig.add_bar(
                    x=jours_x, y=flux_t[f"audit_{prefixe}_{cle}"], base=flux_t[f"{prefixe}_{cle}"],
                    offsetgroup=cle, name=f"{AUDIT} (en plus)", legendgroup="audit",
                    showlegend=(cle == "creation"), marker_color=COULEURS["audit"], marker_pattern_shape="/",
                    customdata=flux_t[[f"audit_lots_{cle}", f"audit_ops_{cle}"]].values,
                    hovertemplate="%{x} — " + nom + f" ({AUDIT}) : " + "%{customdata[0]} lots, "
                                  "%{customdata[1]} opérations<extra></extra>")
            fig.update_layout(barmode="group", height=380, margin=dict(l=0, r=0, t=10, b=0),
                              font=dict(size=14, color="#1A202C"), plot_bgcolor="white",
                              legend=dict(orientation="h", y=-0.25),
                              yaxis=dict(title=f"Nombre de {unite.lower()}", gridcolor="#E5E9F0"),
                              xaxis=dict(type="category", tickangle=-45))
            st.plotly_chart(fig, width="stretch")
            totaux = {cle: int(flux_t[f"{prefixe}_{cle}"].sum()) for cle in ("creation", "envoi", "retour")}
            totaux_a = {cle: int(flux_t[f"audit_{prefixe}_{cle}"].sum()) for cle in ("creation", "envoi", "retour")}
            st.caption(f"{source_flux} Sur la période : {fr(totaux['creation'])} créés, "
                       f"{fr(totaux['envoi'])} envoyés, {fr(totaux['retour'])} restitués "
                       f"({unite.lower()}, hors audit). {AUDIT}, en plus (partie violette hachurée) : "
                       f"{fr(totaux_a['creation'])} créés, {fr(totaux_a['envoi'])} envoyés, "
                       f"{fr(totaux_a['retour'])} restitués.")

        # ---------------- Évolution ----------------
        st.markdown("#### Évolution d'un export à l'autre")
        etiquettes = pd.to_datetime(synthese_h["date_export"]).dt.strftime("%d/%m/%Y")
        fig = go.Figure()
        fig.add_bar(x=etiquettes, y=synthese_h["nb_operations_a_integrer"],
                    name="Opérations à intégrer", marker_color=COULEURS["apres"],
                    text=[valeur({"v": v}, "v") for v in synthese_h["nb_operations_a_integrer"]],
                    textposition="outside")
        fig.add_scatter(x=etiquettes, y=synthese_h["nb_lots_a_creer"], name="Lots à créer",
                        yaxis="y2", mode="lines+markers", line=dict(color=COULEURS["objectif"], width=3),
                        marker=dict(size=10), hovertemplate="%{x} : %{y} lots<extra></extra>")
        fig.update_layout(height=340, margin=dict(l=0, r=0, t=30, b=0), font=dict(size=14),
                          legend=dict(orientation="h", y=-0.2), plot_bgcolor="white",
                          xaxis=dict(type="category"),
                          yaxis=dict(title="Opérations", gridcolor="#E5E9F0", rangemode="tozero"),
                          yaxis2=dict(title="Lots", overlaying="y", side="right", showgrid=False,
                                      range=[0, float(synthese_h["nb_lots_a_creer"].max() or 0) * 1.6 + 1]))
        if len(synthese_h) < 6:
            fig.update_traces(width=0.35, selector=dict(type="bar"))
        st.plotly_chart(fig, width="stretch")

        # Stocks de lots d'un export à l'autre, dont la catégorie audit
        stocks = synthese_h[synthese_h["lots_en_controle"].notna()]
        if len(stocks) >= 2:
            st.markdown("**Stocks de lots**")
            x_s = pd.to_datetime(stocks["date_export"]).dt.strftime("%d/%m/%Y")
            f64 = lambda c: stocks[c].astype("Float64")  # noqa: E731
            series = [("Lots en création", f64("lots_en_constitution") + f64("lots_demande_coordonnees"),
                       COULEURS["apres"], "solid", "circle"),
                      ("Lots en contrôle", f64("lots_en_controle"), COULEURS["objectif"], "solid", "circle"),
                      ("dont > 5 semaines", f64("lots_controle_plus_5_sem"), "#C2410C", "dash", "diamond"),
                      ("Lots à traiter", f64("lots_restitues"), "#2E7D32", "solid", "circle"),
                      (f"{AUDIT} (tous ses lots)",
                       f64("audit_lots_en_constitution") + f64("audit_lots_demande_coordonnees")
                       + f64("audit_lots_en_controle") + f64("audit_lots_restitues"),
                       COULEURS["audit"], "dot", "square")]
            fig = go.Figure()
            for nom, y, coul, trait, marque in series:
                fig.add_scatter(x=x_s, y=y.astype(float), name=nom, mode="lines+markers",
                                line=dict(color=coul, width=3, dash=trait),
                                marker=dict(size=9, symbol=marque),
                                hovertemplate="%{x} — " + nom + " : %{y} lots<extra></extra>")
            fig.update_layout(height=340, margin=dict(l=0, r=0, t=10, b=0), font=dict(size=14),
                              legend=dict(orientation="h", y=-0.2), plot_bgcolor="white",
                              xaxis=dict(type="category"),
                              yaxis=dict(title="Nombre de lots", gridcolor="#E5E9F0", rangemode="tozero"))
            st.plotly_chart(fig, width="stretch")

        vue_synthese = synthese_h.assign(date_export=etiquettes).iloc[::-1] \
            .rename(columns=LIBELLES["synthese"])
        st.dataframe(vue_synthese, hide_index=True, width="stretch")

        # ---------------- Détail par bénéficiaire ----------------
        st.markdown("#### Détail par bénéficiaire")
        TOUTES = "Toutes les dates conservées"
        choix = st.selectbox("Date de l'export", [TOUTES] + dates,
                             format_func=lambda x: x if x == TOUTES else date_fr(x))
        detail_h = archive_h["detail"]
        d = detail_h if choix == TOUTES else detail_h[detail_h["date_export"] == choix]
        pivot = pd.DataFrame()
        if d.empty:
            st.info("Pas de détail par bénéficiaire pour cette date.")
        else:
            # Une ligne par date d'export et par bénéficiaire, une colonne par fiche CEE
            pivot = d.pivot_table(index=["date_export", "beneficiaire"], columns="fiche",
                                  values="nb_operations", aggfunc="sum", fill_value=0)
            pivot["Total"] = pivot.sum(axis=1)
            pivot = pivot.reset_index().sort_values(["date_export", "Total"], ascending=[False, False])
            pivot["date_export"] = pd.to_datetime(pivot["date_export"]).dt.strftime("%d/%m/%Y")
            pivot = pivot.rename(columns={"date_export": "Date de l'export", "beneficiaire": "Bénéficiaire"})
            pivot.columns.name = None
            st.dataframe(pivot, hide_index=True, width="stretch")

        # Export Excel de l'historique (toutes les dates ou la date choisie)
        def filtre(t):
            tab = archive_h[t] if choix == TOUTES else archive_h[t][archive_h[t]["date_export"] == choix]
            tab = tab.assign(date_export=pd.to_datetime(tab["date_export"]).dt.strftime("%d/%m/%Y"))
            return tab.rename(columns=LIBELLES[t])

        onglets = {stockage.ONGLET_SYNTHESE: filtre("synthese"), "Détail bénéficiaires": pivot,
                   "Lots par étape": filtre("etapes"), "Bureaux en contrôle": filtre("bureaux")}
        nom = "toutes_dates" if choix == TOUTES else choix
        st.download_button(
            "⬇️ Télécharger cet historique (Excel)",
            data=exports.excel_tableau({k: v for k, v in onglets.items() if not v.empty}),
            file_name=f"Historique_lots_{nom}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary", width="stretch")

    with st.expander("💾 Sauvegarder ou restaurer l'archive"):
        st.caption("Le fichier téléchargé contient toute l'archive. Il peut être réimporté à tout "
                   "moment (y compris une archive d'une version précédente) : les dates déjà "
                   "présentes sont ignorées.")
        if not synthese_h.empty:
            st.download_button("⬇️ Télécharger l'archive complète (Excel)", data=stockage.archive_en_excel(),
                               file_name=f"Archive_lots_{date.today():%Y-%m-%d}.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               width="stretch")
        fichier_archive = st.file_uploader("Réimporter une archive (.xlsx)", type=["xlsx"],
                                           key="import_archive")
        if fichier_archive is not None and st.button("Importer cette archive", type="primary"):
            try:
                with st.spinner("Import…"):
                    ajoutees, ignorees = stockage.importer_archive(fichier_archive)
                st.session_state["message_archive"] = (
                    f"Import terminé : {ajoutees} date(s) ajoutée(s)"
                    + (f", {ignorees} déjà présente(s) ignorée(s)." if ignorees else "."))
                st.rerun()
            except Exception as e:
                st.error(f"Import impossible : {e}")

        # Passage du Google Sheet à Supabase : copie de l'historique (rien n'est effacé)
        if stockage.mode_stockage() == "supabase" and config_google:
            st.markdown("**Reprendre l'historique du Google Sheet**")
            st.caption("Copie dans Supabase les exports archivés dans le Google Sheet, les réglages et "
                       "la liste des clients spécifiques. Les dates déjà présentes dans Supabase sont "
                       "ignorées ; le Google Sheet n'est pas modifié. Vous pouvez relancer le transfert "
                       "sans risque de doublon.")
            if st.button("📥 Transférer l'archive du Google Sheet vers Supabase", key="transfert_supabase"):
                try:
                    with st.spinner("Transfert en cours (une à deux minutes)…"):
                        source = stockage.StockageGoogle(config_google[0], config_google[1])
                        resume_t = stockage.transferer_depuis(source)
                    st.session_state["message_archive"] = (
                        f"Transfert terminé ✅ : {resume_t['synthese']} export(s) archivé(s), "
                        f"{resume_t['planning']} planning(s), {resume_t['parametres']} réglage(s) et "
                        f"{resume_t['clients']} client(s) spécifique(s) copiés dans Supabase.")
                    st.rerun()
                except Exception as e:
                    st.error(f"Le transfert n'a pas pu se faire : {e}")


# ============================================================================
# 8. ONGLET « RAPPORT HEBDOMADAIRE » (mail aux managers, à envoyer depuis Outlook)
# ============================================================================

@st.cache_data(show_spinner="Préparation du rapport PDF…", max_entries=2)
def preparer_pdf(_archive: dict, cle_archive: str, date_iso: str, _flux: pd.DataFrame | None,
                 cle_flux: str, auteur: str, _ligne: dict | None = None,
                 date_comparaison: str | None = None) -> bytes:
    return rapport_pdf.generer_pdf(_archive, date_iso, _flux, auteur, _ligne, date_comparaison)


with onglet_mail:
    st.markdown("Préparez le **mail hebdomadaire** pour vos managers, avec le récapitulatif des chiffres "
                "et les graphiques en **PDF**. Le mail s'ouvre ensuite dans **Outlook** sur votre "
                "ordinateur : rien n'est envoyé tant que vous ne cliquez pas sur « Envoyer » dans Outlook.")
    st.caption("📮 L'envoi se fait depuis votre application Outlook : aucun mot de passe à configurer.")

    try:
        archive_m = stockage.charger_archive()
    except Exception as e:
        archive_m = None
        st.error(f"L'archive n'a pas pu être lue : {e}")
    synthese_m = archive_m["synthese"].sort_values("date_export") if archive_m else pd.DataFrame()

    if rapport_pdf is None:
        st.error("⚠️ Le rapport PDF est indisponible : une bibliothèque n'est pas installée "
                 f"({ERREUR_PDF}). Vérifiez que le fichier « requirements.txt » de GitHub contient bien "
                 "les lignes « matplotlib>=3.8 » et « reportlab>=4.0 », puis redémarrez l'application "
                 "(Manage app → ⋮ → Reboot app).")
    elif synthese_m.empty:
        st.info("Le rapport se construit à partir d'un export archivé. Chargez l'export de la semaine, "
                "puis cliquez sur « Archiver les résultats » en haut de page.")
    else:
        parametres_mail = stockage.charger_parametres()
        dates_m = synthese_m["date_export"].tolist()[::-1]

        # ---------------- 1. Période du rapport ----------------
        st.markdown("##### 1. Période du rapport")
        c1, c2 = st.columns(2)
        date_mail = c1.selectbox("Export présenté (fin de période)", dates_m,
                                 format_func=lambda d: f"Export du {date_fr(d)}", key=f"date_mail_{dates_m[0]}")
        anterieures = [d for d in dates_m if d < date_mail]
        date_comp = None
        if anterieures:
            date_comp = c2.selectbox("Comparé à l'export du (début de période)", anterieures,
                                     format_func=lambda d: f"Export du {date_fr(d)}",
                                     key=f"date_comp_{date_mail}_{anterieures[0]}",
                                     help="Le flux compte les lots créés, envoyés et restitués entre ces deux "
                                          "dates, incluses. Les chiffres sont aussi comparés à cet export.")
        else:
            c2.info("Archivez un export plus ancien pour obtenir le flux entre deux dates.")

        ligne_m = synthese_m[synthese_m["date_export"] == date_mail].iloc[0].to_dict()
        avant_m = synthese_m[synthese_m["date_export"] == date_comp].iloc[0].to_dict() if date_comp else None
        if pd.isna(ligne_m.get("lots_en_constitution")) or pd.isna(ligne_m.get("flux_lots_creation")):
            st.warning(f"Certains indicateurs manquent pour l'export du {date_fr(date_mail)} (archivé avec une "
                       "version précédente) : ils apparaîtront en « — ». Rechargez cet export et cliquez sur "
                       "« ➕ Compléter l'archive » en haut de page.")

        # Flux entre les deux dates : calculé sur l'export présenté (dates W, Z, AA des lots)
        export_present_charge = (df is not None and date_export is not None
                                 and date_export.isoformat() == date_mail)
        flux_archive_ok = (ligne_m.get("periode_debut") == date_comp
                           and not pd.isna(ligne_m.get("flux_periode_lots_creation")))
        flux_periode_archive_vide = pd.isna(ligne_m.get("flux_periode_lots_creation"))
        flux_periode_ok = False
        if date_comp and export_present_charge:
            ligne_m.update(regles.indicateurs_flux_periode(df, date_comp, date_mail))
            flux_periode_ok = True
            st.success(f"✅ Flux du {date_fr(date_comp)} au {date_fr(date_mail)} (dates incluses) calculé "
                       f"sur l'export chargé : {fr(ligne_m['flux_periode_lots_creation'])} lots créés, "
                       f"{fr(ligne_m['flux_periode_lots_envoi'])} envoyés, "
                       f"{fr(ligne_m['flux_periode_lots_retour'])} restitués.")
            if flux_periode_archive_vide:
                if st.button("💾 Enregistrer ce flux dans l'archive",
                             help="Pour le retrouver dans l'Historique et le Google Sheet sans recharger l'export."):
                    try:
                        valeurs = {k: ligne_m[k] for k in stockage.INDICATEURS_PERIODE}
                        stockage._stockage.completer_ligne("synthese", date_mail, valeurs)
                        stockage._cache.pop("archive", None)
                        stockage._maj_graphiques()
                        st.toast("Flux enregistré dans l'archive ✅")
                    except Exception as e:
                        st.error(f"Enregistrement impossible : {e}")
        elif date_comp and flux_archive_ok:
            flux_periode_ok = True
            st.caption(f"✅ Flux du {date_fr(date_comp)} au {date_fr(date_mail)} repris de l'archive.")
        elif date_comp:
            # Pas d'export chargé et rien d'archivé pour cette période : flux de la veille
            for k in stockage.INDICATEURS_PERIODE:
                ligne_m[k] = None
            st.warning(f"Pour avoir le flux du {date_fr(date_comp)} au {date_fr(date_mail)}, chargez l'export du "
                       f"**{date_fr(date_mail)}** (Export_Controle_lots_de_travaux_BS_{date_mail}.xlsx) dans le "
                       "panneau de gauche : le flux est calculé à partir des dates de cet export. En attendant, "
                       "le mail et le PDF utilisent le flux du jour ouvré précédent.")

        # ---------------- 2. Destinataires ----------------
        st.markdown("##### 2. Destinataires")
        c1, c2 = st.columns(2)
        texte_a = c1.text_area("À (une adresse par ligne)", value=parametres_mail.get("mail_a", ""),
                               height=120, placeholder="manager1@entreprise.fr\nmanager2@entreprise.fr")
        texte_cc = c2.text_area("Copie (facultatif)", value=parametres_mail.get("mail_cc", ""),
                                height=120, placeholder="collegue@entreprise.fr")
        a_valides, a_invalides = messagerie.lire_adresses(texte_a)
        cc_valides, cc_invalides = messagerie.lire_adresses(texte_cc)
        if a_invalides or cc_invalides:
            st.error("Adresse(s) à corriger : " + ", ".join(f"« {x} »" for x in a_invalides + cc_invalides)
                     + ". Format attendu : prenom.nom@entreprise.fr")
        elif not a_valides:
            st.info("Indiquez au moins une adresse dans « À ».")
        else:
            st.caption(f"✅ {len(a_valides)} destinataire(s)" + (f" + {len(cc_valides)} en copie" if cc_valides else ""))
        signature = st.text_input("Signature", value=parametres_mail.get("signature", "Fredy PAYET"))
        if st.button("Enregistrer les destinataires et la signature",
                     help="Ils seront proposés automatiquement les semaines suivantes."):
            try:
                stockage.enregistrer_parametres({"mail_a": "\n".join(a_valides), "mail_cc": "\n".join(cc_valides),
                                                 "signature": signature})
                st.toast("Destinataires enregistrés ✅")
            except Exception as e:
                st.error(f"Enregistrement impossible : {e}")

        # ---------------- 3. Contenu du mail ----------------
        st.markdown("##### 3. Mail")
        # Le texte proposé change si la période ou le flux disponible change
        cle_objet = f"objet_{date_mail}"
        # Planning de la semaine : second PDF joint, si l'export présenté est celui chargé à gauche
        planning_m = None
        if planning is not None and planning_pdf is not None and export_present_charge and res is not None:
            if st.checkbox("Joindre le planning de la semaine (second PDF) et l'annoncer dans le texte",
                           value=True, key="mail_avec_planning"):
                try:
                    planning_m = planning_du_jour(df, cle_fichier, date_export, res)
                except Exception as e:
                    st.warning(f"Le planning n'a pas pu être calculé : il ne sera pas joint. (Détail : {e})")
        elif planning is not None and planning_pdf is not None:
            st.caption(f"ℹ️ Pour joindre aussi le planning de la semaine, chargez l'export du "
                       f"{date_fr(date_mail)} dans le panneau de gauche.")
        phrase_planning = planning.phrase_mail(planning_m[1]) if planning_m else ""
        cle_corps = f"corps_{date_mail}_{date_comp}_{flux_periode_ok}_{bool(planning_m)}"
        if cle_objet not in st.session_state:
            st.session_state[cle_objet] = messagerie.objet_par_defaut(date_mail)
        if cle_corps not in st.session_state:
            st.session_state[cle_corps] = messagerie.corps_par_defaut(ligne_m, avant_m, signature, phrase_planning)
        st.text_input("Objet", key=cle_objet)
        st.text_area("Texte du mail (modifiable)", key=cle_corps, height=460)
        if st.button("↺ Rétablir le texte proposé",
                     help="Remplace le texte par la version générée à partir des chiffres (vos modifications "
                          "seront perdues)."):
            st.session_state[cle_objet] = messagerie.objet_par_defaut(date_mail)
            st.session_state[cle_corps] = messagerie.corps_par_defaut(ligne_m, avant_m, signature, phrase_planning)
            st.rerun()

        # ---------------- 4. Pièce jointe et envoi depuis Outlook ----------------
        st.markdown("##### 4. Pièce jointe et envoi depuis Outlook")
        flux_m = None
        if export_present_charge:
            if flux_periode_ok:
                flux_m = regles.flux_jours_periode(df, date_comp, date_mail)
            else:
                flux_m = regles.flux_par_jour(df, date_export, 20)
        semaine_m = pd.Timestamp(date_mail).isocalendar().week
        nom_pdf = f"Suivi_controle_lots_S{semaine_m}_{date_mail}.pdf"
        try:
            cle_archive = hashlib.md5(pd.util.hash_pandas_object(synthese_m.astype(str)).values.tobytes()
                                      + str(len(archive_m["etapes"]) + len(archive_m["bureaux"])).encode()).hexdigest()
            pdf = preparer_pdf(archive_m, cle_archive, date_mail, flux_m,
                               f"{'jours' if flux_m is not None else 'archive'}_{date_comp}_{flux_periode_ok}",
                               signature, ligne_m, date_comp)
        except Exception as e:
            pdf = None
            st.error(f"Le PDF n'a pas pu être créé : {e}")
        # Second PDF : planning de la semaine
        pieces_planning = []
        if planning_m:
            try:
                r_m = reglages_planning()
                nom_pdf_planning = f"Planning_S{semaine_m}_{date_mail}.pdf"
                pieces_planning = [(preparer_pdf_planning(
                    planning_m[0], f"{cle_fichier}_{date_export}_{date.today()}_{r_m}_{len(res['lots'])}_{signature}",
                    planning_m[1], signature), nom_pdf_planning)]
            except Exception as e:
                st.error(f"Le PDF du planning n'a pas pu être créé : {e}")
        if flux_m is None:
            st.caption("ℹ️ Pour un graphique de flux sur 20 jours ouvrés dans le PDF, chargez l'export de cette "
                       "date dans le panneau de gauche (sinon : un jour par export archivé).")

        objet_mail = st.session_state[cle_objet].strip()
        corps_mail = st.session_state[cle_corps]
        pret = bool(a_valides and not a_invalides and not cc_invalides and pdf
                    and objet_mail and corps_mail.strip())
        g, d = st.columns(2)
        if pdf:
            g.download_button(f"⬇️ Aperçu du PDF ({nom_pdf})", data=pdf, file_name=nom_pdf,
                              mime="application/pdf", width="stretch")
        for contenu_p, nom_p in pieces_planning:
            g.download_button(f"⬇️ Aperçu du PDF ({nom_p})", data=contenu_p, file_name=nom_p,
                              mime="application/pdf", width="stretch", key="apercu_pdf_planning")
        nom_eml = f"Mail_suivi_controle_lots_S{semaine_m}_{date_mail}.eml"
        d.download_button(
            "📧 Préparer le mail pour Outlook", type="primary", width="stretch", disabled=not pret,
            data=(messagerie.fichier_outlook(a_valides, cc_valides, objet_mail, corps_mail, pdf, nom_pdf,
                                             pieces_planning)
                  if pret else b""),
            file_name=nom_eml, mime="message/rfc822",
            help="Télécharge un fichier de mail (destinataires, objet, texte et PDF joint) à ouvrir "
                 "dans Outlook. Rien n'est envoyé par l'application.")
        if pret:
            st.info(f"**Comment envoyer :** ① cliquez sur « 📧 Préparer le mail pour Outlook » ; "
                    f"② ouvrez le fichier téléchargé « {nom_eml} » (double-clic) : Outlook affiche un "
                    "nouveau message déjà rempli, avec le ou les PDF joints ; ③ relisez, puis cliquez sur "
                    "**Envoyer** dans Outlook.")
        else:
            st.caption("Le bouton s'active quand au moins un destinataire valide, un objet et un texte "
                       "sont renseignés.")

        with st.expander("Le fichier ne s'ouvre pas comme un nouveau message ? (« nouvel Outlook »)"):
            st.markdown(
                "Le fichier de mail fonctionne avec **Outlook classique** (l'application de bureau "
                "habituelle). Le « nouvel Outlook » de Windows ne sait pas toujours l'ouvrir comme un "
                "message à envoyer. Dans ce cas :\n"
                "1. téléchargez le ou les PDF avec les boutons « ⬇️ Aperçu du PDF » ci-dessus ;\n"
                "2. cliquez sur le bouton ci-dessous : un nouveau message s'ouvre dans votre messagerie, "
                "avec les destinataires et l'objet ;\n"
                "3. ajoutez le ou les PDF en pièce jointe, relisez, puis envoyez.")
            if pret:
                lien, texte_inclus = messagerie.lien_mailto(a_valides, cc_valides, objet_mail, corps_mail)
                st.link_button("✉️ Ouvrir un nouveau message", lien, width="stretch")
                if not texte_inclus:
                    st.caption("Le texte est trop long pour être placé automatiquement : copiez-le "
                               "ci-dessous (bouton de copie en haut à droite du cadre) et collez-le "
                               "dans le message.")
                    st.code(corps_mail, language=None, wrap_lines=True)
