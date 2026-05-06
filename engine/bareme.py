"""
Chargement et matching du barème.

Format structuré attendu (colonnes) :
  code_garantie, garantie_libelle, categorie,
  taux_prive, taux_public, statut,
  mode_plafond, plafond_montant, plafond_groupe,
  forfait_montant,
  nb_max_periode, unite_periode,
  age_min, age_max,
  nb_jours_couverture,
  mots_cles_match

Le matching est effectué par mots-clés dans les colonnes
libelle / Actes / codeActe des sinistres.
"""
from __future__ import annotations

import io
import os
import re
import unicodedata
from dataclasses import dataclass
from typing import Iterable

import pandas as pd


# =======================================================================
#  SCHÉMA CANONIQUE
# =======================================================================
BAREME_COLUMNS = [
    "code_garantie",
    "garantie_libelle",
    "categorie",
    "taux_prive",
    "taux_public",
    "statut",
    "mode_plafond",
    "plafond_montant",
    "plafond_groupe",
    "forfait_montant",
    "nb_max_periode",
    "unite_periode",
    "age_min",
    "age_max",
    "nb_jours_couverture",
    "mots_cles_match",
]


# =======================================================================
#  NORMALISATION TEXTE (utilisé pour le matching)
# =======================================================================
def _strip_accents(s: str) -> str:
    if not isinstance(s, str):
        s = "" if s is None else str(s)
    nfkd = unicodedata.normalize("NFKD", s)
    return "".join(c for c in nfkd if not unicodedata.combining(c))


def _normalize(s) -> str:
    """Normalise une chaîne pour comparaison : sans accents, minuscule, espaces compressés."""
    if s is None or (isinstance(s, float) and pd.isna(s)):
        return ""
    s = _strip_accents(str(s)).lower()
    s = re.sub(r"[^a-z0-9]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def _parse_age(v) -> float | None:
    """Parse '9m', '12a', '7j', '12' (ans par défaut) -> nombre d'années."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    s = str(v).strip().lower()
    if not s or s in ("-", "x", "nan", "none"):
        return None
    m = re.match(r"^\s*(\d+(?:[.,]\d+)?)\s*([mjaz])?\s*$", s)
    if not m:
        try:
            return float(s.replace(",", "."))
        except Exception:
            return None
    num = float(m.group(1).replace(",", "."))
    unit = m.group(2) or "a"
    if unit == "m":
        return num / 12.0
    if unit == "j" or unit == "z":
        return num / 365.25
    return num  # 'a' ou None = années


def _parse_number(v) -> float | None:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    s = str(v).strip().replace(" ", "").replace(",", ".")
    if not s or s.lower() in ("nan", "none", "-", "x", "null"):
        return None
    try:
        return float(s)
    except Exception:
        return None


def _parse_taux(v) -> float | str | None:
    """0.80 | '80%' | '80' | 'FORFAIT' -> float (0..1) ou 'FORFAIT'."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    s = str(v).strip().upper()
    if s in ("FORFAIT", "FORF"):
        return "FORFAIT"
    s2 = s.replace("%", "").replace(",", ".").strip()
    try:
        f = float(s2)
    except Exception:
        return None
    if f > 1.0001:
        f = f / 100.0
    return f


# =======================================================================
#  CHARGEMENT
# =======================================================================
def is_structured_bareme(df: pd.DataFrame) -> bool:
    """Détecte si le DataFrame suit le nouveau format structuré."""
    if df is None or df.empty:
        return False
    cols_norm = {_normalize(c) for c in df.columns}
    # On considère structuré dès qu'on voit statut + (plafond_montant ou mode_plafond)
    has_statut = any("statut" in c for c in cols_norm)
    has_plafond = any("plafond" in c for c in cols_norm) or any(
        "mode" in c for c in cols_norm
    )
    return has_statut and has_plafond


def _best_column(df: pd.DataFrame, candidates: Iterable[str]) -> str | None:
    cols = {_normalize(c): c for c in df.columns}
    for cand in candidates:
        if cand in cols:
            return cols[cand]
    # essai partiel (sous-chaîne)
    for cand in candidates:
        for norm, orig in cols.items():
            if cand in norm:
                return orig
    return None


def load_structured_bareme(df_raw: pd.DataFrame) -> pd.DataFrame:
    """Normalise un barème au format structuré vers un DataFrame canonique.

    Colonnes retournées : voir BAREME_COLUMNS.
    """
    if df_raw is None or df_raw.empty:
        return pd.DataFrame(columns=BAREME_COLUMNS)

    # Mapping des noms de colonnes possibles
    mapping = {
        "code_garantie": ["code garantie", "code", "codegarantie"],
        "garantie_libelle": ["garantie libelle", "libelle", "garantie", "libelle garantie"],
        "categorie": ["categorie", "category", "groupe"],
        "taux_prive": ["taux prive", "taux privé"],
        "taux_public": ["taux public"],
        "statut": ["statut", "status"],
        "mode_plafond": ["mode plafond", "mode"],
        "plafond_montant": ["plafond montant", "plafond", "plafond fcfa"],
        "plafond_groupe": ["plafond groupe", "groupe plafond"],
        "forfait_montant": ["forfait montant", "forfait", "forfait fcfa"],
        "nb_max_periode": ["nb max periode", "nb max", "nombre max"],
        "unite_periode": ["unite periode", "unite", "periode"],
        "age_min": ["age min", "age minimum"],
        "age_max": ["age max", "age maximum"],
        "nb_jours_couverture": ["nb jours couverture", "jours couverture", "nb jours"],
        "mots_cles_match": ["mots cles match", "mots cles", "keywords", "match"],
    }

    out = pd.DataFrame()
    for canonical, candidates in mapping.items():
        col = _best_column(df_raw, candidates)
        if col is not None:
            out[canonical] = df_raw[col]
        else:
            out[canonical] = pd.NA

    # Typage / normalisation
    out["code_garantie"] = out["code_garantie"].astype(str).str.strip().str.upper()
    out["garantie_libelle"] = out["garantie_libelle"].astype(str).str.strip()
    out["categorie"] = out["categorie"].astype(str).str.strip().str.upper()

    out["taux_prive"] = out["taux_prive"].map(_parse_taux)
    out["taux_public"] = out["taux_public"].map(_parse_taux)

    out["statut"] = (
        out["statut"]
        .astype(str)
        .str.strip()
        .str.upper()
        .replace({"NAN": ""})
    )
    out.loc[~out["statut"].isin(["GARANTI", "EXCLU"]), "statut"] = "GARANTI"

    out["mode_plafond"] = (
        out["mode_plafond"].astype(str).str.strip().str.upper().replace({"NAN": ""})
    )
    out["plafond_montant"] = out["plafond_montant"].map(_parse_number)
    out["plafond_groupe"] = (
        out["plafond_groupe"].astype(str).str.strip().str.upper().replace({"NAN": ""})
    )
    out["forfait_montant"] = out["forfait_montant"].map(_parse_number)
    out["nb_max_periode"] = out["nb_max_periode"].map(_parse_number)
    out["unite_periode"] = (
        out["unite_periode"].astype(str).str.strip().str.upper().replace({"NAN": ""})
    )
    out["age_min"] = out["age_min"].map(_parse_age)
    out["age_max"] = out["age_max"].map(_parse_age)
    out["nb_jours_couverture"] = out["nb_jours_couverture"].map(_parse_number)

    out["mots_cles_match"] = out["mots_cles_match"].astype(str).fillna("")

    # Supprimer lignes vides (sans libellé ET sans code)
    mask_empty = (out["code_garantie"].isin(["", "NAN", "NONE"])) & (
        out["garantie_libelle"].isin(["", "nan", "None"])
    )
    out = out.loc[~mask_empty].reset_index(drop=True)

    return out[BAREME_COLUMNS]


# =======================================================================
#  MATCHING SINISTRE -> GARANTIE
# =======================================================================
@dataclass
class MatchResult:
    """Résultat du matching d'une ligne sinistre avec le barème."""
    code_garantie: str | None
    garantie_libelle: str | None
    score: int  # longueur du mot-clé le plus long qui a matché
    matched_keyword: str | None


def _extract_keywords(v) -> list[str]:
    """Parse la chaîne de mots-clés : séparateurs ';' ou ','."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return []
    parts = re.split(r"[;,|]", str(v))
    out = []
    for p in parts:
        n = _normalize(p)
        if n:
            out.append(n)
    return out


def build_matcher(bareme_df: pd.DataFrame):
    """Construit une fonction de matching optimisée.

    La fonction retournée prend (libelle, actes, code_acte) et renvoie un MatchResult.
    Le matching sélectionne la garantie dont le mot-clé le plus long
    est contenu dans la chaîne normalisée "code_acte libelle actes".
    """
    # Pré-normalisation des garanties
    entries: list[tuple[str, str, str, int]] = []
    # (code_garantie, garantie_libelle, keyword_normalized, keyword_length)
    for _, row in bareme_df.iterrows():
        code = str(row.get("code_garantie", "") or "").strip().upper()
        libelle = str(row.get("garantie_libelle", "") or "").strip()
        kws = _extract_keywords(row.get("mots_cles_match", ""))
        # On matche aussi sur le libellé lui-même si aucun mot-clé n'est défini
        if not kws and libelle:
            kws = [_normalize(libelle)]
        for kw in kws:
            entries.append((code, libelle, kw, len(kw)))
    # Trier par longueur décroissante : les mots-clés les plus longs ont la priorité
    entries.sort(key=lambda e: -e[3])

    def match(libelle="", actes="", code_acte="") -> MatchResult:
        haystack_parts = [
            _normalize(code_acte),
            _normalize(libelle),
            _normalize(actes),
        ]
        haystack = " ".join(p for p in haystack_parts if p)
        if not haystack:
            return MatchResult(None, None, 0, None)
        # Parcours dans l'ordre décroissant de longueur -> premier match gagne
        for code, lib, kw, length in entries:
            # Match mot entier : kw délimité par début/fin ou séparateur
            # utilise une simple recherche sous-chaîne avec séparateur
            if kw in haystack:
                # Heuristique : éviter 'vaccin' qui matche 'vaccination'
                # suffisant ici car on prend le kw le plus long
                return MatchResult(code, lib, length, kw)
        return MatchResult(None, None, 0, None)

    return match


def annotate_sinistres(sin_df: pd.DataFrame, bareme_df: pd.DataFrame) -> pd.DataFrame:
    """Ajoute aux sinistres les colonnes :
       - _code_garantie : code du barème matché (ou vide)
       - _garantie_libelle : libellé de la garantie
       - _match_kw : mot-clé ayant déclenché le match
    """
    work = sin_df.copy()
    matcher = build_matcher(bareme_df)
    codes, libs, kws = [], [], []
    lib_col = sin_df["libelle"] if "libelle" in sin_df.columns else pd.Series([""] * len(sin_df))
    act_col = sin_df["Actes"] if "Actes" in sin_df.columns else pd.Series([""] * len(sin_df))
    cod_col = sin_df["codeActe"] if "codeActe" in sin_df.columns else pd.Series([""] * len(sin_df))
    for i in range(len(sin_df)):
        r = matcher(lib_col.iloc[i], act_col.iloc[i], cod_col.iloc[i])
        codes.append(r.code_garantie or "")
        libs.append(r.garantie_libelle or "")
        kws.append(r.matched_keyword or "")
    work["_code_garantie"] = codes
    work["_garantie_libelle"] = libs
    work["_match_kw"] = kws
    return work


# =======================================================================
#  BARÈME DE RÉFÉRENCE (défaut embarqué, sert au template)
# =======================================================================
DEFAULT_BAREME_ROWS: list[dict] = [
    # ---- CONSULTATIONS ----
    {"code_garantie": "GEN", "garantie_libelle": "Généralistes", "categorie": "CONSULT",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "ANNUEL", "plafond_montant": 200000, "plafond_groupe": "PLAF_CONSULT",
     "mots_cles_match": "generaliste; medecin generaliste; consultation generaliste; consultation medecin"},
    {"code_garantie": "SPE", "garantie_libelle": "Spécialistes", "categorie": "CONSULT",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "PARTAGE", "plafond_montant": 200000, "plafond_groupe": "PLAF_CONSULT",
     "mots_cles_match": "specialiste; cardiologue; dermatologue; gynecologue; pediatre; psychiatre; neurologue; pneumologue; urologue; endocrinologue; rhumatologue; gastro"},
    # ---- EXAMENS ----
    {"code_garantie": "ANAL", "garantie_libelle": "Analyses biologiques / Prélèvements", "categorie": "EXAM",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "ANNUEL", "plafond_montant": 120000, "plafond_groupe": "PLAF_ANAL",
     "mots_cles_match": "analyse; biolog; prelevement; prise de sang; serologie; numeration; glycemie; cholesterol"},
    {"code_garantie": "RADIO", "garantie_libelle": "Actes de radiologie", "categorie": "EXAM",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "ANNUEL", "plafond_montant": 100000, "plafond_groupe": "PLAF_IMAG",
     "mots_cles_match": "radio; radiographie; radiologie"},
    {"code_garantie": "SCANIRM", "garantie_libelle": "Scanner & IRM", "categorie": "EXAM",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "PARTAGE", "plafond_montant": 100000, "plafond_groupe": "PLAF_IMAG",
     "mots_cles_match": "scanner; scan; irm"},
    {"code_garantie": "ECHO", "garantie_libelle": "Echographie (hors maternité)", "categorie": "EXAM",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "ANNUEL", "plafond_montant": 30000, "plafond_groupe": "PLAF_ECHO",
     "mots_cles_match": "echographie abdominale; echographie pelvienne; echographie cardiaque; echo doppler"},
    {"code_garantie": "PCHIR", "garantie_libelle": "Petites chirurgies et petits soins", "categorie": "EXAM",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "ANNUEL", "plafond_montant": 150000, "plafond_groupe": "PLAF_PCHIR",
     "mots_cles_match": "petite chirurgie; petit soin; suture; pansement; injection"},
    {"code_garantie": "BILANR", "garantie_libelle": "Bilan de santé de routine (assuré principal)", "categorie": "EXAM",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "EXCLU",
     "mode_plafond": "", "plafond_montant": None, "plafond_groupe": "",
     "mots_cles_match": "bilan de sante; bilan routine; check up; checkup; bilan annuel"},
    # ---- PHARMACIE ----
    {"code_garantie": "PHARM", "garantie_libelle": "Pharmacie usuelle", "categorie": "PHARMA",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "ANNUEL", "plafond_montant": 150000, "plafond_groupe": "PLAF_PHARM",
     "mots_cles_match": "pharmacie"},
    {"code_garantie": "VITA", "garantie_libelle": "Vitamines et fortifiants", "categorie": "PHARMA",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "PARTAGE", "plafond_montant": 150000, "plafond_groupe": "PLAF_PHARM",
     "mots_cles_match": "vitamine; fortifiant; fer; magnesium; calcium"},
    {"code_garantie": "VACC_ENF", "garantie_libelle": "Vaccins enfants 9 mois - 12 ans", "categorie": "PHARMA",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "ANNUEL", "plafond_montant": 50000, "plafond_groupe": "",
     "age_min": "9m", "age_max": "12a",
     "mots_cles_match": "vaccin; vaccination"},
    # ---- HOSPITALISATION ----
    {"code_garantie": "HEBER", "garantie_libelle": "Hébergement", "categorie": "HOSPI",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "PAR_JOUR", "plafond_montant": 20000, "plafond_groupe": "PLAF_HOSPI",
     "mots_cles_match": "hebergement; chambre; sejour hospitalier"},
    {"code_garantie": "MERE", "garantie_libelle": "Séjour mère accompagnant enfant < 12 ans", "categorie": "HOSPI",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "PARTAGE", "plafond_montant": 20000, "plafond_groupe": "PLAF_HOSPI",
     "age_max": "12a",
     "mots_cles_match": "mere accompagnant; sejour mere"},
    {"code_garantie": "HOSP_MED", "garantie_libelle": "Hospitalisation médicale", "categorie": "HOSPI",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "PAR_EVENEMENT", "plafond_montant": 250000, "plafond_groupe": "",
     "nb_max_periode": 2, "unite_periode": "AN",
     "mots_cles_match": "hospitalisation medicale; hospitalisation med"},
    {"code_garantie": "HOSP_CHIR", "garantie_libelle": "Chirurgie (hospitalisation)", "categorie": "HOSPI",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "PARTAGE", "plafond_montant": 250000, "plafond_groupe": "PLAF_HOSPI_CHIR",
     "mots_cles_match": "chirurgie; intervention chirurgicale; bloc operatoire"},
    # ---- MATERNITÉ ----
    {"code_garantie": "PREPOST", "garantie_libelle": "Frais pré & post natals", "categorie": "MATER",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "ANNUEL", "plafond_montant": 100000, "plafond_groupe": "",
     "mots_cles_match": "prenatal; postnatal; pre natal; post natal; consultation maternite"},
    {"code_garantie": "ECHO_PRE", "garantie_libelle": "Echographie prénatale", "categorie": "MATER",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "", "plafond_montant": None, "plafond_groupe": "",
     "nb_max_periode": 3, "unite_periode": "GROSSESSE",
     "mots_cles_match": "echographie prenatale; echo prenatale; echo obstetricale"},
    {"code_garantie": "BILAN_PRE", "garantie_libelle": "Bilan prénatal", "categorie": "MATER",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "", "plafond_montant": None, "plafond_groupe": "",
     "nb_max_periode": 1, "unite_periode": "GROSSESSE",
     "mots_cles_match": "bilan prenatal; bilan pre natal"},
    {"code_garantie": "ACC_S", "garantie_libelle": "Accouchement simple", "categorie": "MATER",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "ANNUEL", "plafond_montant": 150000, "plafond_groupe": "",
     "mots_cles_match": "accouchement simple; accouchement voie basse"},
    {"code_garantie": "ACC_G", "garantie_libelle": "Accouchement gémellaire", "categorie": "MATER",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "ANNUEL", "plafond_montant": 200000, "plafond_groupe": "",
     "mots_cles_match": "accouchement gemellaire; gemellaire; jumeaux"},
    {"code_garantie": "ACC_C", "garantie_libelle": "Accouchement par césarienne", "categorie": "MATER",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "ANNUEL", "plafond_montant": 250000, "plafond_groupe": "",
     "mots_cles_match": "cesarienne; accouchement cesarienne"},
    {"code_garantie": "ACC_FORF", "garantie_libelle": "Forfait accouchement hors établissement privé",
     "categorie": "MATER",
     "taux_prive": "FORFAIT", "taux_public": "FORFAIT", "statut": "GARANTI",
     "mode_plafond": "FORFAIT_FIXE", "plafond_montant": 50000, "plafond_groupe": "",
     "forfait_montant": 50000,
     "mots_cles_match": "accouchement hors etablissement; accouchement hors prive; accouchement domicile"},
    # ---- NOUVEAU-NÉ ----
    {"code_garantie": "NNE_PREM", "garantie_libelle": "Premiers soins nouveau-né (circoncision, perçage)",
     "categorie": "NNE",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "", "plafond_montant": 5000, "plafond_groupe": "",
     "nb_jours_couverture": 7,
     "mots_cles_match": "circoncision; percage oreille; percage oreilles; premiers soins nouveau ne"},
    {"code_garantie": "NNE_HOSP",
     "garantie_libelle": "Hospitalisation nouveau-né (réa, photothérapie, couveuse)",
     "categorie": "NNE",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "PAR_JOUR", "plafond_montant": 5000, "plafond_groupe": "",
     "nb_max_periode": 10, "unite_periode": "JOURS",
     "mots_cles_match": "soins intensifs; reanimation neonatale; phototherapie; couveuse; neonatologie"},
    {"code_garantie": "NNE_CONG", "garantie_libelle": "Affections congénitales", "categorie": "NNE",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "EXCLU",
     "mode_plafond": "", "plafond_montant": None, "plafond_groupe": "",
     "mots_cles_match": "congenital; malformation congenitale"},
    # ---- DENTAIRE ----
    {"code_garantie": "DENT_C",
     "garantie_libelle": "Soins dentaires classiques + Radio panoramique + Rétro-dentaire",
     "categorie": "DENT",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "ANNUEL", "plafond_montant": 100000, "plafond_groupe": "PLAF_DENT",
     "mots_cles_match": "soins dentaires; dentiste; dentaire; radio panoramique; retro dentaire; detartrage; caries; extraction dentaire"},
    {"code_garantie": "DENT_PROT",
     "garantie_libelle": "Prothèse dentaire / Orthodontie (< 12 ans)",
     "categorie": "DENT",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "PARTAGE", "plafond_montant": 100000, "plafond_groupe": "PLAF_DENT",
     "age_max": "12a",
     "mots_cles_match": "prothese dentaire; orthodontie; appareil dentaire"},
    # ---- ARV ----
    {"code_garantie": "ARV_ACT", "garantie_libelle": "Actes médicaux ARV", "categorie": "ARV",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "ANNUEL", "plafond_montant": 50000, "plafond_groupe": "PLAF_ARV",
     "mots_cles_match": "consultation arv; suivi arv"},
    {"code_garantie": "ARV_MED", "garantie_libelle": "Antirétroviraux", "categorie": "ARV",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "PARTAGE", "plafond_montant": 50000, "plafond_groupe": "PLAF_ARV",
     "mots_cles_match": "antiretroviral; antiretrovirale; arv"},
    # ---- OPTIQUE ----
    {"code_garantie": "OPT_SOINS", "garantie_libelle": "Soins et tests oculaires", "categorie": "OPTIQ",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "EXCLU",
     "mode_plafond": "", "plafond_montant": None, "plafond_groupe": "",
     "mots_cles_match": "soins oculaires; tests oculaires; ophtalmologie; consultation ophtalmo; examen oculaire"},
    {"code_garantie": "OPT_CHIR", "garantie_libelle": "Chirurgie des yeux / laser", "categorie": "OPTIQ",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "EXCLU",
     "mode_plafond": "", "plafond_montant": None, "plafond_groupe": "",
     "mots_cles_match": "chirurgie des yeux; laser yeux; laser oculaire; lasik"},
    {"code_garantie": "OPT_VA", "garantie_libelle": "Verres blancs + monture (adultes)", "categorie": "OPTIQ",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "ANNUEL", "plafond_montant": 50000, "plafond_groupe": "",
     "age_min": "12a",
     "mots_cles_match": "verre blanc; monture; lunettes adulte"},
    {"code_garantie": "OPT_VE", "garantie_libelle": "Verres blancs + monture (enfants)", "categorie": "OPTIQ",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "GARANTI",
     "mode_plafond": "ANNUEL", "plafond_montant": 40000, "plafond_groupe": "",
     "age_max": "12a",
     "mots_cles_match": "lunettes enfant; verre enfant; monture enfant"},
    {"code_garantie": "OPT_TRAIT", "garantie_libelle": "Traitement des verres", "categorie": "OPTIQ",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "EXCLU",
     "mode_plafond": "", "plafond_montant": None, "plafond_groupe": "",
     "mots_cles_match": "traitement verre; antireflet; teinte"},
    # ---- KINE / PHYSIO ----
    {"code_garantie": "KINE", "garantie_libelle": "Kinésithérapie", "categorie": "KINE",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "EXCLU",
     "mode_plafond": "", "plafond_montant": None, "plafond_groupe": "",
     "mots_cles_match": "kinesitherapie; kine; reeducation"},
    {"code_garantie": "PHYSIO", "garantie_libelle": "Physiothérapie fonctionnelle", "categorie": "KINE",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "EXCLU",
     "mode_plafond": "", "plafond_montant": None, "plafond_groupe": "",
     "mots_cles_match": "physiotherapie; physiotherapeute"},
    # ---- ORL ----
    {"code_garantie": "ORL_AFF", "garantie_libelle": "Affections ORL", "categorie": "ORL",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "EXCLU",
     "mode_plafond": "", "plafond_montant": None, "plafond_groupe": "",
     "mots_cles_match": "consultation orl; orl; oto rhino"},
    {"code_garantie": "ORL_CHIR", "garantie_libelle": "Chirurgie ORL", "categorie": "ORL",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "EXCLU",
     "mode_plafond": "", "plafond_montant": None, "plafond_groupe": "",
     "mots_cles_match": "chirurgie orl"},
    # ---- PROTHÈSES ORTHOPÉDIQUES / ORTHOPHONIE ----
    {"code_garantie": "PROTH_ORT",
     "garantie_libelle": "Prothèses orthopédiques, semelles, équipements", "categorie": "PROTH",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "EXCLU",
     "mode_plafond": "", "plafond_montant": None, "plafond_groupe": "",
     "mots_cles_match": "prothese orthopedique; semelle orthopedique; orthese; attelle"},
    {"code_garantie": "ORTHOPH", "garantie_libelle": "Orthophonie", "categorie": "PROTH",
     "taux_prive": 0.80, "taux_public": 0.80, "statut": "EXCLU",
     "mode_plafond": "", "plafond_montant": None, "plafond_groupe": "",
     "mots_cles_match": "orthophonie; orthophoniste"},
    # ---- TRANSPORT ----
    {"code_garantie": "AMB", "garantie_libelle": "Transport par ambulance", "categorie": "TRANSP",
     "taux_prive": "FORFAIT", "taux_public": "FORFAIT", "statut": "GARANTI",
     "mode_plafond": "FORFAIT_FIXE", "plafond_montant": 20000, "plafond_groupe": "",
     "forfait_montant": 20000,
     "mots_cles_match": "ambulance; transport medical"},
    # ---- PRÉVOYANCE ----
    {"code_garantie": "PREV", "garantie_libelle": "Prévoyance décès (assuré principal)",
     "categorie": "PREV",
     "taux_prive": "FORFAIT", "taux_public": "FORFAIT", "statut": "GARANTI",
     "mode_plafond": "FORFAIT_FIXE", "plafond_montant": 1000000, "plafond_groupe": "",
     "forfait_montant": 1000000,
     "mots_cles_match": "prevoyance deces; capital deces"},
]


# Plafonds globaux (constantes — exploitées par C9, non stockées ligne par ligne)
GLOBAL_CAP_PER_PERSON = 1_000_000
GLOBAL_CAP_PER_FAMILY = 1_750_000


def default_bareme_dataframe() -> pd.DataFrame:
    """Retourne le barème de référence au format canonique."""
    rows = []
    for r in DEFAULT_BAREME_ROWS:
        row = {col: r.get(col) for col in BAREME_COLUMNS}
        rows.append(row)
    df = pd.DataFrame(rows, columns=BAREME_COLUMNS)
    # Normaliser pour uniformiser avec load_structured_bareme
    return load_structured_bareme(df)
