"""
Génère les rapports PDF et Excel après exécution de tous les contrôles d'audit.
Met l'accent sur le MONTANT ÉCONOMISÉ grâce à l'audit.
"""
from __future__ import annotations

import io
import os
from datetime import datetime
from typing import Any

import pandas as pd

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm, mm
from reportlab.lib.utils import ImageReader
from reportlab.platypus import (
    Image,
    KeepTogether,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

# Chemin du logo Leadway (situé à la racine du projet)
_MODULE_DIR = os.path.dirname(os.path.abspath(__file__))
_PROJECT_ROOT = os.path.dirname(_MODULE_DIR)
LOGO_PATH = os.path.join(_PROJECT_ROOT, "logo_leadway.png")


# =======================================================================
#  THÈME COULEURS (identique à l'UI Streamlit)
# =======================================================================
CONTROL_META: dict[str, dict[str, Any]] = {
    "C0": {
        "title": "NON MATCHÉS",
        "subtitle": "Sinistres non reconnus par le barème",
        "desc": "Identifie les lignes de sinistres (actes ou garanties) qui n'ont pas pu être associées au barème de prestation chargé, signalant un mot-clé manquant ou un problème de paramétrage.",
        "color": colors.HexColor("#4b5563"),
        "color_soft": colors.HexColor("#f3f4f6"),
    },
    "C1": {
        "title": "CONTRÔLE D'EXISTENCE",
        "subtitle": "Assurés remboursés mais absents de la base Production",
        "desc": "Vérifie que les personnes ayant bénéficié d'un remboursement (via MatriculeA) sont bien présentes et correctement référencées dans la base des assurés (fichier Production).",
        "color": colors.HexColor("#dc2626"),
        "color_soft": colors.HexColor("#fee2e2"),
    },
    "C2": {
        "title": "CONTRÔLE DE VALIDITÉ",
        "subtitle": "Date de soins hors période de couverture (Entrée → Échéance)",
        "desc": "S'assure que la prestation médicale a été réalisée pendant la période de validité du contrat de l'assuré (strictement entre sa date d'entrée et sa date d'échéance).",
        "color": colors.HexColor("#1e40af"),
        "color_soft": colors.HexColor("#dbeafe"),
    },
    "C3": {
        "title": "DOUBLONS STRICTS",
        "subtitle": "Même assuré + même date + même acte + même médecin",
        "desc": "Détecte les doublons exacts sur une même journée pour un même acte et un même praticien. Indique de potentiels paiements en double.",
        "color": colors.HexColor("#ea580c"),
        "color_soft": colors.HexColor("#ffedd5"),
    },
    "C4": {
        "title": "RÈGLE DES 15 JOURS",
        "subtitle": "Récidive d'un même acte dans un intervalle < 15 jours",
        "desc": "Identifie la répétition suspecte d'un même acte pour le même assuré dans un laps de temps anormalement court, ce qui peut indiquer un abus de facturation.",
        "color": colors.HexColor("#7c3aed"),
        "color_soft": colors.HexColor("#ede9fe"),
    },
    "C5": {
        "title": "CARENCE MATERNITÉ (270 J)",
        "subtitle": "Acte maternité remboursé avant le délai de carence",
        "desc": "Contrôle que les actes liés à la maternité ou grossesse ne sont remboursés qu'après une période de carence minimale de 270 jours à compter de l'entrée de l'assurée.",
        "color": colors.HexColor("#db2777"),
        "color_soft": colors.HexColor("#fce7f3"),
    },
    "C6": {
        "title": "TICKET MODÉRATEUR / BARÈME",
        "subtitle": "Écart entre remboursement effectif et barème contractuel",
        "desc": "Vérifie la cohérence mathématique entre le montant réclamé, le ticket modérateur et le remboursement effectivement calculé au vu du taux prévu par le barème.",
        "color": colors.HexColor("#059669"),
        "color_soft": colors.HexColor("#d1fae5"),
    },
    "C7": {
        "title": "ACTES EXCLUS",
        "subtitle": "Remboursement d'un acte dont le statut est EXCLU",
        "desc": "Isole les prestations remboursées à tort alors qu'elles correspondent à des actes expressément exclus de la couverture dans le paramétrage du barème.",
        "color": colors.HexColor("#be123c"),
        "color_soft": colors.HexColor("#ffe4e6"),
    },
    "C8": {
        "title": "PLAFONDS ANNUELS",
        "subtitle": "Dépassement du plafond annuel de la garantie ou du groupe",
        "desc": "Alerte sur les dépassements des enveloppes financières ou plafonds annuels définis pour une garantie spécifique ou un groupe de garanties mutualisées.",
        "color": colors.HexColor("#b45309"),
        "color_soft": colors.HexColor("#fef3c7"),
    },
    "C9": {
        "title": "PLAFOND GLOBAL",
        "subtitle": "Dépassement du plafond global Personne ou Famille",
        "desc": "Vérifie que le cumul total des remboursements ne dépasse pas les limites globales ultimes fixées par individu ou par foyer familial sur l'année.",
        "color": colors.HexColor("#4338ca"),
        "color_soft": colors.HexColor("#e0e7ff"),
    },
    "C10": {
        "title": "FRÉQUENCE D'ACTES",
        "subtitle": "Dépassement du nombre maximum d'actes par période",
        "desc": "Contrôle la fréquence limite (quantité maximale d'actes) autorisée selon le barème (par an, par grossesse, par séjour hospitalier ou par jour).",
        "color": colors.HexColor("#c2410c"),
        "color_soft": colors.HexColor("#ffedd5"),
    },
    "C11": {
        "title": "COHÉRENCE D'ÂGE",
        "subtitle": "Acte remboursé hors des limites d'âge de la garantie",
        "desc": "S'assure que l'âge calculé du patient au moment des soins est conforme aux limites d'âge (min et max) prévues par la garantie ciblée.",
        "color": colors.HexColor("#0f766e"),
        "color_soft": colors.HexColor("#ccfbf1"),
    },
    "C11_DIAG": {
        "title": "DIAGNOSTIC ÂGE",
        "subtitle": "Condition d'âge exigée, mais date de naissance absente",
        "desc": "Signale les sinistres pour lesquels la date de naissance est manquante dans les données, empêchant ainsi le déclenchement d'une règle de limite d'âge existante.",
        "color": colors.HexColor("#0f766e"),
        "color_soft": colors.HexColor("#ccfbf1"),
    },
    "C12": {
        "title": "FORFAITS FIXES",
        "subtitle": "Montant remboursé ne correspondant pas au forfait autorisé",
        "desc": "Analyse les garanties soumises à un remboursement forfaitaire strict, signalant les prestations dont le montant remboursé excède ou n'atteint pas ce forfait contractuel.",
        "color": colors.HexColor("#6d28d9"),
        "color_soft": colors.HexColor("#f3e8ff"),
    },
    "C13": {
        "title": "NOUVEAU-NÉ",
        "subtitle": "Soins du nouveau-né au-delà de la période de couverture",
        "desc": "Vérifie que la prise en charge spéciale des nouveau-nés n'est octroyée que durant le nombre de jours stricts alloués immédiatement après la date de naissance.",
        "color": colors.HexColor("#a21caf"),
        "color_soft": colors.HexColor("#fae8ff"),
    },
}


# =======================================================================
#  CALCUL DES MONTANTS ÉCONOMISÉS
# =======================================================================
def compute_amount_saved(code: str, df: pd.DataFrame | None) -> float:
    """Montant récupérable / économisé grâce au contrôle."""
    if df is None or len(df) == 0:
        return 0.0

    if code == "C3":
        if "_group_id" in df.columns and "Remboursé" in df.columns:
            return float(
                df.groupby("_group_id")["Remboursé"]
                .apply(lambda s: s.sum() - s.iloc[0])
                .sum()
            )
        return 0.0

    if code in ("C6", "C8", "C9", "C10", "C12"):
        if "Ecart_FCFA" in df.columns:
            return float(df.loc[df["Ecart_FCFA"] > 0, "Ecart_FCFA"].sum())
        return 0.0

    if "Remboursé" in df.columns:
        return float(pd.to_numeric(df["Remboursé"], errors="coerce").fillna(0).sum())

    return 0.0


def compute_n_persons(df: pd.DataFrame | None) -> int:
    if df is None or len(df) == 0:
        return 0
    if "MatriculeA" in df.columns:
        return int(df["MatriculeA"].nunique())
    return int(len(df))


def build_synthesis_rows(results: dict[str, pd.DataFrame]) -> list[dict]:
    rows = []
    codes_all = ["C0", "C1", "C2", "C3", "C4", "C5", "C6", "C7", "C8", "C9", "C10", "C11", "C11_DIAG", "C12", "C13"]
    for code in codes_all:
        if code not in results:
            continue
        df = results[code]
        meta = CONTROL_META[code]
        rows.append(
            {
                "code": code,
                "title": meta["title"],
                "subtitle": meta["subtitle"],
                "n_anomalies": int(len(df)) if df is not None else 0,
                "n_persons": compute_n_persons(df),
                "amount_saved": compute_amount_saved(code, df),
            }
        )
    return rows


# =======================================================================
#  FORMATAGE
# =======================================================================
def _fmt_fcfa(x: float) -> str:
    try:
        return f"{float(x):,.0f} FCFA".replace(",", " ")
    except Exception:
        return "0 FCFA"


def _fmt_int(x) -> str:
    try:
        return f"{int(x):,}".replace(",", " ")
    except Exception:
        return str(x)


def _fmt_date(v) -> str:
    if pd.isna(v):
        return ""
    try:
        return pd.to_datetime(v).strftime("%d/%m/%Y")
    except Exception:
        return str(v)


def _short_name(v) -> str:
    """Raccourcit un nom complet aux 2 premiers mots.

    Ex: 'KOFFI AKA JEAN' -> 'KOFFI AKA'.
    """
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    parts = str(v).strip().split()
    if not parts:
        return ""
    return " ".join(parts[:2])


# =======================================================================
#  CONSTRUCTION UNIFORME DES TABLEAUX (partagée PDF + Excel)
# =======================================================================
# Schéma des colonnes par contrôle : (nom_colonne, type)
# type ∈ {"int", "str", "date", "amount", "pct", "signed_amount"}
CONTROL_TABLE_SCHEMA: dict[str, list[tuple[str, str]]] = {
    "C0": [
        ("#", "int"),
        ("Ligne", "int"),
        ("MatriculeA", "str"),
        ("Patient", "str"),
        ("Acte", "str"),
        ("Libellé", "str"),
        ("Remboursé", "amount"),
    ],
    "C1": [
        ("#", "int"),
        ("Ligne", "int"),
        ("MatriculeA", "str"),
        ("Patient", "str"),
        ("Statut", "str"),
        ("Acte", "str"),
    ],
    "C2": [
        ("#", "int"),
        ("Ligne", "int"),
        ("MatriculeA", "str"),
        ("Patient", "str"),
        ("Soins", "date"),
        ("Entrée", "date"),
        ("Échéance", "date"),
        ("Acte", "str"),
        ("Remboursé", "amount"),
    ],
    "C3": [
        ("#", "int"),
        ("Gr", "str"),
        ("Ligne", "int"),
        ("MatriculeA", "str"),
        ("Patient", "str"),
        ("Soins", "date"),
        ("Acte", "str"),
        ("Médecin", "str"),
        ("Remboursé", "amount"),
    ],
    "C4": [
        ("#", "int"),
        ("Ligne", "int"),
        ("MatriculeA", "str"),
        ("Patient", "str"),
        ("Acte", "str"),
        ("Préc.", "date"),
        ("Soins", "date"),
        ("Écart (j)", "int"),
        ("Remboursé", "amount"),
    ],
    "C5": [
        ("#", "int"),
        ("Ligne", "int"),
        ("MatriculeA", "str"),
        ("Patient", "str"),
        ("Entrée", "date"),
        ("Soins", "date"),
        ("Ancien. (j)", "int"),
        ("Acte", "str"),
        ("Remboursé", "amount"),
    ],
    "C6": [
        ("#", "int"),
        ("Ligne", "int"),
        ("MatriculeA", "str"),
        ("Patient", "str"),
        ("Acte", "str"),
        ("Réclamé", "amount"),
        ("Taux", "pct"),
        ("Remboursé", "amount"),
        ("Écart", "signed_amount"),
    ],
    "C7": [
        ("#", "int"),
        ("Ligne", "int"),
        ("MatriculeA", "str"),
        ("Patient", "str"),
        ("Soins", "date"),
        ("Acte", "str"),
        ("Garantie", "str"),
        ("Remboursé", "amount"),
    ],
    "C8": [
        ("#", "int"),
        ("Ligne", "int"),
        ("MatriculeA", "str"),
        ("Patient", "str"),
        ("Enveloppe", "str"),
        ("Plafond", "amount"),
        ("Épuisé", "amount"),
        ("Dépassement", "signed_amount"),
    ],
    "C9": [
        ("#", "int"),
        ("Ligne", "int"),
        ("MatriculeA", "str"),
        ("Patient", "str"),
        ("Plaf. Pers", "amount"),
        ("Plaf. Fam", "amount"),
        ("Dépassement", "signed_amount"),
    ],
    "C10": [
        ("#", "int"),
        ("Ligne", "int"),
        ("MatriculeA", "str"),
        ("Patient", "str"),
        ("Garantie", "str"),
        ("Période", "str"),
        ("Compte", "int"),
        ("Limite", "int"),
        ("Remboursé", "amount"),
    ],
    "C11": [
        ("#", "int"),
        ("Ligne", "int"),
        ("MatriculeA", "str"),
        ("Patient", "str"),
        ("Garantie", "str"),
        ("Soins", "date"),
        ("Règle", "str"),
        ("Remboursé", "amount"),
    ],
    "C11_DIAG": [
        ("#", "int"),
        ("Ligne", "int"),
        ("MatriculeA", "str"),
        ("Patient", "str"),
        ("Garantie", "str"),
        ("Soins", "date"),
        ("Règle", "str"),
        ("Remboursé", "amount"),
    ],
    "C12": [
        ("#", "int"),
        ("Ligne", "int"),
        ("MatriculeA", "str"),
        ("Patient", "str"),
        ("Garantie", "str"),
        ("Forfait", "amount"),
        ("Remboursé", "amount"),
        ("Écart", "signed_amount"),
    ],
    "C13": [
        ("#", "int"),
        ("Ligne", "int"),
        ("MatriculeA", "str"),
        ("Patient", "str"),
        ("Garantie", "str"),
        ("Soins", "date"),
        ("Jours Naiss.", "int"),
        ("Remboursé", "amount"),
    ],
}


def _build_control_dataframe(code: str, df: pd.DataFrame) -> pd.DataFrame:
    """Construit le DataFrame typé et uniforme utilisé à la fois par le PDF
    et par le fichier Excel. Les noms Patient sont tronqués aux 2 premiers mots.
    """
    if df is None or len(df) == 0:
        return pd.DataFrame(columns=[c for c, _ in CONTROL_TABLE_SCHEMA.get(code, [])])

    d = df.copy()

    if code == "C1" and "MatriculeA" in d.columns:
        sort_col = "Ligne_Excel" if "Ligne_Excel" in d.columns else None
        if sort_col:
            d = d.sort_values(sort_col)
        d = d.drop_duplicates("MatriculeA", keep="first")

    n = len(d)

    def _int(name):
        if name in d.columns:
            return pd.to_numeric(d[name], errors="coerce").fillna(0).astype(int).tolist()
        return [0] * n

    def _num(name):
        if name in d.columns:
            return pd.to_numeric(d[name], errors="coerce").fillna(0).tolist()
        return [0.0] * n

    def _str(name):
        if name in d.columns:
            return d[name].astype(str).fillna("").tolist()
        return [""] * n

    def _dt(name):
        if name in d.columns:
            s = pd.to_datetime(d[name], errors="coerce")
            return [v if pd.notna(v) else None for v in s]
        return [None] * n

    out = pd.DataFrame({"#": list(range(1, n + 1))})

    if code == "C0":
        out["Ligne"] = _int("Ligne_Excel")
        out["MatriculeA"] = _str("MatriculeA")
        out["Patient"] = [_short_name(x) for x in _str("Patient")]
        out["Acte"] = _str("codeActe")
        out["Libellé"] = _str("libelle")
        out["Remboursé"] = _num("Remboursé")

    elif code == "C1":
        out["Ligne"] = _int("Ligne_Excel")
        out["MatriculeA"] = _str("MatriculeA")
        out["Patient"] = [_short_name(x) for x in _str("Patient")]
        out["Statut"] = _str("Statut")
        out["Acte"] = _str("codeActe")

    elif code == "C2":
        out["Ligne"] = _int("Ligne_Excel")
        out["MatriculeA"] = _str("MatriculeA")
        out["Patient"] = [_short_name(x) for x in _str("Patient")]
        out["Soins"] = _dt("DatedeSoins")
        out["Entrée"] = _dt("Entrée")
        out["Échéance"] = _dt("Echéance")
        out["Acte"] = _str("codeActe")
        out["Remboursé"] = _num("Remboursé")

    elif code == "C3":
        gr_ids = _int("_group_id") if "_group_id" in d.columns else [0] * n
        out["Gr"] = [f"G{i}" for i in gr_ids]
        out["Ligne"] = _int("Ligne_Excel")
        out["MatriculeA"] = _str("MatriculeA")
        out["Patient"] = [_short_name(x) for x in _str("Patient")]
        out["Soins"] = _dt("DatedeSoins")
        out["Acte"] = _str("codeActe")
        out["Médecin"] = _str("Medecin")
        out["Remboursé"] = _num("Remboursé")

    elif code == "C4":
        out["Ligne"] = _int("Ligne_Excel")
        out["MatriculeA"] = _str("MatriculeA")
        out["Patient"] = [_short_name(x) for x in _str("Patient")]
        out["Acte"] = _str("codeActe")
        out["Préc."] = _dt("Date_Precedente")
        out["Soins"] = _dt("DatedeSoins")
        out["Écart (j)"] = _int("Intervalle_Jours")
        out["Remboursé"] = _num("Remboursé")

    elif code == "C5":
        out["Ligne"] = _int("Ligne_Excel")
        out["MatriculeA"] = _str("MatriculeA")
        out["Patient"] = [_short_name(x) for x in _str("Patient")]
        out["Entrée"] = _dt("Date_Entree")
        out["Soins"] = _dt("DatedeSoins")
        out["Ancien. (j)"] = _int("Jours_Depuis_Entree")
        out["Acte"] = _str("codeActe")
        out["Remboursé"] = _num("Remboursé")

    elif code == "C6":
        out["Ligne"] = _int("Ligne_Excel")
        out["MatriculeA"] = _str("MatriculeA")
        out["Patient"] = [_short_name(x) for x in _str("Patient")]
        out["Acte"] = _str("codeActe")
        out["Réclamé"] = _num("Reclamé")
        out["Taux"] = _num("Taux_Bareme")
        out["Remboursé"] = _num("Remboursé")
        out["Écart"] = _num("Ecart_FCFA")

    elif code == "C7":
        out["Ligne"] = _int("Ligne_Excel")
        out["MatriculeA"] = _str("MatriculeA")
        out["Patient"] = [_short_name(x) for x in _str("Patient")]
        out["Soins"] = _dt("DatedeSoins")
        out["Acte"] = _str("codeActe")
        out["Garantie"] = _str("Garantie")
        out["Remboursé"] = _num("Remboursé")

    elif code == "C8":
        out["Ligne"] = _int("Ligne_Excel")
        out["MatriculeA"] = _str("MatriculeA")
        out["Patient"] = [_short_name(x) for x in _str("Patient")]
        out["Enveloppe"] = _str("Enveloppe")
        out["Plafond"] = _num("Plafond")
        out["Épuisé"] = _num("Montant_Epuisé")
        out["Dépassement"] = _num("Ecart_FCFA")

    elif code == "C9":
        out["Ligne"] = _int("Ligne_Excel")
        out["MatriculeA"] = _str("MatriculeA")
        out["Patient"] = [_short_name(x) for x in _str("Patient")]
        out["Plaf. Pers"] = _num("Plafond_Pers")
        out["Plaf. Fam"] = _num("Plafond_Fam")
        out["Dépassement"] = _num("Ecart_FCFA")

    elif code == "C10":
        out["Ligne"] = _int("Ligne_Excel")
        out["MatriculeA"] = _str("MatriculeA")
        out["Patient"] = [_short_name(x) for x in _str("Patient")]
        out["Garantie"] = _str("Garantie")
        out["Période"] = _str("Période")
        out["Compte"] = _int("Compte")
        out["Limite"] = _int("Limite")
        out["Remboursé"] = _num("Remboursé")

    elif code == "C11":
        out["Ligne"] = _int("Ligne_Excel")
        out["MatriculeA"] = _str("MatriculeA")
        out["Patient"] = [_short_name(x) for x in _str("Patient")]
        out["Garantie"] = _str("Garantie")
        out["Soins"] = _dt("DatedeSoins")
        out["Règle"] = _str("Règle")
        out["Remboursé"] = _num("Remboursé")

    elif code == "C11_DIAG":
        out["Ligne"] = _int("Ligne_Excel")
        out["MatriculeA"] = _str("MatriculeA")
        out["Patient"] = [_short_name(x) for x in _str("Patient")]
        out["Garantie"] = _str("Garantie")
        out["Soins"] = _dt("DatedeSoins")
        out["Règle"] = _str("Règle")
        out["Remboursé"] = _num("Remboursé")

    elif code == "C12":
        out["Ligne"] = _int("Ligne_Excel")
        out["MatriculeA"] = _str("MatriculeA")
        out["Patient"] = [_short_name(x) for x in _str("Patient")]
        out["Garantie"] = _str("Garantie")
        out["Forfait"] = _num("Montant_Forfait")
        out["Remboursé"] = _num("Remboursé")
        out["Écart"] = _num("Ecart_FCFA")

    elif code == "C13":
        out["Ligne"] = _int("Ligne_Excel")
        out["MatriculeA"] = _str("MatriculeA")
        out["Patient"] = [_short_name(x) for x in _str("Patient")]
        out["Garantie"] = _str("Garantie")
        out["Soins"] = _dt("DatedeSoins")
        out["Jours Naiss."] = _int("Jours_Depuis_Naissance")
        out["Remboursé"] = _num("Remboursé")

    return out


# =======================================================================
#  GÉNÉRATION EXCEL
# =======================================================================
def _hex_no_hash(c) -> str:
    """Convertit une couleur ReportLab -> hex string '#rrggbb' sans le '#'."""
    try:
        return c.hexval()[-6:].upper()
    except Exception:
        s = str(c).lstrip("#")
        return s[-6:].upper() if s else "000000"


# Largeurs de colonnes (caractères) pour Excel, par contrôle
CONTROL_XLSX_WIDTHS: dict[str, list[float]] = {
    "C0": [6, 9, 16, 28, 10, 32, 16],
    "C1": [6, 9, 16, 32, 18, 14],
    "C2": [6, 9, 16, 32, 13, 13, 13, 10, 16],
    "C3": [6, 6, 9, 16, 28, 13, 10, 26, 16],
    "C4": [6, 9, 16, 28, 10, 13, 13, 10, 16],
    "C5": [6, 9, 16, 28, 13, 13, 11, 10, 16],
    "C6": [6, 9, 16, 28, 10, 14, 8, 14, 16],
    "C7": [6, 9, 16, 28, 13, 10, 28, 16],
    "C8": [6, 9, 16, 28, 22, 16, 16, 16],
    "C9": [6, 9, 16, 28, 18, 18, 18],
    "C10": [6, 9, 16, 28, 28, 10, 10, 10, 16],
    "C11": [6, 9, 16, 28, 28, 13, 28, 16],
    "C11_DIAG": [6, 9, 16, 28, 28, 13, 28, 16],
    "C12": [6, 9, 16, 28, 28, 16, 16, 16],
    "C13": [6, 9, 16, 28, 28, 13, 10, 16],
}


def build_excel(results: dict[str, pd.DataFrame]) -> bytes:
    """Excel: feuille 'Synthèse' + une feuille détaillée par contrôle.

    Les feuilles détaillées reprennent exactement les colonnes du PDF et
    utilisent la même couleur d'en-tête / ligne alternée que la section PDF.
    """
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    synth = build_synthesis_rows(results)
    total_anom = sum(r["n_anomalies"] for r in synth)
    total_saved = sum(r["amount_saved"] for r in synth)

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        # ============================================================
        # 1) Feuille Synthèse
        # ============================================================
        synth_df = pd.DataFrame(
            [
                {
                    "Contrôle": r["code"],
                    "Libellé": r["title"],
                    "Description": r["subtitle"],
                    "Anomalies détectées": r["n_anomalies"],
                    "Assurés concernés": r["n_persons"],
                    "Montant à récupérer (FCFA)": round(r["amount_saved"], 0),
                }
                for r in synth
            ]
        )
        synth_df.loc[len(synth_df)] = [
            "TOTAL",
            "— Montant économisé grâce à l'audit —",
            "",
            total_anom,
            "",
            round(total_saved, 0),
        ]
        synth_df.to_excel(writer, sheet_name="Synthèse", index=False)

        # ============================================================
        # 2) Feuilles détaillées par contrôle (mêmes colonnes que le PDF)
        # ============================================================
        for code in ["C1", "C2", "C3", "C4", "C5", "C6", "C7", "C8", "C9", "C10", "C11", "C12", "C13"]:
            if code not in results:
                continue
            tdf = _build_control_dataframe(code, results[code])
            if len(tdf) == 0:
                continue
            sheet_name = f"{code}_Détail"[:31]
            tdf.to_excel(writer, sheet_name=sheet_name, index=False)

        # ============================================================
        # 3) Mise en forme — Feuille Synthèse
        # ============================================================
        ws = writer.sheets["Synthèse"]
        for i, w in enumerate([12, 32, 55, 20, 20, 28], start=1):
            ws.column_dimensions[chr(64 + i)].width = w

        border = Border(
            left=Side(style="thin", color="E5E7EB"),
            right=Side(style="thin", color="E5E7EB"),
            top=Side(style="thin", color="E5E7EB"),
            bottom=Side(style="thin", color="E5E7EB"),
        )
        header_fill = PatternFill("solid", fgColor="1F2937")
        header_font = Font(bold=True, color="FFFFFF", size=11)
        total_fill = PatternFill("solid", fgColor="059669")
        total_font = Font(bold=True, color="FFFFFF", size=12)

        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border

        last_row = ws.max_row
        for cell in ws[last_row]:
            cell.fill = total_fill
            cell.font = total_font
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center")

        for row in ws.iter_rows(min_row=2, max_row=last_row):
            row[5].number_format = '#,##0" FCFA"'
            # Coloration du code de contrôle (colonne A) sauf ligne TOTAL
            code_cell = row[0]
            if code_cell.row != last_row:
                code_val = str(code_cell.value or "")
                if code_val in CONTROL_META:
                    code_cell.fill = PatternFill(
                        "solid",
                        fgColor=_hex_no_hash(CONTROL_META[code_val]["color"]),
                    )
                    code_cell.font = Font(bold=True, color="FFFFFF")
                    code_cell.alignment = Alignment(
                        horizontal="center", vertical="center"
                    )
            for cell in row:
                cell.border = border

        # ============================================================
        # 4) Mise en forme — Feuilles détaillées (couleurs par contrôle)
        # ============================================================
        for code in ["C1", "C2", "C3", "C4", "C5", "C6", "C7", "C8", "C9", "C10", "C11", "C12", "C13"]:
            sheet_name = f"{code}_Détail"[:31]
            if sheet_name not in writer.sheets:
                continue
            ws = writer.sheets[sheet_name]
            meta = CONTROL_META[code]
            header_hex = _hex_no_hash(meta["color"])
            soft_hex = _hex_no_hash(meta["color_soft"])

            header_fill_c = PatternFill("solid", fgColor=header_hex)
            header_font_c = Font(bold=True, color="FFFFFF", size=11)
            alt_fill = PatternFill("solid", fgColor=soft_hex)

            schema = CONTROL_TABLE_SCHEMA[code]
            n_cols = len(schema)
            n_rows = ws.max_row

            # Largeurs de colonnes
            widths = CONTROL_XLSX_WIDTHS.get(code, [])
            for i, w in enumerate(widths, start=1):
                if i <= n_cols:
                    ws.column_dimensions[chr(64 + i)].width = w

            # Ligne d'en-tête : couleur du contrôle
            ws.row_dimensions[1].height = 22
            for cell in ws[1]:
                cell.fill = header_fill_c
                cell.font = header_font_c
                cell.alignment = Alignment(
                    horizontal="center", vertical="center", wrap_text=True
                )
                cell.border = border

            # Mappage colonne -> type
            col_types = {name: ctype for name, ctype in schema}

            # Figer la première ligne
            ws.freeze_panes = "A2"

            # Corps
            for row in ws.iter_rows(min_row=2, max_row=n_rows):
                # Fond alterné (couleur douce du contrôle sur lignes paires)
                use_alt = (row[0].row % 2 == 1)  # ligne Excel impaire = 2e ligne donc soft
                for cell, (col_name, ctype) in zip(row, schema):
                    cell.border = border
                    cell.font = Font(size=10, color="1F2937")
                    if use_alt:
                        cell.fill = alt_fill

                    if ctype in ("amount",):
                        cell.number_format = '#,##0" FCFA"'
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                    elif ctype == "signed_amount":
                        cell.number_format = '+#,##0" FCFA";-#,##0" FCFA";0" FCFA"'
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                        # Couleur rouge/vert selon signe
                        try:
                            v = float(cell.value) if cell.value is not None else 0
                            if v > 0:
                                cell.font = Font(size=10, bold=True, color="DC2626")
                            elif v < 0:
                                cell.font = Font(size=10, bold=True, color="059669")
                        except Exception:
                            pass
                    elif ctype == "pct":
                        cell.number_format = "0%"
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                    elif ctype == "date":
                        cell.number_format = "DD/MM/YYYY"
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                    elif ctype == "int":
                        cell.number_format = "0"
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                    else:
                        cell.alignment = Alignment(
                            horizontal="left", vertical="center", wrap_text=False
                        )

    buf.seek(0)
    return buf.getvalue()


# =======================================================================
#  GÉNÉRATION PDF
# =======================================================================
class _PageNumCanvas:
    """Ajoute pagination + footer texte sur chaque page (sans logo en bas)."""

    @staticmethod
    def on_page(canvas, doc):
        page_num = canvas.getPageNumber()
        canvas.saveState()
        # Trait de séparation
        canvas.setStrokeColor(colors.HexColor("#e5e7eb"))
        canvas.setLineWidth(0.5)
        canvas.line(1.8 * cm, 1.5 * cm, A4[0] - 1.8 * cm, 1.5 * cm)

        canvas.setFont("Helvetica", 8)
        canvas.setFillColor(colors.HexColor("#6b7280"))
        canvas.drawString(
            1.8 * cm,
            1.2 * cm,
            f"Rapport d'audit sinistres — Généré le {datetime.now().strftime('%d/%m/%Y %H:%M')}",
        )
        canvas.drawRightString(A4[0] - 1.8 * cm, 1.2 * cm, f"Page {page_num}")
        canvas.restoreState()


def _kpi_block(value_text: str, label_text: str, color, width=4.5 * cm, height=2 * cm):
    """[Conservé pour compat — n'est plus utilisé dans la page de garde]"""
    styles = getSampleStyleSheet()
    val_style = ParagraphStyle(
        "kpiVal",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=18,
        textColor=colors.white,
        alignment=TA_CENTER,
        leading=20,
    )
    lbl_style = ParagraphStyle(
        "kpiLbl",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=8,
        textColor=colors.white,
        alignment=TA_CENTER,
        leading=10,
    )
    tbl = Table(
        [[Paragraph(value_text, val_style)], [Paragraph(label_text, lbl_style)]],
        colWidths=[width],
        rowHeights=[height * 0.6, height * 0.4],
    )
    tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), color),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("BOX", (0, 0), (-1, -1), 0, colors.white),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("TOPPADDING", (0, 0), (-1, -1), 2),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
            ]
        )
    )
    return tbl


_LOGO_CROPPED_CACHE: io.BytesIO | None = None


def _get_cropped_logo_bytes() -> io.BytesIO | None:
    """Retourne le logo Leadway recadré (sans marges transparentes) en mémoire.

    Le fichier PNG d'origine contient ~60 % d'espace transparent autour du
    contenu visible. On recadre à la volée pour obtenir un rendu grand et net
    dans le PDF. Résultat mis en cache.
    """
    global _LOGO_CROPPED_CACHE
    if _LOGO_CROPPED_CACHE is not None:
        _LOGO_CROPPED_CACHE.seek(0)
        return _LOGO_CROPPED_CACHE
    if not os.path.exists(LOGO_PATH):
        return None
    try:
        from PIL import Image as PILImage

        img = PILImage.open(LOGO_PATH)
        if img.mode != "RGBA":
            img = img.convert("RGBA")
        bbox = img.split()[-1].getbbox()
        if bbox:
            img = img.crop(bbox)
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        buf.seek(0)
        _LOGO_CROPPED_CACHE = buf
        return buf
    except Exception:
        return None


def _load_logo(max_width=4 * cm, max_height=2 * cm) -> Image | None:
    """Charge le logo Leadway (recadré) avec un redimensionnement propre."""
    buf = _get_cropped_logo_bytes()
    if buf is None:
        return None
    try:
        reader = ImageReader(buf)
        iw, ih = reader.getSize()
        ratio = iw / ih if ih else 1.0
        w = max_width
        h = w / ratio
        if h > max_height:
            h = max_height
            w = h * ratio
        buf.seek(0)
        img = Image(buf, width=w, height=h)
        img.hAlign = "CENTER"
        return img
    except Exception:
        return None


def _build_cover_page(story, synth, total_anomalies, total_saved):
    styles = getSampleStyleSheet()

    # =======================================================================
    #  PAGE DE GARDE — Grand logo centré au cœur de la page
    # =======================================================================
    # Espace vertical pour centrer visuellement le logo
    story.append(Spacer(1, 3.5 * cm))

    logo = _load_logo(max_width=14 * cm, max_height=11 * cm)
    if logo is not None:
        logo.hAlign = "CENTER"
        story.append(logo)

    story.append(Spacer(1, 1.4 * cm))

    # Titre principal centré sous le logo
    eyebrow_style = ParagraphStyle(
        "eyebrow",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=10,
        textColor=colors.HexColor("#dc2626"),
        alignment=TA_CENTER,
        spaceAfter=8,
    )
    title_style = ParagraphStyle(
        "CoverTitle",
        parent=styles["Title"],
        fontName="Helvetica-Bold",
        fontSize=26,
        textColor=colors.HexColor("#0f172a"),
        alignment=TA_CENTER,
        spaceAfter=8,
        leading=30,
    )
    subtitle_style = ParagraphStyle(
        "CoverSub",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=11.5,
        textColor=colors.HexColor("#6b7280"),
        alignment=TA_CENTER,
        spaceAfter=4,
        leading=15,
    )

    story.append(Paragraph("AUDIT DES PRESTATIONS SANTÉ", eyebrow_style))
    story.append(Paragraph("Rapport d'audit sinistres", title_style))
    story.append(
        Paragraph(
            "Synthèse des contrôles automatisés — C1 · C2 · C3 · C4 · C5 · C6",
            subtitle_style,
        )
    )

    # Note de bas de page de garde
    footer_style = ParagraphStyle(
        "cfoot",
        parent=styles["Normal"],
        fontName="Helvetica-Oblique",
        fontSize=8.5,
        textColor=colors.HexColor("#9ca3af"),
        alignment=TA_CENTER,
        leading=12,
        spaceBefore=24,
    )
    story.append(
        Paragraph(
            f"DOCUMENT CONFIDENTIEL — Édité le {datetime.now().strftime('%d/%m/%Y à %Hh%M')}",
            footer_style,
        )
    )

    story.append(PageBreak())


def _build_synthesis_table(story, synth, total_anomalies, total_saved):
    styles = getSampleStyleSheet()
    h_style = ParagraphStyle(
        "H1",
        parent=styles["Heading1"],
        fontName="Helvetica-Bold",
        fontSize=16,
        textColor=colors.HexColor("#0f172a"),
        spaceAfter=10,
    )
    story.append(Paragraph("📊  Tableau de synthèse de l'audit", h_style))

    header = ["Contrôle", "Libellé", "Anomalies", "Assurés", "Montant à récupérer"]
    data = [header]

    for r in synth:
        data.append(
            [
                r["code"],
                r["title"],
                _fmt_int(r["n_anomalies"]),
                _fmt_int(r["n_persons"]),
                _fmt_fcfa(r["amount_saved"]),
            ]
        )

    data.append(
        [
            "TOTAL",
            "Montant économisé — 6 contrôles",
            _fmt_int(total_anomalies),
            "—",
            _fmt_fcfa(total_saved),
        ]
    )

    tbl = Table(data, colWidths=[1.8 * cm, 7.5 * cm, 2.5 * cm, 2.2 * cm, 4 * cm])

    style_cmds = [
        # En-tête
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0f172a")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 10),
        ("ALIGN", (0, 0), (-1, 0), "CENTER"),
        ("VALIGN", (0, 0), (-1, 0), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, 0), 8),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 8),
        # Lignes
        ("FONTNAME", (0, 1), (-1, -2), "Helvetica"),
        ("FONTSIZE", (0, 1), (-1, -2), 9),
        ("ALIGN", (0, 1), (0, -2), "CENTER"),
        ("ALIGN", (2, 1), (-1, -2), "CENTER"),
        ("ALIGN", (-1, 1), (-1, -2), "RIGHT"),
        ("TEXTCOLOR", (0, 1), (-1, -2), colors.HexColor("#1f2937")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, colors.HexColor("#f9fafb")]),
        # Ligne TOTAL
        ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#059669")),
        ("TEXTCOLOR", (0, -1), (-1, -1), colors.white),
        ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
        ("FONTSIZE", (0, -1), (-1, -1), 11),
        ("ALIGN", (0, -1), (0, -1), "CENTER"),
        ("ALIGN", (-1, -1), (-1, -1), "RIGHT"),
        ("TOPPADDING", (0, -1), (-1, -1), 10),
        ("BOTTOMPADDING", (0, -1), (-1, -1), 10),
        # Bordures
        ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#e5e7eb")),
    ]

    # Code contrôle coloré
    for i, r in enumerate(synth, start=1):
        meta = CONTROL_META[r["code"]]
        style_cmds.append(("TEXTCOLOR", (0, i), (0, i), meta["color"]))
        style_cmds.append(("FONTNAME", (0, i), (0, i), "Helvetica-Bold"))
        # Montant en couleur si > 0
        if r["amount_saved"] > 0:
            style_cmds.append(("TEXTCOLOR", (-1, i), (-1, i), meta["color"]))
            style_cmds.append(("FONTNAME", (-1, i), (-1, i), "Helvetica-Bold"))

    tbl.setStyle(TableStyle(style_cmds))
    story.append(tbl)
    story.append(Spacer(1, 0.6 * cm))


def _build_control_section(story, code: str, df: pd.DataFrame, amount_saved: float):
    styles = getSampleStyleSheet()
    meta = CONTROL_META[code]
    color = meta["color"]
    color_soft = meta["color_soft"]

    # ---- Bandeau d'en-tête ----
    header_title_style = ParagraphStyle(
        "sectH",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=14,
        textColor=colors.white,
        alignment=TA_LEFT,
    )
    header_amt_style = ParagraphStyle(
        "sectA",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=13,
        textColor=colors.white,
        alignment=TA_RIGHT,
    )

    n = len(df) if df is not None else 0
    header_data = [
        [
            Paragraph(f"<b>{code}</b>  —  {meta['title']}", header_title_style),
            Paragraph(_fmt_fcfa(amount_saved) + "  récupérables", header_amt_style),
        ]
    ]
    header_tbl = Table(header_data, colWidths=[11 * cm, 6.8 * cm])
    header_tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), color),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 12),
                ("RIGHTPADDING", (0, 0), (-1, -1), 12),
                ("TOPPADDING", (0, 0), (-1, -1), 10),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 10),
            ]
        )
    )
    story.append(header_tbl)

    # ---- Description ----
    desc_style = ParagraphStyle(
        "desc",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=9.5,
        textColor=colors.HexColor("#374151"),
        alignment=TA_LEFT,
        leading=13,
        leftIndent=12,
        rightIndent=12,
    )
    desc_text = f"<b>{meta['subtitle']}</b>"
    if meta.get('desc'):
        desc_text += f"<br/>{meta['desc']}"
        
    desc_tbl = Table(
        [[Paragraph(desc_text, desc_style)]],
        colWidths=[17.8 * cm],
    )
    desc_tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), color_soft),
                ("TOPPADDING", (0, 0), (-1, -1), 8),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
            ]
        )
    )
    story.append(desc_tbl)
    story.append(Spacer(1, 0.3 * cm))

    # ---- Résumé ----
    summary_style = ParagraphStyle(
        "sum",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=10,
        textColor=colors.HexColor("#1f2937"),
    )
    if n == 0:
        story.append(
            Paragraph(
                "<font color='#059669'><b>✓ Aucune anomalie détectée.</b></font> "
                "Les données sont conformes à la règle de ce contrôle.",
                summary_style,
            )
        )
        story.append(Spacer(1, 0.4 * cm))
        return

    n_pers = compute_n_persons(df)
    story.append(
        Paragraph(
            f"<b>{n}</b> anomalie(s) détectée(s) concernant <b>{n_pers}</b> assuré(s). "
            f"<font color='{color.hexval()}'><b>{_fmt_fcfa(amount_saved)}</b></font> potentiellement récupérable(s).",
            summary_style,
        )
    )
    story.append(Spacer(1, 0.3 * cm))

    # ---- Tableau exhaustif (toutes les lignes détectées) ----
    table_data, col_widths = _format_control_table(code, df)

    if table_data:
        n_shown = len(table_data) - 1
        tbl = Table(table_data, colWidths=col_widths, repeatRows=1, splitByRow=1)
        tbl.setStyle(
            TableStyle(
                [
                    # Header
                    ("BACKGROUND", (0, 0), (-1, 0), color),
                    ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                    ("FONTSIZE", (0, 0), (-1, 0), 8.5),
                    ("ALIGN", (0, 0), (-1, 0), "CENTER"),
                    ("VALIGN", (0, 0), (-1, 0), "MIDDLE"),
                    ("TOPPADDING", (0, 0), (-1, 0), 6),
                    ("BOTTOMPADDING", (0, 0), (-1, 0), 6),
                    # Body
                    ("FONTNAME", (0, 1), (-1, -1), "Helvetica"),
                    ("FONTSIZE", (0, 1), (-1, -1), 7.5),
                    ("TEXTCOLOR", (0, 1), (-1, -1), colors.HexColor("#1f2937")),
                    ("VALIGN", (0, 1), (-1, -1), "MIDDLE"),
                    ("ALIGN", (0, 1), (-1, -1), "LEFT"),
                    ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, color_soft]),
                    ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#e5e7eb")),
                    ("TOPPADDING", (0, 1), (-1, -1), 4),
                    ("BOTTOMPADDING", (0, 1), (-1, -1), 4),
                    ("LEFTPADDING", (0, 1), (-1, -1), 4),
                    ("RIGHTPADDING", (0, 1), (-1, -1), 4),
                ]
            )
        )
        story.append(tbl)
    story.append(Spacer(1, 0.6 * cm))


# Largeurs (cm) des colonnes pour le rendu PDF, par contrôle
CONTROL_PDF_WIDTHS: dict[str, list[float]] = {
    "C0": [0.8, 1.2, 2.0, 3.5, 2.0, 5.0, 2.6],
    "C1": [0.9, 1.4, 2.4, 5.0, 3.0, 5.1],
    "C2": [0.8, 1.2, 2.0, 3.5, 1.9, 1.9, 1.9, 1.9, 2.7],
    "C3": [0.8, 0.9, 1.2, 2.0, 3.2, 1.9, 1.7, 3.5, 2.6],
    "C4": [0.8, 1.2, 2.0, 3.0, 1.9, 1.9, 1.9, 1.4, 3.7],
    "C5": [0.8, 1.2, 2.0, 3.2, 1.9, 1.9, 1.5, 1.7, 3.6],
    "C6": [0.8, 1.2, 2.0, 3.0, 1.7, 2.1, 1.2, 2.2, 2.6],
    "C7": [0.8, 1.2, 2.0, 3.5, 1.9, 1.9, 3.5, 2.6],
    "C8": [0.8, 1.2, 2.0, 3.5, 3.0, 2.3, 2.3, 2.6],
    "C9": [0.8, 1.2, 2.0, 4.0, 2.8, 2.8, 3.0],
    "C10": [0.8, 1.2, 2.0, 3.5, 3.5, 1.7, 1.2, 1.2, 2.6],
    "C11": [0.8, 1.2, 2.0, 3.0, 2.5, 1.9, 3.5, 2.6],
    "C11_DIAG": [0.8, 1.2, 2.0, 3.0, 2.5, 1.9, 3.5, 2.6],
    "C12": [0.8, 1.2, 2.0, 3.5, 3.5, 2.2, 2.2, 2.6],
    "C13": [0.8, 1.2, 2.0, 3.5, 3.5, 1.9, 1.9, 2.6],
}


def _render_cell_pdf(value, col_type: str) -> str:
    """Transforme une valeur typée en chaîne affichable dans le PDF."""
    if value is None:
        return ""
    if col_type == "date":
        if pd.isna(value):
            return ""
        try:
            return pd.to_datetime(value).strftime("%d/%m/%Y")
        except Exception:
            return str(value)
    if col_type == "amount":
        try:
            return f"{float(value):,.0f}".replace(",", " ")
        except Exception:
            return ""
    if col_type == "signed_amount":
        try:
            return f"{float(value):+,.0f}".replace(",", " ")
        except Exception:
            return ""
    if col_type == "pct":
        try:
            return f"{float(value) * 100:.0f} %"
        except Exception:
            return ""
    if col_type == "int":
        try:
            return str(int(value))
        except Exception:
            return str(value)
    return str(value)


def _format_control_table(code: str, df: pd.DataFrame):
    """Retourne (data, col_widths) pour le PDF — TOUTES les lignes.

    S'appuie sur `_build_control_dataframe` pour garantir que PDF et Excel
    affichent exactement les mêmes colonnes / valeurs.
    """
    schema = CONTROL_TABLE_SCHEMA.get(code)
    if not schema:
        return [], []

    tdf = _build_control_dataframe(code, df)
    if len(tdf) == 0:
        return [], []

    headers = [col for col, _ in schema]
    rows = [headers]
    for _, r in tdf.iterrows():
        rows.append(
            [_render_cell_pdf(r[col], ctype) for col, ctype in schema]
        )

    widths = [w * cm for w in CONTROL_PDF_WIDTHS.get(code, [])]
    return rows, widths


def build_pdf(results: dict[str, pd.DataFrame]) -> bytes:
    """Construit le rapport PDF complet."""
    synth = build_synthesis_rows(results)
    total_anomalies = sum(r["n_anomalies"] for r in synth)
    total_saved = sum(r["amount_saved"] for r in synth)

    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=A4,
        leftMargin=1.8 * cm,
        rightMargin=1.8 * cm,
        topMargin=2 * cm,
        bottomMargin=2 * cm,
        title="Rapport d'audit Sinistres",
        author="Outil de Checking & d'Audit Sinistres",
    )

    story = []

    # 1) Page de garde
    _build_cover_page(story, synth, total_anomalies, total_saved)

    # 2) Tableau de synthèse
    _build_synthesis_table(story, synth, total_anomalies, total_saved)
    story.append(Spacer(1, 0.4 * cm))

    # 3) Sections détaillées par contrôle
    styles = getSampleStyleSheet()
    h_style = ParagraphStyle(
        "H1",
        parent=styles["Heading1"],
        fontName="Helvetica-Bold",
        fontSize=16,
        textColor=colors.HexColor("#0f172a"),
        spaceAfter=10,
    )
    story.append(PageBreak())
    story.append(Paragraph("🔎  Détail par contrôle", h_style))
    story.append(Spacer(1, 0.2 * cm))

    for code in ["C1", "C2", "C3", "C4", "C5", "C6", "C7", "C8", "C9", "C10", "C11", "C12", "C13"]:
        if code not in results:
            continue
        df = results[code]
        amt = compute_amount_saved(code, df)
        _build_control_section(story, code, df, amt)

    # 4) Footer final
    footer_style = ParagraphStyle(
        "footFinal",
        parent=styles["Normal"],
        fontName="Helvetica-Oblique",
        fontSize=9,
        textColor=colors.HexColor("#6b7280"),
        alignment=TA_CENTER,
    )
    story.append(Spacer(1, 1 * cm))
    story.append(
        Paragraph(
            "— Fin du rapport —<br/>"
            f"Rapport généré automatiquement par l'Outil d'Audit Sinistres le {datetime.now().strftime('%d/%m/%Y à %Hh%M')}.",
            footer_style,
        )
    )

    doc.build(story, onFirstPage=_PageNumCanvas.on_page, onLaterPages=_PageNumCanvas.on_page)

    buf.seek(0)
    return buf.getvalue()
