import streamlit as st
import pandas as pd
import io
from engine import bareme, data_loader, ai_analyzer, report_generator

st.set_page_config(page_title="Outil d'Audit Médical", layout="wide", page_icon="🏥")

for _ci in ['c0', 'c1', 'c2', 'c3', 'c4', 'c5', 'c6', 'c7', 'c8', 'c9', 'c10', 'c11', 'c11_diag', 'c12', 'c13']:
    if f'{_ci}_result' not in st.session_state:
        st.session_state[f'{_ci}_result'] = None
    if f'{_ci}_done' not in st.session_state:
        st.session_state[f'{_ci}_done'] = False
    if f'{_ci}_use_expander' not in st.session_state:
        st.session_state[f'{_ci}_use_expander'] = False
if 'global_audit_done' not in st.session_state:
    st.session_state.global_audit_done = False
if 'global_audit_pdf' not in st.session_state:
    st.session_state.global_audit_pdf = None
if 'global_audit_xlsx' not in st.session_state:
    st.session_state.global_audit_xlsx = None
if 'global_audit_total_saved' not in st.session_state:
    st.session_state.global_audit_total_saved = 0.0
if 'global_audit_total_anom' not in st.session_state:
    st.session_state.global_audit_total_anom = 0
if 'show_descriptif' not in st.session_state:
    st.session_state.show_descriptif = False


# =====================================================================
#  DESCRIPTIF DÉTAILLÉ DES CONTRÔLES (pour bouton "📖 Descriptif")
# =====================================================================
CONTROL_DETAILED: dict[str, dict] = {
    "C0": {
        "title": "C0 — Diagnostic du Barème (Sinistres non matchés)",
        "color": "#4b5563",
        "color_soft": "#f3f4f6",
        "nature": "Contrôle de paramétrage — non financier",
        "objectif": (
            "Identifier les lignes de sinistres dont aucun acte ou libellé n'a pu être associé "
            "à une garantie du barème chargé. Ce contrôle n'est pas une anomalie métier mais un "
            "diagnostic de paramétrage : il révèle les mots-clés manquants dans la colonne "
            "<code>mots_cles_match</code> du barème."
        ),
        "logique": [
            "Pour chaque sinistre, normaliser les colonnes <code>codeActe</code>, <code>libelle</code> et <code>Actes</code> (retrait accents, casse, ponctuation).",
            "Parcourir tous les mots-clés du barème (triés par longueur décroissante).",
            "Le premier mot-clé trouvé comme sous-chaîne dans le texte normalisé gagne : on associe le <code>code_garantie</code> correspondant.",
            "Si aucun mot-clé ne matche → la ligne est classée <code>NON_MATCHÉE</code>.",
            "Sortie : toutes les lignes où <code>_code_garantie</code> est vide ou NaN.",
        ],
        "colonnes_entree": ["codeActe", "libelle", "Actes"],
        "seuils": ["Aucun seuil — critère booléen (match / no-match)"],
        "sortie": ["Ligne_Excel", "toutes les colonnes d'origine du sinistre", "Rejet_Motifs = 'C0 - Non Matché'"],
        "action": "Enrichir le barème en ajoutant les mots-clés manquants dans <code>mots_cles_match</code>, puis relancer l'audit.",
    },
    "C1": {
        "title": "C1 — Contrôle d'Existence",
        "color": "#dc2626",
        "color_soft": "#fee2e2",
        "nature": "Contrôle administratif — potentiellement critique",
        "objectif": (
            "Vérifier que chaque bénéficiaire remboursé dans le fichier Sinistres existe bien "
            "dans la base Production (fichier des assurés enrôlés). Un remboursement versé à "
            "quelqu'un d'inconnu = <strong>paiement indu</strong>."
        ),
        "logique": [
            "Identifier la colonne identifiant dans Production (<code>No Adhérent</code> ou variante 'adhérent', 'bénéficiaire').",
            "Nettoyer les identifiants : strip, suppression du <code>.0</code> final éventuel (pandas → str).",
            "Construire un <code>set</code> des identifiants présents dans Production.",
            "Pour chaque ligne sinistre : tester si <code>MatriculeA</code> (nettoyé de même) ∈ set.",
            "Si absent → anomalie C1.",
        ],
        "colonnes_entree": ["Production : No Adhérent (ou équiv.)", "Sinistres : MatriculeA"],
        "seuils": ["Aucun — test d'appartenance strict"],
        "sortie": ["Ligne_Excel", "toutes les colonnes sinistre", "Rejet_Motifs = 'C1'"],
        "action": "Bloquer le remboursement tant que l'assuré n'est pas enregistré dans la Production.",
    },
    "C2": {
        "title": "C2 — Contrôle de Validité",
        "color": "#1e40af",
        "color_soft": "#dbeafe",
        "nature": "Contrôle administratif",
        "objectif": (
            "Vérifier que la date de soins tombe bien dans la période de validité du contrat "
            "de l'assuré : soins hors période = hors couverture = remboursement abusif."
        ),
        "logique": [
            "Merger les sinistres avec les colonnes <code>Entrée</code> et <code>Echéance</code> de Production via la clé <code>MatriculeA</code> / <code>No Adhérent</code>.",
            "Convertir <code>DatedeSoins</code>, <code>Entrée</code>, <code>Echéance</code> en datetime.",
            "Retenir uniquement les sinistres pour lesquels Production a fourni une période valide.",
            "Anomalie si : <code>DatedeSoins &lt; Entrée</code> OU <code>DatedeSoins &gt; Echéance</code>.",
        ],
        "colonnes_entree": ["Sinistres : MatriculeA, DatedeSoins", "Production : No Adhérent, Entrée, Echéance"],
        "seuils": ["Aucun — strictement avant/après bornes du contrat"],
        "sortie": ["Ligne_Excel", "DatedeSoins, Entrée, Echéance", "Rejet_Motifs = 'C2'"],
        "action": "Rejeter la prestation ou vérifier manuellement si un avenant a prolongé la couverture.",
    },
    "C3": {
        "title": "C3 — Doublons Stricts",
        "color": "#ea580c",
        "color_soft": "#ffedd5",
        "nature": "Contrôle médical / antifraude",
        "objectif": (
            "Détecter les prestations rigoureusement identiques facturées plusieurs fois : même "
            "assuré, même jour, même acte, même médecin. Cas typique de double facturation."
        ),
        "logique": [
            "Normaliser <code>MatriculeA</code>, <code>DatedeSoins</code> (YYYY-MM-DD), <code>codeActe</code> (uppercase), <code>Medecin</code> (uppercase).",
            "Grouper par ces 4 clés et compter les occurrences.",
            "Retenir les groupes dont le compte ≥ 2 → toutes les lignes de ces groupes deviennent des anomalies.",
            "Attribuer un <code>_group_id</code> pour identifier visuellement les groupes de doublons.",
            "<strong>Montant économisé</strong> : somme − minimum par groupe (on garde 1 remboursement légitime).",
        ],
        "colonnes_entree": ["MatriculeA", "DatedeSoins", "codeActe", "Medecin"],
        "seuils": ["Identité stricte sur les 4 clés + au moins 2 occurrences"],
        "sortie": ["Ligne_Excel", "_group_id", "colonnes sinistre + Rejet_Motifs = 'C3'"],
        "action": "Ne rembourser que la première occurrence par groupe ; récupérer le trop-perçu des autres.",
    },
    "C4": {
        "title": "C4 — Règle des 15 jours",
        "color": "#7c3aed",
        "color_soft": "#ede9fe",
        "nature": "Contrôle médical — surconsommation",
        "objectif": (
            "Détecter la répétition d'un même acte médical par un même assuré dans un laps de "
            "temps cliniquement trop court (< 15 jours). Peut révéler une consommation abusive "
            "ou un doublon décalé."
        ),
        "logique": [
            "Pour chaque (<code>MatriculeA</code>, <code>codeActe</code>), trier les sinistres par date.",
            "Calculer l'intervalle (en jours) entre la date courante et la date précédente via <code>shift(1)</code>.",
            "Anomalie si : <code>0 &lt; Intervalle_Jours &lt; 15</code> (on ne remonte pas les doublons stricts 0 j).",
        ],
        "colonnes_entree": ["MatriculeA", "codeActe", "DatedeSoins"],
        "seuils": ["Intervalle strict entre 1 et 14 jours inclus"],
        "sortie": ["Ligne_Excel", "Intervalle_Jours", "Date_Precedente", "Rejet_Motifs = 'C4'"],
        "action": "Justifier médicalement la récidive, sinon rejeter la 2ᵉ prestation.",
    },
    "C5": {
        "title": "C5 — Carence Maternité (270 jours)",
        "color": "#db2777",
        "color_soft": "#fce7f3",
        "nature": "Contrôle médical — période de carence",
        "objectif": (
            "Vérifier qu'aucun acte de maternité / accouchement n'est remboursé avant l'expiration "
            "du délai de carence contractuel (270 jours depuis l'entrée dans le contrat)."
        ),
        "logique": [
            "Identifier les actes maternité via : codes exacts (MAC, MACA, MACB, MACC, HHM, HHC) ou libellés (ACCOUCHEMENT, CESARIENNE, GROSSESSE, MATERNITE).",
            "Filtrer sur le sexe : seules les patientes de sexe féminin (F) sont considérées — écarte les faux positifs (« PHARMACIE » contient pas 'MAT' par exemple).",
            "Joindre avec la colonne <code>Entrée</code> de Production via <code>MatriculeA</code>.",
            "Calculer <code>Jours_Depuis_Entree = DatedeSoins − Entrée</code>.",
            "Anomalie si : <code>Jours_Depuis_Entree &lt; 270</code>.",
        ],
        "colonnes_entree": ["MatriculeA", "codeActe", "Actes", "sexe", "DatedeSoins", "Production : Entrée"],
        "seuils": ["Seuil = 270 jours (9 mois)", "Filtre genre : F uniquement"],
        "sortie": ["Ligne_Excel", "Jours_Depuis_Entree", "Date_Entree", "Rejet_Motifs = 'C5'"],
        "action": "Rejeter la prestation maternité : la grossesse préexistait à la souscription.",
    },
    "C6": {
        "title": "C6 — Ticket Modérateur / Barème",
        "color": "#059669",
        "color_soft": "#d1fae5",
        "nature": "Contrôle financier — cohérence mathématique",
        "objectif": (
            "Vérifier que le remboursement effectif respecte le taux de couverture du barème. "
            "Calculer et classer les écarts (surremboursement / sous-remboursement / incohérence comptable)."
        ),
        "logique": [
            "Assiette nette : <code>Base = Réclamé − MontantExclus</code> (plancher à 0).",
            "Attendu : <code>Remboursé_Attendu = Base × Taux_Barème</code> (si garantie GARANTIE).",
            "Écart absolu : <code>Ecart = Remboursé − Remboursé_Attendu</code>, Écart % sur la base.",
            "Anomalie si : <code>|Ecart_Pct|</code> &gt; tolérance (par défaut 5 %).",
            "Classification automatique : SURREMBOURSEMENT (+), SOUS-REMBOURSEMENT (−), INCOHÉRENCE_COMPTABLE.",
            "<strong>Mode dégradé (sans barème)</strong> : vérifie uniquement <code>Remboursé + tm + MontantExclus = Réclamé</code> ; signale les cas incohérents.",
        ],
        "colonnes_entree": ["Réclamé", "Remboursé", "MontantExclus", "tm", "codeActe", "libelle", "Actes"],
        "seuils": ["Tolérance % paramétrable (défaut : ± 5 %)"],
        "sortie": ["Ligne_Excel", "Garantie", "Match_KW", "Taux_Barème", "Remboursé_Attendu", "Ecart_FCFA", "Ecart_Pct", "Type_Violation", "Rejet_Motifs"],
        "action": "Reverser le trop-perçu (surremboursement) ou compléter le remboursement (sous-remboursement).",
    },
    "C7": {
        "title": "C7 — Actes Exclus",
        "color": "#be123c",
        "color_soft": "#ffe4e6",
        "nature": "Contrôle financier — exclusions contractuelles",
        "objectif": (
            "Isoler les prestations remboursées alors que l'acte est marqué <code>statut = EXCLU</code> "
            "dans le barème : ces remboursements sont strictement abusifs."
        ),
        "logique": [
            "Utiliser le sinistre annoté (C6 a déjà fait le match barème).",
            "Filtrer : <code>_code_garantie</code> ∈ garanties de statut EXCLU <strong>ET</strong> <code>Remboursé</code> &gt; 0.",
            "Classer par sévérité selon le montant :",
            "&nbsp;&nbsp;• CRITIQUE : Remboursé ≥ 100 000 FCFA",
            "&nbsp;&nbsp;• ÉLEVÉ : 20 000 ≤ Remboursé &lt; 100 000",
            "&nbsp;&nbsp;• MODÉRÉ : &lt; 20 000",
        ],
        "colonnes_entree": ["Barème (statut, categorie)", "Remboursé"],
        "seuils": ["Montants de sévérité : 20 k / 100 k FCFA"],
        "sortie": ["Ligne_Excel", "Garantie", "Match_KW", "Catégorie", "Sévérité", "Rejet_Motifs = 'C7'"],
        "action": "Demander le remboursement intégral ; mettre à jour la communication sur les exclusions.",
    },
    "C8": {
        "title": "C8 — Plafonds Annuels",
        "color": "#b45309",
        "color_soft": "#fef3c7",
        "nature": "Contrôle financier — plafonds par garantie",
        "objectif": (
            "Détecter le dépassement du plafond attribué à une garantie (ou à un groupe de garanties "
            "mutualisées via <code>plafond_groupe</code>) sur l'année civile."
        ),
        "logique": [
            "Regrouper les sinistres par <code>MatriculeA</code> + (groupe de garanties ou garantie seule).",
            "Trier par <code>DatedeSoins</code> puis cumuler le <code>Remboursé</code> de manière chronologique.",
            "Les lignes dont le cumul dépasse le plafond sont retenues. L'<code>Ecart_FCFA</code> correspond à la part qui dépasse.",
            "Supporte plusieurs modes : ANNUEL, PARTAGE (mutualisé), PAR_JOUR, PAR_EVENEMENT, PAR_CAS.",
            "Capture la <code>Date_Epuisement</code> : date à laquelle le plafond a été atteint pour la 1ʳᵉ fois.",
        ],
        "colonnes_entree": ["Barème (plafond_montant, plafond_groupe, mode_plafond)", "Remboursé", "DatedeSoins"],
        "seuils": ["Définis dans le barème — un par garantie/groupe"],
        "sortie": ["Ligne_Excel", "Garantie", "Enveloppe", "Plafond", "Montant_Epuisé", "Date_Epuisement", "Mode", "Ecart_FCFA"],
        "action": "Refuser les lignes postérieures à l'épuisement ; récupérer le trop-perçu.",
    },
    "C9": {
        "title": "C9 — Plafond Global (Personne / Famille)",
        "color": "#4338ca",
        "color_soft": "#e0e7ff",
        "nature": "Contrôle financier — ultime enveloppe contractuelle",
        "objectif": (
            "Vérifier que le cumul annuel total par assuré et/ou par foyer ne dépasse pas les plafonds "
            "globaux contractuels (1 000 000 FCFA / personne, 1 750 000 FCFA / famille par défaut)."
        ),
        "logique": [
            "Cumul personne : somme du <code>Remboursé</code> par <code>MatriculeA</code> sur toute la période.",
            "Cumul famille : somme par <code>MatriculeP</code> (matricule principal), après nettoyage des valeurs vides/nan.",
            "Classification <code>Type_Violation</code> :",
            "&nbsp;&nbsp;• PERSONNE — seul le plafond individuel dépasse",
            "&nbsp;&nbsp;• FAMILLE — seul le plafond foyer dépasse",
            "&nbsp;&nbsp;• LES_DEUX — les deux dépassent simultanément",
        ],
        "colonnes_entree": ["MatriculeA", "MatriculeP", "Remboursé"],
        "seuils": ["1 000 000 FCFA par personne", "1 750 000 FCFA par famille"],
        "sortie": ["Ligne_Excel", "Type_Violation", "Plafond_Pers", "Plafond_Fam", "Dépassement_Pers", "Dépassement_Fam", "Ecart_FCFA"],
        "action": "Rejeter tout remboursement ultérieur ; récupérer le dépassement.",
    },
    "C10": {
        "title": "C10 — Fréquence d'Actes",
        "color": "#c2410c",
        "color_soft": "#ffedd5",
        "nature": "Contrôle médical — compteur d'occurrences",
        "objectif": (
            "Vérifier que le nombre d'actes d'une garantie ne dépasse pas la limite contractuelle "
            "(<code>nb_max_periode</code>) sur l'<code>unite_periode</code> (AN, GROSSESSE, JOURS, HOSPI)."
        ),
        "logique": [
            "Lire dans le barème : pour chaque garantie, la limite et l'unité.",
            "Grouper par <code>MatriculeA</code> + garantie + période (année civile ou fenêtre spéciale).",
            "<strong>Fenêtre grossesse</strong> : 280 jours autour des codes d'accouchement détectés (ACC_S, ACC_G, ACC_C). Fallback : année civile.",
            "Compter les occurrences dans chaque fenêtre.",
            "Anomalie sur les lignes qui font passer le compteur au-delà de la limite (dernière(s) ligne(s) chronologiquement).",
        ],
        "colonnes_entree": ["Barème (nb_max_periode, unite_periode)", "DatedeSoins", "codeActe"],
        "seuils": ["Définis par garantie : p.ex. 3 échographies / grossesse, 10 jours / hospitalisation néonatale"],
        "sortie": ["Ligne_Excel", "Garantie", "Compte", "Limite", "Période", "Ecart_FCFA"],
        "action": "Rejeter les actes en surnombre.",
    },
    "C11": {
        "title": "C11 — Cohérence d'Âge",
        "color": "#0f766e",
        "color_soft": "#ccfbf1",
        "nature": "Contrôle médical — âge patient vs garantie",
        "objectif": (
            "S'assurer que l'âge réel du patient au moment des soins respecte les bornes d'âge "
            "(<code>age_min</code> / <code>age_max</code>) prévues pour la garantie."
        ),
        "logique": [
            "Calculer l'âge précis : <code>Age = (DatedeSoins − dateNaissance) / 365.25</code>.",
            "Lire dans le barème les bornes d'âge de la garantie matchée (ex : vaccin enfant 9 mois à 12 ans).",
            "Tolérance configurable (défaut 30 jours) pour lisser les cas limites.",
            "Anomalie si : Age &lt; (age_min − tol) ou Age &gt; (age_max + tol).",
            "Message explicite dans <code>Règle</code> : « Âge 13.2 a &gt; max 12 a ».",
        ],
        "colonnes_entree": ["dateNaissance", "DatedeSoins", "Barème (age_min, age_max)"],
        "seuils": ["Tolérance = 30 jours (configurable)"],
        "sortie": ["Ligne_Excel", "Type_Violation", "Règle", "Garantie", "Age_Calculé", "Ecart_FCFA"],
        "action": "Rejeter le remboursement ou vérifier la date de naissance.",
    },
    "C11_DIAG": {
        "title": "C11_DIAG — Date de Naissance Manquante",
        "color": "#0d9488",
        "color_soft": "#ccfbf1",
        "nature": "Contrôle de qualité de données",
        "objectif": (
            "Liste les sinistres auxquels une règle d'âge s'applique mais dont la date de naissance "
            "est vide — ce qui empêche C11 de statuer. Point d'amélioration de la qualité data."
        ),
        "logique": [
            "Pour chaque sinistre, vérifier si la garantie matchée possède au moins une borne d'âge.",
            "Si oui et que <code>dateNaissance</code> est vide ou invalide → signaler en diagnostic.",
        ],
        "colonnes_entree": ["dateNaissance", "Barème (age_min, age_max)"],
        "seuils": ["Aucun — détection de donnée manquante"],
        "sortie": ["Ligne_Excel", "Garantie", "Règle", "Type_Violation = 'DATE_NAISSANCE_MANQUANTE'"],
        "action": "Compléter la date de naissance à la source (fichier Production / saisie sinistre).",
    },
    "C12": {
        "title": "C12 — Forfaits Fixes",
        "color": "#6d28d9",
        "color_soft": "#f3e8ff",
        "nature": "Contrôle financier — remboursement à forfait",
        "objectif": (
            "Contrôler les garanties à taux <code>FORFAIT</code> (ambulance, accouchement hors "
            "établissement, décès) : le remboursement doit être strictement égal au montant "
            "forfaitaire contractuel."
        ),
        "logique": [
            "Cibler les lignes dont la garantie matchée a <code>taux = FORFAIT</code>.",
            "Comparer <code>Remboursé</code> au <code>forfait_montant</code> du barème.",
            "Anomalie si :",
            "&nbsp;&nbsp;• Remboursé &gt; forfait → <code>DÉPASSEMENT_FORFAIT</code>",
            "&nbsp;&nbsp;• Remboursé &lt; forfait → <code>SOUS_FORFAIT</code>",
            "&nbsp;&nbsp;• <code>forfait_montant</code> vide dans le barème → <code>CONFIG_INCOMPLÈTE</code>",
        ],
        "colonnes_entree": ["Remboursé", "Barème (forfait_montant, taux = FORFAIT)"],
        "seuils": ["Aucun — égalité stricte Remboursé = forfait"],
        "sortie": ["Ligne_Excel", "Garantie", "Montant_Forfait", "Type_Violation", "Ecart_FCFA"],
        "action": "Régulariser le remboursement ou corriger le paramétrage du barème.",
    },
    "C13": {
        "title": "C13 — Nouveau-né",
        "color": "#a21caf",
        "color_soft": "#fae8ff",
        "nature": "Contrôle médical — couverture temporaire",
        "objectif": (
            "Vérifier que les prestations spécifiques au nouveau-né (circoncision, perçage, "
            "premiers soins) sont bien réalisées dans la fenêtre contractuelle de <code>nb_jours_couverture</code> "
            "suivant la date de naissance."
        ),
        "logique": [
            "Filtrer les lignes dont la garantie est catégorie NNE avec <code>nb_jours_couverture</code> défini.",
            "Calculer le délai : <code>DatedeSoins − dateNaissance</code>.",
            "Anomalie si le délai dépasse <code>nb_jours_couverture</code>.",
        ],
        "colonnes_entree": ["dateNaissance", "DatedeSoins", "Barème (nb_jours_couverture)"],
        "seuils": ["Spécifique par garantie (ex: 7 jours pour les premiers soins)"],
        "sortie": ["Ligne_Excel", "Garantie", "Délai_Jours", "Limite_Jours", "Rejet_Motifs = 'C13'"],
        "action": "Rejeter l'acte réalisé hors fenêtre de couverture.",
    },
}


def render_descriptif_panel():
    """Affiche le descriptif détaillé de tous les contrôles dans une carte bien mise en forme."""
    st.markdown("""
    <div style="background: linear-gradient(135deg, #1e293b 0%, #0f172a 100%);
                border-radius: 14px; padding: 1.5rem 1.8rem; margin: 1rem 0;
                color: white; box-shadow: 0 10px 25px rgba(15, 23, 42, 0.2);">
        <div style="display:flex; align-items:center; gap: 1rem;">
            <div style="font-size:2.4rem;">📖</div>
            <div>
                <div style="font-size:1.4rem; font-weight:800; letter-spacing:-0.01em;">Descriptif détaillé des 14 contrôles</div>
                <div style="font-size:0.95rem; opacity:0.85; margin-top:0.3rem;">
                    Pour chaque contrôle : <strong>objectif métier</strong>, <strong>logique algorithmique pas-à-pas</strong>,
                    <strong>colonnes utilisées</strong>, <strong>seuils appliqués</strong> et <strong>action recommandée</strong>.
                </div>
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    for code, meta in CONTROL_DETAILED.items():
        with st.expander(f"{meta['title']}  ·  {meta['nature']}", expanded=False):
            st.markdown(f"""
            <div style="background:{meta['color_soft']}; border-left: 5px solid {meta['color']};
                        border-radius: 10px; padding: 1rem 1.2rem; margin-bottom: 1rem;">
                <div style="color:{meta['color']}; font-weight:700; font-size:0.85rem;
                            text-transform:uppercase; letter-spacing:0.08em; margin-bottom:0.4rem;">
                    🎯 Objectif
                </div>
                <div style="color:#1f2937; font-size:0.95rem; line-height:1.55;">
                    {meta['objectif']}
                </div>
            </div>
            """, unsafe_allow_html=True)

            col_a, col_b = st.columns([2, 1], gap="large")

            with col_a:
                steps_html = "".join([
                    f"<li style='margin-bottom:0.5rem; color:#1f2937; line-height:1.45;'>{step}</li>"
                    for step in meta['logique']
                ])
                st.markdown(f"""
                <div style="margin-bottom: 1rem;">
                    <div style="color:{meta['color']}; font-weight:700; font-size:0.85rem;
                                text-transform:uppercase; letter-spacing:0.08em; margin-bottom:0.6rem;">
                        ⚙️ Logique algorithmique
                    </div>
                    <ol style="margin: 0; padding-left: 1.4rem; color:#1f2937;">
                        {steps_html}
                    </ol>
                </div>
                """, unsafe_allow_html=True)

            with col_b:
                cols_html = "".join([f"<code style='background:#e5e7eb; padding:2px 7px; border-radius:4px; margin:2px; display:inline-block; font-size:0.82rem; color:#1f2937;'>{c}</code>" for c in meta['colonnes_entree']])
                seuils_html = "".join([f"<li style='color:#1f2937; font-size:0.9rem; margin-bottom:0.3rem;'>{s}</li>" for s in meta['seuils']])
                out_html = "".join([f"<code style='background:#dcfce7; padding:2px 7px; border-radius:4px; margin:2px; display:inline-block; font-size:0.82rem; color:#166534;'>{c}</code>" for c in meta['sortie']])

                st.markdown(f"""
                <div style="background:#f9fafb; border:1px solid #e5e7eb; border-radius:10px;
                            padding: 0.9rem 1rem; margin-bottom: 0.8rem;">
                    <div style="color:#374151; font-weight:700; font-size:0.78rem;
                                text-transform:uppercase; letter-spacing:0.08em; margin-bottom:0.4rem;">
                        📥 Colonnes utilisées
                    </div>
                    <div style="line-height:1.9;">{cols_html}</div>
                </div>

                <div style="background:#fff7ed; border:1px solid #fed7aa; border-radius:10px;
                            padding: 0.9rem 1rem; margin-bottom: 0.8rem;">
                    <div style="color:#9a3412; font-weight:700; font-size:0.78rem;
                                text-transform:uppercase; letter-spacing:0.08em; margin-bottom:0.4rem;">
                        🎚️ Seuils / paramètres
                    </div>
                    <ul style="margin:0; padding-left:1.1rem;">{seuils_html}</ul>
                </div>

                <div style="background:#f0fdf4; border:1px solid #bbf7d0; border-radius:10px;
                            padding: 0.9rem 1rem;">
                    <div style="color:#166534; font-weight:700; font-size:0.78rem;
                                text-transform:uppercase; letter-spacing:0.08em; margin-bottom:0.4rem;">
                        📤 Colonnes de sortie
                    </div>
                    <div style="line-height:1.9;">{out_html}</div>
                </div>
                """, unsafe_allow_html=True)

            st.markdown(f"""
            <div style="background: linear-gradient(135deg, {meta['color']} 0%, {meta['color']}dd 100%);
                        border-radius: 10px; padding: 0.9rem 1.1rem; margin-top: 0.6rem;
                        color: white;">
                <div style="font-weight:700; font-size:0.78rem; text-transform:uppercase;
                            letter-spacing:0.08em; margin-bottom:0.3rem; opacity:0.9;">
                    ✅ Action recommandée
                </div>
                <div style="font-size:0.95rem; line-height:1.5;">{meta['action']}</div>
            </div>
            """, unsafe_allow_html=True)


# =====================================================================
#  HELPERS
# =====================================================================
def _check_prerequisites(need_api=True):
    if not prod_file or not sinistres_file:
        st.warning("⚠️ Veuillez charger les fichiers Production et Sinistres")
        return False
    if need_api and not api_key:
        st.error("⚠️ Clé API requise")
        return False
    return True


def _load_data():
    prod_df = data_loader.load_excel_or_csv(prod_file)
    sin_df = data_loader.load_excel_or_csv(sinistres_file)
    return data_loader.clean_production(prod_df), data_loader.clean_sinistres(sin_df)


def _test_api():
    import litellm
    litellm.completion(
        model=ai_model,
        messages=[{"role": "user", "content": "OK"}],
        api_key=api_key,
        api_base=api_base if api_base else None,
        max_tokens=3,
        temperature=0.0,
    )


from contextlib import contextmanager


@contextmanager
def _maybe_expander(title, use_expander=False, expanded=False):
    """Wrap a block in st.expander only if use_expander=True, otherwise pass through."""
    if use_expander:
        with st.expander(title, expanded=expanded):
            yield
    else:
        yield


# =====================================================================
#  COMPUTE FUNCTIONS FOR CONTROLS C1..C6  (pure pandas, no AI)
# =====================================================================
def _find_prod_id_col(prod_df):
    for col in prod_df.columns:
        cl = col.lower().strip()
        if 'adhérent' in cl or 'adherent' in cl or 'bénéficiaire' in cl:
            return col
    return None


def _compute_c0(bar_df, annotated_sin_df):
    """C0: Diagnostic - Sinistres non matchés avec le barème."""
    if bar_df is None or bar_df.empty:
        return None
        
    work = annotated_sin_df.copy()
    work['_orig_idx'] = annotated_sin_df.index
    
    c0_mask = work['_code_garantie'].isna() | (work['_code_garantie'] == '')
    c0_rows = work[c0_mask].copy()
    
    c0_rows['Ligne_Excel'] = c0_rows['_orig_idx'].astype(int) + 2
    c0_rows['Rejet_Motifs'] = 'C0 - Non Matché'
    
    return c0_rows.drop(
        columns=['_code_garantie', '_garantie_libelle', '_match_kw', '_orig_idx'],
        errors='ignore'
    )


def _compute_c1(prod_df, sin_df):
    prod_id_col = _find_prod_id_col(prod_df)
    if not prod_id_col:
        return None
    clean_prod_ids = set(
        prod_df[prod_id_col].astype(str).str.strip().str.replace(r'\.0$', '', regex=True).unique()
    )
    clean_sin_ids = (
        sin_df['MatriculeA'].astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
    )
    c1_mask = ~clean_sin_ids.isin(clean_prod_ids)
    c1_df = sin_df[c1_mask].copy()
    c1_df['Ligne_Excel'] = c1_df.index + 2
    c1_df['Rejet_Motifs'] = 'C1'
    return c1_df


def _compute_c2(prod_df, sin_df):
    prod_id_col = _find_prod_id_col(prod_df)
    if not prod_id_col or 'Entrée' not in prod_df.columns or 'Echéance' not in prod_df.columns or 'DatedeSoins' not in sin_df.columns:
        return None
    prod_df = prod_df.copy()
    sin_df = sin_df.copy()
    prod_df['_clean_id'] = prod_df[prod_id_col].astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
    sin_df['_clean_matricule'] = sin_df['MatriculeA'].astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
    prod_dates = prod_df[['_clean_id', 'Entrée', 'Echéance']].copy()
    prod_dates['Entrée'] = pd.to_datetime(prod_dates['Entrée'], errors='coerce')
    prod_dates['Echéance'] = pd.to_datetime(prod_dates['Echéance'], errors='coerce')
    prod_dates = prod_dates.dropna(subset=['_clean_id']).drop_duplicates(subset=['_clean_id'])
    sin_df['_orig_idx'] = sin_df.index
    merged = sin_df.merge(prod_dates, left_on='_clean_matricule', right_on='_clean_id', how='left', suffixes=('', '_prod'))
    merged['DatedeSoins'] = pd.to_datetime(merged['DatedeSoins'], errors='coerce')
    has_prod = merged['Entrée'].notna() & merged['Echéance'].notna()
    c2_mask = has_prod & ((merged['DatedeSoins'] < merged['Entrée']) | (merged['DatedeSoins'] > merged['Echéance']))
    c2_rows = merged[c2_mask].copy()
    c2_rows['Ligne_Excel'] = c2_rows['_orig_idx'].astype(int) + 2
    c2_rows['Rejet_Motifs'] = 'C2'
    return c2_rows.drop(columns=['_clean_matricule', '_clean_id', '_orig_idx'], errors='ignore')


def _compute_c3(sin_df):
    required = ['MatriculeA', 'DatedeSoins', 'codeActe', 'Medecin']
    if any(c not in sin_df.columns for c in required):
        return None
    work = sin_df.copy()
    work['_orig_idx'] = work.index
    work['_clean_matricule'] = work['MatriculeA'].astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
    work['_date_key'] = pd.to_datetime(work['DatedeSoins'], errors='coerce').dt.strftime('%Y-%m-%d').fillna('')
    work['_acte_key'] = work['codeActe'].astype(str).str.strip().str.upper()
    work['_med_key'] = work['Medecin'].astype(str).str.strip().str.upper()
    valid = (work['_clean_matricule'] != '') & (work['_date_key'] != '') & (work['_acte_key'] != '') & (work['_med_key'] != '')
    work_v = work[valid].copy()
    group_cols = ['_clean_matricule', '_date_key', '_acte_key', '_med_key']
    counts = work_v.groupby(group_cols).size().reset_index(name='_occ')
    dups = counts[counts['_occ'] > 1]
    if dups.empty:
        return pd.DataFrame()
    dup_rows = work_v.merge(dups, on=group_cols, how='inner')
    dup_rows = dup_rows.sort_values(['_clean_matricule', '_date_key', '_acte_key', '_med_key', '_orig_idx'])
    dup_rows['Ligne_Excel'] = dup_rows['_orig_idx'].astype(int) + 2
    dup_rows['_group_id'] = dup_rows.groupby(group_cols).ngroup() + 1
    dup_rows['Rejet_Motifs'] = 'C3'
    return dup_rows.drop(columns=['_clean_matricule', '_date_key', '_acte_key', '_med_key', '_orig_idx'], errors='ignore')


def _compute_c4(sin_df):
    required = ['MatriculeA', 'DatedeSoins', 'codeActe']
    if any(c not in sin_df.columns for c in required):
        return None
    work = sin_df.copy()
    work['_orig_idx'] = work.index
    work['_clean_matricule'] = work['MatriculeA'].astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
    work['_acte_key'] = work['codeActe'].astype(str).str.strip().str.upper()
    work['_date'] = pd.to_datetime(work['DatedeSoins'], errors='coerce')
    valid = (work['_clean_matricule'] != '') & (work['_acte_key'] != '') & work['_date'].notna()
    work_v = work[valid].sort_values(['_clean_matricule', '_acte_key', '_date']).copy()
    work_v['_prev_date'] = work_v.groupby(['_clean_matricule', '_acte_key'])['_date'].shift(1)
    work_v['_delta_days'] = (work_v['_date'] - work_v['_prev_date']).dt.days
    c4_mask = work_v['_delta_days'].notna() & (work_v['_delta_days'] > 0) & (work_v['_delta_days'] < 15)
    c4_rows = work_v[c4_mask].copy()
    c4_rows['Ligne_Excel'] = c4_rows['_orig_idx'].astype(int) + 2
    c4_rows['Intervalle_Jours'] = c4_rows['_delta_days'].astype(int)
    c4_rows['Date_Precedente'] = c4_rows['_prev_date']
    c4_rows['Rejet_Motifs'] = 'C4'
    return c4_rows.drop(columns=['_clean_matricule', '_acte_key', '_date', '_prev_date', '_delta_days', '_orig_idx'], errors='ignore')


def _compute_c5(prod_df, sin_df):
    required_sin = ['MatriculeA', 'DatedeSoins', 'codeActe']
    if any(c not in sin_df.columns for c in required_sin) or 'Entrée' not in prod_df.columns:
        return None
    prod_id_col = _find_prod_id_col(prod_df)
    if not prod_id_col:
        return None

    MATERNITY_CODES = {'MAC', 'MACA', 'MACB', 'MACC', 'HHM', 'HHC'}
    MATERNITY_WORDS = ['ACCOUCHEMENT', 'CESARIENNE', 'CÉSARIENNE', 'GROSSESSE', 'MATERNITE', 'MATERNITÉ']
    words_pattern = r'\b(?:' + '|'.join(MATERNITY_WORDS) + r')\b'

    work = sin_df.copy()
    work['_orig_idx'] = work.index
    work['_clean_matricule'] = work['MatriculeA'].astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
    work['_date'] = pd.to_datetime(work['DatedeSoins'], errors='coerce')

    acte_up = work['codeActe'].astype(str).str.upper().str.strip().fillna('')
    is_mat = acte_up.isin(MATERNITY_CODES)
    if 'Actes' in work.columns:
        libelle_up = work['Actes'].astype(str).str.upper().fillna('')
        is_mat = is_mat | libelle_up.str.contains(words_pattern, regex=True, na=False)
    if 'sexe' in work.columns:
        sex_up = work['sexe'].astype(str).str.upper().str.strip()
        is_mat = is_mat & sex_up.isin(['F', 'FEMME', 'FÉMININ', 'FEMININ'])

    prod_df = prod_df.copy()
    prod_df['_clean_id'] = prod_df[prod_id_col].astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
    prod_entry = prod_df[['_clean_id', 'Entrée']].copy()
    prod_entry['Entrée'] = pd.to_datetime(prod_entry['Entrée'], errors='coerce')
    prod_entry = prod_entry.dropna(subset=['_clean_id']).drop_duplicates('_clean_id')

    merged = work[is_mat].merge(prod_entry, left_on='_clean_matricule', right_on='_clean_id', how='left')
    merged['_delta_days'] = (merged['_date'] - merged['Entrée']).dt.days
    c5_mask = merged['_delta_days'].notna() & (merged['_delta_days'] < 270)
    c5_rows = merged[c5_mask].copy()
    c5_rows['Ligne_Excel'] = c5_rows['_orig_idx'].astype(int) + 2
    c5_rows['Jours_Depuis_Entree'] = c5_rows['_delta_days'].astype(int)
    c5_rows['Date_Entree'] = c5_rows['Entrée']
    c5_rows['Rejet_Motifs'] = 'C5'
    return c5_rows.drop(columns=['_clean_matricule', '_clean_id', '_date', '_delta_days', '_orig_idx'], errors='ignore')


def _compute_c6(bar_df, annotated_sin_df, tolerance_pct=5.0):
    required_sin = ['MatriculeA', 'codeActe', 'Reclamé', 'Remboursé']
    if any(c not in annotated_sin_df.columns for c in required_sin):
        return None

    work = annotated_sin_df.copy()
    work['_orig_idx'] = annotated_sin_df.index
    work['_reclame'] = pd.to_numeric(work['Reclamé'], errors='coerce').fillna(0)
    work['_rembourse'] = pd.to_numeric(work['Remboursé'], errors='coerce').fillna(0)
    work['_exclus'] = pd.to_numeric(work['MontantExclus'], errors='coerce').fillna(0) if 'MontantExclus' in work.columns else 0
    work['_tm'] = pd.to_numeric(work['tm'], errors='coerce').fillna(0) if 'tm' in work.columns else 0
    
    work['_base_nette'] = work['_reclame'] - work['_exclus']
    work.loc[work['_base_nette'] < 0, '_base_nette'] = 0
    
    # ---------------------------------------------------------
    # MODE SANS BARÈME : On vérifie juste Remboursé > Reclamé
    # ---------------------------------------------------------
    if bar_df is None or bar_df.empty:
        work['_expected'] = work['_base_nette']
        
        work['_ecart_abs'] = work['_rembourse'] - work['_expected']
        work['_ecart_pct'] = (work['_ecart_abs'] / work['_expected'].replace(0, pd.NA)) * 100
        
        tol = float(tolerance_pct)
        # Sans barème, on ne signale que les SUR-remboursements (> Reclamé)
        c6_mask_sur = (work['_ecart_pct'] > tol) & (work['_base_nette'] > 0)
        
        work['_somme_verif'] = work['_rembourse'] + work['_tm'] + work['_exclus']
        c6_mask_compta = (abs(work['_somme_verif'] - work['_reclame']) > 1) & (work['_reclame'] > 0)
        
        c6_mask = c6_mask_sur | c6_mask_compta
        
        c6_rows = work[c6_mask].copy()
        c6_rows['Ligne_Excel'] = c6_rows['_orig_idx'].astype(int) + 2
        c6_rows['Garantie'] = "Sans Barème"
        c6_rows['Match_KW'] = ""
        c6_rows['Taux_Bareme'] = "100% (Défaut)"
        c6_rows['Montant_Attendu'] = pd.to_numeric(c6_rows['_expected'], errors='coerce').round(0)
        c6_rows['Ecart_FCFA'] = pd.to_numeric(c6_rows['_ecart_abs'], errors='coerce').round(0)
        c6_rows['Ecart_Pct'] = pd.to_numeric(c6_rows['_ecart_pct'], errors='coerce').round(1)
        
        c6_rows['Type_Violation'] = 'INCOHERENCE_COMPTABLE'
        c6_rows.loc[c6_rows['_ecart_pct'] > tol, 'Type_Violation'] = 'SURREMBOURSEMENT'
        c6_rows['Rejet_Motifs'] = 'C6 - ' + c6_rows['Type_Violation']
        
        return c6_rows.drop(
            columns=['_reclame', '_rembourse', '_exclus', '_tm', '_base_nette', '_somme_verif', '_expected', '_ecart_abs', '_ecart_pct', '_orig_idx'],
            errors='ignore'
        )

    # ---------------------------------------------------------
    # MODE AVEC BARÈME
    # ---------------------------------------------------------
    
    work = work.merge(
        bar_df[['code_garantie', 'taux_prive', 'forfait_montant']], 
        left_on='_code_garantie', 
        right_on='code_garantie', 
        how='left'
    )
    
    work['_taux'] = work['taux_prive']
    work['_forfait'] = pd.to_numeric(work['forfait_montant'], errors='coerce').fillna(0)
    
    is_forfait = work['_taux'] == 'FORFAIT'
    is_taux = pd.to_numeric(work['_taux'], errors='coerce').notna() & ~is_forfait
    
    work['_expected'] = 0.0
    work.loc[is_forfait, '_expected'] = work.loc[is_forfait, '_forfait']
    work.loc[is_taux, '_expected'] = work.loc[is_taux, '_base_nette'] * pd.to_numeric(work.loc[is_taux, '_taux'], errors='coerce')
    
    has_rule = is_forfait | is_taux
    has_rule = has_rule & ((work['_reclame'] > 0) | (work['_expected'] > 0))

    work['_ecart_abs'] = work['_rembourse'] - work['_expected']
    work['_ecart_pct'] = (work['_ecart_abs'] / work['_expected'].replace(0, pd.NA)) * 100
    
    tol = float(tolerance_pct)
    c6_mask_bareme = has_rule & (work['_ecart_pct'].abs() > tol)
    
    work['_somme_verif'] = work['_rembourse'] + work['_tm'] + work['_exclus']
    c6_mask_compta = (abs(work['_somme_verif'] - work['_reclame']) > 1) & (work['_reclame'] > 0)
    
    c6_mask = c6_mask_bareme | c6_mask_compta
    
    c6_rows = work[c6_mask].copy()
    c6_rows['Ligne_Excel'] = c6_rows['_orig_idx'].astype(int) + 2
    c6_rows['Garantie'] = c6_rows['_garantie_libelle'].fillna('')
    c6_rows['Match_KW'] = c6_rows['_match_kw'].fillna('')
    c6_rows['Taux_Bareme'] = c6_rows['_taux']
    c6_rows['Montant_Attendu'] = pd.to_numeric(c6_rows['_expected'], errors='coerce').round(0)
    c6_rows['Ecart_FCFA'] = pd.to_numeric(c6_rows['_ecart_abs'], errors='coerce').round(0)
    c6_rows['Ecart_Pct'] = pd.to_numeric(c6_rows['_ecart_pct'], errors='coerce').round(1)
    
    c6_rows['Type_Violation'] = 'INCOHERENCE_COMPTABLE'
    c6_rows.loc[c6_rows['_ecart_pct'] > tol, 'Type_Violation'] = 'SURREMBOURSEMENT'
    c6_rows.loc[c6_rows['_ecart_pct'] < -tol, 'Type_Violation'] = 'SOUS-REMBOURSEMENT'
    c6_rows['Rejet_Motifs'] = 'C6 - ' + c6_rows['Type_Violation']
    
    return c6_rows.drop(
        columns=[
            '_code_garantie', '_garantie_libelle', '_match_kw', 'code_garantie', 
            'taux_prive', 'forfait_montant', '_taux', '_forfait', 
            '_reclame', '_rembourse', '_exclus', '_tm', '_base_nette', '_somme_verif', 
            '_expected', '_ecart_abs', '_ecart_pct', '_orig_idx'
        ],
        errors='ignore'
    )


def _compute_c7(bar_df, annotated_sin_df):
    """C7: Actes Exclus (statut = EXCLU). Tout le remboursé est à récupérer."""
    if bar_df is None or bar_df.empty:
        return None
    required_sin = ['MatriculeA', 'codeActe', 'Remboursé']
    if any(c not in annotated_sin_df.columns for c in required_sin):
        return None
    
    work = annotated_sin_df.copy()
    work['_orig_idx'] = annotated_sin_df.index
    
    work = work.merge(
        bar_df[['code_garantie', 'statut', 'categorie']], 
        left_on='_code_garantie', 
        right_on='code_garantie', 
        how='left'
    )
    work['_rembourse'] = pd.to_numeric(work['Remboursé'], errors='coerce').fillna(0)
    
    c7_mask = (work['statut'] == 'EXCLU') & (work['_rembourse'] > 0)
    
    c7_rows = work[c7_mask].copy()
    c7_rows['Ligne_Excel'] = c7_rows['_orig_idx'].astype(int) + 2
    c7_rows['Garantie'] = c7_rows['_garantie_libelle']
    c7_rows['Match_KW'] = c7_rows['_match_kw']
    c7_rows['Catégorie'] = c7_rows['categorie']
    
    c7_rows['Sévérité'] = 'MODÉRÉ'
    c7_rows.loc[c7_rows['_rembourse'] >= 10000, 'Sévérité'] = 'ÉLEVÉ'
    c7_rows.loc[c7_rows['_rembourse'] >= 50000, 'Sévérité'] = 'CRITIQUE'
    
    c7_rows['Rejet_Motifs'] = 'C7 - Acte Exclu (' + c7_rows['Sévérité'] + ')'
    
    return c7_rows.drop(
        columns=[
            '_code_garantie', '_garantie_libelle', '_match_kw', 'code_garantie', 
            'statut', 'categorie', '_rembourse', '_orig_idx'
        ],
        errors='ignore'
    )


def _compute_c11(bar_df, annotated_sin_df):
    """C11: Cohérence d'âge (vaccins, verres...)."""
    if bar_df is None or bar_df.empty:
        return None
    required_sin = ['MatriculeA', 'codeActe', 'Remboursé', 'dateNaissance', 'DatedeSoins']
    if any(c not in annotated_sin_df.columns for c in required_sin):
        return None
    
    work = annotated_sin_df.copy()
    work['_orig_idx'] = annotated_sin_df.index
    
    work = work.merge(
        bar_df[['code_garantie', 'age_min', 'age_max']], 
        left_on='_code_garantie', 
        right_on='code_garantie', 
        how='left'
    )
    
    work['_date_soins'] = pd.to_datetime(work['DatedeSoins'], errors='coerce')
    work['_date_naiss'] = pd.to_datetime(work['dateNaissance'], errors='coerce')
    work['_age'] = (work['_date_soins'] - work['_date_naiss']).dt.days / 365.25
    work['_rembourse'] = pd.to_numeric(work['Remboursé'], errors='coerce').fillna(0)
    
    has_rule = (work['age_min'].notna() | work['age_max'].notna()) & (work['_rembourse'] > 0)
    calc_df = work[has_rule].copy()
    
    if calc_df.empty:
        empty_res = work.iloc[0:0].copy()
        empty_res['Ligne_Excel'] = []
        return empty_res

    TOLERANCE_AGE = 30 / 365.25
    c11_rows_list = []
    
    # 1. Missing dateNaissance -> C11_DIAG
    mask_diag = calc_df['_date_naiss'].isna()
    if mask_diag.any():
        diag_df = calc_df[mask_diag].copy()
        diag_df['Type_Violation'] = 'DATE_NAISSANCE_MANQUANTE'
        diag_df['Règle'] = "Âge requis, mais date naissance absente"
        c11_rows_list.append(diag_df)
        
    # 2. Too young
    mask_young = calc_df['_age'].notna() & calc_df['age_min'].notna() & (calc_df['_age'] < (calc_df['age_min'] - TOLERANCE_AGE))
    if mask_young.any():
        young_df = calc_df[mask_young].copy()
        young_df['Type_Violation'] = 'TROP_JEUNE'
        young_df['Règle'] = 'Âge (' + young_df['_age'].round(1).astype(str) + ' a) < min (' + young_df['age_min'].astype(str) + ' a)'
        c11_rows_list.append(young_df)
        
    # 3. Too old
    mask_old = calc_df['_age'].notna() & calc_df['age_max'].notna() & (calc_df['_age'] > (calc_df['age_max'] + TOLERANCE_AGE))
    if mask_old.any():
        old_df = calc_df[mask_old].copy()
        old_df['Type_Violation'] = 'TROP_VIEUX'
        old_df['Règle'] = 'Âge (' + old_df['_age'].round(1).astype(str) + ' a) > max (' + old_df['age_max'].astype(str) + ' a)'
        c11_rows_list.append(old_df)
        
    if not c11_rows_list:
        combined_df = calc_df.iloc[0:0].copy()
    else:
        combined_df = pd.concat(c11_rows_list, ignore_index=True)
    
    c11_rows = combined_df.copy()
    if c11_rows.empty:
        empty_res = work.iloc[0:0].copy()
        empty_res['Ligne_Excel'] = pd.Series(dtype='int')
        empty_res['Type_Violation'] = pd.Series(dtype='str')
        empty_res['Règle'] = pd.Series(dtype='str')
        empty_res['Garantie'] = pd.Series(dtype='str')
        empty_res['Age_Calculé'] = pd.Series(dtype='float')
        empty_res['Rejet_Motifs'] = pd.Series(dtype='str')
        empty_res['Ecart_FCFA'] = pd.Series(dtype='float')
        return empty_res

    c11_rows['Ligne_Excel'] = c11_rows['_orig_idx'].astype(int) + 2
    c11_rows['Garantie'] = c11_rows['_garantie_libelle']
    c11_rows['Age_Calculé'] = c11_rows['_age'].round(1)
    c11_rows.loc[c11_rows['Age_Calculé'].isna(), 'Age_Calculé'] = pd.NA
    
    c11_rows['Rejet_Motifs'] = 'C11 - ' + c11_rows['Type_Violation']
    c11_rows['Ecart_FCFA'] = c11_rows['_rembourse']
    
    return c11_rows.drop(
        columns=[
            '_code_garantie', '_garantie_libelle', '_match_kw', 'code_garantie', 
            'age_min', 'age_max', '_date_soins', '_date_naiss', '_age', '_rembourse', '_orig_idx'
        ],
        errors='ignore'
    )


def _compute_c12(bar_df, annotated_sin_df):
    """C12: Forfaits Fixes (taux = FORFAIT). Dépassement du montant forfaitaire."""
    if bar_df is None or bar_df.empty:
        return None
    required_sin = ['MatriculeA', 'codeActe', 'Remboursé']
    if any(c not in annotated_sin_df.columns for c in required_sin):
        return None
    
    work = annotated_sin_df.copy()
    work['_orig_idx'] = annotated_sin_df.index
    
    work = work.merge(
        bar_df[['code_garantie', 'taux_prive', 'forfait_montant']], 
        left_on='_code_garantie', 
        right_on='code_garantie', 
        how='left'
    )
    work['_rembourse'] = pd.to_numeric(work['Remboursé'], errors='coerce').fillna(0)
    work['_forfait'] = pd.to_numeric(work['forfait_montant'], errors='coerce').fillna(0)
    
    is_forfait = (work['taux_prive'] == 'FORFAIT')
    
    mask_incomplet = is_forfait & (work['_forfait'] <= 0)
    mask_over = is_forfait & (work['_forfait'] > 0) & (work['_rembourse'] > work['_forfait'])
    mask_under = is_forfait & (work['_forfait'] > 0) & (work['_rembourse'] < work['_forfait'])
    
    c12_mask = mask_incomplet | mask_over | mask_under
    
    c12_rows = work[c12_mask].copy()
    if c12_rows.empty:
        empty_res = work.iloc[0:0].copy()
        empty_res['Ligne_Excel'] = pd.Series(dtype='int')
        empty_res['Garantie'] = pd.Series(dtype='str')
        empty_res['Montant_Forfait'] = pd.Series(dtype='float')
        empty_res['Ecart_FCFA'] = pd.Series(dtype='float')
        empty_res['Type_Violation'] = pd.Series(dtype='str')
        empty_res['Rejet_Motifs'] = pd.Series(dtype='str')
        return empty_res

    c12_rows['Ligne_Excel'] = c12_rows['_orig_idx'].astype(int) + 2
    c12_rows['Garantie'] = c12_rows['_garantie_libelle']
    c12_rows['Montant_Forfait'] = c12_rows['_forfait']
    c12_rows['Ecart_FCFA'] = c12_rows['_rembourse'] - c12_rows['_forfait']
    
    c12_rows['Type_Violation'] = ''
    c12_rows.loc[mask_incomplet, 'Type_Violation'] = 'CONFIG_INCOMPLETE'
    c12_rows.loc[mask_over, 'Type_Violation'] = 'SUR-REMBOURSEMENT'
    c12_rows.loc[mask_under, 'Type_Violation'] = 'SOUS-REMBOURSEMENT'
    
    c12_rows['Rejet_Motifs'] = 'C12 - ' + c12_rows['Type_Violation']
    
    return c12_rows.drop(
        columns=[
            '_code_garantie', '_garantie_libelle', '_match_kw', 'code_garantie', 
            'taux_prive', 'forfait_montant', '_forfait', '_rembourse', '_orig_idx'
        ],
        errors='ignore'
    )


def _compute_c13(bar_df, annotated_sin_df):
    """C13: Nouveau-né (premiers soins couverts < 7j)."""
    if bar_df is None or bar_df.empty:
        return None
    required_sin = ['MatriculeA', 'codeActe', 'Remboursé', 'dateNaissance', 'DatedeSoins']
    if any(c not in annotated_sin_df.columns for c in required_sin):
        return None
    
    work = annotated_sin_df.copy()
    work['_orig_idx'] = annotated_sin_df.index
    
    work = work.merge(
        bar_df[['code_garantie', 'nb_jours_couverture']], 
        left_on='_code_garantie', 
        right_on='code_garantie', 
        how='left'
    )
    
    work['_date_soins'] = pd.to_datetime(work['DatedeSoins'], errors='coerce')
    work['_date_naiss'] = pd.to_datetime(work['dateNaissance'], errors='coerce')
    work['_jours'] = (work['_date_soins'] - work['_date_naiss']).dt.days
    work['_rembourse'] = pd.to_numeric(work['Remboursé'], errors='coerce').fillna(0)
    
    has_rule_7j = work['nb_jours_couverture'].notna() & work['_jours'].notna() & (work['_rembourse'] > 0)
    c13_mask_7j = has_rule_7j & (work['_jours'] > work['nb_jours_couverture'])
    
    c13_rows = work[c13_mask_7j].copy()
    c13_rows['Ligne_Excel'] = c13_rows['_orig_idx'].astype(int) + 2
    c13_rows['Garantie'] = c13_rows['_garantie_libelle']
    c13_rows['Jours_Depuis_Naissance'] = c13_rows['_jours']
    c13_rows['Rejet_Motifs'] = 'C13 - Délai de couverture expiré'
    
    return c13_rows.drop(
        columns=[
            '_code_garantie', '_garantie_libelle', '_match_kw', 'code_garantie', 
            'nb_jours_couverture', '_date_soins', '_date_naiss', '_jours', '_rembourse', '_orig_idx'
        ],
        errors='ignore'
    )


def _compute_c8(bar_df, annotated_sin_df):
    """C8: Dépassements de plafonds annuels (par groupe de plafond ou garantie)."""
    if bar_df is None or bar_df.empty:
        return None
    required_sin = ['MatriculeA', 'codeActe', 'Remboursé', 'DatedeSoins']
    if any(c not in annotated_sin_df.columns for c in required_sin):
        return None
    
    work = annotated_sin_df.copy()
    work['_orig_idx'] = annotated_sin_df.index
    
    work = work.merge(
        bar_df[['code_garantie', 'mode_plafond', 'plafond_montant', 'plafond_groupe']], 
        left_on='_code_garantie', 
        right_on='code_garantie', 
        how='left'
    )
    
    work['_rembourse'] = pd.to_numeric(work['Remboursé'], errors='coerce').fillna(0)
    work['_date_soins'] = pd.to_datetime(work['DatedeSoins'], errors='coerce')
    work['_annee'] = work['_date_soins'].dt.year
    work['_plafond_mode'] = work['mode_plafond'].fillna('').str.upper()
    
    groupe_clean = work['plafond_groupe'].fillna('').str.strip()
    work['_enveloppe'] = groupe_clean.replace('', pd.NA).fillna(work['code_garantie'])
    
    mask_calc = (
        (work['_rembourse'] > 0) & 
        work['_annee'].notna() & 
        work['_enveloppe'].notna() & 
        work['plafond_montant'].notna() & 
        (work['_plafond_mode'].isin(['ANNUEL', 'PARTAGE', 'PAR_JOUR', 'PAR_EVENEMENT', 'PAR_CAS']))
    )
    
    calc_df = work[mask_calc].copy()
    if calc_df.empty:
        empty_res = work.iloc[0:0].copy()
        empty_res['Ligne_Excel'] = pd.Series(dtype='int')
        empty_res['Garantie'] = pd.Series(dtype='str')
        empty_res['Enveloppe'] = pd.Series(dtype='str')
        empty_res['Plafond'] = pd.Series(dtype='float')
        empty_res['Montant_Epuisé'] = pd.Series(dtype='float')
        empty_res['Date_Epuisement'] = pd.Series(dtype='object')
        empty_res['Mode'] = pd.Series(dtype='str')
        empty_res['Ecart_FCFA'] = pd.Series(dtype='float')
        empty_res['Rejet_Motifs'] = pd.Series(dtype='str')
        return empty_res

    if 'Ligne_Excel' not in calc_df.columns:
        calc_df['Ligne_Excel'] = calc_df['_orig_idx'] + 2

    import numpy as np
    res_list = []

    # ====== ANNUEL / PARTAGE ======
    is_annuel = calc_df['_plafond_mode'].isin(['ANNUEL', 'PARTAGE'])
    annuel_df = calc_df[is_annuel].copy()
    if not annuel_df.empty:
        annuel_df = annuel_df.sort_values(by=['MatriculeA', '_enveloppe', '_annee', '_date_soins', 'Ligne_Excel'])
        annuel_df['_cumul'] = annuel_df.groupby(['MatriculeA', '_enveloppe', '_annee'])['_rembourse'].cumsum()
        annuel_df['_cumul_avant'] = annuel_df['_cumul'] - annuel_df['_rembourse']
        annuel_df['_depassement'] = np.maximum(0, annuel_df['_cumul'] - annuel_df['plafond_montant'])
        annuel_df['_depassement'] = np.minimum(annuel_df['_rembourse'], annuel_df['_depassement'])
        annuel_df['Date_Epuisement'] = annuel_df['_date_soins']
        res_list.append(annuel_df)

    # ====== PAR_JOUR ======
    is_jour = calc_df['_plafond_mode'] == 'PAR_JOUR'
    jour_df = calc_df[is_jour].copy()
    if not jour_df.empty:
        jour_df = jour_df.sort_values(by=['MatriculeA', '_enveloppe', '_date_soins', 'Ligne_Excel'])
        jour_df['_cumul'] = jour_df.groupby(['MatriculeA', '_enveloppe', '_date_soins'])['_rembourse'].cumsum()
        jour_df['_cumul_avant'] = jour_df['_cumul'] - jour_df['_rembourse']
        jour_df['_depassement'] = np.maximum(0, jour_df['_cumul'] - jour_df['plafond_montant'])
        jour_df['_depassement'] = np.minimum(jour_df['_rembourse'], jour_df['_depassement'])
        jour_df['Date_Epuisement'] = jour_df['_date_soins']
        res_list.append(jour_df)

    # ====== PAR_EVENEMENT / PAR_CAS ======
    is_evt = calc_df['_plafond_mode'].isin(['PAR_EVENEMENT', 'PAR_CAS'])
    evt_df = calc_df[is_evt].copy()
    if not evt_df.empty:
        evt_df['_cumul'] = evt_df['_rembourse']
        evt_df['_cumul_avant'] = 0
        evt_df['_depassement'] = np.maximum(0, evt_df['_rembourse'] - evt_df['plafond_montant'])
        evt_df['Date_Epuisement'] = evt_df['_date_soins']
        res_list.append(evt_df)

    if res_list:
        combined_df = pd.concat(res_list, ignore_index=True)
    else:
        combined_df = calc_df.iloc[0:0].copy()
        combined_df['_depassement'] = 0

    c8_mask = combined_df['_depassement'] > 0
    c8_rows = combined_df[c8_mask].copy()
    
    c8_rows['Ligne_Excel'] = c8_rows['_orig_idx'].astype(int) + 2
    c8_rows['Garantie'] = c8_rows['_garantie_libelle']
    c8_rows['Enveloppe'] = c8_rows['_enveloppe']
    c8_rows['Plafond'] = c8_rows['plafond_montant']
    c8_rows['Montant_Epuisé'] = c8_rows['_cumul_avant']
    c8_rows['Date_Epuisement'] = c8_rows['Date_Epuisement']
    c8_rows['Mode'] = c8_rows['_plafond_mode']
    c8_rows['Ecart_FCFA'] = c8_rows['_depassement']
    c8_rows['Rejet_Motifs'] = 'C8 - Plafond Dépassé (' + c8_rows['Mode'] + ')'
    
    return c8_rows.drop(
        columns=[
            '_code_garantie', '_garantie_libelle', '_match_kw', 'code_garantie', 
            'mode_plafond', 'plafond_montant', 'plafond_groupe', '_date_soins', 
            '_annee', '_plafond_mode', '_enveloppe', '_cumul', '_cumul_avant', 
            '_depassement', '_rembourse', '_orig_idx'
        ],
        errors='ignore'
    )
    
def _compute_c9(annotated_sin_df):
    """C9: Plafond global personne / famille (1 000 000 FCFA / personne, 1 750 000 FCFA / famille)."""
    required_sin = ['MatriculeA', 'Remboursé', 'DatedeSoins']
    if any(c not in annotated_sin_df.columns for c in required_sin):
        return None
    
    # Imports globaux
    from engine.bareme import GLOBAL_CAP_PER_PERSON, GLOBAL_CAP_PER_FAMILY
    
    work = annotated_sin_df.copy()
    work['_orig_idx'] = annotated_sin_df.index
    work['_rembourse'] = pd.to_numeric(work['Remboursé'], errors='coerce').fillna(0)
    work['_date_soins'] = pd.to_datetime(work['DatedeSoins'], errors='coerce')
    work['_annee'] = work['_date_soins'].dt.year
    
    mask_calc = (work['_rembourse'] > 0) & work['_annee'].notna()
    calc_df = work[mask_calc].copy()
    if calc_df.empty:
        empty_res = work.iloc[0:0].copy()
        empty_res['Ligne_Excel'] = pd.Series(dtype='int')
        empty_res['Ecart_FCFA'] = pd.Series(dtype='float')
        empty_res['Type_Violation'] = pd.Series(dtype='str')
        empty_res['Plafond_Pers'] = pd.Series(dtype='float')
        empty_res['Plafond_Fam'] = pd.Series(dtype='float')
        empty_res['Dépassement_Pers'] = pd.Series(dtype='float')
        empty_res['Dépassement_Fam'] = pd.Series(dtype='float')
        empty_res['Rejet_Motifs'] = pd.Series(dtype='str')
        return empty_res
        
    if 'Ligne_Excel' not in calc_df.columns:
        calc_df['Ligne_Excel'] = calc_df['_orig_idx'] + 2
    calc_df = calc_df.sort_values(by=['MatriculeA', '_annee', '_date_soins', 'Ligne_Excel'])
    
    # 1. Cumul par personne
    calc_df['_cumul_pers'] = calc_df.groupby(['MatriculeA', '_annee'])['_rembourse'].cumsum()
    
    # 2. Cumul par famille (MatriculeP s'il existe)
    if 'MatriculeP' in calc_df.columns:
        calc_df['_mat_p'] = calc_df['MatriculeP'].astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
        calc_df['_mat_p'] = calc_df['_mat_p'].replace(['nan', 'None', '', 'NaN'], pd.NA)
        calc_df['_mat_p'] = calc_df['_mat_p'].fillna(calc_df['MatriculeA'])
        
        # Retrier chronologiquement par famille pour le cumul famille
        calc_df = calc_df.sort_values(by=['_mat_p', '_annee', '_date_soins', 'Ligne_Excel'])
        calc_df['_cumul_fam'] = calc_df.groupby(['_mat_p', '_annee'])['_rembourse'].cumsum()
    else:
        calc_df['_cumul_fam'] = 0

    import numpy as np
    
    # Dépassement Personne
    dep_pers = np.maximum(0, calc_df['_cumul_pers'] - GLOBAL_CAP_PER_PERSON)
    dep_pers = np.minimum(calc_df['_rembourse'], dep_pers)
    
    # Dépassement Famille
    dep_fam = np.maximum(0, calc_df['_cumul_fam'] - GLOBAL_CAP_PER_FAMILY)
    dep_fam = np.minimum(calc_df['_rembourse'], dep_fam)
    
    # Le dépassement final retenu est le max des deux (si on dépasse les deux, on retient la plus grosse violation sur cette ligne)
    calc_df['_depassement'] = np.maximum(dep_pers, dep_fam)
    
    c9_mask = calc_df['_depassement'] > 0
    c9_rows = calc_df[c9_mask].copy()
    
    c9_rows['Ligne_Excel'] = c9_rows['_orig_idx'].astype(int) + 2
    c9_rows['Plafond_Pers'] = GLOBAL_CAP_PER_PERSON
    c9_rows['Plafond_Fam'] = GLOBAL_CAP_PER_FAMILY
    
    c9_rows['Dépassement_Pers'] = np.minimum(c9_rows['_rembourse'], np.maximum(0, c9_rows['_cumul_pers'] - GLOBAL_CAP_PER_PERSON))
    c9_rows['Dépassement_Fam'] = np.minimum(c9_rows['_rembourse'], np.maximum(0, c9_rows['_cumul_fam'] - GLOBAL_CAP_PER_FAMILY))
    
    c9_rows['Ecart_FCFA'] = c9_rows['_depassement']
    
    c9_rows['Type_Violation'] = ''
    c9_rows.loc[(c9_rows['Dépassement_Pers'] > 0) & (c9_rows['Dépassement_Fam'] <= 0), 'Type_Violation'] = 'PERSONNE'
    c9_rows.loc[(c9_rows['Dépassement_Pers'] <= 0) & (c9_rows['Dépassement_Fam'] > 0), 'Type_Violation'] = 'FAMILLE'
    c9_rows.loc[(c9_rows['Dépassement_Pers'] > 0) & (c9_rows['Dépassement_Fam'] > 0), 'Type_Violation'] = 'LES_DEUX'
    
    c9_rows['Rejet_Motifs'] = 'C9 - Plafond Global (' + c9_rows['Type_Violation'] + ')'
    
    return c9_rows.drop(
        columns=[
            '_rembourse', '_date_soins', '_annee', '_cumul_pers', '_cumul_fam', '_mat_p', '_depassement', '_orig_idx'
        ],
        errors='ignore'
    )


def _compute_c10(bar_df, annotated_sin_df):
    """C10: Fréquence d'actes (ex: 2 hospi / an, 3 échos / grossesse)."""
    if bar_df is None or bar_df.empty:
        return None
    required_sin = ['MatriculeA', 'codeActe', 'DatedeSoins']
    if any(c not in annotated_sin_df.columns for c in required_sin):
        return None
    
    work = annotated_sin_df.copy()
    work['_orig_idx'] = annotated_sin_df.index
    
    work = work.merge(
        bar_df[['code_garantie', 'nb_max_periode', 'unite_periode']], 
        left_on='_code_garantie', 
        right_on='code_garantie', 
        how='left'
    )
    
    work['_date_soins'] = pd.to_datetime(work['DatedeSoins'], errors='coerce')
    work['_annee'] = work['_date_soins'].dt.year
    work['_rembourse'] = pd.to_numeric(work['Remboursé'], errors='coerce').fillna(0)
    
    has_rule = work['nb_max_periode'].notna() & work['unite_periode'].isin(['AN', 'GROSSESSE', 'JOURS', 'HOSPI'])
    calc_df = work[has_rule].copy()
    if calc_df.empty:
        empty_res = work.iloc[0:0].copy()
        empty_res['Ligne_Excel'] = pd.Series(dtype='int')
        empty_res['Garantie'] = pd.Series(dtype='str')
        empty_res['Compte'] = pd.Series(dtype='int')
        empty_res['Limite'] = pd.Series(dtype='int')
        empty_res['Période'] = pd.Series(dtype='str')
        empty_res['Ecart_FCFA'] = pd.Series(dtype='float')
        empty_res['Rejet_Motifs'] = pd.Series(dtype='str')
        return empty_res

    if 'Ligne_Excel' not in calc_df.columns:
        calc_df['Ligne_Excel'] = calc_df['_orig_idx'] + 2
        
    res_list = []
    
    # 1. ANNUEL
    is_an = calc_df['unite_periode'] == 'AN'
    an_df = calc_df[is_an].copy()
    if not an_df.empty:
        an_df = an_df.sort_values(by=['MatriculeA', '_code_garantie', '_annee', '_date_soins', 'Ligne_Excel'])
        an_df['_acte_count'] = an_df.groupby(['MatriculeA', '_code_garantie', '_annee']).cumcount() + 1
        res_list.append(an_df)
        
    # 2. GROSSESSE (fenêtre 280 jours)
    is_gr = calc_df['unite_periode'] == 'GROSSESSE'
    gr_df = calc_df[is_gr].copy()
    if not gr_df.empty:
        gr_df = gr_df.sort_values(by=['MatriculeA', '_code_garantie', '_date_soins', 'Ligne_Excel'])
        gr_df['_diff_days'] = gr_df.groupby(['MatriculeA', '_code_garantie'])['_date_soins'].diff().dt.days
        gr_df['_new_grossesse'] = (gr_df['_diff_days'] > 280) | gr_df['_diff_days'].isna()
        gr_df['_grossesse_id'] = gr_df.groupby(['MatriculeA', '_code_garantie'])['_new_grossesse'].cumsum()
        gr_df['_acte_count'] = gr_df.groupby(['MatriculeA', '_code_garantie', '_grossesse_id']).cumcount() + 1
        res_list.append(gr_df)
        
    # 3. JOURS
    is_jr = calc_df['unite_periode'] == 'JOURS'
    jr_df = calc_df[is_jr].copy()
    if not jr_df.empty:
        jr_df = jr_df.sort_values(by=['MatriculeA', '_code_garantie', '_date_soins', 'Ligne_Excel'])
        jr_df['_acte_count'] = jr_df.groupby(['MatriculeA', '_code_garantie', '_date_soins']).cumcount() + 1
        res_list.append(jr_df)
        
    # 4. HOSPI (considère que diff_days <= 1 = même hospitalisation)
    is_hospi = calc_df['unite_periode'] == 'HOSPI'
    hospi_df = calc_df[is_hospi].copy()
    if not hospi_df.empty:
        hospi_df = hospi_df.sort_values(by=['MatriculeA', '_code_garantie', '_date_soins', 'Ligne_Excel'])
        hospi_df['_diff_days'] = hospi_df.groupby(['MatriculeA', '_code_garantie'])['_date_soins'].diff().dt.days
        hospi_df['_new_hospi'] = (hospi_df['_diff_days'] > 1) | hospi_df['_diff_days'].isna()
        hospi_df['_hospi_id'] = hospi_df.groupby(['MatriculeA', '_code_garantie'])['_new_hospi'].cumsum()
        hospi_df['_acte_count'] = hospi_df.groupby(['MatriculeA', '_code_garantie', '_hospi_id']).cumcount() + 1
        res_list.append(hospi_df)

    if not res_list:
        combined_df = calc_df.iloc[0:0].copy()
        combined_df['_acte_count'] = 0
    else:
        combined_df = pd.concat(res_list, ignore_index=True)
        
    c10_mask = combined_df['_acte_count'] > combined_df['nb_max_periode']
    c10_rows = combined_df[c10_mask].copy()
    
    c10_rows['Ligne_Excel'] = c10_rows['_orig_idx'].astype(int) + 2
    c10_rows['Garantie'] = c10_rows['_garantie_libelle']
    c10_rows['Compte'] = c10_rows['_acte_count']
    c10_rows['Limite'] = c10_rows['nb_max_periode']
    c10_rows['Période'] = c10_rows['unite_periode']
    c10_rows['Ecart_FCFA'] = c10_rows['_rembourse']
    c10_rows['Rejet_Motifs'] = 'C10 - Fréquence Dépassée'
    
    return c10_rows.drop(
        columns=[
            '_code_garantie', '_garantie_libelle', '_match_kw', 'code_garantie', 
            'nb_max_periode', 'unite_periode', '_date_soins', '_annee', '_acte_count', 
            '_rembourse', '_diff_days', '_new_grossesse', '_grossesse_id', '_new_hospi', '_hospi_id', '_orig_idx'
        ],
        errors='ignore'
    )

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800;900&display=swap');

/* ==============================================================
   DESIGN TOKENS — Inspired by DaisyUI "light" theme
============================================================== */
:root {
    /* Primary palette — DaisyUI light (style Cotation Automobile) */
    --primary:         #6366f1;   /* indigo 500 (doux) */
    --primary-strong:  #4f46e5;   /* indigo 600 pour solid CTA */
    --primary-focus:   #4338ca;
    --primary-soft:    #eef2ff;   /* bg bannières */
    --primary-soft-2:  #e0e7ff;   /* hover */
    --primary-content: #ffffff;

    --secondary:       #7c3aed;   /* violet 600 pour variantes */
    --secondary-soft:  #f3eeff;

    --accent:          #14b8a6;   /* teal 500 discret */
    --accent-soft:     #ccfbf1;

    --neutral:         #1e293b;   /* slate 800 */
    --neutral-focus:   #0f172a;

    /* États — DaisyUI-like semantic */
    --success:        #3fa95e;   /* vert "Calculer" (capture de référence) */
    --success-strong: #2f8647;   /* hover plus foncé */
    --success-soft:   #e3f3e8;   /* fond pastel cohérent */
    --info:           #3b82f6;
    --info-soft:      #dbeafe;
    --warning:        #f59e0b;
    --warning-soft:   #fef3c7;
    --error:          #ef4444;
    --error-soft:     #fee2e2;

    /* Surfaces */
    --base-100: #ffffff;
    --base-200: #f8fafc;
    --base-300: #f1f5f9;

    /* Text */
    --text-strong: #0f172a;
    --text:        #334155;
    --text-soft:   #475569;
    --text-muted:  #64748b;

    --border:       #e2e8f0;
    --border-strong:#cbd5e1;
    --surface:      #ffffff;

    --radius-sm: 6px;
    --radius:    8px;
    --radius-lg: 12px;
    --radius-xl: 16px;

    --shadow-xs: 0 1px 2px rgba(15,23,42,.04);
    --shadow-sm: 0 1px 3px rgba(15,23,42,.05), 0 1px 2px rgba(15,23,42,.03);
    --shadow-md: 0 4px 14px rgba(15,23,42,.06), 0 2px 6px rgba(15,23,42,.04);
    --shadow-lg: 0 14px 40px -12px rgba(99,102,241,.18), 0 4px 14px rgba(15,23,42,.05);
    --shadow-glow-primary: 0 8px 22px -6px rgba(99,102,241,.32), 0 2px 8px rgba(99,102,241,.18);
    --shadow-glow-success: 0 8px 22px -6px rgba(63,169,94,.32),  0 2px 8px rgba(63,169,94,.2);
}

/* ==============================================================
   ANIMATIONS (inspirées du thème fourni)
============================================================== */
@keyframes shimmer {
    0%   { left: -100%; }
    100% { left: 100%; }
}
@keyframes fade-in {
    from { opacity: 0; }
    to   { opacity: 1; }
}
@keyframes scale-in {
    from { opacity: 0; transform: scale(0.97); }
    to   { opacity: 1; transform: scale(1); }
}

.anim-shimmer { animation: shimmer 2s infinite; }
.anim-fade-in { animation: fade-in .25s ease-in-out; }
.anim-scale-in { animation: scale-in .25s ease-in-out; }

/* ==============================================================
   GLOBAL RESET + FONT
============================================================== */
html, body, .stApp, [class*="css"] {
    font-family: 'Inter','Segoe UI',sans-serif !important;
    color: var(--text) !important;
}
.stApp {
    background: #ffffff;
}
.block-container { padding-top: 1.2rem !important; padding-bottom: 3rem; max-width: 1400px; animation: fade-in .25s ease-in-out; }
#MainMenu, footer { visibility: hidden; }
header[data-testid="stHeader"] { background: transparent !important; }

/* ==============================================================
   DEFAULT TEXT COLORS (lisibilité absolue)
============================================================== */
.stApp p, .stApp li, .stApp span, .stApp label, .stApp strong {
    color: var(--text);
}
.stApp h1, .stApp h2, .stApp h3, .stApp h4 { color: var(--text-strong) !important; }

/* ==============================================================
   HERO — simple bandeau blanc avec accent indigo
============================================================== */
.hero {
    position: relative; overflow: hidden;
    padding: 2rem 2.4rem;
    border-radius: var(--radius-lg);
    margin-bottom: 1.6rem;
    background:
        radial-gradient(600px 320px at 100% 0%, rgba(63,169,94,.48) 0%, transparent 68%),
        radial-gradient(520px 320px at 0% 100%, rgba(47,134,71,.30) 0%, transparent 70%),
        linear-gradient(135deg, #d9efdf 0%, #a8dcb6 50%, #6cc389 100%);
    border: 1px solid #9fd3ac;
    box-shadow: 0 10px 28px -10px rgba(63,169,94,.35), 0 4px 10px -4px rgba(47,134,71,.18);
    animation: fade-in .25s ease-in-out;
}
.hero-inner { position: relative; z-index: 1; }
.hero-eyebrow {
    display: inline-flex; align-items: center; gap: .45rem;
    padding: 6px 12px; border-radius: 999px;
    background: rgba(255,255,255,.94);
    color: #1f5c32 !important;
    border: 1px solid rgba(255,255,255,.9);
    font-size: .74rem; font-weight: 700; letter-spacing: .06em; text-transform: uppercase;
    margin-bottom: 1rem;
    backdrop-filter: blur(8px);
    box-shadow: 0 1px 3px rgba(31,92,50,.08);
}
.hero-title {
    font-family: Inter, sans-serif;
    font-size: 2rem; font-weight: 800; line-height: 1.2;
    margin: 0 0 .5rem 0; letter-spacing: -.02em;
    color: #0e2f1a !important;
}
.hero-sub {
    font-size: 1rem; max-width: 780px; font-weight: 500;
    color: #1f5c32 !important;
    line-height: 1.55;
}
.hero-pills {
    display: flex; gap: .5rem; margin-top: 1.1rem; flex-wrap: wrap;
}
.hero-pill {
    display: inline-flex; align-items: center; gap: .4rem;
    padding: 6px 12px; border-radius: 8px;
    background: rgba(255,255,255,.94);
    color: #1f5c32 !important;
    border: 1px solid rgba(255,255,255,.9);
    font-size: .78rem; font-weight: 600;
    backdrop-filter: blur(6px);
    box-shadow: 0 1px 3px rgba(31,92,50,.08);
}
/* ==============================================================
   SECTION TITLES — style DaisyUI / Cotation Automobile
   (titre indigo + bannière lavande pâle optionnelle)
============================================================== */
.section-title {
    font-family: Inter, sans-serif;
    font-size: 1rem; font-weight: 700;
    color: var(--primary) !important;
    margin: .2rem 0 .4rem 0;
    display: flex; align-items: center; gap: .5rem;
    text-transform: none; letter-spacing: -0.005em;
}
.section-sub {
    color: var(--text-muted) !important; font-size: .88rem;
    margin-top: 0; margin-bottom: 1rem;
}
.section-title-dot {
    width: 6px; height: 6px; border-radius: 50%;
    background: var(--primary);
    box-shadow: 0 0 0 3px rgba(99,102,241,.14);
}

/* Bannière lavande (type "Catégorie 1 : Véhicules Particuliers") */
.section-banner {
    background: var(--primary-soft);
    color: var(--text-strong) !important;
    border-radius: var(--radius);
    padding: .9rem 1.2rem;
    margin: 1rem 0 1.25rem 0;
    font-weight: 600;
    font-size: .95rem;
    border: 1px solid var(--primary-soft-2);
}

/* ==============================================================
   TABS  (pilules avec fond dégradé sur active)
============================================================== */
.stTabs [data-baseweb="tab-list"] {
    gap: 6px !important;
    background: rgba(255,255,255,.7);
    backdrop-filter: blur(14px);
    padding: 6px !important;
    border-radius: 14px !important;
    border: 1px solid var(--border) !important;
    box-shadow: var(--shadow-sm);
}
.stTabs [data-baseweb="tab-list"] button {
    padding: 10px 22px !important;
    border-radius: 10px !important;
    font-weight: 600 !important;
    color: var(--text-muted) !important;
    background: transparent !important;
    border: none !important;
    transition: all .2s ease !important;
}
.stTabs [data-baseweb="tab-list"] button:hover {
    background: var(--primary-soft) !important; color: var(--primary) !important;
}
.stTabs [aria-selected="true"] {
    background: #ffffff !important;
    box-shadow: 0 2px 4px -1px rgba(99,102,241,.12), 0 1px 2px -1px rgba(15,23,42,.05) !important;
    border: 1px solid var(--primary-soft-2) !important;
}
.stTabs [aria-selected="true"], .stTabs [aria-selected="true"] * {
    color: var(--text-strong) !important;
}
.stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"] { display: none !important; }

/* ==============================================================
   INPUTS
============================================================== */
.stTextInput > div > div,
.stTextArea > div > div,
.stSelectbox > div > div {
    border-radius: 10px !important;
    border: 1px solid var(--border) !important;
    background: #ffffff !important;
    transition: all .15s ease !important;
}
.stTextInput input, .stTextArea textarea {
    background: #ffffff !important;
    color: var(--text-strong) !important;
    padding: .6rem .9rem !important;
}
.stTextInput input:focus, .stTextArea textarea:focus {
    border-color: var(--primary) !important;
    box-shadow: 0 0 0 3px rgba(99,102,241,.18) !important;
}
.stSelectbox [data-baseweb="select"] * { color: var(--text-strong) !important; }
[data-baseweb="popover"] [role="listbox"] { background: #ffffff !important; border: 1px solid var(--border) !important; border-radius: 10px !important; box-shadow: var(--shadow-md) !important; }
[data-baseweb="popover"] li { background: #ffffff !important; color: var(--text) !important; }
[data-baseweb="popover"] li:hover { background: var(--primary-soft) !important; color: var(--primary) !important; }

[data-testid="stWidgetLabel"], [data-testid="stWidgetLabel"] * {
    font-weight: 600 !important; color: var(--text-strong) !important;
    font-size: .88rem !important; margin-bottom: .35rem !important;
}
::placeholder { color: #94a3b8 !important; opacity: 1; }

/* File uploader — dashed border indigo comme "Cliquez pour scanner..." */
.stFileUploader > section {
    border: 2px dashed var(--primary-soft-2) !important;
    border-radius: var(--radius) !important;
    background: var(--primary-soft) !important;
    padding: 1rem !important;
    transition: all .2s ease !important;
}
.stFileUploader > section:hover {
    border-color: var(--primary) !important;
    background: var(--primary-soft-2) !important;
}
.stFileUploader section, .stFileUploader section *,
.stFileUploader small, .stFileUploader span { color: var(--text) !important; }
.stFileUploader button {
    background: #ffffff !important; color: var(--primary) !important;
    border: 1px solid var(--border) !important; font-weight: 600 !important;
}
.stFileUploader button:hover { background: var(--primary-soft) !important; }

/* ==============================================================
   BUTTONS — DaisyUI style (primary = indigo solid, CTA = green)
============================================================== */
.stButton > button, .stDownloadButton > button {
    border-radius: var(--radius) !important;
    font-weight: 600 !important;
    padding: .6rem 1.4rem !important;
    border: none !important;
    font-size: .9rem !important;
    transition: all .2s ease !important;
    letter-spacing: -.005em;
}

/* Primary = indigo solid (comme "Scanner carte grise") */
.stButton > button[data-testid="baseButton-primary"] {
    background: var(--primary-strong) !important;
    color: #ffffff !important;
    box-shadow: var(--shadow-sm) !important;
}
.stButton > button[data-testid="baseButton-primary"] * { color: #ffffff !important; }
.stButton > button[data-testid="baseButton-primary"]:hover {
    background: var(--primary-focus) !important;
    transform: translateY(-1px);
    box-shadow: var(--shadow-glow-primary) !important;
}

/* Secondary = green solid (comme "Calculer") */
.stButton > button[data-testid="baseButton-secondary"] {
    background: var(--success) !important;
    color: #ffffff !important;
    box-shadow: var(--shadow-sm) !important;
}
.stButton > button[data-testid="baseButton-secondary"] * { color: #ffffff !important; }
.stButton > button[data-testid="baseButton-secondary"]:hover {
    background: var(--success-strong) !important;
    transform: translateY(-1px);
    box-shadow: var(--shadow-glow-success) !important;
}

/* Download = outline indigo (bouton "ghost") */
.stDownloadButton > button {
    background: #ffffff !important;
    color: var(--primary) !important;
    border: 1px solid var(--border) !important;
}
.stDownloadButton > button * { color: var(--primary) !important; }
.stDownloadButton > button:hover {
    border-color: var(--primary) !important;
    background: var(--primary-soft) !important;
    transform: translateY(-1px);
}

/* ==============================================================
   UPLOAD CARDS — DaisyUI card feel
============================================================== */
.upload-card {
    background: #ffffff;
    border: 1px solid var(--border);
    border-radius: var(--radius-lg);
    padding: 1.4rem 1.25rem 1rem 1.25rem;
    margin-bottom: .5rem;
    box-shadow: var(--shadow-sm);
    transition: all .25s ease;
    position: relative;
    overflow: hidden;
    animation: scale-in .25s ease-in-out;
}
.upload-card:hover {
    box-shadow: var(--shadow-md);
    border-color: var(--primary-soft-2);
    transform: translateY(-2px);
}
.upload-card::before {
    content: ""; position: absolute; top: 0; left: 0; right: 0; height: 3px;
    background: var(--primary);
    opacity: 0; transition: opacity .25s ease;
}
.upload-card:hover::before { opacity: 1; }

.upload-icon {
    width: 44px; height: 44px; border-radius: 10px;
    display: flex; align-items: center; justify-content: center;
    font-size: 1.25rem; margin-bottom: .7rem;
    font-weight: 700;
}
.upload-icon.indigo  { background: var(--primary-soft);   color: var(--primary) !important; border: 1px solid var(--primary-soft-2); }
.upload-icon.pink    { background: #fdf2f8;              color: #db2777 !important;       border: 1px solid #fbcfe8; }
.upload-icon.emerald { background: var(--success-soft);   color: var(--success-strong) !important; border: 1px solid #bbf7d0; }
.upload-icon.violet  { background: var(--secondary-soft); color: var(--secondary) !important; border: 1px solid #ddd6fe; }
.upload-icon.teal    { background: var(--accent-soft);    color: #0d9488 !important; border: 1px solid #99f6e4; }

.upload-title { font-weight: 700; color: var(--text-strong) !important; font-size: 1rem; margin-bottom: .2rem; }
.upload-desc  { color: var(--text-muted) !important; font-size: .83rem; margin-bottom: .5rem; }

/* ==============================================================
   PERIOD CARD — bannière lavande type Cotation
============================================================== */
.period-card {
    background: var(--primary-soft);
    border: 1px solid var(--primary-soft-2);
    border-radius: var(--radius);
    padding: 1rem 1.3rem; margin-top: 1rem;
    box-shadow: var(--shadow-xs);
    position: relative;
}
.period-card > * { position: relative; z-index: 1; }
.period-label {
    color: var(--primary) !important;
    font-size: .75rem; text-transform: uppercase; letter-spacing: .06em; font-weight: 700;
}
.period-value {
    color: var(--text-strong) !important;
    font-size: 1.45rem; font-weight: 700; margin-top: .2rem; letter-spacing: -.015em;
}

/* ==============================================================
   REPORT HEADER — carte blanche avec accent indigo
============================================================== */
.report-header {
    position: relative; overflow: hidden;
    padding: 1.6rem 2rem; border-radius: var(--radius-lg);
    margin-bottom: 1.5rem; text-align: center;
    background: #ffffff;
    border: 1px solid var(--border);
    box-shadow: var(--shadow-sm);
}
.report-header::before {
    content: ""; position: absolute; top: 0; left: 0; right: 0; height: 4px;
    background: linear-gradient(90deg, var(--primary), var(--secondary));
}
.report-header > * { position: relative; z-index: 1; }
.report-title {
    font-size: 1.4rem; font-weight: 700;
    color: var(--text-strong) !important;
    margin-bottom: .3rem; letter-spacing: -.01em;
}
.report-period {
    font-size: .95rem; color: var(--text-muted) !important;
    font-weight: 500;
}

/* ==============================================================
   METRIC CARDS (grandes cartes KPI — DaisyUI palette)
============================================================== */
.metric-card {
    background: #ffffff; border: 1px solid var(--border);
    border-radius: var(--radius-lg); padding: 1.4rem 1.25rem;
    text-align: left; box-shadow: var(--shadow-sm);
    transition: all .25s ease; position: relative; overflow: hidden;
    animation: scale-in .25s ease-in-out;
}
.metric-card:hover { transform: translateY(-3px); box-shadow: var(--shadow-lg); }
.metric-card::before {
    content: ""; position: absolute; top: 0; left: 0; right: 0; height: 4px;
}
.metric-card.blue::before   { background: linear-gradient(90deg, var(--primary), var(--secondary)); }
.metric-card.green::before  { background: linear-gradient(90deg, var(--success), var(--accent)); }
.metric-card.red::before    { background: linear-gradient(90deg, var(--error), var(--warning)); }
.metric-card.orange::before { background: linear-gradient(90deg, var(--warning), #ffd166); }

.metric-icon {
    width: 44px; height: 44px; border-radius: 11px;
    display: flex; align-items: center; justify-content: center;
    font-size: 1.3rem; margin-bottom: .9rem; font-weight: 700;
}
.metric-card.blue   .metric-icon { background: var(--primary-soft);   color: var(--primary); }
.metric-card.green  .metric-icon { background: var(--success-soft);   color: var(--success-focus); }
.metric-card.red    .metric-icon { background: var(--error-soft);     color: #dc2626; }
.metric-card.orange .metric-icon { background: var(--warning-soft);   color: #b45309; }

.metric-label {
    font-size: .75rem; color: var(--text-muted) !important;
    margin-bottom: .3rem; text-transform: uppercase;
    font-weight: 700; letter-spacing: .06em;
}
.metric-value {
    font-size: 2rem; font-weight: 800; color: var(--text-strong) !important;
    line-height: 1; letter-spacing: -.02em;
}

/* ==============================================================
   DATAFRAME, EXPANDER, NATIVE METRIC
============================================================== */
[data-testid="stDataFrame"] {
    border: 1px solid var(--border); border-radius: var(--radius-lg);
    overflow: hidden; box-shadow: var(--shadow-sm); background: #ffffff;
}
.stExpander {
    border: 1px solid var(--border) !important;
    border-radius: var(--radius-lg) !important;
    background: #ffffff !important;
    box-shadow: var(--shadow-sm);
    margin-bottom: .75rem; overflow: hidden;
}
.stExpander summary, .stExpander summary * {
    color: var(--text-strong) !important; font-weight: 700 !important;
}
.stExpander details[open] > summary {
    background: var(--primary-soft);
    border-bottom: 1px solid var(--primary-soft-2);
}
.stExpander details[open] > summary, .stExpander details[open] > summary * { color: var(--primary) !important; }

[data-testid="stMetric"] {
    background: #ffffff; border: 1px solid var(--border);
    border-radius: var(--radius-sm); padding: 1rem 1.1rem; box-shadow: var(--shadow-sm);
}
[data-testid="stMetricLabel"], [data-testid="stMetricLabel"] * {
    color: var(--text-muted) !important; font-size: .78rem !important;
    text-transform: uppercase; letter-spacing: .05em; font-weight: 700 !important;
}
[data-testid="stMetricValue"], [data-testid="stMetricValue"] * {
    color: var(--text-strong) !important; font-weight: 800 !important;
}

/* ==============================================================
   ALERTES — DaisyUI alert semantic colors
============================================================== */
[data-testid="stAlert"] {
    border-radius: var(--radius) !important; border: 1px solid var(--border) !important;
    box-shadow: var(--shadow-xs);
}
[data-testid="stAlert"] *, [data-testid="stAlert"] p { color: var(--text-strong) !important; }
div[data-testid="stAlertContentInfo"]    { background: var(--info-soft) !important;    border-left: 3px solid var(--info) !important; }
div[data-testid="stAlertContentSuccess"] { background: var(--success-soft) !important; border-left: 3px solid var(--success) !important; }
div[data-testid="stAlertContentWarning"] { background: var(--warning-soft) !important; border-left: 3px solid var(--warning) !important; }
div[data-testid="stAlertContentError"]   { background: var(--error-soft) !important;   border-left: 3px solid var(--error) !important; }

/* Progress bar */
[data-testid="stProgress"] > div > div > div {
    background: var(--primary) !important;
    border-radius: 999px !important;
}
[data-testid="stProgress"] > div > div { background: var(--primary-soft) !important; border-radius: 999px !important; }

/* Divider */
.soft-divider {
    height: 1px; background: linear-gradient(90deg, transparent, var(--border), transparent);
    margin: 2rem 0;
}
hr { margin: 2rem 0 !important; border-color: var(--border) !important; }

/* ==============================================================
   EMPTY STATES (placeholders onglets 3 et 4)
============================================================== */
.empty-state {
    background: #ffffff;
    border: 1px solid var(--border);
    border-radius: var(--radius-xl);
    padding: 3rem 2rem; text-align: center;
    box-shadow: var(--shadow-sm);
    position: relative; overflow: hidden;
    animation: scale-in .3s ease-in-out;
}
.empty-state::before {
    content: ""; position: absolute; top: 0; left: 0; right: 0; height: 4px;
    background: var(--primary);
}
.empty-icon {
    width: 64px; height: 64px; border-radius: 16px;
    display: inline-flex; align-items: center; justify-content: center;
    font-size: 2rem; margin-bottom: 1rem;
    background: var(--primary-soft);
    color: var(--primary) !important;
    border: 1px solid var(--primary-soft-2);
}
.empty-title { font-size: 1.2rem; font-weight: 800; color: var(--text-strong) !important; margin-bottom: .35rem; }
.empty-text  { color: var(--text-muted) !important; font-size: .95rem; }

/* Card wrapper générique — DaisyUI card */
.saas-card {
    background: #ffffff; border: 1px solid var(--border);
    border-radius: var(--radius-lg); padding: 1.5rem;
    box-shadow: var(--shadow-sm); margin-bottom: 1rem;
    animation: fade-in .25s ease-in-out;
}

/* ==============================================================
   RAPPORT CONTRÔLE C1 (style tableau rouge/beige)
============================================================== */
.c1-report { margin-top: .5rem; margin-bottom: 0; }
.c1-header {
    background: #c0392b;
    color: #ffffff !important;
    font-family: 'Plus Jakarta Sans', Inter, sans-serif;
    font-weight: 800;
    font-size: 1rem;
    letter-spacing: .02em;
    padding: 12px 18px;
    border-top-left-radius: 8px;
    border-top-right-radius: 8px;
    border: 1px solid #a83224;
    border-bottom: none;
}
.c1-desc {
    background: #fdf4f2;
    color: var(--text-strong) !important;
    padding: 10px 18px;
    font-size: .92rem;
    border-left: 1px solid #e5d6d1;
    border-right: 1px solid #e5d6d1;
    border-bottom: 1px solid #e5d6d1;
}
.c1-table {
    width: 100%;
    border-collapse: collapse;
    background: #ffffff;
    font-family: 'Inter', sans-serif;
    font-size: .92rem;
    border: 1px solid #d97b6a;
    border-top: none;
    margin-bottom: 1rem;
}
.c1-table thead th {
    background: #c0392b;
    color: #ffffff !important;
    padding: 10px 14px;
    text-align: left;
    font-weight: 700;
    font-size: .88rem;
    letter-spacing: .02em;
    border-right: 1px solid rgba(255,255,255,.18);
}
.c1-table thead th:last-child { border-right: none; }
.c1-table tbody td {
    padding: 8px 14px;
    border-bottom: 1px solid #f1e5e1;
    color: var(--text-strong) !important;
    vertical-align: middle;
}
.c1-table tbody tr:nth-child(odd)  { background: #ffffff; }
.c1-table tbody tr:nth-child(even) { background: #fbe9d9; }
.c1-table tbody tr:hover { background: #f7d9b8; }
.c1-num { text-align: center; font-variant-numeric: tabular-nums; color: var(--text-strong) !important; font-weight: 500; }
.c1-mat { font-family: 'JetBrains Mono', 'Courier New', monospace; color: var(--text-strong) !important; font-weight: 600; }
.c1-act { font-family: 'JetBrains Mono', 'Courier New', monospace; color: var(--text-strong) !important; }

/* ==============================================================
   RAPPORT CONTRÔLE C2 (style tableau bleu/indigo)
============================================================== */
.c2-report { margin-top: .5rem; margin-bottom: 0; }
.c2-header {
    background: #1e3a8a;
    color: #ffffff !important;
    font-family: 'Plus Jakarta Sans', Inter, sans-serif;
    font-weight: 800;
    font-size: 1rem;
    letter-spacing: .02em;
    padding: 12px 18px;
    border-top-left-radius: 8px;
    border-top-right-radius: 8px;
    border: 1px solid #152a63;
    border-bottom: none;
}
.c2-desc {
    background: #eff4ff;
    color: var(--text-strong) !important;
    padding: 10px 18px;
    font-size: .92rem;
    border-left: 1px solid #c7d7f5;
    border-right: 1px solid #c7d7f5;
    border-bottom: 1px solid #c7d7f5;
}
.c2-table {
    width: 100%;
    border-collapse: collapse;
    background: #ffffff;
    font-family: 'Inter', sans-serif;
    font-size: .9rem;
    border: 1px solid #6b8fd4;
    border-top: none;
    margin-bottom: 1rem;
}
.c2-table thead th {
    background: #1e3a8a;
    color: #ffffff !important;
    padding: 10px 12px;
    text-align: left;
    font-weight: 700;
    font-size: .86rem;
    letter-spacing: .02em;
    border-right: 1px solid rgba(255,255,255,.18);
    white-space: nowrap;
}
.c2-table thead th:last-child { border-right: none; }
.c2-table tbody td {
    padding: 8px 12px;
    border-bottom: 1px solid #eaf0fb;
    color: var(--text-strong) !important;
    vertical-align: middle;
}
.c2-table tbody tr:nth-child(odd)  { background: #ffffff; }
.c2-table tbody tr:nth-child(even) { background: #eaf2ff; }
.c2-table tbody tr:hover { background: #d9e6ff; }
.c2-num { text-align: center; font-variant-numeric: tabular-nums; color: var(--text-strong) !important; font-weight: 500; }
.c2-mat { font-family: 'JetBrains Mono', 'Courier New', monospace; color: var(--text-strong) !important; font-weight: 600; }
.c2-date { font-variant-numeric: tabular-nums; color: var(--text-strong) !important; white-space: nowrap; }
.c2-act { font-family: 'JetBrains Mono', 'Courier New', monospace; color: var(--text-strong) !important; }
.c2-amt { text-align: right; font-variant-numeric: tabular-nums; font-weight: 600; color: #1e3a8a !important; }

/* ==============================================================
   RAPPORT CONTRÔLE C3 (style tableau orange/ambre)
============================================================== */
.c3-report { margin-top: .5rem; margin-bottom: 0; }
.c3-header {
    background: #c2410c;
    color: #ffffff !important;
    font-family: 'Plus Jakarta Sans', Inter, sans-serif;
    font-weight: 800;
    font-size: 1rem;
    letter-spacing: .02em;
    padding: 12px 18px;
    border-top-left-radius: 8px;
    border-top-right-radius: 8px;
    border: 1px solid #9a2d08;
    border-bottom: none;
}
.c3-desc {
    background: #fff4ea;
    color: var(--text-strong) !important;
    padding: 10px 18px;
    font-size: .92rem;
    border-left: 1px solid #f1cba4;
    border-right: 1px solid #f1cba4;
    border-bottom: 1px solid #f1cba4;
}
.c3-table {
    width: 100%;
    border-collapse: collapse;
    background: #ffffff;
    font-family: 'Inter', sans-serif;
    font-size: .9rem;
    border: 1px solid #e8a574;
    border-top: none;
    margin-bottom: 1rem;
}
.c3-table thead th {
    background: #c2410c;
    color: #ffffff !important;
    padding: 10px 12px;
    text-align: left;
    font-weight: 700;
    font-size: .86rem;
    letter-spacing: .02em;
    border-right: 1px solid rgba(255,255,255,.18);
    white-space: nowrap;
}
.c3-table thead th:last-child { border-right: none; }
.c3-table tbody td {
    padding: 8px 12px;
    border-bottom: 1px solid #f6e3d1;
    color: var(--text-strong) !important;
    vertical-align: middle;
}
/* Alternance par GROUPE de doublons (pas par ligne) */
.c3-table tbody tr.c3-row-main { background: #ffffff; }
.c3-table tbody tr.c3-row-alt  { background: #fde8d4; }
.c3-table tbody tr:hover       { background: #fbd3a9; }
.c3-num  { text-align: center; font-variant-numeric: tabular-nums; color: var(--text-strong) !important; font-weight: 500; }
.c3-grp  { text-align: center; font-weight: 700; color: #c2410c !important; font-family: 'JetBrains Mono', 'Courier New', monospace; letter-spacing: .02em; }
.c3-mat  { font-family: 'JetBrains Mono', 'Courier New', monospace; color: var(--text-strong) !important; font-weight: 600; }
.c3-date { font-variant-numeric: tabular-nums; color: var(--text-strong) !important; white-space: nowrap; }
.c3-act  { font-family: 'JetBrains Mono', 'Courier New', monospace; color: var(--text-strong) !important; }
.c3-amt  { text-align: right; font-variant-numeric: tabular-nums; font-weight: 600; color: #c2410c !important; }

/* ==============================================================
   RAPPORT CONTRÔLE C4 (style tableau violet)
============================================================== */
.c4-report { margin-top: .5rem; margin-bottom: 0; }
.c4-header {
    background: #6d28d9;
    color: #ffffff !important;
    font-family: 'Plus Jakarta Sans', Inter, sans-serif;
    font-weight: 800;
    font-size: 1rem;
    letter-spacing: .02em;
    padding: 12px 18px;
    border-top-left-radius: 8px;
    border-top-right-radius: 8px;
    border: 1px solid #4c1d95;
    border-bottom: none;
}
.c4-desc {
    background: #f5f0ff;
    color: var(--text-strong) !important;
    padding: 10px 18px;
    font-size: .92rem;
    border-left: 1px solid #d4c1f7;
    border-right: 1px solid #d4c1f7;
    border-bottom: 1px solid #d4c1f7;
}
.c4-table {
    width: 100%;
    border-collapse: collapse;
    background: #ffffff;
    font-family: 'Inter', sans-serif;
    font-size: .9rem;
    border: 1px solid #a78bfa;
    border-top: none;
    margin-bottom: 1rem;
}
.c4-table thead th {
    background: #6d28d9;
    color: #ffffff !important;
    padding: 10px 12px;
    text-align: left;
    font-weight: 700;
    font-size: .86rem;
    letter-spacing: .02em;
    border-right: 1px solid rgba(255,255,255,.18);
    white-space: nowrap;
}
.c4-table thead th:last-child { border-right: none; }
.c4-table tbody td {
    padding: 8px 12px;
    border-bottom: 1px solid #ede4fb;
    color: var(--text-strong) !important;
    vertical-align: middle;
}
.c4-table tbody tr:nth-child(odd)  { background: #ffffff; }
.c4-table tbody tr:nth-child(even) { background: #f0e8ff; }
.c4-table tbody tr:hover           { background: #e2d0fb; }
.c4-num  { text-align: center; font-variant-numeric: tabular-nums; color: var(--text-strong) !important; font-weight: 500; }
.c4-mat  { font-family: 'JetBrains Mono', 'Courier New', monospace; color: var(--text-strong) !important; font-weight: 600; }
.c4-date { font-variant-numeric: tabular-nums; color: var(--text-strong) !important; white-space: nowrap; }
.c4-act  { font-family: 'JetBrains Mono', 'Courier New', monospace; color: var(--text-strong) !important; }
.c4-amt  { text-align: right; font-variant-numeric: tabular-nums; font-weight: 600; color: #6d28d9 !important; }
/* Badge "Écart (j)" selon sévérité */
.c4-delta       { display: inline-block; min-width: 58px; text-align: center; padding: 3px 10px; border-radius: 999px; font-weight: 700; font-size: .82rem; }
.c4-delta-high  { background: #fecaca; color: #7f1d1d !important; border: 1px solid #fca5a5; }  /* ≤ 2 j */
.c4-delta-mid   { background: #fed7aa; color: #7c2d12 !important; border: 1px solid #fdba74; }  /* 3-7 j */
.c4-delta-low   { background: #ddd6fe; color: #4c1d95 !important; border: 1px solid #c4b5fd; }  /* 8-14 j */

/* ==============================================================
   RAPPORT CONTRÔLE C5 (style tableau rose — thème maternité)
============================================================== */
.c5-report { margin-top: .5rem; margin-bottom: 0; }
.c5-header {
    background: #be185d;
    color: #ffffff !important;
    font-family: 'Plus Jakarta Sans', Inter, sans-serif;
    font-weight: 800;
    font-size: 1rem;
    letter-spacing: .02em;
    padding: 12px 18px;
    border-top-left-radius: 8px;
    border-top-right-radius: 8px;
    border: 1px solid #831843;
    border-bottom: none;
}
.c5-desc {
    background: #fdf2f8;
    color: var(--text-strong) !important;
    padding: 10px 18px;
    font-size: .92rem;
    border-left: 1px solid #f3c7dc;
    border-right: 1px solid #f3c7dc;
    border-bottom: 1px solid #f3c7dc;
}
.c5-table {
    width: 100%;
    border-collapse: collapse;
    background: #ffffff;
    font-family: 'Inter', sans-serif;
    font-size: .9rem;
    border: 1px solid #f0a3c1;
    border-top: none;
    margin-bottom: 1rem;
}
.c5-table thead th {
    background: #be185d;
    color: #ffffff !important;
    padding: 10px 12px;
    text-align: left;
    font-weight: 700;
    font-size: .86rem;
    letter-spacing: .02em;
    border-right: 1px solid rgba(255,255,255,.18);
    white-space: nowrap;
}
.c5-table thead th:last-child { border-right: none; }
.c5-table tbody td {
    padding: 8px 12px;
    border-bottom: 1px solid #fce7f1;
    color: var(--text-strong) !important;
    vertical-align: middle;
}
.c5-table tbody tr:nth-child(odd)  { background: #ffffff; }
.c5-table tbody tr:nth-child(even) { background: #fde7f0; }
.c5-table tbody tr:hover           { background: #fbd0e2; }
.c5-num  { text-align: center; font-variant-numeric: tabular-nums; color: var(--text-strong) !important; font-weight: 500; }
.c5-mat  { font-family: 'JetBrains Mono', 'Courier New', monospace; color: var(--text-strong) !important; font-weight: 600; }
.c5-date { font-variant-numeric: tabular-nums; color: var(--text-strong) !important; white-space: nowrap; }
.c5-act  { font-family: 'JetBrains Mono', 'Courier New', monospace; color: var(--text-strong) !important; }
.c5-amt  { text-align: right; font-variant-numeric: tabular-nums; font-weight: 600; color: #be185d !important; }
.c5-delta       { display: inline-block; min-width: 58px; text-align: center; padding: 3px 10px; border-radius: 999px; font-weight: 700; font-size: .82rem; }
.c5-delta-high  { background: #fecaca; color: #7f1d1d !important; border: 1px solid #fca5a5; }  /* < 90 j */
.c5-delta-mid   { background: #fed7aa; color: #7c2d12 !important; border: 1px solid #fdba74; }  /* 90-179 j */
.c5-delta-low   { background: #fbcfe8; color: #831843 !important; border: 1px solid #f9a8d4; }  /* 180-269 j */

/* ==============================================================
   RAPPORT CONTRÔLE C6 (style tableau vert émeraude — thème financier)
============================================================== */
.c6-report { margin-top: .5rem; margin-bottom: 0; }
.c6-header {
    background: #047857;
    color: #ffffff !important;
    font-family: 'Plus Jakarta Sans', Inter, sans-serif;
    font-weight: 800;
    font-size: 1rem;
    letter-spacing: .02em;
    padding: 12px 18px;
    border-top-left-radius: 8px;
    border-top-right-radius: 8px;
    border: 1px solid #064e3b;
    border-bottom: none;
}
.c6-desc {
    background: #ecfdf5;
    color: var(--text-strong) !important;
    padding: 10px 18px;
    font-size: .92rem;
    border-left: 1px solid #a7e5ca;
    border-right: 1px solid #a7e5ca;
    border-bottom: 1px solid #a7e5ca;
}
.c6-desc code { background: #d1fae5; padding: 1px 6px; border-radius: 4px; color: #064e3b; font-size: .85em; }
.c6-table {
    width: 100%;
    border-collapse: collapse;
    background: #ffffff;
    font-family: 'Inter', sans-serif;
    font-size: .88rem;
    border: 1px solid #6ee7b7;
    border-top: none;
    margin-bottom: 1rem;
}
.c6-table thead th {
    background: #047857;
    color: #ffffff !important;
    padding: 10px 10px;
    text-align: left;
    font-weight: 700;
    font-size: .84rem;
    letter-spacing: .02em;
    border-right: 1px solid rgba(255,255,255,.18);
    white-space: nowrap;
}
.c6-table thead th:last-child { border-right: none; }
.c6-table tbody td {
    padding: 7px 10px;
    border-bottom: 1px solid #e1f6ea;
    color: var(--text-strong) !important;
    vertical-align: middle;
}
.c6-table tbody tr:nth-child(odd)  { background: #ffffff; }
.c6-table tbody tr:nth-child(even) { background: #e7f7ee; }
.c6-table tbody tr:hover           { background: #c8f0d8; }
.c6-num  { text-align: center; font-variant-numeric: tabular-nums; color: var(--text-strong) !important; font-weight: 500; }
.c6-mat  { font-family: 'JetBrains Mono', 'Courier New', monospace; color: var(--text-strong) !important; font-weight: 600; }
.c6-act  { font-family: 'JetBrains Mono', 'Courier New', monospace; color: var(--text-strong) !important; }
.c6-taux { text-align: center; font-variant-numeric: tabular-nums; font-weight: 600; color: #047857 !important; }
.c6-amt  { text-align: right; font-variant-numeric: tabular-nums; font-weight: 500; color: var(--text-strong) !important; }
.c6-ecart         { display: inline-block; min-width: 74px; text-align: center; padding: 3px 10px; border-radius: 999px; font-weight: 700; font-size: .82rem; font-variant-numeric: tabular-nums; }
.c6-ecart-pos     { background: #fecaca; color: #7f1d1d !important; border: 1px solid #fca5a5; }  /* surremboursement > 20% */
.c6-ecart-pos-soft{ background: #fde68a; color: #78350f !important; border: 1px solid #fcd34d; }  /* surremboursement modéré */
.c6-ecart-neg     { background: #bfdbfe; color: #1e3a8a !important; border: 1px solid #93c5fd; }  /* sous-remboursement > 20% */
.c6-ecart-neg-soft{ background: #d1fae5; color: #064e3b !important; border: 1px solid #a7f3d0; }  /* sous-remboursement modéré */
</style>
""", unsafe_allow_html=True)

# ============================== HERO ==============================
st.markdown("""
<div class="hero">
  <div class="hero-inner">
    <div class="hero-eyebrow">✨ Audit intelligent · Powered by AI</div>
    <h1 class="hero-title">Outil de Checking &amp; d'Audit Sinistres</h1>
    <p class="hero-sub">Analysez, détectez et contrôlez les anomalies de remboursement médical en quelques clics grâce à une intelligence artificielle dédiée aux 7 contrôles réglementaires.</p>
    <div class="hero-pills">
      <div class="hero-pill">🛡️ 7 contrôles C1–C7</div>
      <div class="hero-pill">⚡ Traitement par lots parallèles</div>
      <div class="hero-pill">📊 Rapport Excel détaillé</div>
    </div>
  </div>
</div>
""", unsafe_allow_html=True)

tab1, tab2, tab3, tab4 = st.tabs(["📁  Fichiers", "⚙️  Configuration", "📊  Analyse descriptive", "🔍  Résultats Audit"])

# ===================== TAB 1 =====================
with tab1:
    st.markdown('<p class="section-title"><span class="section-title-dot"></span> Modèles disponibles</p>', unsafe_allow_html=True)
    st.markdown('<p class="section-sub">Téléchargez les modèles pour structurer vos fichiers au bon format.</p>', unsafe_allow_html=True)

    col_tpl1, col_tpl2, col_tpl3 = st.columns(3, gap="medium")
    try:
        with col_tpl1:
            st.markdown("""
            <div class='upload-card' style='text-align:center;'>
                <div class='upload-icon indigo' style='margin:0 auto .75rem auto;'>📋</div>
                <div class='upload-title'>Production</div>
                <div class='upload-desc'>Modèle des assurés</div>
            </div>""", unsafe_allow_html=True)
            with open("data/template_production.xlsx", "rb") as f:
                st.download_button("⬇️ Télécharger", data=f.read(), file_name="template_production.xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                   use_container_width=True, key="tpl1")
        with col_tpl2:
            st.markdown("""
            <div class='upload-card' style='text-align:center;'>
                <div class='upload-icon pink' style='margin:0 auto .75rem auto;'>📊</div>
                <div class='upload-title'>Sinistres</div>
                <div class='upload-desc'>Modèle des prestations</div>
            </div>""", unsafe_allow_html=True)
            with open("data/template_sinistres.xlsx", "rb") as f:
                st.download_button("⬇️ Télécharger", data=f.read(), file_name="template_sinistres.xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                   use_container_width=True, key="tpl2")
        with col_tpl3:
            st.markdown("""
            <div class='upload-card' style='text-align:center;'>
                <div class='upload-icon emerald' style='margin:0 auto .75rem auto;'>📑</div>
                <div class='upload-title'>Barèmes</div>
                <div class='upload-desc'>Modèle des garanties</div>
            </div>""", unsafe_allow_html=True)
            with open("data/bareme_template.xlsx", "rb") as f:
                st.download_button("⬇️ Télécharger", data=f.read(), file_name="bareme_template.xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                   use_container_width=True, key="tpl3")
    except Exception:
        pass

    st.markdown('<div class="soft-divider"></div>', unsafe_allow_html=True)
    st.markdown('<p class="section-title"><span class="section-title-dot"></span> Charger vos fichiers</p>', unsafe_allow_html=True)
    st.markdown('<p class="section-sub">Glissez-déposez ou sélectionnez vos fichiers Excel/CSV.</p>', unsafe_allow_html=True)

    col_f1, col_f2, col_f3 = st.columns(3, gap="large")
    with col_f1:
        st.markdown("""
        <div class='upload-card'>
            <div class='upload-icon indigo'>👥</div>
            <div class='upload-title'>Production</div>
            <div class='upload-desc'>Fichier des assurés enrôlés</div>
        </div>""", unsafe_allow_html=True)
        prod_file = st.file_uploader("Production", type=["xlsx", "xls", "csv"], label_visibility="collapsed", key="prod")
    with col_f2:
        st.markdown("""
        <div class='upload-card'>
            <div class='upload-icon pink'>💊</div>
            <div class='upload-title'>Sinistres</div>
            <div class='upload-desc'>Fichier des prestations remboursées</div>
        </div>""", unsafe_allow_html=True)
        sinistres_file = st.file_uploader("Sinistres", type=["xlsx", "xls", "csv"], label_visibility="collapsed", key="sin")
    with col_f3:
        st.markdown("""
        <div class='upload-card'>
            <div class='upload-icon emerald'>📐</div>
            <div class='upload-title'>Barème</div>
            <div class='upload-desc'>Garanties (optionnel)</div>
        </div>""", unsafe_allow_html=True)
        bareme_file = st.file_uploader("Barème", type=["pdf", "png", "jpg", "jpeg", "xlsx", "xls", "csv"], label_visibility="collapsed", key="bareme")

# ===================== TAB 2 =====================
with tab2:
    col_ia1, col_ia2 = st.columns([1, 1], gap="large")
    with col_ia1:
        st.markdown('<p class="section-title"><span class="section-title-dot"></span> Configuration du modèle IA</p>', unsafe_allow_html=True)
        MODEL_OPTIONS = {
            "MiniMax-M2.5": "minimax/MiniMax-M2.5",
            "MiniMax-M2.7": "minimax/MiniMax-M2.7",
            "GPT-4o Mini": "gpt-4o-mini",
            "GPT-4o": "gpt-4o",
            "Claude Sonnet 4": "anthropic/claude-sonnet-4-6",
            "Claude Haiku 4.5": "anthropic/claude-haiku-4-5-20251001",
            "Gemini 1.5 Pro": "gemini/gemini-1.5-pro",
            "Gemini 1.5 Flash": "gemini/gemini-1.5-flash",
        }
        ai_model_label = st.selectbox("🧠 Modèle IA", list(MODEL_OPTIONS.keys()))
        ai_model = MODEL_OPTIONS[ai_model_label]
        api_key = st.text_input("🔑 Clé API", type="password", placeholder="sk-...")
        api_base = st.text_input("🌐 API Base URL", value="https://api.minimax.io/v1",
                                 help="Laisser vide pour utiliser l'URL par défaut du provider")
    with col_ia2:
        st.markdown('<p class="section-title"><span class="section-title-dot"></span> Période à auditer</p>', unsafe_allow_html=True)
        col_per1, col_per2 = st.columns([1, 1])
        with col_per1:
            period_month = st.selectbox("Mois", ["01", "02", "03", "04", "05", "06", "07", "08", "09", "10", "11", "12"], index=7)
        with col_per2:
            period_year = st.text_input("Année", value="2025")
        period_str = f"{period_month}/{period_year}"
        st.markdown(f"""
        <div class="period-card">
            <div class="period-label">Période sélectionnée</div>
            <div class="period-value">{period_str}</div>
        </div>
        """, unsafe_allow_html=True)

    st.markdown('<div class="soft-divider"></div>', unsafe_allow_html=True)
    st.markdown('<p class="section-title"><span class="section-title-dot"></span> Prompt Système <span style="color:#64748b; font-weight:500; font-size:.9rem; margin-left:.3rem;">— Définition des contrôles C1-C7</span></p>', unsafe_allow_html=True)
    default_sys = ai_analyzer.get_default_system_prompt()
    user_system_prompt = st.text_area("Prompt Système", default_sys, height=280, label_visibility="collapsed")
    st.markdown('<p class="section-title" style="margin-top:1rem;"><span class="section-title-dot"></span> Instructions supplémentaires</p>', unsafe_allow_html=True)
    custom_prompt = st.text_area("Instructions supplémentaires",
                                 placeholder="Ex: Rejeter systématiquement les soins optiques > 50000",
                                 height=80, label_visibility="collapsed")

    st.markdown('<div class="soft-divider"></div>', unsafe_allow_html=True)
    col_btn1, col_btn2 = st.columns(2, gap="large")
    with col_btn1:
        btn_describe = st.button("📊  Analyse descriptive", use_container_width=True)
    with col_btn2:
        st.markdown("<p style='color:var(--text-muted); font-size:0.9rem; margin-top:0.5rem; text-align:center;'>Allez dans l'onglet <strong>Résultats Audit</strong> pour lancer les contrôles séparément.</p>", unsafe_allow_html=True)
        btn_audit = False

# ===================== TAB 3 =====================
with tab3:
    if not prod_file or not sinistres_file:
        st.markdown("""
        <div class="empty-state">
          <div class="empty-icon">📊</div>
          <div class="empty-title">Analyse descriptive en attente</div>
          <div class="empty-text">Chargez les fichiers <strong>Production</strong> et <strong>Sinistres</strong> dans l'onglet 📁 Fichiers. Les statistiques s'afficheront automatiquement.</div>
        </div>
        """, unsafe_allow_html=True)
    else:
        try:
            with st.spinner("📊 Calcul des statistiques descriptives..."):
                prod_df_s, sin_df_s = _load_data()

            # =========================================================
            #  PRODUCTION
            # =========================================================
            st.markdown('<p class="section-title"><span class="section-title-dot"></span> Portefeuille d\'assurés (Production)</p>', unsafe_allow_html=True)

            nb_lignes_prod = len(prod_df_s)
            id_col = next((c for c in prod_df_s.columns if 'adhérent' in c.lower() or 'adherent' in c.lower() or 'bénéficiaire' in c.lower()), None)
            nb_assures = prod_df_s[id_col].nunique() if id_col else nb_lignes_prod
            nb_souscripteurs = prod_df_s['Souscripteur'].nunique() if 'Souscripteur' in prod_df_s.columns else 0
            nb_polices = prod_df_s['No Police'].nunique() if 'No Police' in prod_df_s.columns else 0
            nb_colleges = prod_df_s['college'].nunique() if 'college' in prod_df_s.columns else 0

            today = pd.Timestamp.now().normalize()
            nb_actifs = 0
            nb_echus = 0
            if 'Echéance' in prod_df_s.columns:
                ech_dates = pd.to_datetime(prod_df_s['Echéance'], errors='coerce')
                nb_actifs = int((ech_dates >= today).sum())
                nb_echus = int((ech_dates < today).sum())

            c1, c2, c3, c4 = st.columns(4)
            with c1: st.metric("👥 Assurés uniques", f"{nb_assures:,}".replace(',', ' '))
            with c2: st.metric("🏢 Souscripteurs", f"{nb_souscripteurs:,}".replace(',', ' '))
            with c3: st.metric("📄 Polices", f"{nb_polices:,}".replace(',', ' '))
            with c4: st.metric("🎓 Collèges", f"{nb_colleges:,}".replace(',', ' '))

            c5, c6, c7, c8 = st.columns(4)
            with c5: st.metric("✅ Contrats actifs", f"{nb_actifs:,}".replace(',', ' '))
            with c6: st.metric("⏳ Contrats échus", f"{nb_echus:,}".replace(',', ' '))

            # Prime nette totale
            prime_col = next((c for c in prod_df_s.columns if 'prime nette totale' in c.lower().strip()), None)
            if not prime_col:
                prime_col = next((c for c in prod_df_s.columns if 'prime ttc' in c.lower().strip()), None)
            if prime_col:
                prime_total = pd.to_numeric(prod_df_s[prime_col], errors='coerce').sum()
                with c7: st.metric("💰 Prime totale", f"{prime_total:,.0f} FCFA".replace(',', ' '))
            # Âge moyen
            if 'Naissance' in prod_df_s.columns:
                nn = pd.to_datetime(prod_df_s['Naissance'], errors='coerce')
                ages = ((today - nn).dt.days / 365.25).dropna()
                if len(ages) > 0:
                    with c8: st.metric("🎂 Âge moyen", f"{ages.mean():.1f} ans")

            # Répartitions prod
            st.markdown('<div style="height:.6rem;"></div>', unsafe_allow_html=True)
            col_p1, col_p2, col_p3 = st.columns(3, gap="medium")
            with col_p1:
                if 'Sexe' in prod_df_s.columns:
                    st.markdown("**Répartition par sexe**")
                    s_counts = prod_df_s['Sexe'].astype(str).str.strip().str.upper().replace({'M': 'Homme', 'F': 'Femme', 'MASCULIN': 'Homme', 'FÉMININ': 'Femme', 'FEMININ': 'Femme'}).value_counts()
                    st.bar_chart(s_counts, height=230, color="#6366f1")
            with col_p2:
                if 'Lien Parenté' in prod_df_s.columns:
                    st.markdown("**Lien de parenté**")
                    l_counts = prod_df_s['Lien Parenté'].astype(str).str.strip().value_counts().head(8)
                    st.bar_chart(l_counts, height=230, color="#10b981")
            with col_p3:
                if 'college' in prod_df_s.columns:
                    st.markdown("**Répartition par collège**")
                    c_counts = prod_df_s['college'].astype(str).str.strip().value_counts().head(8)
                    st.bar_chart(c_counts, height=230, color="#8b5cf6")

            # =========================================================
            #  SINISTRES
            # =========================================================
            st.markdown('<div class="soft-divider"></div>', unsafe_allow_html=True)
            st.markdown('<p class="section-title"><span class="section-title-dot"></span> Prestations et remboursements (Sinistres)</p>', unsafe_allow_html=True)

            nb_prestations = len(sin_df_s)
            nb_patients = sin_df_s['MatriculeA'].nunique() if 'MatriculeA' in sin_df_s.columns else 0
            total_reclame = pd.to_numeric(sin_df_s['Reclamé'], errors='coerce').sum() if 'Reclamé' in sin_df_s.columns else 0
            total_rembourse = pd.to_numeric(sin_df_s['Remboursé'], errors='coerce').sum() if 'Remboursé' in sin_df_s.columns else 0
            total_tm = pd.to_numeric(sin_df_s['tm'], errors='coerce').sum() if 'tm' in sin_df_s.columns else 0
            total_exclus = pd.to_numeric(sin_df_s['MontantExclus'], errors='coerce').sum() if 'MontantExclus' in sin_df_s.columns else 0
            taux_rembourse = (total_rembourse / total_reclame * 100) if total_reclame > 0 else 0

            c1, c2, c3, c4 = st.columns(4)
            with c1: st.metric("📋 Prestations", f"{nb_prestations:,}".replace(',', ' '))
            with c2: st.metric("👤 Patients distincts", f"{nb_patients:,}".replace(',', ' '))
            with c3: st.metric("💶 Réclamé total", f"{total_reclame:,.0f}".replace(',', ' '))
            with c4: st.metric("💵 Remboursé total", f"{total_rembourse:,.0f}".replace(',', ' '))

            c5, c6, c7, c8 = st.columns(4)
            with c5: st.metric("📊 Taux remboursement", f"{taux_rembourse:.1f} %")
            with c6: st.metric("🎫 Ticket modérateur", f"{total_tm:,.0f}".replace(',', ' '))
            with c7: st.metric("🚫 Montants exclus", f"{total_exclus:,.0f}".replace(',', ' '))
            avg_rembourse = (total_rembourse / nb_prestations) if nb_prestations > 0 else 0
            with c8: st.metric("💳 Moyenne / presta.", f"{avg_rembourse:,.0f}".replace(',', ' '))

            # Période
            if 'DatedeSoins' in sin_df_s.columns:
                dts = pd.to_datetime(sin_df_s['DatedeSoins'], errors='coerce').dropna()
                if len(dts) > 0:
                    d_min = dts.min().strftime('%d/%m/%Y')
                    d_max = dts.max().strftime('%d/%m/%Y')
                    st.caption(f"🗓 Période des soins : du **{d_min}** au **{d_max}** ({(dts.max() - dts.min()).days} jours)")

            # Évolution mensuelle
            st.markdown('<div style="height:.6rem;"></div>', unsafe_allow_html=True)
            if 'DatedeSoins' in sin_df_s.columns and 'Remboursé' in sin_df_s.columns:
                tmp = sin_df_s[['DatedeSoins', 'Remboursé']].copy()
                tmp['DatedeSoins'] = pd.to_datetime(tmp['DatedeSoins'], errors='coerce')
                tmp['Remboursé'] = pd.to_numeric(tmp['Remboursé'], errors='coerce').fillna(0)
                tmp = tmp.dropna(subset=['DatedeSoins'])
                if len(tmp) > 0:
                    monthly = tmp.set_index('DatedeSoins').resample('MS').agg(
                        Prestations=('Remboursé', 'count'),
                        Remboursé=('Remboursé', 'sum')
                    )
                    col_m1, col_m2 = st.columns(2, gap="medium")
                    with col_m1:
                        st.markdown("**📈 Volume mensuel de prestations**")
                        st.bar_chart(monthly['Prestations'], height=260, color="#1e3a8a")
                    with col_m2:
                        st.markdown("**💰 Montant remboursé mensuel**")
                        st.bar_chart(monthly['Remboursé'], height=260, color="#10b981")

            # =========================================================
            #  TOPS
            # =========================================================
            st.markdown('<div class="soft-divider"></div>', unsafe_allow_html=True)
            st.markdown('<p class="section-title"><span class="section-title-dot"></span> Top & Répartitions</p>', unsafe_allow_html=True)

            col_t1, col_t2 = st.columns(2, gap="large")

            with col_t1:
                if 'codeActe' in sin_df_s.columns and 'Remboursé' in sin_df_s.columns:
                    st.markdown("**🔬 Top 10 actes par montant remboursé**")
                    top_actes = (
                        sin_df_s.groupby('codeActe')
                        .agg(Nb=('Remboursé', 'count'), Montant=('Remboursé', 'sum'))
                        .sort_values('Montant', ascending=False).head(10)
                        .reset_index()
                    )
                    top_actes['Montant'] = top_actes['Montant'].apply(lambda x: f"{x:,.0f}".replace(',', ' '))
                    st.dataframe(top_actes, use_container_width=True, hide_index=True)

            with col_t2:
                if 'Actes' in sin_df_s.columns and 'Remboursé' in sin_df_s.columns:
                    st.markdown("**📋 Top 10 libellés d'actes par fréquence**")
                    top_lib = (
                        sin_df_s.groupby('Actes')
                        .agg(Nb=('Remboursé', 'count'), Montant=('Remboursé', 'sum'))
                        .sort_values('Nb', ascending=False).head(10)
                        .reset_index()
                    )
                    top_lib['Montant'] = top_lib['Montant'].apply(lambda x: f"{x:,.0f}".replace(',', ' '))
                    st.dataframe(top_lib, use_container_width=True, hide_index=True)

            col_t3, col_t4 = st.columns(2, gap="large")

            with col_t3:
                if 'Medecin' in sin_df_s.columns and 'Remboursé' in sin_df_s.columns:
                    st.markdown("**👨‍⚕️ Top 10 médecins / prescripteurs**")
                    top_med = (
                        sin_df_s.groupby('Medecin')
                        .agg(Nb=('Remboursé', 'count'), Montant=('Remboursé', 'sum'))
                        .sort_values('Montant', ascending=False).head(10)
                        .reset_index()
                    )
                    top_med['Montant'] = top_med['Montant'].apply(lambda x: f"{x:,.0f}".replace(',', ' '))
                    st.dataframe(top_med, use_container_width=True, hide_index=True)

            with col_t4:
                if 'centreExecutant' in sin_df_s.columns and 'Remboursé' in sin_df_s.columns:
                    st.markdown("**🏥 Top 10 centres exécutants**")
                    top_centre = (
                        sin_df_s.groupby('centreExecutant')
                        .agg(Nb=('Remboursé', 'count'), Montant=('Remboursé', 'sum'))
                        .sort_values('Montant', ascending=False).head(10)
                        .reset_index()
                    )
                    top_centre['Montant'] = top_centre['Montant'].apply(lambda x: f"{x:,.0f}".replace(',', ' '))
                    st.dataframe(top_centre, use_container_width=True, hide_index=True)

            col_t5, col_t6 = st.columns(2, gap="large")

            with col_t5:
                if 'MatriculeA' in sin_df_s.columns and 'Remboursé' in sin_df_s.columns:
                    st.markdown("**🔥 Top 10 assurés les plus coûteux**")
                    cols_keep = ['MatriculeA']
                    if 'Patient' in sin_df_s.columns: cols_keep.append('Patient')
                    top_pat = (
                        sin_df_s.groupby(cols_keep)
                        .agg(Nb_Presta=('Remboursé', 'count'), Montant=('Remboursé', 'sum'))
                        .sort_values('Montant', ascending=False).head(10)
                        .reset_index()
                    )
                    top_pat['Montant'] = top_pat['Montant'].apply(lambda x: f"{x:,.0f}".replace(',', ' '))
                    st.dataframe(top_pat, use_container_width=True, hide_index=True)

            with col_t6:
                if 'TypeAffection' in sin_df_s.columns and 'Remboursé' in sin_df_s.columns:
                    st.markdown("**🩺 Répartition par type d'affection**")
                    aff = (
                        sin_df_s.groupby('TypeAffection')
                        .agg(Nb=('Remboursé', 'count'), Montant=('Remboursé', 'sum'))
                        .sort_values('Montant', ascending=False).head(10)
                        .reset_index()
                    )
                    aff['Montant'] = aff['Montant'].apply(lambda x: f"{x:,.0f}".replace(',', ' '))
                    st.dataframe(aff, use_container_width=True, hide_index=True)

            # =========================================================
            #  CROISEMENT PROD × SIN
            # =========================================================
            st.markdown('<div class="soft-divider"></div>', unsafe_allow_html=True)
            st.markdown('<p class="section-title"><span class="section-title-dot"></span> Croisement Portefeuille × Sinistres</p>', unsafe_allow_html=True)

            # Assurés ayant consommé vs total
            consommateurs = sin_df_s['MatriculeA'].astype(str).str.strip().str.replace(r'\.0$', '', regex=True).nunique() if 'MatriculeA' in sin_df_s.columns else 0
            taux_conso = (consommateurs / nb_assures * 100) if nb_assures > 0 else 0
            # Sinistralité en montant / prime
            sinistralite = (total_rembourse / prime_total * 100) if prime_col and prime_total > 0 else None

            c1, c2, c3, c4 = st.columns(4)
            with c1: st.metric("🧑‍⚕️ Assurés ayant consommé", f"{consommateurs:,}".replace(',', ' '))
            with c2: st.metric("🎯 Taux de consommation", f"{taux_conso:.1f} %")
            if sinistralite is not None:
                with c3: st.metric("⚖️ S/P (Sinistralité)", f"{sinistralite:.1f} %",
                                   help="Rapport Remboursements / Prime — indicateur clé de rentabilité")
            avg_cost_per_consumer = (total_rembourse / consommateurs) if consommateurs > 0 else 0
            with c4: st.metric("💸 Coût moyen / consommateur", f"{avg_cost_per_consumer:,.0f} FCFA".replace(',', ' '))

        except Exception as e:
            st.error(f"❌ Erreur lors du calcul des statistiques : {str(e)}")

# ===================== TAB 4 =====================
with tab4:
    st.markdown('<p class="section-title"><span class="section-title-dot"></span> Exécution des contrôles étape par étape</p>', unsafe_allow_html=True)
    st.markdown('<p class="section-sub">Lancez chaque contrôle indépendamment, ou exécutez-les tous en une seule fois.</p>', unsafe_allow_html=True)

    # ============================================
    # MASTER BUTTON — Run ALL controls at once
    # ============================================
    st.markdown("""
    <div class='saas-card' style='margin-bottom: 1rem; border-left: 4px solid #8b5cf6;'>
        <div style='display:flex; justify-content:space-between; align-items:center;'>
            <div>
                <h4 style='margin-top:0; margin-bottom:0.2rem;'>🚀 Exécution globale — TOUS les contrôles</h4>
                <p style='margin-bottom:0; color:var(--text-muted); font-size:0.95rem;'>Lance C1 → C6 en une fois. Les résultats s'affichent dans des menus déroulants compacts.</p>
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    col_all_a, col_all_b = st.columns([3, 1])
    with col_all_b:
        c6_tol_master = st.number_input("Tolérance C6 (±%)", min_value=0.0, max_value=50.0, value=5.0, step=0.5,
                                        key="c6_tol_master",
                                        help="Tolérance pour le contrôle C6 (Ticket modérateur / Barème).")
    with col_all_a:
        run_all = st.button("▶ Lancer TOUS les contrôles (C1 → C6)", key="run_all_controls", type="primary",
                            use_container_width=True)

    # -------- Bouton Descriptif détaillé (toujours accessible) --------
    btn_label = "📖  Masquer le descriptif détaillé des contrôles" if st.session_state.show_descriptif else "📖  Descriptif détaillé des contrôles"
    if st.button(btn_label, use_container_width=True, key="btn_descriptif"):
        st.session_state.show_descriptif = not st.session_state.show_descriptif
        st.rerun()

    if st.session_state.show_descriptif:
        render_descriptif_panel()
        st.markdown('<div class="soft-divider"></div>', unsafe_allow_html=True)

    if run_all:
        if _check_prerequisites(need_api=False):
            with st.spinner("📂 Chargement des fichiers..."):
                prod_df, sin_df = _load_data()
            
            with st.spinner("⚙️ Préparation du barème et annotation des sinistres..."):
                bar_df = None
                annotated_sin_df = sin_df.copy()
                if bareme_file and bareme_file.name.lower().endswith(('.xlsx', '.xls', '.csv')):
                    bareme_file.seek(0)
                    bar_df_raw = data_loader.load_excel_or_csv(bareme_file)
                    bareme_file.seek(0)
                    bar_df = bareme.load_structured_bareme(bar_df_raw)
                    if not bar_df.empty:
                        annotated_sin_df = bareme.annotate_sinistres(sin_df, bar_df)
                        
            sin_total = len(sin_df)

            prog = st.progress(0.0, text="Exécution du contrôle C0 — Correspondance barème...")
            try:
                res_c0 = _compute_c0(bar_df, annotated_sin_df)
                if res_c0 is not None:
                    st.session_state.c0_result = res_c0
                    st.session_state.c0_done = True
                    st.session_state.c0_use_expander = True
                    
                prog.progress(1/14, text="Exécution du contrôle C1 — Existence...")
                res_c1 = _compute_c1(prod_df, sin_df)
                if res_c1 is None:
                    st.error("❌ C1 : Colonne 'No Adhérent' (ou similaire) introuvable dans la Production.")
                else:
                    st.session_state.c1_result = res_c1
                    st.session_state.c1_sin_total = sin_total
                    st.session_state.c1_done = True
                    st.session_state.c1_use_expander = True
                
                prog.progress(2/14, text="Exécution du contrôle C2 — Validité des dates...")
                res_c2 = _compute_c2(prod_df, sin_df)
                if res_c2 is None:
                    st.warning("⚠️ C2 : colonnes manquantes (Entrée/Echéance/DatedeSoins) — contrôle ignoré.")
                else:
                    st.session_state.c2_result = res_c2
                    st.session_state.c2_sin_total = sin_total
                    st.session_state.c2_done = True
                    st.session_state.c2_use_expander = True
                
                prog.progress(3/14, text="Exécution du contrôle C3 — Doublons stricts...")
                res_c3 = _compute_c3(sin_df)
                if res_c3 is None:
                    st.warning("⚠️ C3 : colonnes manquantes — contrôle ignoré.")
                else:
                    st.session_state.c3_result = res_c3
                    st.session_state.c3_sin_total = sin_total
                    st.session_state.c3_done = True
                    st.session_state.c3_use_expander = True
                
                prog.progress(4/14, text="Exécution du contrôle C4 — Règle des 15 jours...")
                res_c4 = _compute_c4(sin_df)
                if res_c4 is None:
                    st.warning("⚠️ C4 : colonnes manquantes — contrôle ignoré.")
                else:
                    st.session_state.c4_result = res_c4
                    st.session_state.c4_sin_total = sin_total
                    st.session_state.c4_done = True
                    st.session_state.c4_use_expander = True
                
                prog.progress(5/14, text="Exécution du contrôle C5 — Carence maternité...")
                res_c5 = _compute_c5(prod_df, sin_df)
                if res_c5 is None:
                    st.warning("⚠️ C5 : colonnes manquantes — contrôle ignoré.")
                else:
                    st.session_state.c5_result = res_c5
                    st.session_state.c5_done = True
                    st.session_state.c5_use_expander = True
                    
                prog.progress(6/14, text="Exécution du contrôle C6 — Ticket modérateur...")
                res_c6 = _compute_c6(bar_df, annotated_sin_df, tolerance_pct=c6_tol_master)
                if res_c6 is not None:
                    st.session_state.c6_result = res_c6
                    st.session_state.c6_tolerance = c6_tol_master
                    st.session_state.c6_done = True
                    st.session_state.c6_use_expander = True
                
                if bareme_file:
                    prog.progress(7/14, text="Exécution du contrôle C7 — Actes exclus...")
                    res_c7 = _compute_c7(bar_df, annotated_sin_df)
                    if res_c7 is not None:
                        st.session_state.c7_result = res_c7
                        st.session_state.c7_done = True
                        st.session_state.c7_use_expander = True

                    prog.progress(8/14, text="Exécution du contrôle C8 — Plafonds annuels...")
                    res_c8 = _compute_c8(bar_df, annotated_sin_df)
                    if res_c8 is not None:
                        st.session_state.c8_result = res_c8
                        st.session_state.c8_done = True
                        st.session_state.c8_use_expander = True

                    prog.progress(9/14, text="Exécution du contrôle C9 — Plafond global...")
                    res_c9 = _compute_c9(annotated_sin_df)
                    if res_c9 is not None:
                        st.session_state.c9_result = res_c9
                        st.session_state.c9_done = True
                        st.session_state.c9_use_expander = True

                    prog.progress(10/14, text="Exécution du contrôle C10 — Fréquence d'actes...")
                    res_c10 = _compute_c10(bar_df, annotated_sin_df)
                    if res_c10 is not None:
                        st.session_state.c10_result = res_c10
                        st.session_state.c10_done = True
                        st.session_state.c10_use_expander = True

                    prog.progress(11/14, text="Exécution du contrôle C11 — Cohérence d'âge...")
                    res_c11 = _compute_c11(bar_df, annotated_sin_df)
                    if res_c11 is not None:
                        mask_diag = res_c11['Type_Violation'] == 'DATE_NAISSANCE_MANQUANTE'
                        
                        df_diag = res_c11[mask_diag].copy()
                        if not df_diag.empty:
                            st.session_state.c11_diag_result = df_diag
                            st.session_state.c11_diag_done = True
                            st.session_state.c11_diag_use_expander = True
                            
                        df_c11 = res_c11[~mask_diag].copy()
                        st.session_state.c11_result = df_c11
                        st.session_state.c11_done = True
                        st.session_state.c11_use_expander = True

                    prog.progress(12/14, text="Exécution du contrôle C12 — Forfaits fixes...")
                    res_c12 = _compute_c12(bar_df, annotated_sin_df)
                    if res_c12 is not None:
                        st.session_state.c12_result = res_c12
                        st.session_state.c12_done = True
                        st.session_state.c12_use_expander = True

                    prog.progress(13/14, text="Exécution du contrôle C13 — Nouveau-né...")
                    res_c13 = _compute_c13(bar_df, annotated_sin_df)
                    if res_c13 is not None:
                        st.session_state.c13_result = res_c13
                        st.session_state.c13_done = True
                        st.session_state.c13_use_expander = True
                else:
                    st.info("ℹ️ C7-C13 : aucun barème chargé — contrôles ignorés.")

                prog.progress(1.0, text="Tous les contrôles terminés ✔")
            finally:
                import time as _t
                _t.sleep(0.3)
                prog.empty()

            # Synthèse rapide
            done_list = []
            for _ci in ["c1", "c2", "c3", "c4", "c5", "c6", "c7", "c8", "c9", "c10", "c11", "c12", "c13"]:
                if getattr(st.session_state, f"{_ci}_done", False):
                    res = getattr(st.session_state, f"{_ci}_result", None)
                    if res is not None:
                        done_list.append((_ci.upper(), len(res)))

            total_anom = sum(n for _, n in done_list)

            # ==== Génération des rapports PDF et Excel ====
            results_dict = {}
            for _ci in ["c1", "c2", "c3", "c4", "c5", "c6", "c7", "c8", "c9", "c10", "c11", "c12", "c13"]:
                if getattr(st.session_state, f"{_ci}_done", False):
                    res = getattr(st.session_state, f"{_ci}_result", None)
                    if res is not None:
                        results_dict[_ci.upper()] = res

            total_saved = sum(
                report_generator.compute_amount_saved(code, df)
                for code, df in results_dict.items()
            )

            with st.spinner("📝 Génération du rapport PDF et du fichier Excel..."):
                try:
                    st.session_state.global_audit_pdf = report_generator.build_pdf(results_dict)
                    st.session_state.global_audit_xlsx = report_generator.build_excel(results_dict)
                    st.session_state.global_audit_total_saved = total_saved
                    st.session_state.global_audit_total_anom = total_anom
                    st.session_state.global_audit_done = True
                except Exception as e:
                    st.error(f"❌ Erreur lors de la génération des rapports : {e}")

            st.success(
                f"✅ **Audit complet terminé.** {len(done_list)} contrôle(s) exécuté(s) · "
                f"**{total_anom}** ligne(s) d'anomalie au total. "
                f"Dépliez chaque menu ci-dessous pour consulter le détail."
            )

    # ==== Bloc de téléchargement (persisté en session) ====
    if st.session_state.global_audit_done:
        total_saved = st.session_state.global_audit_total_saved
        total_anom = st.session_state.global_audit_total_anom
        amt_fmt = f"{total_saved:,.0f}".replace(",", " ")

        st.markdown(f"""
        <div style="
            background: linear-gradient(135deg, #059669 0%, #065f46 100%);
            border-radius: 14px;
            padding: 1.5rem 1.8rem;
            margin: 1rem 0;
            color: white;
            box-shadow: 0 10px 25px rgba(5, 150, 105, 0.25);
        ">
            <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:1rem;">
                <div>
                    <div style="font-size:0.85rem; opacity:0.9; text-transform:uppercase; letter-spacing:0.08em; font-weight:600;">
                        💰 Montant économisé grâce à l'audit
                    </div>
                    <div style="font-size:2.4rem; font-weight:800; line-height:1.1; margin-top:0.3rem;">
                        {amt_fmt} FCFA
                    </div>
                    <div style="font-size:0.9rem; opacity:0.9; margin-top:0.4rem;">
                        {total_anom} anomalie(s) identifiée(s) — sommes potentiellement récupérables
                    </div>
                </div>
                <div style="font-size:3.5rem; opacity:0.35;">📊</div>
            </div>
        </div>
        """, unsafe_allow_html=True)

        col_dl_pdf, col_dl_xlsx = st.columns(2)
        with col_dl_pdf:
            st.download_button(
                label="📄  Télécharger le rapport PDF",
                data=st.session_state.global_audit_pdf or b"",
                file_name="Rapport_Audit_Sinistres.pdf",
                mime="application/pdf",
                use_container_width=True,
                type="primary",
                key="dl_audit_pdf",
                disabled=(st.session_state.global_audit_pdf is None),
            )
        with col_dl_xlsx:
            st.download_button(
                label="📊  Télécharger le fichier Excel",
                data=st.session_state.global_audit_xlsx or b"",
                file_name="Rapport_Audit_Sinistres.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="dl_audit_xlsx",
                disabled=(st.session_state.global_audit_xlsx is None),
            )

    st.markdown('<div class="soft-divider"></div>', unsafe_allow_html=True)

    # ============================================
    # INDIVIDUAL CONTROLS (C1..C6)
    # ============================================
    st.markdown('<p class="section-sub" style="margin-top:0.5rem;">⬇️ Ou exécutez / consultez chaque contrôle individuellement :</p>', unsafe_allow_html=True)

    # -- C1 --
    st.markdown("""
    <div class='saas-card' style='margin-bottom: 1rem;'>
        <div style='display:flex; justify-content:space-between; align-items:center;'>
            <div>
                <h4 style='margin-top:0; margin-bottom:0.2rem;'>C1 – CONTRÔLE D'EXISTENCE</h4>
                <p style='margin-bottom:0; color:var(--text-muted); font-size:0.95rem;'>Assurés présents dans les prestations mais absents de la liste WAVE.</p>
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)
    
    if st.button("▶ Exécuter le Contrôle C1", key="run_c1", type="primary"):
        if _check_prerequisites(need_api=False):
            with st.spinner("Exécution du contrôle C1..."):
                prod_df, sin_df = _load_data()

                # Recherche de la colonne ID dans la prod (colonne L = No Adhérent)
                prod_id_col = None
                for col in prod_df.columns:
                    cl = col.lower().strip()
                    if 'adhérent' in cl or 'adherent' in cl or 'bénéficiaire' in cl:
                        prod_id_col = col
                        break

                if prod_id_col:
                    clean_prod_ids = set(
                        prod_df[prod_id_col].astype(str).str.strip()
                        .str.replace(r'\.0$', '', regex=True).unique()
                    )
                    clean_sin_ids = (
                        sin_df['MatriculeA'].astype(str).str.strip()
                        .str.replace(r'\.0$', '', regex=True)
                    )
                    c1_mask = ~clean_sin_ids.isin(clean_prod_ids)
                    c1_df = sin_df[c1_mask].copy()
                    c1_df['Ligne_Excel'] = c1_df.index + 2  # +2 car en-tête + index 0-based
                    c1_df['Rejet_Motifs'] = 'C1'

                    st.session_state.c1_result = c1_df
                    st.session_state.c1_sin_total = len(sin_df)
                    st.session_state.c1_done = True
                    st.session_state.c1_use_expander = False
                else:
                    st.error("❌ Colonne 'No Adhérent' (ou similaire) introuvable dans le fichier Production.")

    if st.session_state.c1_done:
        df_c1 = st.session_state.c1_result
        n_lignes = len(df_c1)
        _use_exp_c1 = st.session_state.c1_use_expander
        _title_c1 = (
            f"✅  C1 — CONTRÔLE D'EXISTENCE  ·  Aucune anomalie"
            if n_lignes == 0 else
            f"⚠️  C1 — CONTRÔLE D'EXISTENCE  ·  {n_lignes} ligne(s) à analyser"
        )

        with _maybe_expander(_title_c1, _use_exp_c1, expanded=False):
            st.markdown('<div class="soft-divider"></div>', unsafe_allow_html=True)

            if n_lignes == 0:
                st.success("✅ **Contrôle C1 terminé. Aucune anomalie détectée.** Tous les assurés remboursés sont bien présents dans la base de production.")
            else:
                persons = (
                    df_c1.sort_values('Ligne_Excel')
                    .drop_duplicates(subset=['MatriculeA'], keep='first')
                    .reset_index(drop=True)
                )
                n_persons = len(persons)
                amt = df_c1['Remboursé'].sum() if 'Remboursé' in df_c1.columns else 0

                st.markdown(f"""
                <div class="c1-report">
                    <div class="c1-header">C1 – CONTRÔLE D'EXISTENCE</div>
                    <div class="c1-desc">MatriculeA (prestation) n'est pas retrouvé comme No Adhérent dans la base des assurés.
                    Ces <strong>{n_persons}</strong> personnes ont été remboursées sans être enrôlées.</div>
                </div>
                """, unsafe_allow_html=True)

                view = pd.DataFrame({
                    "#": range(1, n_persons + 1),
                    "Ligne": persons['Ligne_Excel'].astype(int),
                    "MatriculeA": persons['MatriculeA'].astype(str),
                    "Nom Patient": persons['Patient'].astype(str) if 'Patient' in persons.columns else "",
                    "Statut": persons['Statut'].astype(str) if 'Statut' in persons.columns else "",
                    "Premier acte constaté": persons['codeActe'].astype(str) if 'codeActe' in persons.columns else "",
                })

                rows_html = "".join(
                    f"<tr><td class='c1-num'>{r['#']}</td>"
                    f"<td class='c1-num'>{r['Ligne']}</td>"
                    f"<td class='c1-mat'>{r['MatriculeA']}</td>"
                    f"<td>{r['Nom Patient']}</td>"
                    f"<td>{r['Statut']}</td>"
                    f"<td class='c1-act'>{r['Premier acte constaté']}</td></tr>"
                    for _, r in view.iterrows()
                )
                st.markdown(f"""
                <table class="c1-table">
                    <thead>
                        <tr>
                            <th>#</th>
                            <th>Ligne</th>
                            <th>MatriculeA</th>
                            <th>Nom Patient</th>
                            <th>Statut</th>
                            <th>Premier acte constaté</th>
                        </tr>
                    </thead>
                    <tbody>{rows_html}</tbody>
                </table>
                """, unsafe_allow_html=True)

                st.markdown('<div style="height:1rem;"></div>', unsafe_allow_html=True)
                col_s1, col_s2, col_s3 = st.columns(3)
                with col_s1: st.metric("👤 Personnes concernées", n_persons)
                with col_s2: st.metric("📄 Lignes impactées", n_lignes)
                with col_s3: st.metric("💰 Montant total remboursé", f"{amt:,.0f} FCFA" if amt > 0 else "N/A")

                export_df = view.copy()
                buffer = io.BytesIO()
                with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
                    export_df.to_excel(writer, index=False, sheet_name='C1_Existence')
                    df_c1.drop(columns=['Ligne_Excel'], errors='ignore').to_excel(writer, index=False, sheet_name='C1_Détail_Lignes')
                st.download_button("📥 Télécharger le rapport C1 (Excel)", data=buffer.getvalue(),
                                   file_name="C1_Controle_Existence.xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                   use_container_width=True, key="dl_c1")

    # -- C2 --
    st.markdown('<div class="soft-divider"></div>', unsafe_allow_html=True)
    st.markdown("""
    <div class='saas-card' style='margin-bottom: 1rem;'>
        <div style='display:flex; justify-content:space-between; align-items:center;'>
            <div>
                <h4 style='margin-top:0; margin-bottom:0.2rem;'>C2 – CONTRÔLE DE VALIDITÉ</h4>
                <p style='margin-bottom:0; color:var(--text-muted); font-size:0.95rem;'>La date des soins doit être comprise entre la date d'entrée et la date d'échéance du contrat de l'assuré.</p>
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)
    
    if st.button("▶ Exécuter le Contrôle C2", key="run_c2", type="primary"):
        if _check_prerequisites(need_api=False):
            with st.spinner("Exécution du contrôle C2..."):
                prod_df, sin_df = _load_data()

                prod_id_col = None
                for col in prod_df.columns:
                    cl = col.lower().strip()
                    if 'adhérent' in cl or 'adherent' in cl or 'bénéficiaire' in cl:
                        prod_id_col = col
                        break

                if prod_id_col and 'Entrée' in prod_df.columns and 'Echéance' in prod_df.columns and 'DatedeSoins' in sin_df.columns:
                    prod_df['_clean_id'] = prod_df[prod_id_col].astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
                    sin_df['_clean_matricule'] = sin_df['MatriculeA'].astype(str).str.strip().str.replace(r'\.0$', '', regex=True)

                    prod_dates = prod_df[['_clean_id', 'Entrée', 'Echéance']].copy()
                    prod_dates['Entrée'] = pd.to_datetime(prod_dates['Entrée'], errors='coerce')
                    prod_dates['Echéance'] = pd.to_datetime(prod_dates['Echéance'], errors='coerce')
                    prod_dates = prod_dates.dropna(subset=['_clean_id']).drop_duplicates(subset=['_clean_id'])

                    sin_df_with_idx = sin_df.copy()
                    sin_df_with_idx['_orig_idx'] = sin_df_with_idx.index
                    merged = sin_df_with_idx.merge(prod_dates, left_on='_clean_matricule', right_on='_clean_id', how='left', suffixes=('', '_prod'))
                    merged['DatedeSoins'] = pd.to_datetime(merged['DatedeSoins'], errors='coerce')

                    # Uniquement les lignes où l'assuré existe (Entrée/Echéance présentes) ET hors période
                    has_prod = merged['Entrée'].notna() & merged['Echéance'].notna()
                    c2_mask = has_prod & (
                        (merged['DatedeSoins'] < merged['Entrée']) |
                        (merged['DatedeSoins'] > merged['Echéance'])
                    )

                    c2_rows = merged[c2_mask].copy()
                    c2_rows['Ligne_Excel'] = c2_rows['_orig_idx'].astype(int) + 2
                    c2_rows['Rejet_Motifs'] = 'C2'

                    st.session_state.c2_result = c2_rows.drop(columns=['_clean_matricule', '_clean_id', '_orig_idx'], errors='ignore')
                    st.session_state.c2_sin_total = len(sin_df)
                    st.session_state.c2_done = True
                    st.session_state.c2_use_expander = False
                else:
                    st.error("❌ Colonnes manquantes. Vérifiez que 'DatedeSoins' est dans les sinistres, et 'Entrée' / 'Echéance' dans la production.")

    if st.session_state.c2_done:
        df_c2 = st.session_state.c2_result
        n_lignes = len(df_c2)
        _use_exp_c2 = st.session_state.c2_use_expander
        _title_c2 = (
            f"✅  C2 — CONTRÔLE DE VALIDITÉ  ·  Aucune anomalie"
            if n_lignes == 0 else
            f"⚠️  C2 — CONTRÔLE DE VALIDITÉ  ·  {n_lignes} prestation(s) hors période"
        )

        with _maybe_expander(_title_c2, _use_exp_c2, expanded=False):
            st.markdown('<div class="soft-divider"></div>', unsafe_allow_html=True)

            if n_lignes == 0:
                st.success("✅ **Contrôle C2 terminé. Aucune anomalie détectée.** Toutes les dates de soins sont comprises dans les périodes de couverture.")
            else:
                n_persons = df_c2['MatriculeA'].nunique() if 'MatriculeA' in df_c2.columns else n_lignes
                amt = df_c2['Remboursé'].sum() if 'Remboursé' in df_c2.columns else 0

                st.markdown(f"""
                <div class="c2-report">
                    <div class="c2-header">C2 – CONTRÔLE DE VALIDITÉ</div>
                    <div class="c2-desc">La date des soins doit être comprise entre la date d'<strong>Entrée</strong> et la date d'<strong>Échéance</strong> du contrat de l'assuré.
                    <strong>{n_lignes}</strong> prestation{'s' if n_lignes > 1 else ''} ont été remboursée{'s' if n_lignes > 1 else ''} hors de la période de couverture
                    (<strong>{n_persons}</strong> assuré{'s' if n_persons > 1 else ''} concerné{'s' if n_persons > 1 else ''}).</div>
                </div>
                """, unsafe_allow_html=True)

                def _fmt_date(v):
                    if pd.isna(v):
                        return ""
                    try:
                        return pd.to_datetime(v).strftime('%d/%m/%Y')
                    except Exception:
                        return str(v)

                view = pd.DataFrame({
                    "#": range(1, n_lignes + 1),
                    "Ligne": df_c2['Ligne_Excel'].astype(int).values,
                    "MatriculeA": df_c2['MatriculeA'].astype(str).values,
                    "Nom Patient": df_c2['Patient'].astype(str).values if 'Patient' in df_c2.columns else [""] * n_lignes,
                    "Date Soins": [_fmt_date(d) for d in df_c2['DatedeSoins'].values],
                    "Entrée": [_fmt_date(d) for d in df_c2['Entrée'].values] if 'Entrée' in df_c2.columns else [""] * n_lignes,
                    "Échéance": [_fmt_date(d) for d in df_c2['Echéance'].values] if 'Echéance' in df_c2.columns else [""] * n_lignes,
                    "Acte": df_c2['codeActe'].astype(str).values if 'codeActe' in df_c2.columns else [""] * n_lignes,
                    "Remboursé": [f"{x:,.0f}" for x in df_c2['Remboursé'].values] if 'Remboursé' in df_c2.columns else [""] * n_lignes,
                })

                rows_html = "".join(
                    f"<tr>"
                    f"<td class='c2-num'>{r['#']}</td>"
                    f"<td class='c2-num'>{r['Ligne']}</td>"
                    f"<td class='c2-mat'>{r['MatriculeA']}</td>"
                    f"<td>{r['Nom Patient']}</td>"
                    f"<td class='c2-date'>{r['Date Soins']}</td>"
                    f"<td class='c2-date'>{r['Entrée']}</td>"
                    f"<td class='c2-date'>{r['Échéance']}</td>"
                    f"<td class='c2-act'>{r['Acte']}</td>"
                    f"<td class='c2-amt'>{r['Remboursé']}</td>"
                    f"</tr>"
                    for _, r in view.iterrows()
                )
                st.markdown(f"""
                <table class="c2-table">
                    <thead>
                        <tr>
                            <th>#</th>
                            <th>Ligne</th>
                            <th>MatriculeA</th>
                            <th>Nom Patient</th>
                            <th>Date Soins</th>
                            <th>Entrée</th>
                            <th>Échéance</th>
                            <th>Acte</th>
                            <th>Remboursé</th>
                        </tr>
                    </thead>
                    <tbody>{rows_html}</tbody>
                </table>
                """, unsafe_allow_html=True)

                st.markdown('<div style="height:1rem;"></div>', unsafe_allow_html=True)
                col_s1, col_s2, col_s3 = st.columns(3)
                with col_s1: st.metric("👤 Assurés concernés", n_persons)
                with col_s2: st.metric("📄 Prestations hors période", n_lignes)
                with col_s3: st.metric("💰 Montant total remboursé", f"{amt:,.0f} FCFA" if amt > 0 else "N/A")

                buffer = io.BytesIO()
                with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
                    view.to_excel(writer, index=False, sheet_name='C2_Validite')
                    df_c2.drop(columns=['Ligne_Excel'], errors='ignore').to_excel(writer, index=False, sheet_name='C2_Détail_Lignes')
                st.download_button("📥 Télécharger le rapport C2 (Excel)", data=buffer.getvalue(),
                                   file_name="C2_Controle_Validite.xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                   use_container_width=True, key="dl_c2")

    # -- C3 --
    st.markdown('<div class="soft-divider"></div>', unsafe_allow_html=True)
    st.markdown("""
    <div class='saas-card' style='margin-bottom: 1rem;'>
        <div style='display:flex; justify-content:space-between; align-items:center;'>
            <div>
                <h4 style='margin-top:0; margin-bottom:0.2rem;'>C3 – CONTRÔLE DES DOUBLONS STRICTS</h4>
                <p style='margin-bottom:0; color:var(--text-muted); font-size:0.95rem;'>Détecte les prestations identiques remboursées plusieurs fois :
                même <strong>MatriculeA</strong> + même <strong>Date de soins</strong> + même <strong>Code acte</strong> + même <strong>Médecin</strong>.</p>
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    if st.button("▶ Exécuter le Contrôle C3", key="run_c3", type="primary"):
        if _check_prerequisites(need_api=False):
            with st.spinner("Exécution du contrôle C3..."):
                _, sin_df = _load_data()
                required = ['MatriculeA', 'DatedeSoins', 'codeActe', 'Medecin']
                missing = [c for c in required if c not in sin_df.columns]
                if missing:
                    st.error(f"❌ Colonne(s) manquante(s) dans le fichier Sinistres : {', '.join(missing)}")
                else:
                    work = sin_df.copy()
                    work['_orig_idx'] = work.index
                    work['_clean_matricule'] = work['MatriculeA'].astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
                    work['_date_key'] = pd.to_datetime(work['DatedeSoins'], errors='coerce').dt.strftime('%Y-%m-%d').fillna('')
                    work['_acte_key'] = work['codeActe'].astype(str).str.strip().str.upper()
                    work['_med_key']  = work['Medecin'].astype(str).str.strip().str.upper()

                    valid = (work['_clean_matricule'] != '') & (work['_date_key'] != '') & (work['_acte_key'] != '') & (work['_med_key'] != '')
                    work_v = work[valid].copy()
                    group_cols = ['_clean_matricule', '_date_key', '_acte_key', '_med_key']

                    counts = work_v.groupby(group_cols).size().reset_index(name='_occ')
                    dups = counts[counts['_occ'] > 1]

                    if dups.empty:
                        st.session_state.c3_result = pd.DataFrame()
                        st.session_state.c3_groups = pd.DataFrame()
                    else:
                        dup_rows = work_v.merge(dups, on=group_cols, how='inner')
                        dup_rows = dup_rows.sort_values(['_clean_matricule', '_date_key', '_acte_key', '_med_key', '_orig_idx'])
                        dup_rows['Ligne_Excel'] = dup_rows['_orig_idx'].astype(int) + 2
                        dup_rows['_group_id'] = dup_rows.groupby(group_cols).ngroup() + 1
                        dup_rows['Rejet_Motifs'] = 'C3'

                        st.session_state.c3_result = dup_rows.drop(
                            columns=['_clean_matricule', '_date_key', '_acte_key', '_med_key', '_orig_idx'],
                            errors='ignore'
                        )
                        st.session_state.c3_groups = dups

                    st.session_state.c3_sin_total = len(sin_df)
                    st.session_state.c3_done = True
                    st.session_state.c3_use_expander = False

    if st.session_state.c3_done:
        df_c3 = st.session_state.c3_result
        n_lignes = len(df_c3)
        _use_exp_c3 = st.session_state.c3_use_expander
        _title_c3 = (
            f"✅  C3 — DOUBLONS STRICTS  ·  Aucun doublon"
            if n_lignes == 0 else
            f"⚠️  C3 — DOUBLONS STRICTS  ·  {n_lignes} ligne(s) / {df_c3['_group_id'].nunique() if '_group_id' in df_c3.columns else 0} groupe(s)"
        )

        with _maybe_expander(_title_c3, _use_exp_c3, expanded=False):
            st.markdown('<div class="soft-divider"></div>', unsafe_allow_html=True)

            if n_lignes == 0:
                st.success("✅ **Contrôle C3 terminé. Aucun doublon strict détecté.** Chaque prestation (assuré + date + acte + médecin) est unique.")
            else:
                n_groups = df_c3['_group_id'].nunique()
                n_extra = n_lignes - n_groups
                amt_extra = (
                    df_c3.groupby('_group_id')['Remboursé'].apply(lambda s: s.sum() - s.iloc[0]).sum()
                    if 'Remboursé' in df_c3.columns else 0
                )
                amt_total = df_c3['Remboursé'].sum() if 'Remboursé' in df_c3.columns else 0

                st.markdown(f"""
                <div class="c3-report">
                    <div class="c3-header">C3 – CONTRÔLE DES DOUBLONS STRICTS</div>
                    <div class="c3-desc">Même <strong>MatriculeA</strong> + même <strong>DateSoins</strong> + même <strong>codeActe</strong> + même <strong>Médecin</strong>.
                    <strong>{n_groups}</strong> prestation{'s' if n_groups > 1 else ''} distinct{'es' if n_groups > 1 else 'e'} ont été remboursée{'s' if n_groups > 1 else ''} plusieurs fois,
                    représentant <strong>{n_lignes}</strong> ligne{'s' if n_lignes > 1 else ''} au total (<strong>{n_extra}</strong> doublon{'s' if n_extra > 1 else ''} à rembourser).</div>
                </div>
                """, unsafe_allow_html=True)

                def _fmt_date(v):
                    if pd.isna(v):
                        return ""
                    try:
                        return pd.to_datetime(v).strftime('%d/%m/%Y')
                    except Exception:
                        return str(v)

                view = pd.DataFrame({
                    "#": range(1, n_lignes + 1),
                    "Groupe": df_c3['_group_id'].astype(int).values,
                    "Ligne": df_c3['Ligne_Excel'].astype(int).values,
                    "MatriculeA": df_c3['MatriculeA'].astype(str).values,
                    "Nom Patient": df_c3['Patient'].astype(str).values if 'Patient' in df_c3.columns else [""] * n_lignes,
                    "Date Soins": [_fmt_date(d) for d in df_c3['DatedeSoins'].values],
                    "Acte": df_c3['codeActe'].astype(str).values if 'codeActe' in df_c3.columns else [""] * n_lignes,
                    "Médecin": df_c3['Medecin'].astype(str).values if 'Medecin' in df_c3.columns else [""] * n_lignes,
                    "Remboursé": [f"{x:,.0f}" for x in df_c3['Remboursé'].values] if 'Remboursé' in df_c3.columns else [""] * n_lignes,
                })

                group_ids = df_c3['_group_id'].astype(int).values
                rows_html = ""
                for i, (_, r) in enumerate(view.iterrows()):
                    gid = int(r['Groupe'])
                    row_class = 'c3-row-alt' if gid % 2 == 0 else 'c3-row-main'
                    rows_html += (
                        f"<tr class='{row_class}'>"
                        f"<td class='c3-num'>{r['#']}</td>"
                        f"<td class='c3-grp'>G{r['Groupe']}</td>"
                        f"<td class='c3-num'>{r['Ligne']}</td>"
                        f"<td class='c3-mat'>{r['MatriculeA']}</td>"
                        f"<td>{r['Nom Patient']}</td>"
                        f"<td class='c3-date'>{r['Date Soins']}</td>"
                        f"<td class='c3-act'>{r['Acte']}</td>"
                        f"<td>{r['Médecin']}</td>"
                        f"<td class='c3-amt'>{r['Remboursé']}</td>"
                        f"</tr>"
                    )

                st.markdown(f"""
                <table class="c3-table">
                    <thead>
                        <tr>
                            <th>#</th>
                            <th>Groupe</th>
                            <th>Ligne</th>
                            <th>MatriculeA</th>
                            <th>Nom Patient</th>
                            <th>Date Soins</th>
                            <th>Acte</th>
                            <th>Médecin</th>
                            <th>Remboursé</th>
                        </tr>
                    </thead>
                    <tbody>{rows_html}</tbody>
                </table>
                """, unsafe_allow_html=True)

                st.markdown('<div style="height:1rem;"></div>', unsafe_allow_html=True)
                col_s1, col_s2, col_s3, col_s4 = st.columns(4)
                with col_s1: st.metric("🔁 Groupes de doublons", n_groups)
                with col_s2: st.metric("📄 Lignes en doublon", n_lignes)
                with col_s3: st.metric("⚠️ Doublons surnuméraires", n_extra)
                with col_s4: st.metric("💸 Montant surfacturé", f"{amt_extra:,.0f} FCFA" if amt_extra else "N/A")

                buffer = io.BytesIO()
                with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
                    view.to_excel(writer, index=False, sheet_name='C3_Doublons')
                    df_c3.drop(columns=['_group_id', 'Ligne_Excel'], errors='ignore').to_excel(writer, index=False, sheet_name='C3_Détail_Lignes')
                st.download_button("📥 Télécharger le rapport C3 (Excel)", data=buffer.getvalue(),
                                   file_name="C3_Controle_Doublons.xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                   use_container_width=True, key="dl_c3")

    # -- C4 --
    st.markdown('<div class="soft-divider"></div>', unsafe_allow_html=True)
    st.markdown("""
    <div class='saas-card' style='margin-bottom: 1rem;'>
        <div style='display:flex; justify-content:space-between; align-items:center;'>
            <div>
                <h4 style='margin-top:0; margin-bottom:0.2rem;'>C4 – RÈGLE DES 15 JOURS</h4>
                <p style='margin-bottom:0; color:var(--text-muted); font-size:0.95rem;'>Même <strong>MatriculeA</strong> + même <strong>codeActe</strong> avec un intervalle <strong>strictement inférieur à 15 jours</strong> entre deux prestations.
                Détecte la surconsommation ou les rechutes rapides à investiguer.</p>
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    if st.button("▶ Exécuter le Contrôle C4", key="run_c4", type="primary"):
        if _check_prerequisites(need_api=False):
            with st.spinner("Exécution du contrôle C4..."):
                _, sin_df = _load_data()
                required = ['MatriculeA', 'DatedeSoins', 'codeActe']
                missing = [c for c in required if c not in sin_df.columns]
                if missing:
                    st.error(f"❌ Colonne(s) manquante(s) dans le fichier Sinistres : {', '.join(missing)}")
                else:
                    work = sin_df.copy()
                    work['_orig_idx'] = work.index
                    work['_clean_matricule'] = work['MatriculeA'].astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
                    work['_acte_key'] = work['codeActe'].astype(str).str.strip().str.upper()
                    work['_date'] = pd.to_datetime(work['DatedeSoins'], errors='coerce')

                    valid = (work['_clean_matricule'] != '') & (work['_acte_key'] != '') & work['_date'].notna()
                    work_v = work[valid].sort_values(['_clean_matricule', '_acte_key', '_date']).copy()

                    # Intervalle avec la prestation précédente (même assuré + même acte)
                    work_v['_prev_date'] = work_v.groupby(['_clean_matricule', '_acte_key'])['_date'].shift(1)
                    work_v['_delta_days'] = (work_v['_date'] - work_v['_prev_date']).dt.days

                    c4_mask = work_v['_delta_days'].notna() & (work_v['_delta_days'] > 0) & (work_v['_delta_days'] < 15)
                    c4_rows = work_v[c4_mask].copy()
                    c4_rows['Ligne_Excel'] = c4_rows['_orig_idx'].astype(int) + 2
                    c4_rows['Intervalle_Jours'] = c4_rows['_delta_days'].astype(int)
                    c4_rows['Date_Precedente'] = c4_rows['_prev_date']
                    c4_rows['Rejet_Motifs'] = 'C4'

                    st.session_state.c4_result = c4_rows.drop(
                        columns=['_clean_matricule', '_acte_key', '_date', '_prev_date', '_delta_days', '_orig_idx'],
                        errors='ignore'
                    )
                    st.session_state.c4_sin_total = len(sin_df)
                    st.session_state.c4_done = True
                    st.session_state.c4_use_expander = False

    if st.session_state.c4_done:
        df_c4 = st.session_state.c4_result
        n_lignes = len(df_c4)
        _use_exp_c4 = st.session_state.c4_use_expander
        _title_c4 = (
            f"✅  C4 — RÈGLE DES 15 JOURS  ·  Aucune anomalie"
            if n_lignes == 0 else
            f"⚠️  C4 — RÈGLE DES 15 JOURS  ·  {n_lignes} prestation(s) rapprochée(s)"
        )

        with _maybe_expander(_title_c4, _use_exp_c4, expanded=False):
            st.markdown('<div class="soft-divider"></div>', unsafe_allow_html=True)

            if n_lignes == 0:
                st.success("✅ **Contrôle C4 terminé. Aucune anomalie détectée.** Aucune récidive d'acte n'a été observée dans un délai inférieur à 15 jours.")
            else:
                n_persons = df_c4['MatriculeA'].nunique() if 'MatriculeA' in df_c4.columns else n_lignes
                amt_total = df_c4['Remboursé'].sum() if 'Remboursé' in df_c4.columns else 0
                avg_delta = df_c4['Intervalle_Jours'].mean() if 'Intervalle_Jours' in df_c4.columns else 0

                st.markdown(f"""
                <div class="c4-report">
                    <div class="c4-header">C4 – RÈGLE DES 15 JOURS</div>
                    <div class="c4-desc">Même <strong>MatriculeA</strong> + même <strong>codeActe</strong> avec un intervalle inférieur à 15 jours entre deux prestations.
                    <strong>{n_lignes}</strong> prestation{'s' if n_lignes > 1 else ''} concerne{'nt' if n_lignes > 1 else ''} <strong>{n_persons}</strong> assuré{'s' if n_persons > 1 else ''}
                    — intervalle moyen observé : <strong>{avg_delta:.1f} jours</strong>.</div>
                </div>
                """, unsafe_allow_html=True)

                def _fmt_date(v):
                    if pd.isna(v):
                        return ""
                    try:
                        return pd.to_datetime(v).strftime('%d/%m/%Y')
                    except Exception:
                        return str(v)

                view = pd.DataFrame({
                    "#": range(1, n_lignes + 1),
                    "Ligne": df_c4['Ligne_Excel'].astype(int).values,
                    "MatriculeA": df_c4['MatriculeA'].astype(str).values,
                    "Nom Patient": df_c4['Patient'].astype(str).values if 'Patient' in df_c4.columns else [""] * n_lignes,
                    "Acte": df_c4['codeActe'].astype(str).values if 'codeActe' in df_c4.columns else [""] * n_lignes,
                    "Date précédente": [_fmt_date(d) for d in df_c4['Date_Precedente'].values],
                    "Date soins": [_fmt_date(d) for d in df_c4['DatedeSoins'].values],
                    "Écart (j)": df_c4['Intervalle_Jours'].astype(int).values,
                    "Remboursé": [f"{x:,.0f}" for x in df_c4['Remboursé'].values] if 'Remboursé' in df_c4.columns else [""] * n_lignes,
                })

                def _delta_class(d):
                    d = int(d)
                    if d <= 2:   return 'c4-delta c4-delta-high'
                    if d <= 7:   return 'c4-delta c4-delta-mid'
                    return 'c4-delta c4-delta-low'

                rows_html = "".join(
                    f"<tr>"
                    f"<td class='c4-num'>{r['#']}</td>"
                    f"<td class='c4-num'>{r['Ligne']}</td>"
                    f"<td class='c4-mat'>{r['MatriculeA']}</td>"
                    f"<td>{r['Nom Patient']}</td>"
                    f"<td class='c4-act'>{r['Acte']}</td>"
                    f"<td class='c4-date'>{r['Date précédente']}</td>"
                    f"<td class='c4-date'>{r['Date soins']}</td>"
                    f"<td class='{_delta_class(r['Écart (j)'])}'>{r['Écart (j)']} j</td>"
                    f"<td class='c4-amt'>{r['Remboursé']}</td>"
                    f"</tr>"
                    for _, r in view.iterrows()
                )

                st.markdown(f"""
                <table class="c4-table">
                    <thead>
                        <tr>
                            <th>#</th>
                            <th>Ligne</th>
                            <th>MatriculeA</th>
                            <th>Nom Patient</th>
                            <th>Acte</th>
                            <th>Date précédente</th>
                            <th>Date soins</th>
                            <th>Écart (j)</th>
                            <th>Remboursé</th>
                        </tr>
                    </thead>
                    <tbody>{rows_html}</tbody>
                </table>
                """, unsafe_allow_html=True)

                st.markdown('<div style="height:1rem;"></div>', unsafe_allow_html=True)
                col_s1, col_s2, col_s3, col_s4 = st.columns(4)
                with col_s1: st.metric("👤 Assurés concernés", n_persons)
                with col_s2: st.metric("📄 Prestations rapprochées", n_lignes)
                with col_s3: st.metric("⏱ Intervalle moyen", f"{avg_delta:.1f} j")
                with col_s4: st.metric("💰 Montant concerné", f"{amt_total:,.0f} FCFA" if amt_total else "N/A")

                buffer = io.BytesIO()
                with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
                    view.to_excel(writer, index=False, sheet_name='C4_15Jours')
                    df_c4.drop(columns=['Ligne_Excel'], errors='ignore').to_excel(writer, index=False, sheet_name='C4_Détail_Lignes')
                st.download_button("📥 Télécharger le rapport C4 (Excel)", data=buffer.getvalue(),
                                   file_name="C4_Controle_15_Jours.xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                   use_container_width=True, key="dl_c4")

    # -- C5 --
    st.markdown('<div class="soft-divider"></div>', unsafe_allow_html=True)
    st.markdown("""
    <div class='saas-card' style='margin-bottom: 1rem;'>
        <div style='display:flex; justify-content:space-between; align-items:center;'>
            <div>
                <h4 style='margin-top:0; margin-bottom:0.2rem;'>C5 – CARENCE MATERNITÉ (270 jours)</h4>
                <p style='margin-bottom:0; color:var(--text-muted); font-size:0.95rem;'>Un acte <strong>maternité</strong> ne peut être remboursé que <strong>270 jours</strong> après la date d'<strong>Entrée</strong> de l'assurée dans le contrat.
                Détection : <strong>codeActe</strong> exactement égal à MAC, MACA, MACB, MACC, HHM ou HHC
                — ou libellé <strong>Actes</strong> contenant ACCOUCHEMENT, CÉSARIENNE, GROSSESSE, MATERNITÉ.</p>
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    if st.button("▶ Exécuter le Contrôle C5", key="run_c5", type="primary"):
        if _check_prerequisites(need_api=False):
            with st.spinner("Exécution du contrôle C5..."):
                prod_df, sin_df = _load_data()
                required_sin = ['MatriculeA', 'DatedeSoins', 'codeActe']
                missing = [c for c in required_sin if c not in sin_df.columns]
                if missing:
                    st.error(f"❌ Colonne(s) manquante(s) dans Sinistres : {', '.join(missing)}")
                elif 'Entrée' not in prod_df.columns:
                    st.error("❌ Colonne 'Entrée' manquante dans le fichier Production.")
                else:
                    prod_id_col = None
                    for col in prod_df.columns:
                        cl = col.lower().strip()
                        if 'adhérent' in cl or 'adherent' in cl or 'bénéficiaire' in cl:
                            prod_id_col = col
                            break
                    if not prod_id_col:
                        st.error("❌ Colonne 'No Adhérent' (ou similaire) introuvable dans Production.")
                    else:
                        MATERNITY_CODES = {'MAC', 'MACA', 'MACB', 'MACC', 'HHM', 'HHC'}
                        MATERNITY_WORDS = ['ACCOUCHEMENT', 'CESARIENNE', 'CÉSARIENNE',
                                           'GROSSESSE', 'MATERNITE', 'MATERNITÉ']
                        # Regex "mot entier" pour les libellés (évite de matcher "MAC" dans "pharMACie")
                        words_pattern = r'\b(?:' + '|'.join(MATERNITY_WORDS) + r')\b'

                        work = sin_df.copy()
                        work['_orig_idx'] = work.index
                        work['_clean_matricule'] = work['MatriculeA'].astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
                        work['_date'] = pd.to_datetime(work['DatedeSoins'], errors='coerce')

                        acte_up = work['codeActe'].astype(str).str.upper().str.strip().fillna('')
                        # Match EXACT du code sur la liste courte (pas de sous-chaîne)
                        is_mat = acte_up.isin(MATERNITY_CODES)
                        # Complément : mots-clés entiers dans le libellé Actes
                        if 'Actes' in work.columns:
                            libelle_up = work['Actes'].astype(str).str.upper().fillna('')
                            is_mat = is_mat | libelle_up.str.contains(words_pattern, regex=True, na=False)
                        # On ne regarde que les femmes si colonne sexe présente (sinon tout le monde)
                        if 'sexe' in work.columns:
                            sex_up = work['sexe'].astype(str).str.upper().str.strip()
                            is_mat = is_mat & sex_up.isin(['F', 'FEMME', 'FÉMININ', 'FEMININ'])

                        prod_df['_clean_id'] = prod_df[prod_id_col].astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
                        prod_entry = prod_df[['_clean_id', 'Entrée']].copy()
                        prod_entry['Entrée'] = pd.to_datetime(prod_entry['Entrée'], errors='coerce')
                        prod_entry = prod_entry.dropna(subset=['_clean_id']).drop_duplicates('_clean_id')

                        merged = work[is_mat].merge(prod_entry, left_on='_clean_matricule', right_on='_clean_id', how='left')
                        merged['_delta_days'] = (merged['_date'] - merged['Entrée']).dt.days

                        c5_mask = merged['_delta_days'].notna() & (merged['_delta_days'] < 270)
                        c5_rows = merged[c5_mask].copy()
                        c5_rows['Ligne_Excel'] = c5_rows['_orig_idx'].astype(int) + 2
                        c5_rows['Jours_Depuis_Entree'] = c5_rows['_delta_days'].astype(int)
                        c5_rows['Date_Entree'] = c5_rows['Entrée']
                        c5_rows['Rejet_Motifs'] = 'C5'

                        st.session_state.c5_result = c5_rows.drop(
                            columns=['_clean_matricule', '_clean_id', '_date', '_delta_days', '_orig_idx'],
                            errors='ignore'
                        )
                        st.session_state.c5_done = True
                        st.session_state.c5_use_expander = False

    if st.session_state.c5_done:
        df_c5 = st.session_state.c5_result
        n_lignes = len(df_c5)
        _use_exp_c5 = st.session_state.c5_use_expander
        _title_c5 = (
            f"✅  C5 — CARENCE MATERNITÉ  ·  Aucune anomalie"
            if n_lignes == 0 else
            f"⚠️  C5 — CARENCE MATERNITÉ  ·  {n_lignes} acte(s) maternité avant 270j"
        )

        with _maybe_expander(_title_c5, _use_exp_c5, expanded=False):
            st.markdown('<div class="soft-divider"></div>', unsafe_allow_html=True)

            if n_lignes == 0:
                st.success("✅ **Contrôle C5 terminé. Aucune anomalie détectée.** Aucun acte maternité n'a été remboursé avant le délai de carence de 270 jours.")
            else:
                n_persons = df_c5['MatriculeA'].nunique() if 'MatriculeA' in df_c5.columns else n_lignes
                amt_total = df_c5['Remboursé'].sum() if 'Remboursé' in df_c5.columns else 0
                avg_delta = df_c5['Jours_Depuis_Entree'].mean()

                st.markdown(f"""
                <div class="c5-report">
                    <div class="c5-header">C5 – CARENCE MATERNITÉ (270 JOURS)</div>
                    <div class="c5-desc">Acte maternité remboursé avant <strong>270 jours</strong> après l'entrée au contrat.
                    <strong>{n_lignes}</strong> prestation{'s' if n_lignes > 1 else ''} concerne{'nt' if n_lignes > 1 else ''} <strong>{n_persons}</strong> assurée{'s' if n_persons > 1 else ''}
                    — ancienneté moyenne : <strong>{avg_delta:.0f} jours</strong>.</div>
                </div>
                """, unsafe_allow_html=True)

                def _fmt_date(v):
                    if pd.isna(v):
                        return ""
                    try:
                        return pd.to_datetime(v).strftime('%d/%m/%Y')
                    except Exception:
                        return str(v)

                def _delta_class_c5(d):
                    d = int(d)
                    if d < 90:   return 'c5-delta c5-delta-high'
                    if d < 180:  return 'c5-delta c5-delta-mid'
                    return 'c5-delta c5-delta-low'

                view = pd.DataFrame({
                    "#": range(1, n_lignes + 1),
                    "Ligne": df_c5['Ligne_Excel'].astype(int).values,
                    "MatriculeA": df_c5['MatriculeA'].astype(str).values,
                    "Nom Patient": df_c5['Patient'].astype(str).values if 'Patient' in df_c5.columns else [""] * n_lignes,
                    "Date Entrée": [_fmt_date(d) for d in df_c5['Date_Entree'].values],
                    "Date Soins": [_fmt_date(d) for d in df_c5['DatedeSoins'].values],
                    "Ancienneté": df_c5['Jours_Depuis_Entree'].astype(int).values,
                    "Acte": df_c5['codeActe'].astype(str).values if 'codeActe' in df_c5.columns else [""] * n_lignes,
                    "Libellé": df_c5['Actes'].astype(str).values if 'Actes' in df_c5.columns else [""] * n_lignes,
                    "Remboursé": [f"{x:,.0f}" for x in df_c5['Remboursé'].values] if 'Remboursé' in df_c5.columns else [""] * n_lignes,
                })

                rows_html = "".join(
                    f"<tr>"
                    f"<td class='c5-num'>{r['#']}</td>"
                    f"<td class='c5-num'>{r['Ligne']}</td>"
                    f"<td class='c5-mat'>{r['MatriculeA']}</td>"
                    f"<td>{r['Nom Patient']}</td>"
                    f"<td class='c5-date'>{r['Date Entrée']}</td>"
                    f"<td class='c5-date'>{r['Date Soins']}</td>"
                    f"<td class='{_delta_class_c5(r['Ancienneté'])}'>{r['Ancienneté']} j</td>"
                    f"<td class='c5-act'>{r['Acte']}</td>"
                    f"<td>{r['Libellé']}</td>"
                    f"<td class='c5-amt'>{r['Remboursé']}</td>"
                    f"</tr>"
                    for _, r in view.iterrows()
                )

                st.markdown(f"""
                <table class="c5-table">
                    <thead>
                        <tr>
                            <th>#</th>
                            <th>Ligne</th>
                            <th>MatriculeA</th>
                            <th>Nom Patient</th>
                            <th>Date Entrée</th>
                            <th>Date Soins</th>
                            <th>Ancienneté</th>
                            <th>Acte</th>
                            <th>Libellé</th>
                            <th>Remboursé</th>
                        </tr>
                    </thead>
                    <tbody>{rows_html}</tbody>
                </table>
                """, unsafe_allow_html=True)

                st.markdown('<div style="height:1rem;"></div>', unsafe_allow_html=True)
                col_s1, col_s2, col_s3, col_s4 = st.columns(4)
                with col_s1: st.metric("👩 Assurées concernées", n_persons)
                with col_s2: st.metric("🤰 Prestations maternité", n_lignes)
                with col_s3: st.metric("⏱ Ancienneté moyenne", f"{avg_delta:.0f} j")
                with col_s4: st.metric("💰 Montant à récupérer", f"{amt_total:,.0f} FCFA" if amt_total else "N/A")

                buffer = io.BytesIO()
                with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
                    view.to_excel(writer, index=False, sheet_name='C5_Maternite')
                    df_c5.drop(columns=['Ligne_Excel'], errors='ignore').to_excel(writer, index=False, sheet_name='C5_Détail_Lignes')
                st.download_button("📥 Télécharger le rapport C5 (Excel)", data=buffer.getvalue(),
                                   file_name="C5_Controle_Maternite.xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                   use_container_width=True, key="dl_c5")

    # -- C6 --
    st.markdown('<div class="soft-divider"></div>', unsafe_allow_html=True)
    st.markdown("""
    <div class='saas-card' style='margin-bottom: 1rem;'>
        <div style='display:flex; justify-content:space-between; align-items:center;'>
            <div>
                <h4 style='margin-top:0; margin-bottom:0.2rem;'>C6 – TICKET MODÉRATEUR / BARÈME</h4>
                <p style='margin-bottom:0; color:var(--text-muted); font-size:0.95rem;'>Vérifie la cohérence entre le montant <strong>Remboursé</strong> et le <strong>taux de couverture</strong> défini dans le barème.
                Détecte les écarts significatifs par rapport à <code>Remboursé ≈ Réclamé × Taux</code>.</p>
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    col_c6a, col_c6b = st.columns([3, 1])
    with col_c6b:
        c6_tolerance = st.number_input("Tolérance (±%)", min_value=0.0, max_value=50.0, value=5.0, step=0.5, key="c6_tol",
                                       help="Seuil d'écart relatif (en %) au-delà duquel un remboursement est considéré incohérent.")

    if st.button("▶ Exécuter le Contrôle C6", key="run_c6", type="primary"):
        if _check_prerequisites(need_api=False):
            with st.spinner("Exécution du contrôle C6..."):
                _, sin_df = _load_data()
                required_sin = ['MatriculeA', 'codeActe', 'Reclamé', 'Remboursé']
                missing = [c for c in required_sin if c not in sin_df.columns]
                if missing:
                    st.error(f"❌ Colonne(s) manquante(s) dans Sinistres : {', '.join(missing)}")
                elif bareme_file and not bareme_file.name.lower().endswith(('.xlsx', '.xls', '.csv')):
                    st.error("❌ Le barème doit être un fichier Excel/CSV pour ce contrôle automatique.")
                else:
                    bar_df = None
                    annotated_sin_df = sin_df.copy()
                    if bareme_file:
                        bareme_file.seek(0)
                        bar_df_raw = data_loader.load_excel_or_csv(bareme_file)
                        bareme_file.seek(0)
                        bar_df = bareme.load_structured_bareme(bar_df_raw)
                        if not bar_df.empty:
                            annotated_sin_df = bareme.annotate_sinistres(sin_df, bar_df)

                    res_c6 = _compute_c6(bar_df, annotated_sin_df, tolerance_pct=c6_tolerance)
                    if res_c6 is None:
                        st.error("❌ Impossible d'exécuter le contrôle (format barème invalide).")
                    else:
                        st.session_state.c6_result = res_c6
                        st.session_state.c6_tolerance = c6_tolerance
                        st.session_state.c6_done = True
                        st.session_state.c6_use_expander = False
                        
                        if not bareme_file:
                            st.warning(f"⚠️ Contrôle exécuté SANS barème (vérification Remboursé > Réclamé). {len(res_c6)} anomalie(s) identifiée(s).")
                        else:
                            st.success(f"✅ Contrôle terminé : {len(res_c6)} anomalie(s) identifiée(s).")
            
        st.markdown('</div>', unsafe_allow_html=True)
        df_c6 = st.session_state.c6_result
        n_lignes = len(df_c6)
        tol = st.session_state.get('c6_tolerance', 5.0)
        _use_exp_c6 = st.session_state.c6_use_expander
        _title_c6 = (
            f"✅  C6 — TICKET MODÉRATEUR / BARÈME  ·  Aucune incohérence"
            if n_lignes == 0 else
            f"⚠️  C6 — TICKET MODÉRATEUR / BARÈME  ·  {n_lignes} prestation(s) hors barème"
        )

        with _maybe_expander(_title_c6, _use_exp_c6, expanded=False):
            st.markdown('<div class="soft-divider"></div>', unsafe_allow_html=True)

            if n_lignes == 0:
                st.success(f"✅ **Contrôle C6 terminé. Aucune anomalie détectée.** Tous les remboursements sont cohérents avec le barème (tolérance ±{tol:.1f} %).")
            else:
                n_persons = df_c6['MatriculeA'].nunique() if 'MatriculeA' in df_c6.columns else n_lignes
                ecart_abs_tot = df_c6['Ecart_FCFA'].sum() if 'Ecart_FCFA' in df_c6.columns else 0
                ecart_surfact = df_c6.loc[df_c6['Ecart_FCFA'] > 0, 'Ecart_FCFA'].sum() if 'Ecart_FCFA' in df_c6.columns else 0

                st.markdown(f"""
                <div class="c6-report">
                    <div class="c6-header">C6 – TICKET MODÉRATEUR / BARÈME</div>
                    <div class="c6-desc">Écart entre le montant remboursé et le remboursement attendu (<code>Réclamé × Taux</code>) dépassant <strong>±{tol:.1f} %</strong>.
                    <strong>{n_lignes}</strong> prestation{'s' if n_lignes > 1 else ''} concerne{'nt' if n_lignes > 1 else ''} <strong>{n_persons}</strong> assuré{'s' if n_persons > 1 else ''}.</div>
                </div>
                """, unsafe_allow_html=True)

                def _ecart_class(pct):
                    pct = float(pct)
                    if pct > 0:
                        return 'c6-ecart c6-ecart-pos' if abs(pct) > 20 else 'c6-ecart c6-ecart-pos-soft'
                    else:
                        return 'c6-ecart c6-ecart-neg' if abs(pct) > 20 else 'c6-ecart c6-ecart-neg-soft'

                view = pd.DataFrame({
                    "#": range(1, n_lignes + 1),
                    "Ligne": df_c6['Ligne_Excel'].astype(int).values,
                    "MatriculeA": df_c6['MatriculeA'].astype(str).values,
                    "Nom Patient": df_c6['Patient'].astype(str).values if 'Patient' in df_c6.columns else [""] * n_lignes,
                    "Acte": df_c6['codeActe'].astype(str).values if 'codeActe' in df_c6.columns else [""] * n_lignes,
                    "Réclamé": [f"{x:,.0f}" for x in df_c6['Reclamé'].values],
                    "Taux": [f"{x*100:.0f} %" if pd.notna(x) else "" for x in df_c6['Taux_Bareme'].values],
                    "Attendu": [f"{x:,.0f}" for x in df_c6['Montant_Attendu'].values],
                    "Remboursé": [f"{x:,.0f}" for x in df_c6['Remboursé'].values],
                    "Écart FCFA": [f"{x:+,.0f}" for x in df_c6['Ecart_FCFA'].values],
                    "Écart %": [f"{x:+.1f} %" for x in df_c6['Ecart_Pct'].values],
                    "_pct_val": df_c6['Ecart_Pct'].values,
                })

                rows_html = "".join(
                    f"<tr>"
                    f"<td class='c6-num'>{r['#']}</td>"
                    f"<td class='c6-num'>{r['Ligne']}</td>"
                    f"<td class='c6-mat'>{r['MatriculeA']}</td>"
                    f"<td>{r['Nom Patient']}</td>"
                    f"<td class='c6-act'>{r['Acte']}</td>"
                    f"<td class='c6-amt'>{r['Réclamé']}</td>"
                    f"<td class='c6-taux'>{r['Taux']}</td>"
                    f"<td class='c6-amt'>{r['Attendu']}</td>"
                    f"<td class='c6-amt'>{r['Remboursé']}</td>"
                    f"<td class='c6-amt'>{r['Écart FCFA']}</td>"
                    f"<td class='{_ecart_class(r['_pct_val'])}'>{r['Écart %']}</td>"
                    f"</tr>"
                    for _, r in view.iterrows()
                )

                st.markdown(f"""
                <table class="c6-table">
                    <thead>
                        <tr>
                            <th>#</th>
                            <th>Ligne</th>
                            <th>MatriculeA</th>
                            <th>Nom Patient</th>
                            <th>Acte</th>
                            <th>Réclamé</th>
                            <th>Taux</th>
                            <th>Attendu</th>
                            <th>Remboursé</th>
                            <th>Écart FCFA</th>
                            <th>Écart %</th>
                        </tr>
                    </thead>
                    <tbody>{rows_html}</tbody>
                </table>
                """, unsafe_allow_html=True)

                st.markdown('<div style="height:1rem;"></div>', unsafe_allow_html=True)
                col_s1, col_s2, col_s3, col_s4 = st.columns(4)
                with col_s1: st.metric("👤 Assurés concernés", n_persons)
                with col_s2: st.metric("📄 Prestations incohérentes", n_lignes)
                with col_s3: st.metric("💸 Surremboursements (+)", f"{ecart_surfact:,.0f} FCFA" if ecart_surfact else "0")
                with col_s4: st.metric("📊 Écart total net", f"{ecart_abs_tot:+,.0f} FCFA" if ecart_abs_tot else "0")

                buffer = io.BytesIO()
                with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
                    view.drop(columns=['_pct_val']).to_excel(writer, index=False, sheet_name='C6_Bareme')
                    df_c6.drop(columns=['Ligne_Excel'], errors='ignore').to_excel(writer, index=False, sheet_name='C6_Détail_Lignes')
                st.download_button("📥 Télécharger le rapport C6 (Excel)", data=buffer.getvalue(),
                                   file_name="C6_Controle_Bareme.xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                   use_container_width=True, key="dl_c6")


    # =====================================================================
    # NOUVEAUX CONTRÔLES C0, C7 à C13 (UI générique)
    # =====================================================================
    for code in ["C0", "C7", "C8", "C9", "C10", "C11", "C11_DIAG", "C12", "C13"]:
        state_key = f"{code.lower()}_done"
        if getattr(st.session_state, state_key, False):
            df_res = getattr(st.session_state, f"{code.lower()}_result")
            n_lignes = len(df_res)
            _use_exp = getattr(st.session_state, f"{code.lower()}_use_expander", False)
            meta = report_generator.CONTROL_META.get(code, {})
            
            _title = (
                f"✅  {code} — {meta.get('title', '')}  ·  Aucune anomalie"
                if n_lignes == 0 else
                f"⚠️  {code} — {meta.get('title', '')}  ·  {n_lignes} anomalie(s)"
            )
            
            with _maybe_expander(_title, _use_exp, expanded=False):
                st.markdown('<div class="soft-divider"></div>', unsafe_allow_html=True)
                
                if n_lignes == 0:
                    st.success(f"✅ **Contrôle {code} terminé. Aucune anomalie détectée.**")
                else:
                    n_persons = df_res['MatriculeA'].nunique() if 'MatriculeA' in df_res.columns else n_lignes
                    st.markdown(f"""
                    <div style="background-color:{meta.get('color_soft', '#f3f4f6')}; padding:1.5rem; border-radius:14px; margin-bottom:1.5rem;">
                        <div style="color:{meta.get('color', '#1f2937')}; font-weight:700; margin-bottom:0.5rem; font-size:1.05rem;">{code} – {meta.get('title', '')}</div>
                        <div style="color:#1f2937; font-weight:600; font-size:0.95rem; margin-bottom:0.3rem;">{meta.get('subtitle', '')}</div>
                        <div style="color:#4b5563; font-size:0.95rem; margin-bottom:0.8rem; line-height:1.4;">{meta.get('desc', '')}</div>
                        <div style="margin-top:0.5rem; font-weight:600; color:#1f2937; border-top: 1px solid rgba(0,0,0,0.05); padding-top: 0.5rem;">{n_lignes} anomalie(s) concernant {n_persons} assuré(s).</div>
                    </div>
                    """, unsafe_allow_html=True)
                    
                    st.dataframe(df_res.head(50), use_container_width=True)
                    if n_lignes > 50:
                        st.caption(f"Affichage des 50 premières anomalies sur {n_lignes}.")
                        
                    # Bouton Excel
                    buffer = io.BytesIO()
                    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
                        df_res.to_excel(writer, index=False, sheet_name=f'{code}_Détail')
                    st.download_button(
                        f"📥 Télécharger le rapport {code} (Excel)", 
                        data=buffer.getvalue(),
                        file_name=f"{code}_Controle.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True, 
                        key=f"dl_{code.lower()}"
                    )



# =====================================================================
#  ACTION 1 — Analyse descriptive
# =====================================================================
if btn_describe:
    if _check_prerequisites(need_api=True):
        try:
            with tab2:
                with st.spinner("🔑 Vérification de la clé API..."):
                    try:
                        _test_api()
                        st.success("✅ Clé API valide")
                    except Exception as e:
                        st.error(f"❌ Clé API invalide : {str(e)}")
                        st.stop()

            with tab3:
                with st.spinner("📂 Chargement des données..."):
                    prod_df, sin_df = _load_data()

                with st.spinner("🔍 Analyse descriptive par IA en cours..."):
                    bareme_df_desc = None
                    if bareme_file and bareme_file.name.lower().endswith(('.xlsx', '.xls', '.csv')):
                        bareme_file.seek(0)
                        bareme_df_desc = data_loader.load_excel_or_csv(bareme_file)
                        bareme_file.seek(0)

                    desc_text = ai_analyzer.describe_files(
                        sin_df, prod_df, bareme_df_desc,
                        api_key, ai_model, api_base if api_base else None,
                    )

                st.markdown('<div class="soft-divider"></div>', unsafe_allow_html=True)
                st.markdown('<p class="section-title"><span class="section-title-dot"></span> Analyse descriptive des fichiers</p>', unsafe_allow_html=True)
                st.markdown(f"<div class='saas-card'>{desc_text}</div>", unsafe_allow_html=True)

        except Exception as e:
            st.error(f"❌ Erreur : {str(e)}")


# =====================================================================
#  ACTION 2 — Audit / Checking
# =====================================================================
if btn_audit:
    if _check_prerequisites(need_api=True):
        try:
            with tab2:
                with st.spinner("🔑 Vérification de la clé API..."):
                    try:
                        _test_api()
                        st.success("✅ Clé API valide")
                    except Exception as e:
                        st.error(f"❌ Clé API invalide : {str(e)}")
                        st.stop()

            with tab4:
                with st.spinner("📂 Chargement des données..."):
                    prod_df, sin_df = _load_data()

                import math, time
                n_claims = len(sin_df)
                n_batches = math.ceil(n_claims / ai_analyzer.BATCH_SIZE)
                st.info(f"🤖 Audit IA de **{n_claims}** prestations avec **{ai_model_label}** — {n_batches} lots, {ai_analyzer.MAX_WORKERS} threads")
                progress_bar = st.progress(0)
                start_time = time.time()

                sin_df = ai_analyzer.analyze_all_claims(
                    sin_df, prod_df, bareme_file, api_key, ai_model,
                    user_system_prompt, custom_prompt, progress_bar, api_base,
                )

                elapsed = time.time() - start_time
                minutes, seconds = divmod(int(elapsed), 60)
                progress_bar.empty()
                duration_str = f"{minutes} min {seconds} s" if minutes > 0 else f"{seconds} s"
                st.success(f"✅ Audit terminé en **{duration_str}** ! ({n_batches} appels IA au lieu de {n_claims})")

                mask_rejets = sin_df['Rejet_Motifs'] != ''
                rejets_df = sin_df[mask_rejets]
                valid_df = sin_df[~mask_rejets]

                c1_df = rejets_df[rejets_df['Rejet_Motifs'].str.contains('C1', na=False)] if not rejets_df.empty else pd.DataFrame()
                c2_df = rejets_df[rejets_df['Rejet_Motifs'].str.contains('C2', na=False)] if not rejets_df.empty else pd.DataFrame()
                c3_df = rejets_df[rejets_df['Rejet_Motifs'].str.contains('C3', na=False)] if not rejets_df.empty else pd.DataFrame()
                c4_df = rejets_df[rejets_df['Rejet_Motifs'].str.contains('C4', na=False)] if not rejets_df.empty else pd.DataFrame()
                c5_df = rejets_df[rejets_df['Rejet_Motifs'].str.contains('C5', na=False)] if not rejets_df.empty else pd.DataFrame()
                c6_df = rejets_df[rejets_df['Rejet_Motifs'].str.contains('C6', na=False)] if not rejets_df.empty else pd.DataFrame()
                c7_df = rejets_df[rejets_df['Rejet_Motifs'].str.contains('C7', na=False)] if not rejets_df.empty else pd.DataFrame()

                st.markdown('<div class="soft-divider"></div>', unsafe_allow_html=True)

                st.markdown(f"""
                <div class="report-header">
                    <p class="report-title">🛡️ RAPPORT D'AUDIT — CONTRÔLE DES REMBOURSEMENTS</p>
                    <p class="report-period">Période : <strong>{period_str}</strong></p>
                </div>
                """, unsafe_allow_html=True)

                col_m1, col_m2, col_m3, col_m4 = st.columns(4, gap="medium")
                with col_m1:
                    st.markdown(f"""
                    <div class='metric-card blue'>
                        <div class='metric-icon'>📋</div>
                        <div class='metric-label'>Total Prestations</div>
                        <div class='metric-value'>{len(sin_df):,}</div>
                    </div>""", unsafe_allow_html=True)
                with col_m2:
                    st.markdown(f"""
                    <div class='metric-card green'>
                        <div class='metric-icon'>✓</div>
                        <div class='metric-label'>Valides</div>
                        <div class='metric-value'>{len(valid_df):,}</div>
                    </div>""", unsafe_allow_html=True)
                with col_m3:
                    st.markdown(f"""
                    <div class='metric-card red'>
                        <div class='metric-icon'>⚠</div>
                        <div class='metric-label'>Anomalies</div>
                        <div class='metric-value'>{len(rejets_df):,}</div>
                    </div>""", unsafe_allow_html=True)
                with col_m4:
                    pct = (len(rejets_df) / len(sin_df) * 100) if len(sin_df) > 0 else 0
                    st.markdown(f"""
                    <div class='metric-card orange'>
                        <div class='metric-icon'>%</div>
                        <div class='metric-label'>Taux Anomalie</div>
                        <div class='metric-value'>{pct:.1f}%</div>
                    </div>""", unsafe_allow_html=True)

                st.markdown('<div class="soft-divider"></div>', unsafe_allow_html=True)
                st.markdown('<p class="section-title"><span class="section-title-dot"></span> Synthèse des contrôles</p>', unsafe_allow_html=True)

                controls = [
                    ("C1", "Existence bénéficiaire", "Administratif", c1_df, "À quantifier"),
                    ("C2", "Période validité", "Administratif", c2_df, "0"),
                    ("C3", "Doublons stricts", "Médical", c3_df, "À quantifier"),
                    ("C4", "Règle 15 jours", "Médical", c4_df, "À contrôler"),
                    ("C5", "Carence maternité", "Médical", c5_df, "0"),
                    ("C6", "Ticket modérateur", "Financier", c6_df, "À recalculer"),
                    ("C7", "Plafond individuel", "Financier", c7_df, "0"),
                ]

                table_data = []
                for code, name, cat, df, default_amt in controls:
                    n = len(df)
                    amt = df['Remboursé'].sum() if not df.empty and 'Remboursé' in df.columns else 0
                    amt_str = f"{amt:,.0f}" if amt > 0 else default_amt
                    if n == 0:
                        sev, res = "🟢 OK", "✅ OK"
                    elif code in ["C1", "C3", "C5"]:
                        sev, res = "🔴 CRITIQUE", "⚠️ Anomalie"
                    else:
                        sev, res = "🟡 MOYEN", "⚠️ Anomalie"
                    row_data = {"#": code, "Contrôle": name, "Catégorie": cat, "Résultat": res, "Nb lignes": n, "Montant (FCFA)": amt_str, "Sévérité": sev}
                    if code == "C1" and not df.empty and 'MatriculeA' in df.columns:
                        row_data["Bénéf. uniques"] = df['MatriculeA'].nunique()
                    else:
                        row_data["Bénéf. uniques"] = ""
                    table_data.append(row_data)

                table_data.append({"#": "C8", "Contrôle": "Plafond familial", "Catégorie": "Financier", "Résultat": "✅ OK", "Nb lignes": 0, "Montant (FCFA)": "0", "Sévérité": "🟢 OK", "Bénéf. uniques": ""})
                st.dataframe(pd.DataFrame(table_data), use_container_width=True, hide_index=True)

                st.markdown('<div class="soft-divider"></div>', unsafe_allow_html=True)
                st.markdown('<p class="section-title"><span class="section-title-dot"></span> Détail des anomalies par contrôle</p>', unsafe_allow_html=True)

                detail_controls = [
                    ("C1", "Existence bénéficiaire", c1_df, "MatriculeA non trouvé dans No Adhérent", "Vérifie que chaque assuré remboursé figure dans la base de production."),
                    ("C2", "Période de validité", c2_df, "Date des soins hors période de couverture", "La date de soins doit être entre la date d'entrée et l'échéance du contrat."),
                    ("C3", "Doublons stricts", c3_df, "Même Date + Même Acte + Même Médecin", "Détecte les doubles remboursements pour une même prestation."),
                    ("C4", "Règle des 15 jours", c4_df, "Intervalle < 15 jours pour même acte", "Détecte la surconsommation ou les rechutes à investiguer."),
                    ("C5", "Carence maternité", c5_df, "Acte maternité avant 270 jours après entrée", "Les actes maternité ne sont remboursables qu'après 270 jours de couverture."),
                    ("C6", "Ticket modérateur", c6_df, "Écart avec barème des garanties", "Vérifie la cohérence entre le montant remboursé et les taux du barème."),
                    ("C7", "Plafond individuel", c7_df, "Cumul > 7 000 000 FCFA", "Vérifie que le cumul des remboursements ne dépasse pas le plafond individuel."),
                ]

                for code, title, df, short_desc, long_desc in detail_controls:
                    n = len(df)
                    if n > 0:
                        amt = df['Remboursé'].sum() if 'Remboursé' in df.columns else 0

                        with st.expander(f"🔎  {code} — {title}   ·   {n} anomalie{'s' if n > 1 else ''}", expanded=True):
                            if code == "C1" and 'MatriculeA' in df.columns:
                                n_unique = df['MatriculeA'].nunique()
                                col_s1, col_s2, col_s3, col_s4 = st.columns(4)
                                with col_s1: st.metric("Bénéficiaires inconnus", n_unique)
                                with col_s2: st.metric("Lignes impactées", n)
                                with col_s3: st.metric("Montant total", f"{amt:,.0f} FCFA" if amt > 0 else "À quantifier")
                                with col_s4:
                                    pct_all = (n / len(sin_df) * 100) if len(sin_df) > 0 else 0
                                    st.metric("% du total", f"{pct_all:.1f}%")
                                st.markdown(f"**📝 Description :** {long_desc}")
                                st.markdown(f"**⚠️ Motif :** {short_desc}")
                                st.caption(f"Un même assuré absent peut avoir plusieurs prestations — {n_unique} bénéficiaire{'s' if n_unique > 1 else ''} distinct{'s' if n_unique > 1 else ''} pour {n} ligne{'s' if n > 1 else ''}.")
                            else:
                                col_s1, col_s2, col_s3 = st.columns(3)
                                with col_s1: st.metric("Nombre", n)
                                with col_s2: st.metric("Montant total", f"{amt:,.0f} FCFA" if amt > 0 else "À quantifier")
                                with col_s3:
                                    pct_all = (n / len(sin_df) * 100) if len(sin_df) > 0 else 0
                                    st.metric("% du total", f"{pct_all:.1f}%")
                                st.markdown(f"**📝 Description :** {long_desc}")
                                st.markdown(f"**⚠️ Motif :** {short_desc}")

                            cols = [c for c in ['MatriculeA', 'Patient', 'DatedeSoins', 'codeActe', 'Actes', 'Medecin', 'Reclamé', 'Remboursé', 'Rejet_Motifs'] if c in df.columns]
                            if cols:
                                st.dataframe(df[cols].head(50), use_container_width=True, hide_index=True)

                st.markdown('<div class="soft-divider"></div>', unsafe_allow_html=True)
                buffer = io.BytesIO()
                with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
                    rejets_df.to_excel(writer, index=False, sheet_name='Anomalies')
                    c1_df.to_excel(writer, index=False, sheet_name='C1_Existence')
                    c2_df.to_excel(writer, index=False, sheet_name='C2_Validite')
                    c3_df.to_excel(writer, index=False, sheet_name='C3_Doublons')
                    c4_df.to_excel(writer, index=False, sheet_name='C4_15Jours')
                    c5_df.to_excel(writer, index=False, sheet_name='C5_Maternite')
                    c6_df.to_excel(writer, index=False, sheet_name='C6_Bareme')
                    c7_df.to_excel(writer, index=False, sheet_name='C7_Plafond')
                    valid_df.to_excel(writer, index=False, sheet_name='Valides')

                st.download_button("📥  Télécharger le Rapport (Excel)", data=buffer.getvalue(),
                                   file_name=f"Rapport_Audit_{period_str.replace('/','_')}.xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                   type="primary", use_container_width=True)

        except Exception as e:
            st.error(f"❌ Erreur : {str(e)}")
