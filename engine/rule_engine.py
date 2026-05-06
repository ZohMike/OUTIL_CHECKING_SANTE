import pandas as pd
import numpy as np
from datetime import timedelta


MATERNITY_KEYWORDS = [
    'MAC', 'MACA', 'MACB', 'MACC',
    'HHM', 'HHC',
    'ACCOUCHEMENT', 'MATERNITE', 'MATERNIT', 'GROSSESSE', 'CESARIENNE', 'CESARI', 'ACCOUCH'
]
DAYS_15 = timedelta(days=15)
DAYS_270 = timedelta(days=270)
PLAFOND_INDIVIDUEL = 7_000_000
PLAFOND_FAMILIAL = 10_000_000


def run_all_controls(sinistres_df, prod_df, bareme_df=None):
    """
    Exécute tous les contrôles sans IA.
    """
    if 'Rejet_Motifs' not in sinistres_df.columns:
        sinistres_df['Rejet_Motifs'] = ''
    
    # Précalculer l'historique groupé par matricule
    if 'MatriculeA' in sinistres_df.columns:
        hist_by_matricule = sinistres_df.groupby('MatriculeA')
    else:
        hist_by_matricule = None
    
    for idx, row in sinistres_df.iterrows():
        matricule = str(row.get('MatriculeA', '')).strip()
        motifs = []
        
        # C1 - Existence du bénéficiaire
        if not check_existence(matricule, prod_df):
            motifs.append("C1")
        
        # C2 - Période de validité
        prod_match = get_prod_info(matricule, prod_df)
        if prod_match is not None:
            date_soins = row.get('DatedeSoins')
            if pd.notna(date_soins):
                date_effet = prod_match.get('Date effet') or prod_match.get('Date Effet')
                echeance = prod_match.get('Echéance')
                if not check_validity_period(date_soins, date_effet, echeance):
                    motifs.append("C2")
        
        # C3 - Doublons stricts
        if hist_by_matricule is not None:
            matricule_str = str(matricule)
            if matricule_str in hist_by_matricule.groups:
                hist = hist_by_matricule.get_group(matricule_str)
                if check_strict_duplicate(row, hist, idx):
                    motifs.append("C3")
                
                # C4 - Règle des 15 jours
                if check_15_days_rule(row, hist, idx):
                    motifs.append("C4")
                
                # C7 - Plafond individuel
                cumul = calculate_cumulative_claims(matricule_str, sinistres_df)
                if cumul > PLAFOND_INDIVIDUEL:
                    motifs.append("C7")
        
        # C5 - Carence maternity
        if is_maternity_act(row):
            entry_date = prod_match.get('Entrée') if prod_match is not None else None
            date_soins = row.get('DatedeSoins')
            if pd.notna(entry_date) and pd.notna(date_soins):
                if check_maternity_carence(date_soins, entry_date):
                    motifs.append("C5")
        
        # Appliquer les motifs
        if motifs:
            sinistres_df.loc[idx, 'Rejet_Motifs'] = '; '.join(motifs)
    
    return sinistres_df


def check_existence(matricule, prod_df):
    """C1 - Vérifie que le matricule existe dans No Adhérent."""
    if not matricule or matricule in ['', 'nan', 'None']:
        return True
    
    # Chercher la colonne No Adhérent
    prod_id_col = None
    for col in prod_df.columns:
        if 'no adhés' in col.lower() or 'adherent' in col.lower():
            prod_id_col = col
            break
    
    if prod_id_col is None:
        return True
    
    # Nettoyer
    matricule_clean = str(matricule).strip()
    if matricule_clean.endswith('.0'):
        matricule_clean = matricule_clean[:-2]
    
    prod_df[prod_id_col] = prod_df[prod_id_col].astype(str).str.strip()
    prod_ids = set(prod_df[prod_id_col].unique())
    
    return matricule_clean in prod_ids


def get_prod_info(matricule, prod_df):
    """Retourne les infos du bénéficiaire."""
    if not matricule or matricule in ['', 'nan', 'None']:
        return None
    
    prod_id_col = None
    for col in prod_df.columns:
        if 'no adhés' in col.lower() or 'adherent' in col.lower():
            prod_id_col = col
            break
    
    if prod_id_col is None:
        return None
    
    matricule_clean = str(matricule).strip()
    if matricule_clean.endswith('.0'):
        matricule_clean = matricule_clean[:-2]
    
    matches = prod_df[prod_df[prod_id_col].astype(str).str.strip() == matricule_clean]
    if matches.empty:
        return None
    return matches.iloc[0].to_dict()


def check_validity_period(date_soins, date_effet, echeance):
    """C2 - Vérifie la période de validité."""
    if pd.isna(date_soins):
        return True
    if pd.notna(date_effet) and date_soins < date_effet:
        return False
    if pd.notna(echeance) and date_soins > echeance:
        return False
    return True


def is_maternity_act(row):
    """C5 - Vérifie si acte maternité."""
    code_acte = str(row.get('codeActe', '')).upper()
    libelle = str(row.get('libelle', '')).upper()
    actes = str(row.get('Actes', '')).upper()
    
    text = f"{code_acte} {libelle} {actes}"
    return any(kw in text for kw in MATERNITY_KEYWORDS)


def check_maternity_carence(date_soins, entry_date):
    """C5 - Vérifie carence 270 jours."""
    if pd.isna(date_soins) or pd.isna(entry_date):
        return False
    return (date_soins - entry_date).days < 270


def check_strict_duplicate(row, hist_df, current_idx):
    """C3 - Doublons stricts."""
    if hist_df.empty or len(hist_df) < 2:
        return False
    
    matricule = str(row.get('MatriculeA', '')).strip().lower()
    date_soins = row.get('DatedeSoins')
    code_acte = str(row.get('codeActe', '')).strip().lower()
    medecin = str(row.get('Medecin', '')).strip().lower()
    
    if pd.isna(date_soins) or not code_acte:
        return False
    
    for _, hist_row in hist_df.iterrows():
        if hist_row.name == current_idx:
            continue
        
        hist_mat = str(hist_row.get('MatriculeA', '')).strip().lower()
        hist_date = hist_row.get('DatedeSoins')
        hist_act = str(hist_row.get('codeActe', '')).strip().lower()
        hist_med = str(hist_row.get('Medecin', '')).strip().lower()
        
        if (matricule == hist_mat and
            pd.notna(hist_date) and hist_date == date_soins and
            code_acte == hist_act and
            medecin == hist_med and medecin != ''):
            return True
    return False


def check_15_days_rule(row, hist_df, current_idx):
    """C4 - Règle des 15 jours."""
    if hist_df.empty:
        return False
    
    matricule = str(row.get('MatriculeA', '')).strip().lower()
    date_soins = row.get('DatedeSoins')
    code_acte = str(row.get('codeActe', '')).strip().lower()
    
    if pd.isna(date_soins) or not code_acte:
        return False
    
    for _, hist_row in hist_df.iterrows():
        if hist_row.name == current_idx:
            continue
        
        hist_mat = str(hist_row.get('MatriculeA', '')).strip().lower()
        hist_date = hist_row.get('DatedeSoins')
        hist_act = str(hist_row.get('codeActe', '')).strip().lower()
        
        if (matricule == hist_mat and 
            code_acte == hist_act and 
            pd.notna(hist_date)):
            diff = abs((date_soins - hist_date).days)
            if 0 < diff < 15:
                return True
    return False


def calculate_cumulative_claims(matricule, sinistres_df):
    """C7 - Calcule le cumul des montants."""
    if 'MatriculeA' not in sinistres_df.columns:
        return 0
    
    mask = sinistres_df['MatriculeA'].astype(str).str.strip() == matricule
    subset = sinistres_df[mask]
    
    if 'Remboursé' in subset.columns:
        return subset['Remboursé'].sum()
    elif 'Reclamé' in subset.columns:
        return subset['Reclamé'].sum()
    return 0
