import pandas as pd

def load_excel_or_csv(uploaded_file):
    """Load Excel or CSV file."""
    if uploaded_file.name.endswith('.csv'):
        return pd.read_csv(uploaded_file)
    else:
        return pd.read_excel(uploaded_file)


def clean_production(df):
    """Clean Production data (LISTE DES ASSURES WAVE)."""
    # Date columns
    date_cols = ['Entrée', 'Date Effet', 'Date effet', 'Echéance', 'Naissance']
    for col in date_cols:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors='coerce', dayfirst=True)
    
    # Standardize ID column - No Adhérent
    if 'No Adhérent' in df.columns:
        df['No Adhérent'] = df['No Adhérent'].astype(str).str.strip()
        df['No Adhérent'] = df['No Adhérent'].str.replace(r'\.0$', '', regex=True)
        df['No Adhérent'] = df['No Adhérent'].replace('nan', '')
    
    return df


def clean_sinistres(df):
    """Clean Sinistres data (Prestations).
    Colonnes attendues (dans l'ordre) :
    DateCloture, Numero, CodGar, Garant, Souscripteur, idPolice, Police, codeCollege, College,
    MatriculeP, Matric, SouscP, Patient, Statut, dateNaissance, sexe, MatriculeA, Matric2, SouscP3,
    Assure, localitecentreExecutant, centreExecutant, LocalitecentrePrescripteur, centrePrescripteur,
    libelle, NPrestations, codeActe, Actes, Medecin, dateConsultation, DatedeSoins, CodeTypeAffection,
    TypeAffection, codeAffection, TypePrestation, Reclamé, tm, MontantExclus, depassement, Remboursé,
    partPatient
    """
    # Date columns
    date_cols = ['DatedeSoins', 'dateConsultation', 'DateCloture', 'dateNaissance']
    for col in date_cols:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors='coerce', dayfirst=True)

    # Numeric columns (montants)
    num_cols = ['Reclamé', 'Remboursé', 'tm', 'depassement', 'MontantExclus', 'partPatient']
    for col in num_cols:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)

    # Colonnes ID / texte (éviter l'affichage "1234.0")
    id_text_cols = [
        'Numero', 'NPrestations', 'MatriculeP', 'MatriculeA', 'Matric', 'Matric2',
        'SouscP', 'SouscP3', 'idPolice', 'codeCollege', 'codeActe',
        'CodeTypeAffection', 'codeAffection', 'CodGar',
    ]
    for col in id_text_cols:
        if col in df.columns:
            df[col] = df[col].astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
            df[col] = df[col].replace('nan', '')

    return df


def clean_baremes(df):
    """Clean Barèmes data."""
    if 'Taux de couverture' in df.columns:
        if df['Taux de couverture'].dtype == object:
            df['Taux de couverture'] = df['Taux de couverture'].astype(str).str.replace('%', '', regex=False)
            df['Taux de couverture'] = pd.to_numeric(df['Taux de couverture'], errors='coerce') / 100.0
    return df
