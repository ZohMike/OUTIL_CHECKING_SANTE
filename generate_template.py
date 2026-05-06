import pandas as pd
import os

def generate():
    os.makedirs('data', exist_ok=True)
    
    # Template Production (LISTE DES ASSURES WAVE)
    prod_cols = [
        'LSITING', 'No Client', 'Souscripteur', 'Intermediaire', 
        'Id Police', 'No Police', 'Libelle Police', 'Id College', 
        'college', 'Date Effet', 'Echéance', 'No Adhérent', 
        'Adhérent', 'No Bénéficiaire', 'Nom', 'Prénoms', 
        'Lien Parenté', 'Sexe', 'Naissance', 'Tél Portable', 
        'Entrée', 'Date effet', ' PRIME NETTE ANNUELLE ', 
        ' PRIME NETTE PERIODIQUE ', ' SUPRIME ', 
        ' PRIME NETTE TOTALE ', ' ACCESSOIRE ', ' TAXES ', 
        ' PRIME DECES ', ' PRIME TTC '
    ]
    df_prod = pd.DataFrame(columns=prod_cols)
    df_prod.to_excel('data/template_production.xlsx', index=False)
    print("✅ Template Production: data/template_production.xlsx")
    
    # Template Sinistres (Prestations)
    sin_cols = [
        'DateCloture', 'Numero', 'CodGar', 'Garant', 'Souscripteur', 
        'idPolice', 'Police', 'codeCollege', 'College', 'MatriculeP', 
        'Matric', 'SouscP', 'Patient', 'Statut', 'dateNaissance', 
        'sexe', 'MatriculeA', 'Matric2', 'SouscP3', 'Assure', 
        'localitecentreExecutant', 'centreExecutant', 
        'LocalitecentrePrescripteur', 'centrePrescripteur', 'libelle', 
        'NPrestations', 'codeActe', 'Actes', 'Medecin', 
        'dateConsultation', 'DatedeSoins', 'CodeTypeAffection', 
        'TypeAffection', 'codeAffection', 'TypePrestation', 
        'Reclamé', 'tm', 'MontantExclus', 'depassement', 
        'Remboursé', 'partPatient'
    ]
    df_sin = pd.DataFrame(columns=sin_cols)
    df_sin.to_excel('data/template_sinistres.xlsx', index=False)
    print("✅ Template Sinistres: data/template_sinistres.xlsx")
    
    # Template Barème
    bareme_cols = ['Catégorie', 'Acte / Garantie', 'Taux de couverture', 'Plafond Valeur', 'Unité Plafond']
    df_bareme = pd.DataFrame(columns=bareme_cols)
    df_bareme.to_excel('data/bareme_template.xlsx', index=False)
    print("✅ Template Barème: data/bareme_template.xlsx")

if __name__ == '__main__':
    generate()
