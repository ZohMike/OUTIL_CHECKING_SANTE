import pandas as pd
import numpy as np
import os

def generate():
    os.makedirs('data', exist_ok=True)
    
    # Prod Data
    prod_data = {
        'No Police': ['POL001']*5,
        'No Adhérent': ['ADH001', 'ADH001', 'ADH002', 'ADH003', 'ADH004'],
        'No Bénéficiaire': ['BEN001', 'BEN002', 'BEN003', 'BEN004', 'BEN005'],
        'Nom': ['Doe', 'Doe', 'Smith', 'Johnson', 'Williams'],
        'Prénoms': ['John', 'Jane', 'Alice', 'Bob', 'Charlie'],
        'Sexe': ['M', 'F', 'F', 'M', 'M'],
        'Naissance': ['1980-01-01', '1985-05-15', '1990-10-20', '1975-03-10', '2000-12-05'],
        'Lien Parenté': ['Titulaire', 'Conjoint', 'Titulaire', 'Titulaire', 'Titulaire'],
        'college': ['Cadre', 'Cadre', 'Employe', 'Cadre', 'Ouvrier'],
        'Entrée': ['2023-01-01', '2023-01-01', '2024-01-01', '2022-01-01', '2024-02-01'],
        'Date effet': ['2024-01-01', '2024-01-01', '2024-01-01', '2024-01-01', '2024-01-01'],
        'Echéance': ['2024-12-31', '2024-12-31', '2024-12-31', '2024-12-31', '2024-12-31'],
        'PRIME NETTE TOTALE': [50000, 50000, 40000, 60000, 30000],
        'PRIME TTC': [55000, 55000, 44000, 66000, 33000]
    }
    prod_df = pd.DataFrame(prod_data)
    prod_df.to_excel('data/template_production.xlsx', index=False)
    
    # Sinistre Data
    sinistres_data = {
        'Numero': ['SIN001', 'SIN002', 'SIN003', 'SIN004', 'SIN005', 'SIN006'],
        'MatriculeA': ['BEN001', 'BEN001', 'BEN999', 'BEN002', 'BEN002', 'BEN003'], 
        'DatedeSoins': ['2024-02-15', '2024-02-20', '2024-03-01', '2024-04-10', '2024-04-10', '2023-12-01'], 
        'dateConsultation': ['2024-02-15', '2024-02-20', '2024-03-01', '2024-04-10', '2024-04-10', '2023-12-01'],
        'DateCloture': ['2024-03-01', '2024-03-05', '2024-03-15', '2024-04-20', '2024-04-20', '2024-01-10'],
        'Medecin': ['Dr. House', 'Dr. House', 'Dr. Strange', 'Dr. Quinn', 'Dr. Quinn', 'Dr. Who'],
        'centreExecutant': ['Clinique A', 'Clinique A', 'Hopital B', 'Cabinet C', 'Cabinet C', 'Clinique D'],
        'centrePrescripteur': ['Clinique A', 'Clinique A', 'Hopital B', 'Cabinet C', 'Cabinet C', 'Clinique D'],
        'codeActe': ['ACT1', 'ACT1', 'ACT2', 'ACT3', 'ACT3', 'ACT4'],
        'Actes': ['Consultation', 'Consultation', 'Extraction', 'Accouchement', 'Accouchement', 'Lunettes'],
        'libelle': ['Consultation generaliste', 'Consultation specialiste cardio', 'Extraction dentaire', 'Accouchement', 'Accouchement', 'Lunettes de vue'],
        'TypePrestation': ['Consultation Spécialiste', 'Consultation Spécialiste', 'Dentisterie', 'Maternité', 'Maternité', 'Optique'],
        'Reclamé': [15000, 15000, 20000, 500000, 500000, 100000],
        'Remboursé': [12000, 12000, 14000, 400000, 400000, 100000],
        'tm': [3000, 3000, 6000, 100000, 100000, 0],
        'depassement': [0, 0, 0, 0, 0, 0],
        'MontantExclus': [0, 0, 0, 0, 0, 0],
        'partPatient': [0, 0, 0, 0, 0, 0]
    }
    sin_df = pd.DataFrame(sinistres_data)
    sin_df.to_excel('data/template_sinistres.xlsx', index=False)
    
    print("Test data generated in data/")

if __name__ == '__main__':
    generate()
