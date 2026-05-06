import pandas as pd
from engine import data_loader, rules, mapping

class MockUploadedFile:
    def __init__(self, name, path):
        self.name = name
        self.path = path
    def read(self):
        with open(self.path, 'rb') as f:
            return f.read()

print("Loading data...")
prod_file = MockUploadedFile("prod_test.xlsx", "data/prod_test.xlsx")
sin_file = MockUploadedFile("sinistre_test.xlsx", "data/sinistre_test.xlsx")
bar_file = MockUploadedFile("bareme_template.xlsx", "data/bareme_template.xlsx")

# Instead of MockUploadedFile, just strings are accepted by pandas read_excel if it's a path. Let's fix the mock.
def patched_load(file):
    return pd.read_excel(file.path)

data_loader.load_excel_or_csv = patched_load

prod_df = data_loader.load_excel_or_csv(prod_file)
sin_df = data_loader.load_excel_or_csv(sin_file)
bar_df = data_loader.load_excel_or_csv(bar_file)

print("Cleaning data...")
prod_df = data_loader.clean_production(prod_df)
sin_df = data_loader.clean_sinistres(sin_df)
bar_df = data_loader.clean_baremes(bar_df)

print("Applying rules...")
sin_df = mapping.enhance_with_ai_mapping(sin_df)
sin_df = rules.apply_eligibility_checks(prod_df, sin_df)
sin_df = rules.apply_medical_checks(sin_df, prod_df)
sin_df = rules.apply_financial_checks(sin_df, bar_df, prod_df)

print("--- RESULTS ---")
print(sin_df[['Numero', 'MatriculeA', 'codeActe', 'Rejet_Motifs']].to_string())
