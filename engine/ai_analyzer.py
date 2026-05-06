import json
import time
import pandas as pd
import litellm
import base64
from concurrent.futures import ThreadPoolExecutor, as_completed

BATCH_SIZE = 30
MAX_WORKERS = 10
MAX_RETRIES = 1

SINISTRE_COLS = ['MatriculeA', 'Patient', 'DatedeSoins', 'codeActe', 'Actes', 'Medecin', 'Reclamé', 'Remboursé']
HIST_COLS = ['DatedeSoins', 'codeActe', 'Medecin', 'Remboursé']
PROD_COLS = ['Entrée', 'Echéance']


def get_default_system_prompt():
    return """RÔLE: Auditeur expert remboursements assurance santé CIMA. Analyse un LOT de prestations.

DONNÉES: RÉFÉRENTIEL par MatriculeA (production, cumul_remboursé, historique avec _rid). PRESTATIONS à évaluer avec _idx et _rid.

CONTRÔLES à appliquer à CHAQUE prestation:
C1-Existence: MatriculeA doit avoir production!="ABSENT". Un même assuré peut avoir PLUSIEURS prestations → si son MatriculeA est ABSENT, TOUTES ses lignes doivent être REJETE C1 sans exception.
C2-Validité: DatedeSoins entre Entrée et Echéance. Hors période→REJETE C2. Ignorer si C1 échoué.
C3-Doublon: (MatriculeA+DatedeSoins+codeActe+Medecin) identique dans historique/lot. Ignorer même _rid. →REJETE C3.
C4-15jours: Même MatriculeA+codeActe, intervalle>0 et <15j dans historique/lot. Ignorer même _rid. →REJETE C4.
C5-Maternité: codeActe/Actes contient MAC/MACA/MACB/MACC/HHM/HHC/ACCOUCHEMENT/CESARIENNE/GROSSESSE/MATERNITE ET (DatedeSoins-Entrée)<270j →REJETE C5.
C6-Barème: Si barème fourni, vérifier cohérence remboursement vs taux. Écart significatif→REJETE C6. Sans barème→ignorer.
C7-Plafond: cumul_remboursé>7000000 FCFA →REJETE C7.

SORTIE: UNIQUEMENT un tableau JSON, un objet par prestation:
[{"_idx":0,"status":"VALIDE","motifs":[]},{"_idx":1,"status":"REJETE","motifs":["C1","C3"]}]
Rien d'autre."""


def _build_file_stats(df, file_label):
    """Build compact stats dict for a dataframe to send to the AI."""
    stats = {
        'fichier': file_label,
        'lignes': len(df),
        'colonnes': len(df.columns),
        'noms_colonnes': list(df.columns),
    }

    nulls = df.isnull().sum()
    non_zero_nulls = nulls[nulls > 0].to_dict()
    if non_zero_nulls:
        stats['valeurs_manquantes'] = non_zero_nulls

    num_cols = df.select_dtypes(include='number').columns.tolist()
    if num_cols:
        num_summary = {}
        for c in num_cols:
            s = df[c].dropna()
            if len(s) > 0:
                num_summary[c] = {
                    'somme': round(float(s.sum()), 2),
                    'moyenne': round(float(s.mean()), 2),
                    'min': round(float(s.min()), 2),
                    'max': round(float(s.max()), 2),
                }
        if num_summary:
            stats['colonnes_numeriques'] = num_summary

    date_cols = df.select_dtypes(include='datetime').columns.tolist()
    if date_cols:
        date_summary = {}
        for c in date_cols:
            s = df[c].dropna()
            if len(s) > 0:
                date_summary[c] = {
                    'min': str(s.min().date()),
                    'max': str(s.max().date()),
                }
        if date_summary:
            stats['colonnes_dates'] = date_summary

    cat_cols = df.select_dtypes(include='object').columns.tolist()[:8]
    if cat_cols:
        cat_summary = {}
        for c in cat_cols:
            s = df[c].dropna()
            n_unique = s.nunique()
            top = s.value_counts().head(5).to_dict()
            cat_summary[c] = {'uniques': n_unique, 'top_5': top}
        stats['colonnes_texte'] = cat_summary

    return stats


def describe_files(sinistres_df, prod_df, bareme_df, api_key, model_name, api_base=None):
    """AI-powered descriptive analysis of uploaded files. Returns markdown text."""
    sin_stats = _build_file_stats(sinistres_df, "Sinistres (Prestations remboursées)")
    prod_stats = _build_file_stats(prod_df, "Production (Assurés enrôlés)")
    bareme_stats = None
    if bareme_df is not None:
        bareme_stats = _build_file_stats(bareme_df, "Barème des garanties")

    data_payload = {
        'sinistres': sin_stats,
        'production': prod_stats,
    }
    if bareme_stats:
        data_payload['bareme'] = bareme_stats

    system = (
        "Tu es un data analyst expert en assurance santé. "
        "On te fournit les statistiques de fichiers d'audit. "
        "Produis une analyse descriptive STRUCTURÉE en markdown avec :\n"
        "1. **Vue d'ensemble** : nombre de lignes, colonnes, période couverte\n"
        "2. **Chiffres clés** : montants totaux (Réclamé, Remboursé), nombre d'assurés uniques, "
        "nombre de prestations, taux de remboursement moyen\n"
        "3. **Qualité des données** : valeurs manquantes, anomalies évidentes\n"
        "4. **Distribution** : top actes, top médecins, répartition par type\n"
        "5. **Observations** : points d'attention pour l'audit\n\n"
        "Sois concis, factuel, et utilise des chiffres. "
        "Formate bien avec des titres, listes et gras. Réponds en français."
    )

    user_msg = json.dumps(data_payload, ensure_ascii=False, default=str)

    resp = litellm.completion(
        model=model_name,
        messages=[
            {"role": "system", "content": system},
            {"role": "user", "content": user_msg},
        ],
        temperature=0.2,
        api_key=api_key,
        api_base=api_base if api_base else None,
        max_tokens=2000,
    )
    return resp.choices[0].message.content.strip()


def extract_bareme_content(bareme_file):
    name = bareme_file.name.lower()
    if name.endswith(('.xlsx', '.xls', '.csv')):
        from engine import data_loader
        bar_df = data_loader.load_excel_or_csv(bareme_file)
        bar_df = data_loader.clean_baremes(bar_df)
        return {"type": "text", "data": json.dumps(bar_df.to_dict(orient="records"), ensure_ascii=False)}
    bytes_data = bareme_file.getvalue()
    if name.endswith('.pdf'):
        try:
            import fitz
            doc = fitz.open(stream=bytes_data, filetype="pdf")
            return {"type": "text", "data": "".join(p.get_text() for p in doc)}
        except Exception:
            return {"type": "text", "data": "PDF - Extraction non disponible"}
    if name.endswith(('.png', '.jpg', '.jpeg')):
        b64 = base64.b64encode(bytes_data).decode('utf-8')
        mime = "image/png" if name.endswith('.png') else "image/jpeg"
        return {"type": "image", "data": f"data:{mime};base64,{b64}"}
    return {"type": "text", "data": str(bytes_data)}


def _prepare_lookups(sinistres_df, prod_df):
    """Build production, history, and cumul lookups using vectorized ops."""
    prod_id_col = None
    for col in prod_df.columns:
        cl = col.lower().strip()
        if 'adhérent' in cl or 'adherent' in cl or 'bénéficiaire' in cl:
            prod_id_col = col
            break

    if prod_id_col:
        prod_df['_clean_id'] = (
            prod_df[prod_id_col].astype(str).str.strip()
            .str.replace(r'\.0$', '', regex=True)
        )

    sinistres_df['_clean_matricule'] = (
        sinistres_df['MatriculeA'].astype(str).str.strip()
        .str.replace(r'\.0$', '', regex=True)
    )

    # Production lookup
    prod_lookup = {}
    if prod_id_col:
        pcols = [c for c in PROD_COLS if c in prod_df.columns]
        for _, row in prod_df.iterrows():
            m = row['_clean_id']
            if m and m not in ('nan', '', 'None'):
                prod_lookup[m] = {c: str(row[c]) for c in pcols}

    # Cumul
    cumul_map = {}
    if 'Remboursé' in sinistres_df.columns:
        cumul_map = sinistres_df.groupby('_clean_matricule')['Remboursé'].sum().to_dict()

    # History via groupby
    hcols = [c for c in HIST_COLS if c in sinistres_df.columns]
    tmp = sinistres_df[['_clean_matricule'] + hcols].copy()
    tmp['_rid'] = tmp.index
    hist_lookup = {}
    for m, grp in tmp.groupby('_clean_matricule'):
        if m and m not in ('nan', '', 'None'):
            recs = grp.drop(columns=['_clean_matricule']).to_dict(orient='records')
            hist_lookup[m] = [{k: str(v) for k, v in r.items()} for r in recs]

    return prod_lookup, hist_lookup, cumul_map


def _build_batch_message(batch_indices, sinistres_df, prod_lookup, hist_lookup, cumul_map):
    """Build compact user message for one batch. Claims pre-sorted by patient."""
    ccols = [c for c in SINISTRE_COLS if c in sinistres_df.columns]
    claims = []
    matricules = set()

    for i, idx in enumerate(batch_indices):
        row = sinistres_df.loc[idx]
        m = row['_clean_matricule']
        matricules.add(m)
        claim = {'_idx': i, '_rid': int(idx)}
        for c in ccols:
            claim[c] = str(row[c])
        claims.append(claim)

    ref = {}
    for m in matricules:
        if m and m not in ('nan', '', 'None'):
            ref[m] = {
                'production': prod_lookup.get(m, 'ABSENT'),
                'cumul_remboursé': round(cumul_map.get(m, 0)),
                'historique': hist_lookup.get(m, []),
            }

    return (
        f"REF:\n{json.dumps(ref, ensure_ascii=False)}\n"
        f"EVAL({len(claims)}):\n{json.dumps(claims, ensure_ascii=False)}"
    )


def _call_ai_with_retry(user_msg, system_prompt, model_name, api_key, api_base):
    """Call LLM with automatic retry on failure."""
    last_err = None
    for attempt in range(MAX_RETRIES + 1):
        try:
            resp = litellm.completion(
                model=model_name,
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_msg},
                ],
                temperature=0.0,
                api_key=api_key,
                api_base=api_base if api_base else None,
                max_tokens=3000,
            )
            return resp.choices[0].message.content.strip()
        except Exception as e:
            last_err = e
            if attempt < MAX_RETRIES:
                time.sleep(1)
    raise last_err


def _parse_response(text):
    """Parse AI response into list of result dicts with robust fallback."""
    cleaned = text.strip()
    if cleaned.startswith("```json"):
        cleaned = cleaned.split("```json", 1)[1].rsplit("```", 1)[0].strip()
    elif cleaned.startswith("```"):
        cleaned = cleaned.split("```", 1)[1].rsplit("```", 1)[0].strip()

    try:
        parsed = json.loads(cleaned)
    except json.JSONDecodeError:
        start = cleaned.find('[')
        end = cleaned.rfind(']')
        if start != -1 and end != -1:
            parsed = json.loads(cleaned[start:end + 1])
        else:
            raise

    if isinstance(parsed, list):
        return parsed
    if isinstance(parsed, dict):
        return [parsed]
    return []


def analyze_all_claims(sinistres_df, prod_df, bareme_file, api_key, model_name,
                       user_system_prompt, custom_prompt, progress_bar, api_base=None):
    """Analyze all claims: batch + parallel + retry + smart grouping."""
    if 'Rejet_Motifs' not in sinistres_df.columns:
        sinistres_df['Rejet_Motifs'] = ''

    # System prompt
    parts = [user_system_prompt]
    if custom_prompt:
        parts.append(f"\nINSTRUCTIONS PRIORITAIRES:\n{custom_prompt}")
    if bareme_file:
        bc = extract_bareme_content(bareme_file)
        parts.append(f"\nBARÈME:\n{bc['data']}")
    system_prompt = '\n'.join(parts)

    # Lookups
    prod_lookup, hist_lookup, cumul_map = _prepare_lookups(sinistres_df, prod_df)

    # Valid indices, sorted by MatriculeA for smart batching
    valid_mask = ~sinistres_df['_clean_matricule'].isin(['nan', '', 'None'])
    valid_df = sinistres_df.loc[valid_mask].copy()
    valid_df['_sort_key'] = valid_df['_clean_matricule']
    sorted_indices = valid_df.sort_values('_sort_key').index.tolist()

    if not sorted_indices:
        sinistres_df.drop(columns=['_clean_matricule'], inplace=True, errors='ignore')
        return sinistres_df

    # Build batches (consecutive patients grouped together)
    batches = [sorted_indices[i:i + BATCH_SIZE] for i in range(0, len(sorted_indices), BATCH_SIZE)]
    total_batches = len(batches)

    # Pre-build messages
    payloads = []
    for b in batches:
        msg = _build_batch_message(b, sinistres_df, prod_lookup, hist_lookup, cumul_map)
        payloads.append((b, msg))

    # Parallel execution with retry
    completed = 0
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
        futures = {
            pool.submit(_call_ai_with_retry, msg, system_prompt, model_name, api_key, api_base): idx_list
            for idx_list, msg in payloads
        }

        for future in as_completed(futures):
            idx_list = futures[future]
            completed += 1

            try:
                raw = future.result()
                results = _parse_response(raw)
                for res in results:
                    pos = res.get('_idx', -1)
                    if 0 <= pos < len(idx_list):
                        orig_idx = idx_list[pos]
                        if res.get('status') == 'REJETE':
                            motifs = res.get('motifs', [])
                            sinistres_df.loc[orig_idx, 'Rejet_Motifs'] = (
                                '; '.join(motifs) if motifs else 'REJETE'
                            )
            except Exception as e:
                err = f"ERREUR: {str(e)[:120]}"
                for idx in idx_list:
                    sinistres_df.loc[idx, 'Rejet_Motifs'] = err

            if progress_bar:
                progress_bar.progress(completed / total_batches)

    sinistres_df.drop(columns=['_clean_matricule', '_sort_key'], inplace=True, errors='ignore')
    return sinistres_df
