import pandas as pd
import difflib
import re
import os

# Configuration
STATS_FILE = 'source/stats.csv'
PRICELIST_FILE = 'output/pricelist.csv'
OUTPUT_FILE = 'output/matched_pricelist.csv'

DOCTORS = ['Pilka', 'Tomecka', 'Molitor', 'Oyur', 'Özdemir', 'Yaman']

def normalize_name(name):
    if not isinstance(name, str):
        return ""
    # Remove brand marks and special chars
    name = re.sub(r'[®™*]', '', name)
    # Remove everything in parentheses
    name = re.sub(r'\(.*?\)', '', name)
    # Remove common descriptive phrases that differ between files
    noise_phrases = [
        r'lebenslange produktgarantie',
        r'niedrig bis hohes profil',
        r'fein-mikrotexturierte implantatoberfläche',
        r'mesmo®sensitive - beschichtung',
        r'mesmo® sensitive',
        r'mesmo',
        r'besonderer aufbereitung des eigenfettes',
        r'konzentration und',
        r'reinigung &',
        r'bis 400ml',
        r'bis 500ml',
        r'ab 400ml'
    ]
    for phrase in noise_phrases:
        name = re.sub(phrase, '', name, flags=re.IGNORECASE)
        
    # Standardize common terms
    name = name.replace('vergrösserung', 'vergrößerung')
    
    # Remove other non-alphanumeric (except German chars) and replace with space
    name = re.sub(r'[^a-zA-Z0-9äöüÄÖÜß]', ' ', name)
    
    # Normalize spaces
    name = re.sub(r'\s+', ' ', name).strip()
    return name.lower()

def safe_float(val):
    if pd.isna(val) or val == '':
        return None
    try:
        # Handle string numbers with possible dots as thousand separators or comma as decimal
        if isinstance(val, str):
            val = val.replace('.', '').replace(',', '.')
        return float(val)
    except:
        return None

def calculate_price_similarity(row_stats, row_price):
    matched_doctors = 0
    total_doctors_with_prices = 0
    
    match_score = 0
    
    for doc in DOCTORS:
        old_p = safe_float(row_stats.get(doc))
        new_p = safe_float(row_price.get(doc))
        
        if old_p is not None and new_p is not None:
            total_doctors_with_prices += 1
            if abs(old_p - new_p) < 0.01: # Exact match
                match_score += 1
                matched_doctors += 1
            elif abs(old_p - new_p) / max(old_p, 1) < 0.15: # within 15%
                match_score += 0.5
                matched_doctors += 1
        elif old_p is not None or new_p is not None:
            # penalize mismatch in availability of prices
            total_doctors_with_prices += 0.2
            
    if total_doctors_with_prices == 0:
        return 0
    
    # Require at least 2 doctors to match or have similar prices to be considered a "Price Match"
    if matched_doctors < 2 and total_doctors_with_prices > 1:
        return 0
        
    return match_score / total_doctors_with_prices

def main():
    print(f"Loading {STATS_FILE}...")
    df_stats = pd.read_csv(STATS_FILE, sep=';')
    
    print(f"Loading {PRICELIST_FILE}...")
    df_price = pd.read_csv(PRICELIST_FILE, sep=';')
    
    # Pre-process names once
    df_stats['norm_name'] = df_stats['operationName'].apply(normalize_name)
    df_price['norm_name'] = df_price['operation'].apply(normalize_name)
    
    # Pre-calculate unique normalized names in stats for faster lookups
    unique_stats_names = df_stats['norm_name'].unique().tolist()
    
    results = []
    
    print("Processing operations...")
    for idx, row_p in df_price.iterrows():
        new_name = row_p['operation']
        norm_new_name = row_p['norm_name']
        
        best_match = None
        best_score = -1
        reason = ""
        
        # 1. Try Exact Match
        exact_matches = df_stats[df_stats['norm_name'] == norm_new_name]
        if not exact_matches.empty:
            match = exact_matches.sort_values(by='cnt', ascending=False).iloc[0]
            best_match = match
            best_score = 100
            reason = "Identyczna nazwa"
        else:
            # 2. Try Fuzzy Match (Reduced n to speed up)
            matches = difflib.get_close_matches(norm_new_name, unique_stats_names, n=5, cutoff=0.3)
            if matches:
                candidates = []
                for m_name in matches:
                    m_rows = df_stats[df_stats['norm_name'] == m_name]
                    name_sim = difflib.SequenceMatcher(None, norm_new_name, m_name).ratio()
                    
                    for _, m_row in m_rows.iterrows():
                        price_sim = calculate_price_similarity(m_row, row_p)
                        combined_score = (name_sim * 0.6) + (price_sim * 0.4)
                        candidates.append((m_row, combined_score, name_sim, price_sim))
                
                if candidates:
                    candidates.sort(key=lambda x: (x[1], x[2]), reverse=True)
                    best_match, score, n_sim, p_sim = candidates[0]
                    
                    if score > 0.4:
                        best_score = int(score * 100)
                        reason = f"Podobna nazwa ({int(n_sim*100)}%)"
                        if p_sim > 0.7:
                            reason += " + Zgodność cen"
                        elif p_sim > 0.1:
                            reason += " + Podobne ceny"
                    else:
                        best_match = None

        if best_match is None:
            # 3. Only if no name match, try very strict price match BUT with some name overlap
            # (e.g. at least one common word or > 20% similarity)
            price_candidates = []
            for _, s_row in df_stats.iterrows():
                p_sim = calculate_price_similarity(s_row, row_p)
                n_sim = difflib.SequenceMatcher(None, norm_new_name, s_row['norm_name']).ratio()
                
                if p_sim >= 0.8 and n_sim > 0.3:
                    price_candidates.append((s_row, p_sim, n_sim))
            
            if price_candidates:
                price_candidates.sort(key=lambda x: x[1], reverse=True)
                best_match, p_sim, n_sim = price_candidates[0]
                best_score = int(p_sim * 70 + n_sim * 20)
                reason = "Dopasowanie po cenach (przy niskim podobieństwie nazw)"

        # Prepare result row
        res_row = {
            'Nowa Nazwa': new_name,
            'Sugerowane ID z bazy': best_match['operationId'] if best_match is not None else "",
            'Stara Nazwa': best_match['operationName'] if best_match is not None else "",
            'Confidence Score': best_score if best_match is not None else 0,
            'Powód': reason if best_match is not None else "Brak dopasowania"
        }
        
        # Add side-by-side prices
        for doc in DOCTORS:
            old_val = best_match.get(doc) if best_match is not None else ""
            new_val = row_p.get(doc)
            res_row[f'{doc}_Stara'] = old_val
            res_row[f'{doc}_Nowa'] = new_val
            
        results.append(res_row)

    # Save to CSV
    df_results = pd.DataFrame(results)
    df_results.to_csv(OUTPUT_FILE, index=False, sep=';')
    print(f"Results saved to {OUTPUT_FILE}")

if __name__ == "__main__":
    main()
