from flask import Flask, request, jsonify, render_template
from flask_cors import CORS
import pandas as pd
import os
import re

app = Flask(__name__)
CORS(app, resources={r"/api/*": {"origins": "*", "methods": ["GET", "POST", "OPTIONS"], "allow_headers": ["Content-Type"]}})

# --- Configuração ---
# Try renamed file first (for Cloud Run), then original
import os
FILE_PATH = 'licencas_data.xlsx' if os.path.exists('licencas_data.xlsx') else 'One Big Media - Filmes Youtube (3).xlsx'

# Cache do DataFrame
_df_cache = None

def load_data():
    """Carrega a planilha Excel (com cache)."""
    global _df_cache
    if _df_cache is not None:
        return _df_cache
    
    if not os.path.exists(FILE_PATH):
        print(f"ERRO: Arquivo não encontrado: {FILE_PATH}")
        return None
    
    try:
        _df_cache = pd.read_excel(FILE_PATH, header=None)
        return _df_cache
    except Exception as e:
        print(f"ERRO ao ler o arquivo: {e}")
        return None

def format_date(date_val):
    """Formata a data ou retorna texto padrão se nula."""
    if pd.isnull(date_val):
        return "Licença tempo indefinido"
    try:
        return pd.to_datetime(date_val).strftime('%d/%m/%Y')
    except:
        return str(date_val)

def extract_words(text):
    """Extrai palavras significativas de um texto, removendo anos e caracteres especiais."""
    # Remove anos entre parênteses como (2019)
    text = re.sub(r'\(\d{4}\)', '', text)
    # Remove caracteres especiais e divide em palavras
    words = re.findall(r'[a-zA-ZÀ-ÿ]+', text.lower())
    # Filtra palavras muito curtas (artigos, preposições)
    return [w for w in words if len(w) > 2]

def search_single_movie(df, query, cols_to_search, start_row):
    """
    Busca um único filme com correspondência exata e aproximada.
    Retorna: (status, result_data)
    status: 'exact', 'approximate', 'insufficient', 'not_found'
    """
    query_clean = query.strip().lower()
    query_words = set(extract_words(query))
    
    if not query_clean:
        return 'not_found', None
    
    best_match = None
    best_match_count = 0
    best_is_complete = False
    
    for index, row in df.iterrows():
        if index < start_row:
            continue
        
        # Coleta valores das colunas de busca
        cell_values = []
        for col_idx in cols_to_search:
            val = str(row[col_idx]).lower() if pd.notnull(row[col_idx]) else ""
            cell_values.append(val)
        
        vendor_id = str(row[0]) if pd.notnull(row[0]) else ""
        title = row[1] if pd.notnull(row[1]) else (
            row[2] if pd.notnull(row[2]) else row[3]
        )
        title_str = str(title) if pd.notnull(title) else ""
        
        result_data = {
            'vendorId': vendor_id,
            'title': title_str,
            'expireBr': format_date(row[6]),
            'expireMx': format_date(row[7])
        }
        
        # Verifica correspondência exata (query inteira está em alguma célula)
        for col_idx, cell_val in enumerate(cell_values):
            if query_clean in cell_val:
                # Retorna o título da coluna que teve match (exceto VendorID na coluna A)
                if col_idx == 0:  # VendorID match - usa título padrão
                    pass
                else:
                    result_data['title'] = str(row[cols_to_search[col_idx]]) if pd.notnull(row[cols_to_search[col_idx]]) else title_str
                return 'exact', result_data
        
        # Verifica correspondência aproximada - verifica CADA COLUNA individualmente
        # Não combina todas as colunas, pois isso misturaria VendorID e títulos em diferentes idiomas
        best_column_match = None
        best_column_words = 0
        best_column_complete = False
        best_matched_col_idx = -1
        
        for col_idx, cell_val in enumerate(cell_values):
            col_words = set(extract_words(cell_val))
            if not col_words:
                continue
            
            # Pula VendorID (coluna A) para match aproximado
            if col_idx == 0:
                continue
            
            # Conta quantas palavras desta COLUNA estão na BUSCA
            col_words_in_query = len(col_words & query_words)
            
            # Verifica se 100% das palavras desta coluna estão na busca
            is_col_complete = (col_words_in_query == len(col_words))
            
            # Apenas considera se pelo menos 2 palavras em comum
            if col_words_in_query >= 2:
                if is_col_complete:
                    # Match completo para esta coluna
                    if col_words_in_query > best_column_words or not best_column_complete:
                        best_column_words = col_words_in_query
                        best_column_complete = True
                        best_matched_col_idx = col_idx
                        best_column_match = {
                            'words': col_words_in_query,
                            'total': len(col_words),
                            'complete': True
                        }
                elif not best_column_complete and col_words_in_query > best_column_words:
                    # Match parcial para esta coluna (melhor do que nada)
                    best_column_words = col_words_in_query
                    best_matched_col_idx = col_idx
                    best_column_match = {
                        'words': col_words_in_query,
                        'total': len(col_words),
                        'complete': False
                    }
        
        # Se encontrou match em alguma coluna
        if best_column_match:
            # Usa o título da coluna que teve o melhor match
            matched_title = str(row[cols_to_search[best_matched_col_idx]]) if pd.notnull(row[cols_to_search[best_matched_col_idx]]) else title_str
            
            if best_column_match['complete']:
                # Match completo - todas as palavras de uma coluna estão na busca
                if best_column_words > best_match_count or not best_is_complete:
                    best_match_count = best_column_words
                    best_is_complete = True
                    best_match = result_data.copy()
                    best_match['title'] = matched_title
                    best_match['matchRatio'] = 100
                    best_match['matchedWords'] = best_column_words
            elif not best_is_complete:
                # Match parcial
                if best_column_words > best_match_count:
                    best_match_count = best_column_words
                    best_match = result_data.copy()
                    best_match['title'] = matched_title
                    match_pct = round((best_column_match['words'] / best_column_match['total']) * 100)
                    best_match['matchRatio'] = match_pct
                    best_match['matchedWords'] = best_column_words
                    best_match['note'] = 'Palavras insuficientes'
    
    if best_match:
        if best_is_complete:
            return 'approximate', best_match
        else:
            return 'insufficient', best_match
    
    return 'not_found', None

def search_batch(df, queries):
    """
    Busca múltiplos filmes de uma vez.
    Retorna lista de resultados com status para cada query.
    """
    cols_to_search = [0, 1, 2, 3]
    start_row = 1
    
    results = []
    for query in queries:
        query = query.strip()
        if not query:
            continue
        
        status, data = search_single_movie(df, query, cols_to_search, start_row)
        
        result = {
            'query': query,
            'status': status
        }
        
        if data:
            result['data'] = data
        
        results.append(result)
    
    return results

def search_movies_with_approximate(df, query):
    """
    Busca filmes com correspondência exata e aproximada.
    Retorna: (exact_results, approximate_results)
    """
    exact_results = []
    approximate_results = []
    seen_vendor_ids = set()
    
    cols_to_search = [0, 1, 2, 3]  # A, B, C, D
    start_row = 1  # Pular cabeçalho
    
    # Limpa a query
    query_clean = query.strip().lower()
    query_words = extract_words(query)
    
    if not query_clean:
        return [], []
    
    for index, row in df.iterrows():
        if index < start_row:
            continue
        
        # Coleta valores das colunas de busca
        cell_values = []
        for col_idx in cols_to_search:
            val = str(row[col_idx]).lower() if pd.notnull(row[col_idx]) else ""
            cell_values.append(val)
        
        vendor_id = str(row[0]) if pd.notnull(row[0]) else ""
        title = row[1] if pd.notnull(row[1]) else (
            row[2] if pd.notnull(row[2]) else row[3]
        )
        
        # Verifica correspondência exata (query inteira está em alguma célula)
        exact_match = False
        for cell_val in cell_values:
            if query_clean in cell_val:
                exact_match = True
                break
        
        if exact_match:
            if vendor_id not in seen_vendor_ids:
                seen_vendor_ids.add(vendor_id)
                exact_results.append({
                    'vendorId': vendor_id,
                    'title': str(title) if pd.notnull(title) else "",
                    'expireBr': format_date(row[6]),
                    'expireMx': format_date(row[7])
                })
        else:
            # Verifica correspondência aproximada (palavras individuais)
            if query_words:
                matched_words = 0
                for word in query_words:
                    for cell_val in cell_values:
                        if word in cell_val:
                            matched_words += 1
                            break
                
                # Match se: pelo menos 2 palavras correspondem OU 30% das palavras
                match_ratio = matched_words / len(query_words)
                if matched_words >= 2 or (match_ratio >= 0.3 and matched_words >= 1):
                    if vendor_id not in seen_vendor_ids:
                        seen_vendor_ids.add(vendor_id)
                        approximate_results.append({
                            'vendorId': vendor_id,
                            'title': str(title) if pd.notnull(title) else "",
                            'expireBr': format_date(row[6]),
                            'expireMx': format_date(row[7]),
                            'matchRatio': round(match_ratio * 100),
                            'matchedWords': matched_words
                        })
    
    # Ordena aproximados por número de palavras correspondentes (maior primeiro)
    approximate_results.sort(key=lambda x: (x.get('matchedWords', 0), x.get('matchRatio', 0)), reverse=True)
    
    return exact_results, approximate_results

@app.route('/')
def index():
    """Health check and API info."""
    try:
        return render_template('index.html')
    except:
        return jsonify({
            'status': 'ok',
            'message': 'Licenças API',
            'endpoints': {
                'search': '/api/search?q=<query>',
                'batch': '/api/batch-search (POST)'
            }
        })

@app.route('/api/search')
def api_search():
    """Endpoint de busca de licenças (única query)."""
    query = request.args.get('q', '')
    
    if not query.strip():
        return jsonify({'results': [], 'approximate': [], 'message': 'Digite uma palavra-chave para buscar.'})
    
    df = load_data()
    if df is None:
        return jsonify({'results': [], 'approximate': [], 'error': 'Erro ao carregar arquivo Excel.'}), 500
    
    exact_results, approximate_results = search_movies_with_approximate(df, query)
    
    response = {
        'results': exact_results,
        'approximate': approximate_results,
        'countExact': len(exact_results),
        'countApproximate': len(approximate_results)
    }
    
    if not exact_results and not approximate_results:
        response['message'] = 'Sem licença para o filme'
    
    return jsonify(response)

@app.route('/api/batch-search', methods=['POST'])
def api_batch_search():
    """Endpoint de busca em lote (múltiplos filmes)."""
    data = request.get_json()
    queries = data.get('queries', [])
    video_ids = data.get('videoIds', [])
    
    if not queries:
        return jsonify({'results': [], 'message': 'Nenhum filme para buscar.'})
    
    df = load_data()
    if df is None:
        return jsonify({'results': [], 'error': 'Erro ao carregar arquivo Excel.'}), 500
    
    results = search_batch(df, queries)
    
    # Add video_ids to results
    for i, result in enumerate(results):
        if i < len(video_ids):
            result['videoId'] = video_ids[i] if video_ids[i] else ''
        else:
            result['videoId'] = ''
    
    # Estatísticas
    found_exact = sum(1 for r in results if r['status'] == 'exact')
    found_approx = sum(1 for r in results if r['status'] == 'approximate')
    insufficient = sum(1 for r in results if r['status'] == 'insufficient')
    not_found = sum(1 for r in results if r['status'] == 'not_found')
    
    return jsonify({
        'results': results,
        'stats': {
            'total': len(results),
            'foundExact': found_exact,
            'foundApproximate': found_approx,
            'insufficient': insufficient,
            'notFound': not_found
        }
    })

if __name__ == '__main__':
    print("Iniciando servidor...")
    print("Acesse: http://localhost:5000")
    app.run(debug=True, host='0.0.0.0', port=5000)
