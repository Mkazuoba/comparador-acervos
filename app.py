import os
import io
import json
import unicodedata
import tempfile
import hashlib
from flask import Flask, render_template, request, jsonify, send_file
import pandas as pd
from rapidfuzz import fuzz
import openpyxl
from openpyxl.styles import Font, PatternFill

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB

# ─── Cache em disco para busca avulsa ───
_cache_dir = tempfile.mkdtemp()
_cache = {}  # hash -> DataFrame

def _file_hash(data: bytes) -> str:
    return hashlib.md5(data).hexdigest()

def _get_cached_df(file_bytes: bytes, sheet: str) -> pd.DataFrame:
    key = _file_hash(file_bytes) + '::' + sheet
    if key not in _cache:
        df = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet).fillna('')
        df.columns = [str(c) for c in df.columns]
        _cache[key] = df
        if len(_cache) > 10:
            _cache.pop(next(iter(_cache)))
    return _cache[key]

# ─── Normalização ───
SUSPECT_WORDS = [
    'trilha', 'colecao', 'serie', 'arvore', 'biblioteca', 'acervo',
    'editora', 'publisher', 'companhia', 'letras', 'ltda', 'edicoes',
    'editores', 'grupo', 'infantil', 'juvenil', 'producoes', 'livros'
]

def norm(s):
    if not s: return ''
    s = str(s).lower()
    s = unicodedata.normalize('NFD', s)
    s = ''.join(c for c in s if unicodedata.category(c) != 'Mn')
    s = ''.join(c if c.isalnum() or c == ' ' else ' ' for c in s)
    return ' '.join(s.split())

def norm_author(s):
    if not s: return ''
    return ' '.join(sorted(norm(s).split()))

def is_suspect(author):
    if not author: return True
    s = str(author).strip()
    if s in ['-', '', 'nan']: return True
    na = norm(s)
    return any(w in na for w in SUSPECT_WORDS)

def is_contained(a, b):
    if a == b: return False
    sh, lo = (a, b) if len(a) <= len(b) else (b, a)
    if len(lo) < len(sh) * 1.15: return False
    ws = sh.split()
    if not ws: return False
    wl = set(lo.split())
    return all(w in wl for w in ws)

def author_in_title(title, author):
    if not author or len(author) < 3: return False
    parts = [p for p in norm(author).split() if len(p) > 3]
    wt = norm(title).split()
    return any(p in wt for p in parts)

def calc_title_score(ntA, ntB):
    l = fuzz.ratio(ntA, ntB)
    wa = set(w for w in ntA.split() if len(w) > 2)
    wb = set(w for w in ntB.split() if len(w) > 2)
    wo = round(len(wa & wb) / max(len(wa), len(wb)) * 100) if wa and wb else 0
    return round(l * 0.55 + wo * 0.45)

def calc_author_score(auA, auB):
    nA, nB = norm_author(auA), norm_author(auB)
    if not nA and not nB: return 100, False
    if not nA or not nB: return 0, False
    base = fuzz.ratio(nA, nB)
    if base >= 60: return base, False
    wa, wb = nA.split(), nB.split()
    mc = ts = 0
    for w in wa:
        if len(w) <= 2:
            ts += 1
            if any(x[0] == w[0] and len(x) > 2 for x in wb): mc += 1
    for w in wb:
        if len(w) <= 2:
            ts += 1
            if any(x[0] == w[0] and len(x) > 2 for x in wa): mc += 1
    if ts > 0 and mc == ts:
        lA = sorted([w for w in nA.split() if len(w) > 2])
        lB = sorted([w for w in nB.split() if len(w) > 2])
        ls = fuzz.ratio(' '.join(lA), ' '.join(lB))
        if ls >= 70:
            return max(base, round(ls * 0.85 + 15)), True
    return base, False

def classify(tA, auA, tB, auB):
    ntA, ntB = norm(tA), norm(tB)
    flags = []
    susp = is_suspect(auB)
    raw_title = calc_title_score(ntA, ntB)
    cont = is_contained(ntA, ntB)
    if cont: flags.append('contained')
    if author_in_title(tA, auB) or author_in_title(tB, auA): flags.append('author_in_title')
    if susp: flags.append('revisar_autor')
    if susp:
        if raw_title < 60: return 'discard', flags, raw_title, 0, 0
        return 'review', flags, raw_title, 0, raw_title
    auth_score, initial = calc_author_score(auA, auB)
    if initial: flags.append('initial_match')
    if auth_score < 40: return 'discard', flags, raw_title, auth_score, 0
    eff = max(raw_title, 80) if cont else raw_title
    compat = round(eff * 0.6 + auth_score * 0.4)
    rev_flags = [f for f in flags if f in ['contained', 'author_in_title', 'initial_match']]
    if eff >= 85 and auth_score >= 75 and not rev_flags: cat = 'confirmed'
    elif compat >= 65 and auth_score >= 50: cat = 'review'
    else: cat = 'discard'
    return cat, flags, raw_title, auth_score, compat

def group_b_matches(matches):
    groups, used = [], set()
    for i, m in enumerate(matches):
        if i in used: continue
        group = [m]
        used.add(i)
        nt_i = norm(m['tB'])
        for j, m2 in enumerate(matches):
            if j in used: continue
            if fuzz.ratio(nt_i, norm(m2['tB'])) >= 80:
                group.append(m2)
                used.add(j)
        groups.append(group)
    return groups

def sim_score(a, b):
    na, nb = norm(a), norm(b)
    if not na or not nb: return 0
    if na == nb: return 100
    l = fuzz.ratio(na, nb)
    wa = set(w for w in na.split() if len(w) > 1)
    wb = set(w for w in nb.split() if len(w) > 1)
    wo = round(len(wa & wb) / max(len(wa), len(wb)) * 100) if wa and wb else 0
    score = round(l * 0.55 + wo * 0.45)
    if is_contained(na, nb): score = max(score, 80)
    return score

def proximidade_label(score):
    if score == 100: return 'Exato'
    if score >= 85: return 'Muito próximo'
    if score >= 65: return 'Próximo'
    return 'Aproximado'

# ─── Comparador ───
def run_comparison(df_a, col_t_a, col_au_a, df_b, col_t_b, col_au_b):
    def build_dup_map(df, col_t, col_au):
        dup = {}
        for idx, row in df.iterrows():
            t = norm(str(row[col_t]) if col_t in row else '')
            if not t: continue
            orig_t = str(row[col_t]) if col_t in row else ''
            orig_a = str(row[col_au]) if col_au in row else ''
            line = int(idx) + 2
            if t not in dup:
                dup[t] = {'entries': [], 'auth_set': []}
            dup[t]['entries'].append({'title': orig_t, 'author': orig_a, 'line': line})
            na = norm(orig_a)
            if na not in dup[t]['auth_set']:
                dup[t]['auth_set'].append(na)
        return dup

    dup_a = build_dup_map(df_a, col_t_a, col_au_a)
    dup_b = build_dup_map(df_b, col_t_b, col_au_b)

    groups_a = {}
    for idx, row in df_a.iterrows():
        t = norm(str(row[col_t_a]) if col_t_a in row.index else '')
        if not t: continue
        orig_t = str(row[col_t_a])
        orig_a = str(row[col_au_a]) if col_au_a in row.index else ''
        if t not in groups_a:
            groups_a[t] = {'title': orig_t, 'author': orig_a, 'count': 0, 'auth_set': [], 'line': int(idx) + 2}
        groups_a[t]['count'] += 1
        na = norm(orig_a)
        if na not in groups_a[t]['auth_set']:
            groups_a[t]['auth_set'].append(na)

    results = []
    rows_b = df_b.to_dict('records')

    for gk, gA in groups_a.items():
        all_matches = []
        for idx_b, row_b in enumerate(rows_b):
            tB = str(row_b.get(col_t_b, '') or '')
            auB = str(row_b.get(col_au_b, '') or '')
            cat, flags, ts, aus, compat = classify(gA['title'], gA['author'], tB, auB)
            if cat == 'discard': continue
            all_matches.append({
                'tB': tB, 'auB': auB, 'line': idx_b + 2,
                'compat': compat, 'ts': ts, 'as': aus,
                'flags': flags, 'cat': cat,
                'suspect': is_suspect(auB)
            })

        if not all_matches: continue

        norm_m = [m for m in all_matches if not m['suspect']]
        susp_m = [m for m in all_matches if m['suspect']]
        norm_m.sort(key=lambda x: -x['compat'])

        b_groups = group_b_matches(norm_m)
        b_groups.sort(key=lambda g: -g[0]['compat'])

        all_flags = []
        for g in b_groups:
            for e in g:
                for f in e['flags']:
                    if f not in all_flags: all_flags.append(f)
        for m in susp_m:
            for f in m['flags']:
                if f not in all_flags: all_flags.append(f)

        top = b_groups[0][0] if b_groups else None
        final_cat = top['cat'] if top else 'review'
        rev_flags = [f for f in all_flags if f in ['contained', 'author_in_title', 'initial_match']]
        if rev_flags and final_cat == 'confirmed': final_cat = 'review'
        if not top and susp_m: final_cat = 'review'

        dup_a_info = dup_a.get(gk)
        multi_a = len(gA['auth_set']) > 1

        results.append({
            'tA': gA['title'],
            'auA': gA['author'],
            'countA': gA['count'],
            'multiA': multi_a,
            'dupAE': dup_a_info['entries'] if dup_a_info else [{'title': gA['title'], 'author': gA['author'], 'line': gA['line']}],
            'tB': top['tB'] if top else (susp_m[0]['tB'] if susp_m else ''),
            'auB': top['auB'] if top else (susp_m[0]['auB'] if susp_m else ''),
            'compat': top['compat'] if top else (susp_m[0]['ts'] if susp_m else 0),
            'ts': top['ts'] if top else (susp_m[0]['ts'] if susp_m else 0),
            'as': top['as'] if top else 0,
            'flags': all_flags,
            'cat': final_cat,
            'bGroups': [list(g) for g in b_groups],
            'suspM': susp_m
        })

    results.sort(key=lambda r: (0 if r['cat'] == 'confirmed' else 1, -r['compat']))

    alerts = {
        'contained': [], 'author_in_title': [], 'initial_match': [],
        'revisar_autor': [], 'dua_a': [], 'dua_b': [], 'dus_a': [], 'dus_b': []
    }
    for r in results:
        for key in ['contained', 'author_in_title', 'initial_match', 'revisar_autor']:
            if key in r['flags']:
                alerts[key].append({'tA': r['tA'], 'auA': r['auA'], 'tB': r['tB'], 'auB': r['auB']})

    for t, info in dup_a.items():
        if len(info['entries']) > 1:
            key = 'dua_a' if len(info['auth_set']) > 1 else 'dus_a'
            alerts[key].append({'title': info['entries'][0]['title'], 'entries': info['entries'], 'count': len(info['entries'])})
    for t, info in dup_b.items():
        if len(info['entries']) > 1:
            key = 'dua_b' if len(info['auth_set']) > 1 else 'dus_b'
            alerts[key].append({'title': info['entries'][0]['title'], 'entries': info['entries'], 'count': len(info['entries'])})

    return results, alerts

# ─── Export XLSX ───
def build_export_xlsx(results, alerts, name_a, name_b):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Correspondências'
    headers = ['Status', f'Título ({name_a})', f'Autor ({name_a})',
               f'Título ({name_b})', f'Autor ({name_b})',
               'Confiança', 'Score Título', 'Score Autor', 'Observações']
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', fgColor='F0F0F0')
    for r in results:
        total_b = sum(len(g) for g in r.get('bGroups', [])) + len(r.get('suspM', []))
        obs = []
        for f, label in [('contained','Título contido'),('author_in_title','Autor no título'),('initial_match','Autor abreviado'),('revisar_autor','Revisar autor')]:
            if f in r.get('flags', []): obs.append(label)
        if r.get('countA', 0) > 1: obs.append(f"{name_a}: {r['countA']}x" + (' (autores dif.)' if r.get('multiA') else ''))
        if total_b > 1: obs.append(f"{name_b}: {total_b}x")
        ws.append(['✅ Confirmado' if r['cat'] == 'confirmed' else '⚠️ Revisar',
                   r.get('tA',''), r.get('auA',''), r.get('tB',''), r.get('auB',''),
                   f"{r.get('compat',0)}%", f"{r.get('ts',0)}%", f"{r.get('as',0)}%",
                   ' | '.join(obs)])
    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 50)

    ws2 = wb.create_sheet('Alertas')
    ws2.append(['Tipo', 'Acervo', 'Título', 'Autor', 'Linha'])
    for cell in ws2[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', fgColor='F0F0F0')
    for key, label in [('contained','Título contido'),('author_in_title','Autor no título'),('initial_match','Autor abreviado'),('revisar_autor','Revisar autor')]:
        for r in alerts.get(key, []):
            ws2.append([label, '', f"{r.get('tA','')} vs {r.get('tB','')}", f"{r.get('auA','')} / {r.get('auB','')}", ''])
    for key, label, side in [('dua_a','Dup. autores dif.',name_a),('dua_b','Dup. autores dif.',name_b),('dus_a','Dup. mesmo autor',name_a),('dus_b','Dup. mesmo autor',name_b)]:
        for info in alerts.get(key, []):
            for e in info.get('entries', []):
                ws2.append([label, side, e.get('title',''), e.get('author',''), e.get('line','')])

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output

# ─── Rotas ───
@app.route('/')
def index(): return render_template('index.html')

@app.route('/comparador')
def comparador(): return render_template('comparador.html')

@app.route('/busca')
def busca(): return render_template('busca.html')

@app.route('/api/preview', methods=['POST'])
def api_preview():
    file = request.files.get('file')
    if not file:
        return jsonify({'error': 'Nenhum arquivo enviado'}), 400
    try:
        file_bytes = file.read()
        xl = pd.ExcelFile(io.BytesIO(file_bytes))
        sheets = xl.sheet_names
        result = {}
        for s in sheets:
            df = xl.parse(s)
            df.columns = [str(c) for c in df.columns]
            result[s] = {
                'columns': df.columns.tolist(),
                'preview': df.head(3).fillna('').astype(str).values.tolist(),
                'total': len(df)
            }
        return jsonify({'sheets': sheets, 'data': result})
    except Exception as e:
        app.logger.error('Erro preview: %s', e)
        return jsonify({'error': str(e)}), 500

@app.route('/api/compare', methods=['POST'])
def api_compare():
    file_a = request.files.get('file_a')
    file_b = request.files.get('file_b')
    if not file_a or not file_b:
        return jsonify({'error': 'Envie os dois arquivos'}), 400
    sheet_a = request.form.get('sheet_a', '')
    col_t_a = request.form.get('col_t_a', '')
    col_au_a = request.form.get('col_au_a', '')
    sheet_b = request.form.get('sheet_b', '')
    col_t_b = request.form.get('col_t_b', '')
    col_au_b = request.form.get('col_au_b', '')
    try:
        df_a = pd.read_excel(io.BytesIO(file_a.read()), sheet_name=sheet_a).fillna('')
        df_b = pd.read_excel(io.BytesIO(file_b.read()), sheet_name=sheet_b).fillna('')
        df_a.columns = [str(c) for c in df_a.columns]
        df_b.columns = [str(c) for c in df_b.columns]
        results, alerts = run_comparison(df_a, col_t_a, col_au_a, df_b, col_t_b, col_au_b)
        confirmed = sum(1 for r in results if r['cat'] == 'confirmed')
        review = sum(1 for r in results if r['cat'] == 'review')
        return jsonify({
            'results': results,
            'alerts': alerts,
            'stats': {
                'total_a': len(df_a), 'total_b': len(df_b),
                'confirmed': confirmed, 'review': review,
                'total_alerts': sum(len(v) for v in alerts.values())
            }
        })
    except Exception as e:
        app.logger.error('Erro compare: %s', e)
        return jsonify({'error': str(e)}), 500

@app.route('/api/export', methods=['POST'])
def api_export():
    results = json.loads(request.form.get('results', '[]'))
    alerts = json.loads(request.form.get('alerts', '{}'))
    name_a = request.form.get('name_a', 'Planilha A')
    name_b = request.form.get('name_b', 'Planilha B')
    output = build_export_xlsx(results, alerts, name_a, name_b)
    return send_file(output, as_attachment=True, download_name='comparacao_acervos.xlsx',
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

@app.route('/api/search', methods=['POST'])
def api_search():
    file = request.files.get('file')
    query = request.form.get('query', '').strip()
    col = request.form.get('col', '')
    sheet = request.form.get('sheet', '')
    thresh = int(request.form.get('thresh', 60))
    if not query or not col:
        return jsonify({'error': 'Termo e coluna obrigatórios'}), 400
    if not file:
        return jsonify({'error': 'Arquivo obrigatório'}), 400
    try:
        file_bytes = file.read()
        df = _get_cached_df(file_bytes, sheet)
        if col not in df.columns:
            return jsonify({'error': f'Coluna "{col}" não encontrada. Disponíveis: {df.columns.tolist()}'}), 400
        results = []
        for idx, val in df[col].items():
            val_str = str(val) if val and str(val) != 'nan' else ''
            if not val_str: continue
            score = sim_score(val_str, query)
            if score >= thresh:
                results.append({'line': int(idx) + 2, 'value': val_str, 'score': score, 'label': proximidade_label(score)})
        results.sort(key=lambda x: -x['score'])
        return jsonify({'results': results, 'total': len(results)})
    except Exception as e:
        app.logger.error('Erro search: %s', e)
        return jsonify({'error': str(e)}), 500

@app.route('/api/export_search', methods=['POST'])
def api_export_search():
    results = json.loads(request.form.get('results', '[]'))
    col = request.form.get('col', 'Valor')
    query = request.form.get('query', 'busca')
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Busca'
    ws.append(['#', 'Linha', col, 'Similaridade (%)', 'Proximidade'])
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', fgColor='F0F0F0')
    for i, r in enumerate(results):
        ws.append([i + 1, r['line'], r['value'], r['score'], r['label']])
    for col_cells in ws.columns:
        max_len = max(len(str(c.value or '')) for c in col_cells)
        ws.column_dimensions[col_cells[0].column_letter].width = min(max_len + 4, 50)
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(output, as_attachment=True,
                     download_name=f'busca_{query[:20].replace(" ","_")}.xlsx',
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=True)
