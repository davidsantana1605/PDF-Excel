"""
PDF -> Excel Converter -- Web App (Flask)
App SEPARADA de la version de escritorio (convertidor.py).
Motor: PyMuPDF (fitz). No toca ni importa convertidor.py.
"""
import os, re, json, io, base64, time
from collections import defaultdict
from flask import Flask, render_template, request, jsonify, send_file

try:
    import fitz
except ImportError:
    fitz = None

try:
    import openpyxl
except ImportError:
    openpyxl = None

# ── Config ────────────────────────────────────────────────────────────────────
app = Flask(__name__)
app.secret_key = 'pdf2excel_web_2025'
app.config['MAX_CONTENT_LENGTH'] = 200 * 1024 * 1024

BASE_DIR      = os.path.dirname(__file__)
UPLOAD_FOLDER = os.path.join(BASE_DIR, 'uploads')
TEMPLATE_PATH = os.path.join(BASE_DIR, 'Archivos', 'Libro1.xlsx')
MARGINS_FILE  = os.path.join(UPLOAD_FOLDER, 'margins.json')
LINES_FILE    = os.path.join(UPLOAD_FOLDER, 'lines.json')
PDF_PATH      = os.path.join(UPLOAD_FOLDER, 'current.pdf')
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

_BOLD             = "\x01"
DEFAULT_LEFT_PCT  = 0.47
DEFAULT_RIGHT_PCT = 0.53

# ── Clasificadores ────────────────────────────────────────────────────────────

def detect_price_pattern(line):
    return bool(re.search(r'(\d+\.\d+\s+){2,}\d+\.\d+', line))

def classify_line(line):
    if not line.strip(): return 'empty'
    if detect_price_pattern(line): return 'price'
    stripped = re.sub(r'[\d\s.\-]', '', line)
    if stripped and stripped.upper() == stripped and len(stripped) > 3:
        return 'section'
    return 'other'

def is_table_line(line):
    if re.search(r'\.{5,}', line):  return True
    if re.search(r'(\d+\.\d+\s+){2,}\d+\.\d+', line): return True
    fa = re.search(r'[a-zA-Z]{3,}', line)
    return bool(fa and fa.group() == fa.group().upper())

def is_section_title(line):
    m = re.search(r'[a-zA-Z]{3,}', line)
    return bool(m and m.group() == m.group().upper())

def extract_prices(line):
    """Retorna lista de floats con los precios al final de la linea."""
    nums = re.findall(r'\d+\.\d+', line)
    return [float(p) for p in nums[-4:]] if len(nums) >= 2 else []

def extract_label(line):
    """Extrae la descripcion (sin precios) de una linea."""
    m = re.search(r'(\d+\.\d+\s*)+$', line.rstrip())
    if m:
        return line[:m.start()].rstrip(' .').strip()
    return line.strip()

# ── Merge de continuacion ─────────────────────────────────────────────────────

def merge_continuation_lines(lines):
    # ── Pasada 1: PREFIJOS ───────────────────────────────────────────────
    # Una línea con dots pero SIN precios es etiqueta incompleta:
    # va a `pending` para fusionarse con la próxima línea de precios.
    pass1, pending = [], []
    for line in lines:
        is_bold = line.startswith(_BOLD)
        plain   = line.lstrip(_BOLD)
        has_p   = detect_price_pattern(plain)
        is_tl   = is_table_line(plain)

        if is_bold and not is_tl:
            pending = []; pass1.append(line)
        elif (is_tl or is_bold) and has_p:
            if pending:
                if is_bold or is_section_title(plain):
                    pending = []
                else:
                    prefix = ' '.join(p.lstrip(_BOLD) for p in pending)
                    line   = prefix + ' ' + line
                    pending = []
            pass1.append(line)
        elif is_tl and not has_p and not is_bold:
            # Tiene dots pero NO precios → etiqueta pendiente
            # Si ya hay algo en pending, vaciarlo antes (son etiquetas distintas)
            if pending:
                pass1.extend(pending)
                pending = []
            pending.append(line)
        else:
            pending.append(line)
    pass1.extend(pending)

    # ── Pasada 2: SUFIJOS ────────────────────────────────────────────────
    _HAS   = re.compile(r'(\d+\.\d+\s+){1,}\d+\.\d+')
    _IS_SF = re.compile(r'^[\w,;()\-/\'" ]{1,60}$')
    MAX_W  = 6
    result, i = [], 0
    while i < len(pass1):
        line  = pass1[i]
        plain = line.lstrip(_BOLD)
        if _HAS.search(plain):
            suffixes, j = [], i + 1
            while j < len(pass1):
                np = pass1[j].lstrip(_BOLD).strip()
                if (np and not _HAS.search(np) and not is_section_title(np)
                        and not pass1[j].startswith(_BOLD)
                        and len(np.split()) <= MAX_W and _IS_SF.match(np)):
                    suffixes.append(np); j += 1
                else: break
            if suffixes:
                mp = _HAS.search(plain)
                if mp:
                    bm = _BOLD if line.startswith(_BOLD) else ''
                    merged = bm + plain[:mp.start()].rstrip() + ' ' + ' '.join(suffixes) + '  ' + plain[mp.start():]
                    result.append(merged); i = j; continue
        result.append(line); i += 1
    return result

# ── Extraccion con PyMuPDF ────────────────────────────────────────────────────

def _get_bold_ys(page, y_round=3):
    bold = set()
    try:
        for bl in page.get_text("dict")["blocks"]:
            if bl.get("type") != 0: continue
            for ln in bl.get("lines", []):
                for sp in ln.get("spans", []):
                    flags = sp.get("flags", 0)
                    font  = sp.get("font", "")
                    if (bool(flags & 16) or "Bold" in font or "bold" in font) and sp.get("text","").strip():
                        bold.add(round(sp["origin"][1] / y_round) * y_round)
    except Exception: pass
    return bold

def extract_page_lines(page, left_pct=DEFAULT_LEFT_PCT, right_pct=DEFAULT_RIGHT_PCT):
    words = page.get_text("words")
    if not words: return []
    bold_ys = _get_bold_ys(page)
    pw, ph  = page.rect.width, page.rect.height
    top_cut, bot_cut   = ph * 0.105, ph * 0.93
    left_cut, right_cut = pw * left_pct, pw * right_pct
    mid_x = pw * 0.50
    left_rows  = defaultdict(list)
    right_rows = defaultdict(list)

    for w in words:
        x0, y0, x1, y1, text = w[0], w[1], w[2], w[3], w[4]
        if y0 < top_cut or y0 > bot_cut: continue
        y_key = round(y0 / 3) * 3
        xc    = (x0 + x1) / 2
        if   xc < left_cut:  left_rows[y_key].append((x0, text))
        elif xc > right_cut: right_rows[y_key].append((x0, text))
        else:
            (left_rows if xc < mid_x else right_rows)[y_key].append((x0, text))

    def make_line(wlist, y_key=None):
        t = ' '.join(w[1] for w in sorted(wlist, key=lambda w: w[0])).strip()
        return (_BOLD + t) if (y_key is not None and y_key in bold_ys) else t

    # ── Tolerancia Y: asociar etiquetas izq. con precios der. que tengan
    # y_key ligeramente distinto (±6 px). Esto cubre cuando "Banquet Halls"
    # y sus precios tienen coordenadas Y que caen en buckets diferentes.
    Y_TOL = 6
    l_ys  = sorted(left_rows.keys())
    r_ys  = set(right_rows.keys())
    used  = set()
    for ly in l_ys:
        if ly in right_rows:
            continue  # ya tienen el mismo bucket
        ll_plain = ' '.join(w[1] for w in left_rows[ly])
        if detect_price_pattern(ll_plain):
            continue  # la izquierda ya tiene precios
        # Buscar el right_rows más cercano dentro de tolerancia
        best = min((ry for ry in r_ys if ry not in used and abs(ry - ly) <= Y_TOL
                    and detect_price_pattern(' '.join(w[1] for w in right_rows[ry]))),
                   key=lambda ry: abs(ry - ly), default=None)
        if best is not None:
            right_rows[ly] = right_rows.pop(best)
            r_ys.discard(best); r_ys.add(ly)
            used.add(ly)

    # Emitir en orden Y para que etiqueta y precios queden adyacentes
    result_lines = []
    for y_key in sorted(set(list(left_rows) + list(right_rows))):
        has_l, has_r = y_key in left_rows, y_key in right_rows
        if has_l and has_r:
            ll = make_line(left_rows[y_key], y_key)
            rl = make_line(right_rows[y_key], y_key)
            ll_plain = ll.lstrip(_BOLD)
            rl_plain = rl.lstrip(_BOLD)
            ll_has_p = detect_price_pattern(ll_plain)
            rl_has_p = detect_price_pattern(rl_plain)

            if not ll_has_p and rl_has_p:
                # Etiqueta izq. + precios der. → fusionar directamente
                bm = _BOLD if ll.startswith(_BOLD) else ''
                result_lines.append(bm + ll_plain.rstrip() + ' ' + rl_plain)
            elif not ll_has_p and not rl_has_p:
                ll_big = len(ll_plain.split()) >= 3
                rl_big = len(rl_plain.split()) >= 3
                if ll_big and rl_big and is_table_line(ll_plain) and is_table_line(rl_plain):
                    result_lines.append(ll); result_lines.append(rl)
                else:
                    merged = make_line(left_rows[y_key] + right_rows[y_key], y_key)
                    result_lines.append(merged)
            else:
                result_lines.append(ll)
                if is_table_line(rl_plain): result_lines.append(rl)
        elif has_l:
            result_lines.append(make_line(left_rows[y_key], y_key))
        else:
            result_lines.append(make_line(right_rows[y_key], y_key))

    return merge_continuation_lines(result_lines)

# ── Builder Excel ─────────────────────────────────────────────────────────────

def build_excel(lines):
    if openpyxl is None: raise RuntimeError("openpyxl no instalado")
    if os.path.exists(TEMPLATE_PATH):
        wb = openpyxl.load_workbook(TEMPLATE_PATH)
        ws = wb.active
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            for cell in row: cell.value = None
    else:
        wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Data'
        for col, val in enumerate([None,None,None,1,2,3,4,5,6,7], start=1):
            ws.cell(row=1, column=col).value = val

    _PT = re.compile(
        r'^(.*?)(?:\.\.\.*\s*|\.\s+|\s{2,}|\s)((?:\d+\.\d+\s*)+)$', re.DOTALL)

    def _parse(raw):
        text = raw.lstrip(_BOLD).strip()
        m = _PT.match(text)
        if not m: return text, []
        desc, prices = m.group(1).rstrip('. ').strip(), []
        for tok in m.group(2).strip().split():
            try: prices.append(float(tok))
            except ValueError: pass
        # Si la 'descripción' capturada es en realidad un número de precio
        # (ej: línea era "15.80 20.55 26.75 34.75" y el regex tomó "15.80"
        # como desc y el resto como precios), reintegrarlo como primer precio.
        if prices and re.match(r'^\d+\.\d+$', desc):
            prices.insert(0, float(desc))
            desc = ''
        return desc, prices

    excel_row    = 2
    prev_is_title = False

    for line in lines:
        is_bold = line.startswith(_BOLD)
        clean   = line.lstrip(_BOLD).strip()

        # Saltar líneas vacías completamente (no generan fila en blanco)
        if not clean:
            continue

        # Determinar si esta línea es un título de sección:
        # debe tener letras todas en mayúsculas (sin precios) y no tener precios.
        this_is_title = is_section_title(clean) and not detect_price_pattern(clean)

        # Agregar fila separadora SOLO antes de un título de sección
        # y SOLO si la fila anterior no era ya otro título (evita doble espacio)
        if this_is_title and excel_row > 2 and not prev_is_title:
            excel_row += 1

        r = excel_row
        desc, prices = _parse(line)
        if prices:
            ws.cell(row=r, column=1).value = desc
            for ci, p in zip([4,6,8,10], prices):
                ws.cell(row=r, column=ci).value = p
            filled = [4,6,8,10][:len(prices)]
            for i, ac in enumerate([5,7,9]):
                if i+1 < len(filled):
                    lc = chr(ord('A')+filled[i]-1); rc = chr(ord('A')+filled[i+1]-1)
                    ws.cell(row=r, column=ac).value = f'=({lc}{r}+{rc}{r})/2'
        else:
            sep = '... ' if '... ' in clean else '. '; off = 4 if sep=='... ' else 2
            ws.cell(row=r,column=1).value  = clean
            ws.cell(row=r,column=2).value  = f'=IFERROR(FIND("{sep}",A{r}),"")'
            ws.cell(row=r,column=3).value  = f'=IF(B{r}="","",MID(A{r},B{r}+{off},99999))'
            ws.cell(row=r,column=4).value  = f'=IFERROR(_xlfn.NUMBERVALUE(_xlfn.TEXTBEFORE(C{r}," ",1)),"")'
            ws.cell(row=r,column=5).value  = f'=IFERROR((D{r}+F{r})/2,"")'
            ws.cell(row=r,column=6).value  = f'=IFERROR(_xlfn.NUMBERVALUE(_xlfn.TEXTAFTER(_xlfn.TEXTBEFORE(C{r}," ",2)," ",1)),"")'
            ws.cell(row=r,column=7).value  = f'=IFERROR((F{r}+H{r})/2,"")'
            ws.cell(row=r,column=8).value  = f'=IFERROR(_xlfn.NUMBERVALUE(_xlfn.TEXTAFTER(_xlfn.TEXTBEFORE(C{r}," ",3)," ",2)),"")'
            ws.cell(row=r,column=9).value  = f'=IFERROR((H{r}+J{r})/2,"")'
            ws.cell(row=r,column=10).value = f'=IFERROR(_xlfn.NUMBERVALUE(_xlfn.TEXTAFTER(C{r}," ",3)),"")'

        prev_is_title = this_is_title
        excel_row += 1

    ws.column_dimensions['A'].width = 80
    return wb

# ── Margenes ──────────────────────────────────────────────────────────────────

def load_margins():
    if os.path.exists(MARGINS_FILE):
        try:
            with open(MARGINS_FILE) as f: return json.load(f)
        except Exception: pass
    return {'global': {'left': DEFAULT_LEFT_PCT, 'right': DEFAULT_RIGHT_PCT}, 'pages': {}}

def save_margins(data):
    with open(MARGINS_FILE, 'w') as f: json.dump(data, f)

def get_page_margins(margins, pg_idx):
    ov = margins['pages'].get(str(pg_idx))
    if ov: return ov['left'], ov['right']
    g = margins['global']; return g['left'], g['right']

# ── Rutas ─────────────────────────────────────────────────────────────────────

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_pdf():
    if 'pdf' not in request.files:
        return jsonify({'error': 'No se envio ningun archivo'}), 400
    file = request.files['pdf']
    if not file.filename.lower().endswith('.pdf'):
        return jsonify({'error': 'Solo se aceptan archivos PDF'}), 400
    try: file.save(PDF_PATH)
    except Exception as e: return jsonify({'error': str(e)}), 500
    for f in [MARGINS_FILE, LINES_FILE]:
        if os.path.exists(f): os.remove(f)
    total = '?'
    if fitz:
        try:
            with fitz.open(PDF_PATH) as d: total = len(d)
        except Exception: pass
    return jsonify({'success': True, 'pages': total, 'filename': file.filename})

@app.route('/analyze_stream')
def analyze_stream():
    page_number = request.args.get('page', None, type=int)

    def generate():
        def evt(event, data):
            return f"event: {event}\ndata: {json.dumps(data, ensure_ascii=False)}\n\n"

        if not os.path.exists(PDF_PATH):
            yield evt('error', {'msg': 'No hay PDF cargado'}); return
        if fitz is None:
            yield evt('error', {'msg': 'PyMuPDF no instalado (pip install pymupdf)'}); return

        try:
            yield evt('log', {'msg': 'Abriendo PDF...'})
            doc         = fitz.open(PDF_PATH)
            total_pages = len(doc)
            yield evt('log', {'msg': f'PDF abierto: {total_pages} paginas'})
        except Exception as e:
            yield evt('error', {'msg': f'Error abriendo PDF: {e}'}); return

        margins     = load_margins()
        page_idxs   = [page_number-1] if page_number else list(range(total_pages))
        n           = len(page_idxs)
        yield evt('total', {'total_pages': n})
        yield evt('log',   {'msg': f'Procesando {n} pagina(s)...'})

        all_lines = []
        t0 = time.time()
        for idx, pg_idx in enumerate(page_idxs):
            pg_label = pg_idx + 1
            yield evt('log', {'msg': f'Extrayendo pagina {pg_label}...'})
            try:
                page = doc[pg_idx]
                lp, rp = get_page_margins(margins, pg_idx)
                pg_lines = extract_page_lines(page, lp, rp)
                all_lines.extend(pg_lines)
                yield evt('log', {'msg': f'  -> {len(pg_lines)} lineas'})
            except Exception as e:
                yield evt('log', {'msg': f'  -> Error: {e}'})
            elapsed = time.time() - t0
            yield evt('progress', {'current': idx+1, 'total': n, 'elapsed_sec': round(elapsed,1)})

        doc.close()
        yield evt('log', {'msg': f'Extraccion completa: {len(all_lines)} lineas'})
        yield evt('log', {'msg': 'Clasificando...'})

        # ── CLASIFICACION (sin unpacking erroneo) ──────────────────────────
        preview_rows   = []
        prices_found   = 0
        sections_found = 0
        for line in all_lines:
            try:
                plain  = line.lstrip(_BOLD)
                kind   = classify_line(plain)
                prices = []
                label  = plain
                if kind == 'price':
                    prices = extract_prices(plain)
                    label  = extract_label(plain)
                    prices_found  += 1
                elif kind == 'section':
                    sections_found += 1
                preview_rows.append({
                    'raw':    plain,
                    'type':   kind,
                    'label':  label,
                    'prices': prices,
                    'bold':   line.startswith(_BOLD)
                })
            except Exception as e:
                # No dejar que un error en una linea mate el stream
                preview_rows.append({'raw': line.lstrip(_BOLD), 'type': 'other',
                                     'label': line.lstrip(_BOLD), 'prices': [], 'bold': False})

        yield evt('log', {'msg': f'{prices_found} filas con precios, {sections_found} secciones'})

        # Guardar para /generate
        with open(LINES_FILE, 'w', encoding='utf-8') as f:
            json.dump(all_lines, f, ensure_ascii=False)

        yield evt('log', {'msg': 'Listo.'})
        yield evt('done', {
            'rows': preview_rows, 'total': len(all_lines),
            'prices': prices_found, 'sections': sections_found
        })

    return app.response_class(
        generate(), mimetype='text/event-stream',
        headers={'Cache-Control': 'no-cache', 'X-Accel-Buffering': 'no'}
    )

@app.route('/generate', methods=['POST'])
def generate_excel():
    if not os.path.exists(LINES_FILE):
        return jsonify({'error': 'Primero analiza un PDF'}), 400
    with open(LINES_FILE, encoding='utf-8') as f:
        lines = json.load(f)
    data = request.get_json(silent=True)
    if data and data.get('lines'): lines = data['lines']
    try:
        wb = build_excel(lines)
    except Exception as e:
        return jsonify({'error': str(e)}), 500
    out = io.BytesIO(); wb.save(out); out.seek(0)
    return send_file(out,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True, download_name='precios_exportados.xlsx')

@app.route('/page_image')
def page_image():
    if not os.path.exists(PDF_PATH): return jsonify({'error': 'No hay PDF'}), 404
    if fitz is None: return jsonify({'error': 'PyMuPDF no instalado'}), 500
    pg_idx = request.args.get('page', 0, type=int)
    zoom   = request.args.get('zoom', 1.4, type=float)
    try:
        with fitz.open(PDF_PATH) as doc:
            if pg_idx < 0 or pg_idx >= len(doc):
                return jsonify({'error': 'Pagina fuera de rango'}), 400
            page = doc[pg_idx]
            pix  = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), colorspace=fitz.csRGB)
            return jsonify({'image': base64.b64encode(pix.tobytes("png")).decode(),
                            'width': pix.width, 'height': pix.height,
                            'page_w': page.rect.width})
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/calibrate', methods=['POST'])
def calibrate():
    data    = request.get_json(silent=True) or {}
    margins = load_margins()
    if 'global' in data:
        g = data['global']
        margins['global']['left']  = float(g.get('left',  DEFAULT_LEFT_PCT))
        margins['global']['right'] = float(g.get('right', DEFAULT_RIGHT_PCT))
    if 'page' in data:
        pg  = str(int(data['page']))
        val = data.get('page_margins')
        if val is None: margins['pages'].pop(pg, None)
        else: margins['pages'][pg] = {'left': float(val['left']), 'right': float(val['right'])}
    save_margins(margins)
    return jsonify({'success': True, 'margins': margins})

@app.route('/get_margins')
def get_margins():
    return jsonify(load_margins())

@app.route('/page_count')
def page_count():
    if not os.path.exists(PDF_PATH) or fitz is None:
        return jsonify({'count': 0})
    try:
        with fitz.open(PDF_PATH) as d: return jsonify({'count': len(d)})
    except Exception: return jsonify({'count': 0})

# ── Entry point ───────────────────────────────────────────────────────────────
if __name__ == '__main__':
    port  = int(os.environ.get('PORT', 5001))
    debug = os.environ.get('FLASK_DEBUG', 'false').lower() == 'true'
    print("=" * 55)
    print("  PDF -> Excel Converter  |  Web App")
    print(f"  Abrir: http://localhost:{port}")
    print("=" * 55)
    app.run(debug=debug, host='0.0.0.0', port=port, threaded=True)
