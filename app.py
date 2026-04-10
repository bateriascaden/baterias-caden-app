from flask import Flask, render_template, request, redirect, url_for, session, send_file, flash, jsonify
import pandas as pd
import numpy as np
import json
import os
import sqlite3
from datetime import datetime
from functools import wraps
import io
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

app = Flask(__name__)
app.secret_key = 'baterias_caden_2026_secret'

DB_PATH = 'data/baterias.db'
UPLOAD_FOLDER = 'uploads'
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs('data', exist_ok=True)

# ── Auth ──────────────────────────────────────────────────────────────────────
USERS = {'admin': 'caden2026'}

def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if 'user' not in session:
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return decorated

# ── DB ────────────────────────────────────────────────────────────────────────
def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    conn = get_db()
    conn.executescript('''
        CREATE TABLE IF NOT EXISTS historial_ventas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            codigo INTEGER, nombre TEXT, año INTEGER, mes INTEGER,
            cantidad INTEGER, fecha_carga TEXT
        );
        CREATE TABLE IF NOT EXISTS stock_snapshots (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            codigo INTEGER, nombre TEXT, cantidad INTEGER,
            fecha TEXT, fecha_carga TEXT
        );
        CREATE TABLE IF NOT EXISTS pedidos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            mes INTEGER, año INTEGER, fecha_generado TEXT,
            datos_json TEXT
        );
        CREATE TABLE IF NOT EXISTS indices_estacionales (
            mes INTEGER PRIMARY KEY,
            indice REAL
        );
    ''')
    # Índices reales calculados del historial 2023-2025
    indices = [0.9846,1.0387,1.0893,1.0903,1.1097,1.1399,1.0992,0.9881,0.8071,0.8796,0.7929,0.9808]
    for i, idx in enumerate(indices, 1):
        conn.execute('INSERT OR REPLACE INTO indices_estacionales VALUES (?,?)', (i, idx))
    conn.commit()
    conn.close()

# ── Lógica de cálculo ─────────────────────────────────────────────────────────
def calcular_pedido(mes_pedido, año_pedido, stock_dict, ventas_recientes=None):
    conn = get_db()
    indices = {r['mes']: r['indice'] for r in conn.execute('SELECT * FROM indices_estacionales').fetchall()}
    
    # Promedio histórico por SKU y mes
    hist = conn.execute('''
        SELECT codigo, nombre, mes, AVG(cantidad) as prom
        FROM historial_ventas
        GROUP BY codigo, mes
    ''').fetchall()
    
    # Tendencia reciente: promedio de últimos 3 meses disponibles vs histórico mismo período
    tend_rows = conn.execute('''
        SELECT h.codigo, h.nombre,
               AVG(CASE WHEN h.año = (SELECT MAX(año) FROM historial_ventas) THEN h.cantidad END) as prom_reciente,
               AVG(hh.cantidad) as prom_hist
        FROM historial_ventas h
        JOIN historial_ventas hh ON h.codigo = hh.codigo AND h.mes = hh.mes
        WHERE h.mes IN (
            SELECT DISTINCT mes FROM historial_ventas 
            WHERE año = (SELECT MAX(año) FROM historial_ventas)
            ORDER BY mes DESC LIMIT 3
        )
        GROUP BY h.codigo
    ''').fetchall()
    conn.close()

    tend_map = {}
    for r in tend_rows:
        if r['prom_hist'] and r['prom_hist'] > 0 and r['prom_reciente']:
            tend_map[r['codigo']] = round(r['prom_reciente'] / r['prom_hist'], 3)

    # Agrupar histórico por SKU
    hist_map = {}
    nombres_map = {}
    for r in hist:
        if r['codigo'] not in hist_map:
            hist_map[r['codigo']] = {}
            nombres_map[r['codigo']] = r['nombre']
        hist_map[r['codigo']][r['mes']] = r['prom']

    coef = indices.get(mes_pedido, 1.0)
    DIAS_TRANS_AB = 7
    DIAS_SEG = 7

    resultados = []
    for codigo, meses in hist_map.items():
        hist_mes = meses.get(mes_pedido, 0)
        if hist_mes == 0:
            continue

        factor_tend = tend_map.get(codigo, 1.0)
        
        # Si hay venta real reciente del mes anterior, usarla con suavizado
        venta_real = None
        if ventas_recientes:
            venta_real = ventas_recientes.get(codigo)
        
        if venta_real is not None:
            base = venta_real * 0.6 + hist_mes * 0.4
        else:
            base = hist_mes * factor_tend

        dem_proy = round(base * coef)
        stock_seg = round(dem_proy / 30 * DIAS_SEG)
        cob_trans = round(dem_proy / 30 * DIAS_TRANS_AB)
        stock_act = stock_dict.get(codigo, -1)

        if stock_act >= 0:
            apedir = max(0, dem_proy + stock_seg + cob_trans - stock_act)
        else:
            apedir = dem_proy + stock_seg + cob_trans

        dias_cob = round(stock_act / dem_proy * 30) if stock_act > 0 and dem_proy > 0 else 0
        es_critico = stock_act >= 0 and stock_act < stock_seg

        resultados.append({
            'codigo': codigo,
            'nombre': nombres_map[codigo],
            'hist_mes': round(hist_mes, 1),
            'factor_tend': factor_tend,
            'venta_real': venta_real,
            'base': round(base, 1),
            'coef': round(coef, 4),
            'dem_proy': dem_proy,
            'stock_seg': stock_seg,
            'cob_trans': cob_trans,
            'stock_act': stock_act,
            'apedir': apedir,
            'dias_cobertura': dias_cob,
            'es_critico': es_critico,
        })

    resultados.sort(key=lambda x: -x['dem_proy'])
    return resultados

# ── Routes ─────────────────────────────────────────────────────────────────────
@app.route('/login', methods=['GET','POST'])
def login():
    if request.method == 'POST':
        u, p = request.form.get('usuario'), request.form.get('password')
        if USERS.get(u) == p:
            session['user'] = u
            return redirect(url_for('index'))
        flash('Usuario o contraseña incorrectos')
    return render_template('login.html')

@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))

@app.route('/')
@login_required
def index():
    conn = get_db()
    total_registros = conn.execute('SELECT COUNT(*) FROM historial_ventas').fetchone()[0]
    total_skus = conn.execute('SELECT COUNT(DISTINCT codigo) FROM historial_ventas').fetchone()[0]
    ultimos_pedidos = conn.execute('SELECT * FROM pedidos ORDER BY id DESC LIMIT 5').fetchall()
    
    # Alertas: SKUs con stock bajo mínimo del último snapshot
    alertas = []
    ultimo_stock = conn.execute('SELECT MAX(fecha_carga) FROM stock_snapshots').fetchone()[0]
    if ultimo_stock:
        stock_rows = conn.execute('SELECT * FROM stock_snapshots WHERE fecha_carga=?', (ultimo_stock,)).fetchall()
        indices = {r['mes']: r['indice'] for r in conn.execute('SELECT * FROM indices_estacionales').fetchall()}
        mes_actual = datetime.now().month
        coef = indices.get(mes_actual, 1.0)
        hist = conn.execute('SELECT codigo, mes, AVG(cantidad) as prom FROM historial_ventas GROUP BY codigo, mes').fetchall()
        hist_map = {}
        for r in hist:
            if r['codigo'] not in hist_map:
                hist_map[r['codigo']] = {}
            hist_map[r['codigo']][r['mes']] = r['prom']
        
        for row in stock_rows:
            hist_mes = (hist_map.get(row['codigo']) or {}).get(mes_actual, 0)
            if hist_mes > 0:
                dem_proy = round(hist_mes * coef)
                stock_seg = round(dem_proy / 30 * 7)
                if row['cantidad'] < stock_seg:
                    alertas.append({'nombre': row['nombre'], 'stock': row['cantidad'], 'minimo': stock_seg})
    
    conn.close()
    return render_template('index.html', 
        total_registros=total_registros, total_skus=total_skus,
        ultimos_pedidos=ultimos_pedidos, alertas=alertas,
        ultimo_stock=ultimo_stock)

@app.route('/cargar-ventas', methods=['GET','POST'])
@login_required
def cargar_ventas():
    if request.method == 'POST':
        f = request.files.get('archivo')
        if not f:
            flash('Seleccioná un archivo')
            return redirect(request.url)
        try:
            df = pd.read_excel(f, engine='openpyxl')
            df = df[df['REN_CANTIDAD'] > 0].copy()
            df['fecha'] = pd.to_datetime(df['REN_FECHA'])
            df['año'] = df['fecha'].dt.year
            df['mes'] = df['fecha'].dt.month
            agrupado = df.groupby(['REN_CODIGO','PRO_NOMBRE','año','mes'])['REN_CANTIDAD'].sum().reset_index()
            
            conn = get_db()
            fecha_carga = datetime.now().isoformat()
            # Eliminar datos del mismo año/mes para evitar duplicados
            años_meses = agrupado[['año','mes']].drop_duplicates()
            for _, row in años_meses.iterrows():
                conn.execute('DELETE FROM historial_ventas WHERE año=? AND mes=?', (int(row['año']), int(row['mes'])))
            
            for _, row in agrupado.iterrows():
                conn.execute(
                    'INSERT INTO historial_ventas (codigo,nombre,año,mes,cantidad,fecha_carga) VALUES (?,?,?,?,?,?)',
                    (int(row['REN_CODIGO']), row['PRO_NOMBRE'], int(row['año']), int(row['mes']), int(row['REN_CANTIDAD']), fecha_carga)
                )
            conn.commit()
            conn.close()
            flash(f'Ventas cargadas correctamente — {len(agrupado)} registros de {agrupado["año"].nunique()} año(s)')
            return redirect(url_for('index'))
        except Exception as e:
            flash(f'Error al procesar el archivo: {str(e)}')
    return render_template('cargar_ventas.html')

@app.route('/cargar-stock', methods=['GET','POST'])
@login_required
def cargar_stock():
    if request.method == 'POST':
        f = request.files.get('archivo')
        if not f:
            flash('Seleccioná un archivo')
            return redirect(request.url)
        try:
            df = pd.read_excel(f, engine='openpyxl') if f.filename.endswith('.xlsx') else pd.read_csv(f)
            conn = get_db()
            fecha_carga = datetime.now().isoformat()
            fecha_stock = request.form.get('fecha_stock', datetime.now().strftime('%Y-%m-%d'))
            
            for _, row in df.iterrows():
                codigo = row.get('codigo') or row.get('REN_CODIGO') or row.get('CODIGO')
                nombre = row.get('nombre') or row.get('PRO_NOMBRE') or row.get('NOMBRE') or ''
                cantidad = row.get('stock') or row.get('cantidad') or row.get('STOCK') or 0
                if pd.notna(codigo) and pd.notna(cantidad):
                    conn.execute(
                        'INSERT INTO stock_snapshots (codigo,nombre,cantidad,fecha,fecha_carga) VALUES (?,?,?,?,?)',
                        (int(codigo), str(nombre), int(cantidad), fecha_stock, fecha_carga)
                    )
            conn.commit()
            conn.close()
            flash('Stock cargado correctamente')
            return redirect(url_for('index'))
        except Exception as e:
            flash(f'Error: {str(e)}')
    return render_template('cargar_stock.html')

@app.route('/generar-pedido', methods=['GET','POST'])
@login_required
def generar_pedido():
    conn = get_db()
    ultimo_stock = conn.execute('SELECT MAX(fecha_carga) FROM stock_snapshots').fetchone()[0]
    stock_dict = {}
    if ultimo_stock:
        for r in conn.execute('SELECT codigo, cantidad FROM stock_snapshots WHERE fecha_carga=?', (ultimo_stock,)):
            stock_dict[r['codigo']] = r['cantidad']
    conn.close()

    mes = int(request.args.get('mes', datetime.now().month % 12 + 1))
    anio = int(request.args.get('anio', datetime.now().year))
    
    resultados = calcular_pedido(mes, anio, stock_dict)
    total_apedir = sum(r['apedir'] for r in resultados if r['stock_act'] >= 0)
    criticos = [r for r in resultados if r['es_critico']]
    
    MESES = ['','Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre']
    
    return render_template('pedido.html',
        resultados=resultados, total_apedir=total_apedir,
        criticos=criticos, mes=mes, anio=anio, meses=MESES,
        tiene_stock=bool(stock_dict))

@app.route('/guardar-pedido', methods=['POST'])
@login_required
def guardar_pedido():
    datos = request.get_json()
    conn = get_db()
    conn.execute(
        'INSERT INTO pedidos (mes, año, fecha_generado, datos_json) VALUES (?,?,?,?)',
        (datos['mes'], datos['año'], datetime.now().isoformat(), json.dumps(datos['resultados']))
    )
    conn.commit()
    conn.close()
    return jsonify({'ok': True})

@app.route('/exportar-pedido/<int:mes>/<int:anio>')
@login_required
def exportar_pedido(mes, anio):
    conn = get_db()
    ultimo_stock = conn.execute('SELECT MAX(fecha_carga) FROM stock_snapshots').fetchone()[0]
    stock_dict = {}
    if ultimo_stock:
        for r in conn.execute('SELECT codigo, cantidad FROM stock_snapshots WHERE fecha_carga=?', (ultimo_stock,)):
            stock_dict[r['codigo']] = r['cantidad']
    conn.close()

    resultados = calcular_pedido(mes, anio, stock_dict)
    MESES = ['','Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre']

    wb = Workbook()
    ws = wb.active
    ws.title = f'Pedido {MESES[mes]} {anio}'

    # Estilos
    header_font = Font(name='Arial', bold=True, color='FFFFFF', size=11)
    header_fill = PatternFill('solid', start_color='1D3557')
    alerta_fill = PatternFill('solid', start_color='FCEBEB')
    alt_fill = PatternFill('solid', start_color='F8F9FA')
    border = Border(
        left=Side(style='thin', color='CCCCCC'),
        right=Side(style='thin', color='CCCCCC'),
        top=Side(style='thin', color='CCCCCC'),
        bottom=Side(style='thin', color='CCCCCC')
    )
    center = Alignment(horizontal='center', vertical='center')

    # Título
    ws.merge_cells('A1:I1')
    ws['A1'] = f'PEDIDO {MESES[mes].upper()} {anio} — BATERÍAS CADEN'
    ws['A1'].font = Font(name='Arial', bold=True, size=14, color='1D3557')
    ws['A1'].alignment = center
    ws.row_dimensions[1].height = 30

    ws['A2'] = f'Generado: {datetime.now().strftime("%d/%m/%Y %H:%M")}  |  Plazo límite: antes del 10/{mes:02d}/{anio}'
    ws['A2'].font = Font(name='Arial', italic=True, size=10, color='666666')
    ws.merge_cells('A2:I2')
    ws.row_dimensions[2].height = 18

    # Encabezados
    headers = ['Producto','Prom. hist.','Tend. 2026','Dem. proyectada','Stock actual','Stock seg. (7d)','Cob. tránsito','A PEDIR','Estado']
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = border
    ws.row_dimensions[4].height = 22

    # Datos
    for i, r in enumerate(resultados):
        row = i + 5
        estado = 'SIN STOCK' if r['stock_act'] == 0 else ('Stock crítico' if r['es_critico'] else 'OK')
        valores = [
            r['nombre'], r['hist_mes'],
            f"{round((r['factor_tend']-1)*100):+.0f}%",
            r['dem_proy'], r['stock_act'] if r['stock_act'] >= 0 else 'Sin dato',
            r['stock_seg'], r['cob_trans'], r['apedir'], estado
        ]
        for col, val in enumerate(valores, 1):
            cell = ws.cell(row=row, column=col, value=val)
            cell.font = Font(name='Arial', size=10)
            cell.border = border
            cell.alignment = Alignment(horizontal='center' if col > 1 else 'left', vertical='center')
            if r['es_critico']:
                cell.fill = alerta_fill
            elif i % 2 == 0:
                cell.fill = alt_fill
            if col == 8 and r['apedir'] > 0:
                cell.font = Font(name='Arial', size=10, bold=True, color='0F6E56')

    # Anchos
    anchos = [35,13,12,16,13,15,15,12,14]
    for i, w in enumerate(anchos, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # Totales
    total_row = len(resultados) + 6
    ws.cell(row=total_row, column=7, value='TOTAL:').font = Font(name='Arial', bold=True, size=11)
    total_val = ws.cell(row=total_row, column=8, value=sum(r['apedir'] for r in resultados if r['stock_act'] >= 0))
    total_val.font = Font(name='Arial', bold=True, size=12, color='0F6E56')

    # Hoja de alertas
    ws2 = wb.create_sheet('Alertas stock crítico')
    criticos = [r for r in resultados if r['es_critico']]
    ws2['A1'] = 'ALERTAS — STOCK BAJO MÍNIMO'
    ws2['A1'].font = Font(name='Arial', bold=True, size=13, color='A32D2D')
    hdrs2 = ['Producto','Stock actual','Stock mínimo (7d)','Déficit','Días de cobertura']
    for col, h in enumerate(hdrs2, 1):
        cell = ws2.cell(row=3, column=col, value=h)
        cell.font = Font(name='Arial', bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', start_color='A32D2D')
        cell.border = border
    for i, r in enumerate(criticos):
        deficit = r['stock_seg'] - r['stock_act']
        vals = [r['nombre'], r['stock_act'], r['stock_seg'], deficit, r['dias_cobertura']]
        for col, val in enumerate(vals, 1):
            cell = ws2.cell(row=i+4, column=col, value=val)
            cell.font = Font(name='Arial', size=10)
            cell.border = border
            cell.fill = alerta_fill
    for i, w in enumerate([35,14,18,12,16], 1):
        ws2.column_dimensions[get_column_letter(i)].width = w

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(output, as_attachment=True,
        download_name=f'Pedido_{MESES[mes]}_{anio}_BateriasCaden.xlsx',
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

@app.route('/historial')
@login_required
def historial():
    conn = get_db()
    pedidos = conn.execute('SELECT * FROM pedidos ORDER BY id DESC').fetchall()
    conn.close()
    MESES = ['','Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre']
    return render_template('historial.html', pedidos=pedidos, meses=MESES)

@app.context_processor
def inject_globals():
    return {'now': datetime.now().strftime('%d/%m/%Y'), 'today': datetime.now().strftime('%Y-%m-%d')}

@app.route('/descargar-template-stock')
@login_required
def descargar_template_stock():
    conn = get_db()
    skus = conn.execute('SELECT DISTINCT codigo, nombre FROM historial_ventas ORDER BY nombre').fetchall()
    conn.close()
    wb = Workbook()
    ws = wb.active
    ws.title = 'Stock'
    ws.append(['codigo','nombre','stock'])
    for row in skus:
        ws.append([row['codigo'], row['nombre'], 0])
    ws.column_dimensions['A'].width = 12
    ws.column_dimensions['B'].width = 38
    ws.column_dimensions['C'].width = 12
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(output, as_attachment=True,
        download_name='plantilla_stock.xlsx',
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

if __name__ == '__main__':
    init_db()
    app.run(debug=True, port=5000)
