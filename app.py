from flask import Flask, render_template, request, redirect, url_for, session, send_file, jsonify, after_this_request
from werkzeug.utils import secure_filename
import pandas as pd
import os
import json
import threading
import uuid
from datetime import datetime
import traceback
import win32com.client as win32
import pythoncom
import time
import psutil
from openpyxl import load_workbook

app = Flask(__name__)
app.secret_key = 'clave_secreta_segura'
app.config['EXECUTION_TIMEOUT'] = 600

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_FOLDER = os.path.join(BASE_DIR, 'uploads')

os.makedirs(UPLOAD_FOLDER, exist_ok=True)

app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['ALLOWED_EXTENSIONS'] = {'xlsx', 'xls'}

# Almacén de trabajos en memoria
jobs = {}

# --------------------------------------
# Funciones de utilidad
# --------------------------------------
def kill_excel_processes():
    for proc in psutil.process_iter():
        try:
            if proc.name().lower() == 'excel.exe':
                proc.kill()
        except:
            pass
    time.sleep(0.3)

JSON_DIR = os.path.join(BASE_DIR, 'json')

def load_users():
    try:
        with open(os.path.join(JSON_DIR, 'users.json')) as f:
            return json.load(f)
    except FileNotFoundError:
        return {'admin': 'Diguar2025', 'usuario1': 'abcd'}

def load_usage_data():
    try:
        with open(os.path.join(JSON_DIR, 'Uso_BI.json'), 'r', encoding='utf-8') as f:
            bi_data = json.load(f)
        with open(os.path.join(JSON_DIR, 'Uso_BV.json'), 'r', encoding='utf-8') as f:
            bv_data = json.load(f)
        return bi_data, bv_data
    except Exception as e:
        print(f"Error cargando JSONs: {str(e)}")
        return [], []

USERS = load_users()
USO_BI, USO_BV = load_usage_data()

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in app.config['ALLOWED_EXTENSIONS']

def output_path_for(name):
    """Ruta temporal de salida en uploads (se borra al descargar)."""
    return os.path.join(app.config['UPLOAD_FOLDER'], f"out_{uuid.uuid4().hex}_{name}")

# --------------------------------------
# Procesamiento Excel (lógica original)
# --------------------------------------
def procesar_bi_bv(filepath):
    try:
        wb = load_workbook(filename=filepath)
        sheet = wb["TRABAJADO"]

        bi_artistas = {str(item['INTERPRETE']).upper().strip() for item in USO_BI}
        bv_artistas = {str(item['INTERPRETE']).upper().strip() for item in USO_BV}

        col_tipo_uso = None
        col_artista = None
        col_observacion = None

        for cell in sheet[1]:
            if cell.value == "TIPOS DE USO":
                col_tipo_uso = cell.column - 1
            elif cell.value == "ARTISTA":
                col_artista = cell.column - 1
            elif cell.value == "OBSERVACION":
                col_observacion = cell.column - 1

        if col_tipo_uso is None or col_artista is None:
            raise ValueError("No se encontraron las columnas requeridas")

        for row in sheet.iter_rows(min_row=2):
            artista = str(row[col_artista].value).upper().strip() if row[col_artista].value else ""
            in_bi = artista in bi_artistas
            in_bv = artista in bv_artistas

            if in_bi and not in_bv:
                valor = "BI"
            elif in_bv and not in_bi:
                valor = "BV"
            elif in_bi and in_bv:
                valor = "AMBOS"
            else:
                valor = ""

            row[col_tipo_uso].value = valor

            # Punto 2: marcar INCIDENTAL en OBSERVACION para filas BI
            if valor == "BI" and col_observacion is not None:
                if not row[col_observacion].value:
                    row[col_observacion].value = "INCIDENTAL"

        wb.save(filepath)

    except Exception as e:
        raise Exception(f"Error en procesar_bi_bv: {str(e)}\n{traceback.format_exc()}")


def procesar_interprete_obra(filepath):
    try:
        with open(os.path.join(JSON_DIR, 'INTERPRE_DEV.json'), 'r', encoding='utf-8') as f:
            interpretes = json.load(f)
        with open(os.path.join(JSON_DIR, 'OBRA_DEP.json'), 'r', encoding='utf-8') as f:
            obras = json.load(f)

        map_interprete = {
            str(i['INTERPRETE_ORIGINAL']).upper().strip(): i
            for i in interpretes
            if i.get('INTERPRETE_ORIGINAL')
        }
        map_obra = {
            str(o['OBRA_ORIGINAL']).upper().strip(): o.get('OBRA_DEPURADA', '')
            for o in obras
            if o.get('OBRA_ORIGINAL')
        }

        wb = load_workbook(filepath)
        sheet = wb["TRABAJADO"]

        headers = {str(cell.value).strip(): cell.column - 1 for cell in sheet[1]}
        col_artista = headers.get("ARTISTA")
        col_obra = headers.get("OBRA")
        col_autor = headers.get("AUTOR")

        if col_artista is None or col_obra is None or col_autor is None:
            raise ValueError("No se encontraron las columnas ARTISTA, OBRA o AUTOR después de la macro")

        for row in sheet.iter_rows(min_row=2):
            artista = str(row[col_artista].value).upper().strip() if row[col_artista].value else ""
            obra = str(row[col_obra].value).upper().strip() if row[col_obra].value else ""

            info = map_interprete.get(artista)
            if info:
                row[col_artista].value = info.get("INTERPRETE_PRINCIPAL_DEPURADO", artista)
                secundario = info.get("INTERPRETE_SECUNDARIO_DEPURADO")
                if secundario:
                    row[col_autor].value = secundario

            obra_dep = map_obra.get(obra)
            if obra_dep:
                row[col_obra].value = obra_dep

        wb.save(filepath)

    except Exception as e:
        raise Exception(f"Error en procesar_interprete_obra: {str(e)}\n{traceback.format_exc()}")


ERROR_VALS = {
    '#ref!', '#¡ref!', '#value!', '#¡valor!', '#name?', '#¿nombre?',
    '#div/0!', '#¡div/0!', '#n/a', '#num!', '#¡num!', '#null!', '#¡nulo!'
}

def es_vacio_o_error(val):
    if val is None:
        return True
    s = str(val).strip()
    return s == '' or s.lower() in ERROR_VALS


def limpiar_filas_vacias(filepath):
    """
    La limpieza de filas vacías (ARTISTA/OBRA) ahora se hace dentro del VBA,
    donde Excel actualiza los hipervínculos automáticamente al eliminar filas.
    Esta función se mantiene por compatibilidad pero ya no hace nada.
    """
    pass


def _job_step(job_id, step, substep):
    """Actualiza el sub-paso visible en la barra de progreso."""
    if job_id and job_id in jobs:
        jobs[job_id]['step']    = step
        jobs[job_id]['substep'] = substep


def ejecutar_macro_en_excel(filepath, original_name=None, job_id=None, file_idx=0):
    excel = None
    workbook = None
    try:
        kill_excel_processes()
        pythoncom.CoInitialize()

        excel = win32.DispatchEx('Excel.Application')
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.AutomationSecurity = 1

        workbook = excel.Workbooks.Open(os.path.abspath(filepath))

        # Punto 1: eliminar hoja "Statistic" si existe
        for i in range(1, workbook.Sheets.Count + 1):
            if workbook.Sheets(i).Name.strip().lower() == 'statistic':
                workbook.Sheets(i).Delete()
                break

        vba_code = """
Sub MacroAutomaticos()
    Dim lastRow As Long

    ' Eliminar columna D
    Columns("D:D").Delete Shift:=xlToLeft

    ' El resto de tu código continuará aquí
    Columns("D:D").Delete Shift:=xlToLeft
    Range("A1").Select
    ActiveCell.FormulaR1C1 = "PLANILLA"
    Range("B1").Select
    ActiveCell.FormulaR1C1 = "CANAL"
    Range("C1").Select
    ActiveCell.FormulaR1C1 = "FECHA"
    Range("D1").Select
    ActiveCell.FormulaR1C1 = "OBRA"
    Range("E1").Select
    ActiveCell.FormulaR1C1 = "ARTISTA"
    Columns("E:E").Select
    Selection.Insert Shift:=xlToRight
    Range("E1").Select
    ActiveCell.FormulaR1C1 = "AUTOR"
    Columns("D:D").Select
    Selection.Insert Shift:=xlToRight
    Selection.Insert Shift:=xlToRight
    Selection.Insert Shift:=xlToRight
    Range("D1").Select
    ActiveCell.FormulaR1C1 = "HORA INICIAL"
    Range("E1").Select
    ActiveCell.FormulaR1C1 = "HORA FINAL"
    Range("F1").Select
    ActiveCell.FormulaR1C1 = "DURACION"
    Range("C2").Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.TextToColumns Destination:=Range("C2"), DataType:=xlFixedWidth, _
        FieldInfo:=Array(Array(0, 1), Array(10, 1)), TrailingMinusNumbers:=True

    ' Detectar la ultima fila real de datos (evita AutoFill hasta 50000 y los #REF!)
    lastRow = Cells(Rows.Count, "C").End(xlUp).Row
    If lastRow < 2 Then lastRow = 2

    Range("F2").Select
    ActiveCell.FormulaR1C1 = "=RC[6]/86400"
    Range("F2").Select
    Selection.AutoFill Destination:=Range("F2:F" & lastRow)
    Range("F2:F" & lastRow).Select
    Columns("F:F").Select
    Selection.NumberFormat = "h:mm:ss;@"
    Range("E2").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=RC[-1]+RC[1]"
    Range("E2").Select
    Selection.AutoFill Destination:=Range("E2:E" & lastRow)
    Range("E2:E" & lastRow).Select
    Range("D1:F1").Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.Copy
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Selection.End(xlUp).Select
    Application.CutCopyMode = False
    Range("C1").Select
    Selection.End(xlToLeft).Select
    Columns("J:O").Select
    Selection.Delete Shift:=xlToLeft
    Range("J1").Select
    ActiveCell.FormulaR1C1 = "LABEL"
    Columns("K:K").Select
    Selection.Delete Shift:=xlToLeft
    Columns("M:M").Select
    Selection.Cut
    Range("L1").Select
    Selection.Insert Shift:=xlToRight
    Columns("M:M").Select
    Range(Selection, Selection.End(xlToRight)).Select
    Range(Selection, Selection.End(xlToRight)).Select
    Selection.Delete Shift:=xlToLeft
    Range("K1:L1").Select
    Range("L1").Activate
    Selection.End(xlToLeft).Select
    Selection.End(xlToLeft).Select
    Columns("B:B").Select
    Selection.Insert Shift:=xlToRight
    Range("B1").Select
    ActiveCell.FormulaR1C1 = "OBSERVACION"
    Range("B1").Select
    Columns("B:B").EntireColumn.AutoFit
    Columns("H:J").Select
    Selection.Cut
    Columns("H:K").Select
    Application.CutCopyMode = False
    Selection.Cut
    Range("C1").Select
    Selection.Insert Shift:=xlToRight
    Columns("I:K").Select
    Selection.Cut
    Selection.End(xlToLeft).Select
    Range("G1").Select
    Selection.Insert Shift:=xlToRight
    Columns("J:J").Select
    Selection.Insert Shift:=xlToRight
    Range("J1").Select
    ActiveCell.FormulaR1C1 = "TIPOS DE USO"
    Range("J2").Select
    ActiveCell.FormulaR1C1 = "BV"
    Range("J2").Select
    Selection.Copy
    Range("I2").Select
    Selection.End(xlDown).Select
    Range("J" & lastRow).Select
    ActiveSheet.Paste
    Application.CutCopyMode = False
    Selection.Copy
    Range(Selection, Selection.End(xlUp)).Select
    ActiveSheet.Paste
    Application.CutCopyMode = False
    With Selection
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlBottom
        .WrapText = False
        .Orientation = 0
        .AddIndent = False
        .IndentLevel = 0
        .ShrinkToFit = False
        .ReadingOrder = xlContext
        .MergeCells = False
    End With
    Selection.End(xlUp).Select
    Columns("K:K").Select
    Selection.Insert Shift:=xlToRight
    Selection.Insert Shift:=xlToRight
    Selection.Insert Shift:=xlToRight
    Range("K1").Select
    ActiveCell.FormulaR1C1 = "CONCEPTO"
    Range("L1").Select
    ActiveCell.FormulaR1C1 = "PROGRAMA"
    Range("O1").Select
    ActiveCell.FormulaR1C1 = "FECHA DE GRABACION"
    Columns("O:O").Select
    Selection.Cut
    Range("M1").Select
    Selection.Insert Shift:=xlToRight
    Range("N1").Select
    ActiveCell.FormulaR1C1 = "SONADAS"
    Columns("O:O").Select
    Selection.Insert Shift:=xlToRight
    Range("O1").Select
    ActiveCell.FormulaR1C1 = "COD SGS"
    Columns("P:P").Select
    Selection.Insert Shift:=xlToRight
    Range("P1").Select
    ActiveCell.FormulaR1C1 = "CALC BASE"
    Columns("R:R").Select
    Selection.Insert Shift:=xlToRight
    Range("R1").Select
    Selection.NumberFormat = "h:mm:ss;@"
    ActiveCell.FormulaR1C1 = "PLANILLA"
    Range("R1").Select
    Range(Selection, Selection.End(xlToLeft)).Select
    With Selection
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlBottom
        .WrapText = False
        .Orientation = 0
        .AddIndent = False
        .IndentLevel = 0
        .ShrinkToFit = False
        .ReadingOrder = xlContext
        .MergeCells = False
    End With
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorDark1
        .TintAndShade = -0.149998474074526
        .PatternTintAndShade = 0
    End With
    Range("S1").Select
    Range(Selection, Selection.End(xlToRight)).Select
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .Color = 5296274
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
    Range("T1").Select
    Range(Selection, Selection.End(xlToLeft)).Select
    Selection.Font.Bold = True
    With Selection
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlBottom
        .WrapText = False
        .Orientation = 0
        .AddIndent = False
        .IndentLevel = 0
        .ShrinkToFit = False
        .ReadingOrder = xlContext
        .MergeCells = False
    End With
    Selection.End(xlToLeft).Select
    Range("D2").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=UPPER(RC[-1])"
    Range("D2").Select
    Selection.AutoFill Destination:=Range("D2:D" & lastRow)
    Range("D2:D" & lastRow).Select
    Range("J2").Select
    Selection.End(xlToLeft).Select
    Range("D2").Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.Copy
    Selection.End(xlUp).Select
    Range("C2").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Range("D2").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = ""
    Range("D3").Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.ClearContents
    Range("D2").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=UPPER(RC[1])"
    Range("D2").Select
    Selection.AutoFill Destination:=Range("D2:D" & lastRow)
    Range("D2:D" & lastRow).Select
    Selection.Copy
    Range("E2").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Range("D2").Select
    Range(Selection, Selection.End(xlDown)).Select
    Application.CutCopyMode = False
    Selection.ClearContents
    Range("D2").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=UPPER(RC[2])"
    Range("D2").Select
    Selection.AutoFill Destination:=Range("D2:D" & lastRow)
    Range("D2:D" & lastRow).Select
    Selection.Copy
    Range("F2").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Range("D2").Select
    Range(Selection, Selection.End(xlDown)).Select
    Application.CutCopyMode = False
    Selection.ClearContents
    Range("D1").Select
    Selection.End(xlToLeft).Select
    Selection.CurrentRegion.Select
    With Selection.Font
        .Name = "Abadi"
        .Size = 10
        .Strikethrough = False
        .Superscript = False
        .Subscript = False
        .OutlineFont = False
        .Shadow = False
        .TintAndShade = 0
    End With
    Range("A2").Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.ClearContents
    Range("A2").Select
    ActiveCell.FormulaR1C1 = "1"
    Range("A3").Select
    ActiveCell.FormulaR1C1 = "2"
    Range("A4").Select
    ActiveCell.FormulaR1C1 = "3"
    Range("A5").Select
    ActiveCell.FormulaR1C1 = "4"
    Range("A6").Select
    ActiveCell.FormulaR1C1 = "5"
    Range("A6").Select
    Selection.End(xlUp).Select
    Range("A2").Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.AutoFill Destination:=Range("A2:A" & lastRow)
    Range("A2:A" & lastRow).Select
    With Selection
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlBottom
        .WrapText = False
        .Orientation = 0
        .AddIndent = False
        .IndentLevel = 0
        .ShrinkToFit = False
        .ReadingOrder = xlContext
        .MergeCells = False
    End With
    Columns("A:A").EntireColumn.AutoFit
    Range("D2").Select
    Sheets("All Results").Select
    Sheets("All Results").Name = "TRABAJADO"

    ' ── Eliminar filas donde ARTISTA u OBRA esten vacios ──────────────────────
    Dim wsT As Worksheet
    Set wsT = ActiveSheet

    Dim colA As Integer, colO As Integer
    colA = 0 : colO = 0
    Dim ci As Integer
    For ci = 1 To wsT.Cells(1, wsT.Columns.Count).End(xlToLeft).Column
        If wsT.Cells(1, ci).Value = "ARTISTA" Then colA = ci
        If wsT.Cells(1, ci).Value = "OBRA"    Then colO = ci
    Next ci

    If colA > 0 And colO > 0 Then
        Dim finalRow As Long
        finalRow = wsT.Cells(wsT.Rows.Count, colA).End(xlUp).Row
        Dim ri As Long
        For ri = finalRow To 2 Step -1
            If Trim(CStr(wsT.Cells(ri, colA).Value)) = "" Or _
               Trim(CStr(wsT.Cells(ri, colO).Value)) = "" Then
                wsT.Rows(ri).Delete
            End If
        Next ri
    End If
    ' ──────────────────────────────────────────────────────────────────────────

    Range("D10").Select
End Sub
"""
        _job_step(job_id, file_idx * 4 + 1, 'Ejecutando macro Excel…')
        vba_module = workbook.VBProject.VBComponents.Add(1)
        vba_module.CodeModule.AddFromString(vba_code)
        excel.Application.Run("MacroAutomaticos")

        # Guardar con el nombre exacto del archivo subido
        output_path = output_path_for(original_name) if original_name else \
                      os.path.join(app.config['CLEANED_FOLDER'], f"procesado_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")

        workbook.SaveAs(os.path.abspath(output_path), FileFormat=51)
        workbook.Close(False)
        excel.Quit()
        time.sleep(0.8)

        # Limpiar primero: así las siguientes funciones solo ven filas reales (mucho más rápido)
        _job_step(job_id, file_idx * 4 + 2, 'Eliminando filas vacías y errores…')
        limpiar_filas_vacias(output_path)

        _job_step(job_id, file_idx * 4 + 3, 'Clasificando BI / BV…')
        procesar_bi_bv(output_path)

        _job_step(job_id, file_idx * 4 + 4, 'Depurando artistas y obras…')
        procesar_interprete_obra(output_path)

        return output_path

    except Exception as e:
        raise Exception(f"Error en ejecutar_macro_en_excel: {str(e)}\n{traceback.format_exc()}")
    finally:
        try:
            if workbook:
                workbook.Close(False)
            if excel:
                excel.Quit()
        except:
            pass
        pythoncom.CoUninitialize()
        kill_excel_processes()


# --------------------------------------
# Procesamiento en segundo plano (lotes)
# --------------------------------------
STEPS_PER_FILE = 4   # macro, limpiar, bi_bv, interprete

def process_files_background(job_id, file_infos):
    """file_infos: lista de (temp_path, original_name)"""
    n = len(file_infos)
    jobs[job_id].update({
        'total':        n * STEPS_PER_FILE,
        'files_total':  n,
        'files_done':   0,
        'current':      0,
        'step':         0,
        'substep':      'Iniciando…',
        'results':      [],
        'errors':       [],
    })

    for idx, (temp_path, original_name) in enumerate(file_infos):
        jobs[job_id]['current_file'] = original_name
        try:
            output_path = ejecutar_macro_en_excel(temp_path, original_name, job_id, idx)
            try:
                os.remove(temp_path)
            except:
                pass
            jobs[job_id]['results'].append({
                'original_name': original_name,
                'output_path':   output_path,   # ruta completa para download/preview
            })
        except Exception as e:
            try:
                os.remove(temp_path)
            except:
                pass
            jobs[job_id]['errors'].append({'file': original_name, 'error': str(e)})

        jobs[job_id]['files_done'] = idx + 1
        jobs[job_id]['current']    = (idx + 1) * STEPS_PER_FILE

    jobs[job_id]['status']       = 'done'
    jobs[job_id]['current_file'] = None
    jobs[job_id]['substep']      = 'Completado'


# --------------------------------------
# Rutas Flask
# --------------------------------------
@app.route('/')
def home():
    if 'username' in session:
        return redirect(url_for('upload_file'))
    return redirect(url_for('login'))


@app.route('/login', methods=['GET', 'POST'])
def login():
    error = None
    if request.method == 'POST':
        username = request.form.get('username')
        password = request.form.get('password')
        if not username or not password:
            error = 'Usuario y contraseña requeridos'
        elif USERS.get(username) == password:
            session['username'] = username
            return redirect(url_for('upload_file'))
        else:
            error = 'Credenciales inválidas'
    return render_template('login.html', error=error)


@app.route('/logout')
def logout():
    session.pop('username', None)
    return redirect(url_for('login'))


@app.route('/upload', methods=['GET', 'POST'])
def upload_file():
    if 'username' not in session:
        return redirect(url_for('login'))

    if request.method == 'POST':
        files = request.files.getlist('files')
        if not files or all(f.filename == '' for f in files):
            return render_template('error.html', error_message="No se seleccionaron archivos")

        invalid = [f.filename for f in files if f.filename and not allowed_file(f.filename)]
        if invalid:
            return render_template('error.html',
                                   error_message=f"Archivos no permitidos: {', '.join(invalid)}. Solo .xlsx / .xls")

        file_infos = []
        for f in files:
            if f.filename == '':
                continue
            original_name = secure_filename(f.filename)
            # Asegurar extensión .xlsx
            if not original_name.lower().endswith('.xlsx'):
                base = os.path.splitext(original_name)[0]
                original_name = base + '.xlsx'
            temp_path = os.path.join(app.config['UPLOAD_FOLDER'], f"tmp_{uuid.uuid4().hex}_{original_name}")
            f.save(temp_path)
            file_infos.append((temp_path, original_name))

        job_id = uuid.uuid4().hex
        jobs[job_id] = {
            'status': 'processing',
            'total': len(file_infos),
            'current': 0,
            'current_file': file_infos[0][1] if file_infos else None,
            'results': [],
            'errors': [],
        }

        t = threading.Thread(target=process_files_background, args=(job_id, file_infos), daemon=True)
        t.start()

        return redirect(url_for('progress', job_id=job_id))

    return render_template('upload.html')


@app.route('/progress/<job_id>')
def progress(job_id):
    if 'username' not in session:
        return redirect(url_for('login'))
    if job_id not in jobs:
        return render_template('error.html', error_message="Trabajo no encontrado")
    return render_template('progress.html', job_id=job_id)


@app.route('/progress_status/<job_id>')
def progress_status(job_id):
    if job_id not in jobs:
        return jsonify({'status': 'not_found'})
    job = jobs[job_id]
    total = job.get('total', 1)
    step  = job.get('step', job.get('current', 0))
    pct   = min(int((step / total) * 100), 99) if job['status'] != 'done' else 100
    return jsonify({
        'status':       job['status'],
        'percent':      pct,
        'substep':      job.get('substep', ''),
        'current_file': job.get('current_file'),
        'files_done':   job.get('files_done', 0),
        'files_total':  job.get('files_total', 1),
    })


@app.route('/results/<job_id>')
def results(job_id):
    if 'username' not in session:
        return redirect(url_for('login'))
    if job_id not in jobs or jobs[job_id]['status'] != 'done':
        return redirect(url_for('progress', job_id=job_id))
    job = jobs[job_id]
    return render_template('results.html', results=job['results'], errors=job['errors'])


@app.route('/preview/<path:filepath_encoded>')
def preview(filepath_encoded):
    if 'username' not in session:
        return redirect(url_for('login'))

    filepath = filepath_encoded
    if not os.path.exists(filepath):
        return render_template('error.html', error_message="Archivo no encontrado")

    original_name = os.path.basename(filepath).split('_', 2)[-1]

    try:
        wb = load_workbook(filepath)
        sheet = wb["TRABAJADO"]

        html_table = "<table class='preview-table'>"
        for row in sheet.iter_rows(max_row=50):
            html_table += "<tr>"
            for cell in row:
                value = cell.value if cell.value is not None else ""
                if cell.hyperlink:
                    value = f"<a href='{cell.hyperlink.target}'>{value}</a>"
                html_table += f"<td>{value}</td>"
            html_table += "</tr>"
        html_table += "</table>"

        return render_template('preview.html', tables=html_table, filename=original_name,
                               filepath=filepath)
    except Exception as e:
        return render_template('error.html', error_message=f"Error generando vista previa: {str(e)}")


@app.route('/download/<path:filepath_encoded>')
def download(filepath_encoded):
    if 'username' not in session:
        return redirect(url_for('login'))

    filepath = filepath_encoded  # ruta absoluta guardada en el job
    if not os.path.exists(filepath):
        return render_template('error.html', error_message="Archivo no encontrado")

    original_name = os.path.basename(filepath).split('_', 2)[-1]  # quita "out_<uuid>_"

    @after_this_request
    def borrar_despues(response):
        try:
            os.remove(filepath)
        except Exception:
            pass
        return response

    return send_file(filepath, as_attachment=True, download_name=original_name)


if __name__ == '__main__':
    kill_excel_processes()
    app.run(debug=True)
