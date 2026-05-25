#!/usr/bin/env python3
"""
Checklist Scouting Hot Sale 2026 — Google Sheets / Excel Online ready.
Uso: uv run --with openpyxl generate_excel.py
"""
import shutil
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.formatting.rule import Rule

# ── Paleta ───────────────────────────────────────────────────────────────────
BLUE      = '0053E2'
BLUE_LT   = 'D6E4FF'
YELLOW    = 'FFC220'
GREEN     = '2A8703'
GREEN_LT  = 'D6EDCF'
RED       = 'EA1100'
RED_LT    = 'FADADD'
ORANGE    = '995213'
ORANGE_LT = 'FFF0CC'
GRAY_ROW  = 'F5F7FF'
GRAY_TXT  = '555555'
WHITE     = 'FFFFFF'
DARK      = '1A1A1A'

def fill(c): return PatternFill('solid', fgColor=c)
def font(c=DARK, sz=10, bold=False, italic=False):
    return Font(color=c, size=sz, bold=bold, italic=italic, name='Calibri')
def align(h='left', v='center', wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)
def border_all():
    s = Side(style='thin', color='C9C9C9')
    return Border(left=s, right=s, top=s, bottom=s)
def border_bottom():
    s = Side(style='thin', color='0053E2')
    return Border(bottom=s)

# ── Materiales ────────────────────────────────────────────────────────────────
ITEMS = [
    # (Sección, Material, Ubicación)
    ('🏪 Fachada',                     'Lona Fachada',                  'Fachada de la tienda'),
    ('🚪 Accesos',                     'Aéreo Entrada',                  'Accesos de la tienda'),
    ('🚪 Accesos',                     'Torre de Entrada',               'Accesos de la tienda'),
    ('🚪 Accesos',                     'Backer Grande Ad Match',         'Accesos de la tienda'),
    ('🛒 Action Alley',                'Aéreo Pasillo',                  'Action Alley'),
    ('🛒 Action Alley',                'Laterales M6',                   'Action Alley – Tren de pantallas'),
    ('🛒 Action Alley',                'Laterales Grandes',              'Action Alley – Góndolas'),
    ('📱 Electrónica',                 'Aéreo Electrónica y Telefonía',  'Electrónica y Telefonía'),
    ('📱 Electrónica',                 'Dangler Ad Match',               'Electrónica, Hogar y Línea Blanca'),
    ('📱 Electrónica',                 'Imán CE – Catálogo Extendido',   'Electrónica, Hogar y Línea Blanca'),
    ('📱 Electrónica',                 'Fag Tag',                        'Electrónica'),
    ('📱 Electrónica',                 'Dangler Pantalla',               'Mesas de TVs'),
    ('🍳 Línea Blanca',                'Maxi-Imanes',                    'Línea Blanca y Electrónica'),
    ('🍳 Línea Blanca',                'Imán Producto de Exhibición',    'Línea Blanca'),
    ('🍳 Línea Blanca',                'Panza',                          'Línea Blanca'),
    ('🏠 Hogar',                       'Aéreo Envío Sin Costo',          'Departamento de Hogar'),
    ('👕 Ropa',                        'Aéreo Ropa – 18 MSI',            'Ropa – inicio (frente a cajas)'),
    ('👕 Ropa',                        'Aéreo Ropa – Promo Skip',        'Ropa – final (lado consumibles)'),
    ('📲 Telefonía',                   'Banderas Telefonía',             'Telefonía'),
    ('💻 Kiosco',                      'Copete Laptop',                  'Kiosco'),
    ('💻 Kiosco',                      'Flecha Kiosco (si aplica)',      'Isla de .com'),
    ('🔋 Baterías y Llantas',          'Backer Chico – Baterías',        'Exhibición Baterías y Llantas'),
    ('🏷️ Señalización – Img. Nueva',   'Insertos Chicos',                'Toda la tienda'),
    ('🏷️ Señalización – Img. Nueva',   'Insertos Grandes',               'Toda la tienda'),
    ('🏷️ Señalización – Img. Vieja',   'Insertos Chicos',                'Toda la tienda'),
    ('🏷️ Señalización – Img. Vieja',   'Backers Chicos',                 'Action Alley'),
    ('🏷️ Señalización – Img. Vieja',   'Backers Grandes',                'Action Alley'),
    ('🏷️ Señalización – Img. Vieja',   'Backers Grandes – Agotados',     'Action Alley'),
]

STATUS_LIST = '"✅ OK,❌ Faltante,⚠️ Incorrecto,➖ N/A"'
TIPO_LIST   = '"🆕 Imagen Nueva,🏪 Imagen Vieja"'

def build():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Checklist'

    # ── Anchos ───────────────────────────────────────────────────────────────
    ws.column_dimensions['A'].width = 28   # Sección
    ws.column_dimensions['B'].width = 30   # Material
    ws.column_dimensions['C'].width = 28   # Ubicación
    ws.column_dimensions['D'].width = 14   # Estatus  ← dropdown
    ws.column_dimensions['E'].width = 34   # Comentarios

    # ════════════════════════════════════════════════════════════════════════
    # FILA 1 — Título
    # ════════════════════════════════════════════════════════════════════════
    ws.row_dimensions[1].height = 36
    ws.merge_cells('A1:E1')
    c = ws['A1']
    c.value     = '  🛒  Walmart  |  Scouting Hot Sale 2026  —  Checklist de Materiales'
    c.fill      = fill(BLUE)
    c.font      = Font(bold=True, color=YELLOW, size=14, name='Calibri')
    c.alignment = align()

    # FILA 2 — Vigencia
    ws.row_dimensions[2].height = 16
    ws.merge_cells('A2:E2')
    c = ws['A2']
    c.value     = '  Vigencia HOT SALE: 25 de Mayo al 2 de Junio de 2026  |  Instrucciones en pestaña ➡️'
    c.fill      = fill('003EB3')
    c.font      = Font(color='B3C9FF', size=8, name='Calibri')
    c.alignment = align()

    # ════════════════════════════════════════════════════════════════════════
    # FILAS 3-8 — Datos de la visita
    # ════════════════════════════════════════════════════════════════════════
    ws.row_dimensions[3].height = 6

    INFO = [
        (4, '# Tienda',      'B4', 'C4'),
        (5, 'Nombre / Ciudad','B5', 'C5'),
        (6, 'Auditor',       'B6', 'C6'),
        (7, 'Fecha',         'B7', 'C7'),
    ]
    for row, label, val_start, val_end in INFO:
        ws.row_dimensions[row].height = 22
        lc = ws[f'A{row}']
        lc.value     = label
        lc.font      = font(GRAY_TXT, 9, bold=True)
        lc.alignment = align(h='right')

        ws.merge_cells(f'{val_start}:{val_end}')
        vc = ws[val_start]
        vc.font      = font(DARK, 11)
        vc.alignment = align()
        vc.border    = border_bottom()

    # Tipo de imagen — dropdown
    ws.row_dimensions[8].height = 22
    lc = ws['A8']
    lc.value     = 'Tipo de imagen'
    lc.font      = font(GRAY_TXT, 9, bold=True)
    lc.alignment = align(h='right')

    ws.merge_cells('B8:C8')
    vc = ws['B8']
    vc.value     = '🆕 Imagen Nueva'
    vc.font      = font(BLUE, 11, bold=True)
    vc.alignment = align()
    vc.border    = border_bottom()

    tipo_dv = DataValidation(type='list', formula1=TIPO_LIST, showDropDown=False)
    tipo_dv.sqref = 'B8'
    ws.add_data_validation(tipo_dv)

    ws.row_dimensions[9].height = 6

    # ════════════════════════════════════════════════════════════════════════
    # FILA 10 — Encabezados de la tabla
    # ════════════════════════════════════════════════════════════════════════
    ws.row_dimensions[10].height = 26
    HEADERS = ['Sección', 'Material', 'Ubicación', 'Estatus ▾', 'Comentarios']
    for col, h in enumerate(HEADERS, 1):
        c = ws.cell(row=10, column=col, value=h)
        c.fill      = fill(BLUE)
        c.font      = font(WHITE, 10, bold=True)
        c.alignment = align(h='center')
        c.border    = border_all()

    ws.freeze_panes = 'A11'

    # ════════════════════════════════════════════════════════════════════════
    # FILAS DE MATERIALES
    # ════════════════════════════════════════════════════════════════════════
    status_dv = DataValidation(type='list', formula1=STATUS_LIST, showDropDown=False,
                               showErrorMessage=True,
                               errorTitle='Valor inválido',
                               error='Elige: ✅ OK, ❌ Faltante, ⚠️ Incorrecto o ➖ N/A')
    ws.add_data_validation(status_dv)

    prev_sec = None
    for i, (sec, mat, ubi) in enumerate(ITEMS):
        row = 11 + i
        ws.row_dimensions[row].height = 22
        shade = (i % 2 == 0)
        bg    = GRAY_ROW if shade else WHITE

        # Sección — solo mostrar cuando cambia
        sec_cell = ws.cell(row=row, column=1, value=sec if sec != prev_sec else '')
        sec_cell.fill      = fill(BLUE_LT if sec != prev_sec else bg)
        sec_cell.font      = font(BLUE, 9, bold=True)
        sec_cell.alignment = align(wrap=True)
        sec_cell.border    = border_all()
        prev_sec = sec

        # Material
        mat_cell = ws.cell(row=row, column=2, value=mat)
        mat_cell.fill      = fill(bg)
        mat_cell.font      = font(DARK, 10, bold=True)
        mat_cell.alignment = align(wrap=True)
        mat_cell.border    = border_all()

        # Ubicación
        ubi_cell = ws.cell(row=row, column=3, value=ubi)
        ubi_cell.fill      = fill(bg)
        ubi_cell.font      = font(GRAY_TXT, 9)
        ubi_cell.alignment = align(wrap=True)
        ubi_cell.border    = border_all()

        # Estatus — dropdown vacío
        est_cell = ws.cell(row=row, column=4, value='')
        est_cell.fill      = fill(WHITE)
        est_cell.font      = font(DARK, 10, bold=True)
        est_cell.alignment = align(h='center')
        est_cell.border    = border_all()
        status_dv.add(est_cell)

        # Comentarios
        cmt_cell = ws.cell(row=row, column=5, value='')
        cmt_cell.fill      = fill(WHITE)
        cmt_cell.font      = font(GRAY_TXT, 9)
        cmt_cell.alignment = align(wrap=True)
        cmt_cell.border    = border_all()

    # ── Formato condicional por estatus ───────────────────────────────────────
    est_range = f'D11:D{10 + len(ITEMS)}'
    for keyword, bg_c, fg_c in [('OK', GREEN_LT, GREEN), ('Faltante', RED_LT, RED), ('Incorrecto', ORANGE_LT, ORANGE)]:
        ds   = DifferentialStyle(fill=PatternFill('solid', fgColor=bg_c),
                                 font=Font(bold=True, color=fg_c, size=10, name='Calibri'))
        rule = Rule(type='containsText', operator='containsText', text=keyword, dxf=ds)
        rule.formula = [f'NOT(ISERROR(SEARCH("{keyword}",D11)))']
        ws.conditional_formatting.add(est_range, rule)

    # ── Fila de resumen ───────────────────────────────────────────────────────
    last = 10 + len(ITEMS)
    sum_row = last + 1
    ws.row_dimensions[sum_row].height = 22
    ws.merge_cells(f'A{sum_row}:C{sum_row}')
    sc = ws[f'A{sum_row}']
    sc.value     = 'RESUMEN'
    sc.fill      = fill(BLUE)
    sc.font      = font(WHITE, 10, bold=True)
    sc.alignment = align(h='center')
    sc.border    = border_all()

    ws.merge_cells(f'D{sum_row}:E{sum_row}')
    rc = ws[f'D{sum_row}']
    rc.value     = (f'=COUNTIF(D11:D{last},"*OK*")&" ✅   "'
                    f'&COUNTIF(D11:D{last},"*Faltante*")&" ❌   "'
                    f'&COUNTIF(D11:D{last},"*Incorrecto*")&" ⚠️   de {len(ITEMS)} materiales"')
    rc.fill      = fill(BLUE_LT)
    rc.font      = font(BLUE, 10, bold=True)
    rc.alignment = align(h='center')
    rc.border    = border_all()

    # ════════════════════════════════════════════════════════════════════════
    # PESTAÑA DE INSTRUCCIONES
    # ════════════════════════════════════════════════════════════════════════
    wi = wb.create_sheet('📖 Instrucciones')
    wi.column_dimensions['A'].width = 70
    wi.row_dimensions[1].height = 34

    wi.merge_cells('A1:A1')
    h = wi['A1']
    h.value     = '  📖  Cómo usar este checklist'
    h.fill      = fill(BLUE)
    h.font      = Font(bold=True, color=YELLOW, size=13, name='Calibri')
    h.alignment = align()

    steps = [
        ('', ''),
        ('ANTES DE SALIR A TIENDA', ''),
        ('1.', 'Haz una copia de este archivo (Archivo → Hacer una copia en Google Sheets / Guardar como en Excel).'),
        ('2.', 'Ponle el nombre con el número de tienda. Ejemplo:  Checklist #2145 – Lomas Toreo'),
        ('3.', 'Comparte la carpeta con tu equipo para que todos vean las versiones por tienda.'),
        ('', ''),
        ('EN TIENDA', ''),
        ('4.', 'Llena los datos de la visita: # tienda, nombre, auditor y fecha.'),
        ('5.', 'Selecciona el tipo de imagen de la tienda: Imagen Nueva o Imagen Vieja.'),
        ('6.', 'Para cada material, toca la celda de Estatus y elige del menú:'),
        ('',   '     ✅ OK           →  Material instalado correctamente'),
        ('',   '     ❌ Faltante     →  Material no instalado'),
        ('',   '     ⚠️ Incorrecto   →  Instalado pero con errores'),
        ('',   '     ➖ N/A          →  No aplica para esta tienda'),
        ('7.', 'Agrega comentarios en la columna Comentarios si es necesario.'),
        ('8.', 'Google Sheets guarda automáticamente. Excel Online también.'),
        ('', ''),
        ('VERSIONES', ''),
        ('•',  'Google Sheets: Archivo → Historial de versiones → Ver historial de versiones'),
        ('•',  'Excel Online:  Archivo → Información → Historial de versiones'),
        ('', ''),
        ('DUDAS', ''),
        ('📧', 'antonio.raul.tellez@walmart.com  |  Atención: Raúl Téllez'),
        ('📅', 'Vigencia HOT SALE: 25 de Mayo al 2 de Junio de 2026'),
    ]

    for r, (bullet, text) in enumerate(steps, 2):
        wi.row_dimensions[r].height = 18
        c = wi.cell(row=r, column=1)
        if not bullet and not text:
            continue
        if not bullet:        # encabezado de sección
            c.value     = text
            c.font      = Font(bold=True, color=BLUE, size=10, name='Calibri')
            c.fill      = fill(BLUE_LT)
            c.alignment = align()
        else:
            c.value     = f'  {bullet}   {text}'
            c.font      = Font(color=DARK, size=10, name='Calibri')
            c.alignment = align(wrap=True)

    # ── Guardar ───────────────────────────────────────────────────────────────
    out  = '/Users/a0t0nbw/workspace/store-checklist/checklist-hot-sale-2026.xlsx'
    dest = "/Users/a0t0nbw/Rau Ü/08 Code Puppy/06 Souting Hot Sale 2026/checklist-hot-sale-2026.xlsx"

    wb.save(out)
    shutil.copy(out, dest)
    print(f'✅  {out}')
    print(f'✅  {dest}')
    print(f'   {len(ITEMS)} materiales listos')

if __name__ == '__main__':
    build()
