#!/usr/bin/env python3
"""
Genera el checklist de Scouting Hot Sale 2026 en Excel (.xlsx).
Uso: uv run --with openpyxl generate_excel.py
Salida: checklist-hot-sale-2026.xlsx
"""
from openpyxl import Workbook
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, GradientFill
)
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.formatting.rule import Rule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

# ── Colores Walmart ──────────────────────────────────────────────────────────
C_BLUE      = '0053E2'
C_BLUE_LT   = 'D6E4FF'
C_YELLOW    = 'FFC220'
C_GREEN     = '2A8703'
C_GREEN_LT  = 'E6F4E1'
C_RED       = 'EA1100'
C_RED_LT    = 'FDE8E7'
C_ORANGE    = '995213'
C_ORANGE_LT = 'FFF8E7'
C_GRAY_HDR  = 'F0F4FF'
C_GRAY_ROW  = 'F8F8F8'
C_WHITE     = 'FFFFFF'
C_DARK      = '1A1A1A'
C_GRAY_MID  = '767676'

# ── Datos ────────────────────────────────────────────────────────────────────
SECTIONS = [
    ('🏪 Fachada', [
        ('Lona Fachada',                  'Fachada de la tienda',               'En bastidor. Bien tensada, sin arrugas.'),
    ]),
    ('🚪 Accesos', [
        ('Aéreo Entrada',                 'Accesos de la tienda',               'A 3 m de altura, entre pendones campaña Mundial.'),
        ('Torre de Entrada',              'Accesos de la tienda',               'Torre armada y copete Hot Sale colocado en cada acceso.'),
        ('Backer Grande Ad Match',        'Accesos de la tienda',               'Visible para clientes. En puertas corredizas si las tiene.'),
    ]),
    ('🛒 Action Alley', [
        ('Aéreo Pasillo',                 'Action Alley',                       'Frente a línea de cajas, a 3 m. Intercalado con banderas Mundial.'),
        ('Laterales M6',                  'Action Alley – Tren de pantallas',   'Orden: Genérico / 18 MSI / Compra hoy / Genérico. Mitad del mueble.'),
        ('Laterales Grandes',             'Action Alley – Góndolas',            '1 c/2 cabeceras vacías. MG: 18MSI–AYUDA–PROMO SKIP. Abarrotes: QR-60 min.'),
    ]),
    ('📱 Electrónica', [
        ('Aéreo Electrónica y Telefonía', 'Electrónica y Telefonía',            'A 3 m. Visible desde pasillo principal.'),
        ('Dangler Ad Match',              'Electrónica, Hogar y Línea Blanca',  'En artículos >$300 que NO se imantan. Sin saturar.'),
        ('Imán CE (Catálogo Extendido)',  'Electrónica, Hogar y Línea Blanca',  'En artículos que sí se imantan. Sin saturar.'),
        ('Fag Tag',                       'Electrónica',                        'En productos participantes con micas Fag Tag. Solo 1 versión.'),
        ('Dangler Pantalla',              'Mesas de TVs',                       'Esquina superior derecha. Intercalado con otras señalizaciones.'),
    ]),
    ('🍳 Línea Blanca', [
        ('Maxi-Imanes',                   'Línea Blanca y Electrónica',         'Al centro de artículos imanables NO transportables. Esquinas libres.'),
        ('Imán Producto de Exhibición',   'Línea Blanca',                       'Esquina superior DERECHA. Artículos GDM del programa Venta Anticipada.'),
        ('Panza',                         'Línea Blanca',                       'Esquina superior IZQUIERDA en productos participantes. Solo 1 versión.'),
    ]),
    ('🏠 Hogar', [
        ('Aéreo Envío Sin Costo',         'Departamento de Hogar',              'A 3 m. Visible desde el pasillo del Action Alley.'),
    ]),
    ('👕 Ropa', [
        ('Aéreo Ropa – 18 MSI',           'Ropa – inicio (frente a cajas)',     'A 3 m. Primer aéreo al inicio del departamento.'),
        ('Aéreo Ropa – Promo Skip',       'Ropa – final (lado consumibles)',    'A 3 m. Segundo aéreo al final del departamento.'),
    ]),
    ('📲 Telefonía', [
        ('Banderas Telefonía',            'Telefonía',                          'En productos participantes según guía de mercadeo.'),
    ]),
    ('💻 Kiosco', [
        ('Copete Laptop',                 'Kiosco',                             'SOLO en pantallas de Kioscos en línea. NO en exhibición.'),
        ('Flecha Kiosco (si aplica)',     'Isla de .com',                       'A 3 m sobre módulo Walmart.com. Solo 27 tiendas.'),
    ]),
    ('🔋 Baterías y Llantas', [
        ('Backer Chico – Baterías',       'Exhibición Baterías y Llantas',      'Con cinta doble cara por la parte posterior. Sin tapar precios.'),
    ]),
    ('🏷️ Señalización – Imagen Nueva', [
        ('Insertos Chicos',               'Toda la tienda',                     'En porta precios pequeños. Sin rotulado manual.'),
        ('Insertos Grandes',              'Toda la tienda',                     'En porta precios grandes. Sin rotulado manual.'),
    ]),
    ('🏷️ Señalización – Imagen Vieja', [
        ('Insertos Chicos',               'Toda la tienda',                     'En porta precios pequeños. Distinguir de Imagen Nueva.'),
        ('Backers Chicos',                'Action Alley',                       'Precios >5 cifras en porta precios chicos. Sin rotulado manual.'),
        ('Backers Grandes',               'Action Alley',                       'Precios >5 cifras en cabeceras o islas. Con plantilla completa.'),
        ('Backers Grandes (Agotados)',    'Action Alley',                       'Para señalizar inexistencias o artículos agotados.'),
    ]),
]

STATUS_OPTIONS = '"✅ OK,❌ Faltante,⚠️ Incorrecto,N/A"'

def thin_border(sides=('left','right','top','bottom')):
    s = Side(style='thin', color='C9C9C9')
    kwargs = {k: s if k in sides else Side(style=None) for k in ('left','right','top','bottom')}
    return Border(**kwargs)

def make_fill(hex_color):
    return PatternFill(fill_type='solid', fgColor=hex_color)

def bold_font(color=C_DARK, size=10, name='Calibri'):
    return Font(bold=True, color=color, size=size, name=name)

def normal_font(color=C_DARK, size=10, name='Calibri'):
    return Font(bold=False, color=color, size=size, name=name)

def center(wrap=False):
    return Alignment(horizontal='center', vertical='center', wrap_text=wrap)

def left(wrap=False):
    return Alignment(horizontal='left', vertical='center', wrap_text=wrap)

# ── Construir workbook ───────────────────────────────────────────────────────
def build():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Checklist'

    # ── Anchos de columna ────────────────────────────────────────────────────
    ws.column_dimensions['A'].width = 3   # #
    ws.column_dimensions['B'].width = 30  # Material
    ws.column_dimensions['C'].width = 28  # Ubicación
    ws.column_dimensions['D'].width = 38  # Nota
    ws.column_dimensions['E'].width = 16  # Estatus
    ws.column_dimensions['F'].width = 30  # Comentarios

    # ── Fila 1: Logo / título ────────────────────────────────────────────────
    ws.row_dimensions[1].height = 38
    ws.merge_cells('A1:F1')
    c = ws['A1']
    c.value          = '  🛒  Walmart  |  Scouting Hot Sale 2026  —  Checklist de Materiales'
    c.fill           = make_fill(C_BLUE)
    c.font           = Font(bold=True, color=C_YELLOW, size=14, name='Calibri')
    c.alignment      = left()

    # ── Fila 2: Subtítulo ────────────────────────────────────────────────────
    ws.row_dimensions[2].height = 18
    ws.merge_cells('A2:F2')
    c = ws['A2']
    c.value     = '  Vigencia HOT SALE: 25 de Mayo al 2 de Junio de 2026'
    c.fill      = make_fill('003EB3')
    c.font      = Font(color='B3C9FF', size=9, name='Calibri')
    c.alignment = left()

    # ── Filas 3-7: Datos de la visita ────────────────────────────────────────
    ws.row_dimensions[3].height = 8   # espacio

    info_fields = [
        ('A4', '# Tienda:',       'B4', ''),
        ('A5', 'Nombre / Ciudad:','B5', ''),
        ('A6', 'Auditor:',        'B6', ''),
        ('A7', 'Fecha:',          'B7', ''),
    ]
    for label_cell, label_val, val_cell, _ in info_fields:
        row = int(label_cell[1:])
        ws.row_dimensions[row].height = 20
        ws.merge_cells(f'{label_cell}:{label_cell[0]}{label_cell[1:]}')  # no merge needed
        lc = ws[label_cell]
        lc.value     = label_val
        lc.font      = bold_font(C_GRAY_MID, 9)
        lc.alignment = left()

        ws.merge_cells(f'{val_cell}:D{val_cell[1:]}')
        vc = ws[val_cell]
        vc.font      = normal_font(C_DARK, 10)
        vc.alignment = left()
        vc.border    = Border(bottom=Side(style='thin', color=C_BLUE))

    # Tipo de imagen
    ws.row_dimensions[8].height = 20
    ws['A8'].value = 'Tipo imagen:'
    ws['A8'].font  = bold_font(C_GRAY_MID, 9)
    ws.merge_cells('B8:D8')
    ws['B8'].value = 'Imagen Nueva'          # el auditor lo cambia a mano
    ws['B8'].font  = bold_font(C_BLUE, 10)
    ws['B8'].alignment = left()

    tipo_dv = DataValidation(type='list', formula1='"Imagen Nueva,Imagen Vieja"', showDropDown=False)
    tipo_dv.sqref = 'B8'
    ws.add_data_validation(tipo_dv)

    ws.row_dimensions[9].height = 8   # espacio

    # ── Fila 10: Encabezados de tabla ────────────────────────────────────────
    ws.row_dimensions[10].height = 24
    headers = ['#', 'Material', 'Ubicación', 'Nota / Instrucción', 'Estatus', 'Comentarios']
    for col, hdr in enumerate(headers, 1):
        c = ws.cell(row=10, column=col, value=hdr)
        c.fill      = make_fill(C_BLUE)
        c.font      = bold_font(C_WHITE, 10)
        c.alignment = center()
        c.border    = thin_border()

    # Freeze encabezados
    ws.freeze_panes = 'A11'

    # ── Dropdown de estatus ──────────────────────────────────────────────────
    dv = DataValidation(type='list', formula1=STATUS_OPTIONS, showDropDown=False,
                        showErrorMessage=True, errorTitle='Valor no válido',
                        error='Selecciona: ✅ OK, ❌ Faltante, ⚠️ Incorrecto o N/A')
    ws.add_data_validation(dv)

    # ── Filas de materiales ──────────────────────────────────────────────────
    row = 11
    item_num = 1

    for sec_name, items in SECTIONS:
        # Encabezado de sección
        ws.row_dimensions[row].height = 22
        ws.merge_cells(f'A{row}:F{row}')
        c = ws.cell(row=row, column=1, value=f'  {sec_name}')
        c.fill      = make_fill(C_BLUE_LT)
        c.font      = bold_font(C_BLUE, 10)
        c.alignment = left()
        c.border    = thin_border()
        row += 1

        for mat, ubi, nota in items:
            ws.row_dimensions[row].height = 42

            # Col A – número
            c = ws.cell(row=row, column=1, value=item_num)
            c.fill      = make_fill(C_GRAY_ROW if item_num % 2 == 0 else C_WHITE)
            c.font      = normal_font(C_GRAY_MID, 9)
            c.alignment = center()
            c.border    = thin_border()

            # Col B – material
            c = ws.cell(row=row, column=2, value=mat)
            c.fill      = make_fill(C_GRAY_ROW if item_num % 2 == 0 else C_WHITE)
            c.font      = bold_font(C_DARK, 10)
            c.alignment = left(wrap=True)
            c.border    = thin_border()

            # Col C – ubicación
            c = ws.cell(row=row, column=3, value=ubi)
            c.fill      = make_fill(C_GRAY_ROW if item_num % 2 == 0 else C_WHITE)
            c.font      = normal_font(C_GRAY_MID, 9)
            c.alignment = left(wrap=True)
            c.border    = thin_border()

            # Col D – nota
            c = ws.cell(row=row, column=4, value=nota)
            c.fill      = make_fill(C_GRAY_ROW if item_num % 2 == 0 else C_WHITE)
            c.font      = Font(italic=True, color=C_ORANGE, size=9, name='Calibri')
            c.alignment = left(wrap=True)
            c.border    = thin_border()

            # Col E – estatus (dropdown)
            c = ws.cell(row=row, column=5, value='')
            c.fill      = make_fill(C_WHITE)
            c.font      = bold_font(C_DARK, 10)
            c.alignment = center()
            c.border    = thin_border(('left','right','top','bottom'))
            dv.add(c)

            # Col F – comentarios
            c = ws.cell(row=row, column=6, value='')
            c.fill      = make_fill(C_WHITE)
            c.font      = normal_font(C_GRAY_MID, 9)
            c.alignment = left(wrap=True)
            c.border    = thin_border()

            item_num += 1
            row += 1

    # ── Formato condicional en columna Estatus ───────────────────────────────
    status_range = f'E11:E{row-1}'

    for val, bg, fg in [
        ('✅ OK',          C_GREEN_LT,  C_GREEN),
        ('❌ Faltante',    C_RED_LT,    C_RED),
        ('⚠️ Incorrecto',  C_ORANGE_LT, C_ORANGE),
    ]:
        fill = PatternFill(fill_type='solid', fgColor=bg)
        font = Font(bold=True, color=fg, size=10, name='Calibri')
        ds   = DifferentialStyle(fill=fill, font=font)
        rule = Rule(type='containsText', operator='containsText',
                    text=val.split()[1], dxf=ds)
        rule.formula = [f'NOT(ISERROR(SEARCH("{val.split()[1]}",E11)))']
        ws.conditional_formatting.add(status_range, rule)

    # ── Fila de totales ──────────────────────────────────────────────────────
    ws.row_dimensions[row].height = 24
    ws.merge_cells(f'A{row}:D{row}')
    c = ws.cell(row=row, column=1, value='TOTALES')
    c.fill = make_fill(C_BLUE); c.font = bold_font(C_WHITE, 10); c.alignment = center()
    c.border = thin_border()

    total = item_num - 1
    for col, val, color in [
        (5, f'=COUNTIF(E11:E{row-1},"*OK*")',         C_GREEN),
        (6, f'=COUNTIF(E11:E{row-1},"*Faltante*")',   C_RED),
    ]:
        c = ws.cell(row=row, column=col, value=val)
        c.fill = make_fill(C_BLUE_LT); c.font = Font(bold=True, color=color, size=10, name='Calibri')
        c.alignment = center(); c.border = thin_border()

    # Label totales
    ws.cell(row=row, column=5).value = f'=COUNTIF(E11:E{row-1},"*OK*")&" ✅  |  "&COUNTIF(E11:E{row-1},"*Faltante*")&" ❌  |  "&COUNTIF(E11:E{row-1},"*Incorrecto*")&" ⚠️  de {total} materiales"'
    ws.merge_cells(f'E{row}:F{row}')
    c = ws.cell(row=row, column=5)
    c.fill = make_fill(C_BLUE_LT)
    c.font = bold_font(C_BLUE, 10)
    c.alignment = center()
    c.border = thin_border()

    # ── Proteger estructura (solo celdas de datos editables) ─────────────────
    # No protegemos, más fácil de usar sin contraseña

    # ── Guardar ──────────────────────────────────────────────────────────────
    out = '/Users/a0t0nbw/workspace/store-checklist/checklist-hot-sale-2026.xlsx'
    wb.save(out)

    # Copiar también a la carpeta del CDI
    import shutil
    dest = "/Users/a0t0nbw/Rau Ü/08 Code Puppy/06 Souting Hot Sale 2026/checklist-hot-sale-2026.xlsx"
    shutil.copy(out, dest)

    print(f'✅ Excel generado: {out}')
    print(f'✅ Copiado a:      {dest}')
    print(f'   {total} materiales | {len(SECTIONS)} secciones')

if __name__ == '__main__':
    build()
