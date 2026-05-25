#!/usr/bin/env python3
"""
Checklist Scouting Hot Sale 2026 — PDF imprimible.
Uso: uv run --with reportlab generate_pdf.py
"""
from reportlab.pdfgen import canvas as rl
from reportlab.lib.pagesizes import letter
from reportlab.lib import colors
from reportlab.platypus import Paragraph
from reportlab.lib.styles import ParagraphStyle

PW, PH = letter
ML, MR = 40, 40
CW     = PW - ML - MR
HDR_H  = 48
FOOT_H = 28

C_BLUE   = colors.HexColor('#0053e2')
C_YELLOW = colors.HexColor('#ffc220')
C_ORANGE = colors.HexColor('#995213')
C_DARK   = colors.HexColor('#1a1a1a')
C_GRAY   = colors.HexColor('#767676')
C_LGRAY  = colors.HexColor('#f5f5f5')
C_BORDER = colors.HexColor('#c9c9c9')
C_WHITE  = colors.white
C_BLUE_L = colors.HexColor('#d6e4ff')

SECTIONS = [
    ('🏪  Fachada', [
        ('Lona Fachada',                  'Fachada de la tienda',
         'En bastidor. Bien tensada, sin arrugas.'),
    ]),
    ('🚪  Accesos', [
        ('Aéreo Entrada',                 'Accesos de la tienda',
         'A 3 m de altura, entre pendones de campaña Mundial.'),
        ('Torre de Entrada',              'Accesos de la tienda',
         'Torre armada y copete Hot Sale colocado en cada acceso.'),
        ('Backer Grande Ad Match',        'Accesos de la tienda',
         'Visible al cliente. En puertas corredizas si las tiene.'),
    ]),
    ('🛒  Action Alley', [
        ('Aéreo Pasillo',                 'Action Alley',
         'Frente a línea de cajas, a 3 m. Intercalado con banderas Mundial.'),
        ('Laterales M6',                  'Action Alley – Tren de pantallas',
         'Orden: Genérico / 18 MSI / Compra hoy / Genérico. Mitad del mueble.'),
        ('Laterales Grandes',             'Action Alley – Góndolas',
         '1 c/2 cabeceras vacías. MG: 18MSI–AYUDA–PROMO SKIP. Abarrotes: QR-60 min.'),
    ]),
    ('📱  Electrónica', [
        ('Aéreo Electrónica y Telefonía', 'Electrónica y Telefonía',
         'A 3 m. Visible desde pasillo principal.'),
        ('Dangler Ad Match',              'Electrónica, Hogar y Línea Blanca',
         'En artículos >$300 que NO se imantan. Intercalado, sin saturar.'),
        ('Imán CE (Catálogo Extendido)',  'Electrónica, Hogar y Línea Blanca',
         'En artículos que sí se imantan. Intercalado, sin saturar.'),
        ('Fag Tag',                       'Electrónica',
         'En productos participantes con micas Fag Tag. Solo 1 versión.'),
        ('Dangler Pantalla',              'Mesas de TVs',
         'Esquina superior derecha. Intercalado con otras señalizaciones.'),
    ]),
    ('🍳  Línea Blanca', [
        ('Maxi-Imanes',                   'Línea Blanca y Electrónica',
         'Al centro de artículos imanables NO transportables. Esquinas superiores libres.'),
        ('Imán Producto de Exhibición',   'Línea Blanca',
         'Esquina superior DERECHA. Artículos GDM del programa Venta Anticipada.'),
        ('Panza',                         'Línea Blanca',
         'Esquina superior IZQUIERDA en productos participantes. Solo 1 versión.'),
    ]),
    ('🏠  Hogar', [
        ('Aéreo Envío Sin Costo',         'Departamento de Hogar',
         'A 3 m. Visible desde el pasillo del Action Alley.'),
    ]),
    ('👕  Ropa', [
        ('Aéreo Ropa – 18 MSI',           'Ropa – inicio (frente a cajas)',
         'A 3 m. Primer aéreo al inicio del departamento.'),
        ('Aéreo Ropa – Promo Skip',       'Ropa – final (lado consumibles)',
         'A 3 m. Segundo aéreo al final del departamento.'),
    ]),
    ('📲  Telefonía', [
        ('Banderas Telefonía',            'Telefonía',
         'En productos participantes según guía de mercadeo.'),
    ]),
    ('💻  Kiosco', [
        ('Copete Laptop',                 'Kiosco',
         'SOLO en pantallas de Kioscos en línea. NO en productos de exhibición.'),
        ('Flecha Kiosco (si aplica)',     'Isla de .com',
         'A 3 m sobre módulo Walmart.com. Solo 27 tiendas.'),
    ]),
    ('🔋  Baterías y Llantas', [
        ('Backer Chico – Baterías',       'Exhibición Baterías y Llantas',
         'Con cinta doble cara por la parte posterior. Sin tapar precios.'),
    ]),
    ('🏷️  Señalización – Imagen Nueva', [
        ('Insertos Chicos',               'Toda la tienda',
         'En porta precios pequeños. Sin rotulado manual.'),
        ('Insertos Grandes',              'Toda la tienda',
         'En porta precios grandes. Sin rotulado manual.'),
    ]),
    ('🏷️  Señalización – Imagen Vieja', [
        ('Insertos Chicos',               'Toda la tienda',
         'En porta precios pequeños. Distinguir de Imagen Nueva.'),
        ('Backers Chicos',                'Action Alley',
         'Precios >5 cifras en porta precios chicos. Sin rotulado manual.'),
        ('Backers Grandes',               'Action Alley',
         'Precios >5 cifras en cabeceras o islas. Con plantilla completa.'),
        ('Backers Grandes (Agotados)',    'Action Alley',
         'Para señalizar inexistencias o artículos agotados.'),
    ]),
]


class PDF:
    def __init__(self, path):
        self.c        = rl.Canvas(path, pagesize=letter)
        self.c.setTitle('Checklist Scouting Hot Sale 2026')
        self.page     = 1
        self.y        = 0
        self._new_page(first=True)

    # ── Página ────────────────────────────────────────────────────────────────
    def _new_page(self, first=False):
        if not first:
            self._footer()
            self.c.showPage()
            self.page += 1
        self._header()
        self.y = PH - HDR_H - 8

    def _need(self, h):
        if self.y - h < FOOT_H + 8:
            self._new_page()

    # ── Header ────────────────────────────────────────────────────────────────
    def _header(self):
        c = self.c
        c.setFillColor(C_BLUE)
        c.rect(0, PH - HDR_H, PW, HDR_H, fill=1, stroke=0)
        # Título
        c.setFillColor(C_YELLOW)
        c.setFont('Helvetica-Bold', 13)
        c.drawString(ML, PH - 22, 'Walmart  |  Scouting Hot Sale 2026')
        # Subtítulo
        c.setFillColor(C_WHITE)
        c.setFont('Helvetica', 8)
        c.drawString(ML, PH - 36,
            'Checklist de Materiales de Comunicación  |  Vigencia: 25 Mayo – 2 Junio 2026'
            f'  |  Pág. {self.page}')

    # ── Footer ────────────────────────────────────────────────────────────────
    def _footer(self):
        c = self.c
        c.setStrokeColor(C_BORDER)
        c.setLineWidth(0.4)
        c.line(ML, FOOT_H, PW - MR, FOOT_H)
        c.setFillColor(C_GRAY)
        c.setFont('Helvetica', 6.5)
        c.drawString(ML, FOOT_H - 10,
            'CDI WSC HOT SALE 2026  |  Dudas: antonio.raul.tellez@walmart.com')

    # ── Bloque de datos de visita ─────────────────────────────────────────────
    def info_block(self):
        BOX = 90
        self._need(BOX + 6)
        c, y = self.c, self.y

        # Fondo
        c.setFillColor(C_LGRAY)
        c.rect(ML, y - BOX, CW, BOX, fill=1, stroke=0)
        c.setStrokeColor(C_BORDER)
        c.setLineWidth(0.4)
        c.rect(ML, y - BOX, CW, BOX, fill=0, stroke=1)

        # Título del bloque
        c.setFillColor(C_BLUE)
        c.setFont('Helvetica-Bold', 9)
        c.drawString(ML + 8, y - 13, 'Datos de la Visita')

        # Líneas de datos en dos columnas
        col_w = (CW - 24) / 2
        fields = [
            ('# Tienda:', '______________________________',  ML + 8,           y - 32),
            ('Nombre / Ciudad:', '_____________________',    ML + 8 + col_w + 16, y - 32),
            ('Auditor:', '_________________________________', ML + 8,           y - 54),
            ('Fecha:', '___________________________________', ML + 8 + col_w + 16, y - 54),
        ]
        for label, blank, fx, fy in fields:
            c.setFillColor(C_GRAY)
            c.setFont('Helvetica-Bold', 8)
            c.drawString(fx, fy, label)
            c.setFillColor(C_DARK)
            c.setFont('Helvetica', 9)
            label_w = c.stringWidth(label, 'Helvetica-Bold', 8) + 4
            c.drawString(fx + label_w, fy, blank)

        # Tipo de imagen con cuadritos
        ty = y - 76
        c.setFillColor(C_GRAY)
        c.setFont('Helvetica-Bold', 8)
        c.drawString(ML + 8, ty, 'Tipo de imagen:')
        for i, opt in enumerate(['Imagen Nueva', 'Imagen Vieja']):
            bx = ML + 90 + i * 110
            c.setStrokeColor(C_DARK)
            c.setLineWidth(0.8)
            c.rect(bx, ty - 9, 10, 10, fill=0, stroke=1)
            c.setFillColor(C_DARK)
            c.setFont('Helvetica', 8.5)
            c.drawString(bx + 13, ty - 1, opt)

        self.y = y - BOX - 8

    # ── Encabezado de sección ─────────────────────────────────────────────────
    def section_header(self, title):
        H = 20
        self._need(H + 36)   # no dejar huérfano el header
        c, y = self.c, self.y
        c.setFillColor(C_BLUE)
        c.rect(ML, y - H, CW, H, fill=1, stroke=0)
        c.setFillColor(C_WHITE)
        c.setFont('Helvetica-Bold', 9.5)
        c.drawString(ML + 8, y - 13, title)
        self.y = y - H - 2

    # ── Fila de ítem ─────────────────────────────────────────────────────────
    def item_row(self, num, mat, ubi, nota, shade=False):
        # Calcular altura necesaria (la nota puede ser larga)
        nota_lines = max(1, len(nota) // 72 + 1)
        H = max(38, 14 + nota_lines * 10 + 6)
        self._need(H)
        c, y = self.c, self.y

        # Fondo
        if shade:
            c.setFillColor(C_LGRAY)
            c.rect(ML, y - H, CW, H, fill=1, stroke=0)

        # Borde inferior
        c.setStrokeColor(C_BORDER)
        c.setLineWidth(0.3)
        c.line(ML, y - H, ML + CW, y - H)

        # Número
        c.setFillColor(C_GRAY)
        c.setFont('Helvetica', 8)
        c.drawString(ML + 4, y - 13, str(num))

        # Nombre del material
        c.setFillColor(C_DARK)
        c.setFont('Helvetica-Bold', 9.5)
        c.drawString(ML + 18, y - 13, mat)

        # Ubicación
        c.setFillColor(C_GRAY)
        c.setFont('Helvetica', 8)
        c.drawString(ML + 18, y - 24, f'Ubicación: {ubi}')

        # Nota
        c.setFillColor(C_ORANGE)
        c.setFont('Helvetica-Oblique', 7.5)
        # Wrap manual de la nota
        words, line, lines_out = nota.split(), '', []
        for w in words:
            test = (line + ' ' + w).strip()
            if c.stringWidth(test, 'Helvetica-Oblique', 7.5) < CW - 260:
                line = test
            else:
                lines_out.append(line)
                line = w
        if line:
            lines_out.append(line)
        for i, l in enumerate(lines_out):
            c.drawString(ML + 18, y - 34 - i * 9, l if i == 0 else f'  {l}')

        # ── Casillas de verificación ──────────────────────────────────────────
        box_y    = y - H + 8
        box_size = 9
        checks   = [
            ('OK',         C_DARK,   ML + CW - 170),
            ('Faltante',   C_DARK,   ML + CW - 118),
            ('Incorrecto', C_DARK,   ML + CW - 58),
        ]
        for label, clr, bx in checks:
            c.setStrokeColor(C_DARK)
            c.setLineWidth(0.7)
            c.rect(bx, box_y, box_size, box_size, fill=0, stroke=1)
            c.setFillColor(C_DARK)
            c.setFont('Helvetica', 7.5)
            c.drawString(bx + box_size + 2, box_y + 1, label)

        # Línea de comentario
        c.setFillColor(C_GRAY)
        c.setFont('Helvetica', 7)
        c.drawString(ML + 18, box_y + 1, 'Comentario:')
        c.setStrokeColor(C_BORDER)
        c.setLineWidth(0.5)
        c.line(ML + 70, box_y, ML + CW - 180, box_y)

        self.y = y - H

    # ── Firma ─────────────────────────────────────────────────────────────────
    def signature(self):
        self._need(48)
        c, y = self.c, self.y - 6
        c.setFillColor(C_DARK)
        c.setFont('Helvetica-Bold', 9)
        c.drawString(ML, y, 'Firma del Auditor')
        c.setStrokeColor(C_DARK)
        c.setLineWidth(0.8)
        c.line(ML, y - 24, ML + 180, y - 24)
        c.setFillColor(C_GRAY)
        c.setFont('Helvetica', 7.5)
        c.drawString(ML, y - 34, 'Nombre y firma')
        self.y = y - 44

    def save(self):
        self._footer()
        self.c.save()


# ── Main ──────────────────────────────────────────────────────────────────────
def main():
    import shutil
    out  = '/Users/a0t0nbw/workspace/store-checklist/checklist-hot-sale-2026.pdf'
    dest = "/Users/a0t0nbw/Rau Ü/08 Code Puppy/06 Souting Hot Sale 2026/checklist-hot-sale-2026.pdf"

    doc = PDF(out)
    doc.info_block()

    num = 1
    for sec_title, items in SECTIONS:
        doc.section_header(sec_title)
        for mat, ubi, nota in items:
            doc.item_row(num, mat, ubi, nota, shade=(num % 2 == 0))
            num += 1

    doc.signature()
    doc.save()

    shutil.copy(out, dest)
    print(f'✅  {out}')
    print(f'✅  {dest}')


if __name__ == '__main__':
    main()
