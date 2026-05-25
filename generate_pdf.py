#!/usr/bin/env python3
"""
Genera el PDF interactivo del checklist de Scouting Hot Sale 2026.
Uso: uv run --with reportlab generate_pdf.py
Salida: checklist-hot-sale-2026.pdf
"""
from reportlab.pdfgen import canvas as pdf
from reportlab.lib.pagesizes import letter
from reportlab.lib import colors

# ── Página ──────────────────────────────────────────────────────────────────
PW, PH = letter   # 612 x 792 pt
ML      = 36      # margen izquierdo/derecho
CW      = PW - 2 * ML  # ancho de contenido = 540 pt
HDR_H   = 52      # altura del header
ITEM_H  = 58      # altura por ítem
SEC_H   = 32      # altura por encabezado de sección
Y_FOOT  = 36      # zona reservada para footer

# ── Colores Walmart ──────────────────────────────────────────────────────────
BLUE   = colors.HexColor('#0053e2')
YELLOW = colors.HexColor('#ffc220')
GREEN  = colors.HexColor('#2a8703')
RED    = colors.HexColor('#ea1100')
ORANGE = colors.HexColor('#995213')
DARK   = colors.HexColor('#1a1a1a')
GRAY_D = colors.HexColor('#767676')
GRAY_L = colors.HexColor('#f5f5f5')
GRAY_B = colors.HexColor('#c9c9c9')
WHITE  = colors.white

# ── Datos del checklist ──────────────────────────────────────────────────────
SECTIONS = [
    {
        'title': '1. Fachada',
        'phase': 'HOT SALE  |  25 Mayo - 2 Junio 2026',
        'items': [
            {'id': 'hs1',  'mat': 'Lona Fachada',
             'ubi': 'Fachada de la tienda',
             'nota': 'En bastidor. Bien tensada, sin arrugas.'},
        ]
    },
    {
        'title': '2. Accesos',
        'phase': 'HOT SALE  |  25 Mayo - 2 Junio 2026',
        'items': [
            {'id': 'hs2',  'mat': 'Aéreo Entrada',
             'ubi': 'Accesos de la tienda',
             'nota': 'A 3 m de altura, entre pendones de campaña Mundial.'},
            {'id': 'hs3',  'mat': 'Torre de Entrada',
             'ubi': 'Accesos de la tienda',
             'nota': 'Torre armada y copete Hot Sale colocado en cada acceso.'},
            {'id': 'hs4',  'mat': 'Backer Grande Ad Match',
             'ubi': 'Accesos de la tienda',
             'nota': 'Visible para clientes. En puertas corredizas si las tiene.'},
        ]
    },
    {
        'title': '3. Action Alley',
        'phase': 'HOT SALE  |  25 Mayo - 2 Junio 2026',
        'items': [
            {'id': 'hs5',  'mat': 'Aéreo Pasillo',
             'ubi': 'Action Alley',
             'nota': 'Frente a línea de cajas, a 3 m. Intercalado con banderas Mundial.'},
            {'id': 'hs6',  'mat': 'Laterales M6',
             'ubi': 'Action Alley – Tren de pantallas',
             'nota': 'Orden: Genérico / 18 MSI / Compra hoy / Genérico. Mitad del mueble.'},
            {'id': 'hs7',  'mat': 'Laterales Grandes',
             'ubi': 'Action Alley – Góndolas',
             'nota': 'Uno c/2 cabeceras vacías. MG: 18 MSI–AYUDA–PROMO SKIP. Abarrotes: QR-60 min.'},
        ]
    },
    {
        'title': '4. Electrónica',
        'phase': 'HOT SALE  |  25 Mayo - 2 Junio 2026',
        'items': [
            {'id': 'hs8',  'mat': 'Aéreo Electrónica y Telefonía',
             'ubi': 'Electrónica y Telefonía',
             'nota': 'A 3 m de altura, visible desde pasillo principal.'},
            {'id': 'hs9',  'mat': 'Dangler Ad Match',
             'ubi': 'Electrónica, Hogar y Línea Blanca',
             'nota': 'En artículos >$300 que NO se imantan. Intercalado, sin saturar.'},
            {'id': 'hs10', 'mat': 'Imán CE (Catálogo Extendido)',
             'ubi': 'Electrónica, Hogar y Línea Blanca',
             'nota': 'En artículos que sí se imantan. Intercalado, sin saturar.'},
            {'id': 'hs11', 'mat': 'Fag Tag',
             'ubi': 'Electrónica',
             'nota': 'En productos participantes usando micas Fag Tag. Solo 1 versión.'},
            {'id': 'hs12', 'mat': 'Dangler Pantalla',
             'ubi': 'Mesas de TVs',
             'nota': 'Esquina superior derecha de las pantallas. Intercalado.'},
        ]
    },
    {
        'title': '5. Línea Blanca',
        'phase': 'HOT SALE  |  25 Mayo - 2 Junio 2026',
        'items': [
            {'id': 'hs13', 'mat': 'Maxi-Imanes',
             'ubi': 'Línea Blanca y Electrónica',
             'nota': 'Al centro de artículos imanables NO transportables. Esquinas superiores libres.'},
            {'id': 'hs14', 'mat': 'Imán Producto de Exhibición',
             'ubi': 'Línea Blanca',
             'nota': 'Esquina superior DERECHA en artículos GDM – programa Venta Anticipada.'},
            {'id': 'hs15', 'mat': 'Panza',
             'ubi': 'Línea Blanca',
             'nota': 'Esquina superior IZQUIERDA en productos participantes. Solo 1 versión.'},
        ]
    },
    {
        'title': '6. Hogar',
        'phase': 'HOT SALE  |  25 Mayo - 2 Junio 2026',
        'items': [
            {'id': 'hs16', 'mat': 'Aéreo Envío Sin Costo',
             'ubi': 'Departamento de Hogar',
             'nota': 'A 3 m de altura. Visible desde el pasillo del Action Alley.'},
        ]
    },
    {
        'title': '7. Ropa',
        'phase': 'HOT SALE  |  25 Mayo - 2 Junio 2026',
        'items': [
            {'id': 'hs17', 'mat': 'Aéreo Ropa – 18 MSI',
             'ubi': 'Ropa – inicio del depto (frente a cajas)',
             'nota': 'A 3 m. Primer aéreo al inicio del departamento.'},
            {'id': 'hs18', 'mat': 'Aéreo Ropa – Promo Skip',
             'ubi': 'Ropa – final del depto (lado consumibles)',
             'nota': 'A 3 m. Segundo aéreo al final del departamento.'},
        ]
    },
    {
        'title': '8. Telefonía',
        'phase': 'HOT SALE  |  25 Mayo - 2 Junio 2026',
        'items': [
            {'id': 'hs19', 'mat': 'Banderas Telefonía',
             'ubi': 'Telefonía',
             'nota': 'En productos participantes según guía de mercadeo. Cambian en parte superior.'},
        ]
    },
    {
        'title': '9. Kiosco',
        'phase': 'HOT SALE  |  25 Mayo - 2 Junio 2026',
        'items': [
            {'id': 'hs20', 'mat': 'Copete Laptop',
             'ubi': 'Kiosco',
             'nota': 'SOLO en pantallas de Kioscos en línea. NO en productos de exhibición.'},
            {'id': 'hs21', 'mat': 'Flecha Kiosco (si aplica)',
             'ubi': 'Isla de .com',
             'nota': 'A 3 m sobre módulo Walmart.com. Solo aplica a 27 tiendas.'},
        ]
    },
    {
        'title': '10. Baterías y Llantas',
        'phase': 'HOT SALE  |  25 Mayo - 2 Junio 2026',
        'items': [
            {'id': 'hs22', 'mat': 'Backer Chico – Baterías',
             'ubi': 'Exhibición de Baterías y Llantas',
             'nota': 'Con cinta doble cara por la parte posterior. Sin tapar precios.'},
        ]
    },
    {
        'title': '11. Señalización de Precios – Tiendas Actualizadas',
        'phase': 'HOT SALE  |  25 Mayo - 2 Junio 2026',
        'items': [
            {'id': 'hs23', 'mat': 'Insertos Chicos',
             'ubi': 'Toda la tienda',
             'nota': 'En porta precios pequeños. Sin rotulado manual.'},
            {'id': 'hs24', 'mat': 'Insertos Grandes',
             'ubi': 'Toda la tienda',
             'nota': 'En porta precios grandes. Sin rotulado manual.'},
        ]
    },
    {
        'title': '12. Señalización de Precios – Tiendas NO Actualizadas',
        'phase': 'HOT SALE  |  25 Mayo - 2 Junio 2026',
        'items': [
            {'id': 'hs25', 'mat': 'Insertos Chicos',
             'ubi': 'Toda la tienda',
             'nota': 'En porta precios pequeños. Distinguir de tiendas actualizadas.'},
            {'id': 'hs26', 'mat': 'Backers Chicos',
             'ubi': 'Action Alley',
             'nota': 'Precios >5 cifras en porta precios chicos. Sin rotulado manual.'},
            {'id': 'hs27', 'mat': 'Backers Grandes',
             'ubi': 'Action Alley',
             'nota': 'Precios >5 cifras en cabeceras o islas. Info completa con plantilla.'},
            {'id': 'hs28', 'mat': 'Backers Grandes (Agotados)',
             'ubi': 'Action Alley',
             'nota': 'Para señalizar inexistencias o artículos agotados.'},
        ]
    },
    {
        'title': '13. Centro Experiencia BAIT (si aplica)',
        'phase': 'CEB  |  Solo tiendas en listado',
        'items': [
            {'id': 'ceb1', 'mat': 'Standee con Pata – Telefonía',
             'ubi': 'Centro de Experiencia BAIT',
             'nota': 'En accesos del CEB. Sin bloquear paso de clientes ni carritos.'},
        ]
    },
]


# ── Clase generadora ─────────────────────────────────────────────────────────
class ChecklistPDF:

    def __init__(self, filepath: str):
        self.c        = pdf.Canvas(filepath, pagesize=letter)
        self.c.setTitle('Checklist Scouting Hot Sale 2026')
        self.c.setAuthor('Walmart Supercenter')
        self.page_num = 1
        self.y        = 0
        self._new_page(first=True)

    # ── Página ───────────────────────────────────────────────────────────────

    def _new_page(self, first: bool = False):
        if not first:
            self._draw_footer()
            self.c.showPage()
            self.page_num += 1
        self._draw_header()
        self.y = PH - HDR_H - 6

    def _needs_space(self, needed: float) -> bool:
        return self.y - needed < Y_FOOT

    def _ensure(self, needed: float):
        if self._needs_space(needed):
            self._new_page()

    # ── Header ───────────────────────────────────────────────────────────────

    def _draw_header(self):
        c = self.c
        c.setFillColor(BLUE)
        c.rect(0, PH - HDR_H, PW, HDR_H, fill=1, stroke=0)

        c.setFillColor(YELLOW)
        c.setFont('Helvetica-Bold', 15)
        c.drawString(ML, PH - 26, 'Walmart')

        c.setFillColor(WHITE)
        c.setFont('Helvetica-Bold', 11)
        c.drawString(ML + 78, PH - 26, 'Scouting Hot Sale 2026  –  Checklist de Materiales')

        c.setFont('Helvetica', 8)
        c.drawString(ML, PH - 42, (
            'Walmart Supercenter  |  Señalética y Materiales de Comunicación'
            f'  |  Página {self.page_num}'
        ))

    # ── Footer ───────────────────────────────────────────────────────────────

    def _draw_footer(self):
        c = self.c
        c.setStrokeColor(GRAY_B)
        c.setLineWidth(0.5)
        c.line(ML, Y_FOOT - 8, PW - ML, Y_FOOT - 8)
        c.setFillColor(GRAY_D)
        c.setFont('Helvetica', 6.5)
        c.drawString(ML, Y_FOOT - 20,
            'CDI WSC Hot Sale 2026  |  Vigencia: 25 de Mayo al 2 de Junio de 2026'
            '  |  Dudas: antonio.raul.tellez@walmart.com')

    # ── Sección de datos generales ───────────────────────────────────────────

    def draw_info_box(self):
        BOX_H = 112
        self._ensure(BOX_H + 8)
        c, y = self.c, self.y

        # Fondo
        c.setFillColor(GRAY_L)
        c.rect(ML, y - BOX_H, CW, BOX_H, fill=1, stroke=0)
        c.setStrokeColor(GRAY_B)
        c.setLineWidth(0.5)
        c.rect(ML, y - BOX_H, CW, BOX_H, fill=0, stroke=1)

        # Título
        c.setFillColor(BLUE)
        c.setFont('Helvetica-Bold', 10)
        c.drawString(ML + 8, y - 14, 'Datos de la Visita')

        # Dos columnas de campos
        half = CW / 2 - 6
        rows = [
            [('# Tienda', 'info_num', ML + 8), ('Nombre / Ciudad', 'info_nombre', ML + 8 + half + 12)],
            [('Auditor',  'info_aud', ML + 8), ('Fecha',          'info_fecha',  ML + 8 + half + 12)],
        ]
        for ri, row in enumerate(rows):
            row_y = y - 32 - ri * 28
            for label, fname, lx in row:
                c.setFillColor(GRAY_D)
                c.setFont('Helvetica', 7.5)
                c.drawString(lx, row_y, label)
                c.acroForm.textfield(
                    name=fname,
                    tooltip=label,
                    x=lx, y=row_y - 16,
                    width=half, height=14,
                    fontSize=9,
                    fillColor=WHITE,
                    borderColor=GRAY_B,
                    borderStyle='solid',
                    textColor=DARK,
                    forceBorder=True,
                )

        # Tipo de tienda (checkboxes)
        cb_y = y - 92
        c.setFillColor(GRAY_D)
        c.setFont('Helvetica', 7.5)
        c.drawString(ML + 8, cb_y, 'Tipo de tienda:')

        for i, label in enumerate(['Actualizada', 'No Actualizada', 'CEB BAIT']):
            cx = ML + 78 + i * 100
            c.acroForm.checkbox(
                name=f'tipo_{i}',
                tooltip=label,
                x=cx, y=cb_y - 10,
                size=10,
                fillColor=WHITE,
                borderColor=GRAY_D,
                borderStyle='solid',
                forceBorder=True,
            )
            c.setFillColor(DARK)
            c.setFont('Helvetica', 8)
            c.drawString(cx + 13, cb_y - 2, label)

        self.y = y - BOX_H - 8

    # ── Encabezado de sección ────────────────────────────────────────────────

    def draw_section_header(self, title: str, phase: str):
        self._ensure(SEC_H + ITEM_H)   # no dejar header huérfano
        c, y = self.c, self.y

        c.setFillColor(BLUE)
        c.rect(ML, y - SEC_H, CW, SEC_H, fill=1, stroke=0)

        c.setFillColor(WHITE)
        c.setFont('Helvetica-Bold', 10)
        c.drawString(ML + 8, y - 14, title)

        c.setFont('Helvetica', 7.5)
        c.drawString(ML + 8, y - 26, phase)

        self.y = y - SEC_H - 2

    # ── Ítem del checklist ───────────────────────────────────────────────────

    def draw_item(self, item: dict, row_num: int):
        self._ensure(ITEM_H)
        c, y = self.c, self.y

        # Fondo alternado
        if row_num % 2 == 0:
            c.setFillColor(GRAY_L)
            c.rect(ML, y - ITEM_H, CW, ITEM_H, fill=1, stroke=0)

        # Línea divisoria inferior
        c.setStrokeColor(GRAY_B)
        c.setLineWidth(0.3)
        c.line(ML, y - ITEM_H, ML + CW, y - ITEM_H)

        # Nombre del material
        c.setFillColor(DARK)
        c.setFont('Helvetica-Bold', 9.5)
        c.drawString(ML + 8, y - 13, item['mat'])

        # Ubicación
        c.setFillColor(GRAY_D)
        c.setFont('Helvetica', 8)
        c.drawString(ML + 8, y - 24, f"Ubicación: {item['ubi']}")

        # Nota
        c.setFillColor(ORANGE)
        c.setFont('Helvetica-Oblique', 7.5)
        nota = item['nota']
        if len(nota) > 98:
            nota = nota[:95] + '...'
        c.drawString(ML + 8, y - 34, f"Nota: {nota}")

        # ── Botones de estatus ──────────────────────────────────────────────
        radio_bottom = y - ITEM_H + 12   # 12 pt desde el piso del ítem
        radio_size   = 10

        statuses = [
            ('ok',  'OK',          GREEN,  ML + 8),
            ('bad', 'No instalado', RED,   ML + 8 + 80),
            ('wrn', 'Incorrecto',  ORANGE, ML + 8 + 175),
        ]
        for val, label, clr, rx in statuses:
            c.setFillColor(clr)
            c.setFont('Helvetica-Bold', 7.5)
            c.drawString(rx + radio_size + 3, radio_bottom + 1, label)
            c.acroForm.radio(
                name=f"est_{item['id']}",
                tooltip=f"{label}: {item['mat']}",
                value=val,
                selected=False,
                x=rx, y=radio_bottom,
                buttonStyle='circle',
                borderStyle='solid',
                size=radio_size,
                borderColor=clr,
                fillColor=WHITE,
                textColor=clr,
                forceBorder=True,
            )

        # Campo de comentarios
        cmt_x = ML + 8 + 265
        cmt_w = CW - 265 - 16
        c.setFillColor(GRAY_D)
        c.setFont('Helvetica', 7)
        c.drawString(cmt_x, radio_bottom + 1, 'Comentarios:')
        c.acroForm.textfield(
            name=f"cmt_{item['id']}",
            tooltip=f"Comentarios – {item['mat']}",
            x=cmt_x + 56, y=radio_bottom - 1,
            width=cmt_w - 56, height=12,
            fontSize=7,
            fillColor=WHITE,
            borderColor=GRAY_B,
            borderStyle='underlined',
            textColor=DARK,
            forceBorder=True,
        )

        self.y = y - ITEM_H

    # ── Firma ────────────────────────────────────────────────────────────────

    def draw_signature(self):
        self._ensure(55)
        c, y = self.c, self.y - 10

        c.setFillColor(DARK)
        c.setFont('Helvetica-Bold', 9)
        c.drawString(ML, y, 'Firma del Auditor')

        c.setStrokeColor(DARK)
        c.setLineWidth(1)
        c.line(ML, y - 28, ML + 200, y - 28)

        c.setFillColor(GRAY_D)
        c.setFont('Helvetica', 7.5)
        c.drawString(ML, y - 38, 'Nombre y firma')

        self.y = y - 50

    # ── Guardar ──────────────────────────────────────────────────────────────

    def save(self):
        self._draw_footer()
        self.c.save()


# ── Main ─────────────────────────────────────────────────────────────────────
def main():
    out = '/Users/a0t0nbw/workspace/store-checklist/checklist-hot-sale-2026.pdf'
    doc = ChecklistPDF(out)

    doc.draw_info_box()

    for row_num, sec in enumerate(SECTIONS):
        doc.draw_section_header(sec['title'], sec['phase'])
        for item in sec['items']:
            doc.draw_item(item, row_num)
            row_num += 1

    doc.draw_signature()
    doc.save()
    print(f'✅ PDF generado: {out}')


if __name__ == '__main__':
    main()
