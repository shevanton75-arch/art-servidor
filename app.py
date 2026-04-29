from flask import Flask, request, send_file, jsonify
from flask_cors import CORS
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.lib.units import cm, mm
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_LEFT
import io, json

app = Flask(__name__)
CORS(app)

ACTIVIDADES = [
    "Formato 104","CCSS","Plan de acción 2026","Comité Operativo","Comité de Compras",
    "Informe Técnico del Municipio/Conviniente","Informe Financiero del Municipio/Conviniente",
    "Informe de Supervisión ART","Proyección Correos y/o Orfeos",
    "Actualización Ficha Resumen del proyecto","Actualización ONE Carpeta del Convenio",
    "Actas de Reuniones","Información para la DIARI-APPUI de la CGR.",
    "Seguimiento y control","Informes de visitas de campo"
]
DEFAULT_VALUE = "Durante la semana no se realizó esta actividad"
INSTRUCCION   = "(describir que actividades realicé para este ítem; o manifestar que durante la semana no se realizó ninguna actividad para ese ítem)\n1. XXXX\n2. XXXX\n3. XXXX"
COLS = ['B','C','D','E','F','G','H','I','J','K','L','M','N','O','P']

# ── HELPERS ───────────────────────────────────────────────────────────────────
def lado(estilo):
    return Side(style=estilo)

def borde_celda(top='medium', bottom='medium', left='medium', right='medium'):
    return Border(left=lado(left), right=lado(right), top=lado(top), bottom=lado(bottom))

# ══════════════════════════════════════════════════════════════════════════════
#  EXCEL
# ══════════════════════════════════════════════════════════════════════════════
def generar_excel(convenios, registros, semana_key, semana_label, usuario):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    for conv in convenios:
        act_data = registros.get(conv['id'], {}).get(semana_key, {})
        ws = wb.create_sheet(title=conv['nombre'][:31])

        # FILA 2: Título
        titulo = f"ACTIVIDADES REALIZADAS PARA EL CONVENIO {conv['nombre']} ({semana_label.upper()})"
        ws.merge_cells('B2:P2')
        c = ws['B2']
        c.value     = titulo
        c.font      = Font(name='Arial', bold=True, size=11, color='FFFFFF')
        c.fill      = PatternFill('solid', fgColor='1F1F1F')
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border    = borde_celda()
        ws.row_dimensions[2].height = 40

        # FILA 3: Cabeceras
        for i, act in enumerate(ACTIVIDADES):
            c = ws[f'{COLS[i]}3']
            c.value     = act
            c.font      = Font(name='Arial', bold=True, size=8, color='FFFFFF')
            c.fill      = PatternFill('solid', fgColor='404040')
            c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            c.border    = borde_celda(top='medium', bottom='thin',
                                      left='medium' if i==0 else 'thin',
                                      right='medium' if i==14 else 'thin')
        ws.row_dimensions[3].height = 65

        # FILA 4: Instrucciones
        for i in range(len(ACTIVIDADES)):
            c = ws[f'{COLS[i]}4']
            c.value     = INSTRUCCION
            c.font      = Font(name='Arial', italic=True, size=7, color='999999')
            c.fill      = PatternFill('solid', fgColor='F5F5F5')
            c.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
            c.border    = borde_celda(top='thin', bottom='thin',
                                      left='medium' if i==0 else 'thin',
                                      right='medium' if i==14 else 'thin')
        ws.row_dimensions[4].height = 65

        # FILA 5: Datos
        for i, act in enumerate(ACTIVIDADES):
            val   = act_data.get(act) or DEFAULT_VALUE
            vacio = (val == DEFAULT_VALUE or not val.strip())
            c = ws[f'{COLS[i]}5']
            c.value     = val
            c.font      = Font(name='Arial', size=9, italic=vacio,
                               color='888888' if vacio else '111111')
            c.fill      = PatternFill('solid', fgColor='FAFAFA' if vacio else 'FFFFFF')
            c.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
            c.border    = borde_celda(top='thin', bottom='medium',
                                      left='medium' if i==0 else 'thin',
                                      right='medium' if i==14 else 'thin')
        ws.row_dimensions[5].height = 130

        # Anchos
        ws.column_dimensions['A'].width = 2
        for col in COLS:
            ws.column_dimensions[col].width = 30

        # Página
        ws.page_setup.orientation = 'landscape'
        ws.page_setup.fitToPage   = True
        ws.page_setup.fitToWidth  = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_view.zoomScale   = 75
        ws.freeze_panes           = 'B4'

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf

# ══════════════════════════════════════════════════════════════════════════════
#  PDF
# ══════════════════════════════════════════════════════════════════════════════
def generar_pdf(convenios, registros, semana_key, semana_label, usuario):
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4),
                            leftMargin=1.5*cm, rightMargin=1.5*cm,
                            topMargin=1.5*cm, bottomMargin=1.5*cm)

    estilos = getSampleStyleSheet()
    estilo_titulo = ParagraphStyle('Titulo', parent=estilos['Normal'],
        fontName='Helvetica-Bold', fontSize=11, textColor=colors.white,
        alignment=TA_CENTER, leading=14)
    estilo_cab = ParagraphStyle('Cab', parent=estilos['Normal'],
        fontName='Helvetica-Bold', fontSize=7, textColor=colors.white,
        alignment=TA_CENTER, leading=9, wordWrap='CJK')
    estilo_instruc = ParagraphStyle('Instruc', parent=estilos['Normal'],
        fontName='Helvetica-Oblique', fontSize=6, textColor=colors.HexColor('#999999'),
        alignment=TA_LEFT, leading=8)
    estilo_dato = ParagraphStyle('Dato', parent=estilos['Normal'],
        fontName='Helvetica', fontSize=7, textColor=colors.HexColor('#111111'),
        alignment=TA_LEFT, leading=9, wordWrap='CJK')
    estilo_vacio = ParagraphStyle('Vacio', parent=estilos['Normal'],
        fontName='Helvetica-Oblique', fontSize=7, textColor=colors.HexColor('#888888'),
        alignment=TA_LEFT, leading=9)
    estilo_h1 = ParagraphStyle('H1', parent=estilos['Normal'],
        fontName='Helvetica-Bold', fontSize=13, textColor=colors.HexColor('#111111'),
        alignment=TA_LEFT, leading=16, spaceAfter=4)
    estilo_sub = ParagraphStyle('Sub', parent=estilos['Normal'],
        fontName='Helvetica', fontSize=9, textColor=colors.HexColor('#666666'),
        alignment=TA_LEFT, leading=12, spaceAfter=10)

    story = []
    NEGRO    = colors.HexColor('#1F1F1F')
    GRIS_OSC = colors.HexColor('#404040')
    GRIS_CLA = colors.HexColor('#F5F5F5')
    BLANCO   = colors.white

    ancho_col = (landscape(A4)[0] - 3*cm) / len(ACTIVIDADES)

    for idx, conv in enumerate(convenios):
        act_data = registros.get(conv['id'], {}).get(semana_key, {})

        if idx > 0:
            story.append(PageBreak())

        story.append(Paragraph(f"CONVENIO {conv['nombre']}", estilo_h1))
        story.append(Paragraph(f"Funcionario: {usuario}  ·  {semana_label}", estilo_sub))

        # Construir tabla
        fila_titulo   = [Paragraph(
            f"ACTIVIDADES REALIZADAS PARA EL CONVENIO {conv['nombre']} ({semana_label.upper()})",
            estilo_titulo)] + [''] * (len(ACTIVIDADES)-1)

        fila_cabeceras = [Paragraph(a, estilo_cab) for a in ACTIVIDADES]
        fila_instruc   = [Paragraph(INSTRUCCION.replace('\n','<br/>'), estilo_instruc)
                          for _ in ACTIVIDADES]

        fila_datos = []
        for act in ACTIVIDADES:
            val   = act_data.get(act) or DEFAULT_VALUE
            vacio = (val == DEFAULT_VALUE or not val.strip())
            est   = estilo_vacio if vacio else estilo_dato
            fila_datos.append(Paragraph(val, est))

        data = [fila_titulo, fila_cabeceras, fila_instruc, fila_datos]
        col_widths = [ancho_col] * len(ACTIVIDADES)

        tabla = Table(data, colWidths=col_widths, repeatRows=2)
        tabla.setStyle(TableStyle([
            # Merge título
            ('SPAN',        (0,0), (-1,0)),
            # Fondos
            ('BACKGROUND',  (0,0), (-1,0), NEGRO),
            ('BACKGROUND',  (0,1), (-1,1), GRIS_OSC),
            ('BACKGROUND',  (0,2), (-1,2), GRIS_CLA),
            ('BACKGROUND',  (0,3), (-1,3), BLANCO),
            # Alineación
            ('VALIGN',      (0,0), (-1,0), 'MIDDLE'),
            ('VALIGN',      (0,1), (-1,3), 'TOP'),
            # Altura filas
            ('ROWBACKGROUNDS', (0,0), (-1,-1), [None]),
            # Bordes exteriores gruesos
            ('BOX',         (0,0), (-1,-1), 1.5, colors.black),
            ('BOX',         (0,0), (-1,0),  1.5, colors.black),
            ('BOX',         (0,1), (-1,1),  1.0, colors.HexColor('#666666')),
            # Bordes internos finos
            ('INNERGRID',   (0,1), (-1,-1), 0.5, colors.HexColor('#AAAAAA')),
            # Padding
            ('TOPPADDING',  (0,0), (-1,-1), 4),
            ('BOTTOMPADDING',(0,0),(-1,-1), 4),
            ('LEFTPADDING', (0,0), (-1,-1), 4),
            ('RIGHTPADDING',(0,0), (-1,-1), 4),
            # Altura mínima filas
            ('MINROWHEIGHT',(0,0), (-1,0),  30),
            ('MINROWHEIGHT',(0,1), (-1,1),  40),
            ('MINROWHEIGHT',(0,2), (-1,2),  40),
            ('MINROWHEIGHT',(0,3), (-1,3),  60),
        ]))

        story.append(tabla)

    doc.build(story)
    buf.seek(0)
    return buf

# ══════════════════════════════════════════════════════════════════════════════
#  RUTAS
# ══════════════════════════════════════════════════════════════════════════════
@app.route('/health', methods=['GET'])
def health():
    return jsonify({'status': 'ok'})

@app.route('/exportar/excel', methods=['POST'])
def exportar_excel():
    datos = request.json
    buf = generar_excel(
        datos['convenios'], datos['registros'],
        datos['semanaKey'], datos['semanaLabel'], datos['usuario']
    )
    nombre = f"Seguimiento_ART_{datos['usuario'].replace(' ','_')}_{datos['semanaKey'].replace('-','')}.xlsx"
    return send_file(buf, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                     as_attachment=True, download_name=nombre)

@app.route('/exportar/pdf', methods=['POST'])
def exportar_pdf():
    datos = request.json
    buf = generar_pdf(
        datos['convenios'], datos['registros'],
        datos['semanaKey'], datos['semanaLabel'], datos['usuario']
    )
    nombre = f"Seguimiento_ART_{datos['usuario'].replace(' ','_')}_{datos['semanaKey'].replace('-','')}.pdf"
    return send_file(buf, mimetype='application/pdf',
                     as_attachment=True, download_name=nombre)

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000, debug=False)
