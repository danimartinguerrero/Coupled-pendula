"""Construye GIROSCOPO.xlsx a partir de la hoja de datos original: formato
formal, notación del informe, fórmulas para todas las magnitudes y sus
incertidumbres, ajustes lineales (ESTIMACION.LINEAL) y gráficas.

Uso: python3 build.py <hoja_original.xlsx> <GIROSCOPO.xlsx>
"""
import sys
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.comments import Comment
from openpyxl.chart import ScatterChart, Reference, Series
from openpyxl.chart.error_bar import ErrorBars
from openpyxl.chart.data_source import NumDataSource, NumRef
from openpyxl.chart.marker import Marker
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText, Text
from openpyxl.chart.title import Title
from openpyxl.drawing.text import (Paragraph, ParagraphProperties, CharacterProperties,
                                   Font as DFont, RegularTextRun)
from openpyxl.drawing.line import LineProperties

SRC, OUT = sys.argv[1], sys.argv[2]

# ------------------------------------------------------------- paleta y estilo
NOCHE, REAL, COBALTO, FRANCES = '0A1736', '173A82', '2353A8', '3D74C7'
CIELO, HIELO, GRIS, PERLA, FONDO = '93B4E2', 'C2D3EC', '3E4859', 'E3E8F1', 'F2F5FA'
EDITABLE = 'FFF4CC'
FUENTE = 'Cambria'

def f(size=10, bold=False, italic=False, color=NOCHE):
    return Font(name=FUENTE, size=size, bold=bold, italic=italic, color=color)
def fill(c):
    return PatternFill('solid', start_color=c, end_color=c)
fino = Side(style='thin', color=HIELO)
pelo = Side(style='hair', color=HIELO)
CEN = Alignment(horizontal='center', vertical='center')
IZQ = Alignment(horizontal='left', vertical='center', indent=1)
DER = Alignment(horizontal='right', vertical='center')

def rich(*parts, size=10, bold=False, italic=False, color=NOCHE):
    out = []
    for p in parts:
        txt, va = (p, None) if isinstance(p, str) else p
        va = {'sub': 'subscript', 'sup': 'superscript'}.get(va, va)
        out.append(TextBlock(InlineFont(rFont=FUENTE, sz=size, b=bold, i=italic,
                                        color=color, vertAlign=va), txt))
    return CellRichText(out)

def banda(ws, fila, c0, c1, texto, color=NOCHE):
    ws.merge_cells(start_row=fila, start_column=c0, end_row=fila, end_column=c1)
    c = ws.cell(fila, c0, texto if not isinstance(texto, str) else rich(texto, bold=True, color='FFFFFF'))
    c.alignment = IZQ
    for k in range(c0, c1 + 1):
        ws.cell(fila, k).fill = fill(color)
    ws.row_dimensions[fila].height = 19

def cabecera(ws, fila, c0, textos):
    for j, t in enumerate(textos):
        c = ws.cell(fila, c0 + j, t)
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.fill = fill(PERLA)
        c.border = Border(bottom=Side(style='thin', color=NOCHE))
        if isinstance(t, str):
            c.font = f(10, bold=False)
    ws.row_dimensions[fila].height = 30

def titulo(ws, texto, sub, c1):
    ws.merge_cells(start_row=1, start_column=2, end_row=1, end_column=c1)
    ws['B1'] = texto
    ws['B1'].font = f(15, bold=True)
    ws.row_dimensions[1].height = 26
    ws.merge_cells(start_row=2, start_column=2, end_row=2, end_column=c1)
    ws['B2'] = sub
    ws['B2'].font = f(9.5, italic=True, color=GRIS)
    for k in range(2, c1 + 1):
        ws.cell(3, k).border = Border(top=Side(style='thin', color=FRANCES))

# ------------------------------------------------------------- datos originales
src = load_workbook(SRC, data_only=False)['Hoja 1']
srcv = load_workbook(SRC, data_only=True)['Hoja 1']
PREC = []            # (medida, s0, s, n, t, Ni, Nf, nota)
for r, n in [(3, 3), (4, 3), (5, 3), (6, 3), (8, 2), (9, 2), (11, 1), (12, 1)]:
    med, s0, s = srcv.cell(r, 2).value, srcv.cell(r, 3).value, srcv.cell(r, 4).value
    t, Ni, Nf = src.cell(r, 6).value, srcv.cell(r, 7).value, srcv.cell(r, 8).value
    nota = ''
    if isinstance(t, str) and t.startswith('='):
        # «=28.97/2»: se cronometraron dos periodos y se dividió entre dos
        num, den = t[1:].split('/')
        t, n, nota = float(num), int(den), 'dos periodos cronometrados'
    PREC.append((int(med), s0, s, n, float(t), Ni, Nf, nota))
PEND = []            # (medida, k, t3)
for r in range(20, 42):
    med = srcv.cell(r, 2).value
    m = srcv.cell(r, 3).value
    PEND.append((int(med), round(m / 49.8), srcv.cell(r, 4).value))

wb = Workbook()
res = wb.active
res.title = 'Resumen'
wp = wb.create_sheet('Precesión')
wn = wb.create_sheet('Péndulo')
for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False

# ============================================================= Resumen (parámetros)
ws = res
for k, v in {'A': 2.5, 'B': 22, 'C': 30, 'D': 12, 'E': 10, 'F': 3}.items():
    ws.column_dimensions[k].width = v
titulo(ws, 'Giróscopo · momento de inercia por precesión y como péndulo',
       'Práctica 5 · Laboratorio de Mecánica y Ondas · incertidumbres típicas (u) y ampliadas al 95 % (U)', 14)
banda(ws, 5, 2, 5, 'Parámetros', REAL)
PAR = [  # fila, símbolo, descripción, valor, unidad, formato, editable
    (6, rich('M'), 'masa del giróscopo (guion)', 3, 'kg', '0.0', True),
    (7, rich('g'), 'aceleración de la gravedad', 9.81, 'm/s²', '0.00', True),
    (8, rich('Δ', ('cal', 'sub')), 'resolución del calibre', 0.002, 'cm', '0.000', True),
    (9, rich('Δ', ('cr', 'sub')), 'resolución del cronómetro', 0.01, 's', '0.00', True),
    (10, rich('s', ('t', 'sub')), 'reacción al cronometrar (σ combinada, ν = 11)', "='Péndulo'!$M$5", 's', '0.000', False),
    (11, rich('u(t)'), '√(s_t² + Δ_cr²/12)', '=SQRT(D10^2+D9^2/12)', 's', '0.000', False),
    (12, rich('n', ('r', 'sub')), 'interrupciones de la barrera por vuelta', 18, '', '0', True),
    (13, rich('D'), 'diámetro de la rueda', 51.85, 'cm', '0.00', True),
    (14, rich('Δ', ('reg', 'sub')), 'resolución de la regla', 0.1, 'cm', '0.0', True),
    (15, rich('R'), 'D/2 (radio de la rueda)', '=D13/200', 'm', '0.00000', False),
    (16, rich('u(R)'), 'Δ_reg/(2√12)', '=D14/(200*SQRT(12))', 'm', '0.00000', False),
    (17, rich('m', ('1', 'sub')), 'masa de cada pesa', 49.8, 'g', '0.0', True),
]
for r, s, d, v, u, fm, ed in PAR:
    ws.cell(r, 2, s).alignment = IZQ
    ws.cell(r, 3, d).font = f(9, italic=True, color=GRIS)
    c = ws.cell(r, 4, v)
    c.number_format = fm
    c.alignment = DER
    c.font = f(10, bold=True, color=COBALTO if ed else NOCHE)
    if ed:
        c.fill = fill(EDITABLE)
    ws.cell(r, 5, u).font = f(9, italic=True, color=GRIS)
    for k in range(2, 6):
        ws.cell(r, k).border = Border(bottom=fino)
ws['D10'].comment = Comment('desviación típica combinada de los pares repetidos del péndulo', '')
ws['D17'].comment = Comment('balanza: Δ = 0,1 g → u(m) despreciable', '')

# ============================================================= Precesión
ws = wp
anchos = [2.5, 7, 8, 8, 9, 9, 5, 8, 10, 9, 8, 8, 8, 9, 8, 10, 9, 14]
for k, w in enumerate(anchos, start=1):
    ws.column_dimensions[chr(64 + k)].width = w
titulo(ws, 'Precesión · Ωω frente a d',
       'd = s − s₀ · Ω = ±2πn/t (signo de d) · ω = 2πN̄/n_r con N̄ = (N_i + N_f)/2', 18)
banda(ws, 5, 2, 18, 'Datos y magnitudes derivadas', REAL)
cab = [rich('nº'), rich('s', ('0', 'sub'), ' (cm)'), rich('s (cm)'), rich('d (cm)'), rich('u(d) (cm)'),
       rich('n', italic=True), rich('t (s)'), rich('Ω (rad/s)'), rich('u(Ω)'),
       rich('N', ('i', 'sub'), ' (s⁻¹)'), rich('N', ('f', 'sub'), ' (s⁻¹)'), rich('N̄ (s⁻¹)'),
       rich('ω (rad/s)'), rich('u(ω)'), rich('Ωω (rad²/s²)'), rich('u(Ωω)'), rich('nota')]
cabecera(ws, 6, 2, cab)
P0 = 7
PAR_ = 'Resumen!$D$'
for i, (med, s0, s, n, t, Ni, Nf, nota) in enumerate(PREC):
    r = P0 + i
    F = {
        'B': med, 'C': s0, 'D': s, 'E': f'=D{r}-C{r}',
        'F': f'=SQRT(2)*{PAR_}8/SQRT(12)', 'G': n, 'H': t,
        'I': f'=SIGN(E{r})*2*PI()*G{r}/H{r}', 'J': f'=ABS(I{r})*{PAR_}11/H{r}',
        'K': Ni, 'L': Nf, 'M': f'=(K{r}+L{r})/2',
        'N': f'=2*PI()*M{r}/{PAR_}12', 'O': f'=2*PI()*(K{r}-L{r})/(2*SQRT(3))/{PAR_}12',
        'P': f'=I{r}*N{r}', 'Q': f'=SQRT((N{r}*J{r})^2+(I{r}*O{r})^2)', 'R': nota,
    }
    fmts = {'B': '0', 'C': '0.000', 'D': '0.000', 'E': '+0.000;−0.000', 'F': '0.0000', 'G': '0',
            'H': '0.00', 'I': '+0.0000;−0.0000', 'J': '0.0000', 'K': '0.000', 'L': '0.000',
            'M': '0.000', 'N': '0.000', 'O': '0.000', 'P': '+0.000;−0.000', 'Q': '0.000'}
    for col, v in F.items():
        c = ws[f'{col}{r}']
        c.value = v
        c.number_format = fmts.get(col, 'General')
        c.alignment = CEN if col != 'R' else IZQ
        bruto = col in 'BCDGHKL'
        c.font = f(10, italic=(col == 'B'), color=COBALTO if bruto else NOCHE,
                   bold=col in ('P',))
        if col in 'FJOQ':
            c.font = f(9, color=GRIS)
        if col == 'R':
            c.font = f(8.5, italic=True, color=GRIS)
        c.border = Border(bottom=pelo)
        if col in 'PQ':
            c.fill = fill(FONDO)
P1 = P0 + len(PREC) - 1
for k in range(2, 19):
    ws.cell(P1, k).border = Border(bottom=Side(style='thin', color=NOCHE))
ws.cell(P1 + 1, 2, 'azul: datos medidos · negro: calculados · n: periodos de precesión cronometrados · '
        'N: lectura del contador (interrupciones por segundo)').font = f(8.5, italic=True, color=GRIS)

# ============================================================= Péndulo
ws = wn
anchos = [2.5, 6, 9, 9, 9, 9, 9, 9, 10, 10, 10, 3, 12, 12]
for k, w in enumerate(anchos, start=1):
    ws.column_dimensions[chr(64 + k)].width = w
titulo(ws, 'Péndulo · T² frente a 1/m',
       'Dos medidas de 3 oscilaciones por masa · T = t̄/3 · I_k = mR(gT²/4π² − R)', 14)
banda(ws, 5, 2, 11, 'Datos y magnitudes derivadas', REAL)
cab = [rich('k', italic=True), rich('m (kg)'), rich('t', ('1', 'sub'), ' (s)'), rich('t', ('2', 'sub'), ' (s)'),
       rich('½(t₁ − t₂)²'), rich('T (s)'), rich('u(T) (s)'), rich('T² (s²)'), rich('u(T²) (s²)'),
       rich('1/m (kg⁻¹)')]
cabecera(ws, 6, 2, cab)
N0 = 7
pares = {}
for med, k, t in PEND:
    pares.setdefault(k, []).append(t)
for i, k in enumerate(sorted(pares)):
    r = N0 + i
    t1, t2 = pares[k]
    F = {'B': k, 'C': f'=B{r}*{PAR_}17/1000', 'D': t1, 'E': t2, 'F': f'=(D{r}-E{r})^2/2',
         'G': f'=(D{r}+E{r})/6', 'H': f'={PAR_}11/SQRT(2)/3', 'I': f'=G{r}^2', 'J': f'=2*G{r}*H{r}',
         'K': f'=1/C{r}'}
    fmts = {'B': '0', 'C': '0.0000', 'D': '0.00', 'E': '0.00', 'F': '0.0000', 'G': '0.000',
            'H': '0.000', 'I': '0.00', 'J': '0.00', 'K': '0.000'}
    for col, v in F.items():
        c = ws[f'{col}{r}']
        c.value = v
        c.number_format = fmts[col]
        c.alignment = CEN
        c.font = f(10, italic=(col == 'B'), color=COBALTO if col in 'BDE' else NOCHE, bold=col in 'IK')
        if col in 'FHJ':
            c.font = f(9, color=GRIS)
        if col in 'IK':
            c.fill = fill(FONDO)
        c.border = Border(bottom=pelo)
N1 = N0 + len(pares) - 1
for k in range(2, 12):
    ws.cell(N1, k).border = Border(bottom=Side(style='thin', color=NOCHE))
# desviación típica combinada de los pares
banda(ws, 5, 13, 14, 'Cronometraje', REAL)
ws.cell(6, 13, rich('s', ('t', 'sub'))).alignment = IZQ
ws.cell(6, 14, 'ν').alignment = CEN
for c in (ws['M6'], ws['N6']):
    c.fill = fill(PERLA)
    c.border = Border(bottom=Side(style='thin', color=NOCHE))
# s_t = sqrt( sum(d²/2) / nº de pares ), con nu = nº de pares
ws['M7'] = f'=SQRT(SUM(F{N0}:F{N1})/COUNT(F{N0}:F{N1}))'
ws['N7'] = f'=COUNT(F{N0}:F{N1})'
ws['M7'].number_format = '0.000'
ws['M7'].font = f(10, bold=True)
ws['M7'].alignment = CEN
ws['N7'].alignment = CEN
ws['M8'] = 'σ de una medida de t, estimada con los pares repetidos'
ws['M8'].font = f(8.5, italic=True, color=GRIS)
# referencia que usa el Resumen
res['D10'] = "='Péndulo'!$M$7"
ws.cell(N1 + 1, 2, 'azul: datos medidos · negro: calculados · m = k · 49,8 g').font = f(8.5, italic=True, color=GRIS)

# ============================================================= Resumen (ajustes)
ws = res
def ajuste(c0, titulo_, xr, yr, nu_txt, filas):
    banda(ws, 5, c0, c0 + 3, titulo_, REAL)
    r = 6
    for sym, desc, form, fm, unidad in filas:
        ws.cell(r, c0, sym).alignment = IZQ
        ws.cell(r, c0 + 1, desc).font = f(9, italic=True, color=GRIS)
        c = ws.cell(r, c0 + 2, form)
        c.number_format = fm
        c.alignment = DER
        ws.cell(r, c0 + 3, unidad).font = f(9, italic=True, color=GRIS)
        for k in range(c0, c0 + 4):
            ws.cell(r, k).border = Border(bottom=fino)
        r += 1
    return r

for k, v in {'G': 10, 'H': 26, 'I': 12, 'J': 12, 'K': 3, 'L': 10, 'M': 26, 'N': 12, 'O': 12}.items():
    ws.column_dimensions[k].width = v
xP = f"'Precesión'!$E${P0}:$E${P1}"
yP = f"'Precesión'!$P${P0}:$P${P1}"
LP = lambda i, j: f'INDEX(LINEST({yP},{xP}/100,TRUE,TRUE),{i},{j})'
filas1 = [
    (rich('a'), 'pendiente (= Mg/I)', '=' + LP(1, 1), '0.0', 'rad²/(s²·m)'),
    (rich('u(a)'), '', '=' + LP(2, 1), '0.0', ''),
    (rich('b'), 'ordenada en el origen', '=' + LP(1, 2), '0.000', 'rad²/s²'),
    (rich('u(b)'), '', '=' + LP(2, 2), '0.000', ''),
    (rich('R²'), 'coeficiente de determinación', '=' + LP(3, 1), '0.0000', ''),
    (rich('ν'), 'grados de libertad (n − 2)', f'=COUNT({yP})-2', '0', ''),
    (rich('t', ('95,ν', 'sub')), 'factor de Student', '=TINV(0.05,I11)', '0.000', ''),
    (rich('I'), 'Mg/a', '=$D$6*$D$7/I6', '0.0000', 'kg·m²'),
    (rich('u(I)'), 'I·u(a)/a', '=I13*I7/I6', '0.0000', 'kg·m²'),
    (rich('U(I)'), 't₉₅ · u(I)', '=I12*I14', '0.0000', 'kg·m²'),
]
ajuste(7, 'Ajuste 1 · Ωω = a d + b', xP, yP, '', filas1)
xN = f"'Péndulo'!$K${N0}:$K${N1}"
yN = f"'Péndulo'!$I${N0}:$I${N1}"
LN = lambda i, j: f'INDEX(LINEST({yN},{xN},TRUE,TRUE),{i},{j})'
filas2 = [
    (rich('a'), 'pendiente (= 4π²I/(gR))', '=' + LN(1, 1), '0.0000', 's²·kg'),
    (rich('u(a)'), '', '=' + LN(2, 1), '0.0000', ''),
    (rich('b'), 'ordenada (teórica 4π²R/g)', '=' + LN(1, 2), '0.000', 's²'),
    (rich('u(b)'), '', '=' + LN(2, 2), '0.000', ''),
    (rich('R²'), 'coeficiente de determinación', '=' + LN(3, 1), '0.0000', ''),
    (rich('ν'), 'grados de libertad (n − 2)', f'=COUNT({yN})-2', '0', ''),
    (rich('t', ('95,ν', 'sub')), 'factor de Student', '=TINV(0.05,N11)', '0.000', ''),
    (rich('I'), 'agR/4π²', '=N6*$D$7*$D$15/(4*PI()^2)', '0.0000', 'kg·m²'),
    (rich('u(I)'), '√[(gR u(a))² + (ag u(R))²]/4π²', '=SQRT(($D$7*$D$15*N7)^2+(N6*$D$7*$D$16)^2)/(4*PI()^2)', '0.0000', 'kg·m²'),
    (rich('U(I)'), 't₉₅ · u(I)', '=N12*N14', '0.0000', 'kg·m²'),
]
ajuste(12, 'Ajuste 2 · T² = a (1/m) + b', xN, yN, '', filas2)
for c in ('I13', 'N13'):
    ws[c].font = f(10, bold=True)
    for k in range(0, 4):
        ws.cell(13, ws[c].column - 2 + k).fill = fill(FONDO)
# comparación
banda(ws, 18, 2, 5, 'Comparación', REAL)
comp = [(19, rich('4π²R/g'), 'ordenada esperada del ajuste 2', '=4*PI()^2*D15/D7', 's²', '0.000'),
        (20, rich('|I₁ − I₂|/√(U₁² + U₂²)'), 'compatibles al 95 % si ≤ 1', '=ABS(I13-N13)/SQRT(I15^2+N15^2)', '', '0.0')]
for r, s, d, v, u, fm in comp:
    ws.cell(r, 2, s).alignment = IZQ
    ws.cell(r, 3, d).font = f(9, italic=True, color=GRIS)
    c = ws.cell(r, 4, v)
    c.number_format = fm
    c.alignment = DER
    c.font = f(10, bold=True)
    ws.cell(r, 5, u).font = f(9, italic=True, color=GRIS)
    for k in range(2, 6):
        ws.cell(r, k).border = Border(bottom=fino)

# anotaciones
banda(ws, 22, 2, 15, 'Anotaciones', COBALTO)
notas = [
    '↻  d < 0: la precesión invierte su sentido → Ω y Ωω con el signo de d.',
    'u(ω) domina en Ωω: ω cae de N_i a N_f durante la medida → N uniforme en [N_f, N_i].',
    'Medida 8: dos periodos cronometrados (28,97 s), no uno.',
    'Ajuste 1 ponderado: a ≈ 199 ± 2 → mismo I; χ²/ν ≈ 1,1, barras coherentes con la dispersión.',
    '⚠  Ajuste 2: b ≈ 2,4 s² ≠ 4π²R/g ≈ 1,04 s², e I_péndulo < I_precesión → ¿R real de las pesas? ¿desequilibrio propio de la rueda?',
]
for i, t in enumerate(notas):
    r = 23 + i
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=15)
    c = ws.cell(r, 2, t)
    c.font = f(9.5)
    c.alignment = IZQ
    for k in range(2, 16):
        ws.cell(r, k).border = Border(bottom=pelo)

# ------------------------------------------------------------- gráficas
def _cp(size, bold=False, color=NOCHE):
    return CharacterProperties(latin=DFont(typeface=FUENTE), sz=size, b=bold, solidFill=color)
def tit(texto, size=1150, bold=True):
    cp = _cp(size, bold)
    rt = RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), r=[RegularTextRun(rPr=cp, t=texto)])])
    return Title(tx=Text(rich=rt), overlay=False)
def txpr(size=800, color=GRIS):
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=_cp(size, color=color)),
                                 endParaRPr=_cp(size, color=color))])
def estiliza(ch, t, xt, yt, xfmt, yfmt):
    ch.title = tit(t)
    ch.x_axis.title = tit(xt, 900, False)
    ch.y_axis.title = tit(yt, 900, False)
    ch.x_axis.txPr = txpr(); ch.y_axis.txPr = txpr()
    ch.legend.txPr = txpr(850, NOCHE)
    ch.x_axis.number_format = xfmt; ch.y_axis.number_format = yfmt
    ch.x_axis.majorGridlines = None
    ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill=PERLA))
    for ax in (ch.x_axis, ch.y_axis):
        ax.spPr = GraphicalProperties(ln=LineProperties(solidFill=GRIS, w=6350))
    ch.roundedCorners = False
    ch.legend.position = 'b'; ch.legend.overlay = False
    ch.x_axis.delete = False; ch.y_axis.delete = False

def puntos(ch, ws, xcol, ycol, ecol, r0, r1, nombre, color):
    xs = Reference(ws, min_col=xcol, min_row=r0, max_row=r1)
    ys = Reference(ws, min_col=ycol, min_row=r0, max_row=r1)
    s = Series(ys, xs, title=nombre)
    s.marker = Marker(symbol='circle', size=7)
    s.marker.graphicalProperties = GraphicalProperties(solidFill=color)
    s.marker.graphicalProperties.line.solidFill = 'FFFFFF'
    s.graphicalProperties.line.noFill = True
    eref = f"'{ws.title}'!${chr(64 + ecol)}${r0}:${chr(64 + ecol)}${r1}"
    s.errBars = ErrorBars(errDir='y', errBarType='both', errValType='cust', noEndCap=False,
                          plus=NumDataSource(numRef=NumRef(f=eref)),
                          minus=NumDataSource(numRef=NumRef(f=eref)))
    s.errBars.spPr = GraphicalProperties(ln=LineProperties(solidFill=color, w=9525))
    ch.series.append(s)

def recta(ch, ws, c0, r0, nombre, color):
    xs = Reference(ws, min_col=c0, min_row=r0, max_row=r0 + 1)
    ys = Reference(ws, min_col=c0 + 1, min_row=r0, max_row=r0 + 1)
    s = Series(ys, xs, title=nombre)
    s.marker = Marker(symbol='none')
    s.graphicalProperties.line.solidFill = color
    s.graphicalProperties.line.dashStyle = 'dash'
    s.graphicalProperties.line.width = 15875
    ch.series.append(s)

# auxiliares para las rectas de ajuste (columna S:T de cada hoja)
wp['T5'] = 'recta'; wp['T5'].font = f(8, italic=True, color='B0B8C4')
for j, x in enumerate((-3.0, 5.2)):
    wp.cell(6 + j, 20, x); wp.cell(6 + j, 21, f'=Resumen!$I$6*T{6 + j}/100+Resumen!$I$8')
    for k in (20, 21):
        wp.cell(6 + j, k).font = f(8, color='B0B8C4')
ch = ScatterChart(); ch.style = 13; ch.height, ch.width = 9, 17
puntos(ch, wp, 5, 16, 17, P0, P1, 'datos (±u)', REAL)
recta(ch, wp, 20, 6, 'ajuste lineal', FRANCES)
estiliza(ch, 'Ωω frente a d', 'd (cm)', 'Ωω (rad²/s²)', '0.0', '0')
wp.add_chart(ch, f'E{P1 + 4}')

wn['P5'] = 'recta'; wn['P5'].font = f(8, italic=True, color='B0B8C4')
for j, x in enumerate((0, 21)):
    wn.cell(6 + j, 16, x); wn.cell(6 + j, 17, f'=Resumen!$N$6*P{6 + j}+Resumen!$N$8')
    for k in (16, 17):
        wn.cell(6 + j, k).font = f(8, color='B0B8C4')
ch = ScatterChart(); ch.style = 13; ch.height, ch.width = 9, 17
puntos(ch, wn, 11, 9, 10, N0, N1, 'datos (±u)', REAL)
recta(ch, wn, 16, 6, 'ajuste lineal', FRANCES)
estiliza(ch, 'T² frente a 1/m', '1/m (kg⁻¹)', 'T² (s²)', '0', '0')
ch.x_axis.scaling.min = 0
ch.y_axis.scaling.min = 0
wn.add_chart(ch, 'M10')

# ------------------------------------------------------------- acabado
for sh in wb.worksheets:
    for row in sh.iter_rows():
        for c in row:
            if c.value is not None and c.font.name != FUENTE:
                c.font = f(10)
    sh.sheet_properties.tabColor = NOCHE if sh.title == 'Resumen' else REAL
    sh.page_setup.orientation = 'landscape'
    sh.page_setup.paperSize = sh.PAPERSIZE_A4
    sh.sheet_properties.pageSetUpPr.fitToPage = True
    sh.page_setup.fitToWidth = 1
    sh.page_setup.fitToHeight = 1
src_props = load_workbook(SRC).properties
for k in ('creator', 'lastModifiedBy', 'created'):
    setattr(wb.properties, k, getattr(src_props, k))
wp.print_area = 'A1:R32'
wn.print_area = 'A1:W30'
wb.active = 0
wb.save(OUT)
print('ok')
