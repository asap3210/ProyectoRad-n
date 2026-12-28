import sys, re
sys.path.insert(0, '/home/claude/app')
import numpy as np
from minipix_alfa import core
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, ScatterChart, Reference, Series
from openpyxl.chart.series import DataPoint
from openpyxl.chart.label import DataLabelList

D = '/home/claude/w/carlos/ficheros carlos pixet/'
A = 'Arial'
f = lambda **k: Font(name=A, **k)
BLUE = f(color='0000FF'); BLK = f(); BOLD = f(bold=True); WH = f(bold=True, color='FFFFFF')
SMALL = f(size=9, color='404040'); ITAL = f(italic=True, color='595959', size=9)
HDR = PatternFill('solid', fgColor='1F3864'); YEL = PatternFill('solid', fgColor='FFFF00')
ORG = PatternFill('solid', fgColor='FCE4D6'); GREY = PatternFill('solid', fgColor='F2F2F2')
thin = Side(style='thin', color='BFBFBF'); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
WRAP = Alignment(wrap_text=True, vertical='top')
COL = {'Alfa': '2F6DB5', 'Electrón': '2E9E4F', 'Mion': 'D23B3B', 'Punto': '8A4FB3'}


def hdr(ws, row, vals, col0=1, h=34):
    for i, v in enumerate(vals):
        c = ws.cell(row, col0 + i, v); c.font = WH; c.fill = HDR; c.alignment = CENTER; c.border = BOX
    ws.row_dimensions[row].height = h


def title(ws, t, sub=None):
    ws['A1'] = t; ws['A1'].font = f(bold=True, size=14)
    if sub:
        ws['A2'] = sub; ws['A2'].font = ITAL


def chart_fix(ch):
    ch.roundedCorners = False
    try:
        ch.x_axis.delete = False; ch.y_axis.delete = False
    except Exception:
        pass


# ------------------------------------------------------------------ datos
def spec(fn):
    rows = [np.array(l.replace(',', '.').split(), float) for l in open(D + fn) if l.strip()]
    out = []
    for i in range(4):
        x, y = rows[2 * i], rows[2 * i + 1]
        ev = np.repeat(x, y.astype(int))
        out.append(ev)
    return out


S = {k: spec(v) for k, v in {
    'l1': 'fichero lectura.txt', 'l2': 'fichero lectura2.txt', 'l3': 'fichero lectura3.txt',
    'h2': '2 horas lecturas.txt', 'h3': '3 horas lecturas.txt', 'd18': 'lectura 18 11 26.txt',
    'g18': '18 11 26 grafica.txt', 'pb': 'plomo tapado gra.txt'}.items()}


def cnt(k):
    e = S[k]
    return [len(x) for x in e]


def hi(k, c, thr=2000):
    return int((S[k][c] >= thr).sum())


# timeline plomo
tl = [np.array(l.split(), float) for l in open(D + 'plomo tapado gra time.txt') if l.strip()]
T = tl[0]; TL = [tl[1], tl[3], tl[5], tl[7]]
TDUR_S = float(T[-1])  # 5368.74 s

wb = Workbook()

# ================================================================== LECTURAS
wl = wb.active; wl.title = 'Lecturas'
title(wl, 'MiniPIX · Todas las lecturas (recuentos por clase de Pixet y ritmos)',
      'Celdas amarillas con texto azul = datos introducidos (editables). Todo lo demás son fórmulas. Alfa = clase "alfa" de Pixet (incluye muchos eventos de baja energía). Alfa ≥ 2 MeV = candidatas a alfas reales (criterio provisional).')
wl['A3'] = 'Nivel de confianza'; wl['B3'] = 0.95; wl['B3'].font = BLUE; wl['B3'].fill = YEL; wl['B3'].number_format = '0%'
wl['D3'] = 'Umbral de alta energía (keV)'; wl['E3'] = 2000; wl['E3'].font = BLUE; wl['E3'].fill = YEL
wl['G3'] = 'Ritmo de referencia (eventos totales/min, lectura 3 h del 17/11)'
wl['M3'] = '=G13/E13'; wl['M3'].number_format = '0.00'; wl['M3'].font = BLK
for a in ('A3', 'D3', 'G3'):
    wl[a].font = BLK
cols = ['ID', 'Fecha', 'Prueba / condiciones', 'Fichero o fuente', 'Duración (min)', 'Origen de la duración',
        'Total', 'Alfa', 'Electrón', 'Mion', 'Punto', 'Control (suma − total)',
        'Alfa ≥ 2 MeV', 'Electrón ≥ 2 MeV', 'Total por hora', 'Alfa por hora', 'Alfa IC 95 % inf.', 'Alfa IC 95 % sup.',
        'Electrón por hora', 'Mion por hora', 'Punto por hora', 'Alfa ≥ 2 MeV por hora', 'IC 95 % inf.', 'IC 95 % sup.']
hdr(wl, 5, cols, h=44)
EST = '=G{r}/$M$3'
L = [
    # id, fecha, prueba, fuente, dur, origen, tot,a,e,m,p, hiA, hiE
    ('A', '11/11/2026', 'Mascarilla FFP2 expuesta al aire del bote con granito (7 días), puesta sobre el sensor', 'Capturas de Pixet (panel Image Info)', 59.995, 'Registrada: T = 0:59:59,7', 514, 25, 122, 53, 314, None, None),
    ('B', '16/11/2026', 'Mascarilla FFP2 sin exponer al radón, sobre el sensor', 'Capturas de Pixet (panel Image Info)', 230.97, 'Registrada: T = 3:50:58,2', 1787, 117, 376, 206, 1088, None, None),
    ('C', '16/11/2026', 'Sensor sin mascarilla ni granito (se saturó por luz; solo valen los primeros ≈10 min)', 'Capturas de Pixet, captura de las 12:09', 10.1, 'Estimada (±1 min) a partir de la hora de las capturas', 343, 1, 129, 9, 204, None, None),
    ('17-a', '17/11/2026', 'Ambiente del laboratorio de Física, sin mascarilla, corcho tapando la luz', 'fichero lectura.txt', 30, 'Indicada por el equipo ("lleva 30 minutos")', sum(cnt('l1')), *cnt('l1'), hi('l1', 0), hi('l1', 1)),
    ('17-b', '17/11/2026', 'Misma medida, lectura intermedia', 'fichero lectura2.txt', EST, 'Estimada por nº de eventos (no consta)', sum(cnt('l2')), *cnt('l2'), hi('l2', 0), hi('l2', 1)),
    ('17-c', '17/11/2026', 'Misma medida, a 1 h 5 min', 'fichero lectura3.txt', 65, 'Indicada por el equipo ("1 hora 5 min")', sum(cnt('l3')), *cnt('l3'), hi('l3', 0), hi('l3', 1)),
    ('17-d', '17/11/2026', 'Misma medida, a ≈2 h', '2 horas lecturas.txt', EST, 'Estimada por nº de eventos (no consta)', sum(cnt('h2')), *cnt('h2'), hi('h2', 0), hi('h2', 1)),
    ('17-e', '17/11/2026', 'Misma medida, a ≈3 h (11 capturas, T final 3:00:35,6)', '3 horas lecturas.txt', 179.9, 'Estimada: el espectro se guardó entre las dos últimas capturas', sum(cnt('h3')), *cnt('h3'), hi('h3', 0), hi('h3', 1)),
    ('18-a', '18/11/2026', 'Lectura del 18/11 (el equipo la llama "5 horas"; condiciones por confirmar)', 'lectura 18 11 26.txt', EST, 'Estimada por nº de eventos; si fueran 5 h, ritmos ×0,84', sum(cnt('d18')), *cnt('d18'), hi('d18', 0), hi('d18', 1)),
    ('18-b', '18/11/2026', 'Lectura del 18/11 más corta (posible instante anterior de la misma medida)', '18 11 26 grafica.txt', EST, 'Estimada por nº de eventos (no consta)', sum(cnt('g18')), *cnt('g18'), hi('g18', 0), hi('g18', 1)),
    ('Pb', 'No consta', 'Sensor tapado con plomo del propio Pixet como pantalla', 'plomo tapado gra.txt (+ Timeline)', round(TDUR_S / 60, 3), 'Registrada: Timeline, 3433 fotogramas, 5368,7 s', sum(cnt('pb')), *cnt('pb'), hi('pb', 0), hi('pb', 1)),
]
R0 = 6
for i, (id_, fe, pr, fu, du, od, tot, a, e, m, p, ha, he) in enumerate(L):
    r = R0 + i
    vals = [id_, fe, pr, fu, du, od, tot, a, e, m, p]
    for j, v in enumerate(vals):
        c = wl.cell(r, 1 + j, v); c.border = BOX
        if j in (4,) and not (isinstance(v, str)):
            c.font = BLUE; c.fill = YEL
        elif j in (6, 7, 8, 9, 10):
            c.font = BLUE; c.fill = YEL
        else:
            c.font = BLK
        if j in (2, 3, 5): c.alignment = WRAP
    if isinstance(du, str):
        wl.cell(r, 5, du.format(r=r)).font = BLK
    wl.cell(r, 5).number_format = '0.0'
    wl.cell(r, 12, f'=SUM(H{r}:K{r})-G{r}')
    for j, v in ((13, ha), (14, he)):
        c = wl.cell(r, j, v if v is not None else 'n/d'); c.border = BOX
        if v is not None: c.font = BLUE; c.fill = YEL
        else: c.font = SMALL
    h = f'(E{r}/60)'
    wl.cell(r, 15, f'=G{r}/{h}')
    wl.cell(r, 16, f'=H{r}/{h}')
    wl.cell(r, 17, f'=IF(H{r}=0,0,CHIINV(1-(1-$B$3)/2,2*H{r})/2)/{h}')
    wl.cell(r, 18, f'=CHIINV((1-$B$3)/2,2*(H{r}+1))/2/{h}')
    wl.cell(r, 19, f'=I{r}/{h}'); wl.cell(r, 20, f'=J{r}/{h}'); wl.cell(r, 21, f'=K{r}/{h}')
    wl.cell(r, 22, f'=IF(ISNUMBER(M{r}),M{r}/{h},"n/d")')
    wl.cell(r, 23, f'=IF(ISNUMBER(M{r}),IF(M{r}=0,0,CHIINV(1-(1-$B$3)/2,2*M{r})/2)/{h},"n/d")')
    wl.cell(r, 24, f'=IF(ISNUMBER(M{r}),CHIINV((1-$B$3)/2,2*(M{r}+1))/2/{h},"n/d")')
    for j in range(12, 25):
        c = wl.cell(r, j); c.border = BOX; c.font = BLK if j not in (13, 14) or wl.cell(r, j).value == 'n/d' else BLUE
        if j >= 15: c.number_format = '0.0'
    wl.cell(r, 12).number_format = '0'
    wl.row_dimensions[r].height = 40
RL = R0 + len(L) - 1
wl.cell(RL + 2, 1, 'Notas').font = BOLD
nt = ['Las lecturas 17-a a 17-e son una sola medida leída en momentos distintos (los recuentos crecen de una a otra: 223, 256, 536, 962, 1415 eventos). No son pruebas independientes.',
      'Duración estimada = total de eventos / ritmo de referencia (celda M3). Supone que el ritmo total fue igual que el de la lectura de 3 h del 17/11 (≈7,9 eventos/min). Corrige la celda E de la fila si conoces la duración real: todo se recalcula.',
      'Alfa ≥ 2 MeV: eventos de la clase "alfa" con energía ≥ umbral (E3) en el espectro exportado. Los espectros no traen tiempo. Para A, B y C solo se dispone de contadores de las capturas (n/d).',
      'La lectura con plomo: el espectro tiene 686 eventos y el Timeline 690; la pequeña diferencia es porque el espectro se guardó un poco antes de terminar.',
      'Las lecturas A, B y C proceden de los informes anteriores (11/11 y 16/11). La fecha de cada una es la del reloj de Windows visible en las capturas de pantalla.']
for i, t in enumerate(nt):
    wl.cell(RL + 3 + i, 1, '• ' + t).font = SMALL
widths = [7, 12, 40, 26, 11, 30, 8, 7, 9, 7, 8, 10, 9, 10, 10, 9, 9, 9, 10, 9, 9, 11, 9, 9]
for i, w in enumerate(widths): wl.column_dimensions[chr(65 + i)].width = w
wl.freeze_panes = 'D6'
ROW = {x[0]: R0 + i for i, x in enumerate(L)}

# ================================================================== RESUMEN (gráfica por clase)
wr = wb.create_sheet('Resumen')
title(wr, 'Partículas por hora según tipo, en cada prueba (Pixet)', 'Todo enlazado a la hoja Lecturas. Muestra una lectura por prueba: la más larga de cada una.')
hdr(wr, 4, ['Prueba', 'Alfa (Pixet)', 'Electrón', 'Mion', 'Punto', 'Total'])
sel = [('A · mascarilla expuesta (1 h)', 'A'), ('B · mascarilla sin exponer (3 h 51 min)', 'B'),
       ('Ambiente 17/11 (3 h)', '17-e'), ('Ambiente 18/11', '18-a'), ('Plomo (1 h 29 min)', 'Pb')]
for i, (n, k) in enumerate(sel):
    r = 5 + i; wr.cell(r, 1, n).border = BOX
    rr = ROW[k]
    for j, colL in enumerate(['P', 'S', 'T', 'U', 'O']):
        c = wr.cell(r, 2 + j, f'=Lecturas!{colL}{rr}'); c.number_format = '0.0'; c.border = BOX; c.font = f(color='008000')
wr.column_dimensions['A'].width = 40
for c_ in 'BCDEF': wr.column_dimensions[c_].width = 12
bc = BarChart(); bc.type = 'col'; bc.title = 'Partículas por hora según tipo y prueba'; bc.y_axis.title = 'Partículas por hora'
bc.add_data(Reference(wr, min_col=2, max_col=5, min_row=4, max_row=9), titles_from_data=True)
bc.set_categories(Reference(wr, min_col=1, min_row=5, max_row=9))
for s, k in zip(bc.series, ['Alfa', 'Electrón', 'Mion', 'Punto']): s.graphicalProperties.solidFill = COL[k]
bc.legend.position = 'b'; bc.legend.overlay = False; chart_fix(bc); bc.y_axis.scaling.min = 0; bc.height = 10; bc.width = 24
wr.add_chart(bc, 'A12')

# ================================================================== PLOMO TIMELINE
wp = wb.create_sheet('Plomo_timeline')
title(wp, 'Lectura con plomo · partículas por tramos de 10 minutos (Timeline de Pixet)',
      'Fuente: plomo tapado gra time.txt (3433 fotogramas, 0 a 5368,7 s). Cada fila es un tramo; la última es parcial.')
hdr(wp, 4, ['Inicio (min)', 'Fin (min)', 'Ancho (min)', 'Alfa', 'Electrón', 'Mion', 'Punto', 'Total', 'Alfa por hora', 'Total por hora'])
nb = int(np.ceil(TDUR_S / 600))
for b in range(nb):
    r = 5 + b; t0 = b * 600; t1 = min((b + 1) * 600, TDUR_S + 0.001)
    sel_ = (T >= t0) & (T < t1)
    wp.cell(r, 1, b * 10).font = BLK
    wp.cell(r, 2, f'=MIN(A{r}+10,Lecturas!$E${ROW["Pb"]})').font = BLK
    wp.cell(r, 3, f'=B{r}-A{r}')
    for j, k in enumerate(TL):
        c = wp.cell(r, 4 + j, int(k[sel_].sum())); c.font = BLUE; c.fill = YEL
    wp.cell(r, 8, f'=SUM(D{r}:G{r})')
    wp.cell(r, 9, f'=D{r}/(C{r}/60)'); wp.cell(r, 10, f'=H{r}/(C{r}/60)')
    for j in range(1, 11):
        wp.cell(r, j).border = BOX
        if j in (1, 2, 3): wp.cell(r, j).number_format = '0.0'
        if j >= 9: wp.cell(r, j).number_format = '0.0'
re_ = 4 + nb
wp.cell(re_ + 1, 1, 'Total').font = BOLD
for j in range(4, 9):
    colL = chr(64 + j); wp.cell(re_ + 1, j, f'=SUM({colL}5:{colL}{re_})').font = BOLD
wp.cell(re_ + 2, 1, 'Control con Lecturas (Timeline = 690 eventos; espectro = 686)').font = SMALL
wp.cell(re_ + 2, 8, f'=H{re_+1}-Lecturas!G{ROW["Pb"]}').font = SMALL
wp.cell(re_ + 3, 1, 'Constancia del ritmo: chi² de las alfas (Pixet) entre tramos completos').font = SMALL
wp.cell(re_ + 3, 4, f'=SUMPRODUCT((D5:D{re_-1}-C5:C{re_-1}*SUM(D5:D{re_-1})/SUM(C5:C{re_-1}))^2/(C5:C{re_-1}*SUM(D5:D{re_-1})/SUM(C5:C{re_-1})))').number_format = '0.0'
wp.cell(re_ + 3, 5, f'=CHIDIST(D{re_+3},COUNT(D5:D{re_-1})-1)').number_format = '0.00'
wp.cell(re_ + 3, 6, '← p (alto = ritmo compatible con constante)').font = SMALL
for i, w in enumerate([11, 10, 11, 8, 9, 8, 8, 8, 12, 13]): wp.column_dimensions[chr(65 + i)].width = w
bc = BarChart(); bc.type = 'col'; bc.grouping = 'stacked'; bc.overlap = 100
bc.title = 'Plomo: partículas por tramo de 10 min'; bc.y_axis.title = 'Partículas'; bc.x_axis.title = 'Inicio del tramo (min)'
bc.add_data(Reference(wp, min_col=4, max_col=7, min_row=4, max_row=re_), titles_from_data=True)
bc.set_categories(Reference(wp, min_col=1, min_row=5, max_row=re_))
for s, k in zip(bc.series, ['Alfa', 'Electrón', 'Mion', 'Punto']): s.graphicalProperties.solidFill = COL[k]
bc.legend.position = 'b'; bc.legend.overlay = False; chart_fix(bc); bc.height = 9; bc.width = 18
wp.add_chart(bc, 'L4')

# ================================================================== ALFAS ENERGIA
we = wb.create_sheet('Alfas_energia')
title(we, 'Energía de los eventos "alfa" de Pixet y de los electrones ≥ 1 MeV, por lectura',
      'Fuente: espectros exportados. Energía en keV según la escala de Pixet (no calibrada para alfas). Una fila por evento.')
hdr(we, 4, ['Lectura', 'Clase (Pixet)', 'Energía (keV)'])
evs = []
for k, lab in (('h3', '17-e (ambiente 3 h)'), ('d18', '18-a (ambiente 18/11)'), ('g18', '18-b (18/11 corta)'), ('pb', 'Pb (plomo)')):
    for v in S[k][0]: evs.append((lab, 'Alfa', float(v)))
    for v in S[k][1][S[k][1] >= 1000]: evs.append((lab, 'Electrón', float(v)))
order = {'17-e (ambiente 3 h)': 0, '18-a (ambiente 18/11)': 1, '18-b (18/11 corta)': 2, 'Pb (plomo)': 3}
evs.sort(key=lambda t: (order[t[0]], t[2]))
for i, (lab, cl, v) in enumerate(evs):
    r = 5 + i
    we.cell(r, 1, lab).border = BOX; we.cell(r, 2, cl).border = BOX
    c = we.cell(r, 3, v); c.font = BLUE; c.border = BOX; c.number_format = '#,##0'
last = 4 + len(evs)
bands = [('< 300 keV', 0, 300), ('300–1000 keV', 300, 1000), ('1–2 MeV', 1000, 2000), ('2–3,5 MeV', 2000, 3500),
         ('3,5–5 MeV', 3500, 5000), ('5–7 MeV', 5000, 7000), ('≥ 7 MeV', 7000, 100000)]
hdr(we, 4, ['Banda de energía', 'Desde (keV)', 'Hasta (keV)', '17-e ambiente 3 h', '18-a ambiente 18/11', '18-b 18/11 corta', 'Pb plomo'], col0=5)
runs = [('17-e (ambiente 3 h)', '17-e'), ('18-a (ambiente 18/11)', '18-a'), ('18-b (18/11 corta)', '18-b'), ('Pb (plomo)', 'Pb')]
for i, (b, lo, hi_) in enumerate(bands):
    r = 5 + i; we.cell(r, 5, b).border = BOX
    for j, v in ((6, lo), (7, hi_)):
        c = we.cell(r, j, v); c.font = BLUE; c.border = BOX; c.number_format = '#,##0'
    for j, (lab, k) in enumerate(runs):
        c = we.cell(r, 8 + j, f'=COUNTIFS($A$5:$A${last},"{lab}",$B$5:$B${last},"Alfa",$C$5:$C${last},">="&$F{r},$C$5:$C${last},"<"&$G{r})')
        c.border = BOX
we.cell(12, 5, 'Total clase "alfa"').font = BOLD
for j in range(4):
    colL = chr(72 + j); we.cell(12, 8 + j, f'=SUM({colL}5:{colL}11)').font = BOLD
we.cell(13, 5, 'Control con Lecturas').font = SMALL
for j, (lab, k) in enumerate(runs):
    we.cell(13, 8 + j, f'={chr(72+j)}12-Lecturas!H{ROW[k]}').font = SMALL
hdr(we, 15, ['Banda (por hora)', '', '', '17-e ambiente 3 h', '18-a ambiente 18/11', '18-b 18/11 corta', 'Pb plomo'], col0=5)
we.cell(15, 6).value = None; we.cell(15, 7).value = None
for i, (b, lo, hi_) in enumerate(bands):
    r = 16 + i; we.cell(r, 5, b).border = BOX
    for j, (lab, k) in enumerate(runs):
        c = we.cell(r, 8 + j, f'={chr(72+j)}{5+i}/(Lecturas!$E${ROW[k]}/60)'); c.number_format = '0.0'; c.border = BOX
for col, w in zip('ABCDEFGHIJK', [22, 12, 14, 3, 18, 11, 11, 16, 18, 15, 11]): we.column_dimensions[col].width = w
bc = BarChart(); bc.type = 'col'; bc.title = 'Eventos "alfa" de Pixet por hora según su energía'; bc.y_axis.title = 'Eventos por hora'
bc.add_data(Reference(we, min_col=8, max_col=11, min_row=15, max_row=22), titles_from_data=True)
bc.set_categories(Reference(we, min_col=5, min_row=16, max_row=22))
for s, cl in zip(bc.series, ['2F6DB5', '7FA6D9', 'BFD1EA', '7F7F7F']): s.graphicalProperties.solidFill = cl
bc.legend.position = 'b'; bc.legend.overlay = False; chart_fix(bc); bc.y_axis.scaling.min = 0; bc.height = 10; bc.width = 20
we.add_chart(bc, 'E25')

# ================================================================== COMPARACIÓN
wc = wb.create_sheet('Comparación')
title(wc, 'Alfas de alta energía (≥ 2 MeV): ritmo por tramos y comparaciones',
      'Los tramos del 17/11 salen de restar lecturas acumuladas de la misma medida. Comparaciones hechas a posteriori y con pocos eventos: indicios, no pruebas.')
hdr(wc, 4, ['Tramo', 'Desde (min)', 'Hasta (min)', 'Duración (min)', 'Alfas ≥ 2 MeV', 'Por hora', 'IC 95 % inf.', 'IC 95 % sup.', 'Alfas (Pixet) todas', 'Por hora'])
r_ = lambda k, c: f'Lecturas!{c}{ROW[k]}'
tr = [
    ('17/11 · 0 a 65 min', '=0', f'={r_("17-c","E")}', f'={r_("17-c","M")}', f'={r_("17-c","H")}'),
    ('17/11 · 65 a ≈122 min', f'={r_("17-c","E")}', f'={r_("17-d","E")}', f'={r_("17-d","M")}-{r_("17-c","M")}', f'={r_("17-d","H")}-{r_("17-c","H")}'),
    ('17/11 · ≈122 a 180 min', f'={r_("17-d","E")}', f'={r_("17-e","E")}', f'={r_("17-e","M")}-{r_("17-d","M")}', f'={r_("17-e","H")}-{r_("17-d","H")}'),
    ('18/11 · 0 a ≈58 min (est.)', '=0', f'={r_("18-b","E")}', f'={r_("18-b","M")}', f'={r_("18-b","H")}'),
    ('18/11 · ≈58 a ≈251 min (est.)', f'={r_("18-b","E")}', f'={r_("18-a","E")}', f'={r_("18-a","M")}-{r_("18-b","M")}', f'={r_("18-a","H")}-{r_("18-b","H")}'),
    ('Plomo · 0 a 89 min', '=0', f'={r_("Pb","E")}', f'={r_("Pb","M")}', f'={r_("Pb","H")}'),
]
for i, (n, d, h_, a, b) in enumerate(tr):
    r = 5 + i
    wc.cell(r, 1, n)
    wc.cell(r, 2, d); wc.cell(r, 3, h_); wc.cell(r, 4, f'=C{r}-B{r}'); wc.cell(r, 5, a)
    wc.cell(r, 6, f'=E{r}/(D{r}/60)')
    wc.cell(r, 7, f'=IF(E{r}=0,0,CHIINV(1-(1-Lecturas!$B$3)/2,2*E{r})/2)/(D{r}/60)')
    wc.cell(r, 8, f'=CHIINV((1-Lecturas!$B$3)/2,2*(E{r}+1))/2/(D{r}/60)')
    wc.cell(r, 9, b); wc.cell(r, 10, f'=I{r}/(D{r}/60)')
    for j in range(1, 11):
        c = wc.cell(r, j); c.border = BOX; c.font = BLK
        if j in (2, 3, 4): c.number_format = '0.0'
        if j in (6, 7, 8, 10): c.number_format = '0.0'
        if j in (2, 3, 5, 9): c.font = f(color='008000')
wc.cell(11, 1, 'Los tramos de 18/11 suponen que la lectura corta es un instante anterior de la misma medida; su duración es estimada.').font = SMALL
# pruebas de comparación
wc.cell(13, 1, 'Comparaciones de ritmos (prueba binomial condicionada, doble cola)').font = BOLD
hdr(wc, 14, ['Comparación', 'n1', 'Duración 1 (min)', 'n2', 'Duración 2 (min)', 'Ritmo 1/hora', 'Ritmo 2/hora', 'Cociente 1/2', 'p aprox.'])
cmp_ = [('Plomo frente a ambiente 17/11 completo (3 h)', 10, 5, 'Pb', '17-e'),
        ]
rows_cmp = [('Plomo (0–89 min) frente a ambiente 17/11 (0–65 min)', 10, 5),
            ('Plomo (0–89 min) frente a ambiente 17/11 (3 h completo)', 10, None),
            ('17/11: primer tramo (0–65 min) frente a resto de la medida', 5, 'rest17'),
            ('18/11: primer tramo (≈58 min) frente a resto de la medida (est.)', 8, 9)]
# filas: (texto, filaTramoA, filaTramoB)  → usamos referencias a la tabla de tramos (filas 5..10)
def cmpr(r, text, n1, t1, n2, t2):
    wc.cell(r, 1, text)
    wc.cell(r, 2, n1); wc.cell(r, 3, t1); wc.cell(r, 4, n2); wc.cell(r, 5, t2)
    wc.cell(r, 6, f'=B{r}/(C{r}/60)'); wc.cell(r, 7, f'=D{r}/(E{r}/60)'); wc.cell(r, 8, f'=IF(G{r}=0,"",F{r}/G{r})')
    wc.cell(r, 9, f'=MIN(1,2*MIN(BINOMDIST(B{r},B{r}+D{r},C{r}/(C{r}+E{r}),TRUE),1-BINOMDIST(B{r}-1,B{r}+D{r},C{r}/(C{r}+E{r}),TRUE)))')
    for j in range(1, 10):
        c = wc.cell(r, j); c.border = BOX; c.font = BLK
        if j in (6, 7, 8): c.number_format = '0.0' if j < 8 else '0.00'
        if j == 9: c.number_format = '0.000'
        if j in (2, 3, 4, 5): c.font = f(color='008000')
    wc.cell(r, 1).alignment = WRAP
cmpr(15, 'Plomo (0–89 min) frente a ambiente 17/11 (0–65 min)', '=E10', '=D10', '=E5', '=D5')
cmpr(16, 'Plomo (0–89 min) frente a ambiente 17/11 (3 h completo)', '=E10', '=D10', f'={r_("17-e","M")}', f'={r_("17-e","E")}')
cmpr(17, '17/11: primer tramo (0–65 min) frente al resto de la medida', '=E5', '=D5', '=E6+E7', '=D6+D7')
cmpr(18, '17/11: último tramo (≈122–180 min) frente al primero (0–65 min)', '=E7', '=D7', '=E5', '=D5')
cmpr(19, '18/11: primer tramo (≈58 min) frente al resto (estimado)', '=E8', '=D8', '=E9', '=D9')
wc.cell(21, 1, 'Cómo leerlo: si el plomo (2,7/h) eliminara las alfas externas, debería quedar muy por debajo del ambiente. Pero el ambiente también marcaba pocas en su primera hora (≈3,7/h) y subía después, en las dos tardes. Por eso la comparación justa es con el mismo tiempo desde el inicio de la medida.').font = SMALL
wc.cell(21, 1).alignment = WRAP; wc.merge_cells('A21:J23')
for col, w in zip('ABCDEFGHIJ', [46, 11, 12, 11, 12, 11, 11, 11, 12, 10]): wc.column_dimensions[col].width = w
for rr in range(15, 20): wc.row_dimensions[rr].height = 28
bc = BarChart(); bc.type = 'col'; bc.title = 'Alfas de alta energía (≥ 2 MeV) por hora, por tramo de medida'; bc.y_axis.title = 'Alfas ≥ 2 MeV por hora'
bc.add_data(Reference(wc, min_col=6, min_row=4, max_row=10), titles_from_data=True)
bc.set_categories(Reference(wc, min_col=1, min_row=5, max_row=10))
s = bc.series[0]; s.graphicalProperties.solidFill = '2F6DB5'
for i, cl in enumerate(['2F6DB5', '2F6DB5', '2F6DB5', '7FA6D9', '7FA6D9', '7F7F7F']):
    pt = DataPoint(idx=i); pt.graphicalProperties.solidFill = cl; s.dPt.append(pt)
s.dLbls = DataLabelList(); s.dLbls.showVal = True; s.dLbls.showSerName = False; s.dLbls.showCatName = False; s.dLbls.showLegendKey = False; s.dLbls.numFmt = '0.0'
bc.legend = None; chart_fix(bc); bc.y_axis.scaling.min = 0; bc.height = 10; bc.width = 22
wc.add_chart(bc, 'A26')

# ================================================================== CAPTURAS 17/11
caps = [('0:16:46.8', 16 + 46.8 / 60, 137, 7, 22, 19, 89), ('0:20:50.4', 20 + 50.4 / 60, 160, 9, 28, 22, 101), ('0:27:35.0', 27 + 35 / 60, 215, 13, 39, 27, 136),
        ('0:38:41.4', 38 + 41.4 / 60, 304, 18, 55, 37, 194), ('0:52:19.0', 52 + 19 / 60, 417, 25, 80, 45, 267), ('1:03:03.5', 63 + 3.5 / 60, 508, 29, 98, 58, 323),
        ('1:22:40.8', 82 + 40.8 / 60, 640, 38, 124, 78, 400), ('1:58:14.9', 118 + 14.9 / 60, 922, 58, 174, 111, 579), ('2:00:25.5', 120 + 25.5 / 60, 944, 60, 181, 114, 589),
        ('2:57:40.2', 177 + 40.2 / 60, 1389, 95, 266, 155, 873), ('3:00:35.6', 180 + 35.6 / 60, 1423, 98, 274, 157, 894)]
wk = wb.create_sheet('Capturas_17-11')
title(wk, 'Contadores de Pixet en 11 capturas de la medida del 17/11 (acumulados)',
      'Fuente: capturas de pantalla de Prueba_17_11_2026.docx. T = tiempo transcurrido que muestra Pixet.')
hdr(wk, 4, ['Captura', 'T (h:mm:ss)', 'Minutos', 'Total', 'Alfa', 'Electrón', 'Mion', 'Punto', 'Control: suma − total', 'Alfas/h acumuladas', 'Total/h acumulado'])
for i, (tt, m, tot, a, e, mu, d) in enumerate(caps):
    r = 5 + i
    for j, v in enumerate([i + 1, tt, round(m, 3), tot, a, e, mu, d]):
        c = wk.cell(r, 1 + j, v); c.border = BOX
        if j >= 2: c.font = BLUE
        if j == 2: c.number_format = '0.00'
    wk.cell(r, 9, f'=SUM(E{r}:H{r})-D{r}'); wk.cell(r, 10, f'=E{r}/(C{r}/60)'); wk.cell(r, 11, f'=D{r}/(C{r}/60)')
    for j in (9, 10, 11): wk.cell(r, j).border = BOX; wk.cell(r, j).number_format = '0.0'
wk.cell(5 + len(caps) + 1, 1, 'Las 5 últimas capturas marcan A: 2700/2700 pero el total sigue creciendo con el mismo ritmo: se interpreta como una medida continua (por confirmar).').font = SMALL
for col, w in zip('ABCDEFGHIJK', [9, 12, 10, 9, 9, 10, 9, 9, 14, 14, 14]): wk.column_dimensions[col].width = w
sc = ScatterChart(); sc.title = 'Partículas acumuladas durante la medida del 17/11'; sc.style = 2
sc.x_axis.title = 'Tiempo (min)'; sc.y_axis.title = 'Partículas acumuladas'
x = Reference(wk, min_col=3, min_row=5, max_row=4 + len(caps))
for col, k in zip(range(5, 9), ['Alfa', 'Electrón', 'Mion', 'Punto']):
    y = Reference(wk, min_col=col, min_row=4, max_row=4 + len(caps)); se = Series(y, x, title_from_data=True)
    se.marker.symbol = 'circle'; se.marker.size = 6; se.marker.graphicalProperties.solidFill = COL[k]; se.marker.graphicalProperties.line.solidFill = COL[k]
    se.graphicalProperties.line.solidFill = COL[k]; se.graphicalProperties.line.width = 22000; se.smooth = False; sc.series.append(se)
chart_fix(sc); sc.legend.overlay = False; sc.legend.position = 'b'
sc.x_axis.scaling.min = 0; sc.y_axis.scaling.min = 0; sc.height = 9.5; sc.width = 18
wk.add_chart(sc, 'A19')

# ================================================================== IMÁGENES SUMADAS
wi = wb.create_sheet('Imágenes_sumadas')
title(wi, 'Imágenes sumadas (Sum activado) analizadas con el clasificador propio',
      'Con Sum activado Pixet guarda una sola imagen acumulada sin tiempo por evento: sirve para contar y ver formas, no para series temporales.')
hdr(wi, 4, ['Imagen', 'Prueba', 'Clústeres', 'Píxeles activos', '"Alfa" (clasificador propio)', 'Clústeres ≥ 2 MeV', 'Observación'])


def analyse(M):
    cl = core.find_clusters(M)
    return len(cl), int((M > 0).sum()), sum(1 for x in cl if x['clase'] == 'alfa'), sum(1 for x in cl if x['energia'] >= 2000)


def clog_stats(fn):
    cl = []
    for l in open(D + fn):
        if l.startswith('Frame') or not l.strip(): continue
        px = re.findall(r'\[(\d+), (\d+), (\d+)\]', l)
        cl.append(np.array(px, float)[:, 2].sum())
    cl = np.array(cl)
    return len(cl), int((cl >= 2000).sum())


img = []
MA = np.load('/home/claude/w/M.npy'); img.append(('Imagen de la lectura A (11/11)', 'A · mascarilla expuesta, 1 h', *analyse(MA), 'Imagen del análisis del 11/11 (no incluida en el zip). Pixet contó 25 alfas; en la imagen solo se ven 3 compactas.'))
MB = core.load_frame('/home/claude/w/z4/prueba tapado.txt'); img.append(('prueba tapado.txt (16/11)', 'B · mascarilla sin exponer, 3 h 51 min', *analyse(MB), 'Pixet contó 117 alfas; en la imagen se ven 7 compactas.'))
img.append(('prueba fondo.txt (16/11)', 'C · sin mascarilla (luz)', 1, 65532, 0, 0, 'Saturada: todos los píxeles activos. No analizable.'))
for fn, pr, ob in (('dia 17_11.txt', 'Ambiente 17/11', 'Probablemente de la lectura de ≈1 h (clústeres comparables a los 536 eventos de 17-c); no consta.'),
                   ('5 horas 18 11 26.txt', 'Ambiente 18/11 ("5 horas")', 'Solo 435 clústeres: no cuadra con 5 h a ritmo ambiente (≈1500). No consta a qué instante corresponde.'),
                   ('plomo tapado.txt', 'Plomo', 'Pixet contó 51 alfas; en la imagen se ven 3 compactas. Espectro: 4 alfas ≥ 2 MeV.')):
    img.append((fn, pr, *analyse(core.load_frame(D + fn)), ob))
for fn, pr in (('17.clog', 'Ambiente 17/11 (registro de clústeres)'),):
    n, h = clog_stats(fn); img.append((fn, pr, n, None, None, h, 'Registro con Sum: un solo fotograma, sin hora. Energía de clúster = suma de píxeles.'))
for i, row in enumerate(img):
    r = 5 + i
    for j, v in enumerate(row):
        c = wi.cell(r, 1 + j, v if v is not None else 'n/d'); c.border = BOX; c.font = BLUE if j in (2, 3, 4, 5) and v is not None else BLK
        if j in (0, 1, 6): c.alignment = WRAP
    wi.row_dimensions[r].height = 42
for col, w in zip('ABCDEFG', [32, 34, 11, 13, 16, 14, 70]): wi.column_dimensions[col].width = w
wi.cell(5 + len(img) + 1, 1, 'No se han podido asociar con seguridad las imágenes con los espectros (los recuentos no cuadran entre sí). Conviene anotar para cada archivo la lectura a la que pertenece.').font = SMALL

# ================================================================== TESTS (recopilación)
wt = wb.create_sheet('Tests', 0)
title(wt, 'Recopilación de pruebas con el MiniPIX · mascarillas FFP2, radón y fondo',
      'MiniPIX H10-W0314 (n.º serie 3027) · Pixet Basic 1.8.3 · modo Tracking · 1,5 s por fotograma · Sum activado · sensor de 1,98 cm². Los ritmos enlazan con la hoja Lecturas.')
hdr(wt, 4, ['ID', 'Fecha', 'Prueba', 'Exposición / duración', 'Condiciones', 'Ficheros', 'Alfas (Pixet) por hora', 'Alfas ≥ 2 MeV por hora', 'Resultado', 'Estado del dato'])
tests = [
    ('A', '11/11/2026', 'Mascarilla FFP2 expuesta al radón del bote', 'Granito 7 días en bote cerrado → bomba 35 min por la mascarilla → 1 min hasta el sensor → lectura de 1 h (2300 fotogramas)',
     'Sensor con la mascarilla encima. Fecha: reloj de las capturas (15:48).', 'Capturas de Pixet; imagen sumada', 'A',
     '25 alfas, al nivel del fondo (≈30/h). No se ve exceso de radón (señal neta estimada 0, límite superior ≈8). 11 de 25 en los primeros 10 min (esperadas ≈5, p ≈ 0,015, post hoc).', 'Una sola medida. Sin energía ni hora de cada alfa.'),
    ('B', '16/11/2026', 'Fondo bajo mascarilla sin exponer', '3 h 51 min (2700 fotogramas, 5,1 s por fotograma según T)',
     'Mascarilla FFP2 nueva sobre el sensor. Capturas a las 16:16 y 16:20.', 'Capturas de Pixet; imagen sumada', 'B',
     '117 alfas (30/h), 376 electrones, 206 muones, 1088 puntos. Es el fondo de referencia para A. Muones 54/h igual que en A.', 'Una sola medida. Alfas ≈2/h compactas en la imagen.'),
    ('C', '16/11/2026', 'Ambiente sin mascarilla ni granito', 'Válidos solo los primeros ≈10 min (de 3 h 18 min)',
     'Sensor al aire; se saturó por luz de la sala (122 542 partículas). Capturas 12:07–12:20.', 'Capturas de Pixet; imagen saturada', 'C',
     'Frente a B: electrones ≈8 veces más, puntos ≈4 veces más, muones igual. Alfas: 1 en 10 min (no concluyente).', 'Inválida salvo los primeros minutos.'),
    ('17/11', '17/11/2026', 'Ambiente del laboratorio de Física (sin mascarilla)', '3 h 0 min 35,6 s en una sola medida; leída a 30 min, 1 h 5 min, ≈2 h y ≈3 h',
     'Corcho tapando la luz exterior. 11 capturas + 5 espectros + imagen sumada.', 'fichero lectura(1-3), 2 horas, 3 horas, Prueba_17_11_2026.docx, dia 17_11, 17.clog', '17-e',
     'Ritmo total constante (≈470/h). Alfas de alta energía: 3,7/h en la 1.ª hora → 8,3 → 13,6/h en la 3.ª (indicio de subida, p post hoc ≈0,013–0,05).', 'Buena para ritmos totales. Duraciones de 3 lecturas estimadas.'),
    ('18/11', '18/11/2026', 'Lectura del 18/11 (nombrada "5 horas")', 'Duración por confirmar (estimada ≈4,2 h por nº de eventos)',
     'Condiciones por confirmar. Dos espectros (grafica y lectura) y una imagen sumada.', 'lectura 18 11 26, 18 11 26 grafica, 5 horas 18 11 26', '18-a',
     'Alfas ≥ 2 MeV: 1 en la lectura corta (≈1/h) y 34 más después (≈10/h): misma pauta que el 17/11, mucho menos al principio.', 'Duraciones y pareja de ficheros por confirmar.'),
    ('Pb', 'No consta', 'Sensor tapado con plomo (pantalla)', '1 h 29 min 29 s (3433 fotogramas, 5368,7 s)',
     'Plomo del propio Pixet como pantalla sobre el sensor. Fecha y condiciones por confirmar.', 'plomo tapado (.txt, .clog, Timeline, gra, gra size)', 'Pb',
     'Alfa (Pixet) 34/h igual que sin plomo; alfas ≥ 2 MeV: 4 (2,7/h), parecido a la 1.ª hora del ambiente (3,7/h). Sin tendencia temporal en las alfas.', 'Una sola medida; falta una lectura con plomo de ≥ 3 h para comparar a igual tiempo.'),
]
for i, (id_, fe, pr, ex, co, fi, key, re, es) in enumerate(tests):
    r = 5 + i
    vals = [id_, fe, pr, ex, co, fi]
    for j, v in enumerate(vals):
        c = wt.cell(r, 1 + j, v); c.font = BLK; c.border = BOX; c.alignment = WRAP
    rr = ROW[key]
    c = wt.cell(r, 7, f'=Lecturas!P{rr}'); c.number_format = '0.0'; c.font = f(color='008000'); c.border = BOX; c.alignment = CENTER
    c = wt.cell(r, 8, f'=Lecturas!V{rr}'); c.number_format = '0.0'; c.font = f(color='008000'); c.border = BOX; c.alignment = CENTER
    for j, v in ((9, re), (10, es)):
        c = wt.cell(r, j, v); c.font = BLK; c.border = BOX; c.alignment = WRAP
    wt.row_dimensions[r].height = 118
for col, w in zip('ABCDEFGHIJ', [7, 12, 26, 34, 34, 28, 11, 11, 52, 30]): wt.column_dimensions[col].width = w
wt.freeze_panes = 'D5'
wt.cell(12, 1, 'Datos de la fila del ambiente 17/11 y del 18/11 son los de la lectura más larga. Todas las comparaciones entre filas se hicieron después de ver los datos.').font = SMALL

# ================================================================== NOTAS
wn = wb.create_sheet('Notas')
title(wn, 'Fuentes, supuestos y datos que faltan')
lines = [('Fuentes', ''),
         ('•', 'Zip "ficheros carlos pixet": espectros de energía exportados por Pixet (4 series: alfa, electrón, mion, punto; orden supuesto por la leyenda), Timeline del plomo, imágenes sumadas (.txt, .tif, .png), registros .clog y .h5. Los .clog tienen un solo fotograma (Sum activado) y los .clog.idx están vacíos.'),
         ('•', 'Capturas de pantalla de Pixet (Prueba_17_11_2026.docx y los documentos de las pruebas A, B y C). Fechas leídas del reloj de Windows de las capturas.'),
         ('Supuestos', ''),
         ('•', 'Las lecturas "fichero lectura", lectura2, lectura3, 2 horas y 3 horas son la misma medida leída en momentos distintos (los recuentos de cada clase crecen de una a otra).'),
         ('•', 'Duraciones sin registrar: se estiman como total de eventos / 7,9 eventos por minuto (ritmo de la medida de 3 h). Se pueden corregir en Lecturas, columna E.'),
         ('•', 'Umbral de alta energía de 2000 keV: provisional, elegido por el hueco del espectro. No validado con una fuente alfa conocida.'),
         ('•', 'Intervalos de confianza: exactos de Poisson (Garwood). p de comparaciones: binomial condicionada de doble cola.'),
         ('Limitaciones', ''),
         ('•', 'La clase "alfa" de Pixet incluye muchos eventos de baja energía; en el plomo salen igual que sin plomo, así que esa clase no mide alfas externas.'),
         ('•', 'La energía de Pixet no está calibrada para alfas. Las alfas de 3–5 MeV de Pixet podrían ser alfas reales de radón y sus descendientes (5,5–7,7 MeV) degradadas, pero no se puede afirmar sin una fuente de referencia.'),
         ('•', 'Pocos eventos de alta energía (4 a 35 por lectura): intervalos anchos. Todas las comparaciones son a posteriori.'),
         ('Datos que faltan para cerrar', ''),
         ('•', 'Duración real y hora de inicio de las lecturas 17-b, 17-d, 18-a, 18-b. Qué espectro e imagen pertenecen a cada lectura del 18/11.'),
         ('•', 'Fecha y condiciones de la lectura con plomo (grosor, si se midió el mismo día que otra).'),
         ('•', 'Si las lecturas del 18/11 se hicieron con Sum desactivado y registro de clústeres (los .clog no lo muestran).')]
for i, (a, b) in enumerate(lines):
    r = 3 + i; wn.cell(r, 1, a).font = BOLD if b == '' else BLK
    c = wn.cell(r, 2, b); c.font = BLK; c.alignment = WRAP
wn.column_dimensions['A'].width = 24; wn.column_dimensions['B'].width = 130

for w in wb.worksheets:
    w.page_setup.orientation = 'landscape'; w.page_setup.fitToWidth = 1; w.page_setup.fitToHeight = 0
    w.sheet_properties.pageSetUpPr.fitToPage = True
wb.move_sheet('Lecturas', offset=0)
wb._sheets = [wb[n] for n in ['Tests', 'Lecturas', 'Resumen', 'Comparación', 'Plomo_timeline', 'Alfas_energia', 'Capturas_17-11', 'Imágenes_sumadas', 'Notas']]
out = '/home/claude/xl/Recopilacion_tests_radon_MiniPIX.xlsx'
wb.save(out); print('ok', len(evs), out)
