import csv, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.comments import Comment

CLOG = sys.argv[1]; FRAMES = sys.argv[2]; OUT = sys.argv[3]
CAP_CLOG = 30000      # filas de clog
CAP_CL = 3500         # clusters
CAP_CAND = 1400       # clusters con >=4 pixeles
CAP_AL = 300          # alfas / dudosas listadas
MAXPX = 60

F = "Arial"
bold = Font(name=F, bold=True); norm = Font(name=F); blue = Font(name=F, color="0000FF")
hdr = PatternFill("solid", fgColor="DDE6F0"); inp = PatternFill("solid", fgColor="FFF2CC")
focal = PatternFill("solid", fgColor="F8D9C8")
wb = Workbook()

# ---------------- LEEME ----------------
ws = wb.active; ws.title = "LEEME"
txt = [
 ("Clasificador de alfas del MiniPIX", True),
 ("Pega aquí el .clog y el _frames.csv de una medida y la hoja decide qué clusters son partículas alfa, igual que en el informe.", False),
 ("", False),
 ("CÓMO SE USA", True),
 ("1. Hoja 'clog': borra la columna A (desde A2) y pega el contenido del fichero .clog, una línea por fila.", False),
 ("   Cabe hasta %d líneas y %d clusters (%d con 4 o más píxeles). Si te pasas, el Resumen avisa." % (CAP_CLOG, CAP_CL, CAP_CAND), False),
 ("2. Hoja 'frames': borra desde A2 y pega el _frames.csv (con su cabecera en la fila 1, columnas separadas).", False),
 ("3. Mira la hoja 'Resumen' (tasas con su intervalo de confianza) y 'Alfas' (lista de alfas aceptadas).", False),
 ("4. Si quieres otro criterio, cambia los números amarillos de la hoja 'Parametros'. Todo se recalcula.", False),
 ("", False),
 ("EL CRITERIO (calibrado con polonio-210)", True),
 ("Un cluster es ALFA si cumple las cinco condiciones: al menos 4 píxeles, energía total ≥ 300 keV,", False),
 ("cabe en una caja de 9×9 píxeles, da ≥ 90 keV por píxel y el píxel más fuerte tiene ≤ 57 % de la energía.", False),
 ("Si cumple las cuatro primeras pero el píxel más fuerte tiene más del 57 %, es DUDOSA. El resto es OTRO.", False),
 ("Alfa clara: 20 o más píxeles. Alfa límite: de 4 a 19 píxeles.", False),
 ("", False),
 ("LÍMITES", True),
 ("- Clusters de más de %d píxeles se marcan 'otro (muy grande)': no son alfas (miden más de 9×9)." % MAXPX, False),
 ("- La energía es 'aparente': la calibración con polonio no es fiable por encima de unos 5 MeV.", False),
 ("- Con pocas alfas la tasa es muy incierta: mira siempre el intervalo de confianza.", False),
 ("- Los datos que trae este libro son el ambiente del 1-dic-2026 (5,57 h): salen 11 alfas y 28 dudosas.", False),
 ("- Los números se leen con punto decimal (formato del .clog). Si Excel te cambia las líneas al pegar, pega como texto.", False),
 ("", False),
 ("HOJAS", True),
 ("Parametros: umbrales.  clog: línea a línea.  frames: fotogramas.  Clusters: un cluster por fila y su clase.", False),
 ("Pixeles: cálculo de los clusters de 4 o más píxeles (no hace falta mirarla).  Resumen y Alfas: resultados.", False),
]
for i, (t, b) in enumerate(txt, 1):
    c = ws.cell(i, 1, t); c.font = Font(name=F, bold=b, size=13 if i == 1 else 11)
ws.column_dimensions["A"].width = 120

# ---------------- Parametros ----------------
wp = wb.create_sheet("Parametros")
params = [
 ("Píxeles mínimos", 4, "px"), ("Energía total mínima", 300, "keV"), ("Lado máximo de la caja", 9, "px"),
 ("keV por píxel mínimo", 90, "keV/px"), ("Fracción máxima del píxel más fuerte", 0.57, ""),
 ("Píxeles para alfa clara", 20, "px"), ("Periodo entre fotogramas", 1.573, "s"),
 ("Hueco que no cuenta como medida", 5, "s"), ("Desfase hora PC", 3600, "s"),
]
wp["A1"] = "Parámetro"; wp["B1"] = "Valor"; wp["C1"] = "Unidad"
for c in "ABC": wp[c + "1"].font = bold; wp[c + "1"].fill = hdr
for i, (n, v, u) in enumerate(params, 2):
    wp.cell(i, 1, n).font = norm; c = wp.cell(i, 2, v); c.font = blue; c.fill = inp; wp.cell(i, 3, u).font = norm
wp["A12"] = "Celdas amarillas: se pueden cambiar. Valores del criterio calibrado con polonio-210 (ver LEEME)."; wp["A12"].font = norm
wp["A13"] = "El período de 1,573 s es el real entre fotogramas de estas medidas (la exposición es 1,5 s)."; wp["A13"].font = norm
wp.column_dimensions["A"].width = 42; wp.column_dimensions["B"].width = 12
P = {"nmin": "Parametros!$B$2", "emin": "Parametros!$B$3", "lado": "Parametros!$B$4", "kpx": "Parametros!$B$5",
     "fmax": "Parametros!$B$6", "nclara": "Parametros!$B$7", "per": "Parametros!$B$8", "gap": "Parametros!$B$9", "off": "Parametros!$B$10"}

# ---------------- clog ----------------
wc = wb.create_sheet("clog")
for c, h in zip("ABCDE", ["linea_clog (pegar aquí)", "es_fotograma", "fotograma", "t_pc_s", "clusters_acumulados"]):
    wc[c + "1"] = h; wc[c + "1"].font = bold; wc[c + "1"].fill = hdr
lines = open(CLOG, newline="").read().replace("\r\n", "\n").split("\n")
lines = [l for l in lines if l.strip()]
assert len(lines) <= CAP_CLOG
for i in range(CAP_CLOG):
    r = i + 2
    if i < len(lines):
        c = wc.cell(r, 1, lines[i]); c.data_type = "s"; c.font = norm
    prev = r - 1
    wc.cell(r, 2, f'=IF(A{r}="","",IF(LEFT(A{r},5)="Frame",1,0))')
    wc.cell(r, 3, f'=IF(B{r}=1,VALUE(MID(A{r},7,FIND(" ",A{r},7)-7)),C{prev})' if r > 2 else f'=IF(B{r}=1,VALUE(MID(A{r},7,FIND(" ",A{r},7)-7)),0)')
    wc.cell(r, 4, f'=IF(B{r}=1,_xlfn.NUMBERVALUE(MID(A{r},FIND("(",A{r})+1,FIND(",",A{r})-FIND("(",A{r})-1),"."),D{prev})' if r > 2 else f'=IF(B{r}=1,_xlfn.NUMBERVALUE(MID(A{r},FIND("(",A{r})+1,FIND(",",A{r})-FIND("(",A{r})-1),"."),0)')
    wc.cell(r, 5, f'=E{prev}+IF(LEFT(A{r},1)="[",1,0)' if r > 2 else f'=IF(LEFT(A{r},1)="[",1,0)')
wc.column_dimensions["A"].width = 60
wc.freeze_panes = "A2"
CE = f"clog!$E$2:$E${CAP_CLOG+1}"

# ---------------- frames ----------------
wf = wb.create_sheet("frames")
rows = list(csv.reader(open(FRAMES, newline="")))
for ri, row in enumerate(rows, 1):
    for ci, v in enumerate(row, 1):
        if ri == 1:
            c = wf.cell(ri, ci, v); c.font = bold; c.fill = hdr
        else:
            try: val = float(v) if v != "" else None
            except ValueError: val = v
            if val is not None:
                c = wf.cell(ri, ci, val); c.font = norm
wf.freeze_panes = "A2"

# ---------------- Clusters ----------------
wk = wb.create_sheet("Clusters")
heads = ["n_cluster", "fila_clog", "fotograma", "hora_pc", "pixeles", "es_candidato", "cand_acum", "energia_keV", "pixel_max_keV",
         "ancho_px", "alto_px", "keV_por_pixel", "fraccion_pixel_max", "clase", "alfa_acum", "dudosa_acum", "linea_clog"]
for ci, h in enumerate(heads, 1):
    c = wk.cell(1, ci, h); c.font = bold; c.fill = hdr
# columnas: A n, B fila, C fot, D hora, E px, F cand, G candacum, H E, I Emax, J ancho, K alto, L kpx, M f, N clase, O alfaacum, P dudacum, Q linea
TOT = f"MAX({CE})"
for i in range(1, CAP_CL + 1):
    r = i + 1
    wk.cell(r, 1, i)
    wk.cell(r, 2, f'=IF(A{r}>{TOT},"",IFERROR(MATCH(A{r}-1,{CE},1)+1,1))')
    wk.cell(r, 3, f'=IF(B{r}="","",INDEX(clog!$C$2:$C${CAP_CLOG+1},B{r}))')
    wk.cell(r, 4, f'=IF(B{r}="","",(INDEX(clog!$D$2:$D${CAP_CLOG+1},B{r})+{P["off"]})/86400)').number_format = "hh:mm:ss"
    wk.cell(r, 17, f'=IF(B{r}="","",INDEX(clog!$A$2:$A${CAP_CLOG+1},B{r}))')
    wk.cell(r, 5, f'=IF(B{r}="","",LEN(Q{r})-LEN(SUBSTITUTE(Q{r},"[","")))')
    wk.cell(r, 6, f'=IF(B{r}="",0,IF(AND(E{r}>={P["nmin"]},E{r}<={MAXPX}),1,0))')
    wk.cell(r, 7, f'=F{r}' if r == 2 else f'=G{r-1}+F{r}')
    k = f'INDEX(Pixeles!$%s$2:$%s${CAP_CAND+1},G{r})'
    for col, pcol in ((8, "BA"), (9, "BB"), (10, "BE"), (11, "BF"), (12, "BG"), (13, "BH")):
        pass
    # columnas de resultado en Pixeles (ver mas abajo): E=GE? se fijan tras construir Pixeles
    wk.cell(r, 15, f'=IF(LEFT(N{r},4)="alfa",1,0)' if r == 2 else f'=O{r-1}+IF(LEFT(N{r},4)="alfa",1,0)')
    wk.cell(r, 16, f'=IF(N{r}="dudosa",1,0)' if r == 2 else f'=P{r-1}+IF(N{r}="dudosa",1,0)')
wk.freeze_panes = "A2"
wk.column_dimensions["Q"].width = 40

# ---------------- Pixeles ----------------
wx = wb.create_sheet("Pixeles")
# A cand_n, B cluster_idx, C linea, D n ; luego 4 bloques de MAXPX columnas: pos, x, y, E ; luego resultados
c0 = 5
POS = c0; X = c0 + MAXPX; Y = c0 + 2 * MAXPX; E = c0 + 3 * MAXPX; R = c0 + 4 * MAXPX
res = ["energia_keV", "pixel_max_keV", "xmin", "xmax", "ymin", "ymax", "ancho_px", "alto_px", "keV_por_pixel", "fraccion_pixel_max", "clase"]
for ci, h in enumerate(["cand_n", "cluster_idx", "linea", "pixeles"], 1):
    c = wx.cell(1, ci, h); c.font = bold; c.fill = hdr
for k in range(MAXPX):
    for base, nm in ((POS, "pos"), (X, "x"), (Y, "y"), (E, "E")):
        c = wx.cell(1, base + k, f"{nm}{k+1}"); c.font = bold; c.fill = hdr
for j, h in enumerate(res):
    c = wx.cell(1, R + j, h); c.font = bold; c.fill = hdr
rc = {h: L(R + j) for j, h in enumerate(res)}
for i in range(1, CAP_CAND + 1):
    r = i + 1
    wx.cell(r, 1, i)
    wx.cell(r, 2, f'=IF(A{r}>MAX(Clusters!$G$2:$G${CAP_CL+1}),"",MATCH(A{r}-1,Clusters!$G$2:$G${CAP_CL+1},1)+1)')
    wx.cell(r, 3, f'=IF(B{r}="","",INDEX(Clusters!$Q$2:$Q${CAP_CL+1},B{r}))')
    wx.cell(r, 4, f'=IF(B{r}="","",INDEX(Clusters!$E$2:$E${CAP_CL+1},B{r}))')
    for k in range(1, MAXPX + 1):
        pc = f"{L(POS+k-1)}{r}"
        wx.cell(r, POS + k - 1, f'=IF(OR($B{r}="",{k}>$D{r}),"",FIND("§",SUBSTITUTE($C{r},"[","§",{k})))')
        c1 = f'FIND(",",$C{r},{pc})'
        c2 = f'FIND(",",$C{r},{c1}+1)'
        wx.cell(r, X + k - 1, f'=IF({pc}="","",_xlfn.NUMBERVALUE(MID($C{r},{pc}+1,{c1}-{pc}-1),"."))')
        wx.cell(r, Y + k - 1, f'=IF({pc}="","",_xlfn.NUMBERVALUE(MID($C{r},{c1}+1,{c2}-{c1}-1),"."))')
        wx.cell(r, E + k - 1, f'=IF({pc}="","",_xlfn.NUMBERVALUE(MID($C{r},{c2}+1,FIND("]",$C{r},{c2})-{c2}-1),"."))')
    xr = f"{L(X)}{r}:{L(X+MAXPX-1)}{r}"; yr = f"{L(Y)}{r}:{L(Y+MAXPX-1)}{r}"; er = f"{L(E)}{r}:{L(E+MAXPX-1)}{r}"
    g = lambda h: f"{rc[h]}{r}"
    wx.cell(r, R + 0, f'=IF(B{r}="","",SUM({er}))')
    wx.cell(r, R + 1, f'=IF(B{r}="","",MAX({er}))')
    wx.cell(r, R + 2, f'=IF(B{r}="","",MIN({xr}))')
    wx.cell(r, R + 3, f'=IF(B{r}="","",MAX({xr}))')
    wx.cell(r, R + 4, f'=IF(B{r}="","",MIN({yr}))')
    wx.cell(r, R + 5, f'=IF(B{r}="","",MAX({yr}))')
    wx.cell(r, R + 6, f'=IF(B{r}="","",{g("xmax")}-{g("xmin")}+1)')
    wx.cell(r, R + 7, f'=IF(B{r}="","",{g("ymax")}-{g("ymin")}+1)')
    wx.cell(r, R + 8, f'=IF(B{r}="","",{g("energia_keV")}/D{r})')
    wx.cell(r, R + 9, f'=IF(B{r}="","",{g("pixel_max_keV")}/{g("energia_keV")})')
    wx.cell(r, R + 10, (f'=IF(B{r}="","",IF(AND(D{r}>={P["nmin"]},{g("energia_keV")}>={P["emin"]},{g("ancho_px")}<={P["lado"]},'
                        f'{g("alto_px")}<={P["lado"]},{g("keV_por_pixel")}>={P["kpx"]}),'
                        f'IF({g("fraccion_pixel_max")}<={P["fmax"]},IF(D{r}>={P["nclara"]},"alfa clara","alfa límite"),"dudosa"),"otro"))'))
wx.freeze_panes = "E2"

# fill Clusters results from Pixeles
def pcol(h): return f"Pixeles!${rc[h]}$2:${rc[h]}${CAP_CAND+1}"
for i in range(1, CAP_CL + 1):
    r = i + 1
    for col, h in ((8, "energia_keV"), (9, "pixel_max_keV"), (10, "ancho_px"), (11, "alto_px"), (12, "keV_por_pixel"), (13, "fraccion_pixel_max")):
        wk.cell(r, col, f'=IF(F{r}=1,INDEX({pcol(h)},G{r}),"")')
    wk.cell(r, 14, f'=IF(B{r}="","",IF(F{r}=1,INDEX({pcol("clase")},G{r}),IF(E{r}>{MAXPX},"otro (muy grande)","otro")))')
    wk.cell(r, 12).number_format = "0.0"; wk.cell(r, 13).number_format = "0.00"; wk.cell(r, 8).number_format = "0"; wk.cell(r, 9).number_format = "0"

# ---------------- Alfas ----------------
wa = wb.create_sheet("Alfas")
ah = ["n", "n_cluster", "fotograma", "hora_pc", "pixeles", "energia_keV", "caja (ancho×alto)", "keV_por_pixel", "fraccion_pixel_max", "clase"]
def listing(ws, accol, name):
    for ci, h in enumerate(ah, 1):
        c = ws.cell(1, ci, h); c.font = bold; c.fill = hdr
    for i in range(1, CAP_AL + 1):
        r = i + 1
        ws.cell(r, 1, i)
        ws.cell(r, 2, f'=IF(A{r}>MAX(Clusters!${accol}$2:${accol}${CAP_CL+1}),"",MATCH(A{r}-1,Clusters!${accol}$2:${accol}${CAP_CL+1},1)+1)')
        def ix(col): return f'=IF($B{r}="","",INDEX(Clusters!${col}$2:${col}${CAP_CL+1},$B{r}))'
        ws.cell(r, 3, ix("C")); ws.cell(r, 4, ix("D")).number_format = "hh:mm:ss"; ws.cell(r, 5, ix("E"))
        ws.cell(r, 6, ix("H")).number_format = "0"
        ws.cell(r, 7, f'=IF($B{r}="","",INDEX(Clusters!$J$2:$J${CAP_CL+1},$B{r})&"×"&INDEX(Clusters!$K$2:$K${CAP_CL+1},$B{r}))')
        ws.cell(r, 8, ix("L")).number_format = "0"; ws.cell(r, 9, ix("M")).number_format = "0.00"; ws.cell(r, 10, ix("N"))
    ws.freeze_panes = "A2"
listing(wa, "O", "Alfas")
wd = wb.create_sheet("Dudosas"); listing(wd, "P", "Dudosas")

# ---------------- Resumen ----------------
wr = wb.create_sheet("Resumen", 1)
CN = f"Clusters!$N$2:$N${CAP_CL+1}"; CEc = f"Clusters!$E$2:$E${CAP_CL+1}"
fcol = 'MATCH("segundos_desde_anterior",frames!$1:$1,0)'
rows = [
 ("RESUMEN DE LA MEDIDA", None, None),
 ("Fotogramas (según el clog)", f"=SUM(clog!$B$2:$B${CAP_CLOG+1})", "0"),
 ("Fotogramas (según el frames.csv)", "=COUNT(frames!$A$2:$A$30000)", "0"),
 ("¿Coinciden?", '=IF(B3=B4,"sí","NO: revisa que hayas pegado el mismo registro")', None),
 ("Huecos sin medida (> hueco máx.)", f'=IFERROR(COUNTIF(INDEX(frames!$A$2:$Z$30000,0,{fcol}),">"&{P["gap"]}),"sin columna")', "0"),
 ("Tiempo de medida (h)", f"=B3*{P['per']}/3600", "0.00"),
 ("Clusters totales", f"=MAX({CE})", "0"),
 ("¿Cabe todo en el libro?", f'=IF(AND(B8<={CAP_CL},SUM(Clusters!$F$2:$F${CAP_CL+1})<={CAP_CAND},B2<={CAP_CLOG}),"sí","NO: el registro es demasiado grande")', None),
 ("", None, None),
 ("Clase", "Cantidad", "Por hora"),
]
for i, (a, b, fmt) in enumerate(rows, 1):
    ca = wr.cell(i, 1, a); ca.font = bold if (i == 1 or i == 10) else norm
    if b is not None:
        cb = wr.cell(i, 2, b); cb.font = norm
        if fmt: cb.number_format = fmt
wr["B10"].font = bold; wr["C10"].font = bold
wr["D10"] = "IC 95 % inferior (por hora)"; wr["E10"] = "IC 95 % superior (por hora)"
for c in "ABCDE": wr[c + "10"].fill = hdr; wr[c + "10"].font = bold
classes = [("alfa clara", "alfa clara"), ("alfa límite", "alfa límite"), ("dudosa", "dudosa"), ("otro", None)]
r = 11
for nm, key in classes:
    wr.cell(r, 1, nm).font = norm
    if key:
        wr.cell(r, 2, f'=COUNTIF({CN},"{key}")')
    else:
        wr.cell(r, 2, f'=COUNTIF({CN},"otro*")')
    r += 1
wr.cell(r, 1, "ALFAS (clara + límite)").font = bold; wr.cell(r, 2, "=B11+B12").font = bold
ALF = r
for rr in list(range(11, 16)):
    wr.cell(rr, 3, f"=B{rr}/$B$6").number_format = "0.00"
    wr.cell(rr, 4, f'=IF(B{rr}=0,0,_xlfn.CHISQ.INV.RT(0.975,2*B{rr})/2/$B$6)').number_format = "0.00"
    wr.cell(rr, 5, f'=_xlfn.CHISQ.INV.RT(0.025,2*B{rr}+2)/2/$B$6').number_format = "0.00"
for c in "ABCDE": wr[f"{c}{ALF}"].fill = focal
wr.cell(17, 1, "Clusters por tamaño (no son alfas)").font = bold
wr.cell(18, 1, "1 píxel"); wr.cell(18, 2, f'=COUNTIF({CEc},1)')
wr.cell(19, 1, "2 o 3 píxeles"); wr.cell(19, 2, f'=COUNTIF({CEc},2)+COUNTIF({CEc},3)')
wr.cell(20, 1, "4 o más píxeles"); wr.cell(20, 2, f'=COUNTIF({CEc},">=4")')
for rr in (18, 19, 20):
    wr.cell(rr, 3, f"=B{rr}/$B$6").number_format = "0.0"
wr.cell(22, 1, "Cómo leerlo: 'Por hora' = cantidad / horas de medida. El IC 95 % es el intervalo de confianza de Poisson: con pocas alfas es ancho.").font = norm
wr.cell(23, 1, "Para comparar dos medidas (p. ej. cobre frente a ambiente), compara sus intervalos: si se solapan, la diferencia no es concluyente.").font = norm
wr.column_dimensions["A"].width = 38; wr.column_dimensions["B"].width = 18
for c in "CDE": wr.column_dimensions[c].width = 26
wb.save(OUT)
print("guardado", OUT)
