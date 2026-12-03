"""Genera tablas (LaTeX), datos para pgfplots, valores y capturas del
apartado de análisis del informe del péndulo de Pohl.

Uso: python3 gen.py <datos_tex.json> <orig.xlsx> <carpeta_informe>
"""
import io, json, math, os, sys
import numpy as np
from PIL import Image
from openpyxl import load_workbook

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from defaults import propone

TEXJSON, XLSX, OUT = sys.argv[1:4]
os.makedirs(f'{OUT}/tablas', exist_ok=True)
os.makedirs(f'{OUT}/datos', exist_ok=True)
os.makedirs(f'{OUT}/figuras', exist_ok=True)

DELTA = 0.1
UT = DELTA / (2 * math.sqrt(3))
# factores de Student al 95 %
T95 = {1: 12.706, 2: 4.303, 3: 3.182, 4: 2.776, 5: 2.571, 6: 2.447, 7: 2.365, 8: 2.306,
       9: 2.262, 10: 2.228, 11: 2.201, 12: 2.179, 13: 2.160, 14: 2.145, 15: 2.131,
       16: 2.120, 17: 2.110, 18: 2.101, 19: 2.093, 20: 2.086}

# ------------------------------------------------------------------ redondeo
def cifras(u):
    """Posición decimal: 1 cifra significativa (2 si la primera es un 1)."""
    if u <= 0:
        return 3
    e = math.floor(math.log10(u))
    lead = int(u / 10 ** e)
    nd = -e + (1 if lead == 1 else 0)
    return max(nd, 0)

def pm(v, u, nd=None):
    nd = cifras(u) if nd is None else nd
    return f'\\num{{{v:.{nd}f} \\pm {u:.{nd}f}}}'

def n_(v, nd):
    return f'\\num{{{v:.{nd}f}}}'

def guarda(nombre, texto):
    with open(f'{OUT}/tablas/{nombre}', 'w', encoding='utf-8') as f:
        f.write(texto)

def ajuste(x, y):
    x = np.asarray(x, float); y = np.asarray(y, float); n = len(x)
    xm = x.mean(); Sxx = ((x - xm) ** 2).sum()
    b = ((x - xm) * (y - y.mean())).sum() / Sxx
    A = y.mean() - b * xm
    r = y - (A + b * x)
    s = math.sqrt((r ** 2).sum() / (n - 2))
    ub = s / math.sqrt(Sxx)
    uA = s * math.sqrt(1 / n + xm ** 2 / Sxx)
    R2 = 1 - (r ** 2).sum() / ((y - y.mean()) ** 2).sum()
    return b, ub, A, uA, R2, r

# ================================================================== LIBRE
D = json.load(open(TEXJSON))
L = D['libre']
AMORT = ['0', '4', '6']
ROT = {'0': 'sin puente', '4': 'puente 4', '6': 'puente 6'}
EXCL = {('0', 3): {1}, ('4', 3): {13}, ('6', 2): {8}}
MOTIVO = {('0', 3): 'pico de la suelta', ('4', 3): 'pico espurio ($\\Delta t=\\SI{0,7}{\\second}$)',
          ('6', 2): 'pico espurio al detener el anillo'}
serie = {}
k = 0
for g in AMORT:
    for m in (1, 2, 3):
        a = np.array(L[k]); k += 1
        serie[(g, m)] = dict(t=a[:, 1], h=a[:, 3], ex=EXCL.get((g, m), set()))

# ---- tabla de datos (t_n, φ_n) ----------------------------------------------
def tabla_datos(g, ancho):
    filas = max(len(serie[(g, m)]['t']) for m in (1, 2, 3))
    L_ = []
    L_.append('\\begin{tabular}{@{}r' + ' rr' * 3 + '@{}}')
    L_.append('\\toprule')
    L_.append(' & \\multicolumn{2}{c}{Medida 1} & \\multicolumn{2}{c}{Medida 2} & \\multicolumn{2}{c}{Medida 3} \\\\')
    L_.append('\\cmidrule(lr){2-3}\\cmidrule(lr){4-5}\\cmidrule(l){6-7}')
    L_.append('$n$ & $t_n$ & $\\varphi_n$ & $t_n$ & $\\varphi_n$ & $t_n$ & $\\varphi_n$ \\\\')
    L_.append('\\midrule')
    for i in range(filas):
        c = [f'{i + 1}']
        for m in (1, 2, 3):
            s = serie[(g, m)]
            if i < len(s['t']):
                tt, hh = f'{s["t"][i]:.1f}', f'{s["h"][i]:.1f}'
                if (i + 1) in s['ex']:
                    c += [f'\\excl{{{tt}}}', f'\\excl{{{hh}}}\\rlap{{$^{{*}}$}}']
                else:
                    c += [tt, hh]
            else:
                c += ['', '']
        L_.append(' & '.join(c) + ' \\\\')
    L_.append('\\bottomrule')
    L_.append('\\end{tabular}')
    return '\n'.join(L_)

guarda('libre-datos-0.tex', tabla_datos('0', 1))
guarda('libre-datos-4.tex', tabla_datos('4', 1))
guarda('libre-datos-6.tex', tabla_datos('6', 1))

# ---- ajustes ----------------------------------------------------------------
fit = {}
for (g, m), s in serie.items():
    n = np.arange(1, len(s['t']) + 1)
    keep = np.array([x not in s['ex'] for x in n])
    b, ub, A, uA, R2, r = ajuste(s['t'][keep], np.log(s['h'][keep]))
    nn, tt = n[keep], s['t'][keep]
    Text = (tt[-1] - tt[0]) / (nn[-1] - nn[0])
    uText = math.sqrt(2) * UT / (nn[-1] - nn[0])
    TL, uTL, *_ = ajuste(nn, tt)
    fit[(g, m)] = dict(N=int(keep.sum()), gamma=-b, ug=ub, a=A, ua=uA, R2=R2, res=r,
                       t=tt, lnh=np.log(s['h'][keep]), Text=Text, uText=uText, TL=TL, uTL=uTL,
                       n1=int(nn[0]), nN=int(nn[-1]), t1=tt[0], tN=tt[-1],
                       tex=s['t'][~keep], lnex=np.log(s['h'][~keep]))
    with open(f'{OUT}/datos/libre-g{g}-m{m}.dat', 'w') as f:
        f.write('t lnphi res\n')
        for x, y, z in zip(tt, np.log(s['h'][keep]), r):
            f.write(f'{x:.2f} {y:.5f} {z:.5f}\n')
    with open(f'{OUT}/datos/libre-g{g}-m{m}-rel.dat', 'w') as f:
        f.write('x y\n')
        lh = np.log(s['h'][keep])
        for x, y in zip(tt - tt[0], lh[0] - lh):
            f.write(f'{x:.2f} {y:.5f}\n')
    with open(f'{OUT}/datos/libre-g{g}-m{m}-excl.dat', 'w') as f:
        f.write('t lnphi\n')
        for x, y in zip(s['t'][~keep], np.log(s['h'][~keep])):
            f.write(f'{x:.2f} {y:.5f}\n')

# ---- periodo y frecuencia natural --------------------------------------------
Ts = np.array([fit[('0', m)]['Text'] for m in (1, 2, 3)])
uBs = np.array([fit[('0', m)]['uText'] for m in (1, 2, 3)])
Tm = Ts.mean()
uT = math.sqrt(Ts.var(ddof=1) / 3 + (uBs ** 2).sum() / 9)
gam = {}
for g in AMORT:
    gs = np.array([fit[(g, m)]['gamma'] for m in (1, 2, 3)])
    gam[g] = (gs.mean(), gs.std(ddof=1) / math.sqrt(3))
w = 2 * math.pi / Tm
uw = 2 * math.pi * uT / Tm ** 2
g0, ug0 = gam['0']
w0 = math.sqrt(w ** 2 + g0 ** 2)
uw0 = math.sqrt((w * uw) ** 2 + (g0 * ug0) ** 2) / w0
t2 = T95[2]

L_ = ['\\begin{tabular}{@{}c c S[table-format=2.1] S[table-format=2.1] c c@{}}', '\\toprule',
      'Medida & $N$ & {$t_1$ (\\si{\\second})} & {$t_N$ (\\si{\\second})} & '
      '$T=\\dfrac{t_N-t_1}{N-1}$ (\\si{\\second}) & $T$ (ajuste $t_n$--$n$, \\si{\\second}) \\\\', '\\midrule']
for m in (1, 2, 3):
    f_ = fit[('0', m)]
    L_.append(f'{m} & {f_["nN"] - f_["n1"] + 1} & {f_["t1"]:.1f} & {f_["tN"]:.1f} & '
              f'{pm(f_["Text"], f_["uText"])} & {pm(f_["TL"], f_["uTL"])} \\\\')
L_ += ['\\bottomrule', '\\end{tabular}']
guarda('libre-periodo.tex', '\n'.join(L_))

# ---- tabla de ajustes de gamma -------------------------------------------------
L_ = ['\\begin{tabular}{@{}l c c c c c@{}}', '\\toprule',
      'Amortiguamiento & Medida & $N$ & $a=\\ln\\varphi(0)$ & $\\gamma$ (\\si[per-mode=power]{\\per\\second}) & $R^{2}$ \\\\',
      '\\midrule']
for g in AMORT:
    for m in (1, 2, 3):
        f_ = fit[(g, m)]
        lab = f'\\multirow{{3}}{{*}}{{$\\gamma_{g}$ · {ROT[g]}}}' if m == 1 else ''
        L_.append(f'{lab} & {m} & {f_["N"]} & {pm(f_["a"], f_["ua"])} & {pm(f_["gamma"], f_["ug"])} & '
                  f'{n_(f_["R2"], 3)} \\\\')
    gm, ugm = gam[g]
    L_.append(f'\\rowcolor{{azulfondo}} & \\multicolumn{{3}}{{r}}{{\\small media, $\\bar\\gamma_{g}$}} & '
              f'{pm(gm, ugm)} & \\\\')
    if g != '6':
        L_.append('\\addlinespace[2pt]')
L_ += ['\\bottomrule', '\\end{tabular}']
guarda('libre-gamma.tex', '\n'.join(L_))

# ================================================================== FORZADA
wb = load_workbook(XLSX)
PASOS = [('-3', 'Resonancia valor -3'), ('-2', 'Resonancia valor -2'), ('-1', 'Resonancia valor -1'),
         ('R', 'Resonancia valor central'), ('+1', 'Resonancia valor +1'), ('+2', 'Resonancia valor +2'),
         ('+3', 'Resonancia valor +3')]
AMX = [('0', 'SIN PASO'), ('4', 'PASO 4'), ('6', 'PASO 6')]
FZ = {}
imgs_R = []
for p, sh in PASOS:
    ws = wb[sh]
    blocks = [r for r in range(1, ws.max_row + 1) if isinstance(ws.cell(r, 2).value, str) and 'PASO' in ws.cell(r, 2).value]
    data = {}
    for i, b in enumerate(blocks):
        end = blocks[i + 1] - 1 if i + 1 < len(blocks) else ws.max_row
        data[ws.cell(b, 2).value] = np.array([[ws.cell(r, c).value for c in range(2, 7)]
                                              for r in range(b + 2, end + 1) if ws.cell(r, 3).value is not None], float)
    if p == 'R':
        imgs_R = [im._data() for im in sorted(ws._images, key=lambda im: im.anchor._from.row)]
    for g, key in AMX:
        a = data[key]; t = a[:, 1]; h = a[:, 3]; n = np.arange(1, len(t) + 1)
        n0, excl, ok = propone(t, h)
        wv = (n >= n0) & np.array([x not in excl for x in n])
        N = int(wv.sum()); nn = n[wv].astype(float); tt = t[wv]; hh = h[wv]
        Sxx = ((nn - nn.mean()) ** 2).sum()
        T = ((nn - nn.mean()) * (tt - tt.mean())).sum() / Sxx
        sres = math.sqrt(((tt - tt.mean() - T * (nn - nn.mean())) ** 2).sum() / (N - 2))
        uTf = math.sqrt(max(sres ** 2, UT ** 2) / Sxx)
        Om = 2 * math.pi / T; uOm = Om * uTf / T
        beta = hh.mean(); ub = hh.std(ddof=1) / math.sqrt(N)
        dl = np.polyfit(tt, hh, 1)[0] * (N - 1) * T / beta
        FZ[(p, g)] = dict(t=t, h=h, n0=int(n0), excl=excl, N=N, T=T, uT=uTf, Om=Om, uOm=uOm,
                          beta=beta, ub=ub, delta=dl, est=abs(dl) <= 0.10, dup=(p == '+2' and g == '6'))

# ---- tabla resumen de la forzada ---------------------------------------------
L_ = ['\\begin{tabular}{@{}c' + ' cc' * 3 + '@{}}', '\\toprule']
L_.append(' & \\multicolumn{2}{c}{$\\gamma_0$ · sin puente} & \\multicolumn{2}{c}{$\\gamma_4$ · puente 4} '
          '& \\multicolumn{2}{c}{$\\gamma_6$ · puente 6} \\\\')
L_.append('\\cmidrule(lr){2-3}\\cmidrule(lr){4-5}\\cmidrule(l){6-7}')
L_.append('Paso & $\\Omega$ (\\si{\\radian\\per\\second}) & $\\beta$ (\\si{\\degree}) '
          '& $\\Omega$ (\\si{\\radian\\per\\second}) & $\\beta$ (\\si{\\degree}) '
          '& $\\Omega$ (\\si{\\radian\\per\\second}) & $\\beta$ (\\si{\\degree}) \\\\')
L_.append('\\midrule')
for p, _ in PASOS:
    c = ['R' if p == 'R' else f'${p.replace("-", "-")}$']
    for g, _ in AMX:
        v = FZ[(p, g)]
        if v['dup']:
            c += ['\\multicolumn{2}{c}{\\textcolor{grispizarra}{\\footnotesize duplicado de $\\gamma_4$}}']
            continue
        mark = '' if v['est'] else '\\rlap{$^{\\dagger}$}'
        c += [pm(v['Om'], v['uOm'], 3), pm(v['beta'], v['ub'], 1) + mark]
    row = ' & '.join(c) + ' \\\\'
    if p == 'R':
        row = '\\rowcolor{azulfondo} ' + row
    L_.append(row)
L_ += ['\\bottomrule', '\\end{tabular}']
guarda('forzada-resumen.tex', '\n'.join(L_))

# ---- datos para la gráfica de resonancia ---------------------------------------
for g, _ in AMX:
    for estado in ('ok', 'no'):
        with open(f'{OUT}/datos/forzada-g{g}-{estado}.dat', 'w') as f:
            f.write('Om uOm beta ub\n')
            for p, _ in PASOS:
                v = FZ[(p, g)]
                if v['dup'] or (v['est'] != (estado == 'ok')):
                    continue
                f.write(f'{v["Om"]:.5f} {v["uOm"]:.5f} {v["beta"]:.3f} {v["ub"]:.3f}\n')

# ---- frecuencias de resonancia esperadas y observadas -------------------------
WR = {}
for g in AMORT:
    gm, ugm = gam[g]
    WRv = math.sqrt(w0 ** 2 - 2 * gm ** 2)
    uWR = math.sqrt((w0 * uw0) ** 2 + (2 * gm * ugm) ** 2) / WRv
    cand = [(FZ[(p, g)]['beta'], p) for p, _ in PASOS if not FZ[(p, g)]['dup']]
    bmax, pmax = max(cand)
    v = FZ[(pmax, g)]
    U1 = t2 * uWR
    U2 = T95[v['N'] - 2] * v['uOm']
    d = abs(WRv - v['Om'])
    WR[g] = dict(WR=WRv, uWR=uWR, U=U1, p=pmax, Om=v['Om'], uOm=v['uOm'], UOm=U2,
                 d=d, Ud=math.sqrt(U1 ** 2 + U2 ** 2), beta=bmax)
L_ = ['\\begin{tabular}{@{}l c c c c c@{}}', '\\toprule',
      ' & \\multicolumn{2}{c}{Esperada, $\\WR=\\sqrt{\\wz^{2}-2\\gamma^{2}}$} & \\multicolumn{2}{c}{Máximo medido} & \\\\',
      '\\cmidrule(lr){2-3}\\cmidrule(lr){4-5}',
      ' & $\\WR\\pm u$ (\\si{\\radian\\per\\second}) & $U$ & $\\Omega_{\\max}\\pm u$ (\\si{\\radian\\per\\second}) & paso '
      '& $\\dfrac{|\\WR-\\Omega_{\\max}|}{\\sqrt{U^{2}+U_{\\max}^{2}}}$ \\\\', '\\midrule']
for g in AMORT:
    r = WR[g]
    L_.append(f'$\\gamma_{g}$ · {ROT[g]} & {pm(r["WR"], r["uWR"], 3)} & {n_(r["U"], 2)} & '
              f'{pm(r["Om"], r["uOm"], 3)} & {r["p"] if r["p"] == "R" else "$" + r["p"] + "$"} & {n_(r["d"] / r["Ud"], 1)} \\\\')
L_ += ['\\bottomrule', '\\end{tabular}']
guarda('forzada-WR.tex', '\n'.join(L_))

# ---- valores para el texto -----------------------------------------------------
def mac(nombre, txt):
    return f'\\newcommand{{\\{nombre}}}{{{txt}}}\n'
vals = ''
vals += mac('valT', pm(Tm, uT)) + mac('valTU', pm(Tm, t2 * uT))
vals += mac('valw', pm(w, uw)) + mac('valwz', pm(w0, uw0)) + mac('valwzU', pm(w0, t2 * uw0))
for g, nm in zip(AMORT, ('Cero', 'Cuatro', 'Seis')):
    gm, ugm = gam[g]
    vals += mac(f'valG{nm}', pm(gm, ugm)) + mac(f'valG{nm}U', pm(gm, t2 * ugm))
    vals += mac(f'valWR{nm}', pm(WR[g]['WR'], WR[g]['uWR'], 3))
    vals += mac(f'valQ{nm}', n_(w0 / (2 * gm), 0))
vals += mac('valDw', n_(w0 - w, 4))
with open(f'{OUT}/tablas/valores.tex', 'w', encoding='utf-8') as f:
    f.write('% Valores calculados por scripts/analisis/gen.py\n' + vals)
with open(f'{OUT}/datos/resonancia-esperada.dat', 'w') as f:
    f.write('g WR U\n')
    for g in AMORT:
        f.write(f'{g} {WR[g]["WR"]:.5f} {WR[g]["U"]:.5f}\n')

# ---- ajustes: rectas para las gráficas -------------------------------------------
with open(f'{OUT}/tablas/ajustes-libre.tex', 'w', encoding='utf-8') as f:
    f.write('% a y gamma de cada ajuste ln(phi_n) = a - gamma t_n\n')
    for (g, m), v in fit.items():
        tag = {'0': 'o', '4': 'c', '6': 's'}[g] + 'abc'[m - 1]
        f.write(f'\\def\\fitA{tag}{{{v["a"]:.5f}}}\\def\\fitG{tag}{{{v["gamma"]:.6f}}}'
                f'\\def\\fitI{tag}{{{v["t"][0]:.2f}}}\\def\\fitF{tag}{{{v["t"][-1]:.2f}}}\n')
    for g in AMORT:
        tag = {'0': 'o', '4': 'c', '6': 's'}[g]
        f.write(f'\\def\\fitGm{tag}{{{gam[g][0]:.6f}}}\n')
    for g in AMORT:
        tag = {'0': 'o', '4': 'c', '6': 's'}[g]
        f.write(f'\\def\\WR{tag}{{{WR[g]["WR"]:.5f}}}\\def\\UWR{tag}{{{WR[g]["U"]:.5f}}}\n')

# ---- apéndice: datos brutos de la forzada ----------------------------------------
TIT = {'-3': 'tres pasos por debajo', '-2': 'dos pasos por debajo', '-1': 'un paso por debajo',
       'R': 'resonancia', '+1': 'un paso por encima', '+2': 'dos pasos por encima', '+3': 'tres pasos por encima'}
ap = []
for p, _ in PASOS:
    filas = max(len(FZ[(p, g)]['t']) for g, _ in AMX)
    T_ = ['\\begin{table}[!htbp]', '\\centering', '\\footnotesize', '\\setlength{\\tabcolsep}{4pt}',
          '\\renewcommand{\\arraystretch}{0.92}',
          f'\\caption{{Oscilación forzada, paso {"R" if p == "R" else "$" + p + "$"} ({TIT[p]}): máximos registrados. '
          'En gris, el transitorio ($n<n_0$); con $^{*}$, picos excluidos.}',
          f'\\label{{tab:ap-{p.replace("+", "p").replace("-", "m")}}}',
          '\\begin{tabular}{@{}' + 'rrr' + '@{\\hspace{14pt}}rrr' * 2 + '@{}}', '\\toprule',
          '\\multicolumn{3}{c}{$\\gamma_0$ · sin puente} & \\multicolumn{3}{c}{$\\gamma_4$ · puente 4} & '
          '\\multicolumn{3}{c}{$\\gamma_6$ · puente 6} \\\\',
          '\\cmidrule(r){1-3}\\cmidrule(lr){4-6}\\cmidrule(l){7-9}',
          ' & '.join(['$n$', '$t_n$ (\\si{\\second})', '$\\varphi_n$ (\\si{\\degree})'] * 3) + ' \\\\', '\\midrule']
    for i in range(filas):
        c = []
        for g, _ in AMX:
            v = FZ[(p, g)]
            if v['dup']:
                c += ['', '', ''] if i else ['\\multicolumn{3}{c}{\\multirow{3}{*}{\\shortstack{\\textcolor{grispizarra}{idéntico a $\\gamma_4$}\\\\'
                                             '\\textcolor{grispizarra}{(descartado)}}}}']
                if i == 0:
                    continue
                continue
            if i < len(v['t']):
                n = i + 1
                cells = [f'{n}', f'{v["t"][i]:.1f}', f'{v["h"][i]:.1f}']
                if n in v['excl']:
                    cells = [f'\\excl{{{x}}}' for x in cells]
                    cells[2] += '\\rlap{$^{*}$}'
                elif n < v['n0']:
                    cells = [f'\\trans{{{x}}}' for x in cells]
                c += cells
            else:
                c += ['', '', '']
        T_.append(' & '.join(c) + ' \\\\')
    T_ += ['\\bottomrule', '\\end{tabular}', '\\end{table}', '']
    ap.append('\n'.join(T_))
guarda('apendice-forzada.tex', '\n'.join(ap))

# ---- capturas -------------------------------------------------------------------
src = os.path.join(os.path.dirname(TEXJSON), '..', 'pz', 'figuras')
nombres = {('0', 1): 'Primera medida.png', ('0', 2): 'Segunda medida.png', ('0', 3): 'Tercera medida.png',
           ('4', 1): 'P4 medida1.png', ('4', 2): 'P4 medida2.png', ('4', 3): 'P4 medida3.png',
           ('6', 1): 'P6 medida1.png', ('6', 2): 'P6 medida2.png', ('6', 3): 'P6 medida3.png'}
for (g, m), nm in nombres.items():
    im = Image.open(os.path.join(src, nm)).convert('RGB')
    im.save(f'{OUT}/figuras/libre-g{g}-m{m}.png', optimize=True)
for g, data in zip(AMORT, imgs_R):
    im = Image.open(io.BytesIO(data)).convert('RGB')
    im.save(f'{OUT}/figuras/forzada-R-g{g}.png', optimize=True)

# ---- resumen en pantalla ---------------------------------------------------------
print(f'T = {Tm:.5f} ± {uT:.5f} s; ω = {w:.5f} ± {uw:.5f}; ω0 = {w0:.5f} ± {uw0:.5f} (U = {t2 * uw0:.4f})')
for g in AMORT:
    print(f'γ{g} = {gam[g][0]:.5f} ± {gam[g][1]:.5f} (U = {t2 * gam[g][1]:.4f}); Q = {w0 / (2 * gam[g][0]):.1f}; '
          f'ΩR = {WR[g]["WR"]:.4f} ± {WR[g]["uWR"]:.4f} (U {WR[g]["U"]:.4f}); máx en {WR[g]["p"]}: '
          f'Ω = {WR[g]["Om"]:.4f} ± {WR[g]["uOm"]:.4f}, β = {WR[g]["beta"]:.1f}; Δ/U = {WR[g]["d"] / WR[g]["Ud"]:.2f}')
