"""Ajustes, datos de las gráficas y simulación del trompo pesado para el
informe del giróscopo.

Uso: python3 scripts/analisis/graficas.py <GIROSCOPO.xlsx> <carpeta_informe>
Escribe datos/*.dat y tablas/ajustes.tex (macros con los resultados).
"""
import math, sys, os
import numpy as np
from openpyxl import load_workbook
from scipy import stats
from scipy.optimize import curve_fit
from scipy.integrate import solve_ivp

XLSX, OUT = sys.argv[1], sys.argv[2]
os.makedirs(f'{OUT}/datos', exist_ok=True)
wb = load_workbook(XLSX, data_only=True)
R_, P_, N_ = wb['Resumen'], wb['Precesión'], wb['Péndulo']
def resumen(clave):
    """Valor de la hoja Resumen cuya etiqueta (columna B) es «clave»."""
    for fila in R_.iter_rows(min_col=2, max_col=4, values_only=True):
        if fila[0] == clave: return fila[2]
    raise KeyError(clave)
M, g = resumen('M'), resumen('g')
R = resumen('R'); uR = resumen('u(R)')
t95 = lambda nu: stats.t.ppf(0.975, nu)

def ajuste(x, y):
    n = len(x); a, b = np.polyfit(x, y, 1); r = y - (a * x + b)
    se = math.sqrt((r ** 2).sum() / (n - 2)); Sxx = ((x - x.mean()) ** 2).sum()
    ua = se / math.sqrt(Sxx); ub = ua * math.sqrt((x ** 2).mean())
    return dict(a=a, b=b, ua=ua, ub=ub, r=r, se=se, Sxx=Sxx, xm=x.mean(), n=n, nu=n - 2)

def banda(f, x):
    """Banda de confianza al 95 % de la recta ajustada."""
    return t95(f['nu']) * f['se'] * np.sqrt(1 / f['n'] + (x - f['xm']) ** 2 / f['Sxx'])

def escribe(nombre, cab, cols):
    with open(f'{OUT}/datos/{nombre}', 'w') as fh:
        fh.write(' '.join(cab) + '\n')
        for fila in zip(*cols):
            fh.write(' '.join(f'{v:.6g}' for v in fila) + '\n')

mac = {}
def fmt(v, nd): return f'{v:.{nd}f}'

# ------------------------------------------------------------- precesión
rows = range(7, 15)
c = lambda col: np.array([P_.cell(r, col).value for r in rows], float)
d, Om, w, P, uP, ud = c(5) / 100, c(9), c(14), c(16), c(17), c(6)[0] / 100
f1 = ajuste(d, P)
I1 = M * g / f1['a']; uI1 = I1 * f1['ua'] / f1['a']; UI1 = t95(f1['nu']) * uI1
# ajuste ponderado (comprobación)
W = 1 / uP ** 2; S, Sx, Sy = W.sum(), (W * d).sum(), (W * P).sum()
Sxx, Sxy = (W * d * d).sum(), (W * d * P).sum(); D = S * Sxx - Sx ** 2
aw = (S * Sxy - Sx * Sy) / D; uaw = math.sqrt(S / D); bw = (Sxx * Sy - Sx * Sxy) / D
chi2w = (W * (P - aw * d - bw) ** 2).sum()
Iw = M * g / aw; uIw = Iw * uaw / aw; UIw = t95(6) * uIw
# dj: d con un leve desplazamiento horizontal (±0.06 cm) para que no se solapen
# las barras de las dos medidas hechas con el mismo d
dj = d * 100 + np.array([-0.06, 0.06] * 4)
for nombre, sel in (('prec-pos.dat', d > 0), ('prec-neg.dat', d < 0)):
    escribe(nombre, ['d', 'dj', 'P', 'uP', 'res', 'resn'],
            [d[sel] * 100, dj[sel], P[sel], uP[sel], f1['r'][sel], f1['r'][sel] / uP[sel]])
xs = np.linspace(-3.2, 5.6, 89) / 100
yl = f1['a'] * xs + f1['b']; bb = banda(f1, xs)
escribe('prec-recta.dat', ['d', 'y', 'lo', 'hi'], [xs * 100, yl, yl - bb, yl + bb])
mac.update(aUno=fmt(f1['a'], 0), uaUno=fmt(f1['ua'], 0), bUno=fmt(f1['b'], 2), ubUno=fmt(f1['ub'], 2),
           UbUno=fmt(t95(6) * f1['ub'], 2), IUno=fmt(I1, 3), uIUno=fmt(uI1, 3), UIUno=fmt(UI1, 3),
           aPond=fmt(aw, 1), uaPond=fmt(uaw, 1), chiPond=fmt(chi2w, 1), chinuPond=fmt(chi2w / 6, 2),
           IPond=fmt(Iw, 3), UIPond=fmt(UIw, 3), chiUno=fmt(((f1['r'] / uP) ** 2).sum(), 1),
           maxOw=fmt(100 * np.abs(Om / w).max(), 0), tUno=fmt(t95(6), 3))
print('precesión', f1['a'], f1['ua'], f1['b'], f1['ub'], I1, UI1, 'pond', aw, uaw, chi2w, Iw, UIw)

# ------------------------------------------------------------- péndulo
rows = range(7, 18)
c = lambda col: np.array([N_.cell(r, col).value for r in rows], float)
m, T2, uT2 = c(3), c(9), c(10); x = 1 / m
f2 = ajuste(x, T2)
I2 = f2['a'] * g * R / (4 * math.pi ** 2)
uI2 = g / (4 * math.pi ** 2) * math.sqrt((R * f2['ua']) ** 2 + (f2['a'] * uR) ** 2); UI2 = t95(9) * uI2
b_esp = 4 * math.pi ** 2 * R / g
chi2 = ((f2['r'] / uT2) ** 2).sum()
# modelo con desequilibrio propio de la rueda: T^2 = 4 pi^2 (I + m R^2) / (g (m R + eps))
fm = lambda mm, I, eps: 4 * math.pi ** 2 * (I + mm * R ** 2) / (g * (mm * R + eps))
p, cov = curve_fit(fm, m, T2, p0=[0.15, 0.0], sigma=uT2, absolute_sigma=True)
chi2m = (((T2 - fm(m, *p)) / uT2) ** 2).sum(); nu_m = len(m) - 2
esc = math.sqrt(max(chi2m / nu_m, 1))           # se escala la covarianza si chi2/nu > 1
uIm, ueps = np.sqrt(np.diag(cov)) * esc; UIm = t95(nu_m) * uIm
# momento de inercia punto a punto, I_k = m R (g T^2 / 4 pi^2 - R)
Ik = m * R * (g * T2 / (4 * math.pi ** 2) - R); uIk = m * R * g * uT2 / (4 * math.pi ** 2)
resm = T2 - fm(m, *p)
escribe('pend-datos.dat', ['x', 'T2', 'uT2', 'res', 'resn', 'resm', 'resmn', 'm', 'Ik', 'uIk'],
        [x, T2, uT2, f2['r'], f2['r'] / uT2, resm, resm / uT2, m * 1000, Ik, uIk])
xs = np.linspace(0, 21.5, 87)
yl = f2['a'] * xs + f2['b']; bb = banda(f2, xs)
escribe('pend-recta.dat', ['x', 'y', 'lo', 'hi'], [xs, yl, yl - bb, yl + bb])
xs = np.linspace(1.2, 21.5, 120)
escribe('pend-modelo.dat', ['x', 'y'], [xs, fm(1 / xs, *p)])
mm = np.linspace(0.03, 0.58, 120)
escribe('pend-Ik-modelo.dat', ['m', 'Ik'],
        [mm * 1000, mm * R * (g * fm(mm, *p) / (4 * math.pi ** 2) - R)])
mac.update(aDos=fmt(f2['a'], 3), uaDos=fmt(f2['ua'], 3), bDos=fmt(f2['b'], 2), ubDos=fmt(f2['ub'], 2),
           UbDos=fmt(t95(9) * f2['ub'], 2), bEsp=fmt(b_esp, 3), IDos=fmt(I2, 4), uIDos=fmt(uI2, 4),
           UIDos=fmt(UI2, 3), chiDos=fmt(chi2, 1), chinuDos=fmt(chi2 / 9, 1), tDos=fmt(t95(9), 3),
           IMod=fmt(p[0], 3), UIMod=fmt(UIm, 3), epsMod=fmt(p[1] * 1000, 1), uepsMod=fmt(ueps * 1000, 1),
           chiMod=fmt(chi2m, 1), chinuMod=fmt(chi2m / nu_m, 1),
           eMod=fmt(p[1] / M * 1000, 1), IDosR=fmt(I2, 3))
comp = lambda a, Ua, b, Ub: abs(a - b) / math.sqrt(Ua ** 2 + Ub ** 2)
mac.update(compLin=fmt(comp(I1, UI1, I2, UI2), 1), compMod=fmt(comp(I1, UI1, p[0], UIm), 2),
           difRel=fmt(100 * (I1 - I2) / I1, 0))
print('péndulo', f2['a'], f2['ua'], f2['b'], f2['ub'], I2, UI2, 'chi2', chi2, 'modelo', p, uIm, UIm, ueps, chi2m)
escribe('comparacion.dat', ['y', 'I', 'U'],
        [[4, 3, 2, 1], [I1, Iw, I2, p[0]], [UI1, UIw, UI2, UIm]])

# ------------------------------------------------- simulación del trompo pesado
# Lagrangiano de un sólido simétrico con un punto fijo (theta desde la vertical
# ascendente). Se conservan p_psi = I3 w3 y p_phi.  Parámetros ilustrativos
# (rotación lenta para que la nutación se vea a simple vista).
I3, I1s, Mgl, w3 = 0.15, 0.09, 1.0, 7.0
def sim(theta0, phidot0, tmax, nombre):
    pphi = I1s * phidot0 * math.sin(theta0) ** 2 + I3 * w3 * math.cos(theta0)
    def rhs(t, y):
        th, thd, ph = y; s, co = math.sin(th), math.cos(th)
        phd = (pphi - I3 * w3 * co) / (I1s * s * s)
        thdd = (I1s * phd ** 2 * s * co - I3 * w3 * phd * s + Mgl * s) / I1s
        return [thd, thdd, phd]
    vuelta = lambda t, y: y[2] - 2 * math.pi      # se detiene al completar una vuelta de precesión
    vuelta.terminal = True
    sol = solve_ivp(rhs, (0, tmax), [theta0, 0.0, 0.0], max_step=0.003, rtol=1e-9, atol=1e-11,
                    events=vuelta)
    th, ph = sol.y[0], sol.y[2]
    escribe(nombre, ['x', 'y', 't', 'th'], [np.sin(th) * np.cos(ph), np.sin(th) * np.sin(ph),
                                           sol.t, np.degrees(th)])
    return th
th0 = math.radians(50)
Omp = Mgl / (I3 * w3)                                   # precesión «lenta» del trompo rápido
Tp = 2 * math.pi / Omp
sim(th0, 0.0, 3 * Tp, 'nut-reposo.dat')
sim(th0, -1.0 * Omp, 3 * Tp, 'nut-bucles.dat')
sim(th0, 2.2 * Omp, 3 * Tp, 'nut-ondas.dat')
# precesión pura: theta constante con phi' que anula theta'' (raíz lenta)
s, co = math.sin(th0), math.cos(th0)
A, B, C = I1s * co, -I3 * w3, Mgl
lenta = (-B - math.sqrt(B * B - 4 * A * C)) / (2 * A)
sim(th0, lenta, 3 * Tp, 'nut-pura.dat')
mac.update(simW=fmt(w3, 0), simTh=fmt(50, 0))
print('nutación: frecuencia', I3 * w3 / I1s, 'precesión', Omp, 'lenta exacta', lenta)

with open(f'{OUT}/tablas/ajustes.tex', 'w', encoding='utf-8') as fh:
    fh.write('% Resultados de los ajustes (scripts/analisis/graficas.py)\n')
    for k, v in mac.items():
        fh.write(f'\\newcommand{{\\v{k}}}{{{v}}}\n')
print(open(f'{OUT}/tablas/ajustes.tex').read())
