"""Genera las tablas de datos del informe del giróscopo (tablas/*.tex) a partir
de GIROSCOPO.xlsx, con los mismos cálculos que el libro de Excel.

Uso: python3 scripts/analisis/gen.py <GIROSCOPO.xlsx> <carpeta_informe>
"""
import math, sys, os
from openpyxl import load_workbook

XLSX, OUT = sys.argv[1], sys.argv[2]
os.makedirs(f'{OUT}/tablas', exist_ok=True)
wb = load_workbook(XLSX, data_only=True)
R, P, N = wb['Resumen'], wb['Precesión'], wb['Péndulo']

def cifras(u):
    """1 cifra significativa (2 si la primera es un 1)."""
    e = math.floor(math.log10(abs(u)))
    lead = int(abs(u) / 10 ** e)
    return max(-e + (1 if lead == 1 else 0), 0)

def pm(v, u, signo=False):
    nd = cifras(u)
    s = f'{v:+.{nd}f}' if signo else f'{v:.{nd}f}'
    return f'\\num{{{s} \\pm {u:.{nd}f}}}'

def num(v, nd, signo=False):
    return f'\\num{{{v:+.{nd}f}}}' if signo else f'\\num{{{v:.{nd}f}}}'

# ---------------------------------------------------------------- precesión
def sv(v, u, signo=False, nd=None):
    """Valor ± incertidumbre para una columna S de siunitx (nd: decimales
    comunes a toda la columna, para que valor e incertidumbre queden alineados)."""
    nd = cifras(u) if nd is None else nd
    s = f'{v:+.{nd}f}' if signo else f'{v:.{nd}f}'
    return f'{s} \\pm {u:.{nd}f}'

L = [r'\begin{tabular}{@{}c'
     r' S[table-format=+1.3, retain-explicit-plus]'
     r' @{\hspace{12pt}} c S[table-format=2.2]'
     r' S[table-format=+1.4(2), retain-explicit-plus]'
     r' @{\hspace{12pt}} S[table-format=2.3] S[table-format=2.3] S[table-format=2.1(2)]'
     r' @{\hspace{12pt}} S[table-format=+2.2(2), retain-explicit-plus]@{}}',
     r'\toprule',
     r' & & \multicolumn{3}{c}{Precesión} & \multicolumn{3}{c}{Rotación} & \\',
     r'\cmidrule(lr){3-5}\cmidrule(lr){6-8}',
     r'Medida & {$d$} & $n$ & {$t$} & {$\Omega$} & {$N_i$} & {$N_f$} & {$\omega$} & {$\Omega\omega$} \\',
     r' & {(\si{\centi\meter})} & & {(\si{\second})} & {(\si{\radian\per\second})} & '
     r'{(\si[per-mode=power]{\per\second})} & {(\si[per-mode=power]{\per\second})} & '
     r'{(\si{\radian\per\second})} & {(\si{\radian\squared\per\second\squared})} \\',
     r'\midrule']
for r in range(7, 15):
    v = lambda c: P.cell(r, c).value
    fila = [f'{int(v(2))}', f'{v(5):+.3f}', f'{int(v(7))}', f'{v(8):.2f}', sv(v(9), v(10), True, 4),
            f'{v(11):.3f}', f'{v(12):.3f}', sv(v(14), v(15), nd=1), sv(v(16), v(17), True, 2)]
    L.append(' & '.join(fila) + r' \\')
    if r in (10, 12):
        L.append(r'\addlinespace[4pt]')
L += [r'\bottomrule', r'\end{tabular}']
open(f'{OUT}/tablas/precesion.tex', 'w', encoding='utf-8').write('\n'.join(L) + '\n')

# ---------------------------------------------------------------- péndulo
L = [r'\begin{tabular}{@{}c S[table-format=3.1]'
     r' @{\hspace{12pt}} S[table-format=2.2] S[table-format=2.2]'
     r' @{\hspace{12pt}} S[table-format=1.2(1)] S[table-format=2.2(2)] S[table-format=2.2]@{}}',
     r'\toprule',
     r' & & \multicolumn{2}{c}{Tres oscilaciones} & & & \\',
     r'\cmidrule(lr){3-4}',
     r'$k$ & {$m$} & {$t_1$} & {$t_2$} & {$T$} & {$T^{2}$} & {$1/m$} \\',
     r' & {(\si{\gram})} & {(\si{\second})} & {(\si{\second})} & {(\si{\second})} & '
     r'{(\si{\second\squared})} & {(\si[per-mode=power]{\per\kilogram})} \\',
     r'\midrule']
for r in range(7, 18):
    v = lambda c: N.cell(r, c).value
    fila = [f'{int(v(2))}', f'{v(3) * 1000:.1f}', f'{v(4):.2f}', f'{v(5):.2f}',
            sv(v(7), v(8), nd=2), sv(v(9), v(10), nd=2), f'{v(11):.2f}']
    L.append(' & '.join(fila) + r' \\')
L += [r'\bottomrule', r'\end{tabular}']
open(f'{OUT}/tablas/pendulo.tex', 'w', encoding='utf-8').write('\n'.join(L) + '\n')

# ---------------------------------------------------------------- valores
def mac(n, t):
    return f'\\newcommand{{\\{n}}}{{{t}}}\n'
st, nu_t, ut = N['M7'].value, N['N7'].value, R['D11'].value
ud = P['F7'].value
vals = '% Valores calculados por scripts/analisis/gen.py a partir de GIROSCOPO.xlsx\n'
vals += mac('valst', num(st, 2)) + mac('valnut', f'{int(nu_t)}') + mac('valut', num(ut, 2))
vals += mac('valud', num(ud, 4)) + mac('valuR', num(R['D16'].value * 100, 3))
vals += mac('valR', num(R['D15'].value * 100, 3))
vals += mac('valuT', num(ut / (3 * math.sqrt(2)), 3))
open(f'{OUT}/tablas/valores.tex', 'w', encoding='utf-8').write(vals)
print(vals)
