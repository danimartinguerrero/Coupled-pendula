import re, json
s = open('../pz/main.tex', encoding='utf-8').read()
num = r'-?\d+(?:,\d+)?'
rowre = re.compile(r'^\s*(' + num + r'(?:\s*&\s*' + num + r')+)\s*\\\\\s*$')
def tables(text):
    out = []
    for m in re.finditer(r'\\begin\{tabular\}(.*?)\\end\{tabular\}', text, re.S):
        rows = [[float(x.replace(',', '.')) for x in re.split(r'\s*&\s*', mm.group(1))]
                for line in m.group(1).splitlines() if (mm := rowre.match(line))]
        out.append(rows)
    return out
a = s.index('\\subsubsection{Oscilación libre amortiguada}')
b = s.index('\\subsubsection{Oscilación forzada}')
c = s.index('\\subsection{Datos relevantes')
libre = tables(s[a:b]); forz = tables(s[b:c])
caps = re.findall(r'\\caption\{(Resonancia valor[^}]*)\}', s[b:c])
print('libre', [len(t) for t in libre]); print('forz', [(len(t), len(t[0])) for t in forz])
json.dump({'libre': libre, 'forz': forz, 'caps': caps}, open('tex_data.json', 'w'))
