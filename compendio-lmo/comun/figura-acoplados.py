# Genera figura-acoplados.tex (portada del volumen):  python3 figura-acoplados.py figura-acoplados.tex
import math, sys
out=[]
W=out.append
def mix(c1,c2,t): return f"{c2}!{round(100*t)}!{c1}"
def grad(t):
    # azulacero -> turquesa -> ambar
    return mix('azulacero','turquesa',t/0.45) if t<0.45 else mix('turquesa','ambar',(t-0.45)/0.55)
W(r"% Generado por acoplados.py: dos péndulos acoplados, su trayectoria en el")
W(r"% plano (phi1, phi2) y las pulsaciones. Coordenadas en cm, centrado en (0,0).")
W(r"\newcommand{\figuraacoplados}{%")
W(r"\begin{scope}[x=1cm,y=1cm, shift={(-0.15,-0.4)}, line cap=round, line join=round]")
# ---------- Panel 1: los péndulos ----------
px1,px2,top,L=-7.0,-5.2,2.35,3.55
p1,p2=math.radians(13),math.radians(4)
W(r"% soporte")
W(rf"\draw[grispizarra, line width=0.6pt] ({px1-0.7},{top}) -- ({px2+0.7},{top});")
for i in range(15):
    x=px1-0.6+i*(px2-px1+1.2)/14
    W(rf"\draw[grispizarra!55, line width=0.35pt] ({x:.3f},{top}) -- ++(0.16,0.16);")
b1=(px1+L*math.sin(p1), top-L*math.cos(p1)); b2=(px2+L*math.sin(p2), top-L*math.cos(p2))
# verticales de referencia y arcos
for px in (px1,px2):
    W(rf"\draw[grispizarra!45, line width=0.3pt, dash pattern=on 1.5pt off 1.5pt] ({px},{top}) -- ({px},{top-L-0.25});")
for px,p,lab in ((px1,p1,r'\varphi_1'),(px2,p2,r'\varphi_2')):
    r=2.55
    W(rf"\draw[ambar, line width=0.55pt] ({px},{top-r}) arc[start angle=-90, end angle={-90+math.degrees(p):.2f}, radius={r}];")
    W(rf"\node[text=ambar, font=\scriptsize, anchor=north east, inner sep=1pt] at ({px-0.04:.3f},{top-r-0.04:.3f}) {{${lab}$}};")
# muelle a 0.42 L
h=0.36*L
s1=(px1+h*math.sin(p1), top-h*math.cos(p1)); s2=(px2+h*math.sin(p2), top-h*math.cos(p2))
W(rf"\draw[azulpetroleo, line width=0.45pt, decorate, decoration={{coil, aspect=0.45, segment length=3.1pt, amplitude=2.6pt, pre length=3pt, post length=3pt}}] ({s1[0]:.3f},{s1[1]:.3f}) -- ({s2[0]:.3f},{s2[1]:.3f});")
W(rf"\node[text=azulpetroleo, font=\scriptsize\itshape, anchor=south] at ({(s1[0]+s2[0])/2:.3f},{(s1[1]+s2[1])/2+0.12:.3f}) {{$k$}};")
# varillas y lentejas (pequeñas, planas)
for (px,b) in ((px1,b1),(px2,b2)):
    W(rf"\draw[azulprof, line width=0.8pt] ({px},{top}) -- ({b[0]:.3f},{b[1]:.3f});")
    W(rf"\fill[white] ({px},{top}) circle (1.3pt); \draw[azulprof, line width=0.5pt] ({px},{top}) circle (1.3pt);")
for b in (b1,b2):
    W(rf"\fill[white] ({b[0]:.3f},{b[1]:.3f}) circle (0.15); \draw[azulprof, line width=0.8pt] ({b[0]:.3f},{b[1]:.3f}) circle (0.15); \fill[azulprof] ({b[0]:.3f},{b[1]:.3f}) circle (0.06);")
W(rf"\node[text=grispizarra, font=\scriptsize\itshape, anchor=east] at ({px1-0.08},{top-L/2}) {{$\ell$}};")
# ---------- Panel 2: trayectoria en (phi1, phi2) ----------
cx,R=-1.55,2.25
W(r"% plano de configuración")
W(rf"\fill[azulfondo] ({cx+R},0) -- ({cx},{R}) -- ({cx-R},0) -- ({cx},{-R}) -- cycle;")
W(rf"\draw[azulclaro, line width=0.4pt] ({cx+R},0) -- ({cx},{R}) -- ({cx-R},0) -- ({cx},{-R}) -- cycle;")
W(rf"\draw[grispizarra!60, line width=0.35pt, -{{Stealth[length=3pt]}}] ({cx-R-0.25},0) -- ({cx+R+0.35},0) node[anchor=west, font=\scriptsize, text=grispizarra] {{$\varphi_1$}};")
W(rf"\draw[grispizarra!60, line width=0.35pt, -{{Stealth[length=3pt]}}] ({cx},{-R-0.25}) -- ({cx},{R+0.35}) node[anchor=south, font=\scriptsize, text=grispizarra] {{$\varphi_2$}};")
d=R*0.5+0.35
W(rf"\draw[azulprof!70, line width=0.4pt, dash pattern=on 2pt off 1.6pt] ({cx-d},{-d}) -- ({cx+d},{d}) node[anchor=south west, inner sep=1pt, font=\tiny\itshape, text=azulprof] {{en fase}};")
W(rf"\draw[azulprof!70, line width=0.4pt, dash pattern=on 2pt off 1.6pt] ({cx-d},{d}) -- ({cx+d},{-d}) node[anchor=north west, inner sep=1pt, font=\tiny\itshape, text=azulprof] {{contrafase}};")
# Lissajous: phi1+phi2 = cos(w0 t), phi1-phi2 = cos(w1 t), w1/w0 = 11/10 (curva cerrada)
w0,w1=1.0,1.075
N=7000; T=2*math.pi/0.075
pts=[]
for i in range(N+1):
    t=T*i/N
    a=math.cos(w0*t); b=math.cos(w1*t)
    f1=(a+b)/2; f2=(a-b)/2
    pts.append((cx+R*f1, R*f2))
C=90
for c in range(C):
    seg=pts[c*N//C:(c+1)*N//C+1]
    col=grad(c/(C-1))
    W(rf"\draw[{col}, line width=0.36pt] "+" -- ".join(f"({x:.3f},{y:.3f})" for x,y in seg)+";")
W(rf"\fill[ambar] ({pts[0][0]:.3f},{pts[0][1]:.3f}) circle (1.5pt);")
# ---------- Panel 3: pulsaciones ----------
x0,x1=1.45,7.6
wm,wp=0.5,10.5; Tt=4*math.pi
W(r"% pulsaciones")
for (yc,fn,col,lab) in ((1.15,lambda t: math.cos(wm*t)*math.cos(wp*t),'azulpetroleo',r'\varphi_1'),
                        (-1.15,lambda t: math.sin(wm*t)*math.sin(wp*t),'ambar',r'\varphi_2')):
    A=0.92
    W(rf"\draw[grispizarra!35, line width=0.3pt] ({x0},{yc}) -- ({x1},{yc});")
    env=lambda t,yc=yc,fn=fn: abs(math.cos(wm*t)) if fn(0.0)!=0 else abs(math.sin(wm*t))
    for sgn in (1,-1):
        e=[(x0+(x1-x0)*i/300, yc+sgn*A*env(Tt*i/300)) for i in range(301)]
        W(rf"\draw[{col}!45, line width=0.35pt, dash pattern=on 1.6pt off 1.4pt] "+" -- ".join(f"({x:.3f},{y:.3f})" for x,y in e)+";")
    s=[(x0+(x1-x0)*i/1400, yc+A*fn(Tt*i/1400)) for i in range(1401)]
    W(rf"\draw[{col}, line width=0.55pt] "+" -- ".join(f"({x:.3f},{y:.3f})" for x,y in s)+";")
    W(rf"\node[text={col}, font=\scriptsize, anchor=east] at ({x0-0.05},{yc}) {{${lab}$}};")
W(rf"\draw[grispizarra!60, line width=0.35pt, -{{Stealth[length=3pt]}}] ({x0},{-2.35}) -- ({x1+0.2},{-2.35}) node[anchor=west, font=\scriptsize, text=grispizarra] {{$t$}};")
# T_b
xb=x0+(x1-x0)*0.5
W(rf"\draw[grispizarra!70, line width=0.35pt, {{Stealth[length=2.6pt]}}-{{Stealth[length=2.6pt]}}] ({x0},{2.35}) -- ({xb:.3f},{2.35}) node[midway, anchor=south, inner sep=1.5pt, font=\tiny, text=grispizarra] {{$T_b=\pi/\omega_-$}};")
W(r"\end{scope}}")
open(sys.argv[1],'w',encoding='utf-8').write("\n".join(out)+"\n")
