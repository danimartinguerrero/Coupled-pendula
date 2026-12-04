"""Recorta y mejora las fotos del giróscopo para el informe.

Uso: python3 scripts/procesar_fotos.py <carpeta_con_las_fotos_originales>
Las fotos originales se llaman f8.png (barrera de luz), f9.png (medida con la
barrera), f10.png (giróscopo en reposo) y f11.png (rueda girando).
"""
import sys, pathlib
from PIL import Image, ImageOps, ImageEnhance, ImageFilter

SRC = pathlib.Path(sys.argv[1])
OUT = pathlib.Path(__file__).resolve().parents[1] / 'figuras'

def mejora(im, contraste=1.05, nitidez=1.3, corte=0.4):
    im = Image.merge('RGB', [ImageOps.autocontrast(c, cutoff=corte) for c in im.split()])
    im = ImageEnhance.Contrast(im).enhance(contraste)
    im = im.filter(ImageFilter.UnsharpMask(radius=2, percent=70, threshold=2))
    return ImageEnhance.Sharpness(im).enhance(nitidez)

def guarda(im, nombre, ancho=None):
    if ancho and im.width < ancho:
        im = im.resize((ancho, round(im.height * ancho / im.width)), Image.LANCZOS)
    im.save(OUT / nombre, quality=92, optimize=True, subsampling=0)
    print(nombre, im.size)

foto = lambda n: Image.open(SRC / f'f{n}.png').convert('RGB')
guarda(mejora(foto(10)), 'montaje-giroscopo.jpg', ancho=1800)
guarda(mejora(foto(8).crop((0, 560, 1500, 1910))), 'barrera-luz.jpg', ancho=1500)
guarda(mejora(foto(9).crop((180, 0, 1680, 1500))), 'medida-barrera.jpg', ancho=1500)
guarda(mejora(foto(11).crop((0, 280, 1500, 1780))), 'rueda-girando.jpg', ancho=1500)
