#!/bin/sh
# Compila el material complementario y el volumen de la asignatura.
# Uso: sh compilar.sh   (desde la carpeta compendio-lmo)
set -e
cd "$(dirname "$0")"
for d in redondeo incertidumbres; do
  (cd $d && pdflatex -interaction=nonstopmode main.tex >/dev/null && pdflatex -interaction=nonstopmode main.tex >/dev/null)
done
cd volumen
pags() { pdfinfo "$1" | awk '/^Pages:/{print $2}'; }
{
  printf '\\newcommand{\\PagUno}{%s}\n' "$(pags ../informes/p1-steiner.pdf)"
  printf '\\newcommand{\\PagDos}{%s}\n' "$(pags ../informes/p2-ondas.pdf)"
  printf '\\newcommand{\\PagTres}{%s}\n' "$(pags ../informes/p3-acoplados.pdf)"
  printf '\\newcommand{\\PagCuatro}{%s}\n' "$(pags ../informes/p4-pohl.pdf)"
  printf '\\newcommand{\\PagCinco}{%s}\n' "$(pags ../informes/p5-giroscopo.pdf)"
  printf '\\newcommand{\\PagSiete}{%s}\n' "$(pags ../informes/p7-quincke.pdf)"
  printf '\\newcommand{\\PagOcho}{%s}\n' "$(pags ../informes/p8-doppler.pdf)"
  printf '\\newcommand{\\PagRed}{%s}\n' "$(pags ../redondeo/main.pdf)"
  printf '\\newcommand{\\PagInc}{%s}\n' "$(pags ../incertidumbres/main.pdf)"
} > paginas.tex
for i in 1 2; do
  pdflatex -interaction=nonstopmode main.tex >/dev/null
  pdflatex -interaction=nonstopmode -jobname=main-doble "\def\DOBLECARA{}\input{main}" >/dev/null
done
echo "Una cara:   $(pags main.pdf) páginas"
echo "Doble cara: $(pags main-doble.pdf) páginas"
