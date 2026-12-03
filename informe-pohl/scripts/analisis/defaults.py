"""Propuestas por defecto: primer máximo estacionario (n0) y picos anómalos.

n0: la cola más larga (≥ kmin máximos) cuya deriva relativa
    δ = (dφ/dt)·(N−1)·T/β cumple |δ| ≤ tol, igual que el criterio del libro.
Anómalo: pico aislado que se aparta más de un 25 % de la mediana de la cola
         y de sus vecinos.
"""
import numpy as np

def deriva(t, h):
    n = np.arange(len(t), dtype=float)
    T = np.polyfit(n, t, 1)[0]
    b = np.polyfit(t, h, 1)[0]
    return b * (len(t) - 1) * T / h.mean()

def anomalos(h, n0, rel=0.25):
    """Picos aislados: lejos de la mediana de la cola y de sus vecinos."""
    tail = h[n0 - 1:]
    med = np.median(tail)
    out = set()
    for i, v in enumerate(tail):
        vec = [tail[j] for j in (i - 1, i + 1) if 0 <= j < len(tail)]
        if abs(v - med) > rel * med and all(abs(v - u) > rel * med for u in vec):
            out.add(n0 + i)
    return out

def propone(t, h, tol=0.10, kmin=5):
    """Devuelve (n0, excluidos, ok)."""
    N = len(h)
    for k in range(N, kmin - 1, -1):
        n0 = N - k + 1
        an = anomalos(h, n0)
        idx = [i for i in range(n0 - 1, N) if (i + 1) not in an]
        if len(idx) >= kmin and abs(deriva(t[idx], h[idx])) <= tol:
            return n0, an, True
    n0 = N - kmin + 1
    return n0, anomalos(h, n0), False
