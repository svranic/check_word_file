"""Zajednički brojčani primjeri za predavanja i vježbe (isti račun kao Excel provjera)."""

from functools import cache

from provjera.excel.jezgra.zadaci import ZADACI, osobni_podaci
from provjera.zajednicko import geodezija as g

# Primjer poligonskog vlaka (P09 i V4): generiran istim generatorom kao osobni zadaci.
_SJEME_VLAKA = 2


@cache
def vlak() -> tuple[dict[str, float], dict[str, float]]:
    """(ulazi, rezultati) primjera obostrano priključenog i orijentiranog vlaka."""
    u = osobni_podaci(ZADACI["poligon"], _SJEME_VLAKA, "primjer", 1)
    return u, ZADACI["poligon"].izracun(u)


def kut_ulaza(u: dict[str, float], kljuc: str) -> float:
    return g.iz_dms(int(u[f"{kljuc}_st"]), int(u[f"{kljuc}_min"]), u[f"{kljuc}_sek"])


@cache
def nivelman() -> tuple[dict[str, float], dict[str, float]]:
    """(ulazi, rezultati) primjera obostrano priključenog nivelmanskog vlaka (P10 i V5)."""
    u = osobni_podaci(ZADACI["nivelman"], 1, "primjer", 1)
    return u, ZADACI["nivelman"].izracun(u)


@cache
def tahimetrija() -> tuple[dict[str, float], dict[str, float]]:
    """(ulazi, rezultati) primjera tahimetrije s popisom koordinata (P12 i V6)."""
    u = osobni_podaci(ZADACI["tahimetrija"], 1, "primjer", 1)
    return u, ZADACI["tahimetrija"].izracun(u)
