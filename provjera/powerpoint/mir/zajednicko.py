"""Zajednički dijelovi prezentacija MIR: osnova s podnožjem kolegija, naslovni i završni slajd."""

from pptx.util import Pt

from provjera.powerpoint.adapteri import predlozak
from provjera.powerpoint.adapteri.auditorne import (
    T,
    _ph,
    _run,
    _slajd,
    _zavrsni,
    naslovni,
)
from provjera.powerpoint.jezgra import predlozak as p
from provjera.powerpoint.mir import AK_GOD, KOLEGIJ, PODNOZJE

NASTAVNIK = "doc. dr. sc. Saša Vranić"
OMJER = "16:9"


def osnova(naslov: str, vrsta: str):
    """Prezentacija 16:9 na predlošku OG s podnožjem kolegija; vraća (prs, širina u inčima)."""
    prs = predlozak.osnova(OMJER, podnozje=PODNOZJE)
    prs.core_properties.title = naslov
    prs.core_properties.subject = f"{KOLEGIJ} – {vrsta}"
    prs.core_properties.author = NASTAVNIK
    return prs, predlozak.sirina_in(OMJER)


def naslovni_predavanja(prs, broj: int, naslov: str, biljeske: str) -> None:
    naslovni(prs, naslov, biljeske, kolegij=f"{KOLEGIJ} · {broj}. predavanje")


def naslovni_vjezbe(prs, broj: int, naslov: str, biljeske: str) -> None:
    naslovni(prs, naslov, biljeske, kolegij=f"{KOLEGIJ} · Vježba {broj}")


def odjeljak(prs, naslov: str, opis: str) -> None:
    s = _slajd(prs, p.ODJELJAK, naslov)
    _ph(s, 1).text_frame.text = opis


def zavrsni(prs) -> None:
    _zavrsni(prs)


def napomena(okvir, tekst: str, sz: int = 16) -> None:
    """Dodaje sivi odlomak napomene u postojeći tekstni okvir."""
    odlomak = okvir.text_frame.add_paragraph()
    odlomak.space_before = Pt(10)
    _run(odlomak, tekst, sz, T.ACCENT_4)


__all__ = ["AK_GOD", "NASTAVNIK", "naslovni_predavanja", "naslovni_vjezbe", "odjeljak", "osnova",
           "zavrsni"]
