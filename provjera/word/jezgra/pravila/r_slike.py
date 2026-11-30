"""R-SLIKE: umetnute slike tehničkog izvješća (Vježba 4).

Provjerava se broj slika, položaj u retku s tekstom, izobličenje (omjer prikaza prema
omjeru piksela, uz izrez), širina unutar margina, opis „Slika n.“ ispod svake slike
(brojevi redom), tekst predloška „[Ovdje umetni …]“ i, uz Rbr. i odjeljak ``[fotografija]``
profila, nalazi li se u izvješću dodijeljena fotografija (razlikovni otisak).
"""

import re
from typing import TYPE_CHECKING

from pydantic import Field

from provjera.word.jezgra import fotografija
from provjera.word.jezgra.model import DocModel, Odlomak, Poravnanje, Slika
from provjera.word.jezgra.model.uloge import Uloga, UlogaOdlomka
from provjera.word.jezgra.nalaz import Dio, KontekstProvjere, Lokacija, Nalaz, Status
from provjera.word.jezgra.pravila.osnova import PostavkeBaza, registriraj

if TYPE_CHECKING:
    from provjera.word.jezgra.profil import Profil

ID = "R-SLIKE"
_EMU_PO_TWIPU = 635
OPIS_SLIKE = re.compile(r"^\s*slika\s*(\d+)", re.IGNORECASE)
# Najveća razlika otisaka (od 256 bitova) za istu fotografiju; različite se razlikuju u > 60.
NAJVECA_RAZLIKA_OTISKA = 30


class Postavke(PostavkeBaza):
    """Pravilo se uključuje samo u profilu (Vježba 4)."""

    ukljuceno: bool = False
    najmanje: int = Field(default=5, ge=0)
    u_retku: bool = True
    opis: bool = True
    # Opis umetnut naredbom Umetni opis (polje SEQ), a ne upisan kao običan tekst.
    opis_polje: bool = True
    # Slika i njezin opis centrirani (slike u tablicama se ne provjeravaju).
    centrirano: bool = True
    # Dopušteno relativno odstupanje omjera prikaza od omjera slike.
    tolerancija_omjera: float = Field(default=0.02, gt=0, lt=0.5)
    dodijeljena: bool = True
    predlozak: tuple[str, ...] = Field(default=("Ovdje umetni", "[Upiši"))


PORUKE = tuple(f"{ID}.{k}" for k in (
    "prolazi", "premalo", "plutajuca", "izoblicena", "presiroka", "bez_opisa", "redoslijed",
    "predlozak", "nije_dodijeljena", "bez_rbr", "necentrirana", "opis_necentriran", "opis_tekst",
))


def _lokacija(model: DocModel, slika: Slika) -> Lokacija:
    o = model.odlomci[slika.odlomak - 1]
    sljedeci = model.odlomci[slika.odlomak] if slika.odlomak < len(model.odlomci) else None
    isjecak = sljedeci.isjecak if sljedeci is not None and OPIS_SLIKE.match(sljedeci.tekst) else None
    return Lokacija(Dio.TIJELO, sekcija=o.sekcija, odlomak=o.indeks, isjecak=isjecak or o.isjecak)


def _u_tijelu(model: DocModel, sekcija: int) -> bool:
    """Slike na naslovnici (npr. logotip) ne broje se."""
    if not 1 <= sekcija <= len(model.sekcije):
        return True
    return model.sekcije[sekcija - 1].uloga is Uloga.TIJELO


def _izoblicena(slika: Slika, tolerancija: float) -> bool:
    velicina = fotografija.velicina_slike(slika.podaci) if slika.podaci else None
    if velicina is None or not slika.sirina or not slika.visina:
        return False
    l, t, r, b = slika.izrez
    w = velicina[0] * (1 - (l + r) / 100000)
    h = velicina[1] * (1 - (t + b) / 100000)
    if w <= 0 or h <= 0:
        return False
    return abs((slika.sirina / slika.visina) / (w / h) - 1) > tolerancija


def _sirina_teksta(model: DocModel, sekcija: int) -> int | None:
    if not 1 <= sekcija <= len(model.sekcije):
        return None
    s = model.sekcije[sekcija - 1]
    if None in (s.sirina, s.lijevo, s.desno):
        return None
    return (s.sirina - s.lijevo - s.desno - (s.gutter or 0)) * _EMU_PO_TWIPU


def _opis(model: DocModel, slika: Slika) -> tuple[int, Odlomak] | None:
    """Broj i odlomak opisa „Slika n.“ ispod slike (ili u istom odlomku), inače ``None``."""
    for indeks in (slika.odlomak, slika.odlomak + 1):
        if indeks <= len(model.odlomci):
            o = model.odlomci[indeks - 1]
            pogodak = OPIS_SLIKE.match(o.tekst)
            if pogodak:
                return int(pogodak[1]), o
    return None


def je_polje_opisa(o: Odlomak) -> bool:
    """Opis iz Umetni opis (Insert Caption) ima polje SEQ, koje Word numerira i na koje se
    upućuje unakrsnom referencom."""
    return any(polje.upper().startswith("SEQ") for polje in o.polja)


def je_centriran(o: Odlomak) -> bool:
    return o.poravnanje.vrijednost is Poravnanje.SREDINA


@registriraj(ID, Postavke, poruke=PORUKE)
def provjeri(model: DocModel, kontekst: KontekstProvjere, postavke: Postavke, profil: "Profil") -> list[Nalaz]:
    nalazi: list[Nalaz] = []
    slike = [s for s in model.slike if _u_tijelu(model, s.sekcija)]
    if len(slike) < postavke.najmanje:
        nalazi.append(Nalaz(ID, Status.NE_PROLAZI, Lokacija(Dio.DOKUMENT), f"{ID}.premalo",
                            parametri={"najmanje": postavke.najmanje, "pronadeno": len(slike)}))
    brojevi = []
    for slika in slike:
        lokacija = _lokacija(model, slika)
        if postavke.u_retku and not slika.u_retku:
            nalazi.append(Nalaz(ID, Status.NE_PROLAZI, lokacija, f"{ID}.plutajuca"))
        if _izoblicena(slika, postavke.tolerancija_omjera):
            nalazi.append(Nalaz(ID, Status.NE_PROLAZI, lokacija, f"{ID}.izoblicena"))
        sirina = _sirina_teksta(model, slika.sekcija)
        if not slika.u_tablici and sirina and slika.sirina > sirina * 1.01:
            nalazi.append(Nalaz(ID, Status.NE_PROLAZI, lokacija, f"{ID}.presiroka"))
        if postavke.centrirano and not slika.u_tablici and not je_centriran(model.odlomci[slika.odlomak - 1]):
            nalazi.append(Nalaz(ID, Status.NE_PROLAZI, lokacija, f"{ID}.necentrirana"))
        if postavke.opis:
            opis = _opis(model, slika)
            if opis is None:
                nalazi.append(Nalaz(ID, Status.NE_PROLAZI, lokacija, f"{ID}.bez_opisa"))
                continue
            broj, o = opis
            brojevi.append((broj, lokacija))
            if postavke.opis_polje and not je_polje_opisa(o):
                nalazi.append(Nalaz(ID, Status.NE_PROLAZI, lokacija, f"{ID}.opis_tekst"))
            if (postavke.centrirano and not slika.u_tablici and o.indeks != slika.odlomak
                    and not je_centriran(o)):
                nalazi.append(Nalaz(ID, Status.NE_PROLAZI, lokacija, f"{ID}.opis_necentriran"))
    for i, (broj, lokacija) in enumerate(brojevi, start=1):
        if broj != i:
            nalazi.append(Nalaz(ID, Status.NE_PROLAZI, lokacija, f"{ID}.redoslijed",
                                parametri={"ocekivani": i, "broj": broj}))
            break
    for tekst in postavke.predlozak:
        trazeno = tekst.casefold()
        pogodak = next((o for o in model.odlomci if o.uloga is not UlogaOdlomka.NASLOVNICA
                        and trazeno in o.tekst.casefold()), None)
        if pogodak is not None:
            nalazi.append(Nalaz(ID, Status.NE_PROLAZI, Lokacija(
                Dio.TIJELO, sekcija=pogodak.sekcija, odlomak=pogodak.indeks, isjecak=pogodak.isjecak),
                f"{ID}.predlozak", parametri={"tekst": tekst}))
    if postavke.dodijeljena and profil.fotografija is not None:
        nalazi += _dodijeljena(slike, kontekst, profil)
    return nalazi or [Nalaz(ID, Status.PROSLO, Lokacija(Dio.DOKUMENT), f"{ID}.prolazi",
                            parametri={"broj": len(slike)})]


def _dodijeljena(slike: list[Slika], kontekst: KontekstProvjere, profil: "Profil") -> list[Nalaz]:
    if kontekst.rbr is None:
        return [Nalaz(ID, Status.NEPROVJERLJIVO, Lokacija(Dio.DOKUMENT), f"{ID}.bez_rbr")]
    try:
        izvorna = fotografija.izradi(kontekst.rbr, profil.fotografija.sjeme)
    except fotografija.NeispravanRbr:
        return [Nalaz(ID, Status.NEPROVJERLJIVO, Lokacija(Dio.DOKUMENT), f"{ID}.bez_rbr")]
    cilj = fotografija.otisak(izvorna.podaci)
    for slika in slike:
        otisak = fotografija.otisak(slika.podaci) if slika.podaci else None
        if otisak is not None and fotografija.razlika(otisak, cilj) <= NAJVECA_RAZLIKA_OTISKA:
            return []
    return [Nalaz(ID, Status.NE_PROLAZI, Lokacija(Dio.DOKUMENT), f"{ID}.nije_dodijeljena",
                  parametri={"rbr": kontekst.rbr, "naziv": izvorna.parametri.naziv})]
