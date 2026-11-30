"""R-PRAZNI: u radu nema praznih odlomaka (redaka napravljenih tipkom Enter).

Provjerava se rad iza naslovnice. Dopušteni su odlomak koji nosi prijelom stranice,
stupca ili sekcije, odlomci Wordova sadržaja, ćelije tablica i zadnji odlomak dokumenta
(Word ga uvijek ima). Odlomak samo s razmacima ili prijelomom retka (Shift+Enter) je prazan.
"""

from typing import TYPE_CHECKING

from provjera.word.jezgra.model import DocModel, Odlomak
from provjera.word.jezgra.model.uloge import UlogaOdlomka
from provjera.word.jezgra.nalaz import Dio, KontekstProvjere, Lokacija, Nalaz, Status
from provjera.word.jezgra.pravila.osnova import PostavkeBaza, registriraj
from provjera.word.jezgra.pravila.r_naslovnica import odlomci_naslovnice

if TYPE_CHECKING:
    from provjera.word.jezgra.profil import Profil

ID = "R-PRAZNI"


class Postavke(PostavkeBaza):
    """``[pravila.R-PRAZNI]`` ima samo ``ukljuceno``; pravilo se uključuje samo u profilu."""

    ukljuceno: bool = False


def _prazan(o: Odlomak) -> bool:
    return o.uloga is UlogaOdlomka.PRAZNO and not o.prijelom and not o.u_sadrzaju


def _nalaz(o: Odlomak) -> Nalaz:
    return Nalaz(ID, Status.NE_PROLAZI, Lokacija(Dio.TIJELO, sekcija=o.sekcija, odlomak=o.indeks),
                 f"{ID}.prazan")


@registriraj(ID, Postavke, poruke=(f"{ID}.prolazi", f"{ID}.prazan"))
def provjeri(model: DocModel, kontekst: KontekstProvjere, postavke: Postavke, profil: "Profil") -> list[Nalaz]:
    naslovnica = {o.indeks for o in odlomci_naslovnice(model)}
    zadnji = model.odlomci[-1].indeks if model.odlomci else None
    nalazi = [
        _nalaz(o) for o in model.odlomci
        if o.indeks not in naslovnica and o.indeks != zadnji and _prazan(o)
    ]
    return nalazi or [Nalaz(ID, Status.PROSLO, Lokacija(Dio.TIJELO), f"{ID}.prolazi")]
