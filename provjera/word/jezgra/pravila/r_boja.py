"""R-BOJA: sav vidljivi tekst sekcija tijela (i u tablicama) je crn.

Naslovnica i poveznice se ne provjeravaju: predložak naslovnice je u boji, a Word
poveznice sam boja plavo. Poveznica je run unutar Wordove poveznice ili run kojem boja
dolazi iz stila „Hyperlink“ / „FollowedHyperlink“. Wordova automatska boja na bijeloj
podlozi je crna i prolazi. Boja dolazi iz stila (npr. plavi „Heading 1“) ili je zadana
ručno; izvor razlikuje uputu.
Nalazi su nesažeti po odlomku (najviše jedan po boji i izvoru); pokretač ih sažima.
"""

from typing import TYPE_CHECKING

from pydantic import model_validator

from provjera.word.jezgra.jedinice import Jedinica, ista_boja
from provjera.word.jezgra.model import DocModel, Odlomak, Run
from provjera.word.jezgra.model.uloge import Uloga
from provjera.word.jezgra.nalaz import Dio, KontekstProvjere, Lokacija, Nalaz, Status, Vrijednost, VrstaIzvora
from provjera.word.jezgra.pravila.osnova import PostavkeBaza, registriraj
from provjera.word.jezgra.pravila.runovi import nalaz_odlomka
from provjera.word.jezgra.tipovi import Boja

if TYPE_CHECKING:
    from provjera.word.jezgra.profil import Profil

ID = "R-BOJA"


class Postavke(PostavkeBaza):
    """``boja`` je RGB („000000“) ili „auto“ iz ``[pravila.R-BOJA]``."""

    boja: Boja | None = None
    # Dodatne boje dopuštene samo u tablicama (npr. bijeli tekst u obojenom zaglavlju).
    boje_tablica: tuple[Boja, ...] = ()

    @model_validator(mode="after")
    def _boja_kad_je_ukljuceno(self) -> "Postavke":
        if self.ukljuceno and self.boja is None:
            raise ValueError("nedostaje ciljna vrijednost: boja")
        return self


_STILOVI_POVEZNICA = {"hyperlink", "followedhyperlink"}


def _poveznica(run: Run) -> bool:
    stil = (run.boja.izvor.stil or "").replace(" ", "").casefold()
    return run.poveznica or (run.boja.izvor.vrsta is VrstaIzvora.STIL and stil in _STILOVI_POVEZNICA)


def _odlomak(o: Odlomak, boja: str, boje_tablica: tuple[str, ...] = ()) -> list[Nalaz]:
    nalazi: dict[tuple, Nalaz] = {}
    dopustene = (boja, *boje_tablica) if o.u_tablici else (boja,)
    for run in o.runovi:
        if (not run.tekst.strip() or any(ista_boja(run.boja.vrijednost, b) for b in dopustene)
                or _poveznica(run)):
            continue
        kljuc = "izravno" if run.boja.izvor.vrsta is VrstaIzvora.IZRAVNO else "stil"
        stil = run.boja.izvor.stil or o.stil.ime
        # Ugrađeni stilovi u XML-u imaju mala slova („heading 1“), a Word ih prikazuje kao „Heading 1“.
        stil = stil[:1].upper() + stil[1:]
        nalazi.setdefault(
            (kljuc, run.boja.vrijednost, run.boja.izvor),
            nalaz_odlomka(o, ID, kljuc, {"stil": stil}, Vrijednost(boja, Jedinica.BOJA),
                          Vrijednost(run.boja.vrijednost, Jedinica.BOJA), run.boja),
        )
    return list(nalazi.values())


@registriraj(ID, Postavke, poruke=(f"{ID}.prolazi", f"{ID}.stil", f"{ID}.izravno"))
def provjeri(model: DocModel, kontekst: KontekstProvjere, postavke: Postavke, profil: "Profil") -> list[Nalaz]:
    naslovnica = {s.indeks for s in model.sekcije if s.uloga is Uloga.NASLOVNICA}
    nalazi = [n for o in model.odlomci if o.sekcija not in naslovnica for n in _odlomak(o, postavke.boja, postavke.boje_tablica)]
    return nalazi or [Nalaz(ID, Status.PROSLO, Lokacija(Dio.DOKUMENT), f"{ID}.prolazi")]
