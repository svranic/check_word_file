"""R-NASLOVNICA: naslovnica ima upisan naslov rada, a tekst iz predloška je zamijenjen.

Naslov se traži u cijelom tekstu naslovnice (i u tablici, i preko više odlomaka), uz
usporedbu bez velikih slova, dijakritika i završne interpunkcije. Bez zasebne sekcije
naslovnica su odlomci ispred prvog naslova (sažetka, poglavlja ili literature).
"""

from typing import TYPE_CHECKING

from pydantic import Field, model_validator

from provjera.word.jezgra.model import DocModel, Odlomak
from provjera.word.jezgra.model.uloge import UlogaOdlomka, normaliziraj_naziv
from provjera.word.jezgra.nalaz import Dio, KontekstProvjere, Lokacija, Nalaz, Status
from provjera.word.jezgra.pravila.osnova import PostavkeBaza, registriraj

if TYPE_CHECKING:
    from provjera.word.jezgra.profil import Profil

ID = "R-NASLOVNICA"

_NASLOVI = (UlogaOdlomka.NASLOV_SAZETKA, UlogaOdlomka.NASLOV_POGLAVLJA, UlogaOdlomka.NASLOV_LITERATURE)


class Postavke(PostavkeBaza):
    """``naslov``: prihvaćeni oblici naslova rada (dovoljan je jedan); ``predlozak``: tekst
    predloška koji ne smije ostati na naslovnici. Pravilo se uključuje samo u profilu."""

    ukljuceno: bool = False
    naslov: tuple[str, ...] = Field(default=())
    predlozak: tuple[str, ...] = Field(default=())

    @model_validator(mode="after")
    def _naslov_kad_je_ukljuceno(self) -> "Postavke":
        if self.ukljuceno and not any(n.strip() for n in self.naslov):
            raise ValueError("nedostaje naslov rada (naslov = [\"…\"])")
        if any(not t.strip() for t in self.predlozak):
            raise ValueError("predlozak ne smije sadržavati prazan tekst")
        return self


def odlomci_naslovnice(model: DocModel) -> tuple[Odlomak, ...]:
    """Odlomci naslovnice; bez zasebne sekcije odlomci ispred prvog naslova (ako ga ima)."""
    naslovnica = tuple(o for o in model.odlomci if o.uloga is UlogaOdlomka.NASLOVNICA)
    if naslovnica:
        return naslovnica
    prvi = next((i for i, o in enumerate(model.odlomci) if o.uloga in _NASLOVI), 0)
    return model.odlomci[:prvi]


def _lokacija(o: Odlomak) -> Lokacija:
    return Lokacija(Dio.TIJELO, sekcija=o.sekcija, odlomak=o.indeks, isjecak=o.isjecak)


@registriraj(ID, Postavke, poruke=(f"{ID}.prolazi", f"{ID}.naslov", f"{ID}.predlozak"))
def provjeri(model: DocModel, kontekst: KontekstProvjere, postavke: Postavke, profil: "Profil") -> list[Nalaz]:
    odlomci = odlomci_naslovnice(model)
    normalizirani = [(o, normaliziraj_naziv(o.tekst)) for o in odlomci]
    cijela = " ".join(tekst for _, tekst in normalizirani if tekst)
    nalazi = []
    if not any(normaliziraj_naziv(n) in cijela for n in postavke.naslov if n.strip()):
        nalazi.append(Nalaz(ID, Status.NE_PROLAZI, Lokacija(Dio.DOKUMENT), f"{ID}.naslov",
                            parametri={"naslov": postavke.naslov[0]}))
    for predlozak in postavke.predlozak:
        trazeno = normaliziraj_naziv(predlozak)
        pogodak = next((o for o, tekst in normalizirani if trazeno in tekst), None)
        if pogodak is not None:
            nalazi.append(Nalaz(ID, Status.NE_PROLAZI, _lokacija(pogodak), f"{ID}.predlozak",
                                parametri={"tekst": predlozak}))
    return nalazi or [Nalaz(ID, Status.PROSLO, Lokacija(Dio.DOKUMENT), f"{ID}.prolazi")]
