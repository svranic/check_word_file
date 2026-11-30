"""R-TABLICE: tablice parametara slike u tehničkom izvješću (Vježba 4).

Svaka tablica tijela ima opis „Tablica n.“ iznad sebe (brojevi redom). Tablice
parametara prepoznaju se po zaglavlju: tablica obrade ima stupce rezolucije (DPI),
širine i visine (px), veličine ispisa (cm), dubine boje (BPP) i veličine datoteke (MB),
a tablica formata stupac „Format“. Retci se prepoznaju po prvoj ćeliji („Izvorna
fotografija“, „300 DPI“ … „JPG“, „GIF“ …). Uz Rbr. i odjeljak ``[fotografija]`` profila
upisane vrijednosti uspoređuju se s parametrima dodijeljene fotografije; poruke ne
otkrivaju točnu vrijednost, nego upućuju na IrfanView (Image → Information).
"""

import re
from dataclasses import dataclass
from typing import TYPE_CHECKING

from pydantic import Field

from provjera.word.jezgra import fotografija
from provjera.word.jezgra.model import DocModel, Tablica
from provjera.word.jezgra.model.uloge import UlogaOdlomka
from provjera.word.jezgra.pravila.r_slike import je_centriran, je_polje_opisa
from provjera.word.jezgra.nalaz import Dio, KontekstProvjere, Lokacija, Nalaz, Status
from provjera.word.jezgra.pravila.osnova import PostavkeBaza, registriraj

if TYPE_CHECKING:
    from provjera.word.jezgra.profil import Profil

ID = "R-TABLICE"
OPIS_TABLICE = re.compile(r"^\s*tablica\s*(\d+)", re.IGNORECASE)


class Postavke(PostavkeBaza):
    """Pravilo se uključuje samo u profilu (Vježba 4)."""

    ukljuceno: bool = False
    opis: bool = True
    # Opis umetnut naredbom Umetni opis (polje SEQ), a ne upisan kao običan tekst.
    opis_polje: bool = True
    # Tablica centrirana na stranici (ili preko cijele širine) i centriran opis.
    centrirano: bool = True
    parametri: bool = True
    # Dopušteno odstupanje veličine ispisa (IrfanView je zaokružuje na 0,1 cm).
    tolerancija_ispisa_cm: float = Field(default=0.15, gt=0)
    # Dopušteno relativno odstupanje veličine datoteke (izvorna i RAW).
    tolerancija_mb: float = Field(default=0.02, gt=0, lt=0.5)


PORUKE = tuple(f"{ID}.{k}" for k in (
    "prolazi", "bez_opisa", "redoslijed", "nema_obrade", "nema_formata", "nema_retka",
    "redak", "bez_rbr", "stupci", "necentrirana", "opis_necentriran", "opis_tekst",
))

# Stupci po zaglavlju; redoslijed je prednost („Veličina ispisa“ prije „Veličina datoteke“).
_STUPCI = (
    ("ispis", re.compile(r"ispis|print", re.I)),
    ("dpi", re.compile(r"dpi|rezolucij", re.I)),
    ("sirina", re.compile(r"širin|sirin|width", re.I)),
    ("visina", re.compile(r"visin|height", re.I)),
    ("bpp", re.compile(r"bpp|boj|bit", re.I)),
    ("mb", re.compile(r"\bmb\b|veličina datoteke|velicina datoteke|disk", re.I)),
    ("format", re.compile(r"^\s*format", re.I)),
)
NAZIVI_STUPACA = {
    "dpi": "Rezolucija (DPI)", "sirina": "Širina (px)", "visina": "Visina (px)",
    "ispis": "Veličina ispisa (cm)", "bpp": "Boje (BPP)", "mb": "Veličina datoteke (MB)",
}
_OBRADA = ("dpi", "sirina", "visina", "ispis", "bpp", "mb")
_FORMAT = ("sirina", "visina", "bpp", "mb")

RETCI_OBRADE = (
    ("izvorna", "Izvorna fotografija", re.compile(r"izvorn|original", re.I)),
    ("dpi_300", "Rezolucija 300 DPI", re.compile(r"(?<!\d)300(?!\d)")),
    ("dpi_600", "Rezolucija 600 DPI", re.compile(r"(?<!\d)600(?!\d)")),
    ("dpi_72", "Rezolucija 72 DPI", re.compile(r"(?<!\d)72(?!\d)")),
    ("siva", "Siva slika", re.compile(r"siv|gr[ae]y", re.I)),
    ("crno_bijela", "Crno-bijela slika", re.compile(r"crno|black", re.I)),
)
RETCI_FORMATA = (
    ("JP2", re.compile(r"jp2|jpe?g\s*2000", re.I)),
    ("JPG", re.compile(r"jpe?g", re.I)),
    ("PNG", re.compile(r"png", re.I)),
    ("GIF", re.compile(r"gif", re.I)),
    ("RAW", re.compile(r"raw", re.I)),
    ("TIFF", re.compile(r"tiff?", re.I)),
)
# Redoslijed prikaza (u RETCI_FORMATA JP2 mora biti prije JPG zbog prepoznavanja).
REDOSLIJED_FORMATA = ("JPG", "JP2", "PNG", "GIF", "RAW", "TIFF")
_MB = 1024 * 1024


# --- čitanje brojeva ------------------------------------------------------------

_CIJELI = re.compile(r"\d[\d.\s  ]*")
_DECIMALNI = re.compile(r"\d+(?:[.,]\d+)?")


def cijeli_broj(tekst: str) -> int | None:
    """„3 200“, „3.200 px“ → 3200; prazno ili bez broja → ``None``."""
    pogodak = _CIJELI.search(tekst)
    if not pogodak:
        return None
    znamenke = re.sub(r"\D", "", pogodak[0])
    return int(znamenke) if znamenke else None


def decimalni_brojevi(tekst: str) -> list[float]:
    """„34,1 × 25,6 cm“ → [34.1, 25.6]; decimalni zarez ili točka."""
    return [float(b.replace(",", ".")) for b in _DECIMALNI.findall(tekst)]


# --- prepoznavanje tablica --------------------------------------------------------


@dataclass(frozen=True)
class _Prepoznata:
    tablica: Tablica
    vrsta: str  # "obrada" | "format"
    stupci: dict[str, int]
    retci: dict[str, tuple[str, ...]]


def _stupci(zaglavlje: tuple[str, ...]) -> dict[str, int]:
    stupci: dict[str, int] = {}
    for i, tekst in enumerate(zaglavlje):
        for kljuc, uzorak in _STUPCI:
            if kljuc not in stupci and uzorak.search(tekst):
                stupci[kljuc] = i
                break
    return stupci


def _prepoznaj(tablica: Tablica) -> _Prepoznata | None:
    for i, zaglavlje in enumerate(tablica.retci[:3]):
        stupci = _stupci(zaglavlje)
        if "format" in stupci or (zaglavlje and re.match(r"^\s*format", zaglavlje[0], re.I)):
            stupci.setdefault("format", 0)
            vrsta, oznake = "format", [(k, u) for k, u in RETCI_FORMATA]
        elif {"dpi", "sirina", "visina"} <= stupci.keys():
            vrsta, oznake = "obrada", [(k, u) for k, _, u in RETCI_OBRADE]
        else:
            continue
        retci = {}
        for redak in tablica.retci[i + 1:]:
            if not redak:
                continue
            for kljuc, uzorak in oznake:
                if kljuc not in retci and uzorak.search(redak[0]):
                    retci[kljuc] = redak
                    break
        return _Prepoznata(tablica, vrsta, stupci, retci)
    return None


# --- pravilo ------------------------------------------------------------------------


def _lokacija_tablice(model: DocModel, tablica: Tablica) -> Lokacija:
    if tablica.prvi_odlomak is None:
        return Lokacija(Dio.TIJELO, sekcija=tablica.sekcija)
    iznad = model.odlomci[tablica.prvi_odlomak - 2] if tablica.prvi_odlomak > 1 else None
    o = iznad if iznad is not None and OPIS_TABLICE.match(iznad.tekst) else model.odlomci[tablica.prvi_odlomak - 1]
    return Lokacija(Dio.TIJELO, sekcija=o.sekcija, odlomak=o.indeks, isjecak=o.isjecak)


def _u_tijelu(model: DocModel, tablica: Tablica) -> bool:
    if tablica.prvi_odlomak is None:
        return False
    return model.odlomci[tablica.prvi_odlomak - 1].uloga is not UlogaOdlomka.NASLOVNICA


def _opisi(model: DocModel, tablice: list[Tablica], postavke: Postavke) -> list[Nalaz]:
    nalazi, ocekivani = [], 1
    for tablica in tablice:
        lokacija = _lokacija_tablice(model, tablica)
        if postavke.centrirano and tablica.poravnanje != "center" and not tablica.puna_sirina:
            nalazi.append(Nalaz(ID, Status.NE_PROLAZI, lokacija, f"{ID}.necentrirana"))
        iznad = model.odlomci[tablica.prvi_odlomak - 2] if tablica.prvi_odlomak > 1 else None
        pogodak = OPIS_TABLICE.match(iznad.tekst) if iznad is not None else None
        if pogodak is None:
            nalazi.append(Nalaz(ID, Status.NE_PROLAZI, lokacija, f"{ID}.bez_opisa"))
            continue
        if postavke.opis_polje and not je_polje_opisa(iznad):
            nalazi.append(Nalaz(ID, Status.NE_PROLAZI, lokacija, f"{ID}.opis_tekst"))
        if postavke.centrirano and not je_centriran(iznad):
            nalazi.append(Nalaz(ID, Status.NE_PROLAZI, lokacija, f"{ID}.opis_necentriran"))
        if int(pogodak[1]) != ocekivani and not any(n.poruka_kljuc == f"{ID}.redoslijed" for n in nalazi):
            nalazi.append(Nalaz(ID, Status.NE_PROLAZI, _lokacija_tablice(model, tablica), f"{ID}.redoslijed",
                                parametri={"ocekivani": ocekivani, "broj": int(pogodak[1])}))
        ocekivani += 1
    return nalazi


@registriraj(ID, Postavke, poruke=PORUKE)
def provjeri(model: DocModel, kontekst: KontekstProvjere, postavke: Postavke, profil: "Profil") -> list[Nalaz]:
    tablice = [t for t in model.tablice if _u_tijelu(model, t)]
    nalazi = _opisi(model, tablice, postavke) if postavke.opis else []
    if postavke.parametri:
        nalazi += _parametri(model, tablice, kontekst, postavke, profil)
    return nalazi or [Nalaz(ID, Status.PROSLO, Lokacija(Dio.DOKUMENT), f"{ID}.prolazi",
                            parametri={"broj": len(tablice)})]


def _parametri(model, tablice, kontekst, postavke: Postavke, profil: "Profil") -> list[Nalaz]:
    prepoznate = [p for p in map(_prepoznaj, tablice) if p is not None]
    obrade = [p for p in prepoznate if p.vrsta == "obrada"]
    formati = [p for p in prepoznate if p.vrsta == "format"]
    nalazi = []
    if not obrade:
        nalazi.append(Nalaz(ID, Status.NE_PROLAZI, Lokacija(Dio.DOKUMENT), f"{ID}.nema_obrade"))
    if not formati:
        nalazi.append(Nalaz(ID, Status.NE_PROLAZI, Lokacija(Dio.DOKUMENT), f"{ID}.nema_formata"))
    if nalazi:
        return nalazi
    for p in obrade + formati:
        nedostaju = [k for k in (_OBRADA if p.vrsta == "obrada" else _FORMAT) if k not in p.stupci]
        if nedostaju:
            nalazi.append(Nalaz(ID, Status.NE_PROLAZI, _lokacija_tablice(model, p.tablica), f"{ID}.stupci",
                                parametri={"stupci": ", ".join(NAZIVI_STUPACA[k] for k in nedostaju)}))
    if nalazi:
        return nalazi
    if profil.fotografija is None:
        return []
    if kontekst.rbr is None:
        return [Nalaz(ID, Status.NEPROVJERLJIVO, Lokacija(Dio.DOKUMENT), f"{ID}.bez_rbr")]
    try:
        izvorna = fotografija.izradi(kontekst.rbr, profil.fotografija.sjeme)
    except fotografija.NeispravanRbr:
        return [Nalaz(ID, Status.NEPROVJERLJIVO, Lokacija(Dio.DOKUMENT), f"{ID}.bez_rbr")]

    retci_obrade = {k: (p, r) for p in obrade for k, r in p.retci.items()}
    retci_formata = {k: (p, r) for p in formati for k, r in p.retci.items()}
    for kljuc, naziv, _ in RETCI_OBRADE:
        if kljuc not in retci_obrade:
            nalazi.append(Nalaz(ID, Status.NE_PROLAZI, _lokacija_tablice(model, obrade[0].tablica),
                                f"{ID}.nema_retka", parametri={"redak": naziv}))
            continue
        p, redak = retci_obrade[kljuc]
        nalazi += _redak(model, p, redak, naziv, _ocekivano_obrade(kljuc, izvorna), postavke)
    for kljuc in REDOSLIJED_FORMATA:
        if kljuc not in retci_formata:
            nalazi.append(Nalaz(ID, Status.NE_PROLAZI, _lokacija_tablice(model, formati[0].tablica),
                                f"{ID}.nema_retka", parametri={"redak": kljuc}))
            continue
        p, redak = retci_formata[kljuc]
        nalazi += _redak(model, p, redak, kljuc, _ocekivano_formata(kljuc, izvorna), postavke)
    return nalazi


# Očekivana vrijednost: broj (točno), ("ispis", dpi), ("mb", bajtova) ili ("pozitivno",).
def _ocekivano_obrade(kljuc: str, izvorna: fotografija.Fotografija) -> dict:
    p = izvorna.parametri
    dpi = {"dpi_300": 300, "dpi_600": 600, "dpi_72": 72}.get(kljuc, p.dpi)
    bpp = {"siva": 8, "crno_bijela": 1}.get(kljuc, 24)
    mb = ("mb", izvorna.bajtova) if kljuc == "izvorna" else ("pozitivno",)
    return {"dpi": dpi, "sirina": p.sirina, "visina": p.visina, "ispis": ("ispis", dpi),
            "bpp": bpp, "mb": mb}


def _ocekivano_formata(kljuc: str, izvorna: fotografija.Fotografija) -> dict:
    p = izvorna.parametri
    mb = ("mb", p.sirina * p.visina * 3) if kljuc == "RAW" else ("pozitivno",)
    return {"sirina": p.sirina, "visina": p.visina, "bpp": 8 if kljuc == "GIF" else 24, "mb": mb}


def _mb_odgovara(upisano: float, bajtova: int, tolerancija: float) -> bool:
    # IrfanView prikazuje MB kao 1024 · 1024 bajta; prihvaća se i decimalni MB (10⁶).
    return any(abs(upisano - bajtova / d) <= max(tolerancija * bajtova / d, 0.01) for d in (_MB, 1e6))


def _redak(model, p: _Prepoznata, redak: tuple[str, ...], naziv: str, ocekivano: dict,
           postavke: Postavke) -> list[Nalaz]:
    prazno, krivo = [], []
    for stupac, cilj in ocekivano.items():
        if stupac not in p.stupci:
            continue
        i = p.stupci[stupac]
        tekst = redak[i] if i < len(redak) else ""
        if not tekst.strip():
            prazno.append(NAZIVI_STUPACA[stupac])
            continue
        if isinstance(cilj, int):
            tocno = cijeli_broj(tekst) == cilj
        elif cilj[0] == "ispis":
            brojevi = decimalni_brojevi(tekst)
            sirina, visina = ocekivano["sirina"] / cilj[1] * 2.54, ocekivano["visina"] / cilj[1] * 2.54
            tocno = (len(brojevi) >= 2 and abs(brojevi[0] - sirina) <= postavke.tolerancija_ispisa_cm
                     and abs(brojevi[1] - visina) <= postavke.tolerancija_ispisa_cm)
        elif cilj[0] == "mb":
            brojevi = decimalni_brojevi(tekst)
            tocno = bool(brojevi) and _mb_odgovara(brojevi[0], cilj[1], postavke.tolerancija_mb)
        else:
            brojevi = decimalni_brojevi(tekst)
            tocno = bool(brojevi) and brojevi[0] > 0
        if not tocno:
            krivo.append(NAZIVI_STUPACA[stupac])
    if not prazno and not krivo:
        return []
    dijelovi = []
    if prazno:
        dijelovi.append("nije upisano: " + ", ".join(prazno))
    if krivo:
        dijelovi.append("ne odgovara tvojoj fotografiji: " + ", ".join(krivo))
    return [Nalaz(ID, Status.NE_PROLAZI, _lokacija_tablice(model, p.tablica), f"{ID}.redak",
                  parametri={"redak": naziv, "opis": "; ".join(dijelovi)})]
