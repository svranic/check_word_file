"""Provjera predane PowerPoint vježbe (prezentacija o sebi na zadanom predlošku).

Svaka stavka je **obavezna** (odlučuje je li rad spreman za predaju) ili
**upozorenje** (preporuka; vidi se, ali ne ruši provjeru). Sadržajni slajdovi su svi
vidljivi slajdovi između naslovnog i završnog. Skriveni slajdovi se ne broje.
"""

import re
from dataclasses import dataclass, field

from provjera.powerpoint.jezgra import paket
from provjera.powerpoint.jezgra import predlozak as p
from provjera.powerpoint.jezgra.paket import Prezentacija, Slajd, Slika
from provjera.powerpoint.jezgra.profil import ProfilPowerPoint
from provjera.zajednicko import naziv, ulaz
from provjera.zajednicko.status import Status
from provjera.zajednicko.ulaz import RazlogOdbijanja

_NASLOVI = ("title", "ctrTitle")
# Podnožje, datum i broj slajda: ne broje se u tekst, veličinu fonta ni prazna mjesta.
_PODNOZJE = ("dt", "ftr", "sldNum", "hdr")
_OPIS_MJESTA = {"title": "naslov", "ctrTitle": "naslov", "subTitle": "podnaslov",
                "pic": "slika", "body": "tekst", "obj": "sadržaj"}
_ZAHVALA = re.compile(r"hvala|zahval|thank")
_RIJEC = re.compile(r"\w+")


@dataclass(frozen=True)
class Stavka:
    kljuc: str
    opis: str
    status: Status
    obavezno: bool = True
    poruke: tuple[str, ...] = ()

    @property
    def upozorenje(self) -> bool:
        return not self.obavezno and self.status is not Status.PROSLO


@dataclass(frozen=True)
class IzvjestajPowerPoint:
    naziv_datoteke: str
    odbijeno: RazlogOdbijanja | None
    stavke: tuple[Stavka, ...] = ()
    svojstva: paket.Svojstva | None = None
    # SHA-256 studentovih fotografija; iste fotografije u dvije predaje su sumnjive.
    fotografije: frozenset[str] = field(default_factory=frozenset)

    @property
    def obavezne(self) -> tuple[Stavka, ...]:
        return tuple(s for s in self.stavke if s.obavezno)

    @property
    def upozorenja(self) -> tuple[Stavka, ...]:
        return tuple(s for s in self.stavke if s.upozorenje)

    @property
    def status(self) -> Status:
        if self.odbijeno is not None:
            return Status.NE_PROLAZI
        statusi = {s.status for s in self.obavezne}
        if Status.NE_PROLAZI in statusi:
            return Status.NE_PROLAZI
        if Status.NEPROVJERLJIVO in statusi:
            return Status.NEPROVJERLJIVO
        return Status.PROSLO

    def broj(self, status: Status) -> int:
        """Broj obaveznih stavki sa statusom ``status``."""
        return sum(1 for s in self.obavezne if s.status is status)


# --- pomoćnici -------------------------------------------------------------------


def _stavka(kljuc: str, opis: str, greske: list[str], uputa: str = "", *,
            obavezno: bool = True) -> Stavka:
    """Prolazi bez grešaka; inače NE_PROLAZI s greškama i uputom kao porukama."""
    if not greske:
        return Stavka(kljuc, opis, Status.PROSLO, obavezno)
    return Stavka(kljuc, opis, Status.NE_PROLAZI, obavezno,
                  tuple(greske) + ((uputa,) if uputa else ()))


def _kljuc(tekst: str) -> str:
    """Slova bez dijakritika, malim slovima, bez razmaka („Ana-Marija“ → „anamarija“)."""
    return "".join(naziv.rijeci(tekst))


def _kljuc_naslova(tekst: str) -> str:
    """Naslov bez dijakritika, interpunkcije i razmaka; brojke ostaju („Postupak (1/2)“)."""
    return "".join(_RIJEC.findall(naziv.bez_dijakritika(naziv.nfc(tekst)).casefold()))


def _tekst_slajda(slajd: Slajd) -> str:
    return "\n".join(t.tekst for t in slajd.tekstovi if t.ph_tip not in _PODNOZJE)


def _sadrzaj(slajd: Slajd):
    """Tekstni oblici bez naslova i podnožja (ono što se broji kao tekst slajda)."""
    return [t for t in slajd.tekstovi if t.ph_tip not in _NASLOVI + _PODNOZJE]


def _pt(x: float) -> str:
    return f"{x:g}".replace(".", ",") + " pt"


def _postotak(x: float) -> str:
    return f"{x * 100:.0f} %"


def fotografije(prez: Prezentacija, profil: ProfilPowerPoint, slajdovi) -> list[tuple[int, Slika]]:
    """Rasterske slike (ne ikone ni slike predloška), dovoljno velike za fotografiju."""
    prag = profil.pravila.najmanja_fotografija_px
    return [(s.broj, slika) for s in slajdovi for slika in s.slike
            if not slika.vektorska and slika.sha256 not in prez.slike_matrice
            and (slika.px is None or min(slika.px) >= prag)]


def _ime_iz_naziva(naziv_datoteke: str, profil: ProfilPowerPoint) -> tuple[str, str] | None:
    if not naziv.odgovara_obrascu(naziv_datoteke, profil):
        return None
    nd = profil.naziv_datoteke
    osnova = naziv.nfc(naziv_datoteke)[: -len(naziv.nfc(nd.sufiks + nd.nastavak))]
    ime, _, prezime = osnova.partition("_")
    return ime, prezime


# --- provjere -------------------------------------------------------------------


def _naziv(naziv_datoteke: str, profil: ProfilPowerPoint) -> Stavka:
    greske = [] if naziv.odgovara_obrascu(naziv_datoteke, profil) else [
        f"Naziv mora biti oblika {profil.naziv_datoteke.obrazac}, s imenom i prezimenom kako su "
        "zapisani u ISVU-u (npr. Ana_Horvat_GiG_OG_Vjezba_3.pptx)."]
    return _stavka("naziv", "Naziv datoteke", greske)


def _predlozak(prez: Prezentacija) -> Stavka:
    greske = [] if p.LOGO_SHA256 in prez.slike_matrice else [
        "Prezentacija nije izrađena na zadanom predlošku ili je promijenjena njegova tema "
        "(matrica nema logotip predloška)."]
    return _stavka("predlozak", "Zadani predložak", greske,
                   "Otvori zadani predložak, spremi ga pod svojim nazivom i u njega prenesi sadržaj. "
                   "Ne mijenjaj temu (Dizajn) ni matricu slajdova.")


def _velicina(prez: Prezentacija, profil: ProfilPowerPoint) -> Stavka:
    dopustene = {p.velicina_emu(o): o for o in profil.pravila.omjeri}
    greske = [] if (prez.sirina, prez.visina) in dopustene else [
        "Veličina slajda nije veličina zadanog predloška ("
        + " ili ".join(profil.pravila.omjeri) + ")."]
    return _stavka("velicina", "Veličina slajda", greske,
                   "Ne mijenjaj Dizajn → Veličina slajda; počni ponovno od zadanog predloška.")


def _rasporedi(slajdovi: list[Slajd]) -> Stavka:
    greske = [f"Slajd {s.broj} koristi raspored „{s.raspored or 'nepoznat'}“ koji nije iz predloška."
              for s in slajdovi if s.raspored not in p.RASPOREDI]
    return _stavka("rasporedi", "Rasporedi iz predloška", greske,
                   "Na slajdu odaberi Polazno → Raspored i jedan od rasporeda predloška.")


def _broj_slajdova(slajdovi: list[Slajd], profil: ProfilPowerPoint) -> Stavka:
    pr = profil.pravila
    n = len(slajdovi)
    greske = [] if pr.najmanje_slajdova <= n <= pr.najvise_slajdova else [
        f"Broj slajdova: {n}, a treba ih biti od {pr.najmanje_slajdova} do "
        f"{pr.najvise_slajdova} (naslovni, sadržajni i završni)."]
    return _stavka("broj_slajdova", "Broj slajdova", greske)


def _naslovni(prvi: Slajd) -> Stavka:
    greske = []
    if prvi.raspored != p.NASLOVNI:
        greske.append(f"Prvi slajd mora koristiti raspored „{p.NASLOVNI}“ "
                      f"(sada „{prvi.raspored or 'nepoznat'}“).")
    if not prvi.naslov:
        greske.append("Prvi slajd nema upisan naslov prezentacije.")
    return _stavka("naslovni", "Naslovni slajd", greske,
                   "Na prvom slajdu odaberi Polazno → Raspored → Naslovni slajd i upiši naslov.")


def _ime_na_naslovnom(prvi: Slajd, ime_prezime: tuple[str, str] | None) -> Stavka:
    opis = "Ime i prezime na naslovnom slajdu"
    if ime_prezime is None:
        return Stavka("ime", opis, Status.NEPROVJERLJIVO, True,
                      ("Ime i prezime nije moguće provjeriti dok naziv datoteke nije ispravan.",))
    tekst = _kljuc(_tekst_slajda(prvi))
    nedostaje = [d for d in ime_prezime if _kljuc(d) and _kljuc(d) not in tekst]
    greske = [f"Na naslovnom slajdu nema imena i prezimena „{' '.join(ime_prezime)}“."] \
        if nedostaje else []
    return _stavka("ime", opis, greske, "Upiši ime i prezime u podnaslov naslovnog slajda.")


def _zavrsni(zadnji: Slajd) -> Stavka:
    greske = []
    if zadnji.raspored != p.ZAVRSNI:
        greske.append(f"Zadnji slajd mora koristiti raspored „{p.ZAVRSNI}“ "
                      f"(sada „{zadnji.raspored or 'nepoznat'}“).")
    if not _ZAHVALA.search(_kljuc(_tekst_slajda(zadnji))):
        greske.append("Završni slajd nema zahvalu (npr. „Hvala na pažnji!“).")
    return _stavka("zavrsni", "Završni slajd", greske)


def _naslovi(slajdovi: list[Slajd]) -> Stavka:
    greske = [f"Slajd {s.broj} nema naslov." for s in slajdovi if not s.naslov]
    vidjeni: dict[str, int] = {}
    for s in slajdovi[1:-1]:
        kljuc = _kljuc_naslova(s.naslov)
        if kljuc and kljuc in vidjeni:
            greske.append(f"Slajdovi {vidjeni[kljuc]} i {s.broj} imaju isti naslov „{s.naslov}“.")
        vidjeni.setdefault(kljuc, s.broj)
    return _stavka("naslovi", "Naslovi slajdova", greske,
                   "Svaki slajd treba vlastiti naslov upisan u okvir naslova (ne u tekstni okvir).")


def _prazna_mjesta(slajdovi: list[Slajd]) -> Stavka:
    greske = []
    for s in slajdovi:
        prazna = [_OPIS_MJESTA.get(t.ph_tip, "okvir") for t in s.tekstovi
                  if t.ph_tip and t.ph_tip not in _PODNOZJE and not t.tekst]
        if prazna:
            greske.append(f"Slajd {s.broj}: prazno rezervirano mjesto ({', '.join(prazna)}).")
    return _stavka("prazna_mjesta", "Prazna rezervirana mjesta", greske,
                   "Popuni ih ili ih obriši (klikni rub okvira i pritisni Delete).")


def _kolicina_teksta(slajdovi: list[Slajd], profil: ProfilPowerPoint) -> Stavka:
    pr = profil.pravila
    greske = []
    for s in slajdovi:
        odlomci = [o.tekst for t in _sadrzaj(s) for o in t.odlomci if o.tekst.strip()]
        rijeci = sum(len(_RIJEC.findall(o)) for o in odlomci)
        if len(odlomci) > pr.najvise_natuknica:
            greske.append(f"Slajd {s.broj} ima previše natuknica: {len(odlomci)} "
                          f"(najviše {pr.najvise_natuknica}).")
        if rijeci > pr.najvise_rijeci:
            greske.append(f"Slajd {s.broj} ima previše riječi: {rijeci} (najviše {pr.najvise_rijeci}).")
    return _stavka("kolicina_teksta", "Količina teksta", greske,
                   "Skrati tekst na natuknice; detalje reci u izlaganju ili ih stavi u bilješke.")


def _velicina_fonta(slajdovi: list[Slajd], profil: ProfilPowerPoint) -> Stavka:
    najmanji = profil.pravila.najmanji_font_pt
    greske = []
    for s in slajdovi:
        velicine = [v for t in s.tekstovi if t.ph_tip not in _PODNOZJE
                    for o in t.odlomci for v in o.velicine]
        if velicine and min(velicine) < najmanji - 0.05:
            greske.append(f"Slajd {s.broj}: tekst od {_pt(min(velicine))}.")
    return _stavka("font", f"Veličina teksta (najmanje {_pt(najmanji)})", greske,
                   f"Povećaj tekst na najmanje {_pt(najmanji)}. Ako se tekst sam smanjio jer ne "
                   "stane u okvir, skrati ga.")


def _fotografije(foto: list[tuple[int, Slika]], profil: ProfilPowerPoint) -> Stavka:
    trazeno = profil.pravila.najmanje_fotografija
    razlicite = {s.sha256 for _, s in foto}
    greske = [] if len(razlicite) >= trazeno else [
        f"Broj različitih fotografija: {len(razlicite)}, a treba ih barem {trazeno}."
        + (" Ista fotografija umetnuta više puta broji se jednom." if len(foto) > len(razlicite)
           else "")]
    return _stavka("fotografije", "Fotografije", greske,
                   "Umetni fotografije (Umetanje → Slike); ikone i sličice se ne broje.")


def _izoblicenje(slajdovi: list[Slajd], prez: Prezentacija, profil: ProfilPowerPoint) -> Stavka:
    tol = profil.pravila.tolerancija_izoblicenja
    greske = []
    for s in slajdovi:
        for slika in s.slike:
            if slika.vektorska or slika.sha256 in prez.slike_matrice:
                continue
            razlika = slika.izoblicenje
            if razlika is not None and razlika > tol:
                greske.append(f"Slajd {s.broj}: slika „{slika.ime}“ je izobličena "
                              f"(omjer stranica promijenjen za {_postotak(razlika)}).")
    return _stavka("izoblicenje", "Neizobličene slike", greske,
                   "Odaberi sliku → Oblikovanje slike → Ponovno postavi sliku i veličinu, a veličinu "
                   "mijenjaj samo kutnim hvatačima ili obrezivanjem.")


def _animacije(slajdovi: list[Slajd], profil: ProfilPowerPoint) -> Stavka:
    trazeno = profil.pravila.najmanje_animacija
    ukupno = sum(s.animacije for s in slajdovi)
    greske = [] if ukupno >= trazeno else [
        f"Broj animacija: {ukupno}, a treba barem {trazeno}."]
    return _stavka("animacije", "Animacija", greske,
                   "Odaberi objekt na slajdu → Animacije → Dodaj animaciju (npr. Izblijedi). "
                   "Prijelaz slajda nije animacija.")


def _broj_slajda(slajdovi: list[Slajd]) -> Stavka:
    bez = [str(s.broj) for s in slajdovi[1:-1] if not s.rezervirana("sldNum")]
    greske = [f"Slajdovi bez broja slajda: {', '.join(bez)}."] if bez else []
    return _stavka("broj_slajda", "Broj slajda", greske,
                   "Umetanje → Zaglavlje i podnožje → Broj slajda → Primijeni na sve.")


# --- upozorenja -----------------------------------------------------------------


def _biljeske(slajdovi: list[Slajd]) -> Stavka:
    upute = {_kljuc(u) for u in p.UPUTE.values()}
    bez = [str(s.broj) for s in slajdovi[1:-1]
           if not s.biljeske.strip() or _kljuc(s.biljeske) in upute]
    greske = [f"Slajdovi bez vlastitih bilježaka: {', '.join(bez)}."] if bez else []
    return _stavka("biljeske", "Bilješke govornika", greske,
                   "U okno Bilješke ispod slajda upiši natuknice onoga što ćeš reći.", obavezno=False)


def _zamjenski_tekst(foto: list[tuple[int, Slika]]) -> Stavka:
    greske = [f"Slajd {broj}: slika „{s.ime}“ nema zamjenski tekst." for broj, s in foto if not s.opis]
    return _stavka("zamjenski_tekst", "Zamjenski tekst slika", greske,
                   "Desni klik na sliku → Prikaži zamjenski tekst i ukratko opiši sliku.",
                   obavezno=False)


def _unutar_slajda(slajdovi: list[Slajd], prez: Prezentacija) -> Stavka:
    rub_x, rub_y = prez.sirina * 0.02, prez.visina * 0.02
    greske = []
    for s in slajdovi:
        for slika in s.slike:
            x, y, w, h = slika.okvir
            if w and h and (x < -rub_x or y < -rub_y or x + w > prez.sirina + rub_x
                            or y + h > prez.visina + rub_y):
                greske.append(f"Slajd {s.broj}: slika „{slika.ime}“ izlazi izvan slajda.")
    return _stavka("unutar_slajda", "Slike unutar slajda", greske,
                   "Smanji ili obreži sliku tako da cijela stane na slajd.", obavezno=False)


def _prijelazi(slajdovi: list[Slajd]) -> Stavka:
    vrste = {s.prijelaz for s in slajdovi}
    greske = [] if len(vrste) <= 1 else [
        "Slajdovi nemaju isti prijelaz (neki imaju različit ili nikakav)."]
    return _stavka("prijelazi", "Ujednačeni prijelazi", greske,
                   "Odaberi prijelaz i klikni Prijelazi → Primijeni na sve.", obavezno=False)


def _previse_animacija(slajdovi: list[Slajd], profil: ProfilPowerPoint) -> Stavka:
    najvise = profil.pravila.najvise_animacija_po_slajdu
    greske = [f"Slajd {s.broj} ima previše animacija: {s.animacije}."
              for s in slajdovi if s.animacije > najvise]
    return _stavka("previse_animacija", f"Najviše {najvise} animacija po slajdu", greske,
                   "Previše efekata odvlači pažnju; zadrži jedan ili dva.", obavezno=False)


def _broj_na_naslovnom(prvi: Slajd) -> Stavka:
    greske = ["Broj slajda prikazan je i na naslovnom slajdu."] if prvi.rezervirana("sldNum") else []
    return _stavka("broj_na_naslovnom", "Bez broja na naslovnom slajdu", greske,
                   "Umetanje → Zaglavlje i podnožje → označi Ne prikazuj na naslovnom slajdu.",
                   obavezno=False)


def _fontovi(slajdovi: list[Slajd]) -> Stavka:
    fontovi = sorted({f for s in slajdovi for t in s.tekstovi for f in t.fontovi} - {p.FONT})
    greske = [f"Ručno postavljeni fontovi: {', '.join(fontovi)}."] if fontovi else []
    return _stavka("fontovi", "Fontovi predloška", greske,
                   "Označi tekst i vrati font predloška (Calibri), da izgled bude dosljedan.",
                   obavezno=False)


def _skriveni(svi: tuple[Slajd, ...]) -> Stavka:
    skriveni = [str(s.broj) for s in svi if s.skriven]
    greske = [f"Skriveni slajdovi ({', '.join(skriveni)}) ne broje se i ne provjeravaju."] \
        if skriveni else []
    return _stavka("skriveni", "Skriveni slajdovi", greske,
                   "Obriši slajdove koji ti ne trebaju.", obavezno=False)


def _trajanje(slajdovi: list[Slajd], profil: ProfilPowerPoint) -> Stavka:
    pr = profil.pravila
    od, do = pr.trajanje_s
    obavezno = pr.trajanje == "obavezno"
    if any(s.vrijeme_ms is None for s in slajdovi):
        greske = ["Prezentacija nema uvježbano vrijeme za sve slajdove."]
    else:
        sekunde = round(sum(s.vrijeme_ms or 0 for s in slajdovi) / 1000)
        greske = [] if od <= sekunde <= do else [
            f"Uvježbano trajanje je {sekunde} s, a treba biti od {od} do {do} s."]
    return _stavka("trajanje", "Trajanje izlaganja", greske,
                   "Projekcija → Uvježbaj vremenski raspored, izgovori izlaganje i spremi vremena.",
                   obavezno=obavezno)


def provjeri(naziv_datoteke: str, sadrzaj: bytes, profil: ProfilPowerPoint,
             ime: str | None = None, prezime: str | None = None) -> IzvjestajPowerPoint:
    """``ime`` i ``prezime`` dolaze iz popisa; bez njih se čitaju iz naziva datoteke."""
    razlog = ulaz.provjeri_ulaz(naziv_datoteke, sadrzaj, ulaz.POWERPOINT)
    if razlog is not None:
        return IzvjestajPowerPoint(naziv_datoteke, razlog)
    try:
        prez = paket.ucitaj(sadrzaj)
    except paket.GreskaPaketa:
        return IzvjestajPowerPoint(naziv_datoteke, RazlogOdbijanja.OSTECENA)

    slajdovi = [s for s in prez.slajdovi if not s.skriven] or list(prez.slajdovi)
    prvi, zadnji = slajdovi[0], slajdovi[-1]
    ime_prezime = (ime, prezime) if ime and prezime else _ime_iz_naziva(naziv_datoteke, profil)
    foto = fotografije(prez, profil, slajdovi)

    stavke = [
        _naziv(naziv_datoteke, profil),
        _predlozak(prez),
        _velicina(prez, profil),
        _rasporedi(slajdovi),
        _broj_slajdova(slajdovi, profil),
        _naslovni(prvi),
        _ime_na_naslovnom(prvi, ime_prezime),
        _zavrsni(zadnji),
        _naslovi(slajdovi),
        _prazna_mjesta(slajdovi),
        _kolicina_teksta(slajdovi, profil),
        _velicina_fonta(slajdovi, profil),
        _fotografije(foto, profil),
        _izoblicenje(slajdovi, prez, profil),
        _animacije(slajdovi, profil),
        _broj_slajda(slajdovi),
        _biljeske(slajdovi),
        _zamjenski_tekst(foto),
        _unutar_slajda(slajdovi, prez),
        _prijelazi(slajdovi),
        _previse_animacija(slajdovi, profil),
        _broj_na_naslovnom(prvi),
        _fontovi(slajdovi),
        _skriveni(prez.slajdovi),
    ]
    if profil.pravila.trajanje != "ne":
        stavke.append(_trajanje(slajdovi, profil))
    return IzvjestajPowerPoint(
        naziv_datoteke=naziv_datoteke,
        odbijeno=None,
        stavke=tuple(stavke),
        svojstva=prez.svojstva,
        fotografije=frozenset(s.sha256 for _, s in foto if s.sha256),
    )


def iste_fotografije(a: IzvjestajPowerPoint, b: IzvjestajPowerPoint) -> int:
    """Broj istih fotografija u dvije predaje (iste datoteke slika, bajt po bajt)."""
    return len(a.fotografije & b.fotografije)
