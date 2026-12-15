"""Provjera PDF ispisa kopije katastarskog plana (samo nastavnička provjera ZIP predaje).

Ulaz je sadržaj PDF-a koji je adapter već pročitao (``SadrzajPdf``): tekst, veličina
stranice te vektorski potezi i ispune s bojom i debljinom. Provjerava se:

* format (jedna stranica A4 uspravno),
* zaglavlje: upisani podaci studenta (ime i prezime, JMBAG, k.o., MBR, detaljni list) i
  nema ostataka teksta u [zagradama],
* boje linija: ispis s G-DGE.ctb daje crne (sive) linije; linije u boji znače da nije odabran
  CTB ili da je ispisan sloj plot_pmp,
* (preporuke) sive ispune zgrada iz palete 1000 i različite debljine linija prema CTB-u.

Ako PDF nema teksta (tekst ispisan kao geometrija) ili vektorskih linija (ispis kao slika),
stavka je neprovjerljiva i nastavnik je pregledava ručno.
"""

import re
from collections.abc import Sequence
from dataclasses import dataclass

from provjera.cad.jezgra.podaci import OsobniPodaci
from provjera.cad.jezgra.profil import ProfilCad
from provjera.cad.jezgra.provjera import OZNAKE_ZAGLAVLJA, Stavka, _stavka
from provjera.zajednicko import naziv
from provjera.zajednicko.status import Status

RGB = tuple[int, int, int]

A4_MM = (210.0, 297.0)
TOLERANCIJA_PAPIRA_MM = 3.0
# Boja ispisa sloja plot_pmp (ACI 155) prema G-DGE.ctb.
BOJA_PMP: RGB = (92, 138, 184)
# Ispune zgrada iz palete boja 1000 (1000-2, 1000-3).
SIVE_ISPUNE: tuple[tuple[int, str], ...] = ((150, "1000-2 (stambene zgrade)"), (215, "1000-3 (pomoćne zgrade)"))
# Debljine ispisa iz G-DGE.ctb: međe (ACI 3) i zgrade (ACI 4).
DEBLJINE_MM: tuple[tuple[float, str], ...] = ((0.35, "međe čestica 0,35 mm"), (0.25, "obodi zgrada 0,25 mm"))
_TOLERANCIJA_BOJE = 14
_TOLERANCIJA_DEBLJINE_MM = 0.04
_NAJMANJA_DULJINA_MM = 20.0  # zanemaruju se sitni potezi (znakovi, simboli)
_NAJMANJA_ISPUNA_MM2 = 20.0


@dataclass(frozen=True)
class Potez:
    boja: RGB
    debljina_mm: float
    duljina_mm: float


@dataclass(frozen=True)
class Ispuna:
    boja: RGB
    povrsina_mm2: float


@dataclass(frozen=True)
class SadrzajPdf:
    stranice: int
    sirina_mm: float
    visina_mm: float
    tekst: str
    potezi: tuple[Potez, ...] = ()
    ispune: tuple[Ispuna, ...] = ()


@dataclass(frozen=True)
class PodaciStudenta:
    ime: str
    prezime: str
    jmbag: str


@dataclass(frozen=True)
class _NazivPdf:
    sufiks: str
    nastavak: str


@dataclass(frozen=True)
class _ProfilNaziva:
    naziv_datoteke: _NazivPdf


def obrazac(profil: ProfilCad, nastavak: str) -> str:
    return f"Ime_Prezime{profil.naziv_datoteke.sufiks}{nastavak}"


def odgovara_obrascu(naziv_datoteke: str, profil: ProfilCad, nastavak: str) -> bool:
    return naziv.odgovara_obrascu(naziv_datoteke, _ProfilNaziva(_NazivPdf(profil.naziv_datoteke.sufiks, nastavak)))


def _normaliziraj(tekst: str) -> str:
    return re.sub(r"\s+", " ", naziv.bez_dijakritika(naziv.nfc(tekst)).casefold()).strip()


def _sadrzi(tekst: str, vrijednost: str) -> bool:
    """Vrijednost kao zasebna riječ ili broj (bez obzira na dijakritike i velika slova)."""
    trazeno = _normaliziraj(vrijednost)
    return bool(trazeno) and re.search(rf"(?<![\w]){re.escape(trazeno)}(?![\w])", tekst) is not None


# Stalni tekstovi layouta s brojevima koji se ne smiju zamijeniti s brojem detaljnog lista.
_STALNI_BROJEVI = re.compile(r"vjezba \d+|1:\d+|\d+/\d+|\d+[.,]\d+")


def _detaljni_list(tekst: str, broj: str) -> bool:
    """Broj iza oznake „Detaljni list:” ili, ako redoslijed teksta nije sačuvan, kao zaseban broj."""
    iza_oznake = re.search(r"detaljni list:?\s*(\d+)\b", tekst)
    if iza_oznake and iza_oznake.group(1) == broj:
        return True
    return _sadrzi(_STALNI_BROJEVI.sub(" ", tekst), broj)


def _neutralna(boja: RGB) -> bool:
    return max(boja) - min(boja) <= _TOLERANCIJA_BOJE


def _blizu(boja: RGB, ciljna: RGB) -> bool:
    return all(abs(a - b) <= _TOLERANCIJA_BOJE for a, b in zip(boja, ciljna, strict=True))


def _naziv_boje(boja: RGB) -> str:
    r, g, b = boja
    if _blizu(boja, BOJA_PMP):
        return "plava (plot_pmp)"
    if g > 150 and r < 100 and b < 100:
        return "zelena"
    if g > 150 and b > 150 and r < 100:
        return "cijan"
    if r > 150 and g < 100 and b < 100:
        return "crvena"
    if r > 150 and g > 150 and b < 100:
        return "žuta"
    if b > 150 and r < 120:
        return "plava"
    if r > 150 and b > 150 and g < 100:
        return "ljubičasta"
    return f"RGB {r},{g},{b}"


def _naziv(naziv_pdf: str, profil: ProfilCad) -> Stavka:
    greske = [] if odgovara_obrascu(naziv_pdf, profil, ".pdf") else [
        f"Naziv „{naziv_pdf}” ne odgovara obrascu {obrazac(profil, '.pdf')}."]
    return _stavka("pdf_naziv", "PDF: naziv datoteke", greske, "Ispis spremi kao Ime_Prezime_GiG_OG_Vjezba_5.pdf.")


def _format(s: SadrzajPdf) -> Stavka:
    greske = []
    if s.stranice != 1:
        greske.append(f"PDF ima {s.stranice} stranica (treba jedna).")
    a4 = (abs(s.sirina_mm - A4_MM[0]) <= TOLERANCIJA_PAPIRA_MM
          and abs(s.visina_mm - A4_MM[1]) <= TOLERANCIJA_PAPIRA_MM)
    if not a4:
        greske.append(f"Stranica je {s.sirina_mm:.0f} × {s.visina_mm:.0f} mm, a treba A4 uspravno (210 × 297 mm).")
    return _stavka("pdf_format", "PDF: jedna stranica A4 uspravno", greske,
                   "PLOT → Paper size: ISO full bleed A4, Drawing orientation: Portrait, Plot area: Layout.")


def _zaglavlje(s: SadrzajPdf, p: OsobniPodaci, student: PodaciStudenta | None) -> Stavka:
    opis = "PDF: zaglavlje s podacima studenta"
    tekst = _normaliziraj(s.tekst)
    if not tekst:
        return Stavka("pdf_zaglavlje", opis, Status.NEPROVJERLJIVO, True, (
            "U PDF-u nema teksta (tekst je ispisan kao geometrija ili je PDF slika) – zaglavlje pregledaj ručno.",))
    greske = [f"U zaglavlju je ostalo „{o}”." for o in OZNAKE_ZAGLAVLJA if _normaliziraj(o) in tekst]
    trazeno = [(p.katastarska_opcina, "katastarska općina"), (p.mbr, "MBR")]
    if student is not None:
        trazeno += [(student.ime, "ime"), (student.prezime, "prezime"), (student.jmbag, "JMBAG")]
    greske += [f"U ispisu nije pronađen/a {opis_vrijednosti} ({vrijednost})."
               for vrijednost, opis_vrijednosti in trazeno if not _sadrzi(tekst, vrijednost)]
    if not _detaljni_list(tekst, p.detaljni_list):
        greske.append(f"U ispisu nije pronađen detaljni list ({p.detaljni_list}).")
    stavka = _stavka("pdf_zaglavlje", opis, greske,
                     "Upiši svoje podatke u zaglavlje layouta KKP i ponovno ispiši PDF.")
    if student is None and stavka.status is Status.PROSLO:
        return Stavka(stavka.kljuc, opis, Status.PROSLO, True,
                      ("Ime, prezime i JMBAG nisu provjereni (student nije uparen s popisom).",))
    return stavka


def _linije(potezi: Sequence[Potez]) -> list[Potez]:
    return [t for t in potezi if t.duljina_mm >= _NAJMANJA_DULJINA_MM]


def _boje(s: SadrzajPdf) -> Stavka:
    opis = "PDF: boje linija prema G-DGE.ctb (crno)"
    linije = _linije(s.potezi)
    if not linije:
        return Stavka("pdf_boje", opis, Status.NEPROVJERLJIVO, True, (
            "PDF nema vektorskih linija (ispis kao slika?) – boje pregledaj ručno.",))
    u_boji: dict[str, float] = {}
    for t in linije:
        if not _neutralna(t.boja):
            ime = _naziv_boje(t.boja)
            u_boji[ime] = u_boji.get(ime, 0.0) + t.duljina_mm
    greske = []
    if "plava (plot_pmp)" in u_boji:
        greske.append("Ispisan je obod čestica (sloj plot_pmp) – tom sloju treba isključiti ispis.")
        u_boji.pop("plava (plot_pmp)")
    if u_boji:
        boje = ", ".join(sorted(u_boji, key=lambda k: -u_boji[k]))
        greske.append(f"Linije su ispisane u boji ({boje}) – u Page Setupu nije odabran G-DGE.ctb.")
    return _stavka("pdf_boje", opis, greske,
                   "PAGESETUP → Plot style table: G-DGE.ctb (kopiraj je u mapu Plot Styles), zatim ponovno PLOT.")


def _ispune(s: SadrzajPdf) -> Stavka:
    opis = "PDF: sive ispune zgrada (paleta 1000)"
    ispune = [i for i in s.ispune if i.povrsina_mm2 >= _NAJMANJA_ISPUNA_MM2]
    greske = []
    for siva, ime in SIVE_ISPUNE:
        if not any(_blizu(i.boja, (siva, siva, siva)) for i in ispune):
            greske.append(f"U ispisu nema sive ispune {ime}.")
    if greske and any(_neutralna(i.boja) and max(i.boja) < 60 for i in ispune):
        greske.append("Ispune su ispisane crno: boja sloja je iz indeksa (npr. 252/254), a ne iz palete 1000.")
    return _stavka("pdf_ispune", opis, greske,
                   "Slojevima plot_kkp_hatch_150/215 dodijeli boju iz Color Books → 1000; ispiši iz DWG crteža.",
                   obavezno=False)


def _debljine(s: SadrzajPdf) -> Stavka:
    opis = "PDF: debljine linija prema G-DGE.ctb"
    crne = [t for t in _linije(s.potezi) if _neutralna(t.boja) and max(t.boja) < 100]
    if not crne:
        return Stavka("pdf_debljine", opis, Status.NEPROVJERLJIVO, False, ("PDF nema crnih vektorskih linija.",))
    greske = [f"U ispisu nema linija debljine {ime}." for debljina, ime in DEBLJINE_MM
              if not any(abs(t.debljina_mm - debljina) <= _TOLERANCIJA_DEBLJINE_MM for t in crne)]
    if len({round(t.debljina_mm, 2) for t in crne}) == 1:
        greske.append("Sve linije su iste debljine – ispis nije s G-DGE.ctb.")
    return _stavka("pdf_debljine", opis, greske,
                   "PAGESETUP → Plot style table: G-DGE.ctb i uključeno „Plot with plot styles”.", obavezno=False)


def provjeri_ispis(naziv_pdf: str, sadrzaj: SadrzajPdf | None, profil: ProfilCad, podaci: OsobniPodaci,
                   student: PodaciStudenta | None = None) -> list[Stavka]:
    """Stavke provjere PDF ispisa; ``sadrzaj`` je None ako PDF nije čitljiv."""
    stavke = [_naziv(naziv_pdf, profil)]
    if sadrzaj is None:
        return stavke + [Stavka("pdf_format", "PDF: jedna stranica A4 uspravno", Status.NE_PROLAZI, True,
                                ("PDF se ne može otvoriti (oštećen ili nije PDF).",
                                 "Ispiši layout KKP preko DWG To PDF.pc3."))]
    return stavke + [_format(sadrzaj), _zaglavlje(sadrzaj, podaci, student), _boje(sadrzaj),
                     _ispune(sadrzaj), _debljine(sadrzaj)]
