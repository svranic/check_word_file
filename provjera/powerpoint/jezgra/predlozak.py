"""Obilježja zadanog PowerPoint predloška: omjeri slajda, nazivi rasporeda i tema.

Izrada predloška i provjera predaja čitaju ista imena, pa je ovdje jedino mjesto
na kojem se mijenjaju. Nazivi rasporeda ujedno su "otisak" predloška: student koji
ne koristi zadani predložak nema rasporede s ovim imenima.
"""

EMU_PO_INCHU = 914400

# Standardne veličine PowerPointa (Širokozaslonski 13,333" i Standardni 10"); visina je
# u oba omjera ista (7,5"), mijenja se samo širina.
VISINA_EMU = 6858000
SIRINA_EMU = {"16:9": 12192000, "4:3": 9144000}
OMJERI = tuple(SIRINA_EMU)

NASLOVNI = "Naslovni slajd"
SADRZAJ = "Naslov i sadržaj"
DVA_SADRZAJA = "Dva sadržaja"
SLIKA_I_TEKST = "Slika i tekst"
SAMO_NASLOV = "Samo naslov"
ODJELJAK = "Naslov odjeljka"
ZAVRSNI = "Završni slajd"
# Redoslijed kojim se rasporedi nude u izborniku Novi slajd.
RASPOREDI = (NASLOVNI, SADRZAJ, DVA_SADRZAJA, SLIKA_I_TEKST, SAMO_NASLOV, ODJELJAK, ZAVRSNI)

# Upute u bilješkama primjer-slajdova predloška; bilješka jednaka uputi nije studentova.
UPUTE = {
    NASLOVNI: "Upišite naslov prezentacije, a u podnaslov svoje ime i prezime. "
    "Ovaj raspored mora ostati na prvom slajdu.",
    SADRZAJ: "Sadržajni slajd: jedna tema, najviše 6 natuknica, tekst najmanje 18 pt. "
    "Nove slajdove dodajte s Polazno → Novi slajd i odaberite raspored iz predloška.",
    SLIKA_I_TEKST: "Kliknite ikonu u okviru slike i umetnite vlastitu fotografiju. "
    "Dodajte zamjenski tekst (desni klik → Prikaži zamjenski tekst).",
    ZAVRSNI: "Završni slajd: zahvala i kontakt. Ovaj raspored mora ostati na zadnjem slajdu.",
}

# SHA-256 logotipa u matrici (resursi/logo_sveuciliste_sjever.jpg): otisak predloška.
LOGO_SHA256 = "6b56017913a7b4974c4b6a4e5c5db7ea7efb0dc801f45cf060f4f21f8fabbeca"

NAZIV_TEME = "GiG OG"
FONT = "Calibri"
# Crvena je pozadina logotipa Sveučilišta Sjever, tamnoplava boja naslova kolegija.
BOJE_TEME = {
    "dk1": "1F2633",
    "lt1": "FFFFFF",
    "dk2": "002060",
    "lt2": "EEF1F6",
    "accent1": "C72027",
    "accent2": "002060",
    "accent3": "2E75B6",
    "accent4": "6B7280",
    "accent5": "2E8B57",
    "accent6": "E8A317",
    "hlink": "2E75B6",
    "folHlink": "7030A0",
}


def velicina_emu(omjer: str) -> tuple[int, int]:
    """Širina i visina slajda u EMU za omjer ``"16:9"`` ili ``"4:3"``."""
    return SIRINA_EMU[omjer], VISINA_EMU
