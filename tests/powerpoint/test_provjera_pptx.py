"""Provjera PowerPoint vježbe 3.

Fiksture su spremljene u pravom PowerPointu (preko COM-a) iz zadanog predloška 16:9, s
izmišljenim studentima i sintetskim fotografijama:

- ``ispravna.pptx`` (Ana Horvat): 5 slajdova, dvije fotografije (jedna u mjestu za
  sliku), animacija Izblijedi, broj slajda bez naslovnog, isti prijelaz, bilješke;
- ``greske.pptx`` (Marko Marić): bez zahvale i animacije, ponovljen i prazan naslov,
  7 natuknica od 14 pt, jedna fotografija i ikona, prazna mjesta, bez broja slajda;
- ``izoblicena.pptx``: ispravna uz razvučenu fotografiju i tuđe ime na naslovnom slajdu.
"""

import io
import struct
import zipfile
from pathlib import Path

import pytest
from openpyxl import load_workbook

from provjera.powerpoint.adapteri import auditorne, predlozak, skupno
from provjera.powerpoint.jezgra import paket, profil as profil_modul
from provjera.powerpoint.jezgra import predlozak as p
from provjera.powerpoint.jezgra.provjera import provjeri
from provjera.zajednicko.status import Status
from provjera.zajednicko.ulaz import RazlogOdbijanja

KORIJEN = Path(__file__).resolve().parents[2]
FIKSTURE = Path(__file__).parent / "fiksture"
PROFIL = profil_modul.ucitaj((KORIJEN / "profili" / "powerpoint" / "vjezba_3.toml").read_bytes())
ANA = "Ana_Horvat_GiG_OG_Vjezba_3.pptx"
MARKO = "Marko_Maric_GiG_OG_Vjezba_3.pptx"


def _bajtovi(ime: str) -> bytes:
    return (FIKSTURE / ime).read_bytes()


def _stavke(izvjestaj):
    return {s.kljuc: s for s in izvjestaj.stavke}


def _neispunjeno(izvjestaj) -> set[str]:
    return {s.kljuc for s in izvjestaj.stavke if s.status is not Status.PROSLO}


# --- predaje iz PowerPointa --------------------------------------------------------


def test_ispravna_predaja_prolazi_sve():
    izvjestaj = provjeri(ANA, _bajtovi("ispravna.pptx"), PROFIL)
    assert izvjestaj.status is Status.PROSLO
    assert _neispunjeno(izvjestaj) == set()
    assert len(izvjestaj.fotografije) == 2


def test_predaja_s_greskama():
    izvjestaj = provjeri(MARKO, _bajtovi("greske.pptx"), PROFIL)
    assert izvjestaj.status is Status.NE_PROLAZI
    assert _neispunjeno(izvjestaj) == {
        "zavrsni", "naslovi", "prazna_mjesta", "kolicina_teksta", "font", "fotografije",
        "animacije", "broj_slajda", "biljeske", "zamjenski_tekst",
    }
    stavke = _stavke(izvjestaj)
    assert "Slajd 2: tekst od 14 pt." in stavke["font"].poruke
    assert any("7 (najviše 6)" in poruka for poruka in stavke["kolicina_teksta"].poruke)
    assert any("isti naslov" in poruka for poruka in stavke["naslovi"].poruke)
    # Ikona (64 px) se ne broji kao fotografija.
    assert stavke["fotografije"].poruke[0].startswith("Broj različitih fotografija: 1")
    # Upozorenja ne odlučuju o statusu.
    assert not stavke["biljeske"].obavezno and stavke["biljeske"].upozorenje


def test_izoblicena_fotografija_i_tude_ime():
    izvjestaj = provjeri(ANA, _bajtovi("izoblicena.pptx"), PROFIL)
    assert _neispunjeno(izvjestaj) == {"izoblicenje", "ime"}
    assert "Slajd 4" in _stavke(izvjestaj)["izoblicenje"].poruke[0]


def test_ime_iz_popisa_ima_prednost_pred_nazivom():
    izvjestaj = provjeri("nesto.pptx", _bajtovi("ispravna.pptx"), PROFIL, "Ana", "Horvat")
    stavke = _stavke(izvjestaj)
    assert stavke["naziv"].status is Status.NE_PROLAZI
    assert stavke["ime"].status is Status.PROSLO


def test_ime_bez_ispravnog_naziva_nije_provjerljivo():
    stavke = _stavke(provjeri("prezentacija.pptx", _bajtovi("ispravna.pptx"), PROFIL))
    assert stavke["ime"].status is Status.NEPROVJERLJIVO


def test_ime_bez_dijakritika_u_nazivu():
    # Datoteka „Marko_Maric“, a na slajdu „Marko Marić“.
    stavke = _stavke(provjeri(MARKO, _bajtovi("greske.pptx"), PROFIL))
    assert stavke["ime"].status is Status.PROSLO


def test_trajanje_kad_ga_profil_trazi():
    profil = PROFIL.model_copy(update={"pravila": PROFIL.pravila.model_copy(
        update={"trajanje": "obavezno"})})
    stavke = _stavke(provjeri(ANA, _bajtovi("ispravna.pptx"), profil))
    assert stavke["trajanje"].obavezno
    assert stavke["trajanje"].status is Status.NE_PROLAZI  # vremena nisu uvježbana
    assert "trajanje" not in _stavke(provjeri(ANA, _bajtovi("ispravna.pptx"), PROFIL))


def test_dopusteni_omjer_iz_profila():
    profil = PROFIL.model_copy(update={"pravila": PROFIL.pravila.model_copy(
        update={"omjeri": ("4:3",)})})
    stavke = _stavke(provjeri(ANA, _bajtovi("ispravna.pptx"), profil))
    assert stavke["velicina"].status is Status.NE_PROLAZI


# --- ulaz -----------------------------------------------------------------------------


@pytest.mark.parametrize("naziv, sadrzaj, razlog", [
    (ANA, b"", RazlogOdbijanja.PRAZNA),
    ("Ana_Horvat_GiG_OG_Vjezba_3.ppt", b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"0" * 100,
     RazlogOdbijanja.STARI_DOC),
    ("Ana_Horvat_GiG_OG_Vjezba_3.pptm", b"PK", RazlogOdbijanja.MAKRO),
    ("Ana_Horvat_GiG_OG_Vjezba_3.docx", b"PK", RazlogOdbijanja.NEISPRAVAN_FORMAT),
    (ANA, b"PK\x03\x04nije zip", RazlogOdbijanja.OSTECENA),
])
def test_odbijeni_ulaz(naziv, sadrzaj, razlog):
    izvjestaj = provjeri(naziv, sadrzaj, PROFIL)
    assert izvjestaj.odbijeno is razlog
    assert izvjestaj.status is Status.NE_PROLAZI


def test_word_dokument_preimenovan_u_pptx_je_ostecen():
    spremnik = io.BytesIO()
    with zipfile.ZipFile(spremnik, "w") as z:
        z.writestr("[Content_Types].xml", "<Types/>")
        z.writestr("word/document.xml", "<w/>")
    assert provjeri(ANA, spremnik.getvalue(), PROFIL).odbijeno is RazlogOdbijanja.OSTECENA


# --- čitač ----------------------------------------------------------------------------


def _png(sirina: int, visina: int) -> bytes:
    return b"\x89PNG\r\n\x1a\n" + b"\x00\x00\x00\rIHDR" + struct.pack(">II", sirina, visina)


def _jpeg(sirina: int, visina: int, orijentacija: int | None = None) -> bytes:
    dijelovi = [b"\xff\xd8"]
    if orijentacija is not None:
        tiff = b"II*\x00" + struct.pack("<I", 8) + struct.pack("<H", 1) + struct.pack(
            "<HHIHH", 0x0112, 3, 1, orijentacija, 0) + b"\x00\x00\x00\x00"
        exif = b"Exif\x00\x00" + tiff
        dijelovi.append(b"\xff\xe1" + struct.pack(">H", len(exif) + 2) + exif)
    sof = struct.pack(">BHHB", 8, visina, sirina, 3) + b"\x00" * 9
    dijelovi.append(b"\xff\xc0" + struct.pack(">H", len(sof) + 2) + sof)
    return b"".join(dijelovi)


def test_dimenzije_slika():
    assert paket.dimenzije(_png(800, 600)) == ((800, 600), 1)
    assert paket.dimenzije(_jpeg(4000, 3000)) == ((4000, 3000), 1)
    assert paket.dimenzije(_jpeg(4000, 3000, orijentacija=6)) == ((4000, 3000), 6)
    assert paket.dimenzije(b"GIF89a" + struct.pack("<HH", 32, 16)) == ((32, 16), 1)
    assert paket.dimenzije(b"neka slika") == (None, 1)


def _slika(px, okvir, obrez=(0.0, 0.0, 0.0, 0.0), zakrenuta=False) -> paket.Slika:
    return paket.Slika("Slika", "", "x", ".jpg", False, px, zakrenuta, obrez, (0, 0, *okvir))


def test_izoblicenje():
    assert _slika((800, 600), (4000, 3000)).izoblicenje == pytest.approx(0)
    assert _slika((800, 600), (8000, 3000)).izoblicenje == pytest.approx(1)
    # Obrezana polovica širine: okvir 2:3 odgovara obrezanoj slici 400 × 600.
    assert _slika((800, 600), (2000, 3000), obrez=(0.25, 0, 0.25, 0)).izoblicenje == pytest.approx(0)
    # Fotografija iz mobitela zapisana položeno, a prikazana uspravno (EXIF).
    assert _slika((4000, 3000), (3000, 4000), zakrenuta=True).izoblicenje == pytest.approx(0)
    assert _slika(None, (3000, 4000)).izoblicenje is None


def test_citac_ispravne_predaje():
    prez = paket.ucitaj(_bajtovi("ispravna.pptx"))
    assert (prez.sirina, prez.visina) == p.velicina_emu("16:9")
    assert [s.raspored for s in prez.slajdovi] == [
        p.NASLOVNI, p.SADRZAJ, p.SLIKA_I_TEKST, p.SADRZAJ, p.ZAVRSNI]
    assert p.LOGO_SHA256 in prez.slike_matrice
    assert prez.tema == p.NAZIV_TEME
    naslovni = prez.slajdovi[0]
    assert naslovni.naslov == "Ovo sam ja"
    assert {v for t in naslovni.tekstovi for o in t.odlomci for v in o.velicine} == {40.0, 20.0}
    assert sum(s.animacije for s in prez.slajdovi) == 1
    assert {s.prijelaz for s in prez.slajdovi} == {"fade"}


# --- predložak i auditorne vježbe ----------------------------------------------------


def test_logotip_u_resursima_odgovara_otisku():
    import hashlib

    assert hashlib.sha256(predlozak.LOGO.read_bytes()).hexdigest() == p.LOGO_SHA256


@pytest.mark.parametrize("omjer", p.OMJERI)
def test_neispunjen_predlozak_ne_prolazi(omjer):
    izvjestaj = provjeri(ANA, predlozak.izradi(omjer), PROFIL)
    stavke = _stavke(izvjestaj)
    for kljuc in ("predlozak", "velicina", "rasporedi"):
        assert stavke[kljuc].status is Status.PROSLO
    assert izvjestaj.status is Status.NE_PROLAZI
    assert stavke["prazna_mjesta"].status is Status.NE_PROLAZI
    # Upute iz bilježaka predloška nisu studentove bilješke.
    assert stavke["biljeske"].status is Status.NE_PROLAZI


@pytest.mark.parametrize("omjer", p.OMJERI)
def test_auditorne_vjezbe_postuju_pravila_osim_broja_slajdova(omjer):
    izvjestaj = provjeri("Sasa_Vranic_GiG_OG_Vjezba_3.pptx", auditorne.izradi(omjer), PROFIL)
    neispunjeno = {s.kljuc for s in izvjestaj.obavezne if s.status is not Status.PROSLO}
    # Predavanje je dulje i ima gušće slajdove i sheme manjeg teksta od studentske prezentacije.
    assert neispunjeno <= {"broj_slajdova", "fotografije", "font", "kolicina_teksta"}
    assert {"predlozak", "rasporedi", "naslovni", "zavrsni", "animacije", "broj_slajda"}.isdisjoint(
        neispunjeno)


# --- profil ---------------------------------------------------------------------------


@pytest.mark.parametrize("pravila", [
    "najmanje_slajdova = 7",
    'trajanje = "uvijek"',
    "trajanje_s = [200, 100]",
    'omjeri = ["21:9"]',
    "nepoznato = 1",
])
def test_neispravan_profil(pravila):
    toml = (KORIJEN / "profili" / "powerpoint" / "vjezba_3.toml").read_text(encoding="utf-8")
    toml = toml.replace("[pravila]", f"[pravila]\n{pravila}", 1)
    # Ponovljeni ključ je greška TOML-a, nepoznat ili neispravan greška pydantica.
    with pytest.raises(profil_modul.GreskaProfila):
        profil_modul.ucitaj(toml.encode("utf-8"))


# --- skupna provjera --------------------------------------------------------------------


def test_skupna_provjera_i_iste_fotografije(tmp_path):
    (tmp_path / ANA).write_bytes(_bajtovi("ispravna.pptx"))
    (tmp_path / "Ivana_Kovac_GiG_OG_Vjezba_3.pptx").write_bytes(_bajtovi("izoblicena.pptx"))
    (tmp_path / MARKO).write_bytes(_bajtovi("greske.pptx"))
    (tmp_path / "~$Ana_Horvat_GiG_OG_Vjezba_3.pptx").write_bytes(b"zakljucano")
    studenti = [skupno.Student("Ana", "Horvat", "0036000001"),
                skupno.Student("Ivana", "Kovač", "0036000002")]
    predaje = skupno.provjeri_mapu(tmp_path, PROFIL, studenti)
    assert [pr.putanja.name for pr in predaje] == [
        ANA, "Ivana_Kovac_GiG_OG_Vjezba_3.pptx", MARKO]
    assert [pr.student.jmbag if pr.student else None for pr in predaje] == [
        "0036000001", "0036000002", None]
    # Ivana je predala Aninu prezentaciju s promijenjenim imenom: ime uz popis prolazi
    # (dijakritik iz popisa), ali dijeli obje fotografije s Aninom predajom.
    assert _stavke(predaje[1].izvjestaj)["ime"].status is Status.PROSLO
    parovi = skupno.iste_fotografije_parovi(predaje)
    assert [(broj, a.putanja.name, b.putanja.name) for broj, a, b in parovi] == [
        (2, ANA, "Ivana_Kovac_GiG_OG_Vjezba_3.pptx"), (1, ANA, MARKO),
        (1, "Ivana_Kovac_GiG_OG_Vjezba_3.pptx", MARKO)]

    knjiga = load_workbook(io.BytesIO(skupno.zbirni_izvjestaj(predaje)))
    assert knjiga.sheetnames == ["Pregled", "Detalji", "Iste fotografije"]
    pregled = list(knjiga["Pregled"].values)
    assert pregled[1][:4] == (ANA, "Ana Horvat", "0036000001", "prošlo")
    assert pregled[3][3] == "ne prolazi"
    assert knjiga["Iste fotografije"].max_row == 4


def test_tekst_izvjestaja():
    tekst = skupno.tekst_izvjestaja(provjeri(MARKO, _bajtovi("greske.pptx"), PROFIL))
    assert tekst.startswith(f"{MARKO}: NE PROLAZI")
    assert "✗ Animacija" in tekst
    assert "⚠ Bilješke govornika (preporuka)" in tekst


def test_naredbeni_redak(tmp_path, capsys):
    from provjera.powerpoint.__main__ import main

    (tmp_path / ANA).write_bytes(_bajtovi("ispravna.pptx"))
    izvjestaj = tmp_path / "zbirno.xlsx"
    assert main(["provjeri", str(KORIJEN / "profili" / "powerpoint" / "vjezba_3.toml"),
                 str(tmp_path), "--izvjestaj", str(izvjestaj)]) == 0
    assert f"PROSLO          {ANA}" in capsys.readouterr().out
    assert izvjestaj.exists()
