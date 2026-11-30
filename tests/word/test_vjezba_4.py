"""Vježba 4 (IrfanView): osobne fotografije, predložak izvješća, R-SLIKE i R-TABLICE."""

import io
import re
import sys
import zipfile
from functools import cache
from pathlib import Path

import pytest
from streamlit.testing.v1 import AppTest

from provjera.word.adapteri import predlozak_izvjesca
from provjera.word.jezgra import fotografija, profil
from provjera.word.jezgra.model import procitaj
from provjera.word.jezgra.nalaz import KontekstProvjere, Status
from provjera.word.jezgra.poruke import KATALOG, tekst_nalaza
from provjera.word.jezgra.pravila import REGISTAR
from provjera.word.jezgra.pravila.r_tablice import cijeli_broj, decimalni_brojevi
from provjera.word.jezgra.provjera import provjeri, spremnost

KORIJEN = Path(__file__).resolve().parents[2]
PROFIL_TOML = (KORIJEN / "profili" / "word" / "vjezba_4.toml").read_bytes()
PROFIL = profil.ucitaj(PROFIL_TOML)
SJEME = PROFIL.fotografija.sjeme
NAZIV = "Ana_Horvat_GiG_OG_Vjezba_4.docx"
RBR = 17


@cache
def _ispunjen(rbr: int = RBR) -> bytes:
    return predlozak_izvjesca.izradi(PROFIL, fotografija.izradi(rbr, SJEME))


@cache
def _prazan() -> bytes:
    return predlozak_izvjesca.izradi(PROFIL)


def _nalazi(sadrzaj: bytes, rbr: int | None = RBR, pravilo: str | None = None):
    izvjestaj = provjeri(sadrzaj, PROFIL, KontekstProvjere(NAZIV, rbr, None, None))
    return [n for n in izvjestaj.nalazi if pravilo is None or n.pravilo_id == pravilo]


def _kljucevi(sadrzaj: bytes, pravilo: str, rbr: int | None = RBR) -> list[str]:
    return [n.poruka_kljuc.split(".", 1)[1] for n in _nalazi(sadrzaj, rbr, pravilo)]


def _zamijeni_xml(sadrzaj: bytes, promjena) -> bytes:
    ulaz, izlaz = zipfile.ZipFile(io.BytesIO(sadrzaj)), io.BytesIO()
    with zipfile.ZipFile(izlaz, "w", zipfile.ZIP_DEFLATED) as novi:
        for stavka in ulaz.infolist():
            podaci = ulaz.read(stavka)
            if stavka.filename == "word/document.xml":
                podaci = promjena(podaci.decode("utf-8")).encode("utf-8")
            novi.writestr(stavka, podaci)
    return izlaz.getvalue()


# --- osobne fotografije -------------------------------------------------------------------


def test_fotografija_je_deterministicka_i_ima_zadane_parametre():
    a, b = fotografija.izradi(5, SJEME), fotografija.izradi(5, SJEME)
    assert a.podaci == b.podaci
    p = a.parametri
    from PIL import Image

    with Image.open(io.BytesIO(a.podaci)) as slika:
        assert slika.size == (p.sirina, p.visina)
        assert round(slika.info["dpi"][0]) == p.dpi
        assert slika.mode == "RGB"
    assert p.naziv == "GiG_OG_Vjezba_4_fotografija_005.jpg"


def test_svaki_rbr_ima_drugacije_dimenzije_i_dpi_nije_zadan_u_zadatku():
    parametri = [fotografija.parametri(n, SJEME) for n in range(1, fotografija.NAJVISE + 1)]
    assert len({(p.sirina, p.visina) for p in parametri}) == fotografija.NAJVISE
    assert not {p.dpi for p in parametri} & {72, 300, 600}
    assert {p.osnova for p in parametri} == set(fotografija.OSNOVNE)


@pytest.mark.parametrize("rbr", [0, fotografija.NAJVISE + 1])
def test_rbr_izvan_raspona(rbr):
    with pytest.raises(fotografija.NeispravanRbr):
        fotografija.parametri(rbr, SJEME)


def test_otisak_razlikuje_studente_s_istom_osnovom():
    a = fotografija.izradi(1, SJEME)
    b = fotografija.izradi(1 + len(fotografija.OSNOVNE), SJEME)  # ista osnovna fotografija
    assert a.parametri.osnova == b.parametri.osnova
    assert fotografija.razlika(fotografija.otisak(a.podaci), fotografija.otisak(b.podaci)) > 40


def test_osnovne_fotografije_imaju_navedene_izvore():
    izvori = (KORIJEN / "provjera" / "word" / "jezgra" / "fotografije" / "IZVORI.md").read_text("utf-8")
    for osnova in fotografija.OSNOVNE:
        assert f"{osnova}.jpg" in izvori


# --- model ---------------------------------------------------------------------------------


def test_model_cita_slike_i_tablice():
    model = procitaj(_ispunjen(), PROFIL.uloge)
    # Logotip na naslovnici (sekcija 1) i pet slika u tijelu.
    assert len(model.slike) == 6 and model.slike[0].sekcija == 1
    assert all(s.u_retku and s.podaci for s in model.slike)
    assert len(model.tablice) == 3
    assert model.tablice[0].retci[0][1] == "Rezolucija (DPI)"
    assert model.tablice[2].retci[1][0] == "JPG"


# --- pravila -------------------------------------------------------------------------------


def test_ispunjen_primjer_prolazi_sva_pravila():
    izvjestaj = provjeri(_ispunjen(), PROFIL, KontekstProvjere(NAZIV, RBR, None, None))
    neprosli = [(n.pravilo_id, tekst_nalaza(n)) for n in izvjestaj.nalazi if n.status is not Status.PROSLO]
    assert neprosli == []
    assert spremnost(izvjestaj)
    assert {"R-SLIKE", "R-TABLICE"} <= {n.pravilo_id for n in izvjestaj.nalazi}


def test_prazan_predlozak_ne_prolazi():
    assert set(_kljucevi(_prazan(), "R-SLIKE")) == {"premalo", "predlozak", "nije_dodijeljena"}
    tablice = _kljucevi(_prazan(), "R-TABLICE")
    assert set(tablice) == {"redak"} and len(tablice) == 12


def test_tudi_rbr_ne_prolazi():
    assert "nije_dodijeljena" in _kljucevi(_ispunjen(), "R-SLIKE", rbr=RBR + 1)
    tekstovi = [tekst_nalaza(n) for n in _nalazi(_ispunjen(), RBR + 1, "R-TABLICE")]
    assert any("Izvorna fotografija" in t and "Širina (px)" in t for t in tekstovi)


def test_bez_rbr_vrijednosti_su_neprovjerljive():
    for pravilo in ("R-SLIKE", "R-TABLICE"):
        [nalaz] = _nalazi(_ispunjen(), None, pravilo)
        assert nalaz.status is Status.NEPROVJERLJIVO


def test_izoblicena_slika():
    def razvuci(xml: str) -> str:
        # Prva slika tijela (iza logotipa naslovnice).
        i = xml.index("<wp:extent", xml.index("<wp:extent") + 1)
        return xml[:i] + re.sub(r'(<wp:extent cx=")(\d+)', lambda m: m[1] + str(int(m[2]) * 3 // 4),
                                xml[i:], count=1)

    assert "izoblicena" in _kljucevi(_zamijeni_xml(_ispunjen(), razvuci), "R-SLIKE")


def test_slika_bez_opisa_i_krivi_redoslijed():
    def bez_opisa(xml: str) -> str:
        # Opis prve slike postaje običan tekst (polje SEQ i riječ „Slika“ uklonjeni).
        return xml.replace('<w:t xml:space="preserve">Slika </w:t>', "<w:t>Fotografija </w:t>", 1)

    kljucevi = _kljucevi(_zamijeni_xml(_ispunjen(), bez_opisa), "R-SLIKE")
    assert "bez_opisa" in kljucevi and "redoslijed" in kljucevi


def test_tablica_bez_opisa():
    def bez_opisa(xml: str) -> str:
        return xml.replace('<w:t xml:space="preserve">Tablica </w:t>', "<w:t>Popis </w:t>", 1)

    assert "bez_opisa" in _kljucevi(_zamijeni_xml(_ispunjen(), bez_opisa), "R-TABLICE")


def test_pravila_vjezbe_4_iskljucena_u_vjezbi_1():
    p1 = profil.ucitaj((KORIJEN / "profili" / "word" / "vjezba_1.toml").read_bytes())
    assert not p1.pravila["R-SLIKE"].ukljuceno and not p1.pravila["R-TABLICE"].ukljuceno
    assert p1.fotografija is None


def test_poruke_u_katalogu():
    for pravilo in ("R-SLIKE", "R-TABLICE"):
        assert f"pravilo.{pravilo}" in KATALOG
        assert all(k in KATALOG for k in REGISTAR[pravilo].poruke)


@pytest.mark.parametrize(("tekst", "broj"), [("3 200", 3200), ("3.200 px", 3200), ("254", 254), ("", None)])
def test_cijeli_broj(tekst, broj):
    assert cijeli_broj(tekst) == broj


def test_decimalni_brojevi():
    assert decimalni_brojevi("34,1 × 25,6 cm") == [34.1, 25.6]
    assert decimalni_brojevi("1.68 MB") == [1.68]


# --- studentska aplikacija -------------------------------------------------------------------


@pytest.fixture
def aplikacija(tmp_path):
    korijen = tmp_path
    (korijen / "apps").mkdir()
    (korijen / "apps" / "student.py").write_bytes((KORIJEN / "apps" / "student.py").read_bytes())
    (korijen / "profili" / "word").mkdir(parents=True)
    (korijen / "profili" / "word" / "vjezba_4.toml").write_bytes(
        PROFIL_TOML.replace(b"objavljeno = false", b"objavljeno = true"))
    return AppTest.from_file(str(korijen / "apps" / "student.py"), default_timeout=60).run()


def test_student_unosi_rbr_i_preuzima_fotografiju(aplikacija):
    at = aplikacija
    assert not at.exception
    at.text_input(key="rbr_unos").input("17")
    at = at.button[0].click().run()
    assert not at.exception
    assert any("GiG_OG_Vjezba_4_fotografija_017.jpg" in m.value for m in at.markdown)
    assert at.get("download_button")


def test_prevelik_rbr(aplikacija):
    at = aplikacija
    at.text_input(key="rbr_unos").input(str(fotografija.NAJVISE + 1))
    at = at.button[0].click().run()
    assert not at.exception
    assert at.error


# --- položaj i opisi kao polja ---------------------------------------------------------------


def _opis_kao_tekst(xml: str, oznaka: str) -> str:
    """Prvi opis s oznakom postaje običan tekst: polje SEQ zamijenjeno je istim brojem."""
    pocetak = xml.index(f'<w:t xml:space="preserve">{oznaka} </w:t>')
    polje = re.compile(r'<w:r><w:fldChar w:fldCharType="begin"/></w:r>.*?'
                       r'<w:t>(\d+)</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>', re.S)
    pogodak = polje.search(xml, pocetak)
    return xml[:pogodak.start()] + f"<w:r><w:t>{pogodak[1]}</w:t></w:r>" + xml[pogodak.end():]


def test_ispunjen_primjer_ima_opise_kao_polja():
    model = procitaj(_ispunjen(), PROFIL.uloge)
    opisi = [o for o in model.odlomci if re.match(r"(Slika|Tablica) \d", o.tekst)]
    assert len(opisi) == 8
    assert all(any(p.startswith("SEQ") for p in o.polja) for o in opisi)
    assert all(t.poravnanje == "center" for t in model.tablice)


def test_opis_slike_kao_obican_tekst():
    sadrzaj = _zamijeni_xml(_ispunjen(), lambda xml: _opis_kao_tekst(xml, "Slika"))
    assert _kljucevi(sadrzaj, "R-SLIKE") == ["opis_tekst"]


def test_opis_tablice_kao_obican_tekst():
    sadrzaj = _zamijeni_xml(_ispunjen(), lambda xml: _opis_kao_tekst(xml, "Tablica"))
    assert _kljucevi(sadrzaj, "R-TABLICE") == ["opis_tekst"]


def test_necentrirana_slika():
    def lijevo(xml: str) -> str:
        # Prvi odlomak sa slikom dobiva izravno poravnanje ulijevo.
        i = xml.index("<w:drawing>", xml.index("<w:drawing>") + 1)  # iza logotipa
        p = xml.rindex("<w:pStyle", 0, i)
        return xml[:p] + '<w:jc w:val="left"/>' + xml[p:]

    assert "necentrirana" in _kljucevi(_zamijeni_xml(_ispunjen(), lijevo), "R-SLIKE")


def test_necentrirana_tablica():
    def lijevo(xml: str) -> str:
        return xml.replace('<w:tblW w:type="auto" w:w="0"/><w:jc w:val="center"/>', '<w:tblW w:type="auto" w:w="0"/>', 1)

    assert _kljucevi(_zamijeni_xml(_ispunjen(), lijevo), "R-TABLICE") == ["necentrirana"]
