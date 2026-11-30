"""R-BOJA: sav tekst tijela rada je crn; naslovnica se ne provjerava."""

import io
from pathlib import Path

import docx as python_docx
import pytest
from alati.generator import ispravan
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import RGBColor

from provjera.word.jezgra import profil
from provjera.word.jezgra.nalaz import KontekstProvjere, Status, VrstaIzvora
from provjera.word.jezgra.poruke import KATALOG, tekst_nalaza
from provjera.word.jezgra.pravila import REGISTAR
from provjera.word.jezgra.provjera import provjeri, status_pravila

KORIJEN = Path(__file__).resolve().parents[2]
PROFIL_TOML = (KORIJEN / "profili" / "word" / "vjezba_1.toml").read_text(encoding="utf-8")
PROFIL = profil.ucitaj(PROFIL_TOML.encode("utf-8"))
KONTEKST = KontekstProvjere("Ana_Horvat_GiG_OG_Vjezba_1.docx", 54, None, None)


def _izmijeni(promjena) -> bytes:
    dokument = python_docx.Document(io.BytesIO(ispravan(54, PROFIL)))
    promjena(dokument)
    spremnik = io.BytesIO()
    dokument.save(spremnik)
    return spremnik.getvalue()


def _nalazi(sadrzaj: bytes, p=PROFIL):
    return [n for n in provjeri(sadrzaj, p, KONTEKST).nalazi if n.pravilo_id == "R-BOJA"]


def _odlomak(d, tekst):
    return next(p for p in d.paragraphs if p.text.strip() == tekst)


def test_ispravan_rad_prolazi():
    [nalaz] = _nalazi(ispravan(54, PROFIL))
    assert (nalaz.status, nalaz.poruka_kljuc) == (Status.PROSLO, "R-BOJA.prolazi")


def test_plavi_naslovi_iz_stila():
    plavi = _izmijeni(lambda d: setattr(d.styles["Heading 1"].font.color, "rgb", RGBColor(0x2E, 0x74, 0xB5)))
    [nalaz] = _nalazi(plavi)
    assert (nalaz.poruka_kljuc, nalaz.pronadeno.iznos, nalaz.pojave) == ("R-BOJA.stil", "2E74B5", 4)
    assert nalaz.izvor.vrsta is VrstaIzvora.STIL
    tekst = tekst_nalaza(nalaz)
    assert "#2E74B5" in tekst and "Heading 1" in tekst and "{" not in tekst


def test_rucno_obojan_tekst():
    def crveni_uvod(d):
        for run in _odlomak(d, "Uvod").runs:
            run.font.color.rgb = RGBColor(0xC0, 0, 0)

    [nalaz] = _nalazi(_izmijeni(crveni_uvod))
    assert (nalaz.poruka_kljuc, nalaz.pronadeno.iznos, nalaz.pojave) == ("R-BOJA.izravno", "C00000", 1)
    assert nalaz.izvor.vrsta is VrstaIzvora.IZRAVNO


def test_obojan_osnovni_tekst_iz_stila_normal():
    [nalaz] = _nalazi(_izmijeni(lambda d: setattr(d.styles["Normal"].font.color, "rgb", RGBColor(0, 0, 0xFF))))
    assert nalaz.poruka_kljuc == "R-BOJA.stil" and nalaz.pojave > 4


def test_naslovnica_se_ne_provjerava():
    def crvena_naslovnica(d):
        prvi = d.paragraphs[0]
        assert prvi.text.strip()
        for run in prvi.runs:
            run.font.color.rgb = RGBColor(0xC0, 0, 0)

    [nalaz] = _nalazi(_izmijeni(crvena_naslovnica))
    assert nalaz.status is Status.PROSLO


def _dodaj_poveznicu(d, omotac: str):
    """Plavi run u zadnjem odlomku literature, omotan danim XML-om (``{run}`` je mjesto runa)."""
    odlomak = _odlomak(d, "Literatura")._p.getnext()
    run = f'<w:r {nsdecls("w")}><w:rPr><w:color w:val="0563C1"/></w:rPr><w:t>https://primjer.hr</w:t></w:r>'
    for element in parse_xml(f'<w:wrap {nsdecls("w")}>{omotac.format(run=run)}</w:wrap>'):
        odlomak.append(element)


@pytest.mark.parametrize(
    "omotac",
    [
        '<w:hyperlink {ns} w:history="1">{{run}}</w:hyperlink>'.format(ns=nsdecls("w")),
        '<w:fldSimple {ns} w:instr=" HYPERLINK &quot;https://primjer.hr&quot; ">{{run}}</w:fldSimple>'.format(
            ns=nsdecls("w")),
        (
            '<w:r {ns}><w:fldChar w:fldCharType="begin"/></w:r>'
            '<w:r {ns}><w:instrText> HYPERLINK "https://primjer.hr" </w:instrText></w:r>'
            '<w:r {ns}><w:fldChar w:fldCharType="separate"/></w:r>{{run}}'
            '<w:r {ns}><w:fldChar w:fldCharType="end"/></w:r>'
        ).format(ns=nsdecls("w")),
    ],
    ids=["hyperlink", "fldSimple", "slozeno_polje"],
)
def test_poveznice_se_ne_provjeravaju(omotac):
    [nalaz] = _nalazi(_izmijeni(lambda d: _dodaj_poveznicu(d, omotac)))
    assert nalaz.status is Status.PROSLO


def test_plavi_tekst_izvan_poveznice_ne_prolazi():
    [nalaz] = _nalazi(_izmijeni(lambda d: _dodaj_poveznicu(d, "{run}")))
    assert (nalaz.poruka_kljuc, nalaz.pronadeno.iznos) == ("R-BOJA.izravno", "0563C1")


def test_stil_hyperlink_se_ne_provjerava():
    def stil_poveznice(d):
        stil = d.styles.add_style("Hyperlink", WD_STYLE_TYPE.CHARACTER)
        stil.font.color.rgb = RGBColor(0x05, 0x63, 0xC1)
        _odlomak(d, "Uvod").runs[0].style = stil

    [nalaz] = _nalazi(_izmijeni(stil_poveznice))
    assert nalaz.status is Status.PROSLO


@pytest.mark.parametrize("boja", ["auto", "000000"])
def test_crna_i_automatska_prolaze(boja):
    def oboji(d):
        d.styles["Normal"].element.get_or_add_rPr().append(parse_xml(f'<w:color {nsdecls("w")} w:val="{boja}"/>'))

    [nalaz] = _nalazi(_izmijeni(oboji))
    assert nalaz.status is Status.PROSLO


def test_iskljuceno_pravilo_ne_treba_boju():
    tekst = PROFIL_TOML.replace('ukljuceno = true\nboja = "000000"\n', "ukljuceno = false\n")
    iskljucen = profil.ucitaj(tekst.encode("utf-8"))
    assert iskljucen.pravila["R-BOJA"].ukljuceno is False
    plavi = _izmijeni(lambda d: setattr(d.styles["Heading 1"].font.color, "rgb", RGBColor(0, 0, 0xFF)))
    assert status_pravila(provjeri(plavi, iskljucen, KONTEKST).nalazi, "R-BOJA") is None


@pytest.mark.parametrize("zamjena", ['boja = "plava"', ""])
def test_neispravna_ili_izostavljena_boja(zamjena):
    with pytest.raises(profil.GreskaProfila):
        profil.ucitaj(PROFIL_TOML.replace('boja = "000000"', zamjena).encode("utf-8"))


def test_kljucevi_u_katalogu_i_redoslijed():
    for kljuc in REGISTAR["R-BOJA"].poruke:
        assert kljuc in KATALOG
    # Iza R-BOJA su samo pravila Vježbe 4 (tehničko izvješće).
    assert list(REGISTAR)[-3:] == ["R-BOJA", "R-SLIKE", "R-TABLICE"]
