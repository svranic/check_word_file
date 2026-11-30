"""R-NASLOVNICA, R-PRAZNI te uvlake osnovnog teksta (R-TEKST) i naslova (R-NASLOVI)."""

import io
from pathlib import Path

import docx as python_docx
import pytest
from alati.generator import NUM_ID_NASLOVA, ispravan
from docx.enum.text import WD_BREAK
from docx.oxml.ns import qn
from docx.shared import Cm

from provjera.word.jezgra import profil
from provjera.word.jezgra.nalaz import KontekstProvjere, Status, VrstaIzvora
from provjera.word.jezgra.poruke import tekst_nalaza
from provjera.word.jezgra.provjera import provjeri

KORIJEN = Path(__file__).resolve().parents[2]
PROFIL_TOML = (KORIJEN / "profili" / "word" / "vjezba_1.toml").read_text(encoding="utf-8")
PROFIL = profil.ucitaj(PROFIL_TOML.encode("utf-8"))
KONTEKST = KontekstProvjere("Ana_Horvat_GiG_OG_Vjezba_1.docx", 54, None, None)
NASLOV = PROFIL.pravila["R-NASLOVNICA"].naslov[0]


def _izmijeni(promjena) -> bytes:
    dokument = python_docx.Document(io.BytesIO(ispravan(54, PROFIL)))
    promjena(dokument)
    spremnik = io.BytesIO()
    dokument.save(spremnik)
    return spremnik.getvalue()


def _nalazi(sadrzaj: bytes, pravilo_id: str):
    return [n for n in provjeri(sadrzaj, PROFIL, KONTEKST).nalazi if n.pravilo_id == pravilo_id]


def _neprolazni(sadrzaj: bytes, pravilo_id: str):
    return [n for n in _nalazi(sadrzaj, pravilo_id) if n.status is not Status.PROSLO]


def _odlomak(d, tekst):
    return next(p for p in d.paragraphs if p.text.strip() == tekst)


def _prvi_osnovni(d):
    return next(p for p in d.paragraphs if p.text.startswith("Ovo je osnovni tekst"))


@pytest.mark.parametrize("pravilo_id", ["R-NASLOVNICA", "R-PRAZNI"])
def test_ispravan_rad_prolazi(pravilo_id):
    [nalaz] = _nalazi(ispravan(54, PROFIL), pravilo_id)
    assert (nalaz.status, nalaz.poruka_kljuc) == (Status.PROSLO, f"{pravilo_id}.prolazi")


# --- R-NASLOVNICA ----------------------------------------------------------------


def _naslovnica(tekst: str):
    def promjena(d):
        prvi = d.paragraphs[0]
        for run in prvi.runs[1:]:
            run._r.getparent().remove(run._r)
        prvi.add_run().add_break()
        prvi.add_run(tekst)

    return promjena


def test_oznaka_iz_predloska_umjesto_naslova():
    nalazi = _neprolazni(_izmijeni(_naslovnica("NASLOV RADA")), "R-NASLOVNICA")
    assert {n.poruka_kljuc for n in nalazi} == {"R-NASLOVNICA.naslov", "R-NASLOVNICA.predlozak"}
    predlozak = next(n for n in nalazi if n.poruka_kljuc == "R-NASLOVNICA.predlozak")
    assert predlozak.parametri["tekst"] == "Naslov rada" and predlozak.lokacija.odlomak == 1
    naslov = next(n for n in nalazi if n.poruka_kljuc == "R-NASLOVNICA.naslov")
    assert NASLOV in tekst_nalaza(naslov)


@pytest.mark.parametrize("tekst", [
    "ZAŠTO SAM UPISALA STUDIJ GEODEZIJE I GEOMATIKE U VARAŽDINU?",
    "Zasto sam upisao studij geodezije i geomatike u Varazdinu",
])
def test_naslov_bez_obzira_na_velika_slova_dijakritike_i_interpunkciju(tekst):
    assert not _neprolazni(_izmijeni(_naslovnica(tekst)), "R-NASLOVNICA")


def test_naslov_preko_dva_odlomka():
    def promjena(d):
        # Zadnji odlomak naslovnice nosi kraj sekcije pa novi odlomak ide ispred njega.
        prvi = d.paragraphs[0]
        for run in prvi.runs:
            run._r.getparent().remove(run._r)
        prvi.add_run("i geomatike u Varaždinu")
        prvi.insert_paragraph_before("Zašto sam upisao Studij geodezije")

    assert not _neprolazni(_izmijeni(promjena), "R-NASLOVNICA")


def test_naziv_kolegija_iz_predloska():
    nalazi = _neprolazni(_izmijeni(lambda d: d.paragraphs[0].add_run(" Naziv kolegija")), "R-NASLOVNICA")
    assert [n.parametri["tekst"] for n in nalazi] == ["Naziv kolegija"]


@pytest.mark.parametrize("pravilo_id", ["R-NASLOVNICA", "R-PRAZNI"])
def test_pravilo_bez_odjeljka_u_profilu_je_iskljuceno(pravilo_id):
    p = profil.ucitaj(_bez_odjeljka(pravilo_id).encode("utf-8"))
    assert p.pravila[pravilo_id].ukljuceno is False
    assert not [n for n in provjeri(ispravan(54, PROFIL), p, KONTEKST).nalazi if n.pravilo_id == pravilo_id]


def _bez_odjeljka(pravilo_id: str) -> str:
    pocetak = PROFIL_TOML.index(f"[pravila.{pravilo_id}]")
    kraj = PROFIL_TOML.index("\n[", pocetak + 1)
    return PROFIL_TOML[:pocetak] + PROFIL_TOML[kraj + 1:]


def test_ukljuceno_pravilo_trazi_naslov():
    tekst = PROFIL_TOML.replace(
        PROFIL_TOML[PROFIL_TOML.index("naslov = ["):PROFIL_TOML.index("]", PROFIL_TOML.index("naslov = [")) + 1],
        "naslov = []",
    )
    with pytest.raises(profil.GreskaProfila, match="naslov"):
        profil.ucitaj(tekst.encode("utf-8"))


# --- R-PRAZNI --------------------------------------------------------------------


def test_prazni_odlomci_u_radu():
    def promjena(d):
        uvod = _odlomak(d, "Uvod")
        for _ in range(3):
            uvod.insert_paragraph_before("")

    [nalaz] = _neprolazni(_izmijeni(promjena), "R-PRAZNI")
    assert (nalaz.poruka_kljuc, nalaz.pojave, nalaz.lokacija.sekcija) == ("R-PRAZNI.prazan", 3, 2)
    assert len(nalaz.primjeri) == 3
    assert "Enter" in tekst_nalaza(nalaz)


def test_odlomak_s_razmacima_ili_prijelomom_retka_je_prazan():
    def promjena(d):
        _odlomak(d, "Uvod").insert_paragraph_before("   ")
        _odlomak(d, "Uvod").insert_paragraph_before("").add_run().add_break()

    [nalaz] = _neprolazni(_izmijeni(promjena), "R-PRAZNI")
    assert nalaz.pojave == 2


def test_prijelom_stranice_i_zadnji_odlomak_su_dopusteni():
    def promjena(d):
        _odlomak(d, "Uvod").insert_paragraph_before("").add_run().add_break(WD_BREAK.PAGE)
        d.add_paragraph("")

    assert not _neprolazni(_izmijeni(promjena), "R-PRAZNI")


def test_prazni_redci_na_naslovnici_su_dopusteni():
    def promjena(d):
        for _ in range(4):
            d.paragraphs[0].insert_paragraph_before("")

    assert not _neprolazni(_izmijeni(promjena), "R-PRAZNI")


# --- uvlake ----------------------------------------------------------------------


def test_uvlaka_u_stilu_normal_pomice_tekst_i_naslove():
    def promjena(d):
        d.styles["Normal"].paragraph_format.left_indent = Cm(3.5)

    sadrzaj = _izmijeni(promjena)
    tekst = {n.poruka_kljuc for n in _neprolazni(sadrzaj, "R-TEKST")}
    assert tekst == {"R-TEKST.uvlaka_lijevo"}
    [naslovi] = _neprolazni(sadrzaj, "R-NASLOVI")
    assert (naslovi.poruka_kljuc, naslovi.pojave) == ("R-NASLOVI.uvlaka", 4)
    assert naslovi.izvor.vrsta is VrstaIzvora.STIL and naslovi.izvor.stil == "Normal"
    assert "3,5 cm" in tekst_nalaza(naslovi)


def test_uvlaka_prvog_retka_osnovnog_teksta():
    def promjena(d):
        _prvi_osnovni(d).paragraph_format.first_line_indent = Cm(1.25)

    [nalaz] = [n for n in _neprolazni(_izmijeni(promjena), "R-TEKST") if n.poruka_kljuc.startswith("R-TEKST.uvlaka")]
    assert nalaz.poruka_kljuc == "R-TEKST.uvlaka_prvi_red" and nalaz.izvor.vrsta is VrstaIzvora.IZRAVNO


def _uvlaka_razine(lijevo: int, viseca: int):
    def promjena(d):
        numbering = d.part.numbering_part.element
        for apstraktni in numbering.iterchildren(qn("w:abstractNum")):
            if apstraktni.get(qn("w:abstractNumId")) == NUM_ID_NASLOVA:
                lvl = apstraktni.find(qn("w:lvl"))
                ppr = lvl.makeelement(qn("w:pPr"), {})
                ppr.append(ppr.makeelement(qn("w:ind"), {qn("w:left"): str(lijevo), qn("w:hanging"): str(viseca)}))
                lvl.append(ppr)

    return promjena


def test_wordova_zadana_numeracija_pomice_broj_od_margine():
    [nalaz] = _neprolazni(_izmijeni(_uvlaka_razine(720, 360)), "R-NASLOVI")
    assert (nalaz.poruka_kljuc, nalaz.pronadeno.iznos, nalaz.pojave) == ("R-NASLOVI.uvlaka", 360, 4)
    assert nalaz.izvor.vrsta is VrstaIzvora.NUMERACIJA


def test_broj_na_margini_uz_viseci_tekst_prolazi():
    assert not _neprolazni(_izmijeni(_uvlaka_razine(432, 432)), "R-NASLOVI")


def test_uvlaka_stila_ima_prednost_pred_uvlakom_numeracije():
    def promjena(d):
        _uvlaka_razine(720, 360)(d)
        oblik = d.styles["Heading 1"].paragraph_format
        oblik.left_indent = Cm(0)
        oblik.first_line_indent = Cm(0)

    assert not _neprolazni(_izmijeni(promjena), "R-NASLOVI")


def test_uvuceni_naslov_sazetka_se_ne_provjerava():
    def promjena(d):
        _odlomak(d, PROFIL.uloge.sazetak).paragraph_format.left_indent = Cm(3.5)

    assert not _neprolazni(_izmijeni(promjena), "R-NASLOVI")
