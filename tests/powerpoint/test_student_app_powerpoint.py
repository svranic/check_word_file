"""PowerPoint vježba u studentskoj aplikaciji: isti link, odabir vježbe u izborniku."""

from pathlib import Path

import pytest
from streamlit.testing.v1 import AppTest

from provjera.powerpoint.jezgra import profil as profil_modul
from provjera.word.jezgra.poruke import poruka

KORIJEN = Path(__file__).resolve().parents[2]
FIKSTURE = Path(__file__).parent / "fiksture"
PROFIL = profil_modul.ucitaj((KORIJEN / "profili" / "powerpoint" / "vjezba_3.toml").read_bytes())


@pytest.fixture
def aplikacija(tmp_path) -> AppTest:
    (tmp_path / "apps").mkdir()
    (tmp_path / "apps" / "student.py").write_bytes((KORIJEN / "apps" / "student.py").read_bytes())
    for vrsta, izvor in (("word", KORIJEN / "tests" / "word" / "fixtures" / "vjezba_1_baseline.toml"),
                         ("excel", KORIJEN / "profili" / "excel" / "vjezba_2.toml"),
                         ("powerpoint", KORIJEN / "profili" / "powerpoint" / "vjezba_3.toml")):
        (tmp_path / "profili" / vrsta).mkdir(parents=True)
        (tmp_path / "profili" / vrsta / izvor.name).write_bytes(izvor.read_bytes())
    at = AppTest.from_file(str(tmp_path / "apps" / "student.py"), default_timeout=30).run()
    return at.selectbox(key="vjezba").select("powerpoint:vjezba_3").run()


def _ucitaj(at: AppTest, naziv: str, sadrzaj: bytes) -> AppTest:
    at.file_uploader[0].set_value((naziv, sadrzaj, "application/octet-stream"))
    return at.run()


def test_izbornik_nudi_powerpoint_vjezbu(aplikacija):
    assert not aplikacija.exception
    assert PROFIL.vjezba.naziv in aplikacija.selectbox(key="vjezba").options
    assert aplikacija.file_uploader[0].label == poruka("powerpoint.oznaka")
    assert not aplikacija.text_input  # PowerPoint vježba ne traži Rbr.


def test_ispravna_prezentacija(aplikacija):
    at = _ucitaj(aplikacija, "Ana_Horvat_GiG_OG_Vjezba_3.pptx",
                 (FIKSTURE / "ispravna.pptx").read_bytes())
    assert not at.exception
    assert [e.value for e in at.success] == [poruka("powerpoint.spremno")]


def test_prezentacija_s_greskama_prikazuje_preporuke(aplikacija):
    at = _ucitaj(aplikacija, "Marko_Maric_GiG_OG_Vjezba_3.pptx",
                 (FIKSTURE / "greske.pptx").read_bytes())
    assert not at.exception
    assert [e.value for e in at.error] == [poruka("powerpoint.nije_spremno")]
    naslovi = [s.value for s in at.subheader]
    assert poruka("powerpoint.grupa.upozorenja") in naslovi
    assert any("⚠ Bilješke govornika" in m.value for m in at.markdown)


def test_stari_ppt_format(aplikacija):
    at = _ucitaj(aplikacija, "Ana_Horvat_GiG_OG_Vjezba_3.ppt",
                 b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"0" * 100)
    assert [e.value for e in at.error] == [poruka("powerpoint.ulaz.stari_doc")]
