"""Nastavnička aplikacija: skupna provjera Excel, PowerPoint i CAD vježbi."""

import shutil
from pathlib import Path

import pytest
from streamlit.testing.v1 import AppTest

KORIJEN = Path(__file__).resolve().parents[1]
APP = str(KORIJEN / "apps" / "nastavnik.py")
FIKSTURE_PPTX = KORIJEN / "tests" / "powerpoint" / "fiksture"


def _pokreni(tmp_path: Path, vrsta: str, predaje: Path) -> AppTest:
    at = AppTest.from_file(APP, default_timeout=120).run()
    at.text_input(key="podatkovna_mapa").set_value(str(tmp_path / "podaci")).run()
    at.radio(key="vrsta_vjezbe").set_value(vrsta).run()
    at.text_input(key="mapa_predaja").set_value(str(predaje)).run()
    return at.button(key="pokreni_skupno").click().run()


def test_powerpoint_skupna_provjera_sprema_izvjestaj(tmp_path):
    predaje = tmp_path / "predaje"
    (predaje / "pod").mkdir(parents=True)
    shutil.copy(FIKSTURE_PPTX / "ispravna.pptx", predaje / "a.pptx")
    shutil.copy(FIKSTURE_PPTX / "greske.pptx", predaje / "pod" / "b.pptx")
    at = _pokreni(tmp_path, "powerpoint", predaje)
    assert not at.exception
    assert "Provjereno datoteka: 2" in at.success[0].value
    assert list(at.dataframe[0].value["Datoteka"]) == ["a.pptx", "pod/b.pptx"]
    assert list((tmp_path / "podaci" / "vjezba_3").glob("rezultati_vjezba_3*.xlsx"))


@pytest.mark.parametrize("vrsta", ["excel", "powerpoint", "cad"])
def test_prazna_mapa_predaja(tmp_path, vrsta):
    predaje = tmp_path / "predaje"
    predaje.mkdir()
    at = _pokreni(tmp_path, vrsta, predaje)
    assert not at.exception
    assert "nema datoteka" in at.info[0].value


def test_word_ostaje_zadana_vrsta():
    at = AppTest.from_file(APP, default_timeout=120).run()
    assert at.radio(key="vrsta_vjezbe").value == "word"


def test_cad_skupna_provjera_zip_predaja(tmp_path):
    from provjera.cad.adapteri import materijali, pregled, rjesenje
    from provjera.cad.jezgra import podaci, profil

    prof = profil.ucitaj((KORIJEN / "profili" / "cad" / "vjezba_5.toml").read_bytes())
    doc = rjesenje.izradi_dokument(podaci.izradi(1, prof.podaci), "Ana Horvat", "0123456789")
    predaje = tmp_path / "predaje"
    predaje.mkdir()
    osnova = "Ana_Horvat_GiG_OG_Vjezba_5"
    (predaje / f"{osnova}.zip").write_bytes(
        materijali.predaja_zip(osnova, rjesenje.predlozak.u_bajtove(doc), pregled.layout_pdf(doc)))
    at = _pokreni(tmp_path, "cad", predaje)
    assert not at.exception
    assert "Provjereno datoteka: 1" in at.success[0].value
    # Bez ISVU popisa nema Rbr.: predaja je neprovjerljiva.
    assert "nema Rbr." in at.dataframe[0].value["Napomena"][0]
    assert list((tmp_path / "podaci" / "vjezba_5").glob("rezultati_vjezba_5*.xlsx"))
