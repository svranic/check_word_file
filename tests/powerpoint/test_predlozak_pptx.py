"""Predložak vježbe 3 i auditorne vježbe 1–3: rasporedi, veličina, tema, struktura."""

import io

import pytest
from pptx import Presentation
from pptx.oxml.ns import qn

from provjera.powerpoint.adapteri import auditorne, auditorne_cad, auditorne_excel, auditorne_word, predlozak
from provjera.powerpoint.jezgra import predlozak as p


def _otvori(sadrzaj: bytes):
    return Presentation(io.BytesIO(sadrzaj))


@pytest.fixture(scope="module", params=p.OMJERI)
def omjer(request):
    return request.param


@pytest.fixture(scope="module")
def prs_predloska(omjer):
    return _otvori(predlozak.izradi(omjer))


@pytest.fixture(scope="module", params=[auditorne, auditorne_word, auditorne_excel, auditorne_cad],
                ids=["vjezba_3", "vjezba_1", "vjezba_2", "vjezba_5"])
def prs_auditornih(request, omjer):
    return _otvori(request.param.izradi(omjer))


def test_velicina_slajda(prs_predloska, omjer):
    assert (prs_predloska.slide_width, prs_predloska.slide_height) == p.velicina_emu(omjer)


def test_rasporedi_po_redu(prs_predloska):
    assert tuple(r.name for r in prs_predloska.slide_layouts) == p.RASPOREDI


def test_tema_ima_boje_logotipa(prs_predloska):
    tema = prs_predloska.slide_master.part.part_related_by(
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme").blob
    assert p.NAZIV_TEME.encode() in tema
    assert f'val="{p.BOJE_TEME["accent1"]}"'.encode() in tema


def test_primjer_slajdovi_s_uputama(prs_predloska):
    slajdovi = list(prs_predloska.slides)
    assert [s.slide_layout.name for s in slajdovi] == [p.NASLOVNI, p.SADRZAJ, p.SLIKA_I_TEKST,
                                                        p.ZAVRSNI]
    assert all(s.notes_slide.notes_text_frame.text for s in slajdovi)
    # Rezervirana mjesta su prazna, a podnožje i broj slajda student uključuje sam.
    for slajd in slajdovi:
        assert all(not ph.text_frame.text for ph in slajd.placeholders if ph.has_text_frame)
        assert not any(ph.placeholder_format.idx in (11, 12) for ph in slajd.placeholders)


def test_svojstva_bez_autora(prs_predloska):
    assert prs_predloska.core_properties.author == ""


def test_auditorne_pocinju_naslovnim_a_zavrsavaju_zavrsnim(prs_auditornih):
    slajdovi = list(prs_auditornih.slides)
    assert slajdovi[0].slide_layout.name == p.NASLOVNI
    assert slajdovi[-1].slide_layout.name == p.ZAVRSNI
    assert slajdovi[-1].shapes.title.text.startswith("Hvala")


def test_auditorne_broj_slajda_osim_naslovnog(prs_auditornih):
    slajdovi = list(prs_auditornih.slides)
    idx = [{ph.placeholder_format.idx for ph in s.placeholders} for s in slajdovi]
    assert 12 not in idx[0]
    assert all(12 in i for i in idx[1:])


def test_auditorne_prijelazi_i_animacije(prs_auditornih):
    slajdovi = [s._element for s in prs_auditornih.slides]
    assert all(s.find(qn("p:transition")) is not None for s in slajdovi)
    assert sum(s.find(qn("p:timing")) is not None for s in slajdovi) >= 1


def test_auditorne_tekst_najmanje_14_pt(prs_auditornih):
    # Iznimka su podnožje i broj slajda (12 pt iz rasporeda); ručno postavljene veličine ne.
    for slajd in prs_auditornih.slides:
        for oblik in slajd.shapes:
            if not oblik.has_text_frame:
                continue
            for odlomak in oblik.text_frame.paragraphs:
                for run in odlomak.runs:
                    assert run.font.size is None or run.font.size.pt >= 14, run.text
