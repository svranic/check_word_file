"""Prezentacije kolegija MIR: omjer, podnožje kolegija, brojevi slajdova i bilješke."""

import io

import pytest
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER

from provjera.powerpoint.jezgra import predlozak as p
from provjera.powerpoint.mir import PODNOZJE
from provjera.powerpoint.mir.__main__ import PREZENTACIJE


@pytest.fixture(scope="module", params=list(PREZENTACIJE))
def prs(request):
    return Presentation(io.BytesIO(PREZENTACIJE[request.param][2]()))


def test_omjer_16_9(prs):
    assert (prs.slide_width, prs.slide_height) == p.velicina_emu("16:9")


def test_podnozje_kolegija_u_predlosku(prs):
    podnozja = [ph.text_frame.text for r in prs.slide_layouts for ph in r.placeholders
                if ph.placeholder_format.type == PP_PLACEHOLDER.FOOTER]
    assert podnozja and set(podnozja) == {PODNOZJE}


def test_podnozje_i_broj_osim_naslovnog(prs):
    for broj, slajd in enumerate(prs.slides, start=1):
        vrste = {ph.placeholder_format.type for ph in slajd.placeholders}
        if broj == 1:
            assert PP_PLACEHOLDER.SLIDE_NUMBER not in vrste
        else:
            assert {PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER} <= vrste
            podnozje = next(ph for ph in slajd.placeholders
                            if ph.placeholder_format.type == PP_PLACEHOLDER.FOOTER)
            assert podnozje.text_frame.text == PODNOZJE


def test_prvi_i_zadnji_raspored(prs):
    assert prs.slides[0].slide_layout.name == p.NASLOVNI
    assert prs.slides[-1].slide_layout.name == p.ZAVRSNI


def test_oblici_unutar_slajda(prs):
    for broj, slajd in enumerate(prs.slides, start=1):
        for oblik in slajd.shapes:
            if oblik.left is None:
                continue
            assert -1000 <= oblik.left and oblik.left + oblik.width <= prs.slide_width + 1000, (
                broj, oblik.name)
            assert -1000 <= oblik.top and oblik.top + oblik.height <= prs.slide_height + 1000, (
                broj, oblik.name)
