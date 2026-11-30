"""Osnovni geodetski račun (MIR) na primjerima iz nastavnih materijala."""

import math

import pytest

from provjera.zajednicko import geodezija as g


def test_dms_pretvorbe():
    kut = g.iz_dms(52, 12, 16)
    assert kut == pytest.approx(52.204444, abs=1e-6)
    assert g.u_dms(kut) == (52, 12, 16)
    assert g.dms_tekst(kut) == "52° 12′ 16″"
    # 59,9999″ se zaokružuje na sljedeću minutu, ne na 60″.
    assert g.u_dms(g.iz_dms(10, 59, 59.9999)) == (11, 0, 0)
    assert g.u_gon(90) == pytest.approx(100)


def test_izjednacenje_primjer_iz_vjezbe():
    izj = g.izjednaci_trokut(g.iz_dms(52, 12, 16), g.iz_dms(64, 48, 58), g.iz_dms(62, 59, 22))
    assert izj.nesuglasica_sek == -36  # fβ = 180° − Σ
    assert izj.popravke_sek == (-12, -12, -12)
    assert [g.dms_tekst(k) for k in izj.izjednaceni] == ["52° 12′ 04″", "64° 48′ 46″",
                                                          "62° 59′ 10″"]
    assert sum(izj.izjednaceni) == pytest.approx(180, abs=1e-9)


@pytest.mark.parametrize("f", [37, 38, -37, -38, 1, -1, 0])
def test_ostatak_ide_najvecem_kutu(f):
    alfa, beta = g.iz_dms(40), g.iz_dms(80)
    gama = 180 - alfa - beta - f / 3600  # zbroj mjerenih = 180° − fβ
    izj = g.izjednaci_trokut(alfa, beta, gama)
    assert izj.nesuglasica_sek == f
    assert sum(izj.popravke_sek) == f
    assert sum(izj.izjednaceni) == pytest.approx(180, abs=1e-9)
    assert max(abs(v) for v in izj.popravke_sek) - min(abs(v) for v in izj.popravke_sek) <= 2


def test_sinusov_poucak_primjer():
    izj = g.izjednaci_trokut(g.iz_dms(52, 12, 16), g.iz_dms(64, 48, 58), g.iz_dms(62, 59, 22))
    al, be, ga = izj.izjednaceni
    assert round(g.sinusov(87.79, ga, al), 2) == 77.86
    assert round(g.sinusov(87.79, ga, be), 2) == 89.17


def test_kosinusov_poucak_primjer():
    beta = g.iz_dms(80, 32, 47)
    b = g.kosinusov_stranica(133.43, 124.25, beta)
    assert round(b, 2) == 166.72
    assert g.u_dms(g.kosinusov_kut(133.43, b, 124.25)) == (52, 8, 4)
    assert g.u_dms(g.kosinusov_kut(124.25, 133.43, b)) == (47, 19, 9)


def test_prvi_i_drugi_geodetski_zadatak_su_inverzni():
    ya, xa = 486611.78, 5128956.96
    yb, xb = g.polarno(ya, xa, 123.4567, 154.32)
    assert g.smjerni_kut(ya, xa, yb, xb) == pytest.approx(123.4567)
    assert g.duljina(ya, xa, yb, xb) == pytest.approx(154.32)
    assert g.obrnuti_smjerni(300) == pytest.approx(120)


def test_prijenos_smjernog_kuta_lijevim_kutom():
    # Ravni vlak (β = 180°) zadržava smjer; skretanje ulijevo za 90° (β = 90°) ga smanjuje.
    assert g.prenesi_smjerni(40, 180) == pytest.approx(40)
    assert g.prenesi_smjerni(40, 90) == pytest.approx(310)
    assert g.prenesi_smjerni(300, 250) == pytest.approx(10)


@pytest.mark.parametrize(("dy", "dx", "kvadrant", "kut"), [
    (1, 1, 1, 45), (1, -1, 2, 135), (-1, -1, 3, 225), (-1, 1, 4, 315)])
def test_smjerni_kut_po_kvadrantima(dy, dx, kvadrant, kut):
    assert g.kvadrant(dy, dx) == kvadrant
    assert g.smjerni_kut(0, 0, dy, dx) == pytest.approx(kut)
    assert g.duljina(0, 0, dy, dx) == pytest.approx(math.sqrt(2))
