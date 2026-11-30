"""Excel vježbe kolegija MIR: profili, novi zadaci (smjerni kut, polarna metoda) i rješenja."""

import io
from pathlib import Path

import openpyxl
import pytest

from provjera.excel.adapteri.predlozak import StudentPredloska, izradi
from provjera.excel.jezgra import profil as profil_modul
from provjera.excel.jezgra.provjera import provjeri
from provjera.excel.jezgra.zadaci import (
    ZADACI,
    Vrsta,
    dms_u_stupnjeve,
    kontrolni_podaci,
    osobni_podaci,
)
from provjera.zajednicko import geodezija as g
from provjera.zajednicko.status import Status

KORIJEN = Path(__file__).resolve().parents[2]
ANA = StudentPredloska("Ana", "Horvat", "0036000001")


def _profil(ime: str):
    return profil_modul.ucitaj((KORIJEN / "profili" / "excel" / f"{ime}.toml").read_bytes())


def _izmijeni(sadrzaj: bytes, list_: str, izmjene: dict[str, object]) -> bytes:
    wb = openpyxl.load_workbook(io.BytesIO(sadrzaj))
    for adresa, vrijednost in izmjene.items():
        wb[list_][adresa] = vrijednost
    spremnik = io.BytesIO()
    wb.save(spremnik)
    return spremnik.getvalue()


def _stavka(izvjestaj, zadatak: str, kljuc: str):
    return next(s for s in izvjestaj.stavke if s.zadatak == zadatak and s.kljuc == kljuc)


@pytest.mark.parametrize("ime", ["mir_vjezba_1", "mir_vjezba_2", "mir_vjezba_3", "mir_vjezba_4", "mir_vjezba_5", "mir_vjezba_6"])
def test_rjesenje_mir_vjezbe_prolazi_sve(ime):
    profil = _profil(ime)
    assert not profil.vjezba.objavljeno  # nacrt dok ga nastavnik ne objavi
    rjesenje = izradi(profil, ANA, rjesenje=True)
    izvjestaj = provjeri(f"Ana_Horvat{profil.naziv_datoteke.sufiks}.xlsx", rjesenje, profil)
    neprosle = [(s.zadatak, s.kljuc, s.poruke) for s in izvjestaj.stavke
                if s.status is not Status.PROSLO]
    assert neprosle == []


def test_mir_vjezba_1_svi_obrasci_za_svakog_studenta():
    profil = _profil("mir_vjezba_1")
    wb = openpyxl.load_workbook(io.BytesIO(izradi(profil, ANA)))
    assert wb.sheetnames == ["Sinusov poučak", "Kosinusov poučak", "Tangensov poučak"]


@pytest.mark.parametrize("varijanta", range(4))
def test_smjerni_tocke_u_sva_cetiri_kvadranta(varijanta):
    import random

    zadatak = ZADACI["smjerni"]
    u = zadatak.generator(random.Random(varijanta), varijanta, 1)
    r = zadatak.izracun(u)
    assert sorted(r[f"kv{i}"] for i in (1, 2, 3, 4)) == [1, 2, 3, 4]
    for i in (1, 2, 3, 4):
        assert g.kvadrant(r[f"dy{i}"], r[f"dx{i}"]) == r[f"kv{i}"]
        assert r[f"ni{i}"] == pytest.approx(g.smjerni_kut(u["ya"], u["xa"], u[f"y{i}"], u[f"x{i}"]))
    assert r["ni_obr"] == pytest.approx(g.obrnuti_smjerni(r["ni1"]))


def test_polarno_je_obrat_drugog_zadatka():
    zadatak = ZADACI["polarno"]
    for u in kontrolni_podaci(zadatak, 1, 6):
        r = zadatak.izracun(u)
        for i in (1, 2, 3):
            d = g.duljina(u["ys"], u["xs"], r[f"y{i}"], r[f"x{i}"])
            assert d == pytest.approx(u[f"d{i}"], abs=1e-6)
            r_i = dms_u_stupnjeve(u[f"r{i}_st"], u[f"r{i}_min"], u[f"r{i}_sek"])
            razlika = (r[f"ni{i}"] - r_i - r["z"]) % 360
            assert min(razlika, 360 - razlika) == pytest.approx(0, abs=1e-9)
        assert all(0 <= r[k] < 360 for k in ("ni_st", "z", "ni1", "ni2", "ni3"))


def test_polarno_parne_varijante_prelaze_360():
    zadatak = ZADACI["polarno"]
    prijelazi = 0
    for u in kontrolni_podaci(zadatak, 1, 8)[::2]:
        r = zadatak.izracun(u)
        r1 = dms_u_stupnjeve(u["r1_st"], u["r1_min"], u["r1_sek"])
        prijelazi += r1 + r["z"] >= 360
    assert prijelazi >= 3


def test_smjer_se_usporeduje_modulo_360():
    profil = _profil("mir_vjezba_2")
    rjesenje = izradi(profil, ANA, rjesenje=True)
    # Formula bez MOD: z može ispasti negativan na nekim podacima → ne vrijedi općenito.
    bez_mod = _izmijeni(rjesenje, "Polarna metoda", {"N10": "=N9-M9"})
    izvjestaj = provjeri("Ana_Horvat_GiG_MIR_Vjezba_2.xlsx", bez_mod, profil)
    s = _stavka(izvjestaj, "polarno", "z")
    assert s.status is Status.NE_PROLAZI
    assert any("0°–360°" in p for p in s.poruke)


def test_kvadrant_upisan_brojem_ne_prolazi():
    profil = _profil("mir_vjezba_2")
    rjesenje = izradi(profil, ANA, rjesenje=True)
    u = osobni_podaci(ZADACI["smjerni"], profil.zadaci.sjeme, ANA.jmbag, 1)
    kv = ZADACI["smjerni"].izracun(u)["kv1"]
    izvjestaj = provjeri("Ana_Horvat_GiG_MIR_Vjezba_2.xlsx",
                         _izmijeni(rjesenje, "Smjerni kut i duljina", {"G9": kv}), profil)
    s = _stavka(izvjestaj, "smjerni", "kv1")
    assert s.status is Status.NE_PROLAZI
    assert any("umjesto formule" in p for p in s.poruke)


def test_girus_primjer_iz_obrasca():
    # Trigonometrijski obrazac br. 1 (Primjer_PV.pdf), stajalište P1: P2 je početni pravac.
    u = {}
    for kljuc, (st, mi, se) in {"i11": (0, 0, 1), "ii11": (180, 0, 12),
                                "i12": (2, 43, 19), "ii12": (182, 43, 27),
                                "i13": (306, 1, 4), "ii13": (126, 1, 16),
                                "i14": (59, 40, 54), "ii14": (239, 40, 59)}.items():
        u[f"{kljuc}_st"], u[f"{kljuc}_min"], u[f"{kljuc}_sek"] = st, mi, se
    for k in (1, 2, 3, 4):  # drugi girus isti kao prvi (samo za ovaj primjer)
        for p in ("i", "ii"):
            for d in ("st", "min", "sek"):
                u[f"{p}2{k}_{d}"] = u[f"{p}1{k}_{d}"]
    r = ZADACI["girus"].izracun(u)
    assert [r[f"c2_1{k}"] for k in (1, 2, 3, 4)] == pytest.approx([11, 8, 12, 5])
    # Reducirana sredina P8 (II < I): 306° 01′ 10″ − 0° 00′ 06,5″ = 306° 01′ 03,5″
    assert r["red_13"] == pytest.approx(dms_u_stupnjeve(306, 1, 3.5))
    assert r["kon_1"] == pytest.approx(0)


def test_girus_generator_ima_oba_slucaja_drugog_polozaja():
    zadatak = ZADACI["girus"]
    manji = 0
    for u in kontrolni_podaci(zadatak, 1, 6):
        r = zadatak.izracun(u)
        assert all(abs(r[f"c2_{g}{k}"]) < 40 for g in (1, 2) for k in (1, 2, 3, 4))
        manji += sum(dms_u_stupnjeve(u[f"ii1{k}_st"], u[f"ii1{k}_min"], u[f"ii1{k}_sek"])
                     < dms_u_stupnjeve(u[f"i1{k}_st"], u[f"i1{k}_min"], u[f"i1{k}_sek"])
                     for k in (1, 2, 3, 4))
    assert manji > 0  # formula mora rješavati i II < I (∓ 180°)


def test_zenit_primjer():
    u = {"kl1_st": 87, "kl1_min": 15, "kl1_sek": 20, "kd1_st": 272, "kd1_min": 44, "kd1_sek": 52}
    for k in (2, 3, 4):
        for p in ("kl", "kd"):
            for d in ("st", "min", "sek"):
                u[f"{p}{k}_{d}"] = u[f"{p}1_{d}"]
    r = ZADACI["zenit"].izracun(u)
    assert r["ind1"] == pytest.approx(6)
    assert r["z1"] == pytest.approx(dms_u_stupnjeve(87, 15, 14))


def test_poligonski_vlak_zatvara_se_na_b():
    zadatak = ZADACI["poligon"]
    for u in kontrolni_podaci(zadatak, 1, 6):
        r = zadatak.izracun(u)
        assert abs(r["f_beta"]) < 30  # šum mjerenja ±6″ po kutu
        assert r["fd"] < 0.03
        # Prijenosom s popravcima dolazi se točno na zadani νBQ
        razlika = (r["ni_bq_kontrola"] - r["ni_bq"]) % 360
        assert min(razlika, 360 - razlika) * 3600 == pytest.approx(0, abs=1e-6)
        # Zadnja strana s popravcima završava točno u B
        y = r["y3"] + r["dy12"] + r["vy12"]
        x = r["x3"] + r["dx12"] + r["vx12"]
        assert (y, x) == pytest.approx((u["yb"], u["xb"]), abs=1e-6)


def test_nivelmanski_vlak_zatvara_se_na_rb():
    zadatak = ZADACI["nivelman"]
    for u in kontrolni_podaci(zadatak, 1, 6):
        r = zadatak.izracun(u)
        assert abs(r["fh"]) < 10
        assert all(abs(r[f"k{red}"]) <= 2 for red in range(9, 15))
        assert r["h14"] == pytest.approx(u["hb"], abs=1e-9)


def test_nivelman_primjer_iz_obrasca():
    # Nivelmanski obrazac br. 1 (Primjer_NV.pdf): Z1 = 1441, P1 = 1569 → Δh₁ = −128 mm
    u = {f"{k}{red}": 0.0 for red in range(9, 15) for k in ("z1", "p1", "z2", "p2")}
    u.update({f"d{s}{red}": 30.0 for red in range(9, 15) for s in ("z", "p")})
    u.update({"ha": 100.0, "hb": 100.0, "z19": 1441.0, "p19": 1569.0, "z29": 4456.0,
              "p29": 4584.0})
    r = ZADACI["nivelman"].izracun(u)
    assert r["dh19"] == -128 and r["dh29"] == -128 and r["k9"] == 0


def test_tahimetrija_obrat_polarne_metode():
    zadatak = ZADACI["tahimetrija"]
    for u in kontrolni_podaci(zadatak, 1, 4):
        r = zadatak.izracun(u)
        for red in range(12, 18):
            d = g.duljina(u["ys"], u["xs"], r[f"y{red}"], r[f"x{red}"])
            assert d == pytest.approx(r[f"d{red}"], abs=1e-6)
            assert r[f"d{red}"] < u[f"dk{red}"]
            assert u[f"vrsta{red}"] in (21, 23, 31, 41) and u[f"nast{red}"] == 5


def test_novi_zadaci_imaju_kutove_smjerove():
    for id_ in ("smjerni", "polarno", "girus", "poligon"):
        kutovi = [r for r in ZADACI[id_].rezultati if r.vrsta is Vrsta.KUT]
        assert kutovi and all(r.smjer for r in kutovi)
