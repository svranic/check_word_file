"""Vježba 5 (CAD): osobni podaci, predložak, provjera DXF predaje, materijali i studentska aplikacija."""

import io
import zipfile
from functools import cache
from pathlib import Path

import ezdxf
import pytest
from openpyxl import load_workbook
from streamlit.testing.v1 import AppTest

from provjera.cad.adapteri import citac_pdf, materijali, predlozak, pregled, rjesenje, skupno
from provjera.cad.jezgra import podaci as pd
from provjera.cad.jezgra import profil as profil_modul
from provjera.cad.jezgra import ispis, slojevi, zadatak
from provjera.cad.jezgra.provjera import provjeri, tekst
from provjera.word.jezgra.poruke import poruka
from provjera.zajednicko.status import Status
from provjera.zajednicko.ulaz import RazlogOdbijanja

KORIJEN = Path(__file__).resolve().parents[2]
PROFIL_TOML = (KORIJEN / "profili" / "cad" / "vjezba_5.toml").read_bytes()
PROFIL = profil_modul.ucitaj(PROFIL_TOML)
NAZIV = "Ana_Horvat_GiG_OG_Vjezba_5.dxf"
RBR = 17


def _podaci(rbr: int = RBR) -> pd.OsobniPodaci:
    return pd.izradi(rbr, PROFIL.podaci)


@cache
def _rjesenje(rbr: int = RBR) -> bytes:
    return rjesenje.izradi(_podaci(rbr))


def _doc():
    return rjesenje.izradi_dokument(_podaci())


def _provjeri(sadrzaj: bytes, rbr: int = RBR, ime: str = NAZIV):
    return provjeri(ime, sadrzaj, PROFIL, _podaci(rbr))


def _stavka(izvjestaj, kljuc: str):
    return next(s for s in izvjestaj.stavke if s.kljuc == kljuc)


def _neprolazi(doc) -> set[str]:
    iz = _provjeri(predlozak.u_bajtove(doc))
    return {s.kljuc for s in iz.stavke if s.status is not Status.PROSLO}


# --- osobni podaci -------------------------------------------------------------------------


def test_podaci_su_ponovljivi_i_razliciti_po_rbr():
    assert _podaci(5) == _podaci(5)
    assert _podaci(5).tocke != _podaci(6).tocke
    assert _podaci(5).cestice[0].broj.endswith("/1")


@pytest.mark.parametrize("rbr", range(1, PROFIL.podaci.najvise_rbr + 1))
def test_zgrade_su_unutar_cestica(rbr):
    p = _podaci(rbr)
    for z, c in zip(p.zgrade, p.cestice, strict=True):
        assert all(pd.unutar(v, p.poligon(c)) for v in z.vrhovi)
    assert len(p.medje) == 7  # zajednička međa samo jednom
    for s in p.strukturne:
        assert s.udaljenost > 0


def test_neispravan_rbr():
    with pytest.raises(ValueError):
        pd.izradi(0, PROFIL.podaci)
    with pytest.raises(ValueError):
        pd.izradi(PROFIL.podaci.najvise_rbr + 1, PROFIL.podaci)


def test_cad_kut():
    assert pd.cad_kut(0) == 90
    assert pd.cad_kut(90) == 0
    assert pd.cad_kut(135) == 315


def test_profil_odbija_neispravan_toml():
    with pytest.raises(profil_modul.GreskaProfila):
        profil_modul.ucitaj(b"[vjezba]\nid = 'X'")
    with pytest.raises(profil_modul.GreskaProfila):
        profil_modul.ucitaj(b"\xff")


def test_tekst_zadatka_i_csv():
    p = _podaci()
    odjeljci = zadatak.odjeljci(p)
    sve = " ".join(o.naslov + " ".join(o.tekst) + " ".join(" ".join(r) for r in o.tablica) for o in odjeljci)
    assert p.cestice[0].broj in sve and "1_kc_medja" in sve and "10406-1" in sve
    assert pd.broj_hr(p.tocke[0].e) in sve
    csv = zadatak.koordinate_csv(p)
    assert csv.splitlines()[0] == "tocka;E;N" and len(csv.splitlines()) == 9


# --- predložak --------------------------------------------------------------------------------


def test_predlozak_sadrzi_slojeve_blokove_i_layout():
    doc = ezdxf.read(io.StringIO(predlozak.izradi().decode("cp1250")))
    assert doc.dxfversion == "AC1015"
    assert doc.header["$DWGCODEPAGE"] == "ANSI_1250"
    for s in slojevi.PREDLOZAK:
        sloj = doc.layers.get(s.ime)
        assert (sloj.dxf.color, sloj.dxf.linetype) == (s.boja, s.tip_linije)
    for s in slojevi.STUDENT:
        assert not doc.layers.has_entry(s.ime)  # te slojeve student izrađuje sam
    assert "10406-1" not in doc.linetypes and "90202-1" in doc.linetypes
    for blok, tag in (("kc", "KC_BROJ"), ("zg", "VRSTA"), ("tocke", "TOCKA"), ("10301-1", "TOCKA")):
        tagovi = [a.dxf.tag for a in doc.blocks[blok].query("ATTDEF")]
        assert tag in tagovi
        assert all(e.dxf.layer == "0" and e.dxf.color == 0 for e in doc.blocks[blok])
    kkp = doc.layouts.get(predlozak.LAYOUT)
    assert len(kkp.query("IMAGE")) == 1
    tekstovi = {tekst(t.dxf.text) for t in kkp.query("TEXT")}
    assert {"KOPIJA KATASTARSKOG PLANA", "SVEUČILIŠTE SJEVER", "[Ime i prezime]"} <= tekstovi
    assert (round(kkp.dxf_layout.dxf.paper_width), round(kkp.dxf_layout.dxf.paper_height)) == (210, 297)


def test_tipovi_linija_iz_zbirke():
    tipovi = predlozak.tipovi_linija(("10406-1", "90202-1"))
    assert tipovi["90202-1"][1] == [4.0, 3.0, -1.0]
    assert tipovi["10406-1"][1] == [1.0, 0.8, -0.2]


def test_prateci_datoteke():
    assert set(predlozak.prateci()) == {"logo_sveuciliste_sjever.jpg", "G-DGE.ctb", "1000.lin", "1000.shx", "1000.acb"}


def test_ctb_preslikava_boje():
    tablica = pregled.ctb()
    assert tablica[3] == ((0, 0, 0), 0.35)  # međe: crno 0,35 mm
    assert tablica[1][0] == (255, 0, 0)


# --- provjera -----------------------------------------------------------------------------------


@pytest.mark.parametrize("rbr", [1, RBR, 63, PROFIL.podaci.najvise_rbr])
def test_rjesenje_prolazi_bez_upozorenja(rbr):
    iz = _provjeri(_rjesenje(rbr), rbr)
    assert iz.status is Status.PROSLO, [(s.opis, s.poruke) for s in iz.stavke if s.status is not Status.PROSLO]
    assert not iz.upozorenja


def test_prazan_predlozak_ne_prolazi():
    iz = _provjeri(predlozak.izradi())
    assert iz.status is Status.NE_PROLAZI
    assert _stavka(iz, "medje").status is Status.NE_PROLAZI
    assert _stavka(iz, "ctb").status is Status.NE_PROLAZI
    assert _stavka(iz, "slojevi_predloska").status is Status.PROSLO


def test_tudi_podaci_ne_prolaze():
    iz = _provjeri(_rjesenje(RBR), rbr=RBR + 1)
    assert {"medje", "tocke", "zgrade"} <= {s.kljuc for s in iz.stavke if s.status is Status.NE_PROLAZI}


def test_poruke_ne_otkrivaju_koordinate():
    p = _podaci(RBR + 1)
    iz = _provjeri(_rjesenje(RBR), rbr=RBR + 1)
    poruke = " ".join(m for s in iz.stavke for m in s.poruke)
    assert f"{p.tocke[0].e:.2f}" not in poruke and pd.broj_hr(p.tocke[0].e) not in poruke


def test_naziv_datoteke():
    iz = _provjeri(_rjesenje(), ime="crtez.dxf")
    assert _stavka(iz, "naziv").status is Status.NE_PROLAZI


@pytest.mark.parametrize("sadrzaj, naziv, razlog", [
    (b"", NAZIV, RazlogOdbijanja.PRAZNA),
    (b"AC1032" + b"\0" * 100, "Ana_Horvat_GiG_OG_Vjezba_5.dwg", RazlogOdbijanja.NEISPRAVAN_FORMAT),
    (b"AC1032" + b"\0" * 100, NAZIV, RazlogOdbijanja.NEISPRAVAN_FORMAT),
    (b"nije dxf", NAZIV, RazlogOdbijanja.OSTECENA),
])
def test_odbijeni_ulaz(sadrzaj, naziv, razlog):
    iz = _provjeri(sadrzaj, ime=naziv)
    assert iz.odbijeno is razlog and iz.status is Status.NE_PROLAZI


def test_prevelika_datoteka():
    iz = _provjeri(b"0" * (PROFIL.pravila.najveca_mb * 1024 * 1024 + 1))
    assert iz.odbijeno is RazlogOdbijanja.PREVELIKA


def test_starija_verzija_dxf():
    doc = _doc()
    doc.dxfversion = "AC1018"
    assert "verzija" in _neprolazi(doc)


def test_zgrada_nacrtana_linijama():
    doc = _doc()
    msp = doc.modelspace()
    for pl in msp.query("LWPOLYLINE[layer=='2_zg']"):
        vrhovi = [tuple(v) for v in pl.get_points("xy")]
        for a, b in zip(vrhovi, vrhovi[1:] + vrhovi[:1]):
            msp.add_line(a, b, dxfattribs={"layer": "2_zg"})
        msp.delete_entity(pl)
    iz = _provjeri(predlozak.u_bajtove(doc))
    assert any("zatvorenu poliliniju" in m for m in _stavka(iz, "zgrade").poruke)


def test_blok_na_krivom_sloju_i_mjerilo():
    doc = _doc()
    for ref in doc.modelspace().query("INSERT[name=='tocke']"):
        ref.dxf.layer = "8_tocke_ogi"
        ref.dxf.xscale = ref.dxf.yscale = 1
    iz = _provjeri(predlozak.u_bajtove(doc))
    assert any("8_tocke" in m for m in _stavka(iz, "tocke").poruke)
    assert _stavka(iz, "mjerilo_blokova").upozorenje


def test_krivi_atribut_cestice():
    doc = _doc()
    ref = doc.modelspace().query("INSERT[name=='kc']")[0]
    ref.attribs[0].dxf.text = "1/1"
    assert "centroidi" in _neprolazi(doc)


def test_strukturna_linija_predugacka_i_na_krivoj_udaljenosti():
    doc = _doc()
    for linija in doc.modelspace().query("LINE[layer=='4_sl_12']"):
        linija.dxf.end = (linija.dxf.end[0] + 3, linija.dxf.end[1] + 3)
    iz = _provjeri(predlozak.u_bajtove(doc))
    assert _stavka(iz, "strukturne").status is Status.NE_PROLAZI


def test_strukturna_linija_produljena_samo_s_jedne_strane():
    p = _podaci()
    doc = _doc()
    s = p.strukturne[1]
    for linija in doc.modelspace().query("LINE[layer=='4_sl_11']"):
        doc.modelspace().delete_entity(linija)
    k = (s.kraj[0] - s.pocetak[0], s.kraj[1] - s.pocetak[1])
    duljina = (k[0] ** 2 + k[1] ** 2) ** 0.5
    skraceno = (s.kraj[0] - k[0] / duljina * 5, s.kraj[1] - k[1] / duljina * 5)
    doc.modelspace().add_line(s.pocetak, skraceno, dxfattribs={"layer": "4_sl_11"})
    iz = _provjeri(predlozak.u_bajtove(doc))
    assert any("dovoljno" in m for m in _stavka(iz, "strukturne").poruke)


def test_boja_objekta_nije_bylayer():
    doc = _doc()
    doc.modelspace().query("LINE[layer=='1_kc_medja']")[0].dxf.color = 1
    assert "bylayer" in _neprolazi(doc)


def test_objekt_na_sloju_0():
    doc = _doc()
    doc.modelspace().add_line((0, 0), (1, 1), dxfattribs={"layer": "0"})
    assert "nepoznati_slojevi" in _neprolazi(doc)


def test_promijenjena_boja_sloja_predloska():
    doc = _doc()
    doc.layers.get("1_kc_medja").color = 1
    assert "slojevi_predloska" in _neprolazi(doc)


def test_plot_pmp_mora_biti_bez_ispisa_i_debljine_030():
    doc = _doc()
    doc.layers.get("plot_pmp").dxf.plot = 1
    doc.layers.get("plot_pmp").dxf.lineweight = -3
    iz = _provjeri(predlozak.u_bajtove(doc))
    poruke = " ".join(_stavka(iz, "slojevi_studenta").poruke)
    assert "ispisivati" in poruke and "0.30" in poruke


def test_boja_iz_palete_kao_true_color():
    doc = _doc()
    doc.dxfversion = "AC1018"  # True Color postoji od AutoCAD-a 2004
    doc.layers.get("plot_kkp_hatch_150").rgb = (150, 150, 150)
    doc.layers.get("plot_kkp_hatch_215").rgb = (215, 215, 215)
    assert "slojevi_studenta" not in _neprolazi(doc)
    doc.layers.get("plot_kkp_hatch_215").rgb = (200, 0, 0)
    assert "slojevi_studenta" in _neprolazi(doc)


def test_bez_srafure_i_pmp():
    doc = _doc()
    for e in list(doc.modelspace().query("HATCH")) + list(doc.modelspace().query("LWPOLYLINE[layer=='plot_pmp']")):
        doc.modelspace().delete_entity(e)
    assert {"srafure", "pmp"} <= _neprolazi(doc)


def test_dvostruke_medje_su_upozorenje():
    doc = _doc()
    p = _podaci()
    doc.modelspace().add_line(p.tocka("2"), p.tocka("5"), dxfattribs={"layer": "1_kc_medja"})
    iz = _provjeri(predlozak.u_bajtove(doc))
    assert iz.status is Status.PROSLO and _stavka(iz, "dvostruke_medje").upozorenje


def test_layout_mjerilo_ctb_zaglavlje_i_zakljucavanje():
    doc = _doc()
    kkp = doc.layouts.get(predlozak.LAYOUT)
    kkp.dxf_layout.dxf.current_style_sheet = "monochrome.ctb"
    vp = next(v for v in kkp.query("VIEWPORT") if v.dxf.id != 1)
    vp.dxf.view_height *= 2  # 1:1000
    vp.dxf.flags = 0
    kkp.query("TEXT")[0].dxf.text = "[MBR]"
    iz = _provjeri(predlozak.u_bajtove(doc))
    assert {"ctb", "viewport", "zaglavlje"} <= {s.kljuc for s in iz.stavke if s.status is Status.NE_PROLAZI}
    assert _stavka(iz, "zakljucan").upozorenje


def test_viewport_sredina_relativno_na_target():
    # AutoCAD zapisuje središte pogleda u DCS-u (relativno na view_target_point).
    doc = _doc()
    vp = next(v for v in doc.layouts.get(predlozak.LAYOUT).query("VIEWPORT") if v.dxf.id != 1)
    cx, cy = vp.dxf.view_center_point[0], vp.dxf.view_center_point[1]
    vp.dxf.view_target_point = (cx - 0.7, cy + 0.5, 0)
    vp.dxf.view_center_point = (0.7, -0.5)
    assert "viewport" not in _neprolazi(doc)


def test_tekst_dekodira_unicode():
    assert tekst(r" SVEU\U+010cILI\U+0160TE ") == "SVEUČILIŠTE"


# --- pregled, materijali, skupna provjera ---------------------------------------------------------


def test_pregled_layouta():
    slika = pregled.layout_png(_doc(), dpi=40)
    assert slika.size == (round(210 * 40 / 25.4), round(297 * 40 / 25.4))
    assert pregled.pdf(slika, 40).startswith(b"%PDF")


def test_materijali(tmp_path, monkeypatch):
    monkeypatch.setattr("provjera.cad.adapteri.dwg.pretvarac", lambda: None)
    studenti = [materijali.Student(1, "Ana", "Horvat", "0123"), materijali.Student(2)]
    putanje = materijali.izradi_sve(PROFIL, tmp_path, studenti, primjer_rbr=2)
    nazivi = {p.name for p in putanje}
    assert {"GiG_OG_Vjezba_5_predlozak.dxf", "GiG_OG_Vjezba_5_Zadaca.docx", "GiG_OG_Vjezba_5_tablica_podataka.xlsx",
            "GiG_OG_Vjezba_5_predlozak.zip", "GiG_OG_Vjezba_5_rjesenje_Rbr_2.dxf"} <= nazivi
    with zipfile.ZipFile(tmp_path / "GiG_OG_Vjezba_5_predlozak.zip") as z:
        assert "GiG_OG_Vjezba_5_predlozak/G-DGE.ctb" in z.namelist()
    ws = load_workbook(tmp_path / "GiG_OG_Vjezba_5_tablica_podataka.xlsx")["Podaci"]
    assert ws.max_row == 3 and ws["B2"].value == "Horvat"
    assert ws["E2"].value == _podaci(1).cestice[0].broj


def test_skupna_provjera(tmp_path):
    (tmp_path / NAZIV).write_bytes(_rjesenje())
    (tmp_path / "Marko_Maric_GiG_OG_Vjezba_5.dxf").write_bytes(_rjesenje())
    (tmp_path / "Nepoznat_Student_GiG_OG_Vjezba_5.dxf").write_bytes(b"x")
    studenti = [skupno.Student(RBR, "Ana", "Horvat", "1"), skupno.Student(3, "Marko", "Marić", "2")]
    predaje = skupno.provjeri_mapu(tmp_path, PROFIL, studenti)
    po_imenu = {p.putanja.name: p for p in predaje}
    assert po_imenu[NAZIV].izvjestaj.status is Status.PROSLO
    assert po_imenu["Marko_Maric_GiG_OG_Vjezba_5.dxf"].izvjestaj.status is Status.NE_PROLAZI
    nepoznat = po_imenu["Nepoznat_Student_GiG_OG_Vjezba_5.dxf"].izvjestaj
    assert nepoznat.status is Status.NEPROVJERLJIVO and _stavka(nepoznat, "rbr")
    assert len(skupno.iste_datoteke(predaje)) == 1
    knjiga = load_workbook(io.BytesIO(skupno.zbirni_izvjestaj(predaje)))
    assert knjiga.sheetnames == ["Pregled", "Detalji", "Iste datoteke"]
    assert "PROŠLO" in skupno.tekst_izvjestaja(po_imenu[NAZIV])


# --- ZIP predaja i PDF ispis (nastavnik) -----------------------------------------------------------

OSOBA = ispis.PodaciStudenta("Ana", "Horvat", "0123456789")
STUDENTI = [skupno.Student(RBR, "Ana", "Horvat", "0123456789")]
OSNOVA = "Ana_Horvat_GiG_OG_Vjezba_5"


@cache
def _pdf(rbr: int = RBR, ctb: bool = True, pmp: bool = False) -> bytes:
    doc = rjesenje.izradi_dokument(_podaci(rbr), "Ana Horvat", "0123456789")
    if not ctb:  # ispis bez CTB-a: boje objekata, iste debljine
        monkey = pytest.MonkeyPatch()
        monkey.setattr(pregled, "ctb", lambda: {aci: (None, 0.25) for aci in range(1, 256)})
        monkey.setattr(slojevi, "SVI", {})
        try:
            return pregled.layout_pdf(doc)
        finally:
            monkey.undo()
    if pmp:
        doc.layers.get("plot_pmp").dxf.plot = 1
    return pregled.layout_pdf(doc)


def _neprolazi_pdf(sadrzaj: bytes, osoba=OSOBA, rbr: int = RBR) -> set[str]:
    stavke = ispis.provjeri_ispis(f"{OSNOVA}.pdf", citac_pdf.procitaj(sadrzaj), PROFIL, _podaci(rbr), osoba)
    return {s.kljuc for s in stavke if s.status is not Status.PROSLO}


def test_vektorski_ispis_rjesenja_prolazi_provjeru_pdf():
    s = citac_pdf.procitaj(_pdf())
    assert s.stranice == 1 and round(s.sirina_mm) == 210 and round(s.visina_mm) == 297
    assert "Horvat" in s.tekst and "0123456789" in s.tekst
    assert _neprolazi_pdf(_pdf()) == set()


def test_pdf_drugog_studenta_ne_prolazi_zaglavlje():
    assert "pdf_zaglavlje" in _neprolazi_pdf(_pdf(), ispis.PodaciStudenta("Marko", "Marić", "999"))
    assert "pdf_zaglavlje" in _neprolazi_pdf(_pdf(5), rbr=RBR)  # drugi detaljni list


def test_pdf_bez_ctb_ima_linije_u_boji():
    stavke = {s.kljuc: s for s in ispis.provjeri_ispis(
        f"{OSNOVA}.pdf", citac_pdf.procitaj(_pdf(ctb=False)), PROFIL, _podaci(), OSOBA)}
    assert stavke["pdf_boje"].status is Status.NE_PROLAZI
    assert "G-DGE.ctb" in " ".join(stavke["pdf_boje"].poruke)
    assert stavke["pdf_debljine"].status is not Status.PROSLO


def test_pdf_s_ispisanim_slojem_pmp():
    stavka = next(s for s in ispis.provjeri_ispis(f"{OSNOVA}.pdf", citac_pdf.procitaj(_pdf(pmp=True)),
                                                  PROFIL, _podaci(), OSOBA) if s.kljuc == "pdf_boje")
    assert any("plot_pmp" in poruka for poruka in stavka.poruke)


def test_rasterski_pdf_je_neprovjerljiv():
    slika = pregled.pdf(pregled.layout_png(_doc(), dpi=40), 40)
    stavke = {s.kljuc: s for s in ispis.provjeri_ispis(f"{OSNOVA}.pdf", citac_pdf.procitaj(slika), PROFIL,
                                                       _podaci(), OSOBA)}
    assert stavke["pdf_boje"].status is Status.NEPROVJERLJIVO
    assert stavke["pdf_zaglavlje"].status is Status.NEPROVJERLJIVO
    assert stavke["pdf_format"].status is Status.PROSLO


def test_neispravan_pdf_i_naziv():
    stavke = {s.kljuc: s for s in ispis.provjeri_ispis("ispis.pdf", citac_pdf.procitaj(b"%PDF-1.4 smece"),
                                                       PROFIL, _podaci(), OSOBA)}
    assert stavke["pdf_naziv"].status is Status.NE_PROLAZI
    assert stavke["pdf_format"].status is Status.NE_PROLAZI


def _zip(datoteke: dict[str, bytes]) -> bytes:
    izlaz = io.BytesIO()
    with zipfile.ZipFile(izlaz, "w") as z:
        for ime, sadrzaj in datoteke.items():
            z.writestr(ime, sadrzaj)
    return izlaz.getvalue()


def test_zip_predaja_prolazi(tmp_path):
    (tmp_path / f"{OSNOVA}.zip").write_bytes(materijali.predaja_zip(OSNOVA, _rjesenje(), _pdf()))
    predaja = skupno.provjeri_mapu(tmp_path, PROFIL, STUDENTI)[0]
    iz = predaja.izvjestaj
    assert iz.status is Status.PROSLO, skupno.tekst_izvjestaja(predaja)
    assert {"zip_naziv", "zip_sadrzaj", "medje", "pdf_zaglavlje", "pdf_boje"} <= {s.kljuc for s in iz.stavke}
    assert predaja.sha256_pdf


def test_zip_bez_pdf_s_dwg_i_viskom():
    sadrzaj = _zip({f"mapa/{OSNOVA}.dwg": b"AC1032", f"{OSNOVA}.dxf": _rjesenje(), "biljeske.txt": b"x",
                    "__MACOSX/._a": b""})
    iz, _, otisak_pdf = skupno.provjeri_zip("ana.zip", sadrzaj, PROFIL, STUDENTI[0], RBR)
    neprolazi = {s.kljuc for s in iz.stavke if s.status is not Status.PROSLO}
    assert {"zip_naziv", "zip_sadrzaj", "zip_visak"} <= neprolazi and otisak_pdf == ""
    assert "medje" not in neprolazi  # DXF je provjeren
    sadrzaj = _zip({f"{OSNOVA}.dwg": b"AC1032", f"{OSNOVA}.pdf": _pdf()})
    iz, _, _ = skupno.provjeri_zip(f"{OSNOVA}.zip", sadrzaj, PROFIL, STUDENTI[0], RBR)
    assert any("DWG" in p for p in _stavka(iz, "zip_sadrzaj").poruke)


def test_zip_ostecen_ili_prevelik():
    iz, _, _ = skupno.provjeri_zip(f"{OSNOVA}.zip", b"PK\x03\x04smece", PROFIL, None, RBR)
    assert iz.odbijeno is RazlogOdbijanja.OSTECENA
    velik = _zip({f"{OSNOVA}.dxf": b"0" * (3 * PROFIL.pravila.najveca_mb * 1024 * 1024 + 1)})
    iz, _, _ = skupno.provjeri_zip(f"{OSNOVA}.zip", velik, PROFIL, None, RBR)
    assert iz.odbijeno is RazlogOdbijanja.ZIP_BOMBA


def test_zip_bez_popisa_je_neprovjerljiv_a_iste_datoteke_se_otkrivaju(tmp_path):
    zip_sadrzaj = materijali.predaja_zip(OSNOVA, _rjesenje(), _pdf())
    (tmp_path / f"{OSNOVA}.zip").write_bytes(zip_sadrzaj)
    (tmp_path / "Marko_Maric_GiG_OG_Vjezba_5.zip").write_bytes(zip_sadrzaj)
    predaje = skupno.provjeri_mapu(tmp_path, PROFIL)
    assert all(p.izvjestaj.status is Status.NEPROVJERLJIVO for p in predaje)
    assert len(skupno.iste_datoteke(predaje)) == 1 and len(skupno.isti_pdf(predaje)) == 1
    ws = load_workbook(io.BytesIO(skupno.zbirni_izvjestaj(predaje)))["Iste datoteke"]
    assert {ws.cell(r, 2).value for r in range(2, ws.max_row + 1)} == {"DXF", "PDF"}


def test_materijali_daju_primjer_zip_predaje(tmp_path, monkeypatch):
    monkeypatch.setattr("provjera.cad.adapteri.dwg.pretvarac", lambda: None)
    materijali.izradi_sve(PROFIL, tmp_path, [materijali.Student(RBR, "Ana", "Horvat", "0123456789")], RBR)
    primjer = tmp_path / "rjesenje" / f"{OSNOVA}.zip"
    predaja = skupno.provjeri_datoteku(primjer, PROFIL, STUDENTI)
    assert predaja.izvjestaj.status is Status.PROSLO, skupno.tekst_izvjestaja(predaja)


# --- studentska aplikacija ---------------------------------------------------------------------------


@pytest.fixture
def aplikacija(tmp_path) -> AppTest:
    (tmp_path / "apps").mkdir()
    (tmp_path / "apps" / "student.py").write_bytes((KORIJEN / "apps" / "student.py").read_bytes())
    (tmp_path / "profili" / "cad").mkdir(parents=True)
    objavljen = PROFIL_TOML.replace(b"objavljeno = false", b"objavljeno = true")
    (tmp_path / "profili" / "cad" / "vjezba_5.toml").write_bytes(objavljen)
    at = AppTest.from_file(str(tmp_path / "apps" / "student.py"), default_timeout=60).run()
    return at.selectbox(key="vjezba").select("cad:vjezba_5").run()


def test_aplikacija_prikazuje_podatke_i_provjerava(aplikacija):
    at = aplikacija
    assert not at.exception
    at.text_input(key="rbr_unos").set_value(str(RBR))
    at = at.button[0].click().run()
    assert not at.exception
    assert poruka("cad.podaci_naslov", rbr=RBR) in [s.value for s in at.subheader]
    assert at.file_uploader[0].label == poruka("cad.oznaka")
    at.file_uploader[0].set_value((NAZIV, _rjesenje(), "application/dxf"))
    at = at.run()
    assert not at.exception
    assert [e.value for e in at.success] == [poruka("cad.spremno")]


def test_aplikacija_odbija_dwg(aplikacija):
    at = aplikacija
    at.text_input(key="rbr_unos").set_value("3")
    at = at.button[0].click().run()
    at.file_uploader[0].set_value(("Ana_Horvat_GiG_OG_Vjezba_5.dwg", b"AC1032" + b"\0" * 50, "application/acad"))
    at = at.run()
    assert [e.value for e in at.error] == [poruka("cad.ulaz.neispravan_format")]
