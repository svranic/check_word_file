"""Nastavničko rješenje Vježbe 5: predložak ispunjen prema osobnim podacima jednog Rbr.

Rješenje radi ono što student radi u AutoCAD-u: izrađuje svoje slojeve (4_sl_11, 4_sl_12,
plot_pmp, plot_kkp_hatch_150/215), crta međe, zgrade, strukturne linije i PMP, umeće blokove
s atributima (mjerilo bloka 0,5 za 1:500), šrafira zgrade, postavlja viewport na 1:500,
zaključava ga, ispunjava zaglavlje i u Page Setupu odabire G-DGE.ctb. Služi kao primjer i
kao ispravna predaja u testovima provjere.
"""

from ezdxf.document import Drawing

from provjera.cad.adapteri import predlozak
from provjera.cad.jezgra import slojevi
from provjera.cad.jezgra.podaci import OsobniPodaci, Tocka

MJERILO_BLOKA = 0.5  # blokovi su definirani za 1:1000; u 1:500 umeću se s mjerilom 0,5


def dodaj_slojeve_studenta(doc: Drawing) -> None:
    opis, uzorak = predlozak.tipovi_linija(("10406-1",))["10406-1"]
    if "10406-1" not in doc.linetypes:
        doc.linetypes.add("10406-1", pattern=uzorak, description=opis)
    for s in slojevi.STUDENT:
        # Boja iz palete (1000-2, 1000-3) u AutoCAD 2000 DXF-u postaje najbliži ACI (252, 254),
        # kao kad student spremi crtež kao AutoCAD 2000 DXF.
        sloj = doc.layers.add(s.ime, color=s.boja, linetype=s.tip_linije)
        if s.debljina is not None:
            sloj.dxf.lineweight = s.debljina
        sloj.dxf.plot = 1 if s.ispis else 0


def _umetni(msp, blok: str, sloj: str, tocka: Tocka, atributi: dict[str, str]) -> None:
    ref = msp.add_blockref(blok, tocka, dxfattribs={"layer": sloj, "xscale": MJERILO_BLOKA,
                                                     "yscale": MJERILO_BLOKA})
    ref.add_auto_attribs(atributi)


def _teziste(vrhovi: tuple[Tocka, ...]) -> Tocka:
    return (sum(v[0] for v in vrhovi) / len(vrhovi), sum(v[1] for v in vrhovi) / len(vrhovi))


def nacrtaj(doc: Drawing, podaci: OsobniPodaci) -> None:
    msp = doc.modelspace()
    dodaj_slojeve_studenta(doc)
    for a, b in podaci.medje:
        msp.add_line(podaci.tocka(a), podaci.tocka(b), dxfattribs={"layer": "1_kc_medja"})
    for t in podaci.tocke:
        _umetni(msp, slojevi.BLOK_TOCKE, "8_tocke", t.tocka, {slojevi.ATR_TOCKE: t.broj})
    for t in podaci.osnova:
        _umetni(msp, slojevi.BLOK_OSNOVE, "8_tocke_ogi", t.tocka, {slojevi.ATR_OSNOVE: t.broj})
    for c in podaci.cestice:
        _umetni(msp, slojevi.BLOK_CESTICE, "1_kc_broj", _teziste(podaci.poligon(c)),
                {slojevi.ATR_CESTICE: c.broj})
    for z in podaci.zgrade:
        msp.add_lwpolyline(z.vrhovi, close=True, dxfattribs={"layer": "2_zg"})
        srafura = msp.add_hatch(color=256, dxfattribs={"layer": z.sloj_srafure})
        srafura.paths.add_polyline_path(z.vrhovi, is_closed=True)
        _umetni(msp, slojevi.BLOK_ZGRADE, "2_zg_broj", _teziste(z.vrhovi), {slojevi.ATR_ZGRADE: str(z.vrsta)})
    for s in podaci.strukturne:
        msp.add_line(s.pocetak, s.kraj, dxfattribs={"layer": s.sloj})
    msp.add_lwpolyline(podaci.obod, close=True, dxfattribs={"layer": "plot_pmp"})


def postavi_layout(doc: Drawing, podaci: OsobniPodaci, ime: str, jmbag: str, datum: str) -> None:
    ps = doc.layouts.get(predlozak.LAYOUT)
    ps.dxf_layout.dxf.current_style_sheet = "G-DGE.ctb"
    zamjene = {
        predlozak.OZNAKE["ko"]: podaci.katastarska_opcina,
        predlozak.OZNAKE["mbr"]: podaci.mbr,
        predlozak.OZNAKE["dl"]: podaci.detaljni_list,
        predlozak.OZNAKE["ime"]: ime,
        "JMBAG: " + predlozak.OZNAKE["jmbag"]: f"JMBAG: {jmbag}",
        "Varaždin, " + predlozak.OZNAKE["datum"]: f"Varaždin, {datum}",
    }
    for tekst in ps.query("TEXT"):
        if tekst.dxf.text in zamjene:
            tekst.dxf.text = zamjene[tekst.dxf.text]
    tocke = [t.tocka for t in podaci.tocke + podaci.osnova]
    sredina = ((min(t[0] for t in tocke) + max(t[0] for t in tocke)) / 2,
               (min(t[1] for t in tocke) + max(t[1] for t in tocke)) / 2)
    for vp in ps.query("VIEWPORT"):
        if vp.dxf.id == 1:
            continue
        vp.dxf.view_center_point = sredina
        vp.dxf.view_height = vp.dxf.height * podaci.mjerilo / 1000  # mm papira → m u modelu
        vp.dxf.flags = vp.dxf.flags | 16384  # zaključan prikaz (Display Locked)


def izradi_dokument(podaci: OsobniPodaci, ime: str = "Ana Horvat", jmbag: str = "0123456789",
                    datum: str = "prosinac 2026.") -> Drawing:
    doc = predlozak.izradi_dokument()
    nacrtaj(doc, podaci)
    postavi_layout(doc, podaci, ime, jmbag, datum)
    return doc


def izradi(podaci: OsobniPodaci, **kwargs) -> bytes:
    return predlozak.u_bajtove(izradi_dokument(podaci, **kwargs))
