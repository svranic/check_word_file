"""Predložak Vježbe 5: DXF (AutoCAD 2000) sa slojevima DKP, blokovima, tipovima linija i layoutom KKP.

Predložak je isti za sve studente. Sadrži:

* slojeve DKP iz ``slojevi.PREDLOZAK`` (slojeve iz ``slojevi.STUDENT`` student izrađuje sam),
* tipove linija iz 1000.lin Zbirke kartografskih znakova (osim 10406-1, koji student učitava),
* tekstne stilove i atributne blokove prema TS za DKP i DGE (tablica 2.2): kc, zg, kb, rb_z,
  uporaba, tocke, 10301-1 i oznaku sjevera ``sjever1``,
* layout „KKP” (A4, DWG To PDF.pc3) s logom Sveučilišta Sjever, zaglavljem kopije katastarskog
  plana i viewportom koji student postavlja u mjerilo 1:500 i zaključava. CTB (G-DGE.ctb)
  student odabire sam u Page Setupu.

Logo je vanjska slika (``logo_sveuciliste_sjever.jpg``) koja mora biti u istoj mapi kao crtež.
"""

import io
from pathlib import Path

import ezdxf
from ezdxf.document import Drawing
from ezdxf.enums import TextEntityAlignment

from provjera.cad.jezgra import slojevi

RESURSI = Path(__file__).resolve().parents[1] / "resursi"
LOGO = Path(__file__).resolve().parents[2] / "powerpoint" / "resursi" / "logo_sveuciliste_sjever.jpg"
NAZIV_LOGA = "logo_sveuciliste_sjever.jpg"
LOGO_PX = (597, 526)
LAYOUT = "KKP"
STIL_USKI = "Zbirka_Arial narrow"
STIL = "Zbirka_Arial"
# Rezervirana mjesta u zaglavlju: provjera traži da nijedno ne ostane.
OZNAKE = {
    "ko": "[k.o.]", "mbr": "[MBR]", "dl": "[broj]", "ime": "[Ime i prezime]",
    "jmbag": "[JMBAG]", "datum": "[mjesec i godina]",
}
# A4 uspravno (mm) i viewport kopije plana.
PAPIR = (210.0, 297.0)
VIEWPORT_SREDISTE = (105.0, 128.0)
VIEWPORT_VELICINA = (180.0, 166.0)
# Početni pogled viewporta (student ga pomiče na svoje područje i postavlja 1:500).
POCETNI_POGLED = (487_000.0, 5_129_000.0)


def tipovi_linija(nazivi: tuple[str, ...] | None = None) -> dict[str, tuple[str, list[float]]]:
    """Jednostavni tipovi linija iz 1000.lin: naziv → (opis, [ukupno, crtica, razmak, …])."""
    tekst = (RESURSI / "1000.lin").read_text(encoding="cp1250")
    tipovi: dict[str, tuple[str, list[float]]] = {}
    naziv = opis = None
    for redak in tekst.splitlines():
        redak = redak.strip()
        if redak.startswith("*"):
            naziv, _, opis = redak[1:].partition(",")
        elif redak.startswith("A,") and naziv and "[" not in redak:
            elementi = [float(x) for x in redak[2:].split(",") if x.strip()]
            if nazivi is None or naziv in nazivi:
                tipovi[naziv] = (opis.strip(), [sum(abs(e) for e in elementi), *elementi])
            naziv = None
    return tipovi


def _stilovi(doc: Drawing) -> None:
    doc.styles.add(STIL_USKI, font="ARIALN.TTF")
    doc.styles.add(STIL, font="arial.ttf")
    doc.styles.add("k_broj", font="arial.ttf")


def _attdef(blok, tag: str, visina: float, x: float, y: float, *, stil: str = STIL_USKI,
            nevidljiv: bool = False, sredina: bool = False) -> None:
    a = blok.add_attdef(tag, (x, y), dxfattribs={"height": visina, "style": stil, "layer": "0", "color": 0})
    a.dxf.prompt = tag.lower()
    if nevidljiv:
        a.dxf.flags = 1
    if sredina:
        a.set_placement((x, y), align=TextEntityAlignment.BOTTOM_CENTER)


_OPCI = {"layer": "0", "color": 0}  # TS: blokovi na sloju 0, boja ByBlock


def _blokovi(doc: Drawing) -> None:
    kc = doc.blocks.new("kc")
    kc.add_point((0, 0), dxfattribs=_OPCI)
    _attdef(kc, "KC_BROJ", 2.0, 0, 1.29, sredina=True)
    for i, tag in enumerate(("IZVORNO_MJERILO", "PROMJENA", "NAPOMENA", "ZIS_CESTICA_ID")):
        _attdef(kc, tag, 1.5, 0, -2.56 - 3 * i, nevidljiv=True)

    zg = doc.blocks.new("zg")
    zg.add_point((0, 0), dxfattribs=_OPCI)
    _attdef(zg, "VRSTA", 1.0, 1, 1, stil=STIL)

    kb = doc.blocks.new("kb")
    _attdef(kb, "K_BROJ", 1.5, 0.4, 0, stil="k_broj")
    _attdef(kb, "S_U", 1.5, 0.4, -2.41, stil="k_broj", nevidljiv=True)
    _attdef(kb, "S_N", 1.5, 0.4, -4.82, stil="k_broj", nevidljiv=True)

    rb = doc.blocks.new("rb_z")
    _attdef(rb, "RBROJ", 1.0, 1, 0)

    uporaba = doc.blocks.new("uporaba")
    _attdef(uporaba, "KULTURA", 1.0, 1, 1, stil=STIL)
    _attdef(uporaba, "KLASA", 1.0, 1, -0.5, stil=STIL, nevidljiv=True)
    _attdef(uporaba, "ZIS_NACIN_UPORABE_ID", 1.0, 1, -2.0, stil=STIL, nevidljiv=True)

    atributi_tocke = ("VISINA", "VISINA_VODA", "NASTANAK", "VRSTA", "STABILIZACIJA", "ELABORAT",
                      "E_MJERENO", "N_MJERENO")
    tocke = doc.blocks.new("tocke")
    tocke.add_point((0, 0), dxfattribs=_OPCI)
    _attdef(tocke, "TOCKA", 1.5, 1, 1)
    for i, tag in enumerate(atributi_tocke + ("ZIS_TOCKA_ID",)):
        _attdef(tocke, tag, 1.5, 1, -1 - 2 * i, nevidljiv=True)

    # 10301-1 stalna dopunska točka (Zbirka): kružić promjera 2 mm (u 1:1000) s točkom.
    ogi = doc.blocks.new("10301-1")
    ogi.add_circle((0, 0), 1.0, dxfattribs=_OPCI)
    ogi.add_point((0, 0), dxfattribs=_OPCI)
    _attdef(ogi, "TOCKA", 2.0, 1, 1)
    for i, tag in enumerate(atributi_tocke):
        _attdef(ogi, tag, 2.0, 1, -1.5 - 2.5 * i, nevidljiv=True)

    # Oznaka sjevera za layout (mm na papiru).
    sjever = doc.blocks.new("sjever1")
    sjever.add_line((0, -7), (0, 7), dxfattribs=_OPCI)
    sjever.add_line((-7, 0), (7, 0), dxfattribs=_OPCI)
    sjever.add_solid([(0, 7), (-1.2, 1.2), (0, 2.2)], dxfattribs=_OPCI)
    sjever.add_lwpolyline([(0, 7), (1.2, 1.2), (0, 2.2)], dxfattribs=_OPCI)
    for slovo, (x, y) in {"N": (0, 8.2), "S": (0, -9.8), "E": (8.0, -0.75), "W": (-8.0, -0.75)}.items():
        t = sjever.add_text(slovo, height=1.5, dxfattribs={**_OPCI, "style": STIL_USKI})
        t.set_placement((x, y), align=TextEntityAlignment.BOTTOM_CENTER)


def _slojevi(doc: Drawing) -> None:
    opis_tipova = tipovi_linija(slojevi.TIPOVI_PREDLOSKA)
    for naziv, (opis, uzorak) in opis_tipova.items():
        doc.linetypes.add(naziv, pattern=uzorak, description=opis)
    for s in slojevi.PREDLOZAK:
        doc.layers.add(s.ime, color=s.boja, linetype=s.tip_linije)
    doc.layers.get("0").color = 7
    defpoints = doc.layers.get("Defpoints") if doc.layers.has_entry("Defpoints") else doc.layers.add("Defpoints")
    defpoints.dxf.plot = 0


def _tekst(prostor, tekst: str, x: float, y: float, visina: float = 2.5, *, stil: str = STIL_USKI,
           poravnanje: TextEntityAlignment = TextEntityAlignment.BOTTOM_LEFT):
    t = prostor.add_text(tekst, height=visina, dxfattribs={"layer": "plot_opis", "style": stil})
    t.set_placement((x, y), align=poravnanje)
    return t


def _layout(doc: Drawing) -> None:
    doc.layouts.rename("Layout1", LAYOUT)
    ps = doc.layouts.get(LAYOUT)
    ps.page_setup(size=PAPIR, margins=(0, 0, 0, 0), units="mm",
                  name="ISO_full_bleed_A4_(210.00_x_297.00_MM)", device="DWG To PDF.pc3")
    ps.dxf_layout.dxf.current_style_sheet = ""  # student odabire G-DGE.ctb (Page Setup)
    w, h = PAPIR
    okvir = {"layer": "plot_opis"}
    ps.add_lwpolyline([(10, 10), (w - 10, 10), (w - 10, h - 10), (10, h - 10)], close=True, dxfattribs=okvir)
    ps.add_line((10, 247), (w - 10, 247), dxfattribs=okvir)
    ps.add_line((10, 38), (w - 10, 38), dxfattribs=okvir)

    # Zaglavlje: logo i naziv ustanove.
    definicija = doc.add_image_def(NAZIV_LOGA, size_in_pixel=LOGO_PX)
    sirina_loga = 30.0
    ps.add_image(definicija, insert=(14, 251), size_in_units=(sirina_loga, sirina_loga * LOGO_PX[1] / LOGO_PX[0]),
                 dxfattribs={"layer": "plot_opis"})
    _tekst(ps, "SVEUČILIŠTE SJEVER", 48, 276, 4.5, stil=STIL)
    _tekst(ps, "Odjel za geodeziju i geomatiku", 48, 270)
    _tekst(ps, "Osnove geoinformatike – Vježba 5", 48, 265)

    _tekst(ps, "Katastarska općina:", 166, 276, poravnanje=TextEntityAlignment.BOTTOM_RIGHT)
    _tekst(ps, "MBR:", 166, 271, poravnanje=TextEntityAlignment.BOTTOM_RIGHT)
    _tekst(ps, "Detaljni list:", 166, 266, poravnanje=TextEntityAlignment.BOTTOM_RIGHT)
    _tekst(ps, OZNAKE["ko"], 168, 276)
    _tekst(ps, OZNAKE["mbr"], 168, 271)
    _tekst(ps, OZNAKE["dl"], 168, 266)

    _tekst(ps, "KOPIJA KATASTARSKOG PLANA", w / 2, 236, 5.0, poravnanje=TextEntityAlignment.BOTTOM_CENTER)
    _tekst(ps, "- stanje prije promjene -", w / 2, 231, poravnanje=TextEntityAlignment.BOTTOM_CENTER)
    _tekst(ps, "Mjerilo 1:500", w / 2, 222, poravnanje=TextEntityAlignment.BOTTOM_CENTER)
    _tekst(ps, "Izvorno mjerilo 1:1000", w / 2, 217.5, poravnanje=TextEntityAlignment.BOTTOM_CENTER)

    ps.add_blockref("sjever1", (185, 225), dxfattribs={"layer": "plot_opis"})

    _tekst(ps, "Izradio/la:", 14, 30)
    _tekst(ps, OZNAKE["ime"], 14, 25.5)
    _tekst(ps, "JMBAG: " + OZNAKE["jmbag"], 14, 21)
    _tekst(ps, "Varaždin, " + OZNAKE["datum"], 14, 16.5)
    _tekst(ps, "Prikaz je izrađen za potrebe nastave i nema pravni učinak.", w - 14, 16.5, 2.0,
           poravnanje=TextEntityAlignment.BOTTOM_RIGHT)

    vp = ps.add_viewport(center=VIEWPORT_SREDISTE, size=VIEWPORT_VELICINA, view_center_point=POCETNI_POGLED,
                         view_height=VIEWPORT_VELICINA[1])  # 1:1000 dok ga student ne postavi
    vp.dxf.layer = "Defpoints"


def izradi_dokument() -> Drawing:
    doc = ezdxf.new("R2000", setup=False, units=6)  # 6 = metri
    # Srednjoeuropska kodna stranica: č, ć, đ, š, ž u tekstu bez \U+ zapisa.
    doc.header["$DWGCODEPAGE"] = "ANSI_1250"
    doc.encoding = "cp1250"
    doc.header["$MEASUREMENT"] = 1
    doc.header["$LUNITS"] = 2
    doc.header["$LUPREC"] = 2
    doc.header["$AUPREC"] = 4
    doc.header["$PDMODE"] = 0
    doc.header["$LTSCALE"] = 0.5  # uzorci 1000.lin (mm u 1:1000) za ispis u 1:500
    doc.header["$PSLTSCALE"] = 0
    doc.header["$LWDISPLAY"] = 1
    doc.header["$INSUNITS"] = 6
    _stilovi(doc)
    _slojevi(doc)
    _blokovi(doc)
    _layout(doc)
    doc.header["$CLAYER"] = "0"
    return doc


def u_bajtove(doc: Drawing) -> bytes:
    tok = io.StringIO()
    doc.write(tok)
    # Znakovi izvan kodne stranice (č, ć, đ) zapisuju se kao \U+XXXX, kako ih čita AutoCAD.
    return tok.getvalue().encode(doc.output_encoding, errors="dxfreplace")


def izradi() -> bytes:
    """Predložak kao DXF (AutoCAD 2000)."""
    return u_bajtove(izradi_dokument())


def prateci() -> dict[str, bytes]:
    """Datoteke koje idu uz predložak: logo, CTB, tipovi linija i paleta boja Zbirke."""
    return {
        NAZIV_LOGA: LOGO.read_bytes(),
        "G-DGE.ctb": (RESURSI / "G-DGE.ctb").read_bytes(),
        "1000.lin": (RESURSI / "1000.lin").read_bytes(),
        "1000.shx": (RESURSI / "1000.shx").read_bytes(),
        "1000.acb": (RESURSI / "1000.acb").read_bytes(),
    }
