"""Pregled crteža kao slika (PNG/PDF) bez AutoCAD-a: layout „KKP” ispisan prema G-DGE.ctb i model na zaslonu.

Služi za slike u zadaći i prezentaciji te za nastavnički pregled rješenja. Ispis oponaša
AutoCAD: boje i debljine linija uzimaju se iz CTB tablice prema ACI boji sloja, slojevi s
isključenim ispisom (plot_pmp, Defpoints) se ne crtaju, a ispune iz palete boja (True Color)
ispisuju se u svojoj boji. Prikaz zaslona koristi boje slojeva na tamnoj podlozi modela.
"""

import io
import logging
import math
import re
import zlib
from dataclasses import dataclass
from functools import cache
from pathlib import Path

from ezdxf.colors import aci2rgb
from ezdxf.document import Drawing
from ezdxf.enums import TextEntityAlignment
from PIL import Image, ImageDraw, ImageFont

from provjera.cad.adapteri import predlozak
from provjera.cad.jezgra import slojevi

FONTOVI = Path("C:/Windows/Fonts")
POZADINA_MODELA = (33, 40, 48)
_VISINA_VERZALA = 0.716  # visina velikog slova u odnosu na veličinu fonta (Arial)


@cache
def ctb() -> dict[int, tuple[tuple[int, int, int] | None, float]]:
    """ACI → (boja ispisa ili None = boja objekta, debljina linije u mm) iz G-DGE.ctb."""
    sirovo = (predlozak.RESURSI / "G-DGE.ctb").read_bytes()
    tekst = zlib.decompress(sirovo[60:]).decode("latin1")
    tablica = re.search(r"custom_lineweight_table\{(.*?)\n\}", tekst, re.S)
    debljine = {int(k): float(v) for k, v in re.findall(r"\s(\d+)=([\d.]+)", tablica.group(1))}
    stilovi = tekst[tekst.index("plot_style{"):]
    izlaz = {}
    for broj, tijelo in re.findall(r"\n (\d+)\{\n(.*?)\n \}", stilovi, re.S):
        polja = dict(re.findall(r"\s+(\w+)=(.*)", tijelo))
        boja = int(polja["color"]) & 0xFFFFFFFF
        rgb = None if boja == 0xFFFFFFFF or boja >> 24 != 0xC3 else ((boja >> 16) & 255, (boja >> 8) & 255, boja & 255)
        izlaz[int(broj) + 1] = (rgb, debljine.get(int(polja["lineweight"]), 0.25))
    return izlaz


@cache
def _font(px: int, uski: bool) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    for ime in (("ARIALN.TTF", "arialn.ttf") if uski else ()) + ("arial.ttf", "DejaVuSans.ttf"):
        for putanja in (FONTOVI / ime, Path(ime)):
            try:
                return ImageFont.truetype(str(putanja), max(px, 6))
            except OSError:
                continue
    return ImageFont.load_default()


@dataclass
class _Platno:
    slika: Image.Image
    crtaj: ImageDraw.ImageDraw
    pretvori: object  # (x, y) crteža → (px, py)
    px_mm: float  # pikseli po mm papira (za debljine linija)
    po_jedinici: float  # pikseli po jedinici crteža (za visinu teksta)


def _boja_sloja(doc: Drawing, e, ispis: bool) -> tuple[tuple[int, int, int], float, bool]:
    """Boja, debljina (mm) i treba li objekt crtati (ispis sloja)."""
    sloj = doc.layers.get(e.dxf.layer) if doc.layers.has_entry(e.dxf.layer) else None
    if sloj is not None and ispis and (not sloj.dxf.plot or e.dxf.layer.lower() == "defpoints"):
        return (0, 0, 0), 0, False
    aci = e.dxf.get("color", 256)
    if aci in (0, 256):
        aci = abs(sloj.dxf.color) if sloj is not None else 7
    definicija = slojevi.SVI.get(e.dxf.layer)
    prava = definicija.rgb if definicija is not None and definicija.rgb else None
    if not ispis:
        if prava:
            return prava, 0.25, True
        rgb = aci2rgb(aci)
        return ((255, 255, 255) if aci == 7 else (rgb.r, rgb.g, rgb.b)), 0.25, True
    boja, debljina = ctb().get(aci, ((0, 0, 0), 0.25))
    if prava:  # True Color / Color Book: ispisuje se u svojoj boji
        boja = prava
    if boja is None:
        rgb = aci2rgb(aci)
        boja = (rgb.r, rgb.g, rgb.b)
    return boja, debljina, True


def _sidro(e) -> tuple[str, tuple[float, float]]:
    poravnanje, tocka, _ = e.get_placement() if hasattr(e, "get_placement") else (None, e.dxf.insert, None)
    vodoravno = {TextEntityAlignment.BOTTOM_CENTER: "m", TextEntityAlignment.MIDDLE_CENTER: "m",
                 TextEntityAlignment.CENTER: "m", TextEntityAlignment.TOP_CENTER: "m",
                 TextEntityAlignment.BOTTOM_RIGHT: "r", TextEntityAlignment.RIGHT: "r",
                 TextEntityAlignment.MIDDLE_RIGHT: "r", TextEntityAlignment.TOP_RIGHT: "r"}.get(poravnanje, "l")
    okomito = {TextEntityAlignment.MIDDLE_CENTER: "m", TextEntityAlignment.MIDDLE_LEFT: "m",
               TextEntityAlignment.MIDDLE_RIGHT: "m", TextEntityAlignment.TOP_LEFT: "t",
               TextEntityAlignment.TOP_CENTER: "t", TextEntityAlignment.TOP_RIGHT: "t"}.get(poravnanje, "s")
    return vodoravno + okomito, (float(tocka[0]), float(tocka[1]))


def _tekst(p: _Platno, e, boja) -> None:
    from provjera.cad.jezgra.provjera import tekst as dekodiraj

    sadrzaj = dekodiraj(e.dxf.text)
    if not sadrzaj:
        return
    sidro, tocka = _sidro(e)
    visina = float(e.dxf.height) * p.po_jedinici
    if visina < 3:
        return
    font = _font(round(visina / _VISINA_VERZALA), "narrow" in e.dxf.get("style", "").lower())
    x, y = p.pretvori(tocka)
    kut = float(e.dxf.get("rotation", 0))
    if abs(kut) < 0.01:
        p.crtaj.text((x, y), sadrzaj, fill=boja, font=font, anchor=sidro)
        return
    okvir = p.crtaj.textbbox((0, 0), sadrzaj, font=font, anchor="ls")
    sloj = Image.new("RGBA", (okvir[2] - okvir[0] + 4, okvir[3] - okvir[1] + 4), (0, 0, 0, 0))
    ImageDraw.Draw(sloj).text((2 - okvir[0], 2 - okvir[1]), sadrzaj, fill=boja, font=font, anchor="ls")
    okrenut = sloj.rotate(kut, expand=True, resample=Image.BICUBIC)
    p.slika.paste(okrenut, (round(x - okrenut.width / 2), round(y - okrenut.height / 2)), okrenut)


def _crtaj(doc: Drawing, p: _Platno, entiteti, ispis: bool) -> None:
    # Šrafure ispod linija (kao HPDRAWORDER „Send behind boundary”).
    for e in sorted(entiteti, key=lambda e: e.dxftype() != "HATCH"):
        vrsta = e.dxftype()
        if vrsta in ("VIEWPORT", "IMAGE", "ATTDEF"):
            continue
        boja, debljina, vidljivo = _boja_sloja(doc, e, ispis)
        if not vidljivo:
            continue
        sirina = max(1, round(debljina * p.px_mm)) if ispis else 1
        if vrsta == "LINE":
            p.crtaj.line([p.pretvori(e.dxf.start), p.pretvori(e.dxf.end)], fill=boja, width=sirina)
        elif vrsta == "LWPOLYLINE":
            tocke = [p.pretvori(t) for t in e.get_points("xy")]
            if e.closed:
                tocke.append(tocke[0])
            p.crtaj.line(tocke, fill=boja, width=sirina, joint="curve")
        elif vrsta == "CIRCLE":
            x, y = p.pretvori(e.dxf.center)
            r = float(e.dxf.radius) * p.po_jedinici
            p.crtaj.ellipse([x - r, y - r, x + r, y + r], outline=boja, width=sirina)
        elif vrsta == "SOLID":
            tocke = [p.pretvori(e.dxf.get(f"vtx{i}")) for i in range(3)]
            p.crtaj.polygon(tocke, fill=boja)
        elif vrsta == "POINT":
            x, y = p.pretvori(e.dxf.location)
            r = max(1.5, 0.25 * p.px_mm)
            p.crtaj.ellipse([x - r, y - r, x + r, y + r], fill=boja)
        elif vrsta == "HATCH":
            for put in e.paths:
                if hasattr(put, "vertices"):
                    p.crtaj.polygon([p.pretvori(v) for v in put.vertices], fill=boja)
        elif vrsta in ("TEXT", "ATTRIB"):
            if vrsta == "ATTRIB" and e.is_invisible:
                continue
            _tekst(p, e, boja)
        elif vrsta == "INSERT":
            _crtaj(doc, p, e.virtual_entities(), ispis)
            for atribut in e.attribs:
                if not atribut.is_invisible:
                    boja_a, _, vid = _boja_sloja(doc, atribut, ispis)
                    if vid:
                        _tekst(p, atribut, boja_a)


def layout_png(doc: Drawing, dpi: int = 150, ime: str = predlozak.LAYOUT) -> Image.Image:
    """Layout ispisan na papir prema CTB-u (A4, bijela podloga)."""
    ps = doc.layouts.get(ime)
    w_mm = ps.dxf_layout.dxf.paper_width or predlozak.PAPIR[0]
    h_mm = ps.dxf_layout.dxf.paper_height or predlozak.PAPIR[1]
    px_mm = dpi / 25.4
    slika = Image.new("RGB", (round(w_mm * px_mm), round(h_mm * px_mm)), "white")

    for vp in ps.query("VIEWPORT"):
        if vp.dxf.get("id", 0) == 1 or vp.dxf.status == 1:
            continue
        cx, cy = vp.dxf.center[0], vp.dxf.center[1]
        vw, vh = vp.dxf.width, vp.dxf.height
        mjerilo = vh / vp.dxf.view_height  # mm papira po metru
        vcx, vcy = vp.dxf.view_center_point[0], vp.dxf.view_center_point[1]
        okvir = (round((cx - vw / 2) * px_mm), round((h_mm - cy - vh / 2) * px_mm),
                 round((cx + vw / 2) * px_mm), round((h_mm - cy + vh / 2) * px_mm))
        isjecak = Image.new("RGB", (okvir[2] - okvir[0], okvir[3] - okvir[1]), "white")

        def u_isjecak(t, vcx=vcx, vcy=vcy, mjerilo=mjerilo, vw=vw, vh=vh):
            return ((float(t[0]) - vcx) * mjerilo * px_mm + vw / 2 * px_mm,
                    vh / 2 * px_mm - (float(t[1]) - vcy) * mjerilo * px_mm)

        platno = _Platno(isjecak, ImageDraw.Draw(isjecak), u_isjecak, px_mm, mjerilo * px_mm)
        _crtaj(doc, platno, doc.modelspace(), ispis=True)
        slika.paste(isjecak, okvir[:2])

    def u_papir(t):
        return (float(t[0]) * px_mm, (h_mm - float(t[1])) * px_mm)

    platno = _Platno(slika, ImageDraw.Draw(slika), u_papir, px_mm, px_mm)
    for img in ps.query("IMAGE"):
        x, y = img.dxf.insert[0], img.dxf.insert[1]
        u, v = img.dxf.u_pixel, img.dxf.v_pixel
        sirina = math.hypot(u[0], u[1]) * img.dxf.image_size[0]
        visina = math.hypot(v[0], v[1]) * img.dxf.image_size[1]
        with Image.open(predlozak.LOGO) as logo:
            logo = logo.convert("RGB").resize((round(sirina * px_mm), round(visina * px_mm)), Image.LANCZOS)
        slika.paste(logo, (round(x * px_mm), round((h_mm - y - visina) * px_mm)))
    _crtaj(doc, platno, ps, ispis=True)
    return slika


def model_png(doc: Drawing, sredina: tuple[float, float], sirina_m: float, visina_m: float,
              px_m: float = 12.0, *, ispis: bool = False, slojevi_prikaza: set[str] | None = None) -> Image.Image:
    """Isječak modela: zaslon (tamna podloga, boje slojeva) ili ispis (bijela podloga, CTB)."""
    w, h = round(sirina_m * px_m), round(visina_m * px_m)
    slika = Image.new("RGB", (w, h), "white" if ispis else POZADINA_MODELA)

    def pretvori(t):
        return ((float(t[0]) - sredina[0]) * px_m + w / 2, h / 2 - (float(t[1]) - sredina[1]) * px_m)

    entiteti = [e for e in doc.modelspace() if slojevi_prikaza is None or e.dxf.layer in slojevi_prikaza]
    platno = _Platno(slika, ImageDraw.Draw(slika), pretvori, px_m / 2, px_m)
    _crtaj(doc, platno, entiteti, ispis)
    return slika


def png(slika: Image.Image) -> bytes:
    izlaz = io.BytesIO()
    slika.save(izlaz, "PNG", optimize=True)
    return izlaz.getvalue()


def pdf(slika: Image.Image, dpi: int) -> bytes:
    izlaz = io.BytesIO()
    slika.save(izlaz, "PDF", resolution=dpi)
    return izlaz.getvalue()


# --- vektorski ispis (PDF kao iz DWG To PDF) -----------------------------------------------

_FONTOVI_PROJEKTA = Path(__file__).resolve().parents[2] / "word" / "resursi" / "fontovi"
_PT_PO_MM = 72 / 25.4


def _pdf_font(pdf, uski: bool) -> str:
    """Registrira TrueType font (Arial Narrow / Arial, inače DejaVu Sans) i vraća njegovo ime."""
    kandidati = ((("ARIALN.TTF", "arialn.ttf") if uski else ()) + ("arial.ttf",))
    for ime in kandidati:
        putanja = FONTOVI / ime
        if putanja.is_file():
            kljuc = "uski" if uski else "obicni"
            if kljuc not in pdf.fonts:
                pdf.add_font(kljuc, fname=str(putanja))
            return kljuc
    if "dejavu" not in pdf.fonts:
        pdf.add_font("dejavu", fname=str(_FONTOVI_PROJEKTA / "DejaVuSans.ttf"))
    return "dejavu"


def _vektor_tekst(pdf, e, boja, pretvori, po_jedinici: float) -> None:
    from provjera.cad.jezgra.provjera import tekst as dekodiraj

    sadrzaj = dekodiraj(e.dxf.text)
    visina = float(e.dxf.height) * po_jedinici  # visina velikog slova u mm papira
    if not sadrzaj or visina < 0.3:
        return
    pdf.set_font(_pdf_font(pdf, "narrow" in e.dxf.get("style", "").lower()), size=visina / _VISINA_VERZALA * _PT_PO_MM)
    pdf.set_text_color(*boja)
    sidro, tocka = _sidro(e)
    x, y = pretvori(tocka)
    sirina = pdf.get_string_width(sadrzaj)
    dx = {"l": 0.0, "m": -sirina / 2, "r": -sirina}[sidro[0]]
    dy = {"s": 0.0, "m": visina / 2, "t": visina}[sidro[1]]
    with pdf.rotation(float(e.dxf.get("rotation", 0)), x, y):
        pdf.text(x + dx, y + dy, sadrzaj)


def _crtaj_vektor(doc: Drawing, pdf, entiteti, pretvori, po_jedinici: float) -> None:
    for e in sorted(entiteti, key=lambda e: e.dxftype() != "HATCH"):
        vrsta = e.dxftype()
        if vrsta in ("VIEWPORT", "IMAGE", "ATTDEF"):
            continue
        boja, debljina, vidljivo = _boja_sloja(doc, e, ispis=True)
        if not vidljivo:
            continue
        pdf.set_draw_color(*boja)
        pdf.set_fill_color(*boja)
        pdf.set_line_width(debljina)
        if vrsta == "LINE":
            pdf.line(*pretvori(e.dxf.start), *pretvori(e.dxf.end))
        elif vrsta == "LWPOLYLINE":
            pdf.polyline([pretvori(t) for t in e.get_points("xy")], polygon=e.closed, style="D")
        elif vrsta == "CIRCLE":
            x, y = pretvori(e.dxf.center)
            pdf.circle(x, y, float(e.dxf.radius) * po_jedinici, style="D")
        elif vrsta == "SOLID":
            pdf.polygon([pretvori(e.dxf.get(f"vtx{i}")) for i in range(3)], style="F")
        elif vrsta == "POINT":
            x, y = pretvori(e.dxf.location)
            pdf.circle(x, y, 0.25, style="F")
        elif vrsta == "HATCH":
            for put in e.paths:
                if hasattr(put, "vertices"):
                    pdf.polygon([pretvori(v) for v in put.vertices], style="F")
        elif vrsta in ("TEXT", "ATTRIB"):
            if not (vrsta == "ATTRIB" and e.is_invisible):
                _vektor_tekst(pdf, e, boja, pretvori, po_jedinici)
        elif vrsta == "INSERT":
            _crtaj_vektor(doc, pdf, e.virtual_entities(), pretvori, po_jedinici)
            for atribut in e.attribs:
                if not atribut.is_invisible:
                    boja_a, _, vid = _boja_sloja(doc, atribut, ispis=True)
                    if vid:
                        _vektor_tekst(pdf, atribut, boja_a, pretvori, po_jedinici)


def layout_pdf(doc: Drawing, ime: str = predlozak.LAYOUT) -> bytes:
    """Layout ispisan u vektorski PDF prema CTB-u: linije, ispune i tekst kao u DWG To PDF."""
    from fpdf import FPDF

    logging.getLogger("fontTools").setLevel(logging.ERROR)  # „TSIV NOT subset” iz Windows fontova
    ps = doc.layouts.get(ime)
    w_mm = ps.dxf_layout.dxf.paper_width or predlozak.PAPIR[0]
    h_mm = ps.dxf_layout.dxf.paper_height or predlozak.PAPIR[1]
    pdf = FPDF(unit="mm", format=(w_mm, h_mm))
    pdf.set_auto_page_break(False)
    pdf.set_margins(0, 0)
    pdf.set_creator("provjera.cad (pregled ispisa)")
    pdf.add_page()

    for vp in ps.query("VIEWPORT"):
        if vp.dxf.get("id", 0) == 1 or vp.dxf.status == 1:
            continue
        cx, cy = vp.dxf.center[0], vp.dxf.center[1]
        vw, vh = vp.dxf.width, vp.dxf.height
        mjerilo = vh / vp.dxf.view_height  # mm papira po jedinici crteža
        vcx, vcy = vp.dxf.view_center_point[0], vp.dxf.view_center_point[1]

        def u_viewport(t, cx=cx, cy=cy, vcx=vcx, vcy=vcy, mjerilo=mjerilo):
            return cx + (float(t[0]) - vcx) * mjerilo, h_mm - (cy + (float(t[1]) - vcy) * mjerilo)

        with pdf.rect_clip(cx - vw / 2, h_mm - cy - vh / 2, vw, vh):
            _crtaj_vektor(doc, pdf, doc.modelspace(), u_viewport, mjerilo)

    for img in ps.query("IMAGE"):
        u, v = img.dxf.u_pixel, img.dxf.v_pixel
        sirina = math.hypot(u[0], u[1]) * img.dxf.image_size[0]
        visina = math.hypot(v[0], v[1]) * img.dxf.image_size[1]
        pdf.image(str(predlozak.LOGO), img.dxf.insert[0], h_mm - img.dxf.insert[1] - visina, sirina, visina)

    _crtaj_vektor(doc, pdf, ps, lambda t: (float(t[0]), h_mm - float(t[1])), 1.0)
    return bytes(pdf.output())
