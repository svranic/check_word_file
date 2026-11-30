"""Geodetske sheme kao nativni PowerPoint oblici (točke, linije, kutni lukovi, formule, tablice).

Crta se u koordinatama modela: ``Platno`` preslikava geodetski sustav (E desno, N gore)
na pravokutnik slajda u jednakom mjerilu po obje osi. Smjerni kutovi se zadaju
geodetski: od sjevera (+N) u smjeru kazaljke na satu, u stupnjevima.
"""

from __future__ import annotations

import math
from collections.abc import Sequence
from dataclasses import dataclass

from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE, MSO_THEME_COLOR
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls
from pptx.slide import Slide
from pptx.util import Emu, Inches, Pt

T = MSO_THEME_COLOR
NS = nsdecls("a")
EMU = 914400
FONT_FORMULE = "Cambria Math"


def _boja(oblik_boje, boja) -> None:
    if isinstance(boja, RGBColor):
        oblik_boje.rgb = boja
    else:
        oblik_boje.theme_color = boja


@dataclass
class Platno:
    """Pravokutnik slajda (inči) u koji se smješta model ``[e0, e1] × [n0, n1]``."""

    slajd: Slide
    x: float
    y: float
    w: float
    h: float
    e0: float
    e1: float
    n0: float
    n1: float
    # False: svaka os ima svoje mjerilo (grafovi); kutovi se tada ne čuvaju.
    jednako: bool = True

    def __post_init__(self) -> None:
        self.mj = min(self.w / (self.e1 - self.e0), self.h / (self.n1 - self.n0))
        self.mjx = self.mj if self.jednako else self.w / (self.e1 - self.e0)
        self.mjy = self.mj if self.jednako else self.h / (self.n1 - self.n0)
        # Model se centrira u pravokutniku.
        self.dx = self.x + (self.w - (self.e1 - self.e0) * self.mjx) / 2
        self.dy = self.y + (self.h - (self.n1 - self.n0) * self.mjy) / 2

    def inci(self, e: float, n: float) -> tuple[float, float]:
        return self.dx + (e - self.e0) * self.mjx, self.dy + (self.n1 - n) * self.mjy

    def emu(self, e: float, n: float) -> tuple[int, int]:
        x, y = self.inci(e, n)
        return round(x * EMU), round(y * EMU)


def polarno(tocka: tuple[float, float], smjerni_kut: float, d: float) -> tuple[float, float]:
    """Točka na udaljenosti ``d`` u smjeru ``smjerni_kut`` (° od sjevera, u smjeru kazaljke)."""
    v = math.radians(smjerni_kut)
    return tocka[0] + d * math.sin(v), tocka[1] + d * math.cos(v)


def smjerni_kut(a: tuple[float, float], b: tuple[float, float]) -> float:
    """Smjerni kut A→B u stupnjevima, 0–360."""
    return math.degrees(math.atan2(b[0] - a[0], b[1] - a[1])) % 360


# --- linije ------------------------------------------------------------------


def _vrhovi(ln, pocetak: bool, kraj: bool) -> None:
    if pocetak:
        ln.append(parse_xml(f'<a:headEnd {NS} type="triangle" w="med" len="med"/>'))
    if kraj:
        ln.append(parse_xml(f'<a:tailEnd {NS} type="triangle" w="med" len="med"/>'))


def _stil_linije(oblik, boja, debljina: float, crtkano: bool) -> None:
    _boja(oblik.line.color, boja)
    oblik.line.width = Pt(debljina)
    if crtkano:
        oblik.line.dash_style = MSO_LINE_DASH_STYLE.DASH


def duzina(slajd: Slide, x1, y1, x2, y2, *, ime: str, boja=T.TEXT_1, debljina: float = 2.0,
           crtkano: bool = False, strelica: bool = False, strelica_pocetak: bool = False):
    """Ravna crta između dviju točaka slajda (inči)."""
    c = slajd.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1),
                                   Inches(x2), Inches(y2))
    c.name = ime
    _stil_linije(c, boja, debljina, crtkano)
    _vrhovi(c.line._get_or_add_ln(), strelica_pocetak, strelica)
    return c


def linija(pl: Platno, a, b, *, ime: str, **kw):
    """Crta između dviju točaka modela."""
    return duzina(pl.slajd, *pl.inci(*a), *pl.inci(*b), ime=ime, **kw)


def izlomljena(slajd: Slide, tocke: Sequence[tuple[float, float]], *, ime: str, boja=T.TEXT_1,
               debljina: float = 2.0, zatvoreno: bool = False, ispuna=None, crtkano: bool = False,
               strelica: bool = False):
    """Izlomljena crta (ili poligon) kroz točke slajda u inčima."""
    emu = [(round(x * EMU), round(y * EMU)) for x, y in tocke]
    gradnja = slajd.shapes.build_freeform(*emu[0], scale=1.0)
    gradnja.add_line_segments(emu[1:], close=zatvoreno)
    oblik = gradnja.convert_to_shape()
    oblik.name = ime
    if ispuna is None:
        oblik.fill.background()
    else:
        oblik.fill.solid()
        _boja(oblik.fill.fore_color, ispuna)
    if debljina:
        _stil_linije(oblik, boja, debljina, crtkano)
        _vrhovi(oblik.line._get_or_add_ln(), False, strelica)
    else:
        oblik.line.fill.background()
    oblik.shadow.inherit = False
    return oblik


def poligon(pl: Platno, tocke, *, ime: str, **kw):
    return izlomljena(pl.slajd, [pl.inci(*t) for t in tocke], ime=ime, **kw)


def prozirnost(oblik, udio: float) -> None:
    """Prozirnost jednobojne ispune (0 = neprozirno, 1 = potpuno prozirno)."""
    boja = oblik.fill._xPr.find(".//" + "{http://schemas.openxmlformats.org/drawingml/2006/main}"
                                "solidFill")[0]
    boja.append(parse_xml(f'<a:alpha {NS} val="{round((1 - udio) * 100000)}"/>'))


def luk(pl: Platno, sredina, r_in: float, od: float, do: float, *, ime: str, boja=T.ACCENT_1,
        debljina: float = 2.0, strelica: bool = False, koraka: int = 40):
    """Kutni luk oko točke modela, polumjera ``r_in`` inča, od smjera ``od`` do ``do``.

    Smjerovi su geodetski (° od sjevera, u smjeru kazaljke); luk ide u smjeru kazaljke.
    """
    raspon = (do - od) % 360
    cx, cy = pl.inci(*sredina)
    tocke = []
    for i in range(koraka + 1):
        v = math.radians(od + raspon * i / koraka)
        tocke.append((cx + r_in * math.sin(v), cy - r_in * math.cos(v)))
    return izlomljena(pl.slajd, tocke, ime=ime, boja=boja, debljina=debljina, strelica=strelica)


def tocka_na_luku(pl: Platno, sredina, r_in: float, smjer: float) -> tuple[float, float]:
    """Točka slajda (inči) na luku oko točke modela, u smjeru ``smjer``."""
    cx, cy = pl.inci(*sredina)
    v = math.radians(smjer)
    return cx + r_in * math.sin(v), cy - r_in * math.cos(v)


# --- tekst -------------------------------------------------------------------


def natpis(slajd: Slide, x: float, y: float, tekst: str, *, ime: str, sz: int = 18,
           boja=T.TEXT_1, b: bool = False, i: bool = False, w: float = 1.6, h: float = 0.45,
           poravnanje=PP_ALIGN.CENTER, font: str | None = None, ispuna=None):
    """Natpis centriran na točki slajda (x, y u inčima)."""
    okvir = slajd.shapes.add_textbox(Inches(x - w / 2), Inches(y - h / 2), Inches(w), Inches(h))
    okvir.name = ime
    tf = okvir.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    for strana in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, strana, 0)
    if ispuna is not None:
        okvir.fill.solid()
        _boja(okvir.fill.fore_color, ispuna)
    for k, red in enumerate(tekst.split("\n")):
        odlomak = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        odlomak.alignment = poravnanje
        run = odlomak.add_run()
        run.text = red
        run.font.size = Pt(sz)
        run.font.bold = b
        run.font.italic = i
        if font:
            run.font.name = font
        _boja(run.font.color, boja)
    return okvir


def oznaka(pl: Platno, tocka, tekst: str, *, ime: str, pomak=(0.0, -0.32), **kw):
    """Natpis uz točku modela, pomaknut za ``pomak`` inča (x desno, y dolje)."""
    x, y = pl.inci(*tocka)
    return natpis(pl.slajd, x + pomak[0], y + pomak[1], tekst, ime=ime, **kw)


def formula(slajd: Slide, x: float, y: float, w: float, h: float, redovi: Sequence[str], *,
            ime: str, sz: int = 24, boja=T.TEXT_2, poravnanje=PP_ALIGN.LEFT, razmak: int = 6,
            ispuna=T.BACKGROUND_2):
    """Formule u fontu Cambria Math (jedan red = jedan odlomak), na svijetloj podlozi."""
    oblik = slajd.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y),
                                   Inches(w), Inches(h))
    oblik.name = ime
    oblik.adjustments[0] = 0.06
    if ispuna is None:
        oblik.fill.background()
    else:
        oblik.fill.solid()
        _boja(oblik.fill.fore_color, ispuna)
    oblik.line.fill.background()
    oblik.shadow.inherit = False
    tf = oblik.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.25)
    for k, red in enumerate(redovi):
        odlomak = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        odlomak.alignment = poravnanje
        odlomak.space_before = Pt(razmak if k else 0)
        run = odlomak.add_run()
        run.text = red
        run.font.size = Pt(sz)
        run.font.name = FONT_FORMULE
        _boja(run.font.color, boja)
    return oblik


# --- točke -------------------------------------------------------------------


def marker(slajd: Slide, x: float, y: float, *, ime: str, vrsta: str = "krug",
           boja=T.ACCENT_2, d: float = 0.16, rub=T.BACKGROUND_1):
    """Oznaka točke: ``krug`` (nova/detaljna), ``trokut`` (dana/trigonometrijska), ``kvadrat``."""
    oblici = {"krug": MSO_SHAPE.OVAL, "trokut": MSO_SHAPE.ISOSCELES_TRIANGLE,
              "kvadrat": MSO_SHAPE.RECTANGLE}
    oblik = slajd.shapes.add_shape(oblici[vrsta], Inches(x - d / 2), Inches(y - d / 2),
                                   Inches(d), Inches(d))
    oblik.name = ime
    oblik.fill.solid()
    _boja(oblik.fill.fore_color, boja)
    _boja(oblik.line.color, rub)
    oblik.line.width = Pt(1.25)
    oblik.shadow.inherit = False
    return oblik


def tocka(pl: Platno, t, *, ime: str, **kw):
    return marker(pl.slajd, *pl.inci(*t), ime=ime, **kw)


def os_sjevera(pl: Platno, t, duljina_in: float = 1.0, *, ime: str, tekst: str = "+N (x)"):
    """Strelica prema sjeveru iz točke modela s natpisom."""
    x, y = pl.inci(*t)
    duzina(pl.slajd, x, y, x, y - duljina_in, ime=ime, boja=T.ACCENT_4, debljina=1.5,
           crtkano=True, strelica=True)
    natpis(pl.slajd, x, y - duljina_in - 0.22, tekst, ime=ime + " natpis", sz=14,
           boja=T.ACCENT_4, i=True)


# --- tablica -----------------------------------------------------------------


def tablica(slajd: Slide, x: float, y: float, w: float, redovi: Sequence[Sequence[str]], *,
            ime: str, sirine: Sequence[float] | None = None, sz: int = 16, visina_retka=0.42,
            istaknuti: Sequence[int] = (), poravnanje: Sequence | None = None):
    """Tablica; prvi red je zaglavlje (tamnoplavo), ``istaknuti`` retci su podebljani."""
    n_r, n_s = len(redovi), len(redovi[0])
    oblik = slajd.shapes.add_table(n_r, n_s, Inches(x), Inches(y), Inches(w),
                                   Inches(visina_retka * n_r))
    oblik.name = ime
    tab = oblik.table
    sirine = sirine or [w / n_s] * n_s
    for k, s in enumerate(sirine):
        tab.columns[k].width = Inches(s)
    for r, red in enumerate(redovi):
        tab.rows[r].height = Inches(visina_retka)
        for s, vrijednost in enumerate(red):
            celija = tab.cell(r, s)
            celija.margin_left = celija.margin_right = Inches(0.08)
            celija.margin_top = celija.margin_bottom = Inches(0.03)
            celija.vertical_anchor = MSO_ANCHOR.MIDDLE
            celija.fill.solid()
            if r == 0:
                _boja(celija.fill.fore_color, T.TEXT_2)
            else:
                _boja(celija.fill.fore_color, T.BACKGROUND_2 if r % 2 else T.BACKGROUND_1)
            tf = celija.text_frame
            tf.paragraphs[0].text = ""
            odlomak = tf.paragraphs[0]
            odlomak.alignment = (poravnanje[s] if poravnanje else
                                 (PP_ALIGN.LEFT if s == 0 else PP_ALIGN.CENTER))
            run = odlomak.add_run()
            run.text = vrijednost
            run.font.size = Pt(sz)
            run.font.bold = r == 0 or r in istaknuti
            _boja(run.font.color, T.BACKGROUND_1 if r == 0 else T.TEXT_1)
    # Bez ugrađenog stila tablice (pruge i rubovi dolaze iz ispune ćelija).
    tbl_pr = tab._tbl.tblPr
    tbl_pr.set("firstRow", "1")
    tbl_pr.set("bandRow", "0")
    return oblik


def emu_u_inc(v: int | Emu) -> float:
    return int(v) / EMU
