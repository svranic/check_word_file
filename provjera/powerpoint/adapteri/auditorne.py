"""Prezentacija auditornih vježbi: uvod u PowerPoint, osnovne funkcije i opis vježbe 3.

Gradi se na rasporedima zadanog predloška (isti omjer kao predložak), pa ujedno
pokazuje ono što se od studenata traži: naslovni i završni raspored, broj slajda
(osim na naslovnom), ujednačene prijelaze i umjerene animacije.
"""

import io
from collections.abc import Sequence
from xml.sax.saxutils import escape

from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.slide import Slide
from pptx.util import Inches, Pt

from provjera.powerpoint.adapteri import predlozak
from provjera.powerpoint.adapteri.predlozak import FOOTER, raspored
from provjera.powerpoint.jezgra import predlozak as p

T = MSO_THEME_COLOR
NS = nsdecls("a", "p")
# Sadržajno područje rasporeda (ispod naslova, iznad podnožja), u inčima.
X0, Y0, Y1 = 0.6, 1.35, 6.7


# --- tekst ------------------------------------------------------------------


def _run(odlomak, tekst: str, sz: int, boja=T.TEXT_1, *, b: bool = False):
    run = odlomak.add_run()
    run.text = tekst
    run.font.size = Pt(sz)
    run.font.bold = b
    run.font.color.theme_color = boja
    return run


def _metak(odlomak, znak: str = "•", boja: str = "accent1") -> None:
    """Metak na odlomku tekstnog okvira (okviri ga, za razliku od rezerviranih mjesta, nemaju)."""
    pPr = odlomak._p.get_or_add_pPr()
    pPr.set("marL", "285750")
    pPr.set("indent", "-285750")
    for oznaka in ("a:buClr", "a:buFont", "a:buChar", "a:buNone"):
        for staro in pPr.findall(qn(oznaka)):
            pPr.remove(staro)
    pPr.append(parse_xml(f'<a:buClr {NS}><a:schemeClr val="{boja}"/></a:buClr>'))
    pPr.append(parse_xml(f'<a:buFont {NS} typeface="Segoe UI Symbol"/>'))
    pPr.append(parse_xml(f'<a:buChar {NS} char="{znak}"/>'))


def _stavka(odlomak, tekst: str, sz: int, boja=T.TEXT_1) -> None:
    """``"Oznaka: opis"`` → podebljana oznaka i obični opis."""
    oznaka, dvotocka, opis = tekst.partition(": ")
    if dvotocka:
        _run(odlomak, oznaka + ": ", sz, boja, b=True)
        _run(odlomak, opis, sz, boja)
    else:
        _run(odlomak, tekst, sz, boja)


def _natuknice(ph, stavke: Sequence[str | tuple[str, int]], *, naslov: str | None = None) -> None:
    """Puni rezervirano mjesto; ``(tekst, razina)`` za drugu razinu, ``naslov`` bez metka."""
    tf = ph.text_frame
    prvi = True
    if naslov:
        odlomak = tf.paragraphs[0]
        odlomak._p.get_or_add_pPr().append(parse_xml(f"<a:buNone {NS}/>"))
        odlomak._p.get_or_add_pPr().set("marL", "0")
        odlomak._p.get_or_add_pPr().set("indent", "0")
        _run(odlomak, naslov, 22, T.TEXT_2, b=True)
        prvi = False
    for stavka in stavke:
        tekst, razina = stavka if isinstance(stavka, tuple) else (stavka, 0)
        odlomak = tf.paragraphs[0] if prvi else tf.add_paragraph()
        prvi = False
        odlomak.level = razina
        _stavka(odlomak, tekst, 18 if razina else 20)


def _okvir(slajd: Slide, x, y, w, h, *, ime: str, sidro=MSO_ANCHOR.TOP, margina=0.0):
    okvir = slajd.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    okvir.name = ime
    tf = okvir.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = sidro
    for strana in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, strana, Inches(margina))
    return okvir


def _popis(slajd: Slide, x, y, w, h, stavke: Sequence[str], *, ime: str, sz: int = 18,
           znak: str = "•", boja_znaka: str = "accent1", razmak: int = 8, naslov: str = "",
           oznake: bool = True):
    okvir = _okvir(slajd, x, y, w, h, ime=ime)
    tf = okvir.text_frame
    prvi = True
    if naslov:
        _run(tf.paragraphs[0], naslov, sz + 2, T.TEXT_2, b=True)
        prvi = False
    for stavka in stavke:
        odlomak = tf.paragraphs[0] if prvi else tf.add_paragraph()
        prvi = False
        odlomak.space_before = Pt(razmak)
        _metak(odlomak, znak, boja_znaka)
        if oznake:
            _stavka(odlomak, stavka, sz)
        else:
            _run(odlomak, stavka, sz)
    return okvir


# --- oblici -----------------------------------------------------------------


def _oblik(slajd: Slide, vrsta, x, y, w, h, *, ime: str, ispuna=T.BACKGROUND_2, rub=None,
           zaobljenje: float | None = 0.08):
    oblik = slajd.shapes.add_shape(vrsta, Inches(x), Inches(y), Inches(w), Inches(h))
    oblik.name = ime
    if zaobljenje is not None and vrsta == MSO_SHAPE.ROUNDED_RECTANGLE:
        oblik.adjustments[0] = zaobljenje
    if ispuna is None:
        oblik.fill.background()
    else:
        oblik.fill.solid()
        oblik.fill.fore_color.theme_color = ispuna
    if rub is None:
        oblik.line.fill.background()
    else:
        oblik.line.color.theme_color = rub
        oblik.line.width = Pt(1.5)
    oblik.shadow.inherit = False
    tf = oblik.text_frame
    tf.word_wrap = True
    for strana in ("margin_left", "margin_right"):
        setattr(tf, strana, Inches(0.18))
    for strana in ("margin_top", "margin_bottom"):
        setattr(tf, strana, Inches(0.12))
    return oblik


def _kartica(slajd: Slide, x, y, w, h, naslov: str, tekst: str, *, ime: str, ispuna=T.BACKGROUND_2,
             sz: int = 16, sidro=MSO_ANCHOR.TOP, boja_naslova=T.TEXT_2, boja_teksta=T.TEXT_1,
             uvlaka: float = 0.0):
    """Zaobljena kartica: podebljani naslov i opis (``\\n`` odvaja odlomke opisa)."""
    oblik = _oblik(slajd, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, ime=ime, ispuna=ispuna)
    tf = oblik.text_frame
    tf.vertical_anchor = sidro
    tf.margin_left = Inches(0.18 + uvlaka)
    odlomak = tf.paragraphs[0]
    odlomak.alignment = PP_ALIGN.LEFT
    if naslov:
        _run(odlomak, naslov, sz + 2, boja_naslova, b=True)
    for red in tekst.split("\n") if tekst else []:
        if odlomak.runs:
            odlomak = tf.add_paragraph()
            odlomak.alignment = PP_ALIGN.LEFT
            odlomak.space_before = Pt(4)
        _run(odlomak, red, sz, boja_teksta)
    return oblik


def _krug(slajd: Slide, x, y, d, tekst: str, *, ime: str, ispuna=T.ACCENT_1, sz: int = 20):
    krug = _oblik(slajd, MSO_SHAPE.OVAL, x, y, d, d, ime=ime, ispuna=ispuna)
    tf = krug.text_frame
    for strana in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, strana, 0)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.paragraphs[0].alignment = PP_ALIGN.CENTER
    _run(tf.paragraphs[0], tekst, sz, T.BACKGROUND_1, b=True)
    return krug


def _strelica(slajd: Slide, x, y, w, h, *, ime: str):
    return _oblik(slajd, MSO_SHAPE.RIGHT_ARROW, x, y, w, h, ime=ime, ispuna=T.ACCENT_4,
                  zaobljenje=None)


# --- slajd: podnožje, prijelaz, animacija -------------------------------------


def _slajd(prs, naziv_rasporeda: str, naslov: str | None = None, *, biljeske: str = "") -> Slide:
    slajd = prs.slides.add_slide(raspored(prs, naziv_rasporeda))
    if naslov is not None:
        slajd.shapes.title.text = naslov
    if biljeske:
        slajd.notes_slide.notes_text_frame.text = biljeske
    return slajd


def _ph(slajd: Slide, idx: int):
    return next(ph for ph in slajd.placeholders if ph.placeholder_format.idx == idx)


def _ukloni(oblik) -> None:
    oblik._element.getparent().remove(oblik._element)


def _podnozje(slajd: Slide, broj: int, tekst: str = FOOTER) -> None:
    """Podnožje i broj slajda kao da ih je uključio dijalog Zaglavlje i podnožje."""
    stablo = slajd.shapes._spTree
    sljedeci = max(int(e.get("id")) for e in stablo.iter(qn("p:cNvPr"))) + 1
    for i, (ph, tijelo) in enumerate((
        ('<p:ph type="ftr" sz="quarter" idx="11"/>',
         f'<a:r><a:rPr lang="hr-HR"/><a:t>{escape(tekst)}</a:t></a:r>'),
        ('<p:ph type="sldNum" sz="quarter" idx="12"/>',
         '<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum">'
         f'<a:rPr lang="hr-HR"/><a:t>{broj}</a:t></a:fld>'),
    )):
        ime = "Podnožje" if i == 0 else "Broj slajda"
        stablo.append(parse_xml(
            f'<p:sp {NS}><p:nvSpPr><p:cNvPr id="{sljedeci + i}" name="{ime}"/><p:cNvSpPr>'
            f'<a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>{ph}</p:nvPr></p:nvSpPr><p:spPr/>'
            f'<p:txBody><a:bodyPr/><a:lstStyle/><a:p>{tijelo}</a:p></p:txBody></p:sp>'))


def _animacije(slajd: Slide, klikovi: Sequence[Sequence]) -> None:
    """Ulaz "Izblijedi": svaki klik prikazuje svoju skupinu oblika (prvi na klik, ostali s njim)."""
    ids = iter(range(3, 1000))
    pari = []
    gradnja = []
    for skupina in klikovi:
        efekti = []
        for i, oblik in enumerate(skupina):
            spid = oblik.shape_id
            cvor = "clickEffect" if i == 0 else "withEffect"
            efekti.append(
                f'<p:par><p:cTn id="{next(ids)}" presetID="10" presetClass="entr" presetSubtype="0" '
                f'fill="hold" grpId="0" nodeType="{cvor}"><p:stCondLst><p:cond delay="0"/>'
                f'</p:stCondLst><p:childTnLst><p:set><p:cBhvr><p:cTn id="{next(ids)}" dur="1" '
                f'fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl>'
                f'<p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility'
                f'</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to>'
                f'</p:set><p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn '
                f'id="{next(ids)}" dur="500"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr>'
                f'</p:animEffect></p:childTnLst></p:cTn></p:par>')
            gradnja.append(f'<p:bldP spid="{spid}" grpId="0" animBg="1"/>')
        pari.append(
            f'<p:par><p:cTn id="{next(ids)}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/>'
            f'</p:stCondLst><p:childTnLst><p:par><p:cTn id="{next(ids)}" fill="hold"><p:stCondLst>'
            f'<p:cond delay="0"/></p:stCondLst><p:childTnLst>{"".join(efekti)}</p:childTnLst>'
            f'</p:cTn></p:par></p:childTnLst></p:cTn></p:par>')
    slajd._element.append(parse_xml(
        f'<p:timing {NS}><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" '
        f'nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" '
        f'dur="indefinite" nodeType="mainSeq"><p:childTnLst>{"".join(pari)}</p:childTnLst></p:cTn>'
        f'<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond>'
        f'</p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/>'
        f'</p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>'
        f'<p:bldLst>{"".join(gradnja)}</p:bldLst></p:timing>'))


def _mreza(n: int, stupaca: int, x, y, w, h, razmak: float = 0.3):
    """Položaji ``n`` jednakih ćelija mreže (x, y, širina, visina)."""
    redaka = -(-n // stupaca)
    cw = (w - (stupaca - 1) * razmak) / stupaca
    ch = (h - (redaka - 1) * razmak) / redaka
    return [(x + (i % stupaca) * (cw + razmak), y + (i // stupaca) * (ch + razmak), cw, ch)
            for i in range(n)]


# --- slajdovi ------------------------------------------------------------------


def _naslovni(prs) -> None:
    naslovni(prs, "Prezentacije – PowerPoint", (
        "Cilj vježbe: upoznati PowerPoint i pravila dobre prezentacije, a zatim izraditi "
        "kratku prezentaciju o sebi na zadanom predlošku."))


def _sto_je(prs, W) -> None:
    s = _slajd(prs, p.DVA_SADRZAJA, "Što je PowerPoint?", biljeske=(
        "Naglasiti: prezentacija prati izlaganje. Publika ne smije čitati dok govornik govori."))
    _natuknice(_ph(s, 1), [
        "Program za izradu i prikaz prezentacija (Microsoft 365)",
        "Prezentacija je niz slajdova koji prate usmeno izlaganje",
        "Slajd podržava govornika – ne zamjenjuje ga",
        "Slični programi: Google Slides, LibreOffice Impress, Keynote",
    ])
    desno = _ph(s, 2)
    x, w = desno.left / 914400, desno.width / 914400
    _ukloni(desno)
    kartice = [
        ("Nastava", "predavanja, seminari, izlaganja projekata"),
        ("Struka", "stručni skupovi, obrane radova, elaborati"),
        ("Posao", "sastanci, ponude, izvješća o napretku"),
    ]
    for i, (okv, (naslov, tekst)) in enumerate(zip(_mreza(3, 1, x, Y0 + 0.1, w, 5.1),
                                                     kartice, strict=True)):
        _kartica(s, *okv, naslov, tekst, ime=f"Primjena {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=18)


def _pravila(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Dobra prezentacija u pet pravila", biljeske=(
        "Ova pravila vrijede i za vježbu 3; dio njih provjerava i aplikacija za provjeru."))
    pravila = [
        ("Jedna poruka po slajdu", "svaki slajd ima jasan naslov i jednu temu"),
        ("Malo teksta", "natuknice umjesto rečenica, najviše 6 natuknica po slajdu"),
        ("Čitljivo", "tekst najmanje 18 pt, tamni tekst na svijetloj pozadini"),
        ("Slika govori više", "fotografije, sheme i grafikoni umjesto opisa"),
        ("Dosljedno", "isti predložak, boje i fontovi na svim slajdovima"),
    ]
    visina = (Y1 - Y0) / len(pravila)
    for i, (naslov, opis) in enumerate(pravila):
        y = Y0 + i * visina
        _krug(s, X0, y + (visina - 0.65) / 2, 0.65, str(i + 1), ime=f"Broj pravila {i + 1}")
        okvir = _okvir(s, X0 + 0.95, y, W - X0 * 2 - 0.95, visina, ime=f"Pravilo {i + 1}",
                       sidro=MSO_ANCHOR.MIDDLE)
        odlomak = okvir.text_frame.paragraphs[0]
        _run(odlomak, naslov, 22, T.TEXT_2, b=True)
        _run(odlomak, "  –  " + opis, 20)


def _sucelje(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Sučelje PowerPointa", biljeske=(
        "Pokazati uživo: vrpcu, okno sa sličicama, bilješke i prikaze na statusnoj traci."))
    cw, ch = W - 2 * X0, Y1 - Y0
    _oblik(s, MSO_SHAPE.RECTANGLE, X0, Y0, cw, ch, ime="Prozor", ispuna=T.BACKGROUND_1,
           rub=T.TEXT_2, zaobljenje=None)

    def polje(x, y, w, h, tekst, ime, ispuna=T.BACKGROUND_2, boja=T.TEXT_2, sz=18):
        o = _oblik(s, MSO_SHAPE.RECTANGLE, x, y, w, h, ime=ime, ispuna=ispuna, zaobljenje=None)
        o.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        o.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        _run(o.text_frame.paragraphs[0], tekst, sz, boja, b=True)
        return o

    m = 0.15
    polje(X0 + m, Y0 + m, cw - 2 * m, 0.85, "Vrpca – kartice (Polazno, Umetanje, Dizajn…) i naredbe",
          "Vrpca", ispuna=T.TEXT_2, boja=T.BACKGROUND_1)
    gore = Y0 + m + 0.85 + m
    status_h = 0.45
    dolje = Y1 - m - status_h - m
    lw = cw * 0.22
    polje(X0 + m, gore, lw, dolje - gore, "Okno sa sličicama slajdova", "Okno sa sličicama")
    sx = X0 + m + lw + m
    sw = X0 + cw - m - sx
    sh = (dolje - gore) * 0.72
    radno = polje(sx, gore, sw, sh, "Radno područje – slajd koji uređujete", "Radno područje",
                  ispuna=T.BACKGROUND_1)
    radno.line.color.theme_color = T.ACCENT_1
    radno.line.width = Pt(2)
    polje(sx, gore + sh + m, sw, dolje - gore - sh - m, "Bilješke govornika", "Bilješke")
    polje(X0 + m, Y1 - m - status_h, cw - 2 * m, status_h,
          "Statusna traka · prikazi (normalni, sortiranje, projekcija) · zumiranje",
          "Statusna traka", sz=14)


def _vrpca(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Kartice vrpce", biljeske=(
        "Za vježbu su najvažnije Polazno, Umetanje, Animacije i Projekcija."))
    kartice = [
        ("Polazno", "novi slajd, raspored, font, odlomak"),
        ("Umetanje", "slike, oblici, ikone, tablice, zaglavlje i podnožje"),
        ("Dizajn", "teme, varijante, veličina slajda"),
        ("Prijelazi", "efekt prelaska između slajdova"),
        ("Animacije", "efekti objekata, okno animacija"),
        ("Projekcija", "pokretanje, uvježbavanje vremena"),
        ("Pregled", "pravopis, komentari, usporedba"),
        ("Prikaz", "normalni prikaz, matrica slajdova, bilješke"),
    ]
    stupaca = 4 if W > 12 else 2
    for i, (okv, (naslov, tekst)) in enumerate(zip(_mreza(8, stupaca, X0, Y0, W - 2 * X0, Y1 - Y0),
                                                     kartice, strict=True)):
        _kartica(s, *okv, naslov, tekst, ime=f"Kartica {naslov}", sidro=MSO_ANCHOR.MIDDLE)


def _matrica(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Predložak, matrica i rasporedi", biljeske=(
        "Matrica je 'kalup' svih slajdova. U vježbi 3 matricu ne mijenjate – samo birate rasporede."))
    razine = [
        ("Matrica slajdova", "boje, fontovi i logotip – zajednički svim slajdovima"),
        ("Rasporedi", "položaj rezerviranih mjesta: naslov, tekst, slika"),
        ("Slajdovi", "vaš sadržaj upisan u rezervirana mjesta"),
    ]
    strelica = 0.45
    bw = (W - 2 * X0 - 2 * (strelica + 0.3)) / 3
    for i, (naslov, opis) in enumerate(razine):
        x = X0 + i * (bw + strelica + 0.3)
        _kartica(s, x, Y0, bw, 2.1, naslov, opis, ime=f"Razina {i + 1}",
                 ispuna=T.TEXT_2 if i == 0 else T.BACKGROUND_2,
                 boja_naslova=T.BACKGROUND_1 if i == 0 else T.TEXT_2,
                 boja_teksta=T.BACKGROUND_1 if i == 0 else T.TEXT_1, sidro=MSO_ANCHOR.MIDDLE)
        if i < 2:
            _strelica(s, x + bw + 0.15, Y0 + 0.8, strelica, 0.5, ime=f"Strelica {i + 1}")
    _popis(s, X0, Y0 + 2.5, W - 2 * X0, Y1 - Y0 - 2.5, [
        "Predložak: datoteka (.potx ili .pptx) s temom, matricom i rasporedima",
        "Prikaz → Matrica slajdova: ovdje se uređuje predložak (u vježbi 3 ga ne mijenjate)",
        "Rezervirano mjesto: okvir koji prima sadržaj – ne zamjenjujte ga ručnim tekstnim okvirom",
    ], ime="Objašnjenje", sz=20)


def _rad_sa_slajdovima(prs, W) -> None:
    s = _slajd(prs, p.DVA_SADRZAJA, "Rad sa slajdovima")
    _natuknice(_ph(s, 1), [
        "Novi slajd: Polazno → Novi slajd → odaberite raspored",
        "Promjena rasporeda: Polazno → Raspored",
        "Vrati izvorno: Polazno → Ponovno postavi",
    ], naslov="Dodavanje i raspored")
    _natuknice(_ph(s, 2), [
        "Premještanje: povucite sličicu u lijevom oknu",
        "Dupliciranje: Ctrl + D",
        "Brisanje: tipka Delete na sličici",
        "Sakrivanje: desni klik → Sakrij slajd",
    ], naslov="Organizacija slajdova")
    for ph in (_ph(s, 1), _ph(s, 2)):
        # Položaj se nasljeđuje iz rasporeda; promjena visine traži i ostale tri mjere.
        ph.left, ph.top, ph.width, ph.height = ph.left, ph.top, ph.width, Inches(3.6)
    savjet = _kartica(s, X0, Y0 + 3.9, W - 2 * X0, Y1 - Y0 - 3.9, "Savjet",
                      "novi slajd uvijek dodajte iz rasporeda predloška – naslov i tekst tada "
                      "ostaju u rezerviranim mjestima, a izgled je jednak na svim slajdovima",
                      ime="Savjet", sidro=MSO_ANCHOR.MIDDLE, sz=18, uvlaka=0.85)
    _krug(s, X0 + 0.2, savjet.top / 914400 + savjet.height / 914400 / 2 - 0.33, 0.66, "!",
          ime="Oznaka savjeta", ispuna=T.ACCENT_6)


def _fotografija(s, x, y, w, h, ime: str) -> None:
    """Shematska 'fotografija' (nebo, sunce, brdo); izobličena ako je w/h veći od 4:3."""
    _oblik(s, MSO_SHAPE.RECTANGLE, x, y, w, h, ime=f"{ime} – okvir", ispuna=T.BACKGROUND_2,
           rub=T.TEXT_2, zaobljenje=None)
    k = w / (h * 4 / 3)  # faktor razvlačenja
    d = h * 0.3
    _oblik(s, MSO_SHAPE.OVAL, x + w * 0.62, y + h * 0.12, d * k, d, ime=f"{ime} – sunce",
           ispuna=T.ACCENT_6)
    _oblik(s, MSO_SHAPE.ISOSCELES_TRIANGLE, x + w * 0.08, y + h * 0.35, w * 0.6, h * 0.65 - 0.02,
           ime=f"{ime} – brdo", ispuna=T.ACCENT_5, zaobljenje=None)


def _fotografije(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Umetanje i uređivanje fotografija", biljeske=(
        "Pokazati razliku: povlačenje kutnog i bočnog hvatača. Provjera mjeri omjer slike."))
    lw = (W - 2 * X0) * 0.42
    fh = 1.75
    fw = fh * 4 / 3
    _fotografija(s, X0, Y0 + 0.05, fw, fh, "Ispravna slika")
    opis = _okvir(s, X0, Y0 + 0.05 + fh + 0.05, lw, 0.45, ime="Opis ispravne")
    _run(opis.text_frame.paragraphs[0], "✓ Ispravno – omjer očuvan", 18, T.ACCENT_5, b=True)
    y2 = Y0 + 0.05 + fh + 0.65
    _fotografija(s, X0, y2, min(fw * 1.6, lw), fh, "Izobličena slika")
    opis = _okvir(s, X0, y2 + fh + 0.05, lw, 0.45, ime="Opis izobličene")
    _run(opis.text_frame.paragraphs[0], "✗ Izobličeno – slika razvučena", 18, T.ACCENT_1, b=True)
    _popis(s, X0 + lw + 0.4, Y0, W - 2 * X0 - lw - 0.4, Y1 - Y0, [
        "Umetanje: Umetanje → Slike ili ikona u rezerviranom mjestu",
        "Veličina: samo kutnim hvatačima – omjer ostaje očuvan",
        "Obrezivanje: Oblikovanje slike → Obreži",
        "Zamjenski tekst: desni klik → Prikaži zamjenski tekst",
        "Izvor: vlastite fotografije ili slike sa slobodnom licencom",
    ], ime="Upute za slike", sz=20, razmak=12)


def _prijelazi_animacije(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Prijelazi i animacije", biljeske=(
        "Na klik se pojavljuje desna kartica – primjer animacije Izblijedi."))
    kw = (W - 2 * X0 - 0.4) / 2
    kh = 2.5 if W > 12 else 3.0
    _kartica(s, X0, Y0, kw, kh, "Prijelaz (Prijelazi)",
             "kako jedan slajd zamjenjuje drugi\nisti prijelaz na svim slajdovima → Primijeni na sve",
             ime="Prijelaz", sz=18, sidro=MSO_ANCHOR.MIDDLE)
    animacija = _kartica(
        s, X0 + kw + 0.4, Y0, kw, kh, "Animacija (Animacije)",
        "efekt pojedinog objekta: ulaz, naglasak, izlaz\nAnimacije → Dodaj animaciju\n"
        "Okno animacija: redoslijed i trajanje", ime="Animacija", sz=18, sidro=MSO_ANCHOR.MIDDLE)
    savjet = _okvir(s, X0, Y0 + kh + 0.5, W - 2 * X0, Y1 - Y0 - kh - 0.5, ime="Savjet")
    tf = savjet.text_frame
    _run(tf.paragraphs[0], "Pokretanje: ", 20, T.TEXT_2, b=True)
    _run(tf.paragraphs[0], "Na klik · S prethodnom · Nakon prethodne", 20)
    odlomak = tf.add_paragraph()
    odlomak.space_before = Pt(10)
    _run(odlomak, "Umjereno: ", 20, T.TEXT_2, b=True)
    _run(odlomak, "1–2 jednostavna efekta (Pojavi se, Izblijedi); bez zvukova i letećeg teksta", 20)
    _animacije(s, [[animacija]])


def _broj_slajda(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Podnožje i broj slajda", biljeske=(
        "Broj slajda pomaže publici kod pitanja: 'Možete li se vratiti na slajd 3?'"))
    koraci = [
        "Umetanje → Zaglavlje i podnožje",
        "Označite Broj slajda",
        "Označite Ne prikazuj na naslovnom slajdu",
        "Kliknite Primijeni na sve",
    ]
    for i, (okv, tekst) in enumerate(zip(_mreza(4, 4, X0, Y0 + 0.45, W - 2 * X0, 2.3), koraci,
                                          strict=True)):
        x, y, w, h = okv
        _kartica(s, x, y, w, h, "", tekst, ime=f"Korak {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=18)
        _krug(s, x + w / 2 - 0.35, Y0 + 0.05, 0.7, str(i + 1), ime=f"Broj koraka {i + 1}")
    _popis(s, X0, Y0 + 3.2, W - 2 * X0, Y1 - Y0 - 3.2, [
        "Podnožje (npr. naziv kolegija ili vaše ime) dodaje se po želji",
        "Broj slajda nije potreban na naslovnom slajdu",
    ], ime="Napomene", sz=20)


def _projekcija(prs, W) -> None:
    s = _slajd(prs, p.DVA_SADRZAJA, "Bilješke govornika i projekcija")
    _natuknice(_ph(s, 1), [
        "Okno ispod slajda (Prikaz → Bilješke)",
        "Natuknice onoga što ćete reći",
        "Vidljive samo vama – Prikaz izlagača",
        "Uvježbavanje: Projekcija → Uvježbaj vremenski raspored",
    ], naslov="Bilješke govornika")
    desno = _ph(s, 2)
    x, w = desno.left / 914400, desno.width / 914400
    _ukloni(desno)
    _okvir(s, x, Y0, w, 0.5, ime="Naslov tipkovnice")
    _run(s.shapes[-1].text_frame.paragraphs[0], "Projekcija – tipkovnica", 22, T.TEXT_2, b=True)
    tipke = [
        ("F5", "projekcija od početka"),
        ("Shift + F5", "od trenutnog slajda"),
        ("→ / razmak", "sljedeći korak"),
        ("←", "prethodni korak"),
        ("B", "crni zaslon"),
        ("Esc", "kraj projekcije"),
    ]
    tw = 1.75
    for i, (tipka, radnja) in enumerate(tipke):
        y = Y0 + 0.7 + i * 0.75
        o = _oblik(s, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, tw, 0.55, ime=f"Tipka {tipka}",
                   ispuna=T.TEXT_2, zaobljenje=0.2)
        o.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        o.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        _run(o.text_frame.paragraphs[0], tipka, 18, T.BACKGROUND_1, b=True)
        _okvir(s, x + tw + 0.2, y, w - tw - 0.2, 0.55, ime=f"Radnja {tipka}", sidro=MSO_ANCHOR.MIDDLE)
        _run(s.shapes[-1].text_frame.paragraphs[0], radnja, 18)


def _odjeljak(prs) -> None:
    s = _slajd(prs, p.ODJELJAK, "Vježba 3 – Prezentacija o sebi")
    _ph(s, 1).text_frame.text = "Opis zadatka i postupak izrade"


def _zadatak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Zadatak", biljeske=(
        "Svaka prezentacija bit će drugačija – tema ste vi. Važni su predložak i pravila."))
    brojke = [("2 min", "trajanje izlaganja"), ("4–6", "slajdova ukupno"),
              ("≥ 2", "vlastite fotografije"), ("≥ 1", "animacija")]
    for i, (okv, (broj, opis)) in enumerate(zip(_mreza(4, 4, X0, Y0, W - 2 * X0, 1.9), brojke,
                                                 strict=True)):
        o = _kartica(s, *okv, broj, opis, ime=f"Zahtjev {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=16,
                     boja_naslova=T.ACCENT_1)
        o.text_frame.paragraphs[0].runs[0].font.size = Pt(44 if W > 12 else 36)
        for odlomak in o.text_frame.paragraphs:
            odlomak.alignment = PP_ALIGN.CENTER
    _popis(s, X0, Y0 + 2.3, W - 2 * X0, Y1 - Y0 - 2.3, [
        "Predstavite se kolegama: tko ste, odakle dolazite, čime se bavite u slobodno vrijeme "
        "i zašto ste upisali geodeziju i geomatiku",
        "Obavezno koristite zadani predložak GiG_OG_Vjezba_3_predlozak",
        "Datoteku spremite kao Ime_Prezime_GiG_OG_Vjezba_3.pptx",
    ], ime="Opis zadatka", sz=20, razmak=12)


def _struktura(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Struktura prezentacije", biljeske=(
        "Svaki klik prikazuje sljedeći dio strukture (primjer animacije u nizu)."))
    strelica = 0.45
    sirine = [1.0, 1.3, 1.0]
    ukupno = W - 2 * X0 - 2 * (strelica + 0.3)
    jedinica = ukupno / sum(sirine)
    dijelovi = [
        ("Naslovni slajd", "naslov\nime i prezime"),
        ("Sadržajni slajdovi (2–4)", "jedna tema po slajdu\nfotografije, animacija"),
        ("Završni slajd", "zahvala\nkontakt"),
    ]
    x = X0
    oblici = []
    for i, ((naslov, opis), k) in enumerate(zip(dijelovi, sirine, strict=True)):
        bw = k * jedinica
        oblici.append(_kartica(s, x, Y0, bw, 2.2, naslov, opis, ime=f"Dio {i + 1}",
                               ispuna=T.BACKGROUND_2 if i == 1 else T.TEXT_2,
                               boja_naslova=T.TEXT_2 if i == 1 else T.BACKGROUND_1,
                               boja_teksta=T.TEXT_1 if i == 1 else T.BACKGROUND_1,
                               sidro=MSO_ANCHOR.MIDDLE, sz=18))
        x += bw
        if i < 2:
            oblici.append(_strelica(s, x + 0.15, Y0 + 0.85, strelica, 0.5, ime=f"Strelica {i + 1}"))
            x += strelica + 0.3
    _okvir(s, X0, Y0 + 2.6, W - 2 * X0, 0.5, ime="Naslov tema")
    _run(s.shapes[-1].text_frame.paragraphs[0], "Prijedlog tema sadržajnih slajdova", 20, T.TEXT_2,
         b=True)
    teme = ["O meni", "Odakle dolazim", "Slobodno vrijeme", "Zašto geodezija?", "Moji planovi"]
    stupaca = 5 if W > 12 else 3
    visina_tema = 0.6 if W > 12 else 1.4
    for i, (okv, tema) in enumerate(zip(_mreza(5, stupaca, X0, Y0 + 3.2, W - 2 * X0,
                                               visina_tema, 0.2), teme, strict=True)):
        o = _oblik(s, MSO_SHAPE.ROUNDED_RECTANGLE, *okv, ime=f"Tema {i + 1}", ispuna=T.BACKGROUND_2,
                   zaobljenje=0.5)
        o.text_frame.margin_left = o.text_frame.margin_right = Inches(0.05)
        o.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        o.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        _run(o.text_frame.paragraphs[0], tema, 18, T.TEXT_2)
    _okvir(s, X0, Y0 + 3.2 + visina_tema + 0.35, W - 2 * X0, 0.5, ime="Tempo")
    _run(s.shapes[-1].text_frame.paragraphs[0], "≈ 30 sekundi po slajdu · ukupno oko 2 minute", 20,
         T.ACCENT_1, b=True)
    _animacije(s, [[oblici[1], oblici[2]], [oblici[3], oblici[4]]])


def _postupak(prs, W, koraci, prvi_broj: int, oznaka: str) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, f"Postupak izrade ({oznaka})")
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(4, 2, X0, Y0, W - 2 * X0, Y1 - Y0),
                                                   koraci, strict=True)):
        x, y, w, h = okv
        _kartica(s, x, y, w, h, naslov, opis, ime=f"Korak {prvi_broj + i}", uvlaka=0.85,
                 sidro=MSO_ANCHOR.MIDDLE, sz=18)
        _krug(s, x + 0.2, y + h / 2 - 0.33, 0.66, str(prvi_broj + i),
              ime=f"Broj koraka {prvi_broj + i}")


def _provjera(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Što se provjerava", biljeske=(
        "Prije predaje provjerite datoteku u aplikaciji za samoprovjeru."))
    lw = (W - 2 * X0 - 0.4) * 0.6
    obavezno = [
        "Naziv datoteke Ime_Prezime_GiG_OG_Vjezba_3.pptx",
        "Zadani predložak i veličina slajda nepromijenjeni",
        "Prvi slajd: Naslovni slajd s naslovom i imenom",
        "Zadnji slajd: Završni slajd sa zahvalom",
        "4–6 slajdova, svaki s vlastitim naslovom",
        "Bez praznih rezerviranih mjesta",
        "Najviše 6 natuknica i 40 riječi po slajdu",
        "Tekst najmanje 18 pt",
        "Barem 2 različite, neizobličene fotografije",
        "Barem 1 animacija",
        "Broj slajda na sadržajnim slajdovima",
    ]
    preporuceno = [
        "Zamjenski tekst na fotografijama",
        "Bilješke govornika",
        "Isti prijelaz na svim slajdovima",
        "Najviše 5 animacija po slajdu",
    ]
    _oblik(s, MSO_SHAPE.ROUNDED_RECTANGLE, X0, Y0, lw, Y1 - Y0, ime="Podloga obavezno",
           zaobljenje=0.04)
    sz = 18 if W > 12 else 16
    _popis(s, X0 + 0.2, Y0 + 0.1, lw - 0.4, Y1 - Y0 - 0.2, obavezno, ime="Obavezno", sz=sz,
           znak="✓", boja_znaka="accent5", razmak=4, naslov="Obavezno", oznake=False)
    rx = X0 + lw + 0.4
    _oblik(s, MSO_SHAPE.ROUNDED_RECTANGLE, rx, Y0, W - X0 - rx, Y1 - Y0, ime="Podloga preporučeno",
           zaobljenje=0.04)
    _popis(s, rx + 0.2, Y0 + 0.1, W - X0 - rx - 0.4, Y1 - Y0 - 0.2, preporuceno,
           ime="Preporučeno", sz=sz, znak="○", boja_znaka="accent4", razmak=6,
           naslov="Preporučeno (upozorenje)", oznake=False)


def _pogreske(prs, W) -> None:
    _pogreske_mreza(prs, W, [
        ("Razvučene fotografije", "veličinu mijenjajte kutnim hvatačima"),
        ("Zid teksta", "natuknice umjesto rečenica"),
        ("Ručni tekstni okviri", "koristite rasporede iz predloška"),
        ("Previše efekata", "bez zvukova i animacije na svemu"),
        ("Prazna rezervirana mjesta", "popunite ih ili obrišite"),
        ("Promijenjen predložak", "ne dirajte matricu ni veličinu slajda"),
    ])


def _pogreske_mreza(prs, W, pogreske: Sequence[tuple[str, str]]) -> None:
    """Slajd „Česte pogreške”: šest kartica s oznakom ✗."""
    s = _slajd(prs, p.SAMO_NASLOV, "Česte pogreške")
    stupaca = 3 if W > 12 else 2
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, stupaca, X0, Y0, W - 2 * X0, Y1 - Y0),
                                                   pogreske, strict=True)):
        x, y, w, h = okv
        _kartica(s, x, y, w, h, naslov, opis, ime=f"Pogreška {i + 1}", uvlaka=0.7,
                 sidro=MSO_ANCHOR.MIDDLE)
        _krug(s, x + 0.2, y + h / 2 - 0.27, 0.54, "✗", ime=f"Oznaka pogreške {i + 1}", sz=18)


def _zavrsni(prs) -> None:
    s = _slajd(prs, p.ZAVRSNI, "Hvala na pažnji!")
    tf = _ph(s, 1).text_frame
    _run(tf.paragraphs[0], "Pitanja?", 24, T.BACKGROUND_1, b=True)
    odlomak = tf.add_paragraph()
    odlomak.space_before = Pt(12)
    _run(odlomak, "doc. dr. sc. Saša Vranić · svranic@unin.hr", 20, T.BACKGROUND_1)


_KORACI_1 = [
    ("Spremite kopiju predloška", "Datoteka → Spremi kao, pod propisanim nazivom (slajd 13)"),
    ("Naslovni slajd", "naslov (npr. „Ovo sam ja”) i u podnaslovu ime i prezime"),
    ("Sadržajni slajdovi", "2–4 slajda: Polazno → Novi slajd → raspored iz predloška"),
    ("Fotografije", "barem dvije vlastite, nerazvučene, sa zamjenskim tekstom"),
]
_KORACI_2 = [
    ("Animacija", "barem jedna: Animacije → Dodaj animaciju (umjereno)"),
    ("Broj slajda", "Umetanje → Zaglavlje i podnožje, bez naslovnog slajda"),
    ("Završni slajd", "zahvala (npr. „Hvala na pažnji!”) i vaš kontakt"),
    ("Bilješke i uvježbavanje", "napišite bilješke, uvježbajte ≈ 2 min i provjerite datoteku"),
]


def izradi(omjer: str) -> bytes:
    """Prezentacija auditornih vježbi u omjeru ``"16:9"`` ili ``"4:3"``."""
    prs = predlozak.osnova(omjer)
    W = predlozak.sirina_in(omjer)
    prs.core_properties.title = "Prezentacije – PowerPoint"
    prs.core_properties.subject = "Osnove geoinformatike – auditorne vježbe"
    prs.core_properties.author = "doc. dr. sc. Saša Vranić"

    _naslovni(prs)
    _sto_je(prs, W)
    _pravila(prs, W)
    _sucelje(prs, W)
    _vrpca(prs, W)
    _matrica(prs, W)
    _rad_sa_slajdovima(prs, W)
    _fotografije(prs, W)
    _prijelazi_animacije(prs, W)
    _broj_slajda(prs, W)
    _projekcija(prs, W)
    _odjeljak(prs)
    _zadatak(prs, W)
    _struktura(prs, W)
    _postupak(prs, W, _KORACI_1, 1, "1/2")
    _postupak(prs, W, _KORACI_2, 5, "2/2")
    _provjera(prs, W)
    _pogreske(prs, W)
    _zavrsni(prs)
    return zavrsi(prs)


def naslovni(prs, naslov: str, biljeske: str,
             kolegij: str = "Osnove geoinformatike · auditorne vježbe") -> Slide:
    """Naslovni slajd auditornih vježbi s podacima o kolegiju i nastavniku."""
    s = _slajd(prs, p.NASLOVNI, naslov, biljeske=biljeske)
    tf = _ph(s, 1).text_frame
    redovi = [
        (kolegij, True),
        ("Sveučilišni prijediplomski studij Geodezija i geomatika", False),
        ("Ak. god. 2026./2027.", False),
        ("doc. dr. sc. Saša Vranić · svranic@unin.hr", False),
    ]
    for i, (tekst, podebljano) in enumerate(redovi):
        odlomak = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        odlomak.space_before = Pt(6)
        _run(odlomak, tekst, 20 if i == 0 else 18, T.TEXT_2 if podebljano else T.TEXT_1,
             b=podebljano)
    return s


def zavrsi(prs) -> bytes:
    """Broj slajda i podnožje (osim na naslovnom), isti prijelaz na svim slajdovima."""
    tekst = predlozak.tekst_podnozja(prs)
    for broj, slajd in enumerate(prs.slides, start=1):
        if broj > 1:
            _podnozje(slajd, broj, tekst)
        # Prijelaz ide ispred <p:timing> (redoslijed elemenata slajda).
        vrijeme = slajd._element.find(qn("p:timing"))
        prijelaz = parse_xml(f'<p:transition {NS} spd="med"><p:fade/></p:transition>')
        if vrijeme is None:
            slajd._element.append(prijelaz)
        else:
            vrijeme.addprevious(prijelaz)

    izlaz = io.BytesIO()
    prs.save(izlaz)
    return izlaz.getvalue()
