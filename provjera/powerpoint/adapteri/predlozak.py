"""Izrada PowerPoint predloška vježbe 3 (python-pptx) u omjeru 16:9 ili 4:3.

Polazi od praznog paketa python-pptx: tema dobiva boje logotipa i Calibri, matrica
logotip, naslov, tekst, podnožje i broj slajda, a rasporedi hrvatska imena iz jezgre.
Suvišni rasporedi (usporedba, okomiti tekst, prazno) se brišu: student gradi slajdove
iz rezerviranih mjesta, jer tekst u ručnom tekstnom okviru provjera ne može
razlikovati od naslova. python-pptx ne zna stvarati rasporede, pa se postojeći
preimenuju i njihov XML piše iznova.
"""

import io
from pathlib import Path
from xml.sax.saxutils import escape

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.oxml import serialize_part_xml
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.oxml.xmlchemy import BaseOxmlElement
from pptx.presentation import Presentation as Prezentacija
from pptx.slide import SlideLayout

from provjera.powerpoint.jezgra import predlozak as p

LOGO = Path(__file__).resolve().parents[1] / "resursi" / "logo_sveuciliste_sjever.jpg"
LOGO_OMJER = 597 / 526  # širina / visina slike logotipa
NS = nsdecls("a", "p", "r")
FOOTER = "Osnove geoinformatike 2026./2027."

# Rasporedi praznog python-pptx predloška (po redoslijedu) koje predložak zadržava.
_PREIMENOVANJE = {
    "Title Slide": (p.NASLOVNI, "title"),
    "Title and Content": (p.SADRZAJ, "obj"),
    "Section Header": (p.ODJELJAK, "secHead"),
    "Two Content": (p.DVA_SADRZAJA, "twoObj"),
    "Title Only": (p.SAMO_NASLOV, "titleOnly"),
    "Blank": (p.ZAVRSNI, "cust"),
    "Picture with Caption": (p.SLIKA_I_TEKST, "picTx"),
}

# --- geometrija i XML pomoćnici ---------------------------------------------


def _emu(inch: float) -> int:
    return round(inch * p.EMU_PO_INCHU)


def sirina_in(omjer: str) -> float:
    return p.velicina_emu(omjer)[0] / p.EMU_PO_INCHU


def _xfrm(x: float, y: float, w: float, h: float) -> str:
    return (f'<a:xfrm><a:off x="{_emu(x)}" y="{_emu(y)}"/>'
            f'<a:ext cx="{_emu(w)}" cy="{_emu(h)}"/></a:xfrm>')


def _ispuna(boja: str) -> str:
    return f'<a:solidFill><a:schemeClr val="{boja}"/></a:solidFill>'


def _stil(sz: int, boja: str, *, b: bool = False, algn: str = "l", bez_metka: bool = True) -> str:
    """lstStyle prve razine: veličina u pt, boja sheme, poravnanje."""
    metak = "<a:buNone/>" if bez_metka else ""
    return (f'<a:lvl1pPr marL="0" indent="0" algn="{algn}">{metak}'
            f'<a:defRPr sz="{sz * 100}" b="{int(b)}">{_ispuna(boja)}</a:defRPr></a:lvl1pPr>')


def _odlomci(tekst: str) -> str:
    return "".join(f'<a:p><a:r><a:rPr lang="hr-HR" dirty="0"/><a:t>{escape(t)}</a:t></a:r></a:p>'
                   for t in tekst.split("\n"))


def _ph(id_: int, ime: str, ph: str, okvir: tuple[float, float, float, float], *,
        sidro: str = "t", stil: str = "", tekst: str = "", odlomci: str = "",
        autofit: bool = True) -> str:
    """Rezervirano mjesto matrice ili rasporeda; ``ph`` je cijeli element ``<p:ph …/>``."""
    fit = "<a:normAutofit/>" if autofit else ""
    return (f'<p:sp {NS}><p:nvSpPr><p:cNvPr id="{id_}" name="{escape(ime)}"/>'
            f'<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>{ph}</p:nvPr></p:nvSpPr>'
            f'<p:spPr>{_xfrm(*okvir)}</p:spPr>'
            f'<p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" '
            f'rtlCol="0" anchor="{sidro}">{fit}</a:bodyPr><a:lstStyle>{stil}</a:lstStyle>'
            f'{odlomci or _odlomci(tekst)}</p:txBody></p:sp>')


def _pravokutnik(id_: int, ime: str, okvir: tuple[float, float, float, float], boja: str) -> str:
    return (f'<p:sp {NS}><p:nvSpPr><p:cNvPr id="{id_}" name="{ime}"/><p:cNvSpPr/>'
            f'<p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr>{_xfrm(*okvir)}'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>{_ispuna(boja)}<a:ln><a:noFill/></a:ln>'
            f'</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="hr-HR"/></a:p>'
            f'</p:txBody></p:sp>')


def _logo(id_: int, r_id: str, okvir: tuple[float, float, float, float]) -> str:
    return (f'<p:pic {NS}><p:nvPicPr><p:cNvPr id="{id_}" name="Logotip" '
            f'descr="Logotip Sveučilišta Sjever"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/>'
            f'</p:cNvPicPr><p:nvPr userDrawn="1"/></p:nvPicPr><p:blipFill><a:blip r:embed="{r_id}"/>'
            f'<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>{_xfrm(*okvir)}'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')


def _podnozje(id_: int, sirina: float, boja: str, x0: float = 0.6) -> tuple[str, str]:
    """Podnožje i broj slajda; prikazuju se tek kad ih student uključi (Zaglavlje i podnožje)."""
    y, h = 6.95, 0.35
    broj = ('<a:p><a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum">'
            '<a:rPr lang="hr-HR"/><a:t>‹#›</a:t></a:fld></a:p>')
    podnozje = _ph(id_, "Podnožje", '<p:ph type="ftr" sz="quarter" idx="11"/>',
                   (x0, y, sirina * 0.55 - x0, h), sidro="ctr", stil=_stil(12, boja),
                   tekst=FOOTER, autofit=False)
    broj_slajda = _ph(id_ + 1, "Broj slajda", '<p:ph type="sldNum" sz="quarter" idx="12"/>',
                      (sirina - 1.6, y, 1.0, h), sidro="ctr", stil=_stil(12, boja, algn="r"),
                      odlomci=broj, autofit=False)
    return podnozje, broj_slajda


def _isprazni(stablo: BaseOxmlElement) -> None:
    """Briše sve oblike iz ``<p:spTree>`` (ostaju nvGrpSpPr i grpSpPr)."""
    for dijete in list(stablo)[2:]:
        stablo.remove(dijete)


def _dodaj(stablo: BaseOxmlElement, *oblici: str) -> None:
    for oblik in oblici:
        stablo.append(parse_xml(oblik))


# --- tema i matrica ---------------------------------------------------------


def _tema(prs: Prezentacija) -> None:
    dio = prs.slide_master.part.part_related_by(RT.THEME)
    tema = parse_xml(dio.blob)
    tema.set("name", p.NAZIV_TEME)
    shema = tema.find(".//" + qn("a:clrScheme"))
    shema.set("name", p.NAZIV_TEME)
    for dijete in shema:
        boja = p.BOJE_TEME[dijete.tag.rpartition("}")[2]]
        for staro in list(dijete):
            dijete.remove(staro)
        dijete.append(parse_xml(f"<a:srgbClr {NS} val=\"{boja}\"/>"))
    fontovi = tema.find(".//" + qn("a:fontScheme"))
    fontovi.set("name", p.NAZIV_TEME)
    for latin in fontovi.iter(qn("a:latin")):
        latin.set("typeface", p.FONT)
    dio._blob = serialize_part_xml(tema)


def _tekstni_stilovi(master: BaseOxmlElement) -> None:
    """Naslov 32 pt podebljano tamnoplavo, tekst 20/18 pt s crvenim metkom (C5: ≥ 18 pt)."""
    stilovi = master.find(qn("p:txStyles"))
    naslov = (f'<p:titleStyle {NS}><a:lvl1pPr algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" '
              f'latinLnBrk="0" hangingPunct="1"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc>'
              f'<a:spcBef><a:spcPct val="0"/></a:spcBef><a:buNone/>'
              f'<a:defRPr lang="hr-HR" sz="3200" b="1" kern="1200">{_ispuna("tx2")}'
              f'<a:latin typeface="+mj-lt"/><a:ea typeface="+mj-ea"/><a:cs typeface="+mj-cs"/>'
              f'</a:defRPr></a:lvl1pPr></p:titleStyle>')
    razine = []
    for i in range(9):
        sz = 2000 if i == 0 else 1800
        znak = "•" if i % 2 == 0 else "–"
        razmak = 1000 if i == 0 else 400
        razine.append(
            f'<a:lvl{i + 1}pPr marL="{228600 + i * 457200}" indent="-228600" algn="l" '
            f'defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1">'
            f'<a:lnSpc><a:spcPct val="100000"/></a:lnSpc><a:spcBef><a:spcPts val="{razmak}"/></a:spcBef>'
            f'<a:buClr><a:schemeClr val="accent1"/></a:buClr><a:buFont typeface="Arial"/>'
            f'<a:buChar char="{znak}"/><a:defRPr lang="hr-HR" sz="{sz}" kern="1200">{_ispuna("tx1")}'
            f'<a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/>'
            f'</a:defRPr></a:lvl{i + 1}pPr>')
    tijelo = f'<p:bodyStyle {NS}>{"".join(razine)}</p:bodyStyle>'
    stilovi.replace(stilovi.find(qn("p:titleStyle")), parse_xml(naslov))
    stilovi.replace(stilovi.find(qn("p:bodyStyle")), parse_xml(tijelo))


def _matrica(prs: Prezentacija, sirina: float) -> None:
    master = prs.slide_master
    _, r_id = master.part.get_or_add_image_part(str(LOGO))
    stablo = master.shapes._spTree
    _isprazni(stablo)
    razine = "".join(
        f'<a:p><a:pPr lvl="{i}"/><a:r><a:rPr lang="hr-HR" dirty="0"/><a:t>{t}</a:t></a:r></a:p>'
        for i, t in enumerate(("Prva razina", "Druga razina", "Treća razina")))
    _dodaj(
        stablo,
        _ph(2, "Naslov", '<p:ph type="title"/>', (1.2, 0.1, sirina - 1.8, 0.9), sidro="ctr",
            tekst="Kliknite za uređivanje stila naslova", autofit=False),
        _ph(3, "Tekst", '<p:ph type="body" idx="1"/>', (0.6, 1.35, sirina - 1.2, 5.35),
            odlomci=razine),
        *_podnozje(4, sirina, "accent4"),
        _logo(6, r_id, (0, 0, 0.84 * LOGO_OMJER, 0.84)),
    )
    _tekstni_stilovi(master._element)


# --- rasporedi ---------------------------------------------------------------


def _pozadina(raspored: SlideLayout, boja: str) -> None:
    csld = raspored._element.find(qn("p:cSld"))
    csld.insert(0, parse_xml(f'<p:bg {NS}><p:bgPr>{_ispuna(boja)}<a:effectLst/></p:bgPr></p:bg>'))


def _naslov_ph(id_: int, okvir, *, sidro="ctr", stil="", tekst="Kliknite za dodavanje naslova",
               tip="title") -> str:
    return _ph(id_, "Naslov", f'<p:ph type="{tip}" hasCustomPrompt="1"/>', okvir, sidro=sidro,
               stil=stil, tekst=tekst, autofit=False)


def _tekst_ph(id_: int, okvir, *, idx=1, tip="", stil="", tekst="Kliknite za dodavanje teksta",
              sidro="t", ime="Tekst") -> str:
    tip_attr = f' type="{tip}"' if tip else ""
    return _ph(id_, ime, f'<p:ph{tip_attr} idx="{idx}" hasCustomPrompt="1"/>', okvir,
               sidro=sidro, stil=stil, tekst=tekst)


def _oblikuj_raspored(raspored: SlideLayout, naziv: str, sirina: float) -> None:
    W = sirina
    naslov = (1.2, 0.1, W - 1.8, 0.9)
    tijelo = (0.6, 1.35, W - 1.2, 5.35)
    stablo = raspored.shapes._spTree
    _isprazni(stablo)
    oblici: list[str]

    if naziv == p.NASLOVNI:
        # Crvena ploha s logotipom lijevo, naslov i podnaslov desno.
        ploha = W * 0.4
        lw = min(ploha - 1.4, 3.6)
        lh = lw / LOGO_OMJER
        _, r_id = raspored.part.get_or_add_image_part(str(LOGO))
        raspored._element.set("showMasterSp", "0")
        oblici = [
            _pravokutnik(2, "Ploha logotipa", (0, 0, ploha, p.VISINA_EMU / p.EMU_PO_INCHU),
                         "accent1"),
            _logo(3, r_id, ((ploha - lw) / 2, (7.5 - lh) / 2, lw, lh)),
            _naslov_ph(4, (ploha + 0.6, 1.2, W - ploha - 1.2, 2.9), sidro="b",
                       stil=_stil(40, "tx2", b=True), tekst="Naslov prezentacije", tip="ctrTitle"),
            _tekst_ph(5, (ploha + 0.6, 4.3, W - ploha - 1.2, 2.2), tip="subTitle",
                      stil=_stil(20, "tx1"), tekst="Ime i prezime", ime="Podnaslov"),
            *_podnozje(6, W, "accent4", x0=ploha + 0.6),
        ]
    elif naziv == p.ZAVRSNI:
        # Cijeli slajd u crvenoj boji logotipa (pozadina logotipa se stapa s plohom).
        lh = 3.4 if W > 12 else 2.6
        lw = lh * LOGO_OMJER
        x = 0.8 + lw + 0.7
        _, r_id = raspored.part.get_or_add_image_part(str(LOGO))
        raspored._element.set("showMasterSp", "0")
        _pozadina(raspored, "accent1")
        oblici = [
            _logo(2, r_id, (0.8, (7.5 - lh) / 2, lw, lh)),
            _naslov_ph(3, (x, 1.4, W - x - 0.6, 2.4), sidro="b", stil=_stil(44, "bg1", b=True),
                       tekst="Hvala na pažnji"),
            _tekst_ph(4, (x, 4.0, W - x - 0.6, 2.0), stil=_stil(20, "bg1"),
                      tekst="Ime i prezime · e-mail"),
            *_podnozje(5, W, "bg1"),
        ]
    elif naziv == p.ODJELJAK:
        _pozadina(raspored, "tx2")
        oblici = [
            _naslov_ph(2, (0.8, 1.9, W - 1.6, 2.3), sidro="b", stil=_stil(40, "bg1", b=True),
                       tekst="Naslov odjeljka"),
            _tekst_ph(3, (0.8, 4.4, W - 1.6, 1.4), tip="body", stil=_stil(20, "bg2"),
                      tekst="Kratki opis odjeljka"),
            *_podnozje(4, W, "bg2"),
        ]
    elif naziv == p.SADRZAJ:
        oblici = [_naslov_ph(2, naslov), _tekst_ph(3, tijelo), *_podnozje(4, W, "accent4")]
    elif naziv == p.DVA_SADRZAJA:
        sw = (tijelo[2] - 0.4) / 2
        oblici = [
            _naslov_ph(2, naslov),
            _tekst_ph(3, (0.6, 1.35, sw, 5.35), ime="Lijevi sadržaj"),
            _tekst_ph(4, (0.6 + sw + 0.4, 1.35, sw, 5.35), idx=2, ime="Desni sadržaj"),
            *_podnozje(5, W, "accent4"),
        ]
    elif naziv == p.SLIKA_I_TEKST:
        sw = (tijelo[2] - 0.4) / 2
        oblici = [
            _naslov_ph(2, naslov),
            _ph(3, "Slika", '<p:ph type="pic" idx="1" hasCustomPrompt="1"/>', (0.6, 1.35, sw, 5.35),
                sidro="ctr", stil=_stil(18, "accent4", algn="ctr"),
                tekst="Kliknite ikonu za umetanje fotografije", autofit=False),
            _tekst_ph(4, (0.6 + sw + 0.4, 1.35, sw, 5.35), idx=2, tip="body"),
            *_podnozje(5, W, "accent4"),
        ]
    else:  # SAMO_NASLOV
        oblici = [_naslov_ph(2, naslov), *_podnozje(3, W, "accent4")]

    _dodaj(stablo, *oblici)


def _rasporedi(prs: Prezentacija, sirina: float) -> None:
    master = prs.slide_master
    for raspored in list(master.slide_layouts):
        if raspored.name not in _PREIMENOVANJE:
            master.slide_layouts.remove(raspored)
            continue
        naziv, tip = _PREIMENOVANJE[raspored.name]
        raspored._element.set("type", tip)
        raspored._element.set("preserve", "1")
        raspored._element.find(qn("p:cSld")).set("name", naziv)
        _oblikuj_raspored(raspored, naziv, sirina)
    # Redoslijed u izborniku Novi slajd.
    popis = master._element.find(qn("p:sldLayoutIdLst"))
    stavke = {master.part.related_part(s.get(qn("r:id"))).slide_layout.name: s for s in popis}
    for naziv in p.RASPOREDI:
        popis.append(stavke[naziv])


def raspored(prs: Prezentacija, naziv: str) -> SlideLayout:
    """Raspored predloška po imenu (iz jezgre)."""
    return next(r for r in prs.slide_layouts if r.name == naziv)


def _oblici_podnozja(prs: Prezentacija):
    for skup in (prs.slide_master, *prs.slide_layouts):
        for oblik in skup.placeholders:
            if oblik.placeholder_format.type == PP_PLACEHOLDER.FOOTER:
                yield oblik


def tekst_podnozja(prs: Prezentacija) -> str:
    """Tekst podnožja matrice (isti je na svim rasporedima)."""
    return next(_oblici_podnozja(prs)).text_frame.text


def osnova(omjer: str, podnozje: str = FOOTER) -> Prezentacija:
    """Prezentacija s temom, matricom i rasporedima predloška, bez ijednog slajda.

    ``podnozje`` je tekst podnožja (naziv kolegija i ak. god.); zadano je Osnove geoinformatike.
    """
    prs = Presentation()
    prs.slide_width, prs.slide_height = p.velicina_emu(omjer)
    sirina = sirina_in(omjer)
    _tema(prs)
    _matrica(prs, sirina)
    _rasporedi(prs, sirina)
    if podnozje != FOOTER:
        for oblik in _oblici_podnozja(prs):
            oblik.text_frame.paragraphs[0].runs[0].text = podnozje
    svojstva = prs.core_properties
    svojstva.author = ""
    svojstva.last_modified_by = ""
    svojstva.language = "hr-HR"
    svojstva.revision = 1
    return prs


def izradi(omjer: str) -> bytes:
    """Predložak za studente: primjer naslovnog, sadržajnog, slikovnog i završnog slajda.

    Rezervirana mjesta su prazna (vide se samo upute u uređivanju), a uputa je i u
    bilješkama svakog slajda.
    """
    prs = osnova(omjer)
    prs.core_properties.title = "Vježba 3 – Prezentacija o sebi"
    prs.core_properties.subject = "Osnove geoinformatike"
    for naziv in (p.NASLOVNI, p.SADRZAJ, p.SLIKA_I_TEKST, p.ZAVRSNI):
        slajd = prs.slides.add_slide(raspored(prs, naziv))
        slajd.notes_slide.notes_text_frame.text = p.UPUTE[naziv]
    izlaz = io.BytesIO()
    prs.save(izlaz)
    return izlaz.getvalue()
