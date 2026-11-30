"""Word predložak tehničkog izvješća Vježbe 4 (IrfanView) i ispunjeni primjer.

Postavke (stilovi, margine, broj stranice) uzimaju se iz profila ``profili/word/vjezba_4.toml``
(iste kao u Vježbi 1), pa prazan predložak već ima ispravno oblikovanje, a student upisuje
tekst, umeće slike i ispunjava tablice. ``izradi(profil, foto)`` uz fotografiju izrađuje
ispunjeni primjer: slike i „snimke zaslona” Image information nastaju u Pillowu, a tablice
imaju vrijednosti koje bi pokazao IrfanView. Primjer služi testovima i kao ogled za nastavu.

Modul piše .docx (python-docx) i ne čita predaje; čitanje je samo u ``jezgra/model``.
"""

import io
from pathlib import Path
from collections.abc import Sequence

import docx
from docx.enum.section import WD_ORIENTATION, WD_SECTION_START
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Mm, Pt, RGBColor, Twips
from PIL import Image, ImageDraw, ImageFont

from provjera.word.jezgra.fotografija import Fotografija
from provjera.word.jezgra.profil import Profil

CRNA = RGBColor(0, 0, 0)
# Boje i logotip kao u predlošku prezentacija (tema „GiG OG”): crvena logotipa i tamnoplava.
CRVENA = RGBColor(0xC7, 0x20, 0x27)
PLAVA = RGBColor(0x00, 0x20, 0x60)
CRVENA_HEX = "C72027"
SVIJETLA_HEX = "F7E4E5"  # svijetlocrvena podloga prvog stupca
LOGO = Path(__file__).resolve().parents[2] / "powerpoint" / "resursi" / "logo_sveuciliste_sjever.jpg"
NASLOV = "Rad s rasterskim slikama u programu IrfanView"
NUM_ID_NASLOVA = "90"

STUPCI_OBRADE = ("Slika", "Rezolucija (DPI)", "Širina (px)", "Visina (px)", "Veličina ispisa (cm)",
                 "Boje (BPP)", "Veličina datoteke (MB)")
STUPCI_FORMATA = ("Format", "Naziv datoteke", "Širina (px)", "Visina (px)", "Boje (BPP)",
                  "Veličina datoteke (MB)", "Kompresija")
RETCI_1 = ("Izvorna fotografija", "Rezolucija 300 DPI", "Rezolucija 600 DPI", "Rezolucija 72 DPI")
RETCI_2 = ("Siva slika", "Crno-bijela slika")
RETCI_3 = ("JPG", "JP2 (JPEG 2000)", "PNG", "GIF", "RAW", "TIFF")


# --- stilovi -------------------------------------------------------------------------


def _bez_teme(stil) -> None:
    """Ukloni font i boju teme iz stila (Word bi ih inače pretpostavio imenu fonta)."""
    rpr = stil.element.get_or_add_rPr()
    rfonts = rpr.get_or_add_rFonts()
    for atribut in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        rfonts.attrib.pop(qn(atribut), None)
    for oznaka in ("w:color",):
        for e in rpr.findall(qn(oznaka)):
            rpr.remove(e)


def _stilovi(dokument, profil: Profil) -> None:
    tekst = profil.pravila["R-TEKST"]
    normal = dokument.styles["Normal"]
    _bez_teme(normal)
    normal.font.name = tekst.font
    normal.font.size = Pt(tekst.velicina / 2)
    normal.font.color.rgb = CRNA
    oblik = normal.paragraph_format
    oblik.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    oblik.space_before = Twips(tekst.razmak_ispred)
    oblik.space_after = Twips(tekst.razmak_iza)
    oblik.line_spacing = tekst.prored / 240

    naslovi = profil.pravila["R-NASLOVI"]
    h1 = dokument.styles["Heading 1"]
    _bez_teme(h1)
    h1.font.name = naslovi.font
    h1.font.bold = naslovi.podebljano
    h1.font.size = Pt(naslovi.velicina / 2)
    h1.font.color.rgb = CRNA
    oblik = h1.paragraph_format
    oblik.alignment = WD_ALIGN_PARAGRAPH.LEFT
    oblik.space_before = Twips(naslovi.razmak_ispred)
    oblik.space_after = Twips(naslovi.razmak_iza)
    oblik.left_indent = Cm(0)
    oblik.first_line_indent = Cm(0)
    _numeracija_naslova(dokument, h1)

    broj = profil.pravila["R-BROJ-STRANICE"]
    footer = dokument.styles["Footer"]
    footer.font.name = broj.font
    footer.font.size = Pt(broj.velicina / 2)

    caption = dokument.styles["Caption"]
    _bez_teme(caption)
    caption.font.name = tekst.font
    caption.font.size = Pt(10)
    caption.font.bold = False
    caption.font.italic = False
    caption.font.color.rgb = CRNA
    caption.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    caption.paragraph_format.space_before = Pt(3)
    caption.paragraph_format.space_after = Pt(9)

    slika = dokument.styles.add_style("Slika", WD_STYLE_TYPE.PARAGRAPH)
    slika.base_style = normal
    slika.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    slika.paragraph_format.keep_with_next = True
    slika.paragraph_format.space_after = Pt(0)

    tablica = dokument.styles.add_style("Tekst tablice", WD_STYLE_TYPE.PARAGRAPH)
    tablica.base_style = normal
    tablica.font.size = Pt(10)
    tablica.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    tablica.paragraph_format.space_before = Pt(1)
    tablica.paragraph_format.space_after = Pt(1)

    naslovnica = dokument.styles.add_style("Naslovnica", WD_STYLE_TYPE.PARAGRAPH)
    naslovnica.base_style = normal
    naslovnica.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER

    sazetak = profil.pravila["R-SAZETAK"]
    s = dokument.styles.add_style("Sažetak", WD_STYLE_TYPE.PARAGRAPH)
    s.base_style = normal
    s.paragraph_format.left_indent = Twips(sazetak.uvlaka_lijevo)
    s.paragraph_format.right_indent = Twips(sazetak.uvlaka_desno)

    literatura = dokument.styles.add_style("Literatura", WD_STYLE_TYPE.PARAGRAPH)
    literatura.base_style = normal
    literatura.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT


def _numeracija_naslova(dokument, stil) -> None:
    """Numeracija „1.“, „2.“ … kroz stil Heading 1 (Višerazinski popis povezan sa stilom)."""
    numbering = dokument.part.numbering_part.element
    apstraktni = parse_xml(
        f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{NUM_ID_NASLOVA}">'
        '<w:multiLevelType w:val="multilevel"/>'
        '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading1"/>'
        '<w:lvlText w:val="%1."/><w:lvlJc w:val="left"/>'
        '<w:pPr><w:ind w:left="432" w:hanging="432"/></w:pPr></w:lvl>'
        "</w:abstractNum>"
    )
    prvi_num = numbering.find(qn("w:num"))
    if prvi_num is not None:
        prvi_num.addprevious(apstraktni)
    else:
        numbering.append(apstraktni)
    numbering.append(parse_xml(
        f'<w:num {nsdecls("w")} w:numId="{NUM_ID_NASLOVA}"><w:abstractNumId w:val="{NUM_ID_NASLOVA}"/></w:num>'
    ))
    ppr = stil.element.get_or_add_pPr()
    numpr = parse_xml(f'<w:numPr {nsdecls("w")}><w:numId w:val="{NUM_ID_NASLOVA}"/></w:numPr>')
    # Shema traži numPr ispred spacing/ind/jc.
    sljedeci = next((e for e in ppr if e.tag in {
        qn("w:spacing"), qn("w:ind"), qn("w:jc"), qn("w:outlineLvl")}), None)
    if sljedeci is not None:
        sljedeci.addprevious(numpr)
    else:
        ppr.append(numpr)


# --- polja ---------------------------------------------------------------------------------


def _polje(odlomak, naredba: str, rezultat: str) -> None:
    w = nsdecls("w")
    for xml in (
        f'<w:r {w}><w:fldChar w:fldCharType="begin"/></w:r>',
        f'<w:r {w}><w:instrText xml:space="preserve"> {naredba} </w:instrText></w:r>',
        f'<w:r {w}><w:fldChar w:fldCharType="separate"/></w:r>',
        f'<w:r {w}><w:t>{rezultat}</w:t></w:r>',
        f'<w:r {w}><w:fldChar w:fldCharType="end"/></w:r>',
    ):
        odlomak._p.append(parse_xml(xml))


def _opis(dokument, oznaka: str, broj: int, tekst: str):
    """Opis kao iz Umetni opis (Insert Caption): „Slika “ + polje SEQ + „. tekst“."""
    odlomak = dokument.add_paragraph(style="Caption")
    odlomak.add_run(f"{oznaka} ")
    _polje(odlomak, f"SEQ {oznaka} \\* ARABIC", str(broj))
    odlomak.add_run(f". {tekst}")
    if oznaka == "Tablica":
        odlomak.paragraph_format.keep_with_next = True  # opis ostaje uz tablicu ispod
    return odlomak


# --- dijelovi dokumenta ----------------------------------------------------------------------


def _a4(sekcija, gore, dolje, lijevo, desno) -> None:
    sekcija.orientation = WD_ORIENTATION.PORTRAIT
    sekcija.page_width = Mm(210)
    sekcija.page_height = Mm(297)
    sekcija.gutter = 0
    sekcija.top_margin, sekcija.bottom_margin = Twips(gore), Twips(dolje)
    sekcija.left_margin, sekcija.right_margin = Twips(lijevo), Twips(desno)


def _naslovnica(dokument, student: tuple[str, str, str] | None) -> None:
    ime, jmbag, rbr = student or ("Ime i prezime", "", "")

    def red(tekst: str, *, sz: int = 12, b: bool = False, prije: int = 0, boja=PLAVA):
        o = dokument.add_paragraph(style="Naslovnica")
        o.paragraph_format.space_before = Pt(prije)
        r = o.add_run(tekst)
        r.font.size, r.font.bold = Pt(sz), b
        r.font.color.rgb = boja
        return o

    logo = dokument.add_paragraph(style="Naslovnica")
    logo.add_run().add_picture(str(LOGO), width=Cm(3.2))
    red("SVEUČILIŠTE SJEVER", sz=14, b=True, prije=6)
    red("Sveučilišni centar Varaždin")
    red("Sveučilišni prijediplomski studij Geodezija i geomatika")
    red("Osnove geoinformatike", b=True, prije=48)
    red("TEHNIČKO IZVJEŠĆE", sz=14, b=True, prije=72)
    naslov = red(NASLOV, sz=20, b=True, prije=12, boja=CRVENA)
    # Crvena crta ispod naslova (donji rub odlomka), kao traka u predlošku prezentacija.
    naslov.paragraph_format.space_after = Pt(12)
    naslov._p.get_or_add_pPr().append(parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="18" w:space="6" '
        f'w:color="{CRVENA_HEX}"/></w:pBdr>'))
    red("Vježba 4", prije=6)
    red(f"Student: {ime}", prije=96, boja=CRNA)
    red(f"JMBAG: {jmbag}", boja=CRNA)
    red(f"Rbr. fotografije: {rbr}", boja=CRNA)
    red("Varaždin, " + ("prosinac 2026." if student else "mjesec i godina"), prije=72)


def _upisi(dokument, uputa: str, tekst: str | None) -> None:
    dokument.add_paragraph(tekst if tekst is not None else f"[Upiši: {uputa}]")


def _slika(dokument, broj: int, opis: str, uputa: str, slika: bytes | None, sirina_cm: float) -> None:
    odlomak = dokument.add_paragraph(style="Slika")
    if slika is None:
        odlomak.add_run(f"[Ovdje umetni {uputa}]")
    else:
        odlomak.add_run().add_picture(io.BytesIO(slika), width=Cm(sirina_cm))
    _opis(dokument, "Slika", broj, opis)


def _tablica(dokument, broj: int, opis: str, stupci: Sequence[str], retci: Sequence[str],
             vrijednosti: Sequence[Sequence[str]] | None) -> None:
    _opis(dokument, "Tablica", broj, opis)
    t = dokument.add_table(rows=1 + len(retci), cols=len(stupci))
    t.style = dokument.styles["Table Grid"]
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, naziv in enumerate(stupci):
        celija = t.rows[0].cells[i]
        celija.paragraphs[0].style = dokument.styles["Tekst tablice"]
        r = celija.paragraphs[0].add_run(naziv)
        r.bold = True
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        celija._tc.get_or_add_tcPr().append(parse_xml(
            f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{CRVENA_HEX}"/>'))
    for r, naziv in enumerate(retci, start=1):
        for i in range(len(stupci)):
            celija = t.rows[r].cells[i]
            celija.paragraphs[0].style = dokument.styles["Tekst tablice"]
            if i == 0:
                celija.paragraphs[0].add_run(naziv).bold = True
                celija._tc.get_or_add_tcPr().append(parse_xml(
                    f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{SVIJETLA_HEX}"/>'))
            elif vrijednosti is not None:
                celija.paragraphs[0].add_run(vrijednosti[r - 1][i - 1])
    # Ponovi zaglavlje na novoj stranici.
    t.rows[0]._tr.get_or_add_trPr().append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))


def _podnozje(sekcija) -> None:
    podnozje = sekcija.footer
    podnozje.is_linked_to_previous = False
    odlomak = podnozje.paragraphs[0]
    odlomak.style = "Footer"
    odlomak.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _polje(odlomak, "PAGE \\* MERGEFORMAT", "2")


# --- ispunjeni primjer: vrijednosti i slike ---------------------------------------------------


def _hr(broj: float, decimala: int = 2) -> str:
    return f"{broj:.{decimala}f}".replace(".", ",")


def _ispis(sirina: int, visina: int, dpi: int) -> str:
    return f"{_hr(sirina / dpi * 2.54, 1)} × {_hr(visina / dpi * 2.54, 1)}"


def _spremi(slika: Image.Image, format_: str, dpi: int, **opcije) -> bytes:
    izlaz = io.BytesIO()
    slika.save(izlaz, format_, dpi=(dpi, dpi), **opcije)
    return izlaz.getvalue()


def _snimka(naslov: str, retci: Sequence[tuple[str, str]]) -> bytes:
    """Shematska „snimka zaslona” prozora Image information (za ispunjeni primjer)."""
    font = ImageFont.load_default(size=22)
    slika = Image.new("RGB", (900, 70 + 40 * len(retci)), (240, 240, 240))
    crtez = ImageDraw.Draw(slika)
    crtez.rectangle((0, 0, 899, 44), fill=(255, 255, 255))
    crtez.text((16, 10), naslov, fill=(0, 0, 0), font=font)
    for i, (oznaka, vrijednost) in enumerate(retci):
        y = 60 + 40 * i
        crtez.text((16, y), oznaka, fill=(0, 0, 0), font=font)
        crtez.text((330, y), vrijednost, fill=(0, 0, 0), font=font)
    return _spremi(slika, "PNG", 96)


def _info(naziv: str, w: int, h: int, dpi: int, bpp: int, bajtova: int) -> bytes:
    boje = {24: "16,7 Million", 8: "256", 1: "2"}[bpp]
    return _snimka("IrfanView - Image properties", [
        ("File name:", naziv),
        ("Resolution:", f"{dpi} x {dpi} DPI"),
        ("Original size:", f"{w} x {h}  Pixels"),
        ("Print size (from DPI):", _ispis(w, h, dpi).replace(",", ".").replace("×", "x") + " cm"),
        ("Original colors:", f"{boje}   ({bpp} BitsPerPixel)"),
        ("Disk size:", f"{bajtova / 1048576:.2f} MB ({bajtova:,} Bytes)".replace(",", ".")),
    ])


def _primjer(foto: Fotografija) -> dict:
    """Slike i vrijednosti tablica kakve bi student dobio u IrfanViewu (simulacija u Pillowu)."""
    p = foto.parametri
    izvorna = Image.open(io.BytesIO(foto.podaci))
    izvorna.load()
    w, h, d = p.sirina, p.visina, p.dpi

    def redak(dpi, bpp, bajtova):
        return (str(dpi), str(w), str(h), _ispis(w, h, dpi), str(bpp), _hr(bajtova / 1048576))

    dpi_bajtova = {r: len(_spremi(izvorna, "JPEG", r, quality=80)) for r in (300, 600, 72)}
    siva = izvorna.convert("L")
    siva_jpg = _spremi(siva, "JPEG", d, quality=80)
    cb = izvorna.convert("1")
    cb_png = _spremi(cb, "PNG", d, optimize=True)
    formati = {
        "JPG": len(_spremi(izvorna, "JPEG", d, quality=80)),
        "JP2": len(_spremi(izvorna, "JPEG2000", d, quality_mode="rates", quality_layers=[20])),
        "PNG": len(_spremi(izvorna, "PNG", d)),
        "GIF": len(_spremi(izvorna.convert("P", palette=Image.Palette.ADAPTIVE), "GIF", d)),
        "RAW": w * h * 3,
        "TIFF": len(_spremi(izvorna, "TIFF", d, compression="tiff_lzw")),
    }
    kompresije = {"JPG": "JPEG, quality 80", "JP2": "JPEG 2000", "PNG": "PNG – ZIP", "GIF": "LZW",
                  "RAW": "bez kompresije", "TIFF": "LZW"}
    nastavci = {"JPG": "jpg", "JP2": "jp2", "PNG": "png", "GIF": "gif", "RAW": "raw", "TIFF": "tif"}
    ime = p.naziv.removesuffix(".jpg")
    mala = izvorna.copy()
    mala.thumbnail((1600, 1600))
    return {
        "tablica_1": [
            redak(d, 24, foto.bajtova),
            redak(300, 24, dpi_bajtova[300]),
            redak(600, 24, dpi_bajtova[600]),
            redak(72, 24, dpi_bajtova[72]),
        ],
        "tablica_2": [redak(d, 8, len(siva_jpg)), redak(d, 1, len(cb_png))],
        "tablica_3": [
            (f"{ime}.{nastavci[k]}", str(w), str(h), "8" if k == "GIF" else "24",
             _hr(formati[k] / 1048576), kompresije[k])
            for k in ("JPG", "JP2", "PNG", "GIF", "RAW", "TIFF")
        ],
        "slike": [
            _spremi(mala, "JPEG", d, quality=85),
            _info(p.naziv, w, h, d, 24, foto.bajtova),
            _info(f"{ime}_300.jpg", w, h, 300, 24, dpi_bajtova[300]),
            _spremi(siva.resize(mala.size), "JPEG", d, quality=85),
            _spremi(cb.resize(mala.size), "PNG", d),
        ],
    }


# --- dokument --------------------------------------------------------------------------------


def izradi(profil: Profil, foto: Fotografija | None = None,
           student: tuple[str, str, str] | None = None) -> bytes:
    """Prazan predložak (bez ``foto``) ili ispunjeni primjer za zadanu fotografiju.

    ``student`` = (ime i prezime, JMBAG, Rbr.) za naslovnicu ispunjenog primjera.
    """
    from provjera.word.jezgra import jedinice

    primjer = _primjer(foto) if foto is not None else None
    if foto is not None and student is None:
        student = ("Ana Horvat", "0000000000", str(foto.parametri.rbr))
    dokument = docx.Document()
    dokument.core_properties.title = "Vježba 4 – " + NASLOV
    dokument.core_properties.author = student[0] if student else ""
    dokument.core_properties.subject = "Osnove geoinformatike"
    _stilovi(dokument, profil)

    naslovnica = jedinice.mm_u_twips(profil.formula.naslovnica)
    _a4(dokument.sections[0], naslovnica, naslovnica, naslovnica, naslovnica)
    _naslovnica(dokument, student)

    tijelo = dokument.add_section(WD_SECTION_START.NEW_PAGE)
    f = profil.formula
    _a4(tijelo, *(jedinice.mm_u_twips(x) for x in (f.osnovica_gore, f.osnovica_dolje,
                                                    f.osnovica_lijevo, f.osnovica_desno)))
    _podnozje(tijelo)
    tekstovi = _TEKSTOVI_PRIMJERA if primjer else {}
    sirina = 14.0  # cm, unutar širine teksta (21 − 3 − 2,5 = 15,5 cm)

    def slika(i: int) -> bytes | None:
        return primjer["slike"][i] if primjer else None

    dokument.add_paragraph(profil.uloge.sazetak)
    dokument.add_paragraph(
        tekstovi.get("sazetak", "[Upiši: sažetak od 3 do 5 rečenica – cilj vježbe, postupak "
                                "i glavni zaključci.]"), style="Sažetak")

    pog = profil.uloge.poglavlja
    dokument.add_heading(pog[0], level=1)
    _upisi(dokument, "što je rasterska slika i što su rezolucija (DPI), veličina u pikselima i "
                     "dubina boje (BPP); čemu služi IrfanView.", tekstovi.get("uvod"))

    dokument.add_heading(pog[1], level=1)
    _upisi(dokument, "koju si fotografiju obrađivao/la (naziv datoteke i Rbr.) i kako si mijenjao/la "
                     "rezoluciju (Image → Resize/Resample, samo polje DPI).", tekstovi.get("parametri"))
    _slika(dokument, 1, "Izvorna fotografija", "izvornu fotografiju (Umetanje → Slike)", slika(0), sirina)
    _slika(dokument, 2, "Parametri izvorne fotografije (Image information)",
           "snimku zaslona Image information izvorne fotografije", slika(1), sirina)
    _slika(dokument, 3, "Parametri slike nakon promjene rezolucije na 300 DPI",
           "snimku zaslona Image information nakon promjene na 300 DPI", slika(2), sirina)
    _tablica(dokument, 1, "Parametri izvorne fotografije i nakon promjene rezolucije",
             STUPCI_OBRADE, RETCI_1, primjer["tablica_1"] if primjer else None)
    _upisi(dokument, "je li promjenom rezolucije na 300, 600 i 72 DPI znatno narušena ili poboljšana "
                     "kvaliteta slike i zašto? Što se promijenilo, a što nije?", tekstovi.get("rezolucija"))

    dokument.add_heading(pog[2], level=1)
    _upisi(dokument, "kako si izvornu fotografiju pretvorio/la u sivu (Image → Convert to Grayscale) i "
                     "u crno-bijelu (Image → Decrease Color Depth → 2 Colors) i u kojem si ih formatu "
                     "spremio/la.", tekstovi.get("siva"))
    _slika(dokument, 4, "Siva slika", "sivu sliku", slika(3), sirina)
    _slika(dokument, 5, "Crno-bijela slika", "crno-bijelu sliku", slika(4), sirina)
    _tablica(dokument, 2, "Parametri sive i crno-bijele slike", STUPCI_OBRADE, RETCI_2,
             primjer["tablica_2"] if primjer else None)
    _upisi(dokument, "kako su se promijenili broj boja, dubina boje i veličina datoteke?",
           tekstovi.get("siva_zakljucak"))

    dokument.add_heading(pog[3], level=1)
    _upisi(dokument, "model svog mobitela i formate slika koje podržava (npr. JPEG, HEIF/HEIC, "
                     "RAW/DNG, PNG) te zaključke.", tekstovi.get("mobitel"))

    dokument.add_heading(pog[4], level=1)
    _upisi(dokument, "kako si izvornu fotografiju spremio/la u svaki format (File → Save as) i "
                     "zatim ponovno otvorio/la.", tekstovi.get("formati"))
    _tablica(dokument, 3, "Usporedba spremanja izvorne fotografije u različitim formatima",
             STUPCI_FORMATA, RETCI_3, primjer["tablica_3"] if primjer else None)
    _upisi(dokument, "koji format daje najmanju, a koji najveću datoteku; koji formati sažimaju s "
                     "gubitkom, a koji bez gubitka kvalitete; koji je format prikladan za što.",
           tekstovi.get("formati_zakljucak"))

    dokument.add_heading(pog[5], level=1)
    _upisi(dokument, "zaključke vježbe u nekoliko rečenica.", tekstovi.get("zakljucak"))

    dokument.add_heading(pog[6], level=1)
    dokument.add_paragraph("IrfanView, službene stranice, https://www.irfanview.com/", style="Literatura")
    if not primjer:
        dokument.add_paragraph("[Upiši: ostale izvore koje si koristio/la.]", style="Literatura")

    izlaz = io.BytesIO()
    dokument.save(izlaz)
    return izlaz.getvalue()


_TEKSTOVI_PRIMJERA = {
    "sazetak": "U vježbi je fotografija obrađena u programu IrfanView: mijenjana je rezolucija, "
               "slika je pretvorena u sivu i crno-bijelu te spremljena u šest formata.",
    "uvod": "Rasterska slika sastoji se od mreže piksela. Rezolucija (DPI) određuje koliko se "
            "piksela ispisuje na jedan inč, a dubina boje koliko bitova opisuje jedan piksel.",
    "parametri": "Obrađena je osobna fotografija preuzeta za Rbr. u web provjeri. Rezolucija je "
                 "mijenjana u dijalogu Image → Resize/Resample, samo u polju DPI.",
    "rezolucija": "Promjenom rezolucije broj piksela se ne mijenja, pa kvaliteta prikaza na zaslonu "
                  "ostaje ista; mijenja se samo veličina ispisa.",
    "siva": "Siva slika izrađena je naredbom Convert to Grayscale, a crno-bijela naredbom Decrease "
            "Color Depth s dvije boje. Siva je spremljena kao JPG, a crno-bijela kao PNG.",
    "siva_zakljucak": "Siva slika ima 8 bitova po pikselu, a crno-bijela samo jedan, pa su datoteke "
                      "manje od izvorne.",
    "mobitel": "Mobitel sprema fotografije u formatima JPEG i HEIF, a u profesionalnom načinu i u "
               "formatu RAW (DNG).",
    "formati": "Izvorna fotografija spremljena je naredbom File → Save as u svakom formatu i zatim "
               "ponovno otvorena radi očitanja parametara.",
    "formati_zakljucak": "Najmanju datoteku daje JPG, a najveću RAW bez kompresije. JPG i JP2 "
                         "sažimaju s gubitkom, a PNG, GIF i TIFF bez gubitka.",
    "zakljucak": "DPI određuje veličinu ispisa, broj piksela određuje detalje, a format zapisa "
                 "određuje veličinu datoteke i gubitak kvalitete.",
}
