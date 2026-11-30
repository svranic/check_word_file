"""Prezentacija auditornih vježbi 4: rad s rasterskim slikama u IrfanViewu i opis vježbe 4.

Sadržaj prati dosadašnje slajdove („4. rad sa slikama – IrfanView“) i novi oblik zadaće:
svaki student obrađuje svoju fotografiju (Rbr.), rezultate upisuje u tablice tehničkog
izvješća (predložak iz ``python -m provjera.word vjezba-4``), a web provjera uspoređuje
tablice sa svojstvima fotografije. Primjeri slika izrađuju se iz osnovnih CC0 fotografija.
"""

import io

from PIL import Image
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from provjera.powerpoint.adapteri import predlozak
from provjera.powerpoint.adapteri.auditorne import (
    X0,
    Y0,
    Y1,
    T,
    _animacije,
    _kartica,
    _krug,
    _mreza,
    _natuknice,
    _oblik,
    _okvir,
    _ph,
    _pogreske_mreza,
    _popis,
    _postupak,
    _run,
    _slajd,
    _strelica,
    _zavrsni,
    naslovni,
    zavrsi,
)
from provjera.powerpoint.jezgra import predlozak as p
from provjera.word.adapteri.vjezba_4 import ZADACI
from provjera.word.jezgra import fotografija

POVEZNICA = "https://provjera-word.streamlit.app/"
SJEME_PRIMJERA = 20261130
RBR_PRIMJERA = 6  # ilustracija: zimska ulica (Čakovec) dobro pokazuje sivu i crno-bijelu sliku


def _primjeri() -> dict[str, bytes]:
    """Umanjena fotografija u boji, siva i crno-bijela (1 BPP, Floyd–Steinberg kao IrfanView)."""
    foto = fotografija.izradi(RBR_PRIMJERA, SJEME_PRIMJERA)
    with Image.open(io.BytesIO(foto.podaci)) as slika:
        slika.load()
        mala = slika.copy()
    mala.thumbnail((900, 900))
    izlaz = {}
    for ime, verzija in (("boja", mala), ("siva", mala.convert("L")), ("cb", mala.convert("1"))):
        spremnik = io.BytesIO()
        verzija.convert("RGB").save(spremnik, "JPEG", quality=88)
        izlaz[ime] = spremnik.getvalue()
    return izlaz


def _slika(s, podaci: bytes, x, y, w, h, ime: str):
    """Slika upisana u okvir (w × h) bez izobličenja, centrirana."""
    with Image.open(io.BytesIO(podaci)) as im:
        omjer = im.width / im.height
    if w / h > omjer:
        sw, sh = h * omjer, h
    else:
        sw, sh = w, w / omjer
    slika = s.shapes.add_picture(io.BytesIO(podaci), Inches(x + (w - sw) / 2), Inches(y + (h - sh) / 2),
                                 Inches(sw), Inches(sh))
    slika.name = ime
    return slika


def _tablica(s, x, y, w, retci, sirine, *, sz=14, visina_retka=0.42, ime="Tablica"):
    """Jednostavna tablica: prvi redak je zaglavlje; ``sirine`` su udjeli širine stupaca."""
    oblik = s.shapes.add_table(len(retci), len(retci[0]), Inches(x), Inches(y), Inches(w),
                               Inches(visina_retka * len(retci)))
    oblik.name = ime
    t = oblik.table
    ukupno = sum(sirine)
    for i, udio in enumerate(sirine):
        t.columns[i].width = Inches(w * udio / ukupno)
    for r, redak in enumerate(retci):
        for c, tekst in enumerate(redak):
            celija = t.cell(r, c)
            celija.margin_left = celija.margin_right = Inches(0.08)
            celija.margin_top = celija.margin_bottom = Inches(0.03)
            tf = celija.text_frame
            tf.word_wrap = True
            tf.paragraphs[0].text = ""
            _run(tf.paragraphs[0], tekst, sz, T.BACKGROUND_1 if r == 0 else T.TEXT_1, b=r == 0 or c == 0)
    return oblik


# --- teorija -------------------------------------------------------------------------------


def _sto_je(prs, W) -> None:
    s = _slajd(prs, p.DVA_SADRZAJA, "Što je IrfanView?", biljeske=(
        "Pokazati stranicu irfanview.com: preuzimanje 64-bitne inačice i paketa PlugIns. "
        "Bez plugina IrfanView ne sprema JP2 i ne otvara sve RAW formate."))
    _natuknice(_ph(s, 1), [
        "Brz i besplatan preglednik slika za Windows",
        "Pregled, obrada i pretvorba grafičkih formata",
        "Besplatan za nekomercijalnu upotrebu",
        "Preuzimanje: www.irfanview.com",
        "Instalirajte i paket PlugIns (JP2, RAW)",
    ])
    desno = _ph(s, 2)
    x, w = desno.left / 914400, desno.width / 914400
    desno._element.getparent().remove(desno._element)
    kartice = [
        ("Image → Information", "parametri slike (tipka I)"),
        ("Image → Resize/Resample", "rezolucija i veličina (Ctrl+R)"),
        ("File → Save as", "spremanje u drugi format (S)"),
    ]
    for i, (okv, (naslov, tekst)) in enumerate(zip(_mreza(3, 1, x, Y0 + 0.1, w, 5.1), kartice, strict=True)):
        _kartica(s, *okv, naslov, tekst, ime=f"Naredba {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=18)


def _rasterska(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Rasterska slika", biljeske=(
        "Fotografija je mreža piksela. Četiri parametra iz Image information upisuju se u "
        "tablice izvješća."))
    pojmovi = [
        ("Veličina u pikselima", "širina × visina, npr. 3200 × 2400 px\nodređuje količinu detalja"),
        ("Rezolucija (DPI)", "broj piksela po inču (2,54 cm) pri ispisu\nne mijenja piksele slike"),
        ("Dubina boje (BPP)", "bitova po pikselu: 24 = 16,7 milijuna boja\n8 = 256 boja (siva), 1 = 2 boje"),
        ("Veličina datoteke (MB)", "ovisi o pikselima, dubini boje\ni formatu (kompresiji)"),
    ]
    oblici = []
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(4, 2, X0, Y0, W - 2 * X0, 3.7), pojmovi, strict=True)):
        oblici.append(_kartica(s, *okv, naslov, opis, ime=f"Pojam {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=18))
    formula = _oblik(s, MSO_SHAPE.ROUNDED_RECTANGLE, X0, Y0 + 4.05, W - 2 * X0, 1.2, ime="Veličina ispisa",
                     ispuna=T.TEXT_2)
    formula.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    o = formula.text_frame.paragraphs[0]
    o.alignment = PP_ALIGN.CENTER
    _run(o, "Veličina ispisa (cm) = broj piksela / DPI × 2,54", 26, T.BACKGROUND_1, b=True)
    _animacije(s, [[formula]])


def _dpi(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Rezolucija (DPI) i veličina ispisa", biljeske=(
        "Ista slika od 3200 piksela: mijenja se samo podatak o rezoluciji. Na zaslonu se kvaliteta "
        "ne mijenja; ispisana slika je veća ili manja. Odgovor na pitanje iz zadatka: kvaliteta "
        "nije narušena ni poboljšana jer broj piksela ostaje isti."))
    primjeri = [(72, "112,9 cm"), (300, "27,1 cm"), (600, "13,5 cm")]
    najveca = 112.9
    sirina_trake = W - 2 * X0 - 3.6
    for i, (dpi, cm) in enumerate(primjeri):
        y = Y0 + 0.2 + i * 1.15
        oznaka = _okvir(s, X0, y, 2.0, 0.8, ime=f"DPI {dpi}", sidro=MSO_ANCHOR.MIDDLE)
        _run(oznaka.text_frame.paragraphs[0], f"{dpi} DPI", 24, T.TEXT_2, b=True)
        duljina = max(sirina_trake * float(cm.split()[0].replace(",", ".")) / najveca, 0.6)
        traka = _oblik(s, MSO_SHAPE.RECTANGLE, X0 + 2.1, y + 0.1, duljina, 0.6, ime=f"Ispis {dpi}",
                       ispuna=T.ACCENT_4 if dpi == 72 else T.ACCENT_1, zaobljenje=None)
        traka.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        natpis = _okvir(s, X0 + 2.2 + duljina, y, 1.5, 0.8, ime=f"Duljina {dpi}", sidro=MSO_ANCHOR.MIDDLE)
        _run(natpis.text_frame.paragraphs[0], cm, 20, T.TEXT_1, b=True)
    _popis(s, X0, Y0 + 3.8, W - 2 * X0, Y1 - Y0 - 3.8, [
        "Primjer: širina 3200 px – broj piksela je u sva tri slučaja isti",
        "Veći DPI: manja ispisana slika, gušće točke",
        "Kvaliteta na zaslonu ne mijenja se – mijenja se samo podatak o ispisu",
    ], ime="Zaključak DPI", sz=20, razmak=8)


def _dubina_boje(prs, W, primjeri) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Dubina boje: u boji, siva, crno-bijela", biljeske=(
        "Ista fotografija u tri dubine boje. Crno-bijela slika ima samo dvije boje; dojam sivih "
        "tonova daje raspršivanje (Floyd-Steinberg dithering)."))
    cw = (W - 2 * X0 - 0.6) / 3
    oblici = []
    for i, (kljuc, naslov, opis) in enumerate((
        ("boja", "U boji – 24 BPP", "16,7 milijuna boja"),
        ("siva", "Siva – 8 BPP", "256 nijansi sive · Ctrl+G"),
        ("cb", "Crno-bijela – 1 BPP", "2 boje · Decrease Color Depth"),
    )):
        x = X0 + i * (cw + 0.3)
        slika = _slika(s, primjeri[kljuc], x, Y0, cw, 3.5, f"Primjer {naslov}")
        kartica = _kartica(s, x, Y0 + 3.7, cw, 1.4, naslov, opis, ime=f"Opis {i + 1}",
                           sidro=MSO_ANCHOR.MIDDLE, sz=18)
        oblici.append([slika, kartica])
    _animacije(s, oblici[1:])


def _formati(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Formati zapisa slike", biljeske=(
        "S gubitkom: dio podataka se trajno odbacuje radi manje datoteke. Bez gubitka: slika se "
        "može točno vratiti. RAW iz IrfanViewa je neobrađen niz piksela: širina × visina × 3 bajta."))
    formati = [
        ("JPG", "s gubitkom · 24 BPP\nfotografije, web, mobitel"),
        ("JP2 (JPEG 2000)", "s gubitkom ili bez · 24 BPP\nbolji omjer kvalitete i veličine"),
        ("PNG", "bez gubitka · do 32 BPP\ngrafike, snimke zaslona"),
        ("GIF", "bez gubitka · najviše 256 boja (8 BPP)\njednostavne grafike, animacije"),
        ("RAW", "bez kompresije\nveličina = širina × visina × 3 B"),
        ("TIFF", "bez gubitka (LZW) ili bez kompresije\nskeniranje, tisak, GIS (GeoTIFF)"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 3, X0, Y0, W - 2 * X0, Y1 - Y0 - 0.9), formati,
                                                   strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Format {naslov}", sidro=MSO_ANCHOR.MIDDLE, sz=17)
    mob = _okvir(s, X0, Y1 - 0.7, W - 2 * X0, 0.6, ime="Mobitel", sidro=MSO_ANCHOR.MIDDLE)
    _run(mob.text_frame.paragraphs[0], "Mobiteli: ", 20, T.TEXT_2, b=True)
    _run(mob.text_frame.paragraphs[0], "JPEG, HEIF/HEIC (manja datoteka), RAW/DNG (profesionalni način)", 20)


def _information(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Image information → tablica izvješća", biljeske=(
        "Svaki redak prozora Image information ima svoj stupac u tablici izvješća. Snimku zaslona "
        "prozora (Alt+PrtSc ili Win+Shift+S) umetnite u izvješće."))
    retci = [
        ("Image information (tipka I)", "Stupac u tablici", "Primjer"),
        ("Resolution", "Rezolucija (DPI)", "254"),
        ("Original size (Pixels)", "Širina (px), Visina (px)", "3200 i 1802"),
        ("Print size (from DPI)", "Veličina ispisa (cm)", "32,0 × 18,0"),
        ("Original colors (BitsPerPixel)", "Boje (BPP)", "24"),
        ("Disk size", "Veličina datoteke (MB)", "1,61"),
    ]
    _tablica(s, X0, Y0 + 0.1, W - 2 * X0, retci, (4, 3.4, 2), sz=20, visina_retka=0.62, ime="Preslikavanje")
    savjet = _okvir(s, X0, Y1 - 1.0, W - 2 * X0, 0.9, ime="Savjet", sidro=MSO_ANCHOR.MIDDLE)
    _run(savjet.text_frame.paragraphs[0], "Parametre očitajte iz spremljene i ponovno otvorene datoteke!", 22,
         T.ACCENT_1, b=True)


def _resample(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Promjena rezolucije: Resize/Resample", biljeske=(
        "U zadatku se mijenja samo DPI. Ako se promijene Width/Height, mijenja se broj piksela i "
        "provjera će javiti da širina i visina ne odgovaraju fotografiji."))
    koraci = [
        "Otvorite izvornu fotografiju (File → Open)",
        "Image → Resize/Resample (Ctrl+R)",
        "Polje DPI: upišite 300 (zatim 600, 72)",
        "Width i Height ne mijenjajte",
        "File → Save as → JPG, npr. …_300.jpg",
        "Zatvorite, ponovno otvorite i pritisnite I",
    ]
    oblici = []
    for i, (okv, tekst) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0), koraci, strict=True)):
        x, y, w, h = okv
        oblici.append(_kartica(s, x, y, w, h, "", tekst, ime=f"Korak {i + 1}", uvlaka=0.8,
                               sidro=MSO_ANCHOR.MIDDLE, sz=20))
        _krug(s, x + 0.2, y + h / 2 - 0.3, 0.6, str(i + 1), ime=f"Broj {i + 1}")
    oblici[3].fill.fore_color.theme_color = T.ACCENT_6


def _siva_cb(prs, W) -> None:
    s = _slajd(prs, p.DVA_SADRZAJA, "Siva i crno-bijela slika", biljeske=(
        "JPG ne može spremiti 1 bit po pikselu: crno-bijela slika spremljena kao JPG ponovno se "
        "otvara kao siva (8 BPP). Zato crno-bijelu spremamo kao PNG."))
    _natuknice(_ph(s, 1), [
        "Izvorna fotografija → Image → Convert to Grayscale (Ctrl+G)",
        "Spremite kao JPG",
        "Rezultat: 256 boja, 8 BPP",
    ], naslov="Siva slika")
    _natuknice(_ph(s, 2), [
        "Izvorna fotografija → Image → Decrease Color Depth",
        "2 Colors (black/white) (1 BPP)",
        "Spremite kao PNG (JPG ne čuva 1 BPP)",
    ], naslov="Crno-bijela slika")


# --- vježba 4 ----------------------------------------------------------------------------


def _odjeljak(prs) -> None:
    s = _slajd(prs, p.ODJELJAK, "Vježba 4 – Tehničko izvješće")
    _ph(s, 1).text_frame.text = "Tvoja fotografija, tablice parametara i web provjera"


def _zadatak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Zadatak", biljeske=(
        "Svatko dobiva drugu fotografiju (drugačije dimenzije i DPI), pa su i vrijednosti u "
        "tablicama za svakoga drugačije."))
    brojke = [("1", "osobna fotografija"), ("3", "tablice parametara"), ("≥ 5", "slika s opisima"),
              ("7", "poglavlja izvješća")]
    for i, (okv, (broj, opis)) in enumerate(zip(_mreza(4, 4, X0, Y0, W - 2 * X0, 1.9), brojke, strict=True)):
        o = _kartica(s, *okv, broj, opis, ime=f"Zahtjev {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=16,
                     boja_naslova=T.ACCENT_1)
        o.text_frame.paragraphs[0].runs[0].font.size = Pt(40)
        for odlomak in o.text_frame.paragraphs:
            odlomak.alignment = PP_ALIGN.CENTER
    _popis(s, X0, Y0 + 2.3, W - 2 * X0, Y1 - Y0 - 2.3, [
        "Obradite svoju fotografiju u IrfanViewu: rezolucija, siva i crno-bijela slika, formati",
        "Rezultate upišite u tablice predloška GiG_OG_Vjezba_4_predlozak.docx",
        "Dodajte snimke zaslona Image information i slike, zapišite zaključke",
        "Spremite kao Ime_Prezime_GiG_OG_Vjezba_4.docx i predajte u e-učenju",
    ], ime="Opis zadatka", sz=20, razmak=10)


def _tvoja_fotografija(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Tvoja fotografija", biljeske=(
        f"Web provjera: {POVEZNICA}. Rbr. je redni broj s popisa studenata. Fotografija se ne "
        "snima mobitelom: svi rade s dodijeljenom, da bi se tablice mogle provjeriti."))
    koraci = [
        ("Web provjera", "otvorite stranicu provjere\ni odaberite Vježbu 4"),
        ("Upišite Rbr.", "svoj redni broj\ns popisa studenata"),
        ("Preuzmite", "GiG_OG_Vjezba_4_\nfotografija_Rbr.jpg"),
        ("Obradite", "u IrfanViewu, samo\nsvoju fotografiju"),
    ]
    cw = (W - 2 * X0 - 3 * 0.55) / 4
    oblici = []
    for i, (naslov, opis) in enumerate(koraci):
        x = X0 + i * (cw + 0.55)
        oblici.append(_kartica(s, x, Y0 + 0.2, cw, 2.2, naslov, opis, ime=f"Korak {i + 1}",
                               sidro=MSO_ANCHOR.MIDDLE, sz=18,
                               ispuna=T.TEXT_2 if i == 1 else T.BACKGROUND_2,
                               boja_naslova=T.BACKGROUND_1 if i == 1 else T.TEXT_2,
                               boja_teksta=T.BACKGROUND_1 if i == 1 else T.TEXT_1))
        if i < 3:
            _strelica(s, x + cw + 0.08, Y0 + 1.05, 0.4, 0.45, ime=f"Strelica {i + 1}")
    _popis(s, X0, Y0 + 2.8, W - 2 * X0, Y1 - Y0 - 2.8, [
        "Svaka fotografija ima drugačiju veličinu u pikselima i rezoluciju (DPI)",
        "Provjera uspoređuje vaše tablice s parametrima vaše fotografije",
        "Tuđa ili vlastita fotografija s mobitela ne prolazi provjeru",
    ], ime="Napomene", sz=20, razmak=10)
    _animacije(s, [oblici[1:2], oblici[2:]])


def _tablica_zadataka(prs, W, od: int, do: int, oznaka: str) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, f"Tablica zadataka ({oznaka})", biljeske=(
        "Ista tablica je u opisu zadaće (GiG_OG_Vjezba_4_Zadaca.docx). Svaka obrada počinje od "
        "izvorne fotografije."))
    retci = [("Br.", "Zadatak", "Naredba u IrfanViewu", "Gdje u izvješću")]
    retci += [(br, zadatak, naredba, gdje) for br, zadatak, naredba, _, gdje in ZADACI[od:do]]
    _tablica(s, X0, Y0, W - 2 * X0, retci, (0.6, 2.6, 6.2, 2.4), sz=16, visina_retka=0.8,
             ime=f"Zadaci {oznaka}")


def _struktura(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Struktura izvješća", biljeske=(
        "Predložak već ima stilove, numeraciju, margine i broj stranice kao u Vježbi 1. "
        "Nazive poglavlja ne mijenjajte – provjera ih traži po nazivu."))
    dijelovi = [
        ("Naslovnica", "ime, JMBAG, Rbr."), ("Sažetak", "bez broja"),
        ("1. Uvod", ""), ("2. Parametri slike i promjena rezolucije", "Slike 1–3, Tablica 1"),
        ("3. Siva i crno-bijela slika", "Slike 4–5, Tablica 2"), ("4. Formati slika na mobitelu", ""),
        ("5. Usporedba formata zapisa", "Tablica 3"), ("6. Zaključak", ""), ("7. Literatura", ""),
    ]
    oblici = []
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(9, 3, X0, Y0, W - 2 * X0, Y1 - Y0, 0.25),
                                                   dijelovi, strict=True)):
        oblici.append(_kartica(s, *okv, naslov, opis, ime=f"Dio {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=16,
                               ispuna=T.TEXT_2 if i == 0 else T.BACKGROUND_2,
                               boja_naslova=T.BACKGROUND_1 if i == 0 else T.TEXT_2,
                               boja_teksta=T.BACKGROUND_1 if i == 0 else T.TEXT_1))
    _animacije(s, [oblici[2:5], oblici[5:]])


def _tablice(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Tablice u izvješću", biljeske=(
        "Brojeve upisujte s decimalnim zarezom ili točkom; veličinu ispisa kao „32,0 × 18,0“. "
        "Zaglavlja i prvi stupac tablica ne mijenjajte."))
    retci = [
        ("Slika", "DPI", "Širina (px)", "Visina (px)", "Ispis (cm)", "Boje (BPP)", "Datoteka (MB)"),
        ("Izvorna fotografija", "254", "3200", "1802", "32,0 × 18,0", "24", "1,61"),
        ("Rezolucija 300 DPI", "300", "3200", "1802", "27,1 × 15,3", "24", "1,20"),
        ("Siva slika", "254", "3200", "1802", "32,0 × 18,0", "8", "1,10"),
    ]
    opis = _okvir(s, X0, Y0, W - 2 * X0, 0.5, ime="Opis tablice")
    opis.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    _run(opis.text_frame.paragraphs[0], "Tablica 1. Parametri izvorne fotografije i nakon promjene rezolucije",
         16, T.TEXT_1)
    _tablica(s, X0, Y0 + 0.55, W - 2 * X0, retci, (2.6, 1, 1.3, 1.3, 1.7, 1.2, 1.5), sz=16,
             visina_retka=0.55, ime="Primjer tablice")
    _popis(s, X0, Y0 + 3.0, W - 2 * X0, Y1 - Y0 - 3.0, [
        "Tablica centrirana; opis „Tablica n.“ iznad: Reference → Umetni opis",
        "Upišite vrijednosti iz Image information svake spremljene datoteke",
        "Širina i visina u pikselima ostaju iste u svim retcima – mijenjaju se DPI, boje i MB",
    ], ime="Pravila tablica", sz=20, razmak=10)


def _slike(prs, W) -> None:
    s = _slajd(prs, p.DVA_SADRZAJA, "Slike i snimke zaslona", biljeske=(
        "Provjera traži barem pet slika u retku s tekstom, bez izobličenja, s opisom ispod "
        "(brojevi redom), i među njima vašu izvornu fotografiju."))
    _natuknice(_ph(s, 1), [
        "Snimka prozora: Alt+PrtSc",
        "Dio zaslona: Win+Shift+S",
        "Umetanje → Slike → Ovaj uređaj",
        "Veličinu mijenjajte kutnim hvatačem",
    ], naslov="Umetanje")
    _natuknice(_ph(s, 2), [
        "Slika u retku s tekstom, centrirana",
        "Opis ispod: Reference → Umetni opis (polje, ne upisan tekst)",
        "Na opis se upućuje unakrsnom referencom",
        "Slika ne prelazi margine",
    ], naslov="Pravila")


_KORACI_1 = [
    ("Predložak i fotografija", "otvorite GiG_OG_Vjezba_4_predlozak.docx; u web provjeri preuzmite svoju fotografiju"),
    ("Naslovnica", "ime i prezime, JMBAG, Rbr. fotografije, mjesec i godina"),
    ("Rezolucija", "izvorna, 300, 600 i 72 DPI → Tablica 1, Slike 1–3"),
    ("Siva i crno-bijela", "Ctrl+G (JPG), 2 Colors (PNG) → Tablica 2, Slike 4–5"),
]
_KORACI_2 = [
    ("Mobitel", "formati slika vašeg mobitela → poglavlje 4"),
    ("Formati", "JPG, JP2, PNG, GIF, RAW, TIF → Tablica 3"),
    ("Tekst", "sažetak, odgovori na pitanja, zaključak; obrišite sve upute [Upiši …]"),
    ("Provjera i predaja", "web provjera s istim Rbr., zatim predaja u e-učenju"),
]


def _provjera(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Što se provjerava", biljeske=(
        f"Prije predaje provjerite datoteku na {POVEZNICA} (Vježba 4, isti Rbr.)."))
    lw = (W - 2 * X0 - 0.4) * 0.6
    stavke = [
        "Naziv Ime_Prezime_GiG_OG_Vjezba_4.docx",
        "Postavke kao u Vježbi 1 (stilovi, margine, broj stranice)",
        "Naslovnica s naslovom i vašim podacima",
        "Barem 5 slika: u retku, centrirane, neizobličene",
        "Vaša izvorna fotografija u izvješću",
        "Opisi kao polja (Umetni opis), centrirane tablice",
        "Vrijednosti u tablicama odgovaraju fotografiji",
        "Bez uputa iz predloška i praznih redaka",
    ]
    _oblik(s, MSO_SHAPE.ROUNDED_RECTANGLE, X0, Y0, lw, Y1 - Y0, ime="Podloga pravila", zaobljenje=0.04)
    _popis(s, X0 + 0.2, Y0 + 0.1, lw - 0.4, Y1 - Y0 - 0.2, stavke, ime="Pravila", sz=18, znak="✓",
           boja_znaka="accent5", razmak=6, naslov="Provjerava se", oznake=False)
    rx = X0 + lw + 0.4
    _kartica(s, rx, Y0, W - X0 - rx, Y1 - Y0, "Web provjera",
             f"{POVEZNICA}\n\nodaberite Vježbu 4, upišite Rbr. i učitajte .docx\n\n"
             "provjera ne otkriva točne vrijednosti – očitajte ih u IrfanViewu",
             ime="Web provjera", sidro=MSO_ANCHOR.MIDDLE, sz=16)


_POGRESKE = [
    ("Promijenjeni pikseli", "kod Resample mijenjajte samo DPI"),
    ("Tuđa fotografija", "koristite fotografiju za svoj Rbr."),
    ("Obrada obrađene slike", "svaki zadatak iz izvorne fotografije"),
    ("C/B spremljena kao JPG", "crno-bijelu spremite kao PNG (1 BPP)"),
    ("Parametri prije spremanja", "spremite, zatvorite, ponovno otvorite"),
    ("Razvučene slike", "veličinu mijenjajte kutnim hvatačem"),
]


def izradi(omjer: str) -> bytes:
    """Prezentacija auditornih vježbi 4 u omjeru ``"16:9"`` ili ``"4:3"`` (sadržaj je za 16:9)."""
    prs = predlozak.osnova(omjer)
    W = predlozak.sirina_in(omjer)
    prs.core_properties.title = "Rad sa slikama – IrfanView"
    prs.core_properties.subject = "Osnove geoinformatike – auditorne vježbe"
    prs.core_properties.author = "doc. dr. sc. Saša Vranić"

    naslovni(prs, "Rad sa slikama – IrfanView", (
        "Cilj vježbe: razumjeti parametre rasterske slike (pikseli, DPI, dubina boje, format) i "
        "zapisati ih u tehničko izvješće."))
    _sto_je(prs, W)
    _rasterska(prs, W)
    _dpi(prs, W)
    _dubina_boje(prs, W, _primjeri())
    _formati(prs, W)
    _information(prs, W)
    _resample(prs, W)
    _siva_cb(prs, W)
    _odjeljak(prs)
    _zadatak(prs, W)
    _tvoja_fotografija(prs, W)
    _tablica_zadataka(prs, W, 0, 5, "1/2")
    _tablica_zadataka(prs, W, 5, 10, "2/2")
    _struktura(prs, W)
    _tablice(prs, W)
    _slike(prs, W)
    _postupak(prs, W, _KORACI_1, 1, "1/2")
    _postupak(prs, W, _KORACI_2, 5, "2/2")
    _provjera(prs, W)
    _pogreske_mreza(prs, W, _POGRESKE)
    _zavrsni(prs)
    return zavrsi(prs)
