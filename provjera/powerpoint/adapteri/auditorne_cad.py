"""Prezentacija auditornih vježbi 5: osnove CAD-a (AutoCAD) i kopija katastarskog plana prema modelu DKP.

Sadržaj: sučelje i naredbeni redak, koordinate (HTRS96/TM ↔ AutoCAD X/Y, apsolutne, relativne i
polarne) i kutovi, naredbe crtanja i konstrukcije, slojevi (boja iz indeksa i palete boja, tip
linije iz .lin datoteke, debljina, ispis), blokovi s atributima, šrafure, model i layout,
viewport u mjerilu, CTB (tablica stilova ispisa) i ispis u PDF, spremanje u DXF te opis i
postupak vježbe 5. Slike crteža izrađuju se iz nastavničkog rješenja (isti kod kao provjera).
"""

import io
import math
from pathlib import Path

import ezdxf
from PIL import Image, ImageDraw
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Pt

from provjera.cad.adapteri import pregled, rjesenje
from provjera.cad.jezgra import podaci as podaci_cad
from provjera.cad.jezgra import profil as profil_cad
from provjera.cad.jezgra import slojevi
from provjera.cad.jezgra.podaci import broj_hr
from provjera.powerpoint.adapteri import predlozak
from provjera.powerpoint.adapteri.auditorne import (
    X0,
    Y0,
    Y1,
    T,
    _animacije,
    _kartica,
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
from provjera.powerpoint.adapteri.auditorne_irfanview import _slika, _tablica
from provjera.powerpoint.jezgra import predlozak as p
from provjera.zajednicko import geodezija

POVEZNICA = "https://provjera-word.streamlit.app/"
PROFIL = Path(__file__).resolve().parents[3] / "profili" / "cad" / "vjezba_5.toml"
RBR_PRIMJERA = 1


def _podaci() -> podaci_cad.OsobniPodaci:
    profil = profil_cad.ucitaj(PROFIL.read_bytes())
    return podaci_cad.izradi(RBR_PRIMJERA, profil.podaci)


# --- slike -------------------------------------------------------------------------------------


def _png(slika: Image.Image) -> bytes:
    izlaz = io.BytesIO()
    slika.save(izlaz, "PNG")
    return izlaz.getvalue()


def _sredina(podaci) -> tuple[float, float]:
    tocke = [t.tocka for t in podaci.tocke + podaci.osnova]
    return ((min(t[0] for t in tocke) + max(t[0] for t in tocke)) / 2,
            (min(t[1] for t in tocke) + max(t[1] for t in tocke)) / 2)


def _slike(podaci) -> dict[str, bytes]:
    doc = rjesenje.izradi_dokument(podaci, ime="Ime Prezime", jmbag="0123456789", datum="prosinac 2026.")
    s = _sredina(podaci)
    slike = {
        "kkp": _png(pregled.layout_png(doc, dpi=130)),
        "zaslon": _png(pregled.model_png(doc, s, 82, 62, px_m=11)),
        "ispis": _png(pregled.model_png(doc, s, 82, 62, px_m=11, ispis=True)),
        "konstrukcija": _png(_konstrukcija(podaci)),
        "kutovi": _png(_kutovi()),
    }
    return slike


def _konstrukcija(podaci) -> Image.Image:
    """Zgrada 1: paralele s regulacijskom linijom i međom 1–6, sjecište Z1 i pravokutnik."""
    doc = ezdxf.new("R2000")
    msp = doc.modelspace()
    for ime, boja in (("1_kc_medja", 3), ("pomocne", 1), ("2_zg", 4), ("8_tocke", 190)):
        doc.layers.add(ime, color=boja)
    t = {b: podaci.tocka(b) for b in ("1", "2", "5", "6", "3")}
    for a, b in (("1", "2"), ("2", "5"), ("5", "6"), ("6", "1"), ("2", "3")):
        msp.add_line(t[a], t[b], dxfattribs={"layer": "1_kc_medja"})
    z = podaci.zgrade[0].vrhovi
    smjer = podaci.smjer_regulacije
    u = (math.sin(math.radians(smjer)), math.cos(math.radians(smjer)))
    v = (math.sin(math.radians(smjer - 90)), math.cos(math.radians(smjer - 90)))
    r = podaci.z1_od_regulacije
    a = (t["1"][0] + v[0] * r - u[0] * 3, t["1"][1] + v[1] * r - u[1] * 3)
    b = (t["2"][0] + v[0] * r + u[0] * 2, t["2"][1] + v[1] * r + u[1] * 2)
    msp.add_line(a, b, dxfattribs={"layer": "pomocne"})
    w = (t["6"][0] - t["1"][0], t["6"][1] - t["1"][1])
    d = math.hypot(*w)
    w = (w[0] / d, w[1] / d)
    n = (w[1], -w[0])
    if n[0] * (t["2"][0] - t["1"][0]) + n[1] * (t["2"][1] - t["1"][1]) < 0:
        n = (-n[0], -n[1])
    s = podaci.z1_od_medje
    c = (t["1"][0] + n[0] * s - w[0] * 3, t["1"][1] + n[1] * s - w[1] * 3)
    e = (t["6"][0] + n[0] * s, t["6"][1] + n[1] * s)
    msp.add_line(c, e, dxfattribs={"layer": "pomocne"})
    msp.add_lwpolyline(z, close=True, dxfattribs={"layer": "2_zg"})
    sredina = ((t["1"][0] + t["2"][0] + t["5"][0] + t["6"][0]) / 4, (t["1"][1] + t["2"][1] + t["5"][1] + t["6"][1]) / 4)
    slika = pregled.model_png(doc, sredina, 46, 46, px_m=13)
    crtaj = ImageDraw.Draw(slika)
    font = pregled._font(22, False)

    def px(tocka):
        return ((tocka[0] - sredina[0]) * 13 + slika.width / 2, slika.height / 2 - (tocka[1] - sredina[1]) * 13)

    for oznaka, tocka in (("1", t["1"]), ("2", t["2"]), ("5", t["5"]), ("6", t["6"]), ("Z1", z[0])):
        x, y = px(tocka)
        crtaj.ellipse([x - 5, y - 5, x + 5, y + 5], fill=(255, 255, 255))
        crtaj.text((x + 8, y - 8), oznaka, fill=(255, 255, 255), font=font, anchor="ls")
    return slika


def _kutovi() -> Image.Image:
    """Geodetski smjerni kut (od N, u smjeru kazaljke) i kut u AutoCAD-u (od X, suprotno kazaljci)."""
    w, h = 1300, 600
    slika = Image.new("RGB", (w, h), "white")
    c = ImageDraw.Draw(slika)
    font = pregled._font(34, False)
    mali = pregled._font(28, False)
    plava, crvena, siva = (31, 78, 121), (192, 30, 46), (90, 90, 90)
    for i, (naslov, os_x, os_y, pocetak, oznaka, opis) in enumerate((
        ("Geodezija (HTRS96/TM)", "Y (E)", "X (N)", -90, "ν – smjerni kut", "od sjevera, u smjeru kazaljke"),
        ("AutoCAD", "X", "Y", 0, "α = 90° − ν", "od osi X, suprotno kazaljci"),
    )):
        ox, oy = 200 + i * 660, 370
        c.line([ox - 30, oy, ox + 260, oy], fill=siva, width=4)
        c.line([ox, oy + 30, ox, oy - 260], fill=siva, width=4)
        c.polygon([(ox + 260, oy - 10), (ox + 280, oy), (ox + 260, oy + 10)], fill=siva)
        c.polygon([(ox - 10, oy - 260), (ox, oy - 280), (ox + 10, oy - 260)], fill=siva)
        c.text((ox + 285, oy + 10), os_x, fill=siva, font=mali)
        c.text((ox + 15, oy - 300), os_y, fill=siva, font=mali)
        kut = math.radians(30)  # smjer prema „istok-sjeveroistok”: ν = 60°, α = 30°
        kx, ky = ox + 230 * math.cos(kut), oy - 230 * math.sin(kut)
        c.line([ox, oy, kx, ky], fill=plava, width=6)
        c.ellipse([kx - 9, ky - 9, kx + 9, ky + 9], fill=plava)
        if i == 0:
            c.arc([ox - 120, oy - 120, ox + 120, oy + 120], start=-90, end=-30, fill=crvena, width=5)
            c.text((ox + 45, oy - 175), "ν = 60°", fill=crvena, font=font)
        else:
            c.arc([ox - 120, oy - 120, ox + 120, oy + 120], start=-30, end=0, fill=crvena, width=5)
            c.text((ox + 130, oy - 75), "α = 30°", fill=crvena, font=font)
        c.text((ox - 60, 20), naslov, fill=plava, font=font)
        c.text((ox - 60, 450), oznaka, fill=crvena, font=font)
        c.text((ox - 60, 505), opis, fill=siva, font=mali)
    return slika


# --- teorija ------------------------------------------------------------------------------------


def _cilj(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Što ćete naučiti", biljeske=(
        "Vježba povezuje osnove CAD-a s geodetskom praksom: kopija katastarskog plana izrađuje se "
        "prema Tehničkim specifikacijama za izradu DKP i DGE (DGU)."))
    kartice = [
        ("Crtanje po koordinatama", "apsolutne, relativne i polarne\nkoordinate u HTRS96/TM"),
        ("Konstrukcije", "OFFSET, sjecište, TRIM, LENGTHEN\nparalele i okomice"),
        ("Slojevi DKP", "boja, tip linije, debljina\npalete boja i .lin datoteke"),
        ("Blokovi s atributima", "broj čestice, zgrade, točke\numetanje u mjerilu"),
        ("Layout i viewport", "list papira, zaglavlje\nmjerilo 1:500"),
        ("CTB i ispis u PDF", "boja na zaslonu → crna linija\nzadane debljine na papiru"),
    ]
    for i, (okv, (naslov, tekst)) in enumerate(zip(_mreza(6, 3 if W > 12 else 2, X0, Y0, W - 2 * X0, Y1 - Y0),
                                                    kartice, strict=True)):
        _kartica(s, *okv, naslov, tekst, ime=f"Cilj {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17)


def _cad_dkp(prs, W) -> None:
    s = _slajd(prs, p.DVA_SADRZAJA, "CAD i digitalni katastarski plan", biljeske=(
        "DKP se vodi u ZIS-u; geodetski elaborati predaju se kao DWG/DXF prema strukturi slojeva iz TS. "
        "Zato je važno strogo poštovati imena slojeva, boje i blokove."))
    _natuknice(_ph(s, 1), [
        "CAD: računalom podržano crtanje (Computer-Aided Design)",
        "Crta se u stvarnoj veličini: 1 jedinica = 1 m",
        "AutoCAD: DWG (izvorni) i DXF (razmjenski, tekstni) format",
        "DKP: digitalni katastarski plan u vektorskom obliku",
    ], naslov="CAD")
    _natuknice(_ph(s, 2), [
        "Tehničke specifikacije za izradu DKP i DGE (v3.0)",
        "Propisani slojevi, boje i tipovi linija (tablica 1a)",
        "Atributni blokovi: kc, zg, tocke … (tablica 2.2)",
        "Razmjenski format: AutoCAD 2000 DXF",
        "Ispis: kartografski ključ i CTB datoteke",
    ], naslov="Model podataka DKP")


def _sucelje(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Sučelje AutoCAD-a", biljeske=(
        "Pokazati u AutoCAD-u: vrpcu, naredbeni redak (Ctrl+9 ako nestane), kartice Model i Layout, "
        "statusnu traku (OSNAP F3, ORTHO F8, POLAR F10, Lineweight)."))
    sirina = W - 2 * X0
    polja = [
        (X0, Y0, sirina, 0.75, "Vrpca (Ribbon): kartice Home, Insert, Annotate, Layout, View, Output"),
        (X0, Y0 + 0.9, sirina * 0.72, 2.95, "Crtaća površina (Model): crta se u metrima"),
        (X0 + sirina * 0.74, Y0 + 0.9, sirina * 0.26, 2.95, "Properties (Ctrl+1) i Layer Properties"),
        (X0, Y0 + 4.0, sirina, 0.6, "Naredbeni redak: upis naredbi, opcija [u zagradama] i koordinata"),
        (X0, Y0 + 4.75, sirina, 0.55, "Model | KKP  ·  statusna traka: OSNAP · ORTHO · POLAR · LWT"),
    ]
    for i, (x, y, w, h, tekst) in enumerate(polja):
        o = _oblik(s, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, ime=f"Dio sučelja {i + 1}",
                   ispuna=T.TEXT_2 if i in (0, 3) else T.BACKGROUND_2, zaobljenje=0.05)
        o.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        _run(o.text_frame.paragraphs[0], tekst, 18, T.BACKGROUND_1 if i in (0, 3) else T.TEXT_1, b=i in (0, 3))


def _naredbeni_redak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Naredbeni redak i kratice", biljeske=(
        "Iskusni korisnici rade tipkovnicom: kratica + Enter. Razmaknica radi kao Enter, osim u tekstu."))
    lw = (W - 2 * X0) * 0.42
    _popis(s, X0, Y0, lw, Y1 - Y0, [
        "Upis: naredba ili kratica pa Enter (ili razmaknica)",
        "Enter na praznom retku ponavlja zadnju naredbu",
        "Esc prekida naredbu",
        "Opcije [u zagradama]: upiši veliko slovo opcije",
        "Desni klik: izbornik opcija",
        "F2: povijest naredbi",
        "Ctrl+Z: poništi · U",
    ], ime="Pravila", sz=18)
    retci = [("Kratica", "Naredba", "Kratica", "Naredba")]
    parovi = [("L", "LINE"), ("PL", "PLINE"), ("O", "OFFSET"), ("TR", "TRIM"), ("EX", "EXTEND"),
              ("F", "FILLET"), ("LEN", "LENGTHEN"), ("E", "ERASE"), ("M / CO", "MOVE / COPY"),
              ("LA", "LAYER"), ("I", "INSERT"), ("H", "HATCH"), ("MA", "MATCHPROP"), ("Z  E", "ZOOM Extents"),
              ("P", "PAN"), ("DT", "TEXT")]
    pola = len(parovi) // 2
    for (k1, n1), (k2, n2) in zip(parovi[:pola], parovi[pola:], strict=True):
        retci.append((k1, n1, k2, n2))
    _tablica(s, X0 + lw + 0.4, Y0, W - 2 * X0 - lw - 0.4, retci, (1, 2, 1, 2), sz=15, visina_retka=0.5,
             ime="Kratice")


def _koordinate(prs, W, slike) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Koordinatni sustav: HTRS96/TM u AutoCAD-u", biljeske=(
        "Najčešća pogreška: zamjena E i N. U geodeziji je Y istok, X sjever; u AutoCAD-u je X vodoravno "
        "(istok), Y okomito (sjever). Upisuje se E,N."))
    lw = (W - 2 * X0) * 0.36
    _popis(s, X0, Y0, lw, Y1 - Y0, [
        "Geodezija: Y = E (istok), X = N (sjever)",
        "AutoCAD: X vodoravno, Y okomito",
        "Upis u AutoCAD: X = E, Y = N → „E,N”",
        "Primjer: 486072.87,5128069.70",
        "Decimalna točka, zarez odvaja X i Y",
        "Jedinica crteža: metar (UNITS)",
    ], ime="Koordinate", sz=19)
    _slika(s, slike["kutovi"], X0 + lw + 0.3, Y0, W - 2 * X0 - lw - 0.3, Y1 - Y0, "Slika kutova")


def _unos(prs, W, primjer) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Unos koordinata", biljeske=(
        "Dinamički unos (F12) može relativne koordinate tumačiti automatski; za sigurnost uvijek pišite @. "
        "Kut u stupnjevima, minutama i sekundama: 21d18'30\"."))
    t1 = primjer.tocke[0]
    z2 = primjer.zgrade[1]
    kut = podaci_cad.cad_kut(primjer.z2_smjer)
    retci = [
        ("Način", "Zapis", "Primjer", "Značenje"),
        ("Apsolutne", "E,N", f"{t1.e:.2f},{t1.n:.2f}", "točka 1 u HTRS96/TM"),
        ("Relativne", "@dx,dy", "@12.40,0", "12,40 m udesno od zadnje točke"),
        ("Polarne", "@d<α", f"@{z2.duljina:.2f}<{kut:.4f}", "duljina i kut u AutoCAD-u"),
        ("Polarne (° ′ ″)", "@d<αdm's\"", f"@{z2.duljina:.2f}<{_dms_cad(kut)}", "isti kut u ° ′ ″"),
        ("Točka objekta", "OSNAP", "Endpoint, Intersection, Node", "hvatanje postojećih točaka"),
    ]
    _tablica(s, X0, Y0, W - 2 * X0, retci, (2, 1.6, 3.2, 3.6), sz=17, visina_retka=0.62, ime="Unos")
    _kartica(s, X0, Y0 + 4.05, W - 2 * X0, 1.25, "Kut u AutoCAD-u = 90° − smjerni kut ν",
             f"primjer: ν = {geodezija.dms_tekst(primjer.z2_smjer)} → α = {_dms_cad(kut).replace('d', '° ')} "
             "(ako je α negativan, dodaj 360°)", ime="Pretvorba kuta", sz=17, sidro=MSO_ANCHOR.MIDDLE)


def _dms_cad(kut: float) -> str:
    d, m, s = geodezija.u_dms(kut)
    return f"{d}d{m:02d}'{s:02d}\""


def _osnap(prs, W) -> None:
    s = _slajd(prs, p.DVA_SADRZAJA, "Pomoć pri crtanju", biljeske=(
        "Desni klik na OSNAP u statusnoj traci → odabrati Endpoint, Intersection, Perpendicular, Node, "
        "Insertion. Shift + desni klik nudi jednokratno hvatanje."))
    _natuknice(_ph(s, 1), [
        "Endpoint: krajnja točka",
        "Intersection: sjecište",
        "Perpendicular: nožište okomice",
        "Node / Insertion: točka / umetak bloka",
        "Shift + desni klik: jednokratni OSNAP",
    ], naslov="OSNAP (F3)")
    _natuknice(_ph(s, 2), [
        "ORTHO (F8): samo vodoravno i okomito",
        "POLAR (F10): zadani kutovi",
        "ZOOM Extents (Z, E): prikaži sve",
        "Kotačić miša: zoom i pan",
        "Properties (Ctrl+1): svojstva objekta",
    ], naslov="Prikaz i način rada")


def _crtanje(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Naredbe crtanja i uređivanja", biljeske=(
        "Polilinija je jedan objekt s više vrhova: zgradu crtamo PLINE i završavamo opcijom Close (C), "
        "a ne zadnjim klikom na prvu točku."))
    kartice = [
        ("LINE (L)", "dužine; svaka je zaseban objekt"),
        ("PLINE (PL)", "polilinija; Close (C) zatvara lik"),
        ("OFFSET (O)", "paralela na zadanoj udaljenosti"),
        ("TRIM / EXTEND", "skrati / produlji do ruba"),
        ("FILLET (F), R = 0", "spoji dvije linije u sjecištu"),
        ("LENGTHEN (LEN)", "DElta: produlji za zadanu duljinu"),
        ("MATCHPROP (MA)", "prenesi sloj i svojstva"),
        ("ERASE / OVERKILL", "briši / ukloni dvostruke linije"),
    ]
    for i, (okv, (naslov, tekst)) in enumerate(zip(_mreza(8, 4 if W > 12 else 2, X0, Y0, W - 2 * X0, Y1 - Y0),
                                                    kartice, strict=True)):
        _kartica(s, *okv, naslov, tekst, ime=f"Naredba {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=16)


def _konstrukcija_slajd(prs, W, slike, primjer) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Konstrukcija: zgrada 1", biljeske=(
        "Pomoćne paralele (crveno) crtamo OFFSET-om međa, sjecište dobivamo FILLET-om s radijusom 0 ili "
        "OSNAP Intersection. Nakon konstrukcije pomoćne linije brišemo."))
    z1 = primjer.zgrade[0]
    lw = (W - 2 * X0) * 0.5
    _popis(s, X0, Y0, lw, Y1 - Y0, [
        f"OFFSET regulacijske linije 1–2 za {broj_hr(primjer.z1_od_regulacije)} m u česticu",
        f"OFFSET međe 1–6 za {broj_hr(primjer.z1_od_medje)} m u česticu",
        "Sjecište paralela = vrh Z1 (FILLET R = 0)",
        f"PLINE od Z1: pročelje {broj_hr(z1.duljina)} m paralelno s 1–2 (OSNAP Parallel ili polarno)",
        f"dubina {broj_hr(z1.sirina)} m okomito na pročelje, Close",
        "Obriši pomoćne linije; zgrada na sloju 2_zg",
    ], ime="Koraci konstrukcije", sz=17, znak="▸")
    _slika(s, slike["konstrukcija"], X0 + lw + 0.3, Y0, W - 2 * X0 - lw - 0.3, Y1 - Y0, "Slika konstrukcije")


def _polarna_slajd(prs, W, primjer) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Polarne koordinate: zgrada 2", biljeske=(
        "Smjerni kut svake sljedeće stranice veći je za 90° (zgrada se razvija udesno). U AutoCAD-u se "
        "kut smanjuje za 90°."))
    z2 = primjer.zgrade[1]
    nu = primjer.z2_smjer
    retci = [("Korak", "Smjerni kut ν", "Kut u AutoCAD-u α", "Upis")]
    retci.append(("PLINE, prvi vrh", "–", "–", f"{primjer.z2_pocetak[0]:.2f},{primjer.z2_pocetak[1]:.2f}"))
    for i, (duljina, dodatak) in enumerate(((z2.duljina, 0), (z2.sirina, 90), (z2.duljina, 180)), start=1):
        smjer = (nu + dodatak) % 360
        alfa = podaci_cad.cad_kut(smjer)
        retci.append((f"stranica {i}", geodezija.dms_tekst(smjer), _dms_cad(alfa).replace("d", "° "),
                      f"@{duljina:.2f}<{_dms_cad(alfa)}"))
    retci.append(("zatvori", "–", "–", "C (Close)"))
    _tablica(s, X0, Y0, W - 2 * X0, retci, (2.2, 2.4, 2.6, 3.4), sz=17, visina_retka=0.6, ime="Zgrada 2")
    _okvir(s, X0, Y0 + 4.0, W - 2 * X0, 1.2, ime="Napomena polarno", sidro=MSO_ANCHOR.MIDDLE)
    _run(s.shapes[-1].text_frame.paragraphs[0],
         "Alternativa: UNITS → Direction: North, smjer Clockwise – tada AutoCAD prima geodetske smjerne kutove "
         "izravno (vratite postavke nakon crtanja).", 17, T.TEXT_2)


def _strukturne_slajd(prs, W, primjer) -> None:
    s = _slajd(prs, p.DVA_SADRZAJA, "Strukturne linije", biljeske=(
        "Strukturne linije (tablica 3.3 TS) ne čine poligon: 4_sl_11 granica kolnika, 4_sl_12 granica "
        "pločnika. Slojeve izrađuje student: boja 8 (siva), Continuous."))
    plocnik, kolnik = primjer.strukturne
    _natuknice(_ph(s, 1), [
        f"OFFSET međa 1–2 i 2–3 za {broj_hr(plocnik.udaljenost)} m prema ulici",
        "Novi objekti → sloj 4_sl_12 (Properties ili MATCHPROP)",
        "Linija ide od okomice kroz 1 do okomice kroz 3",
    ], naslov="Granica pločnika (4_sl_12)")
    _natuknice(_ph(s, 2), [
        f"OFFSET za {broj_hr(kolnik.udaljenost)} m od regulacijske linije",
        f"LENGTHEN → DElta {broj_hr(kolnik.produljenje)} → klik blizu oba kraja",
        "Sloj 4_sl_11, boja ByLayer",
    ], naslov="Granica kolnika (4_sl_11)")


# --- slojevi, boje, tipovi linija --------------------------------------------------------------


def _odjeljak(prs, naslov: str, podnaslov: str) -> None:
    s = _slajd(prs, p.ODJELJAK, naslov)
    _ph(s, 1).text_frame.text = podnaslov


def _slojevi_slajd(prs, W) -> None:
    s = _slajd(prs, p.DVA_SADRZAJA, "Slojevi (Layers)", biljeske=(
        "Sloj je kao prozirna folija: grupira objekte iste vrste. U DKP-u ime sloja nosi značenje "
        "(1_kc_medja = međa čestice), pa se ime ne smije mijenjati."))
    _natuknice(_ph(s, 1), [
        "Grupiraju objekte iste vrste (međe, zgrade, točke)",
        "U DKP-u ime sloja = značenje podatka",
        "Svojstva: boja, tip linije, debljina, ispis",
        "Objekti nasljeđuju svojstva: ByLayer",
        "Trenutni sloj: novi objekti idu na njega",
    ], naslov="Čemu služe")
    _natuknice(_ph(s, 2), [
        "LAYER (LA): Layer Properties Manager",
        "New Layer: ime, Color, Linetype, Lineweight",
        "Plot: isključi ispis sloja (plot_pmp)",
        "On/Off, Freeze, Lock: prikaz i zaštita",
        "Premještanje objekta: Properties → Layer",
    ], naslov="Rad sa slojevima")


def _slojevi_dkp(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Slojevi DKP u vježbi", biljeske=(
        "Prvih šest slojeva je u predlošku; zadnjih pet izrađujete sami prema tablici."))
    retci = [("Sloj", "Sadržaj", "Boja", "Tip linije", "Tko")]
    for ime in ("1_kc_medja", "1_kc_broj", "2_zg", "2_zg_broj", "8_tocke", "8_tocke_ogi"):
        sl = slojevi.SVI[ime]
        retci.append((sl.ime, sl.opis, f"{sl.boja} {slojevi.opis_boje(sl.boja)}", sl.tip_linije, "predložak"))
    for sl in slojevi.STUDENT:
        boja = f"paleta 1000: {sl.knjiga_boja.split('$')[1]}" if sl.knjiga_boja else \
            f"{sl.boja} {slojevi.opis_boje(sl.boja)}"
        tip = sl.tip_linije + (", 0,30 mm, bez ispisa" if not sl.ispis else "")
        retci.append((sl.ime, sl.opis, boja, tip, "vi"))
    _tablica(s, X0, Y0, W - 2 * X0, retci, (2.4, 4.6, 2.2, 2.7, 1.1), sz=14, visina_retka=0.44, ime="Slojevi DKP")


def _bylayer(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Pravilo ByLayer", biljeske=(
        "Ako objektu ručno postavite boju (npr. crvenu), CTB će ga ispisati prema toj boji, a ne prema "
        "sloju – i kopija plana više ne odgovara kartografskom ključu."))
    oblici = []
    koraci = [("Sloj", "boja, tip linije,\ndebljina"), ("Objekt", "Color, Linetype,\nLineweight = ByLayer"),
              ("Ispis", "CTB prema boji\nsloja")]
    sirina = (W - 2 * X0 - 2 * 0.8) / 3
    for i, (naslov, tekst) in enumerate(koraci):
        x = X0 + i * (sirina + 0.8)
        oblici.append(_kartica(s, x, Y0, sirina, 2.0, naslov, tekst, ime=f"ByLayer {i + 1}",
                               sidro=MSO_ANCHOR.MIDDLE, sz=18))
        if i < 2:
            oblici.append(_strelica(s, x + sirina + 0.15, Y0 + 0.75, 0.5, 0.5, ime=f"Strelica ByLayer {i + 1}"))
    _popis(s, X0, Y0 + 2.4, W - 2 * X0, Y1 - Y0 - 2.4, [
        "Boju, tip i debljinu linije postavljaj na sloju, ne na objektu",
        "Properties (Ctrl+1): Color, Linetype i Lineweight = ByLayer",
        "Blokovi su definirani na sloju 0 s bojom ByBlock → poprime boju sloja na koji su umetnuti",
        "Provjera traži da su svi objekti ByLayer",
    ], ime="ByLayer pravila", sz=19)
    # Klikom se redom pojavljuju objekt i ispis (lanac sloj → objekt → ispis).
    _animacije(s, [[oblici[1], oblici[2]], [oblici[3], oblici[4]]])


def _boje(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Boje: indeks, True Color i palete boja", biljeske=(
        "Paleta boja Zbirke kartografskih znakova (1000.acb) sadrži propisane RGB boje. AutoCAD je učitava "
        "iz mape navedene u Options → Files → Color Book Locations (nakon dodavanja mape ponovno otvorite "
        "dijalog Select Color)."))
    kartice = [
        ("Index Color (ACI)", "255 boja s brojem: 1 crvena, 3 zelena,\n4 cijan, 8 siva, 155, 190 …\nCTB ih "
                              "preslikava u boju i debljinu ispisa"),
        ("True Color", "bilo koja RGB boja\nnpr. 150,150,150\nispisuje se u svojoj boji"),
        ("Color Books (palete)", "imenovane boje iz .acb datoteke\nZbirka: 1000-2 = RGB 150,150,150\n"
                                 "1000-3 = RGB 215,215,215"),
    ]
    for i, (okv, (naslov, tekst)) in enumerate(zip(_mreza(3, 3, X0, Y0, W - 2 * X0, 2.6), kartice, strict=True)):
        _kartica(s, *okv, naslov, tekst, ime=f"Vrsta boje {i + 1}", sz=16)
    _popis(s, X0, Y0 + 2.9, W - 2 * X0, Y1 - Y0 - 2.9, [
        "Dodavanje palete: OPTIONS → Files → Color Book Locations → Add → mapa s 1000.acb",
        "Odabir: Layer Properties → Color → kartica Color Books → Color book: 1000 → 1000-2",
        "AutoCAD 2000 DXF nema True Color: pri spremanju boja prelazi u najbliži ACI (252, 254)",
    ], ime="Paleta boja postupak", sz=18)


def _tipovi_linija(prs, W) -> None:
    s = _slajd(prs, p.DVA_SADRZAJA, "Tipovi linija (.lin)", biljeske=(
        "1000.lin sadrži tipove linija Zbirke za mjerilo 1:1000 (uzorak u mm na papiru). Složeni tipovi "
        "koriste oblike iz 1000.shx, pa mapa s .shx mora biti u Support File Search Path. LTSCALE 0,5 "
        "prilagođava uzorke mjerilu 1:500."))
    _natuknice(_ph(s, 1), [
        "Tip linije: uzorak crtica, razmaka i točaka",
        "Definicije u .lin datoteci (npr. 1000.lin Zbirke)",
        "Primjer 10406-1: A,.8,-0.2",
        ("crtica 0,8 · razmak 0,2", 1),
        "Oblici (shape) iz 1000.shx",
        "LTSCALE: mjerilo uzorka (0,5 za 1:500)",
    ], naslov="Što je tip linije")
    _natuknice(_ph(s, 2), [
        "LINETYPE → Load… → File… → 1000.lin",
        "Odaberi 10406-1 → OK",
        "Layer Properties → plot_pmp → Linetype → 10406-1",
        "Lineweight 0,30 mm, Plot isključen",
        "Bez učitavanja tip linije ne postoji u crtežu",
    ], naslov="Učitavanje")


def _debljine(prs, W) -> None:
    s = _slajd(prs, p.DVA_SADRZAJA, "Debljina linije (Lineweight)", biljeske=(
        "Prema TS: u digitalnom obliku slojevi imaju Default debljinu (osim *_novo, *_snimljeno_iskolceno "
        "i plot_pmp: 0,30). Debljinu na papiru određuje CTB prema boji."))
    _natuknice(_ph(s, 1), [
        "Svojstvo sloja ili objekta (mm)",
        "LWT u statusnoj traci: prikaz na zaslonu",
        "DKP: slojevi s debljinom Default",
        "plot_pmp: 0,30 mm (TS, tablica 1b)",
    ], naslov="U crtežu")
    _natuknice(_ph(s, 2), [
        "Na papiru debljinu određuje CTB",
        "Međe (zelena 3): 0,35 mm",
        "Zgrade (cijan 4): 0,25 mm",
        "Strukturne linije (siva 8): 0,18 mm",
        "Točke (190): 0,09 mm",
    ], naslov="Na ispisu (G-DGE.ctb)")


# --- blokovi --------------------------------------------------------------------------------------


def _blokovi(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Blokovi i atributi", biljeske=(
        "Blok je imenovana skupina objekata (definicija) koja se u crtež umeće više puta. Atribut je tekstno "
        "polje u bloku: TAG je ime podatka, vrijednost upisujemo pri umetanju. Nevidljivi atributi nose "
        "podatke za bazu (npr. ZIS_CESTICA_ID)."))
    retci = [("Blok", "Sloj", "Vidljivi atribut", "Primjer")]
    retci += [
        ("kc", "1_kc_broj", "KC_BROJ", "1234/1"),
        ("zg", "2_zg_broj", "VRSTA (način uporabe)", "101 kuća, 401 garaža"),
        ("tocke", "8_tocke", "TOCKA", "1 … 6"),
        ("10301-1", "8_tocke_ogi", "TOCKA", "1001, 1002"),
    ]
    _tablica(s, X0, Y0, W - 2 * X0, retci, (1.6, 2.2, 3.0, 3.2), sz=17, visina_retka=0.55, ime="Blokovi DKP")
    _popis(s, X0, Y0 + 3.1, W - 2 * X0, Y1 - Y0 - 3.1, [
        "Pravila TS: blok definiran na sloju 0, boja ByBlock, prvi atribut odmaknut 1,1",
        "Umetnuti blok je na sloju podatka (npr. kc na 1_kc_broj)",
        "Blokovi Zbirke definirani su za 1:1000 → u 1:500 mjerilo umetanja 0,5",
    ], ime="Pravila blokova", sz=18)


def _umetanje(prs, W) -> None:
    s = _slajd(prs, p.DVA_SADRZAJA, "Umetanje bloka (INSERT)", biljeske=(
        "Ako se atributi ne traže pri umetanju: ATTREQ = 1, ATTDIA = 1 (dijalog). Blokovi iz drugog "
        "crteža (npr. 1000_BLOKOVI.dwg Zbirke) prenose se DesignCenterom (Ctrl+2) povlačenjem u crtež."))
    _natuknice(_ph(s, 1), [
        "Postavi trenutni sloj (npr. 8_tocke)",
        "INSERT (I) → blok tocke",
        "Insertion point: upiši E,N",
        "Scale 0.5, Rotation 0",
        "Upiši vrijednost atributa TOCKA",
    ], naslov="Postupak")
    _natuknice(_ph(s, 2), [
        "Dvoklik na blok: izmjena atributa",
        "Blok unutar čestice: bilo koja točka u čestici",
        "Blokovi iz drugog crteža: DesignCenter (Ctrl+2)",
        "ATTDIA = 1: atributi u dijalogu",
        "EXPLODE se ne koristi na blokovima DKP",
    ], naslov="Savjeti")


def _srafura(prs, W) -> None:
    s = _slajd(prs, p.DVA_SADRZAJA, "Šrafura zgrada (HATCH)", biljeske=(
        "Ispune zgrada su na posebnim plot slojevima: plot_kkp_hatch_150 za stambene, poslovne i javne "
        "zgrade, plot_kkp_hatch_215 za gospodarske i pomoćne. Boju ima sloj (paleta 1000)."))
    _natuknice(_ph(s, 1), [
        "Trenutni sloj plot_kkp_hatch_150 ili _215",
        "HATCH (H) → Pattern SOLID",
        "Pick points: klik unutar zgrade → Enter",
        "DRAWORDER → Send to Back",
    ], naslov="Postupak")
    _natuknice(_ph(s, 2), [
        "150: stanovanje, poslovne, javne zgrade",
        "215: gospodarske i pomoćne zgrade",
        "Boja ispune: paleta 1000 (siva)",
        "Šrafura ne smije prekriti broj zgrade",
    ], naslov="Koji sloj")


# --- layout i ispis -------------------------------------------------------------------------------


def _model_layout(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Model i Layout", biljeske=(
        "Model ima stvarne mjere (m). Layout je list papira (mm): na njemu su zaglavlje, logo i viewport – "
        "prozor u model u zadanom mjerilu. Jedan model može imati više layouta (npr. 1:500 i 1:1000)."))
    sirina = (W - 2 * X0 - 1.0) / 2
    _kartica(s, X0, Y0, sirina, 3.3, "Model", "crtež u stvarnoj veličini\n1 jedinica = 1 m\nkoordinate "
             "HTRS96/TM\nsve što je u DKP-u", ime="Model", sz=18, sidro=MSO_ANCHOR.MIDDLE)
    _strelica(s, X0 + sirina + 0.2, Y0 + 1.4, 0.6, 0.5, ime="Strelica model layout")
    _kartica(s, X0 + sirina + 1.0, Y0, sirina, 3.3, "Layout (KKP)", "list papira A4 u mm\nviewport = prozor u "
             "model u mjerilu\nzaglavlje, logo, oznaka sjevera\nono što se ispisuje", ime="Layout", sz=18,
             sidro=MSO_ANCHOR.MIDDLE)
    _popis(s, X0, Y0 + 3.6, W - 2 * X0, Y1 - Y0 - 3.6, [
        "Kartice Model / KKP pri dnu prozora",
        "Zaglavlje se ne crta u modelu – ne skalira se s mjerilom plana",
    ], ime="Model layout napomene", sz=18)


def _viewport(prs, W) -> None:
    s = _slajd(prs, p.DVA_SADRZAJA, "Viewport u mjerilu 1:500", biljeske=(
        "1:500 znači 1 mm na papiru = 0,5 m u prirodi; ZOOM 2xp postavlja to mjerilo (1000/500 = 2). "
        "Zaključani viewport sprječava slučajni zoom koji bi pokvario mjerilo."))
    _natuknice(_ph(s, 1), [
        "Dvoklik unutar viewporta (MSPACE)",
        "PAN do svog područja (ZOOM Extents)",
        "Viewport Scale u statusnoj traci: 1:500",
        ("ili ZOOM → 2xp", 1),
        "Dvoklik izvan viewporta (PSPACE)",
    ], naslov="Postavljanje")
    _natuknice(_ph(s, 2), [
        "Odaberi okvir viewporta",
        "Properties → Display locked: Yes",
        "Viewport je na sloju Defpoints (ne ispisuje se okvir)",
        "Zaglavlje: dvoklik na tekst u [zagradama]",
    ], naslov="Zaključavanje i zaglavlje")


def _ctb(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "CTB: tablica stilova ispisa", biljeske=(
        "Color-dependent plot style table: za svaku od 255 ACI boja određuje boju na papiru, debljinu "
        "i tip linije. Na zaslonu međe su zelene, a na papiru crne debljine 0,35 mm – kartografski "
        "ključ kopije katastarskog plana. G-DGE.ctb je dodatak 1 TS za DKP i DGE."))
    tablica = pregled.ctb()
    retci = [("Boja na zaslonu (ACI)", "Sloj", "Ispis: boja", "Ispis: debljina")]
    for aci, sloj in ((3, "1_kc_medja"), (4, "2_zg"), (8, "4_sl_11, 4_sl_12"), (190, "8_tocke"),
                      (7, "plot_opis"), (1, "crveno (npr. promjene)")):
        boja, debljina = tablica[aci]
        naziv_boje = "crna" if boja == (0, 0, 0) else "crvena" if boja == (255, 0, 0) else str(boja)
        retci.append((f"{aci} {slojevi.opis_boje(aci)}", sloj, naziv_boje, f"{debljina:.2f} mm".replace(".", ",")))
    lw = (W - 2 * X0) * 0.58
    _tablica(s, X0, Y0, lw, retci, (2.6, 2.6, 1.4, 1.6), sz=15, visina_retka=0.55, ime="G-DGE.ctb")
    _popis(s, X0 + lw + 0.35, Y0, W - 2 * X0 - lw - 0.35, Y1 - Y0, [
        "CTB: boja objekta → boja i debljina na papiru",
        "Zaslon u bojama, papir prema kartografskom ključu",
        "Bez CTB-a: zelene i cijan linije iste debljine",
        "True Color (ispune 150/215) ispisuje se u svojoj boji",
        "CTB se odabire u Page Setupu layouta",
    ], ime="CTB pojmovi", sz=17)


def _zaslon_ispis(prs, W, slike) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Isti crtež: zaslon i ispis s G-DGE.ctb", biljeske=(
        "Lijevo je prikaz modela na zaslonu (boje slojeva), desno isti dio ispisan s G-DGE.ctb. Sloj "
        "plot_pmp (plava obodna linija) se ne ispisuje."))
    sirina = (W - 2 * X0 - 0.4) / 2
    _slika(s, slike["zaslon"], X0, Y0, sirina, Y1 - Y0 - 0.5, "Zaslon")
    _slika(s, slike["ispis"], X0 + sirina + 0.4, Y0, sirina, Y1 - Y0 - 0.5, "Ispis")
    for i, tekst in enumerate(("Model na zaslonu (boje slojeva)", "Ispis s G-DGE.ctb (crno, debljine)")):
        _okvir(s, X0 + i * (sirina + 0.4), Y1 - 0.45, sirina, 0.4, ime=f"Opis slike {i + 1}")
        odlomak = s.shapes[-1].text_frame.paragraphs[0]
        odlomak.alignment = PP_ALIGN.CENTER
        _run(odlomak, tekst, 16, T.TEXT_2, b=True)


def _page_setup(prs, W) -> None:
    s = _slajd(prs, p.DVA_SADRZAJA, "Page Setup i ispis u PDF", biljeske=(
        "STYLESMANAGER otvara mapu Plot Styles: tamo kopirajte G-DGE.ctb. Page Setup se sprema u layout, "
        "pa se postavke ne moraju ponavljati. Preview prije ispisa!"))
    _natuknice(_ph(s, 1), [
        "STYLESMANAGER → kopiraj G-DGE.ctb u mapu",
        "Desni klik na karticu KKP → Page Setup Manager → Modify",
        "Printer: DWG To PDF.pc3",
        "Paper: ISO full bleed A4 (210 × 297 mm)",
        "Plot area: Layout · Scale 1:1",
        "Plot style table: G-DGE.ctb",
    ], naslov="Page Setup (PAGESETUP)")
    _natuknice(_ph(s, 2), [
        "PLOT (Ctrl+P) → Preview",
        "Spremi PDF: Ime_Prezime_GiG_OG_Vjezba_5.pdf",
        "Provjeri: crne linije, sive ispune zgrada",
        "Logo i zaglavlje vidljivi",
        "Obodna linija (plot_pmp) se ne vidi",
    ], naslov="Ispis")


def _dxf(prs, W) -> None:
    s = _slajd(prs, p.DVA_SADRZAJA, "Spremanje: DWG i DXF", biljeske=(
        "Radite i ispisujte iz DWG-a. Za predaju spremite kopiju kao AutoCAD 2000 DXF (TS za DKP i DGE). "
        "Logo je vanjska slika: mora biti u istoj mapi kao crtež."))
    _natuknice(_ph(s, 1), [
        "DWG: izvorni binarni format AutoCAD-a",
        "Radni crtež: Ime_Prezime_GiG_OG_Vjezba_5.dwg",
        "PDF ispiši iz DWG-a",
        "Logo (jpg) u istoj mapi kao crtež",
    ], naslov="Rad")
    _natuknice(_ph(s, 2), [
        "SAVEAS → AutoCAD 2000/LT2000 DXF",
        "Ime_Prezime_GiG_OG_Vjezba_5.dxf",
        "Tekstni razmjenski format (TS)",
        "Boje iz palete → najbliži ACI (252/254)",
        "Provjera DXF-a u web aplikaciji",
        "Predaja: ZIP s DXF-om i PDF-om",
    ], naslov="Predaja")


# --- vježba ---------------------------------------------------------------------------------------


def _zadatak(prs, W, slike) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Zadatak: kopija katastarskog plana", biljeske=(
        "Svaki student ima svoje koordinate (Rbr.). Predaje se ZIP Ime_Prezime_GiG_OG_Vjezba_5.zip s DXF-om i "
        "PDF-om; nastavnik u PDF-u provjerava zaglavlje (ime, JMBAG, k.o., MBR, DL) i crne linije prema CTB-u."))
    lw = (W - 2 * X0) * 0.55
    brojke = [("2", "katastarske čestice"), ("2", "zgrade"), ("2", "strukturne linije"), ("8", "geodetskih točaka")]
    for i, (okv, (broj, opis)) in enumerate(zip(_mreza(4, 2, X0, Y0, lw, 2.6), brojke, strict=True)):
        o = _kartica(s, *okv, broj, opis, ime=f"Brojka {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=16,
                     boja_naslova=T.ACCENT_1)
        o.text_frame.paragraphs[0].runs[0].font.size = Pt(36)
        for odlomak in o.text_frame.paragraphs:
            odlomak.alignment = PP_ALIGN.CENTER
    _popis(s, X0, Y0 + 2.9, lw, Y1 - Y0 - 2.9, [
        "Predložak: slojevi DKP, blokovi, layout KKP",
        "Osobni podaci: web provjera → Vježba 5 → Rbr.",
        "Predaja: ZIP s DXF-om (AutoCAD 2000) i PDF-om",
    ], ime="Zadatak opis", sz=18)
    _slika(s, slike["kkp"], X0 + lw + 0.3, Y0 - 0.1, W - 2 * X0 - lw - 0.3, Y1 - Y0 + 0.1, "Primjer kopije plana")


def _tvoji_podaci(prs, W, primjer) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Tvoji podaci (primjer)", biljeske=(
        f"Web provjera {POVEZNICA}: odaberite Vježbu 5 i upišite Rbr.; podaci se mogu preuzeti kao CSV."))
    retci = [("Točka", "E (Y) [m]", "N (X) [m]")] + [(t.broj, broj_hr(t.e), broj_hr(t.n))
                                                    for t in primjer.tocke + primjer.osnova]
    lw = (W - 2 * X0) * 0.45
    _tablica(s, X0, Y0, lw, retci, (1, 2, 2), sz=15, visina_retka=0.48, ime="Koordinate primjera")
    z1, z2 = primjer.zgrade
    _popis(s, X0 + lw + 0.4, Y0, W - 2 * X0 - lw - 0.4, Y1 - Y0, [
        f"Čestice: {primjer.cestice[0].broj} (1–2–5–6), {primjer.cestice[1].broj} (2–3–4–5)",
        f"Zgrada 1: {z1.vrsta} {z1.opis_vrste}, konstrukcija od regulacijske linije i međe 1–6",
        f"Zgrada 2: {z2.vrsta} {z2.opis_vrste}, prvi vrh i smjerni kut",
        f"Pločnik {broj_hr(primjer.strukturne[0].udaljenost)} m, kolnik "
        f"{broj_hr(primjer.strukturne[1].udaljenost)} m od regulacijske linije",
        f"Zaglavlje: k.o. {primjer.katastarska_opcina}, MBR {primjer.mbr}, detaljni list = Rbr.",
    ], ime="Opis primjera", sz=17)


_KORACI = [
    [("Priprema", "raspakiraj paket; G-DGE.ctb u Plot Styles, 1000.acb i 1000.shx u putanje"),
     ("Predložak", "NEW → .dwt, odmah SAVEAS Ime_Prezime_GiG_OG_Vjezba_5.dwg"),
     ("Podaci", "web provjera → Vježba 5 → Rbr. → koordinate i konstrukcije"),
     ("Slojevi", "4_sl_11, 4_sl_12, plot_pmp, plot_kkp_hatch_150/215")],
    [("Točke", "INSERT tocke na 8_tocke, mjerilo 0,5, upis E,N, atribut TOCKA"),
     ("Međe", "LINE/PLINE na 1_kc_medja, OSNAP Insertion; 2–5 samo jednom"),
     ("Osnova", "INSERT 10301-1 na 8_tocke_ogi"),
     ("Zgrada 1", "OFFSET, FILLET R0, PLINE, Close; obriši pomoćne linije")],
    [("Zgrada 2", "PLINE: prvi vrh E,N, zatim @d<α (α = 90° − ν)"),
     ("Strukturne linije", "OFFSET, LENGTHEN DElta, sloj 4_sl_12 / 4_sl_11"),
     ("Šrafure i blokovi", "HATCH SOLID; kc u čestice, zg u zgrade (mjerilo 0,5)"),
     ("PMP", "PLINE 1–2–3–4–5–6, Close, sloj plot_pmp")],
    [("Layout KKP", "viewport: PAN, 1:500, Display locked; zaglavlje"),
     ("Page Setup", "DWG To PDF.pc3, A4, 1:1, G-DGE.ctb"),
     ("PDF", "PLOT → Ime_Prezime_GiG_OG_Vjezba_5.pdf"),
     ("DXF i predaja", "SAVEAS AutoCAD 2000 DXF → web provjera → ZIP (DXF + PDF) → predaja")],
]


def _provjera(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Što se provjerava", biljeske=(
        f"Prije predaje provjerite DXF na {POVEZNICA} (Vježba 5, isti Rbr.). Poruke ne otkrivaju točne "
        "koordinate – usporedite crtež sa svojim podacima."))
    lw = (W - 2 * X0 - 0.4) * 0.6
    stavke = [
        "Naziv i format: AutoCAD 2000 DXF",
        "Slojevi DKP: boja, tip linije, debljina, ispis",
        "Svi objekti na slojevima DKP-a i ByLayer",
        "Međe, točke i zgrade na koordinatama (1 cm)",
        "Blokovi kc, zg, tocke, 10301-1 s atributima",
        "Strukturne linije, šrafure, plot_pmp",
        "Layout: viewport 1:500, G-DGE.ctb, A4",
        "Zaglavlje ispunjeno (k.o., MBR, DL, ime)",
    ]
    _oblik(s, MSO_SHAPE.ROUNDED_RECTANGLE, X0, Y0, lw, Y1 - Y0, ime="Podloga provjere", zaobljenje=0.04)
    _popis(s, X0 + 0.2, Y0 + 0.1, lw - 0.4, Y1 - Y0 - 0.2, stavke, ime="Provjerava se", sz=17, znak="✓",
           boja_znaka="accent5", razmak=5, naslov="Provjerava se", oznake=False)
    rx = X0 + lw + 0.4
    _kartica(s, rx, Y0, W - X0 - rx, Y1 - Y0, "Web provjera",
             f"{POVEZNICA}\n\nodaberite Vježbu 5, upišite Rbr. i učitajte .dxf\n\n"
             "preporuke (⚠): zaključan viewport, mjerilo blokova 0,5, bez dvostrukih međa\n\n"
             "PDF se ocjenjuje pri pregledu", ime="Web provjera", sidro=MSO_ANCHOR.MIDDLE, sz=16)


_POGRESKE = [
    ("Zamijenjeni E i N", "u AutoCAD-u upisuj E,N (X = E)"),
    ("Kut bez pretvorbe", "AutoCAD: α = 90° − ν"),
    ("Boja na objektu", "Color, Linetype, Lineweight = ByLayer"),
    ("Blok u mjerilu 1", "za 1:500 mjerilo bloka 0,5"),
    ("Viewport nije 1:500", "Viewport Scale 1:500 i Display locked"),
    ("Ispis bez CTB-a", "Page Setup: G-DGE.ctb"),
]


def izradi(omjer: str) -> bytes:
    """Prezentacija auditornih vježbi 5 u omjeru ``"16:9"`` ili ``"4:3"`` (sadržaj je za 16:9)."""
    prs = predlozak.osnova(omjer)
    W = predlozak.sirina_in(omjer)
    prs.core_properties.title = "CAD – kopija katastarskog plana"
    prs.core_properties.subject = "Osnove geoinformatike – auditorne vježbe"
    prs.core_properties.author = "doc. dr. sc. Saša Vranić"
    primjer = _podaci()
    slike = _slike(primjer)

    naslovni(prs, "CAD – kopija katastarskog plana", (
        "Cilj vježbe: naučiti osnovne naredbe AutoCAD-a i izraditi kopiju katastarskog plana prema modelu "
        "podataka DKP te je ispisati u PDF s CTB datotekom."))
    _cilj(prs, W)
    _cad_dkp(prs, W)
    _odjeljak(prs, "Osnove AutoCAD-a", "Sučelje, koordinate i naredbe")
    _sucelje(prs, W)
    _naredbeni_redak(prs, W)
    _koordinate(prs, W, slike)
    _unos(prs, W, primjer)
    _osnap(prs, W)
    _crtanje(prs, W)
    _konstrukcija_slajd(prs, W, slike, primjer)
    _polarna_slajd(prs, W, primjer)
    _strukturne_slajd(prs, W, primjer)
    _odjeljak(prs, "Slojevi, boje i tipovi linija", "Model podataka DKP u CAD-u")
    _slojevi_slajd(prs, W)
    _slojevi_dkp(prs, W)
    _bylayer(prs, W)
    _boje(prs, W)
    _tipovi_linija(prs, W)
    _debljine(prs, W)
    _odjeljak(prs, "Blokovi i šrafure", "Atributni blokovi DKP-a")
    _blokovi(prs, W)
    _umetanje(prs, W)
    _srafura(prs, W)
    _odjeljak(prs, "Layout i ispis", "Viewport, mjerilo, CTB i PDF")
    _model_layout(prs, W)
    _viewport(prs, W)
    _ctb(prs, W)
    _zaslon_ispis(prs, W, slike)
    _page_setup(prs, W)
    _dxf(prs, W)
    _odjeljak(prs, "Vježba 5 – Kopija katastarskog plana", "Opis zadatka i postupak izrade")
    _zadatak(prs, W, slike)
    _tvoji_podaci(prs, W, primjer)
    for i, koraci in enumerate(_KORACI):
        _postupak(prs, W, koraci, 1 + 4 * i, f"{i + 1}/{len(_KORACI)}")
    _provjera(prs, W)
    _pogreske_mreza(prs, W, _POGRESKE)
    _zavrsni(prs)
    return zavrsi(prs)
