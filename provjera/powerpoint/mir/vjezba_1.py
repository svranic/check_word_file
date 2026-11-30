"""Vježba 1: računanje kutova u trokutu – trigonometrijski obrasci 13, 14-cos i 14-tan.

Polazi od RacunanjeTrokuta.pdf. Oznake i postupak su oni iz obrazaca koje studenti
znaju iz Osnova geoinformatike (vježba 2): fβ = 180° − Σ, vβ = fβ / 3, mjerena
stranica a nasuprot kutu α. Excel predložak i provjera su isti stroj
(``provjera.excel``, profil ``profili/excel/mir_vjezba_1.toml``) – sada svaki student
rješava sva tri obrasca. Primjeri na slajdovima računaju se funkcijama iz
``provjera.zajednicko.geodezija``.
"""

import math

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Pt

from provjera.powerpoint.adapteri.auditorne import (
    X0,
    Y0,
    Y1,
    T,
    _kartica,
    _krug,
    _mreza,
    _okvir,
    _popis,
    _run,
    _slajd,
    zavrsi,
)
from provjera.powerpoint.jezgra import predlozak as p
from provjera.powerpoint.mir import OZNAKA
from provjera.powerpoint.mir import crtez as c
from provjera.powerpoint.mir import zajednicko as z
from provjera.zajednicko import geodezija as g

NASLOV = "Računanje kutova u trokutu"
NAZIV_DATOTEKE = f"Ime_Prezime_{OZNAKA}_Vjezba_1.xlsx"

# Primjer 1 (RacunanjeTrokuta.pdf): tri mjerena kuta i mjerena stranica a (baza).
MJERENI = (g.iz_dms(62, 59, 22), g.iz_dms(52, 12, 16), g.iz_dms(64, 48, 58))
BAZA_A = 87.79
# Primjer 2: prepreka između P5 i P6 – stranice b, c i kut α na pomoćnoj točki P.
PR2_B, PR2_C, PR2_ALFA = 133.43, 124.25, g.iz_dms(80, 32, 47)


def _m(v: float) -> str:
    return f"{v:.2f}".replace(".", ",")


def _cilj(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Što radimo na vježbi 1", biljeske=(
        "Obrasce 13 i 14 poznajete iz Osnova geoinformatike, gdje je svatko riješio jedan. "
        "Sada svatko rješava sva tri, s novim podacima, i vidimo gdje se koriste u izmjeri: "
        "nepristupačna stranica i prepreka na poligonskoj stranici."))
    brojke = [("13", "sinusov poučak"), ("14 – cos", "kosinusov poučak"),
              ("14 – tan", "tangensov poučak"), ("3 boda", "predaja u 3. tjednu")]
    for i, (okv, (broj, opis)) in enumerate(zip(_mreza(4, 4, X0, Y0, W - 2 * X0, 1.8), brojke,
                                                strict=True)):
        o = _kartica(s, *okv, broj, opis, ime=f"Ključno {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=16,
                     boja_naslova=T.ACCENT_1)
        o.text_frame.paragraphs[0].runs[0].font.size = Pt(36)
        for odlomak in o.text_frame.paragraphs:
            odlomak.alignment = PP_ALIGN.CENTER
    _popis(s, X0, Y0 + 2.2, W - 2 * X0, 3.2, [
        "Ponoviti trigonometrijske obrasce 13 i 14 – sada sva tri",
        "Izjednačiti mjerene kutove trokuta (odstupanje fβ i popravci)",
        "Primijeniti poučke na geodetske slučajeve: rijeka, prepreka",
        "Rezultate prikazati u ° ′ ″ i metrima, s kontrolom",
    ], ime="Ciljevi", sz=20, razmak=12)


def _trokut(pl, a, b, cc, *, ime: str, kutovi=True, stranice=True, ispuna=T.BACKGROUND_2):
    """Trokut s vrhovima A, B, C u točkama ``a``, ``b``, ``cc`` i oznakama kutova i stranica."""
    c.poligon(pl, [a, b, cc], ime=ime, zatvoreno=True, ispuna=ispuna, boja=T.TEXT_2,
              debljina=2.5)
    vrhovi = ((a, "A", "α", b, cc), (b, "B", "β", cc, a), (cc, "C", "γ", a, b))
    for t, naziv, kut, t1, t2 in vrhovi:
        s1, s2 = c.smjerni_kut(t, t1), c.smjerni_kut(t, t2)
        od, do = (s1, s2) if (s2 - s1) % 360 < 180 else (s2, s1)
        simetrala = od + ((do - od) % 360) / 2
        c.tocka(pl, t, ime=f"{ime} vrh {naziv}", vrsta="trokut", boja=T.TEXT_2, d=0.22)
        x, y = c.tocka_na_luku(pl, t, 0.38, (simetrala + 180) % 360)
        c.natpis(pl.slajd, x, y, naziv, ime=f"{ime} natpis {naziv}", sz=20, b=True, w=0.4)
        if kutovi:
            c.luk(pl, t, 0.5, od, do, ime=f"{ime} kut {kut}", boja=T.ACCENT_1, debljina=2)
            x, y = c.tocka_na_luku(pl, t, 0.78, simetrala)
            c.natpis(pl.slajd, x, y, kut, ime=f"{ime} natpis {kut}", sz=20, i=True,
                     boja=T.ACCENT_1, w=0.4, font=c.FONT_FORMULE)
    if stranice:
        for t1, t2, naziv, nasuprot in ((b, cc, "a", a), (cc, a, "b", b), (a, b, "c", cc)):
            sx, sy = (t1[0] + t2[0]) / 2, (t1[1] + t2[1]) / 2
            smjer = c.smjerni_kut(nasuprot, (sx, sy))
            x, y = c.tocka_na_luku(pl, (sx, sy), 0.32, smjer)
            c.natpis(pl.slajd, x, y, naziv, ime=f"{ime} stranica {naziv}", sz=20, i=True,
                     boja=T.TEXT_2, w=0.4, font=c.FONT_FORMULE)


# Vrh A gore, B dolje lijevo, C dolje desno (stranica a = BC je baza).
_GORE, _LIJEVO, _DESNO = (2.6, 4.4), (0.0, 0.0), (6.4, 0.0)


def _oznake(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Trokut: oznake i osnovna pravila", biljeske=(
        "Oznake kao u trigonometrijskim obrascima: vrhovi velikim slovima, kutovi grčkim, a "
        "stranica nosi malo slovo vrha nasuprot kojem leži."))
    pl = c.Platno(s, X0, Y0 + 0.2, 6.3, 5.0, -0.8, 7.2, -0.9, 5.2)
    _trokut(pl, _GORE, _LIJEVO, _DESNO, ime="Trokut")
    x = X0 + 6.9
    _popis(s, x, Y0 + 0.2, W - x - X0, 2.8, [
        "Vrhovi: A, B, C",
        "Kutovi: α u A, β u B, γ u C",
        "Stranice: a nasuprot α, b nasuprot β, c nasuprot γ",
        "Zbroj kutova: α + β + γ = 180°",
    ], ime="Pravila", sz=20, razmak=10)
    c.formula(s, x, Y0 + 3.3, W - x - X0, 1.9, [
        "Za rješenje trokuta trebaju 3 elementa,",
        "od kojih barem jedna stranica.",
    ], ime="Uvjet rješivosti", sz=20)


def _odstupanje(prs, W) -> None:
    izj = g.izjednaci_trokut(*MJERENI)
    s = _slajd(prs, p.SAMO_NASLOV, "Odstupanje i izjednačenje kutova", biljeske=(
        "Svaki mjereni kut ima malu pogrešku, pa zbroj nije točno 180°. Odstupanje je "
        "TREBA − IMA. Ako su kutovi mjereni jednako točno, svaki dobiva trećinu odstupanja. "
        "Mjereni kutovi su na 10″, pa fβ najčešće nije djeljiv s 3: popravke su cijele "
        "sekunde, a zbroj im je točno fβ."))
    redovi = [["Kut", "Mjereno", "Popravak v", "Izjednačeno"]]
    for naziv, k, v, k2 in zip("αβγ", izj.mjereni, izj.popravke_sek, izj.izjednaceni, strict=True):
        redovi.append([naziv, g.dms_tekst(k), g.sek_tekst(v), g.dms_tekst(k2)])
    redovi.append(["Σ", g.dms_tekst(sum(izj.mjereni)), g.sek_tekst(sum(izj.popravke_sek)),
                   g.dms_tekst(sum(izj.izjednaceni))])
    c.tablica(s, X0, Y0 + 0.1, 7.2, redovi, ime="Izjednačenje", sz=19, visina_retka=0.6,
              istaknuti=(4,), sirine=[1.0, 2.3, 1.6, 2.3])
    c.formula(s, X0, Y0 + 3.4, 7.2, 1.9, [
        f"fβ = 180° − (α + β + γ) = {g.sek_tekst(izj.nesuglasica_sek)}",
        f"vβ = fβ / 3 = {g.sek_tekst(izj.nesuglasica_sek / 3)}",
        "v₁ + v₂ + v₃ = fβ",
    ], ime="Formule odstupanja", sz=22)
    x = X0 + 7.7
    koraci = [
        ("Zbroji mjerene kutove", "Σ = α + β + γ"),
        ("Odstupanje", "fβ = 180° − Σ (TREBA − IMA), u ″"),
        ("Popravci", "vβ = fβ / 3 – u cijelim sekundama"),
        ("Kontrola", "α′ + β′ + γ′ = 180° 00′ 00″"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(4, 1, x, Y0 + 0.1, W - x - X0, 5.2, 0.15),
                                                  koraci, strict=True)):
        xx, yy, ww, hh = okv
        _kartica(s, xx, yy, ww, hh, naslov, opis, ime=f"Korak {i + 1}", uvlaka=0.6,
                 sidro=MSO_ANCHOR.MIDDLE, sz=15)
        _krug(s, xx + 0.15, yy + hh / 2 - 0.24, 0.48, str(i + 1), ime=f"Broj koraka {i + 1}",
              sz=16)


def _sinus(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Sinusov poučak (obrazac 13)", biljeske=(
        "Stranice se odnose kao sinusi nasuprotnih kutova. U obrascu 13 mjerimo sva tri kuta i "
        "stranicu a; nakon izjednačenja računamo modul m = a / sin α′ i stranice b i c. "
        "Kontrola projekcijama: a = b · cos γ′ + c · cos β′."))
    pl = c.Platno(s, X0, Y0 + 0.2, 5.6, 4.4, -0.8, 7.2, -0.9, 5.2)
    _trokut(pl, _GORE, _LIJEVO, _DESNO, ime="Trokut")
    x = X0 + 6.1
    c.formula(s, x, Y0 + 0.2, W - x - X0, 1.2, ["a / sin α = b / sin β = c / sin γ"],
              ime="Sinusov poučak", sz=28, poravnanje=PP_ALIGN.CENTER)
    c.formula(s, x, Y0 + 1.6, W - x - X0, 2.1, [
        "m = a / sin α′",
        "b = m · sin β′",
        "c = m · sin γ′",
    ], ime="Obrazac 13", sz=24)
    k = _kartica(s, x, Y0 + 4.0, W - x - X0, 1.2, "Kontrola:  ", "", ime="Kontrola sinus",
                 sidro=MSO_ANCHOR.MIDDLE, sz=20, ispuna=T.TEXT_2, boja_naslova=T.BACKGROUND_1)
    _run(k.text_frame.paragraphs[0], "a = b · cos γ′ + c · cos β′", 20, T.BACKGROUND_1)


def _rijeka(prs, W) -> None:
    izj = g.izjednaci_trokut(*MJERENI)
    al, be, ga = izj.izjednaceni
    m = BAZA_A / math.sin(math.radians(al))
    b, cc = m * math.sin(math.radians(be)), m * math.sin(math.radians(ga))
    s = _slajd(prs, p.SAMO_NASLOV, "Primjer: stranica preko rijeke", biljeske=(
        "Točka A je na drugoj obali, pa stranice AB i AC ne možemo izmjeriti izravno. Na "
        "našoj obali izmjerimo bazu a = BC i sva tri kuta. Nakon izjednačenja obrazac 13 "
        "daje b i c. Kontrola: a = b · cos γ′ + c · cos β′."))
    pl = c.Platno(s, X0, Y0 + 0.1, 6.2, 5.2, -12, 100, -14, 80)
    B, C = (0.0, 0.0), (BAZA_A, 0.0)
    A = (cc * math.cos(math.radians(be)), cc * math.sin(math.radians(be)))
    obala1 = [(-12 + 112 * i / 10, 22 + 3 * math.sin(i * 1.3)) for i in range(11)]
    obala2 = [(-12 + 112 * i / 10, 47 + 3 * math.sin(i * 1.1 + 1)) for i in range(11)]
    rijeka = c.poligon(pl, obala1 + obala2[::-1], ime="Rijeka", zatvoreno=True,
                       ispuna=T.ACCENT_3, debljina=0)
    rijeka.fill.fore_color.brightness = 0.6
    c.oznaka(pl, (85, 34), "rijeka", ime="Natpis rijeke", pomak=(0, 0), sz=16, i=True,
             boja=T.ACCENT_3, w=1.0)
    _trokut(pl, A, B, C, ime="Trokut", stranice=False, ispuna=None)
    c.linija(pl, B, C, ime="Baza", boja=T.ACCENT_5, debljina=4)
    c.oznaka(pl, (BAZA_A / 2, 0), f"a = {_m(BAZA_A)} m (mjereno)", ime="Natpis baze",
             pomak=(0, 0.32), sz=16, b=True, boja=T.ACCENT_5, w=3.0)
    x = X0 + 6.7
    c.tablica(s, x, Y0 + 0.1, W - x - X0, [
        ["Kut", "Izjednačeno"],
        ["α′", g.dms_tekst(al)], ["β′", g.dms_tekst(be)], ["γ′", g.dms_tekst(ga)],
    ], ime="Izjednačeni kutovi", sz=18, visina_retka=0.5, sirine=[1.2, W - x - X0 - 1.2])
    c.formula(s, x, Y0 + 2.3, W - x - X0, 2.0, [
        f"m = a / sin α′ = {_m(m)} m",
        f"b = m · sin β′ = {_m(b)} m",
        f"c = m · sin γ′ = {_m(cc)} m",
    ], ime="Rezultat", sz=21)
    o = _okvir(s, x, Y0 + 4.5, W - x - X0, 0.8, ime="Kontrola")
    _run(o.text_frame.paragraphs[0], "Kontrola: ", 18, T.ACCENT_1, b=True)
    kontrola = b * math.cos(math.radians(ga)) + cc * math.cos(math.radians(be))
    _run(o.text_frame.paragraphs[0], f"b · cos γ′ + c · cos β′ = {_m(kontrola)} m = a", 18,
         T.TEXT_1)


def _kosinus(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Kosinusov poučak (obrazac 14 – cos)", biljeske=(
        "Zadane su dvije stranice b i c i kut α između njih. Računamo treću stranicu a, a "
        "zatim kutove β i γ. Kontrole: zbroj kutova 180° i sinusov poučak."))
    pl = c.Platno(s, X0, Y0 + 0.2, 5.6, 4.4, -0.8, 7.2, -0.9, 5.2)
    _trokut(pl, _GORE, _LIJEVO, _DESNO, ime="Trokut")
    x = X0 + 6.1
    c.formula(s, x, Y0 + 0.2, W - x - X0, 1.3, [
        "a² = b² + c² − 2bc · cos α",
        "a = √a²",
    ], ime="Stranica a", sz=24)
    c.formula(s, x, Y0 + 1.7, W - x - X0, 1.7, [
        "cos β = (a² + c² − b²) / 2ac",
        "cos γ = (a² + b² − c²) / 2ab",
    ], ime="Kutovi", sz=22)
    k = _kartica(s, x, Y0 + 3.75, W - x - X0, 1.45, "Kontrola:  ", "", ime="Kontrola kosinus",
                 sidro=MSO_ANCHOR.MIDDLE, sz=18, ispuna=T.TEXT_2, boja_naslova=T.BACKGROUND_1)
    _run(k.text_frame.paragraphs[0], "α + β + γ = 180°", 18, T.BACKGROUND_1)
    odlomak = k.text_frame.add_paragraph()
    _run(odlomak, "a = (b / sin β) · sin α = (c / sin γ) · sin α", 18, T.BACKGROUND_1)


def _prepreka(prs, W) -> None:
    a = g.kosinusov_stranica(PR2_B, PR2_C, PR2_ALFA)
    be = g.kosinusov_kut(PR2_B, a, PR2_C)
    ga = g.kosinusov_kut(PR2_C, a, PR2_B)
    s = _slajd(prs, p.SAMO_NASLOV, "Primjer: prepreka na poligonskoj stranici", biljeske=(
        "Između P5 i P6 je zgrada pa se točke ne dogledaju. Odaberemo pomoćnu točku P s koje se "
        "vide obje, izmjerimo b = P–P6, c = P–P5 i kut α na P. Obrazac 14 – cos daje stranicu "
        "a = P5–P6 i kutove β i γ koji trebaju za prijenos smjera u poligonskom vlaku."))
    pl = c.Platno(s, X0, Y0 + 0.1, 6.2, 5.2, -110, 110, -15, 145)
    P = (0.0, 0.0)
    pocetak = 90 + PR2_ALFA / 2 + 5  # smjer P→P5 (lijevo-gore), malo zakrenut radi izgleda
    P5 = (PR2_C * math.cos(math.radians(pocetak)), PR2_C * math.sin(math.radians(pocetak)))
    kraj = pocetak - PR2_ALFA
    P6 = (PR2_B * math.cos(math.radians(kraj)), PR2_B * math.sin(math.radians(kraj)))
    sx, sy = (P5[0] + P6[0]) / 2, (P5[1] + P6[1]) / 2
    # Prekinuta vizura ide ispod zgrade (zgrada je zaklanja).
    c.linija(pl, P5, P6, ime="Stranica P5–P6", boja=T.ACCENT_1, debljina=2, crtkano=True)
    c.poligon(pl, [(sx - 22, sy - 12), (sx + 22, sy - 12), (sx + 22, sy + 14), (sx - 22, sy + 14)],
              ime="Zgrada", zatvoreno=True, ispuna=T.ACCENT_4, boja=T.TEXT_1, debljina=1.5)
    c.oznaka(pl, (sx, sy), "zgrada", ime="Natpis zgrade", pomak=(0, 0), sz=16, boja=T.BACKGROUND_1,
             b=True, w=1.2)
    for t2, ime in ((P5, "c"), (P6, "b")):
        c.linija(pl, P, t2, ime=f"Stranica {ime}", boja=T.TEXT_2, debljina=2.5)
    c.luk(pl, P, 0.55, c.smjerni_kut(P, P5), c.smjerni_kut(P, P6), ime="Kut α", boja=T.ACCENT_5,
          debljina=2.5)
    x, y = c.tocka_na_luku(pl, P, 0.85, 0)
    c.natpis(s, x, y, "α", ime="Natpis α", sz=20, i=True, boja=T.ACCENT_5, w=0.4,
             font=c.FONT_FORMULE)
    for t, naziv, pomak, vrsta in ((P, "P (A)", (0, 0.32), "krug"),
                                   (P5, "P5 (B)", (-0.45, -0.25), "trokut"),
                                   (P6, "P6 (C)", (0.45, -0.25), "trokut")):
        c.tocka(pl, t, ime=f"Točka {naziv}", vrsta=vrsta, boja=T.ACCENT_1 if vrsta == "krug" else
                T.TEXT_2, d=0.22)
        c.oznaka(pl, t, naziv, ime=f"Natpis {naziv}", pomak=pomak, sz=18, b=True, w=1.1)
    for t1, naziv, vrijednost in ((P5, "c", PR2_C), (P6, "b", PR2_B)):
        c.oznaka(pl, (t1[0] / 2, t1[1] / 2), f"{naziv} = {_m(vrijednost)}", ime=f"Natpis {naziv}",
                 pomak=(0.75 if naziv == "b" else -0.75, 0.15), sz=16, i=True, w=1.5)
    x = X0 + 6.7
    c.tablica(s, x, Y0 + 0.1, W - x - X0, [
        ["Mjereno", ""],
        ["b = P–P6", f"{_m(PR2_B)} m"], ["c = P–P5", f"{_m(PR2_C)} m"],
        ["α (na P)", g.dms_tekst(PR2_ALFA)],
    ], ime="Mjereno", sz=18, visina_retka=0.5, sirine=[2.2, W - x - X0 - 2.2])
    c.formula(s, x, Y0 + 2.3, W - x - X0, 2.0, [
        f"a = √(b² + c² − 2bc·cos α) = {_m(a)} m",
        f"β = {g.dms_tekst(be)}",
        f"γ = {g.dms_tekst(ga)}",
    ], ime="Rezultat", sz=20)
    o = _okvir(s, x, Y0 + 4.5, W - x - X0, 0.8, ime="Kontrola")
    _run(o.text_frame.paragraphs[0], "Kontrola: ", 18, T.ACCENT_1, b=True)
    _run(o.text_frame.paragraphs[0], f"α + β + γ = {g.dms_tekst(PR2_ALFA + be + ga)}", 18,
         T.TEXT_1)


def _tangens(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Tangensov poučak (obrazac 14 – tan)", biljeske=(
        "Isti zadani elementi kao kod kosinusova poučka (b, c i α), ali kutove β i γ "
        "dobivamo izravno, bez kvadriranja duljina. Ako je b < c, polurazlika (β − γ)/2 je "
        "negativna – upisuje se predznak u ćeliju predznaka obrasca."))
    pl = c.Platno(s, X0, Y0 + 0.2, 5.6, 4.4, -0.8, 7.2, -0.9, 5.2)
    _trokut(pl, _GORE, _LIJEVO, _DESNO, ime="Trokut")
    x = X0 + 6.1
    c.formula(s, x, Y0 + 0.2, W - x - X0, 3.4, [
        "B = cot(α / 2)",
        "A = (b − c) / (b + c)",
        "(β − γ) / 2 = arctan(A · B)",
        "(β + γ) / 2 = 90° − α / 2",
        "β = (β + γ)/2 + (β − γ)/2",
        "γ = (β + γ)/2 − (β − γ)/2",
    ], ime="Obrazac 14 – tan", sz=21)
    k = _kartica(s, x, Y0 + 3.85, W - x - X0, 1.35, "Kontrola:  ", "", ime="Kontrola tangens",
                 sidro=MSO_ANCHOR.MIDDLE, sz=18, ispuna=T.TEXT_2, boja_naslova=T.BACKGROUND_1)
    _run(k.text_frame.paragraphs[0], "α + β + γ = 180°", 18, T.BACKGROUND_1)
    odlomak = k.text_frame.add_paragraph()
    _run(odlomak, "a = (b / sin β) · sin α", 18, T.BACKGROUND_1)


def _excel(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "U Excelu – podsjetnik", biljeske=(
        "Sve ovo radili ste u Osnovama geoinformatike (vježba 2). Popravke upišite kao cijele "
        "sekunde tako da im zbroj bude točno fβ."))
    stavke = [
        ("° ′ ″ → stupnjevi", "=C8+D8/60+E8/3600"),
        ("sinus kuta", "=SIN(RADIANS(F8))"),
        ("kut iz kosinusa", "=DEGREES(ACOS(x))"),
        ("odstupanje u ″", "=(180-zbroj)*3600"),
        ("stupnjevi → ° ′ ″", "=INT(N8/3600) · =INT(MOD(N8;3600)/60) · =MOD(N8;60)"),
        ("cot(α/2)", "=1/TAN(RADIANS(α/2))"),
    ]
    for i, (okv, (naslov, formula)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0,
                                                            0.25), stavke, strict=True)):
        o = _kartica(s, *okv, naslov, formula, ime=f"Excel {i + 1}", sidro=MSO_ANCHOR.MIDDLE,
                     sz=17)
        for odlomak in list(o.text_frame.paragraphs)[1:]:
            for run in odlomak.runs:
                run.font.name = "Consolas"


def _zadatak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Zadatak", biljeske=(
        "Svaki student dobiva osobni predložak s vlastitim, zaključanim ulaznim podacima "
        "(prema ISVU popisu). Predložak ima tri lista – svaki je jedan obrazac."))
    zadaci = [
        ("List „Sinusov poučak”", "obrazac 13\nzadano: α, β, γ i stranica a\n"
                                  "traži se: fβ, popravci, α′ β′ γ′, b, c i kontrola"),
        ("List „Kosinusov poučak”", "obrazac 14 – cos\nzadano: b, c i kut α\n"
                                    "traži se: a, β, γ i kontrole"),
        ("List „Tangensov poučak”", "obrazac 14 – tan\nzadano: b, c i kut α\n"
                                    "traži se: β, γ, a i kontrole"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(3, 3, X0, Y0, W - 2 * X0, 2.6),
                                                  zadaci, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Zadatak {i + 1}", sz=16)
    _popis(s, X0, Y0 + 2.95, W - 2 * X0, 2.4, [
        f"Predaja: {NAZIV_DATOTEKE} · rok: 3. tjedan · 3 boda",
        "Osobni predložak preuzmite u e-učenju; ulazni podaci su zaključani",
        "Kutovi u ° ′ ″ na cijelu sekundu, duljine u metrima",
        "Prije predaje provjerite datoteku u aplikaciji za samoprovjeru",
    ], ime="Predaja", sz=19, razmak=10)


def _provjera(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Što se provjerava", biljeske=(
        "Provjera računa isti zadatak iz vaših ulaznih podataka i uspoređuje rezultate. "
        "Formule izvodi i na drugim podacima, pa upisani brojevi ne prolaze."))
    stavke = [
        ("Naziv i JMBAG", "propisani naziv datoteke, vaš JMBAG u zaglavlju"),
        ("Ulazni podaci", "nepromijenjeni (vaši osobni)"),
        ("Odstupanje i popravci", "fβ = 180° − Σ, popravci u cijelim ″, zbroj fβ"),
        ("Izjednačeni kutovi", "zbroj točno 180° 00′ 00″"),
        ("Stranice i kontrole", "b, c (obrazac 13), a (obrasci 14), kontrole"),
        ("Formule", "rezultati izračunati formulama, ne upisani"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.25),
                                                  stavke, strict=True)):
        x, y, w, h = okv
        _kartica(s, x, y, w, h, naslov, opis, ime=f"Provjera {i + 1}", uvlaka=0.7,
                 sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _krug(s, x + 0.18, y + h / 2 - 0.26, 0.52, "✓", ime=f"Oznaka provjere {i + 1}", sz=18,
              ispuna=T.ACCENT_5)


def _pogreske(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Česte pogreške", biljeske=(
        "Ove pogreške aplikacija za samoprovjeru prepoznaje i javlja."))
    pogreske = [
        ("Stupnjevi u SIN", "=SIN(RADIANS(kut)), ne =SIN(kut)"),
        ("Obrnut predznak fβ", "fβ = 180° − Σ (TREBA − IMA)"),
        ("Zbroj ≠ 180°", "popravci u cijelim ″, zbroj točno fβ"),
        ("60″ u sekundama", "pretvorbu radite preko ukupnih sekundi"),
        ("Neizjednačeni kutovi", "b i c računajte s α′, β′, γ′"),
        ("Upisani rezultati", "svaki rezultat mora biti formula"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.25),
                                                  pogreske, strict=True)):
        x, y, w, h = okv
        _kartica(s, x, y, w, h, naslov, opis, ime=f"Pogreška {i + 1}", uvlaka=0.7,
                 sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _krug(s, x + 0.18, y + h / 2 - 0.26, 0.52, "✗", ime=f"Oznaka pogreške {i + 1}", sz=18)


def izradi() -> bytes:
    prs, W = z.osnova(NASLOV, "Vježba 1")
    z.naslovni_vjezbe(prs, 1, NASLOV, (
        "Vježba 1: trigonometrijski obrasci 13 i 14 (sinusov, kosinusov i tangensov poučak), "
        "izjednačenje kutova trokuta i primjena u izmjeri; opis zadatka i predaje."))
    _cilj(prs, W)
    _oznake(prs, W)
    _odstupanje(prs, W)
    _sinus(prs, W)
    _rijeka(prs, W)
    _kosinus(prs, W)
    _prepreka(prs, W)
    _tangens(prs, W)
    _excel(prs, W)
    z.odjeljak(prs, "Vježba 1 – zadatak", "Osobni podaci, predaja i provjera")
    _zadatak(prs, W)
    _provjera(prs, W)
    _pogreske(prs, W)
    z.zavrsni(prs)
    return zavrsi(prs)
