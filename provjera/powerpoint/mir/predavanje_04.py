"""4. predavanje: mjerenja i pogreške – vrste pogrešaka, sredina, standardno odstupanje,
prijenos pogrešaka i dopuštena odstupanja.

Novo predavanje (u materijalima 2022. ove cjeline nema). Objašnjava odakle dolaze
tolerancije koje se koriste na vježbama (fβ, fd, nivelman) i uvjeti točnosti iz TS DGU.
Primjeri se računaju u kodu.
"""

import math
import statistics

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from provjera.powerpoint.adapteri.auditorne import (
    X0,
    Y0,
    Y1,
    T,
    _kartica,
    _mreza,
    _okvir,
    _popis,
    _run,
    _slajd,
    zavrsi,
)
from provjera.powerpoint.jezgra import predlozak as p
from provjera.powerpoint.mir import crtez as c
from provjera.powerpoint.mir import zajednicko as z

NASLOV = "Mjerenja i pogreške"
# Primjer: pet puta mjerena ista duljina (m).
DULJINE = (124.532, 124.528, 124.535, 124.530, 124.527)


def _m(v: float, dec: int = 3) -> str:
    return f"{v:.{dec}f}".replace(".", ",").replace("-", "−")


def _mjerenje(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Svako mjerenje ima pogrešku", biljeske=(
        "Pravu vrijednost veličine ne znamo. Svako mjerenje sadrži pogrešku – zato mjerimo više "
        "puta, uspoređujemo s teorijskim uvjetima (zbroj kutova, zatvaranje vlaka) i ocjenjujemo "
        "točnost rezultata. Bez ocjene točnosti rezultat izmjere nije potpun."))
    c.formula(s, X0, Y0 + 0.1, W - 2 * X0, 1.0, ["l = X + ε     (mjerenje = prava vrijednost + "
                                                  "pogreška)"], ime="Model mjerenja", sz=26,
              poravnanje=PP_ALIGN.CENTER)
    izvori = [
        ("Instrument", "nesavršena izrada i rektifikacija, podjela kruga, nul-točka daljinomjera"),
        ("Opažač", "centriranje, horizontiranje, viziranje, očitanje"),
        ("Okolina", "temperatura, tlak, refrakcija, vjetar, titranje zraka"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(3, 3, X0, Y0 + 1.45, W - 2 * X0, 2.0),
                                                  izvori, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Izvor {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17)
    _popis(s, X0, Y0 + 3.8, W - 2 * X0, 1.5, [
        "Cilj nije mjerenje bez pogreške, nego poznata i dovoljno mala pogreška",
        "Rezultat izmjere = vrijednost + ocjena točnosti (npr. 124,530 m ± 1,5 mm)",
    ], ime="Poruka", sz=20, razmak=10)


def _vrste(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Vrste pogrešaka", biljeske=(
        "Grube pogreške su promašaji – otkrivaju se kontrolom. Sustavne imaju isti predznak i "
        "zakonitost – uklanjaju se postupkom mjerenja ili korekcijama. Slučajne su neizbježne, "
        "male i podjednako pozitivne i negativne – smanjujemo ih ponavljanjem i izjednačenjem."))
    vrste = [
        ("Grube", "promašaji: krivo očitanje, zamijenjena točka, pogrešna visina instrumenta",
         "kontrolna (prekobrojna) mjerenja"),
        ("Sustavne", "isti predznak i zakonitost: kolimacijska pogreška, temperatura vrpce, "
                     "refrakcija", "postupak mjerenja (dva položaja durbina), kalibracija, "
                                   "korekcije"),
        ("Slučajne", "male, nepredvidive, ± podjednako: viziranje, očitanje, centriranje",
         "ponavljanje, sredina, izjednačenje"),
    ]
    for i, (okv, (naslov, opis, lijek)) in enumerate(zip(_mreza(3, 3, X0, Y0, W - 2 * X0,
                                                                Y1 - Y0), vrste, strict=True)):
        x, y, w, h = okv
        _kartica(s, x, y, w, h * 0.45, naslov, opis, ime=f"Vrsta {i + 1}", sz=18,
                 boja_naslova=T.ACCENT_1, sidro=MSO_ANCHOR.MIDDLE)
        naslov_lijeka = _okvir(s, x, y + h * 0.49, w, 0.45, ime=f"Kako {i + 1}")
        _run(naslov_lijeka.text_frame.paragraphs[0], "Kako ih svladati?", 16, T.ACCENT_4, b=True)
        _kartica(s, x, y + h * 0.58, w, h * 0.42, "", lijek, ime=f"Lijek {i + 1}", sz=18,
                 ispuna=T.TEXT_2, boja_teksta=T.BACKGROUND_1, sidro=MSO_ANCHOR.MIDDLE)


def _meta(s, cx: float, cy: float, r: float, tocke, naslov: str, ime: str) -> None:
    for k, (rr, boja) in enumerate(((r, T.BACKGROUND_2), (r * 0.66, T.BACKGROUND_1),
                                    (r * 0.33, T.BACKGROUND_2))):
        o = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - rr), Inches(cy - rr), Inches(2 * rr),
                               Inches(2 * rr))
        o.name = f"{ime} krug {k}"
        o.fill.solid()
        o.fill.fore_color.theme_color = boja
        o.line.color.theme_color = T.ACCENT_4
        o.line.width = Pt(1)
        o.shadow.inherit = False
    c.duzina(s, cx - r, cy, cx + r, cy, ime=f"{ime} os x", boja=T.ACCENT_4, debljina=0.75)
    c.duzina(s, cx, cy - r, cx, cy + r, ime=f"{ime} os y", boja=T.ACCENT_4, debljina=0.75)
    for k, (dx, dy) in enumerate(tocke):
        c.marker(s, cx + dx * r, cy + dy * r, ime=f"{ime} pogodak {k}", boja=T.ACCENT_1, d=0.14)
    c.natpis(s, cx, cy + r + 0.3, naslov, ime=f"{ime} natpis", sz=15, b=True, boja=T.TEXT_2,
             w=2.8, h=0.5)


def _tocnost_preciznost(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Točnost i preciznost", biljeske=(
        "Preciznost je međusobno slaganje ponovljenih mjerenja (rasipanje – slučajne pogreške). "
        "Točnost je blizina pravoj vrijednosti (uključuje i sustavne pogreške). Precizan "
        "instrument s nerektificiranom osi daje uska, ali pomaknuta mjerenja."))
    uzorak = [(0.06, 0.04), (-0.05, 0.07), (0.03, -0.06), (-0.07, -0.03), (0.02, 0.01),
              (0.08, -0.02)]
    rasip = [(0.45, 0.3), (-0.4, 0.5), (0.3, -0.55), (-0.55, -0.25), (0.15, 0.6), (0.6, -0.1)]
    pomak = (0.45, -0.4)
    slucajevi = [
        ("točno i precizno", uzorak, (0, 0)),
        ("precizno, ali netočno", uzorak, pomak),
        ("točno, ali neprecizno", rasip, (0, 0)),
        ("ni točno ni precizno", [(x * 0.8, y * 0.8) for x, y in rasip], pomak),
    ]
    sirina = (W - 2 * X0) / 4
    for i, (naslov, tocke, (px, py)) in enumerate(slucajevi):
        cx = X0 + sirina * (i + 0.5)
        _meta(s, cx, Y0 + 1.9, 1.25, [(x + px, y + py) for x, y in tocke], naslov,
              f"Meta {i + 1}")
    _popis(s, X0, Y0 + 3.9, W - 2 * X0, 1.4, [
        "Preciznost: rasipanje ponovljenih mjerenja (slučajne pogreške) – standardno odstupanje",
        "Točnost: odstupanje od prave vrijednosti (slučajne + sustavne pogreške)",
    ], ime="Definicije", sz=19, razmak=8)


def _sredina(prs, W) -> None:
    n = len(DULJINE)
    sredina = statistics.fmean(DULJINE)
    popravci = [sredina - li for li in DULJINE]
    m = math.sqrt(sum(v * v for v in popravci) / (n - 1))
    s = _slajd(prs, p.SAMO_NASLOV, "Aritmetička sredina i standardno odstupanje", biljeske=(
        "Najvjerojatnija vrijednost jednako točnih mjerenja je aritmetička sredina. Popravci "
        "v = x̄ − l zbrajaju se u nulu (kontrola računanja). Standardno odstupanje jednog "
        "mjerenja m opisuje preciznost postupka; sredina je √n puta točnija."))
    redovi = [["i", "l (m)", "v = x̄ − l (mm)", "v² (mm²)"]]
    for i, (li, v) in enumerate(zip(DULJINE, popravci, strict=True), start=1):
        redovi.append([str(i), _m(li), _m(v * 1000, 1), _m((v * 1000) ** 2, 2)])
    redovi.append(["Σ", "", _m(sum(popravci) * 1000, 1),
                   _m(sum((v * 1000) ** 2 for v in popravci), 2)])
    c.tablica(s, X0, Y0 + 0.1, 6.4, redovi, ime="Mjerenja", sz=17, visina_retka=0.5,
              istaknuti=(n + 1,), sirine=[0.7, 1.9, 2.0, 1.8])
    x = X0 + 6.9
    c.formula(s, x, Y0 + 0.1, W - x - X0, 3.1, [
        f"x̄ = Σl / n = {_m(sredina, 4)} m",
        "Σv = 0  (kontrola)",
        f"m = √(Σvv / (n − 1)) = ±{_m(m * 1000, 1)} mm",
        f"mx̄ = m / √n = ±{_m(m * 1000 / math.sqrt(n), 1)} mm",
    ], ime="Formule", sz=22)
    o = _okvir(s, x, Y0 + 3.5, W - x - X0, 1.6, ime="Rezultat")
    _run(o.text_frame.paragraphs[0], "Rezultat: ", 20, T.ACCENT_1, b=True)
    _run(o.text_frame.paragraphs[0],
         f"d = {_m(sredina)} m ± {_m(m * 1000 / math.sqrt(n), 1)} mm", 20, T.TEXT_1)


def _normalna(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Normalna razdioba slučajnih pogrešaka", biljeske=(
        "Slučajne pogreške ravnaju se po normalnoj (Gaussovoj) razdiobi. U intervalu ±m nalazi "
        "se oko 68 % pogrešaka, u ±2m oko 95 %, a u ±3m 99,7 %. Zato pogreška veća od 3m "
        "upućuje na grubu pogrešku, a dopuštena odstupanja su 2–3 standardna odstupanja."))
    pl = c.Platno(s, X0, Y0 + 0.2, 7.8, 4.7, -4, 4, -0.07, 0.45, jednako=False)

    def gauss(x: float) -> float:
        return math.exp(-x * x / 2) / math.sqrt(2 * math.pi)

    for k, boja, ime in ((3, T.ACCENT_4, "±3m"), (2, T.ACCENT_3, "±2m"), (1, T.ACCENT_1, "±1m")):
        tocke = [(-k + 2 * k * i / 60, gauss(-k + 2 * k * i / 60)) for i in range(61)]
        oblik = c.poligon(pl, [(-k, 0), *tocke, (k, 0)], ime=f"Područje {ime}", zatvoreno=True,
                          ispuna=boja, debljina=0)
        c.prozirnost(oblik, 0.55)
    krivulja = [(-4 + 8 * i / 120, gauss(-4 + 8 * i / 120)) for i in range(121)]
    c.poligon(pl, krivulja, ime="Gaussova krivulja", boja=T.TEXT_2, debljina=3)
    c.linija(pl, (-4, 0), (4, 0), ime="Os", boja=T.TEXT_2, debljina=1.5, strelica=True)
    for k in (-3, -2, -1, 1, 2, 3):
        c.oznaka(pl, (k, 0), f"{'+' if k > 0 else '−'}{abs(k)}m", ime=f"Oznaka {k}",
                 pomak=(0, 0.25), sz=14, b=True, w=0.8)
    c.oznaka(pl, (0, 0), "0", ime="Oznaka 0", pomak=(0, 0.25), sz=14, b=True, w=0.5)
    x = X0 + 8.3
    c.tablica(s, x, Y0 + 0.2, W - x - X0, [
        ["Interval", "Vjerojatnost"],
        ["± m", "68,3 %"],
        ["± 2m", "95,4 %"],
        ["± 3m", "99,7 %"],
    ], ime="Vjerojatnosti", sz=18, visina_retka=0.55, sirine=[1.9, W - x - X0 - 1.9])
    _popis(s, x, Y0 + 2.6, W - x - X0, 2.6, [
        "|ε| > 3m → vjerojatno gruba pogreška",
        "Dopušteno odstupanje: Δ = 2m … 3m",
    ], ime="Zaključci", sz=18, razmak=10)


def _prijenos(prs, W) -> None:
    m_b = 10
    m_zbroj = m_b * math.sqrt(3)
    s = _slajd(prs, p.SAMO_NASLOV, "Zakon prijenosa pogrešaka", biljeske=(
        "Ako je rezultat funkcija mjerenja, njegova pogreška ovisi o pogreškama mjerenja. Za "
        "zbroj i razliku nezavisnih mjerenja kvadrati pogrešaka se zbrajaju. Zato pogreška "
        "zbroja n jednako točnih kutova raste s √n – otuda √n u dopuštenim odstupanjima."))
    slucajevi = [
        ("Zbroj, razlika", "f = a ± b", "mf = √(ma² + mb²)"),
        ("Umnožak s konstantom", "f = k · a", "mf = k · ma"),
        ("Zbroj n jednako točnih", "f = l₁ + … + lₙ", "mf = m · √n"),
        ("Sredina n mjerenja", "x̄ = Σl / n", "mx̄ = m / √n"),
    ]
    for i, (okv, (naslov, f, mf)) in enumerate(zip(_mreza(4, 2, X0, Y0, W - 2 * X0, 3.0),
                                                   slucajevi, strict=True)):
        o = _kartica(s, *okv, naslov, f + "\n" + mf, ime=f"Slučaj {i + 1}",
                     sidro=MSO_ANCHOR.MIDDLE, sz=19)
        for odlomak in list(o.text_frame.paragraphs)[1:]:
            for run in odlomak.runs:
                run.font.name = c.FONT_FORMULE
    c.formula(s, X0, Y0 + 3.35, W - 2 * X0, 1.95, [
        f"Primjer: kutovi trokuta mjereni s m = ±{m_b}″",
        f"m(α + β + γ) = {m_b}″ · √3 = ±{m_zbroj:.0f}″   →   dopušteno ≈ 3 · {m_zbroj:.0f}″ "
        f"≈ {3 * m_zbroj:.0f}″",
    ], ime="Primjer prijenosa", sz=22)


def _dopusteno(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Dopuštena odstupanja u praksi", biljeske=(
        "Dopuštena odstupanja propisuju pravilnici i tehničke specifikacije prema traženoj "
        "točnosti. Na vježbama ih susrećemo kod poligonskog i nivelmanskog vlaka. Ako je "
        "nesuglasica veća od dopuštene, rezultat se ne izjednačava – traži se pogreška i mjeri "
        "ponovno."))
    primjeri = [
        ("Kutna nesuglasica poligonskog vlaka", "fβ ≤ 20″ · √n  (n = broj kutova)", "9. tjedan"),
        ("Linearna nesuglasica poligonskog vlaka", "fd ≤ dopušteno prema duljini vlaka",
         "9. tjedan"),
        ("Nivelmanski vlak", "fh ≤ dopušteno prema duljini (km)", "10. tjedan"),
        ("Pomoćne točke (TS DGU)", "IV. razred preciznosti položaja geodetske osnove",
         "8. tjedan"),
    ]
    for i, (okv, (naslov, opis, tj)) in enumerate(zip(_mreza(4, 2, X0, Y0, W - 2 * X0, 3.6),
                                                      primjeri, strict=True)):
        x, y, w, h = okv
        _kartica(s, x, y, w, h, naslov, opis, ime=f"Primjer {i + 1}", sidro=MSO_ANCHOR.MIDDLE,
                 sz=17)
        o = _okvir(s, x + w - 1.6, y + 0.1, 1.45, 0.4, ime=f"Tjedan {i + 1}")
        o.text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT
        _run(o.text_frame.paragraphs[0], tj, 14, T.ACCENT_1, b=True)
    koraci = [("|f| ≤ dopušteno", "izjednači (rasporedi popravke)"),
              ("|f| > dopušteno", "traži grubu pogrešku, mjeri ponovno")]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(2, 2, X0, Y0 + 3.85, W - 2 * X0, 1.45),
                                                  koraci, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Odluka {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=18,
                 ispuna=T.ACCENT_5 if i == 0 else T.ACCENT_1, boja_naslova=T.BACKGROUND_1,
                 boja_teksta=T.BACKGROUND_1)


def _instrumenti(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Točnost instrumenata", biljeske=(
        "Proizvođači deklariraju točnost prema normama ISO 17123 (ispitivanje geodetskih "
        "instrumenata na terenu). Vrijednosti su tipične za instrumente koje koristimo; točne "
        "podatke za naše Topcon instrumente pogledajte u tehničkim podacima."))
    c.tablica(s, X0, Y0 + 0.1, W - 2 * X0, [
        ["Instrument", "Veličina", "Tipična deklarirana točnost", "Norma"],
        ["Totalna stanica", "pravac (Hz, V)", "1″ – 5″", "ISO 17123-3"],
        ["Totalna stanica", "duljina (prizma)", "1–2 mm + 1–2 ppm", "ISO 17123-4"],
        ["Nivelir", "1 km dvostrukog nivelmana", "0,3 – 2 mm", "ISO 17123-2"],
        ["GNSS RTK", "položaj / visina", "≈ 1 cm + 1 ppm / ≈ 2 cm + 1 ppm", "ISO 17123-8"],
    ], ime="Instrumenti", sz=17, visina_retka=0.6, sirine=[2.6, 3.1, 4.3, W - 2 * X0 - 10.0])
    _popis(s, X0, Y0 + 3.4, W - 2 * X0, 1.9, [
        "ppm = mm po km: 2 ppm na 500 m = 1 mm",
        "Deklarirana točnost vrijedi uz ispravan postupak i rektificiran instrument",
        "Instrument se povremeno ispituje i kalibrira (ISO 17123)",
    ], ime="Napomene", sz=18, razmak=8)


def _sazetak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Ključni pojmovi", biljeske="Pojmovi za kolokvij 1.")
    pojmovi = [
        ("Gruba pogreška", "promašaj – otkriva je kontrola"),
        ("Sustavna pogreška", "zakonitost – postupak, korekcije"),
        ("Slučajna pogreška", "neizbježna – ponavljanje"),
        ("Preciznost / točnost", "rasipanje / blizina pravoj vrijednosti"),
        ("Sredina", "x̄ = Σl / n, Σv = 0"),
        ("Standardno odstupanje", "m = √(Σvv / (n − 1))"),
        ("Prijenos pogrešaka", "zbroj n mjerenja: m · √n"),
        ("Dopušteno odstupanje", "≈ 2–3 m; npr. fβ ≤ 20″√n"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(8, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.2),
                                                  pojmovi, strict=True)):
        _kartica(s, *okv, naslov + "  ", "", ime=f"Pojam {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _run(s.shapes[-1].text_frame.paragraphs[0], "– " + opis, 17, T.TEXT_1)


def izradi() -> bytes:
    prs, W = z.osnova(NASLOV, "4. predavanje")
    z.naslovni_predavanja(prs, 4, NASLOV, (
        "Vrste pogrešaka, točnost i preciznost, aritmetička sredina i standardno odstupanje, "
        "normalna razdioba, zakon prijenosa pogrešaka i dopuštena odstupanja."))
    _mjerenje(prs, W)
    _vrste(prs, W)
    _tocnost_preciznost(prs, W)
    z.odjeljak(prs, "Ocjena točnosti", "Sredina, standardno odstupanje, razdioba")
    _sredina(prs, W)
    _normalna(prs, W)
    z.odjeljak(prs, "Od pogrešaka do tolerancija", "Prijenos pogrešaka i dopuštena odstupanja")
    _prijenos(prs, W)
    _dopusteno(prs, W)
    _instrumenti(prs, W)
    _sazetak(prs, W)
    z.zavrsni(prs)
    return zavrsi(prs)


