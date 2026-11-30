"""9. predavanje: poligonometrija – vrste vlakova, računanje obostrano priključenog i
orijentiranog vlaka, kutna i linearna nesuglasica, popravci, uzdužna i poprečna pogreška,
presjeci i slobodno stajalište.

Polazi od PREDAVANJE_4.pdf i PREDAVANJE_5.pdf (poligonski vlak, kutna nesuglasica,
fβ ≤ 20″√n, linearna nesuglasica, uzdužna i poprečna pogreška) i PREDAVANJE_6.pdf
(presijecanje naprijed/natrag, slobodno stajalište). Brojčani primjer je isti kao u vježbi 4.
"""

import math

from pptx.enum.text import MSO_ANCHOR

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
from provjera.powerpoint.mir import crtez as c
from provjera.powerpoint.mir import primjeri
from provjera.powerpoint.mir import zajednicko as z
from provjera.zajednicko import geodezija as g

NASLOV = "Poligonometrija"
_VLAK = ("A", "1", "2", "3", "B")


def _m(v: float, dec: int = 3) -> str:
    return f"{v:,.{dec}f}".replace(",", " ").replace(".", ",").replace("-", "−")


def _mini_vlak(s, okvir, naslov: str, tocke, poznate, orijentacije, zatvoren=False, ime=""):
    x, y, w, h = okvir
    _kartica(s, x, y, w, h, naslov, "", ime=f"{ime} kartica", sz=16)
    pl = c.Platno(s, x + 0.2, y + 0.55, w - 0.4, h - 0.75, -0.5, 10.5, -1.5, 4.5)
    c.poligon(pl, tocke + ([tocke[0]] if zatvoren else []), ime=f"{ime} vlak", boja=T.ACCENT_1,
              debljina=2.5)
    for i, t in enumerate(tocke):
        poznata = i in poznate
        c.tocka(pl, t, ime=f"{ime} točka {i}", vrsta="trokut" if poznata else "krug",
                boja=T.TEXT_2 if poznata else T.ACCENT_1, d=0.22 if poznata else 0.16)
    for od, do in orijentacije:
        c.linija(pl, od, do, ime=f"{ime} orijentacija {od}", boja=T.ACCENT_4, debljina=1.5,
                 crtkano=True)
        c.tocka(pl, do, ime=f"{ime} orijentacijska {do}", vrsta="trokut", boja=T.TEXT_2, d=0.2)


def _vrste(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Vrste poligonskih vlakova", biljeske=(
        "Obostrano priključen i orijentiran vlak ima kontrolu kutova i koordinata – to je "
        "standard za pomoćne točke. Zatvoreni vlak kontrolira samo oblik (unutarnje kutove i "
        "zatvaranje), a slijepi vlak nema nikakvu kontrolu i izbjegava se."))
    osnovni = [(0, 1), (2.5, 2.6), (5.0, 1.8), (7.5, 3.0), (10, 2.0)]
    vrste = [
        ("Obostrano priključen i orijentiran", osnovni, (0, 4), [((0, 1), (-0.3, 3.8)),
                                                                ((10, 2.0), (10.3, -1.2))]),
        ("Obostrano priključen, bez orijentacije", osnovni, (0, 4), []),
        ("Zatvoreni", [(1, 0), (4, 3.6), (8, 3.4), (9.5, 0.2), (5, -1.0)], (0,),
         [((1, 0), (-0.3, 3.5))]),
        ("Slijepi (bez kontrole)", osnovni[:4], (0,), [((0, 1), (-0.3, 3.8))]),
    ]
    for i, (okv, (naslov, tocke, poznate, ori)) in enumerate(zip(_mreza(4, 2, X0, Y0, W - 2 * X0,
                                                                        Y1 - Y0, 0.3), vrste,
                                                                 strict=True)):
        _mini_vlak(s, okv, naslov, tocke, poznate, ori, zatvoren=i == 2, ime=f"Vrsta {i + 1}")


def _postupak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Računanje vlaka – postupak", biljeske=(
        "Ovo je redoslijed u Excel obrascu vježbe 4. Kutovi se izjednačuju prije prijenosa "
        "smjernih kutova, a koordinate nakon računanja linearne nesuglasice."))
    koraci = [
        ("Početni i završni smjer", "νPA i νBQ iz koordinata"),
        ("Kutna nesuglasica", "fβ = νBQ − (νPA + Σβ − n·180°)"),
        ("Popravci kutova", "vβ = fβ / n"),
        ("Smjerni kutovi", "ν = ν prethodni + β + vβ ± 180°"),
        ("Koordinatne razlike", "Δy = d·sin ν, Δx = d·cos ν"),
        ("Linearna nesuglasica", "fy, fx, fd = √(fy² + fx²)"),
        ("Popravci koordinata", "v = f · d / Σd"),
        ("Koordinate", "prethodna + Δ + v; kontrola u B"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(8, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.18),
                                                  koraci, strict=True)):
        x, y, w, h = okv
        _kartica(s, x, y, w, h, naslov, opis, ime=f"Korak {i + 1}", uvlaka=0.7,
                 sidro=MSO_ANCHOR.MIDDLE, sz=15)
        _krug(s, x + 0.15, y + h / 2 - 0.24, 0.48, str(i + 1), ime=f"Broj koraka {i + 1}", sz=16)


def _kutovi(prs, W) -> None:
    u, r = primjeri.vlak()
    n = len(_VLAK)
    dop = 20 * math.sqrt(n)
    s = _slajd(prs, p.SAMO_NASLOV, "Kutna nesuglasica i smjerni kutovi", biljeske=(
        "Lijevi kutovi β mjereni su na A, točkama 1–3 i B (n = 5). Prijenosom bez popravaka "
        "dobili bismo smjer B→Q koji se razlikuje od zadanog za fβ. Popravak je fβ/n na svakom "
        "kutu; nakon popravaka prijenos daje točno zadani νBQ. Dopušteno fβ ≤ 20″√n (predavanje 5)."))
    redovi = [["Točka", "β (mjereno)", "vβ", "ν strane"]]
    smjerovi = [r[f"ni{red}"] for red in (9, 10, 11, 12)] + [r["ni_bq_kontrola"]]
    strane = ["A → 1", "1 → 2", "2 → 3", "3 → B", "B → Q"]
    for t, ni, strana in zip(_VLAK, smjerovi, strane, strict=True):
        redovi.append([t, g.dms_tekst(primjeri.kut_ulaza(u, f"b{t}")),
                       f"{r[f'v{t}']:+.1f}″".replace(".", ",").replace("-", "−"),
                       f"{strana}: {g.dms_tekst(ni)}"])
    c.tablica(s, X0, Y0 + 0.1, 7.6, redovi, ime="Kutovi", sz=16, visina_retka=0.5,
              sirine=[1.1, 2.1, 1.2, 3.2])
    x = X0 + 8.1
    c.formula(s, x, Y0 + 0.1, W - x - X0, 2.5, [
        f"νPA = {g.dms_tekst(r['ni_pa'])}",
        f"νBQ = {g.dms_tekst(r['ni_bq'])}",
        f"fβ = {r['f_beta']:+.1f}″".replace(".", ",").replace("-", "−"),
        f"dopušteno: 20″·√{n} = {dop:.0f}″",
    ], ime="Nesuglasica", sz=21)
    o = _okvir(s, x, Y0 + 2.9, W - x - X0, 2.4, ime="Napomena")
    _run(o.text_frame.paragraphs[0], "Kontrola: ", 18, T.ACCENT_1, b=True)
    _run(o.text_frame.paragraphs[0], "smjer B → Q dobiven prijenosom s popravcima jednak je "
         "zadanom νBQ.", 18, T.TEXT_1)


def _linearna(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Linearna nesuglasica", biljeske=(
        "Zbroj koordinatnih razlika ne daje točno razliku koordinata B i A – vlak završava u B′. "
        "fy i fx su komponente zatvaranja, fd ukupna linearna nesuglasica. Rastavlja se i na "
        "uzdužnu pogrešku l (duž dijagonale, uglavnom pogreške duljina) i poprečnu p (okomito, "
        "uglavnom pogreške kutova) – PREDAVANJE 5."))
    pl = c.Platno(s, X0, Y0 + 0.1, 6.8, 5.2, -0.5, 10.8, -1.4, 4.8)
    a, b = (0.0, 0.0), (10.0, 2.0)
    b_crt = (9.3, 3.3)
    vlak = [a, (2.6, 1.6), (5.0, 1.2), (7.4, 2.8), b_crt]
    c.poligon(pl, vlak, ime="Vlak bez popravaka", boja=T.ACCENT_4, debljina=2, crtkano=True)
    c.linija(pl, a, b, ime="Dijagonala", boja=T.ACCENT_3, debljina=1.5, crtkano=True)
    c.linija(pl, b_crt, b, ime="fd", boja=T.ACCENT_1, debljina=3, strelica=True)
    c.linija(pl, b_crt, (b[0], b_crt[1]), ime="fy", boja=T.ACCENT_6, debljina=2, strelica=True)
    c.linija(pl, (b[0], b_crt[1]), b, ime="fx", boja=T.ACCENT_5, debljina=2, strelica=True)
    for t, naziv, pomak, vrsta in ((a, "A", (-0.25, 0.25), "trokut"), (b, "B", (0.3, 0.2), "trokut"),
                                   (b_crt, "B′", (-0.3, -0.25), "krug")):
        c.tocka(pl, t, ime=f"Točka {naziv}", vrsta=vrsta,
                boja=T.TEXT_2 if vrsta == "trokut" else T.ACCENT_4, d=0.22)
        c.oznaka(pl, t, naziv, ime=f"Natpis {naziv}", pomak=pomak, sz=18, b=True, w=0.5)
    for t, tekst, boja, pomak in (((9.65, 2.65), "fd", T.ACCENT_1, (-0.35, 0.1)),
                                  ((9.65, 3.3), "fy", T.ACCENT_6, (0, -0.25)),
                                  ((10.0, 2.65), "fx", T.ACCENT_5, (0.3, 0))):
        c.oznaka(pl, t, tekst, ime=f"Natpis {tekst}", pomak=pomak, sz=18, i=True, b=True,
                 boja=boja, w=0.5, font=c.FONT_FORMULE)
    u, r = primjeri.vlak()
    x = X0 + 7.3
    c.formula(s, x, Y0 + 0.1, W - x - X0, 2.3, [
        "fy = (yB − yA) − ΣΔy",
        "fx = (xB − xA) − ΣΔx",
        "fd = √(fy² + fx²)",
    ], ime="Formule", sz=22)
    c.tablica(s, x, Y0 + 2.65, W - x - X0, [
        ["Primjer (V4)", ""],
        ["Σd", f"{_m(r['suma_d'], 2)} m"],
        ["fy", f"{_m(r['fy'] * 1000, 1)} mm"],
        ["fx", f"{_m(r['fx'] * 1000, 1)} mm"],
        ["fd", f"{_m(r['fd'] * 1000, 1)} mm"],
    ], ime="Primjer f", sz=17, visina_retka=0.5, istaknuti=(4,), sirine=[2.4, W - x - X0 - 2.4])


def _popravci(prs, W) -> None:
    u, r = primjeri.vlak()
    s = _slajd(prs, p.SAMO_NASLOV, "Popravci i konačne koordinate", biljeske=(
        "Linearna nesuglasica raspoređuje se proporcionalno duljinama strana (približno "
        "izjednačenje, PREDAVANJE 5): dulja strana dobiva veći popravak. Zbroj popravaka jednak "
        "je fy odnosno fx, pa zadnja strana završava točno u B."))
    redovi = [["Strana", "d (m)", "Δy (m)", "Δx (m)", "vy (mm)", "vx (mm)"]]
    for red, strana in zip((9, 10, 11, 12), ("A → 1", "1 → 2", "2 → 3", "3 → B"), strict=True):
        redovi.append([strana, _m(u[f"d{red}"]), _m(r[f"dy{red}"]), _m(r[f"dx{red}"]),
                       _m(r[f"vy{red}"] * 1000, 1), _m(r[f"vx{red}"] * 1000, 1)])
    c.tablica(s, X0, Y0 + 0.1, W - 2 * X0, redovi, ime="Popravci", sz=16, visina_retka=0.48,
              sirine=[1.6, 1.8, 2.3, 2.3, 2.0, W - 2 * X0 - 10.0])
    redovi = [["Točka", "y (E)", "x (N)"]]
    redovi.append(["A (zadano)", _m(u["ya"], 2), _m(u["xa"], 2)])
    for t in ("1", "2", "3"):
        redovi.append([t, _m(r[f"y{t}"], 2), _m(r[f"x{t}"], 2)])
    redovi.append(["B (zadano)", _m(u["yb"], 2), _m(u["xb"], 2)])
    c.tablica(s, X0, Y0 + 2.7, 7.0, redovi, ime="Koordinate", sz=16, visina_retka=0.43,
              sirine=[2.0, 2.5, 2.5])
    c.formula(s, X0 + 7.5, Y0 + 2.7, W - 2 * X0 - 7.5, 1.8, [
        "vy = fy · d / Σd",
        "vx = fx · d / Σd",
    ], ime="Formule", sz=24)


def _presjeci(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Kad nema vlaka: presjeci i slobodno stajalište", biljeske=(
        "Iz PREDAVANJA 6: presijecanje naprijed (s poznatih točaka na novu), natrag (s nove "
        "točke na poznate) i slobodno stajalište (pravci i duljine na više poznatih točaka). "
        "Danas se slobodno stajalište računa programom u totalnoj stanici; kod presjeka "
        "pazimo na geometriju (kut presjeka ni premali ni preveliki)."))
    metode = [
        ("Presijecanje naprijed", "mjere se kutovi na dvije poznate točke prema novoj"),
        ("Presijecanje natrag", "na novoj točki pravci prema 3 poznate točke"),
        ("Slobodno stajalište", "pravci i duljine na ≥ 2 poznate točke – program u instrumentu"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(3, 3, X0, Y0, W - 2 * X0, 2.3),
                                                  metode, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Metoda {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17,
                 boja_naslova=T.ACCENT_1 if i == 2 else T.TEXT_2)
    _popis(s, X0, Y0 + 2.7, W - 2 * X0, 2.6, [
        "Točke ravnomjerno raspoređene po horizontu",
        "Omjer najdulje i najkraće vizure ne veći od 1 : 3",
        "Prekobrojna mjerenja (više od minimuma) za kontrolu",
    ], ime="Pravila", sz=19, razmak=10)


def _sazetak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Ključni pojmovi", biljeske="Pojmovi za kolokvij 2.")
    pojmovi = [
        ("Obostrano orijentiran vlak", "kontrola kutova i koordinata"),
        ("Kutna nesuglasica", "fβ = νBQ − (νPA + Σβ − n·180°)"),
        ("Dopušteno fβ", "20″ · √n"),
        ("Popravak kuta", "vβ = fβ / n"),
        ("Linearna nesuglasica", "fd = √(fy² + fx²)"),
        ("Popravci koordinata", "v = f · d / Σd"),
        ("Uzdužna / poprečna", "l: duljine, p: kutovi"),
        ("Slobodno stajalište", "program u instrumentu"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(8, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.2),
                                                  pojmovi, strict=True)):
        _kartica(s, *okv, naslov + "  ", "", ime=f"Pojam {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _run(s.shapes[-1].text_frame.paragraphs[0], "– " + opis, 17, T.TEXT_1)


def izradi() -> bytes:
    prs, W = z.osnova(NASLOV, "9. predavanje")
    z.naslovni_predavanja(prs, 9, NASLOV, (
        "Vrste poligonskih vlakova, računanje obostrano priključenog i orijentiranog vlaka "
        "(kutna i linearna nesuglasica, popravci), presjeci i slobodno stajalište."))
    _vrste(prs, W)
    _postupak(prs, W)
    z.odjeljak(prs, "Računanje vlaka", "Primjer iz vježbe 4")
    _kutovi(prs, W)
    _linearna(prs, W)
    _popravci(prs, W)
    _presjeci(prs, W)
    _sazetak(prs, W)
    z.zavrsni(prs)
    return zavrsi(prs)

