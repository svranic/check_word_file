"""Vježba 4: obostrano priključen i orijentiran poligonski vlak.

Excel predložak i provjera: ``provjera.excel`` s profilom ``profili/excel/mir_vjezba_4.toml``
(list „Poligonski vlak”). Primjer je isti kao u 9. predavanju (``primjeri.vlak``).
"""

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
    _popis,
    _slajd,
    zavrsi,
)
from provjera.powerpoint.jezgra import predlozak as p
from provjera.powerpoint.mir import OZNAKA
from provjera.powerpoint.mir import crtez as c
from provjera.powerpoint.mir import primjeri
from provjera.powerpoint.mir import zajednicko as z

NASLOV = "Poligonski vlak"
NAZIV_DATOTEKE = f"Ime_Prezime_{OZNAKA}_Vjezba_4.xlsx"


def _cilj(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Što radimo na vježbi 4", biljeske=(
        "Vježba primjenjuje 9. predavanje. Svaki student dobiva vlastiti vlak: koordinate "
        "P, A, B, Q, pet lijevih kutova i četiri duljine. Dopušteno odstupanje se u ovoj "
        "vježbi ne provjerava, ali ga treba izračunati i komentirati."))
    brojke = [("5 kutova", "lijevi β na A, 1, 2, 3, B"), ("4 strane", "duljine 100–250 m"),
              ("fβ, fd", "kutna i linearna"), ("7 bodova", "predaja u 10. tjednu")]
    for i, (okv, (broj, opis)) in enumerate(zip(_mreza(4, 4, X0, Y0, W - 2 * X0, 1.8), brojke,
                                                strict=True)):
        o = _kartica(s, *okv, broj, opis, ime=f"Ključno {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=16,
                     boja_naslova=T.ACCENT_1)
        o.text_frame.paragraphs[0].runs[0].font.size = Pt(34)
        for odlomak in o.text_frame.paragraphs:
            odlomak.alignment = PP_ALIGN.CENTER
    _popis(s, X0, Y0 + 2.2, W - 2 * X0, 3.2, [
        "Izračunati koordinate triju novih poligonskih točaka",
        "Kontrole: prijenos smjera do B → Q i zatvaranje koordinata u B",
        "Rezultat: koordinate na cm, nesuglasice fβ i fd",
    ], ime="Ciljevi", sz=20, razmak=12)


def _shema(prs, W) -> None:
    u, r = primjeri.vlak()
    s = _slajd(prs, p.SAMO_NASLOV, "Vlak iz primjera", biljeske=(
        "Shema u mjerilu prema koordinatama primjera (osobni zadaci imaju drukčije podatke). "
        "P i Q su orijentacijske točke – na njima se ne stoji, samo se viziraju s A i B."))
    tocke = {"P": (u["yp"], u["xp"]), "A": (u["ya"], u["xa"]),
             "1": (r["y1"], r["x1"]), "2": (r["y2"], r["x2"]), "3": (r["y3"], r["x3"]),
             "B": (u["yb"], u["xb"]), "Q": (u["yq"], u["xq"])}
    ys = [t[0] for t in tocke.values()]
    xs = [t[1] for t in tocke.values()]
    rub = 60
    pl = c.Platno(s, X0, Y0 + 0.1, 7.2, 5.2, min(ys) - rub, max(ys) + rub, min(xs) - rub,
                  max(xs) + rub)
    c.linija(pl, tocke["P"], tocke["A"], ime="Orijentacija P", boja=T.ACCENT_4, debljina=1.5,
             crtkano=True)
    c.linija(pl, tocke["B"], tocke["Q"], ime="Orijentacija Q", boja=T.ACCENT_4, debljina=1.5,
             crtkano=True)
    c.poligon(pl, [tocke[k] for k in ("A", "1", "2", "3", "B")], ime="Vlak", boja=T.ACCENT_1,
              debljina=3)
    for naziv, t in tocke.items():
        poznata = naziv in "PABQ"
        c.tocka(pl, t, ime=f"Točka {naziv}", vrsta="trokut" if poznata else "krug",
                boja=T.TEXT_2 if poznata else T.ACCENT_1, d=0.24 if poznata else 0.18)
        c.oznaka(pl, t, naziv, ime=f"Natpis {naziv}", pomak=(0.3, -0.15), sz=18, b=True, w=0.4)
    c.os_sjevera(pl, (max(ys) + rub * 0.5, max(xs) - rub), 0.8, ime="Sjever", tekst="N")
    x = X0 + 7.7
    legenda = [("trokut", T.TEXT_2, "zadane točke (koordinate)"),
               ("krug", T.ACCENT_1, "nove poligonske točke")]
    for i, (vrsta, boja, tekst) in enumerate(legenda):
        y = Y0 + 0.3 + i * 0.5
        c.marker(s, x + 0.15, y, ime=f"Legenda {i}", vrsta=vrsta, boja=boja, d=0.22)
        c.natpis(s, x + 2.2, y, tekst, ime=f"Legenda tekst {i}", sz=16, w=3.6,
                 poravnanje=PP_ALIGN.LEFT)
    _popis(s, x, Y0 + 1.5, W - x - X0, 3.8, [
        "Zadano: P, A, B, Q (y, x)",
        "Mjereno: β na A, 1, 2, 3, B i duljine 4 strane",
        "Traži se: y, x točaka 1, 2, 3",
    ], ime="Zadano", sz=18, razmak=10)


def _obrazac(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Kako izgleda list u Excelu", biljeske=(
        "Obrazac je širi od dosadašnjih: stupci B–P. Pomoćni izračuni idu od stupca R "
        "nadalje. Smjerni kut strane upisuje se u redak početne točke strane."))
    c.tablica(s, X0, Y0 + 0.1, W - 2 * X0, [
        ["Stupci", "Sadržaj", "Retci"],
        ["C–E", "lijevi kut β (zadano, °  ′  ″)", "9–13 (A, 1, 2, 3, B)"],
        ["F", "popravak vβ (″), fβ u F16", "9–13, 16"],
        ["G–I", "smjerni kut ν (strana iz točke u retku)", "8 (P→A), 9–12, 13 (kontrola), 14"],
        ["J", "duljina d (zadano), Σd u J16", "9–12, 16"],
        ["K–L", "Δy, Δx; fy, fx u K16, L16", "9–12, 16"],
        ["M–N", "popravci vy, vx; fd u M16", "9–12, 16"],
        ["O–P", "koordinate y, x (P, A, B, Q zadane)", "8–14"],
    ], ime="Raspored", sz=16, visina_retka=0.55, sirine=[1.4, 6.6, W - 2 * X0 - 8.0])
    _popis(s, X0, Y0 + 4.7, W - 2 * X0, 0.7, [
        "Pomoćni izračuni (decimalni stupnjevi, sekunde) od stupca R",
    ], ime="Napomena", sz=17)


def _excel(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Ključne formule u Excelu", biljeske=(
        "Primjer adresa iz rješenja; vaše pomoćne ćelije mogu biti drugdje. Kut sveden na "
        "±180° prije pretvorbe u sekunde: MOD(…+180;360)−180."))
    stavke = [
        ("νPA iz koordinata", "=MOD(DEGREES(ATAN2(P9-P8;O9-O8));360)"),
        ("fβ u sekundama", "=(MOD(νBQ-(νPA+SUM(β)-5*180)+180;360)-180)*3600"),
        ("Prijenos smjera", "=MOD(ν_prethodni+β+vβ/3600-180;360)"),
        ("Δy, Δx", "=J9*SIN(RADIANS(ν))   =J9*COS(RADIANS(ν))"),
        ("fy", "=(O13-O9)-SUM(K9:K12)"),
        ("Popravak vy", "=$K$16*J9/$J$16"),
    ]
    for i, (okv, (naslov, formula)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0,
                                                            0.25), stavke, strict=True)):
        o = _kartica(s, *okv, naslov, formula, ime=f"Excel {i + 1}", sidro=MSO_ANCHOR.MIDDLE,
                     sz=16)
        for odlomak in list(o.text_frame.paragraphs)[1:]:
            for run in odlomak.runs:
                run.font.name = "Consolas"


def _zadatak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Zadatak i predaja", biljeske=(
        "Osobni predložak s vlastitim podacima preuzimate u e-učenju; ime, prezime i JMBAG su "
        "zaključani, a formule pišete sami."))
    _popis(s, X0, Y0 + 0.1, W - 2 * X0, 5.2, [
        f"Predaja: {NAZIV_DATOTEKE} · rok: 10. tjedan · 7 bodova",
        "List „Poligonski vlak”: svi žuti rezultati formulama",
        "Kutovi u ° ′ ″, popravci kutova u sekundama (decimalno, bez zaokruživanja)",
        "Duljine, Δy, Δx, popravci i nesuglasice na mm; koordinate na cm",
        "Kontrole: ν B→Q prijenosom = zadani; zadnja strana završava u B",
        "Prije predaje provjerite datoteku u aplikaciji za samoprovjeru",
    ], ime="Predaja", sz=20, razmak=12)


def _pogreske(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Česte pogreške", biljeske=(
        "Ove pogreške aplikacija za samoprovjeru prepoznaje i javlja."))
    pogreske = [
        ("Desni umjesto lijevih kutova", "formula vrijedi za lijeve kutove β"),
        ("fβ s krivim predznakom", "TREBA − IMA: νBQ − (νPA + Σβ − n·180°)"),
        ("fβ od ≈ 360°", "svedite razliku na ±180° (MOD)"),
        ("Popravci po kutovima zaokruženi", "vβ = fβ / n, bez zaokruživanja"),
        ("Popravci jednaki za sve strane", "v proporcionalni duljinama: f · d / Σd"),
        ("Koordinate bez popravaka", "prethodna + Δ + v"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.25),
                                                  pogreske, strict=True)):
        x, y, w, h = okv
        _kartica(s, x, y, w, h, naslov, opis, ime=f"Pogreška {i + 1}", uvlaka=0.7,
                 sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _krug(s, x + 0.18, y + h / 2 - 0.26, 0.52, "✗", ime=f"Oznaka pogreške {i + 1}", sz=18)


def izradi() -> bytes:
    prs, W = z.osnova(NASLOV, "Vježba 4")
    z.naslovni_vjezbe(prs, 4, NASLOV, (
        "Vježba 4: računanje obostrano priključenog i orijentiranog poligonskog vlaka s tri "
        "nove točke – kutna i linearna nesuglasica, popravci, koordinate."))
    _cilj(prs, W)
    _shema(prs, W)
    _obrazac(prs, W)
    _excel(prs, W)
    z.odjeljak(prs, "Vježba 4 – zadatak", "Osobni predložak, predaja i provjera")
    _zadatak(prs, W)
    _pogreske(prs, W)
    z.zavrsni(prs)
    return zavrsi(prs)
