"""12. predavanje: izmjera detalja – sadržaj, metode (ortogonalna, polarna, lučni presjek,
GNSS, stereoizmjera), kodiranje i skica izmjere, popis koordinata prema TS DGU.

Polazi od PREDAVANJE_3.pdf (metode snimanja), TAHIMETRIJA.pdf i TS za određivanje koordinata
(pogl. 3), TS za geodetske elaborate (pogl. 4 Popis koordinata) i TS za DKP i DGE (šifre
vrste, stabilizacije i nastanka točaka, sloj 8_tocke). Primjer tahimetrije je iz vježbe 6.
"""

import math

from pptx.enum.text import MSO_ANCHOR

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
from provjera.powerpoint.mir import primjeri
from provjera.powerpoint.mir import zajednicko as z
from provjera.zajednicko import geodezija as g

NASLOV = "Izmjera detalja"

# Ortogonalna metoda: mjerna linija A–B i točka P (apscisa a, ordinata o desno od linije).
ORT_A, ORT_B = (512340.25, 5021875.40), (512431.10, 5021912.65)
ORT_APSCISA, ORT_ORDINATA = 42.35, 8.20


def _m(v: float, dec: int = 2) -> str:
    return f"{v:,.{dec}f}".replace(",", " ").replace(".", ",").replace("-", "−")


def _sadrzaj(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Što snimamo", biljeske=(
        "Detalj su objekti koje prikazujemo na planu ili unosimo u katastar. Za katastar su "
        "ključne lomne točke međa i zgrada; za topografske podloge i reljef i infrastruktura. "
        "Svaka točka dobiva broj i kod (vrsta objekta) već na terenu."))
    sadrzaj = [
        ("Međe i druge granice", "lomne točke katastarskih čestica"),
        ("Zgrade i građevine", "lomne točke, kućni brojevi"),
        ("Način uporabe", "granice kultura, ceste, vode"),
        ("Infrastruktura", "vodovi i objekti na vodovima"),
        ("Reljef", "točke terena, prijelomnice"),
        ("Identične točke", "veza s postojećim planom"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 3, X0, Y0, W - 2 * X0, Y1 - Y0),
                                                  sadrzaj, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Sadržaj {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=18)


def _metode(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Metode izmjere detalja (TS DGU)", biljeske=(
        "TS za određivanje koordinata (pogl. 3): CROPOS/GNSS, terestričke metode (polarna, "
        "ortogonalna, lučni presjek i kombinacije) te stereoizmjera. Za točke međa RTK zahtijeva "
        "najmanje 5 s mjerenja, PDOP ≤ 5 i udaljenost od referentne točke do 5 km."))
    metode = [
        ("Polarna (tahimetrija)", "smjer + duljina sa stajališta\nnajčešća terestrička metoda",
         True),
        ("Ortogonalna", "apscisa i ordinata od mjerne linije\nkratke mjere, gusti detalj", False),
        ("Lučni presjek", "dvije duljine s poznatih točaka\nkontrolne mjere", False),
        ("GNSS / CROPOS", "VPPS (RTK) ili GPPS\notvoren horizont", True),
        ("Stereoizmjera", "iz aerosnimaka – dva modela\nili model + kontrola", False),
        ("Kombinacija", "npr. RTK za osnovu,\ntotalna stanica uz zgrade", False),
    ]
    for i, (okv, (naslov, opis, glavna)) in enumerate(zip(_mreza(6, 3, X0, Y0, W - 2 * X0,
                                                                 Y1 - Y0), metode, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Metoda {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17,
                 boja_naslova=T.ACCENT_1 if glavna else T.TEXT_2)


def _ortogonalna(prs, W) -> None:
    ni = g.smjerni_kut(*ORT_A, *ORT_B)
    v = math.radians(ni)
    yp = ORT_A[0] + ORT_APSCISA * math.sin(v) + ORT_ORDINATA * math.cos(v)
    xp = ORT_A[1] + ORT_APSCISA * math.cos(v) - ORT_ORDINATA * math.sin(v)
    s = _slajd(prs, p.SAMO_NASLOV, "Ortogonalna metoda", biljeske=(
        "Između dviju poznatih točaka postavi se mjerna linija (vrpca). Za svaku točku detalja "
        "mjeri se apscisa a (duž linije) i ordinata o (okomito, desno pozitivno). Koordinate "
        "slijede iz smjernog kuta linije. Danas za kratke mjere i kontrolu."))
    pl = c.Platno(s, X0, Y0 + 0.1, 6.2, 5.2, -1.0, 11.0, -3.5, 4.5)
    a, b = (0.0, 0.0), (10.0, 0.0)
    pt = (4.2, -2.4)
    c.linija(pl, a, b, ime="Mjerna linija", boja=T.TEXT_2, debljina=3)
    c.linija(pl, (4.2, 0), pt, ime="Ordinata", boja=T.ACCENT_1, debljina=2.5)
    c.linija(pl, a, (4.2, 0), ime="Apscisa", boja=T.ACCENT_3, debljina=4)
    c.poligon(pl, [(3.9, 0), (3.9, -0.3), (4.2, -0.3)], ime="Pravi kut", boja=T.ACCENT_4,
              debljina=1)
    for t, naziv, pomak, vrsta in ((a, "A", (-0.3, 0.2), "trokut"), (b, "B", (0.3, 0.2), "trokut"),
                                   (pt, "P", (0.3, 0.2), "krug")):
        c.tocka(pl, t, ime=f"Točka {naziv}", vrsta=vrsta,
                boja=T.TEXT_2 if vrsta == "trokut" else T.ACCENT_1, d=0.22)
        c.oznaka(pl, t, naziv, ime=f"Natpis {naziv}", pomak=pomak, sz=18, b=True, w=0.4)
    c.oznaka(pl, (2.1, 0), "a", ime="Natpis a", pomak=(0, -0.3), sz=22, i=True, b=True,
             boja=T.ACCENT_3, w=0.4, font=c.FONT_FORMULE)
    c.oznaka(pl, (4.2, -1.2), "o", ime="Natpis o", pomak=(0.3, 0), sz=22, i=True, b=True,
             boja=T.ACCENT_1, w=0.4, font=c.FONT_FORMULE)
    x = X0 + 6.7
    c.formula(s, x, Y0 + 0.1, W - x - X0, 1.6, [
        "yP = yA + a·sin ν + o·cos ν",
        "xP = xA + a·cos ν − o·sin ν",
    ], ime="Formule", sz=21)
    c.tablica(s, x, Y0 + 1.95, W - x - X0, [
        ["Primjer", ""],
        ["νAB", g.dms_tekst(ni)],
        ["a, o", f"{_m(ORT_APSCISA)} m, {_m(ORT_ORDINATA)} m"],
        ["yP", _m(yp)],
        ["xP", _m(xp)],
    ], ime="Primjer", sz=17, visina_retka=0.5, istaknuti=(3, 4), sirine=[1.6, W - x - X0 - 1.6])
    o = _okvir(s, x, Y0 + 4.6, W - x - X0, 0.7, ime="Napomena")
    _run(o.text_frame.paragraphs[0], "Ordinata desno od linije A→B je pozitivna.", 16, T.ACCENT_4)


def _polarna(prs, W) -> None:
    u, r = primjeri.tahimetrija()
    s = _slajd(prs, p.SAMO_NASLOV, "Polarna metoda – tahimetrija", biljeske=(
        "Sa stajališta poznatih koordinata (pomoćna točka) orijentiramo se na poznatu točku, "
        "a zatim za svaku točku detalja mjerimo pravac, zenitni kut i kosu duljinu. Dobivamo "
        "položaj i visinu odjednom – zato „tahimetrija” (brzo mjerenje)."))
    c.formula(s, X0, Y0 + 0.1, 6.4, 3.1, [
        "z_or = νST − rT",
        "ν = r + z_or",
        "d = d′ · sin z      ΔH = d′ · cos z + i − s",
        "y = yS + d · sin ν      x = xS + d · cos ν",
        "H = HS + ΔH",
    ], ime="Formule", sz=20)
    _popis(s, X0, Y0 + 3.5, 6.4, 1.8, [
        "Isti račun kao vježba 2 (polarna metoda) + visine (11. predavanje)",
        "Totalna stanica računa koordinate na terenu – kontrola u obradi",
    ], ime="Napomene", sz=17, razmak=8)
    x = X0 + 6.9
    redovi = [["Točka", "d (m)", "y (E)", "x (N)", "H (m)"]]
    for red in range(12, 18):
        redovi.append([f"{int(u[f'broj{red}'])}", _m(r[f"d{red}"], 3), _m(r[f"y{red}"]),
                       _m(r[f"x{red}"]), _m(r[f"h{red}"])])
    sirina = W - x - X0
    c.tablica(s, x, Y0 + 0.1, sirina, redovi, ime="Primjer", sz=13, visina_retka=0.46,
              sirine=[0.7, 0.95, 1.3, 1.4, sirina - 4.35])
    o = _okvir(s, x, Y0 + 3.6, W - x - X0, 1.6, ime="Izvor")
    _run(o.text_frame.paragraphs[0], f"Primjer iz vježbe 6: z_or = {g.dms_tekst(r['z_or'])}",
         15, T.ACCENT_4)


def _skica(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Kodiranje i skica izmjere", biljeske=(
        "Na terenu svaka točka dobiva broj i kod (npr. međa, zgrada, rub ceste) – kod "
        "olakšava crtanje i provjeru. Skica izmjere u elaboratu crta se prema TS za DKP i DGE: "
        "detaljne točke kao atributni blok 'tocke' na propisanim slojevima, kartografski znakovi "
        "iz Zbirke DGU."))
    teren = [
        ("Broj točke", "jedinstven, kao u instrumentu"),
        ("Kod", "vrsta objekta (međa, zgrada, cesta…)"),
        ("Terenska skica", "linije između točaka, kontrolne mjere"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(3, 1, X0, Y0, 6.0, Y1 - Y0 - 0.2),
                                                  teren, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Teren {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17)
    x = X0 + 6.5
    _okvir(s, x, Y0, W - x - X0, 0.5, ime="Naslov DGE")
    _run(s.shapes[-1].text_frame.paragraphs[0], "Skica izmjere u DGE (CAD)", 20, T.TEXT_2, b=True)
    _popis(s, x, Y0 + 0.6, W - x - X0, 4.6, [
        "Detaljne točke: atributni blok 'tocke' (broj, visina, nastanak, vrsta, stabilizacija)",
        "Slojevi 8_tocke, 8_tocke-novo, 8_tocke-zamijenjeno",
        "Kartografski znakovi i blokovi iz Zbirke DGU (1000_BLOKOVI)",
        "Točke se kartiraju na dvije decimale",
        "Numeracija kao u terenskom zapisniku",
    ], ime="DGE", sz=17, razmak=8)


def _popis_koordinata(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Popis koordinata (TS za geodetske elaborate)", biljeske=(
        "Popis koordinata ima tri dijela: točke koje postaju dio katastarskog operata, točke "
        "geodetske osnove i pomoćne točke korištene za izmjeru, te točke geodetske situacije. "
        "Šifre vrste, stabilizacije i nastanka propisuje TS za DKP i DGE (pogl. 4.6.1). Uz "
        "analognu predaju prilaže se i CSV zapis (17 stupaca)."))
    c.tablica(s, X0, Y0 + 0.1, 6.6, [
        ["Stupac", "Sadržaj"],
        ["1", "broj točke"],
        ["2, 3", "E, N HTRS96/TM (m)"],
        ["4, 5", "visina terena, visina voda HVRS71"],
        ["6", "vrsta točke (šifra)"],
        ["7", "stabilizacija (šifra)"],
        ["8", "nastanak (šifra)"],
        ["9", "broj elaborata"],
        ["10, 11", "E, N za održavanje plana"],
    ], ime="Stupci", sz=15, visina_retka=0.5, sirine=[1.2, 5.4])
    x = X0 + 7.0
    c.tablica(s, x, Y0 + 0.1, W - x - X0, [
        ["Šifra", "Značenje (izbor)"],
        ["vrsta 13", "pomoćna točka"],
        ["vrsta 21", "lomna točka međe"],
        ["vrsta 23", "međa i ujedno zgrada"],
        ["vrsta 31", "lomna točka zgrade"],
        ["vrsta 41", "lomna točka načina uporabe"],
        ["stab. 1 / 6 / 9", "trajna oznaka / bez oznake / zgrada, zid"],
        ["nastanak 5 / 6", "polarna / GNSS izmjera"],
    ], ime="Šifre", sz=14, visina_retka=0.5, sirine=[1.9, W - x - X0 - 1.9])


def _kvaliteta(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Kvaliteta i kontrola izmjere detalja", biljeske=(
        "Kvalitetu podataka terenskih mjerenja propisuje Pravilnik o geodetskim elaboratima "
        "(TS za određivanje koordinata, 3.4). Kontrola je obavezna: dvostruko snimanje dijela "
        "točaka, kontrolne mjere i provjera na identičnim točkama."))
    kontrole = [
        ("Kontrolne mjere", "frontovi zgrada, udaljenosti između točaka mjerene vrpcom"),
        ("Dvostruko snimanje", "dio točaka s dva stajališta ili dvije metode"),
        ("Identične točke", "usporedba s postojećim planom"),
        ("Orijentacija", "kontrolna vizura na drugu poznatu točku"),
        ("RTK uvjeti", "PDOP ≤ 5, ≥ 6 satelita, ≥ 5 s, ≤ 5 km (TS)"),
        ("Dokumentacija", "zapisnici, skica, popis koordinata"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.25),
                                                  kontrole, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Kontrola {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17)


def _sazetak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Ključni pojmovi", biljeske="Pojmovi za kolokvij 2.")
    pojmovi = [
        ("Polarna metoda", "pravac, zenitni kut, duljina"),
        ("Ortogonalna metoda", "apscisa i ordinata od mjerne linije"),
        ("Lučni presjek", "dvije duljine s poznatih točaka"),
        ("Kod točke", "vrsta objekta na terenu"),
        ("Skica izmjere", "DGE: blok 'tocke', sloj 8_tocke"),
        ("Popis koordinata", "stupci 1–11, CSV 17 stupaca"),
        ("Šifre", "vrsta, stabilizacija, nastanak"),
        ("Kontrolne mjere", "frontovi, dvostruko snimanje"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(8, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.2),
                                                  pojmovi, strict=True)):
        _kartica(s, *okv, naslov + "  ", "", ime=f"Pojam {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17)
        _run(s.shapes[-1].text_frame.paragraphs[0], "– " + opis, 17, T.TEXT_1)


def izradi() -> bytes:
    prs, W = z.osnova(NASLOV, "12. predavanje")
    z.naslovni_predavanja(prs, 12, NASLOV, (
        "Sadržaj izmjere detalja, metode prema TS DGU (polarna, ortogonalna, lučni presjek, "
        "GNSS, stereoizmjera), kodiranje i skica izmjere, popis koordinata i kontrola."))
    _sadrzaj(prs, W)
    _metode(prs, W)
    _ortogonalna(prs, W)
    _polarna(prs, W)
    z.odjeljak(prs, "Od mjerenja do elaborata", "Skica izmjere i popis koordinata (DGU)")
    _skica(prs, W)
    _popis_koordinata(prs, W)
    _kvaliteta(prs, W)
    _sazetak(prs, W)
    z.zavrsni(prs)
    return zavrsi(prs)

