"""Prezentacija auditornih vježbi 2: proračunske tablice u Excelu i opis vježbe 2.

Obrasci i postupci računanja isti su kao u zadacima vježbe 2
(``provjera.excel.jezgra.zadaci``) jer ih provjera računa i uspoređuje.
"""

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Pt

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
    _ukloni,
    _zavrsni,
    naslovni,
    zavrsi,
)
from provjera.powerpoint.jezgra import predlozak as p

POVEZNICA = "https://provjera-word.streamlit.app/"


def _sto_je(prs, W) -> None:
    s = _slajd(prs, p.DVA_SADRZAJA, "Što je Excel?", biljeske=(
        "U geodeziji se Excel koristi za obradu mjerenja i proračune koji se ponavljaju: "
        "jednom napisana formula vrijedi za sve nove podatke."))
    _natuknice(_ph(s, 1), [
        "Program za proračunske tablice (Microsoft 365)",
        "Podaci u ćelijama, izračun formulama",
        "Promjena ulaznog podatka odmah mijenja sve rezultate",
        "Slični programi: Google Sheets, LibreOffice Calc",
    ])
    desno = _ph(s, 2)
    x, w = desno.left / 914400, desno.width / 914400
    _ukloni(desno)
    kartice = [
        ("Mjerenja", "zapisnici, sređivanje i kontrola podataka"),
        ("Proračuni", "trokuti, koordinate, površine, izjednačenja"),
        ("Prikaz", "tablice i grafikoni za izvješća"),
    ]
    for i, (okv, (naslov, tekst)) in enumerate(zip(_mreza(3, 1, x, Y0 + 0.1, w, 5.1),
                                                     kartice, strict=True)):
        _kartica(s, *okv, naslov, tekst, ime=f"Primjena {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=18)


def _celija(s, x, y, w, h, tekst: str, ime: str, *, ispuna=T.BACKGROUND_1, boja=T.TEXT_1,
            b: bool = False, sz: int = 14):
    o = _oblik(s, MSO_SHAPE.RECTANGLE, x, y, w, h, ime=ime, ispuna=ispuna, rub=T.ACCENT_4,
               zaobljenje=None)
    o.line.width = Pt(0.75)
    tf = o.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.paragraphs[0].alignment = PP_ALIGN.CENTER
    if tekst:
        _run(tf.paragraphs[0], tekst, sz, boja, b=b)
    return o


def _radna_knjiga(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Radna knjiga, list i ćelija", biljeske=(
        "Adresa ćelije je slovo stupca i broj retka. U traci formule vidi se formula, a u "
        "ćeliji njezin rezultat."))
    gw = (W - 2 * X0) * 0.5
    # Okvir naziva i traka formule iznad mreže.
    _celija(s, X0, Y0, 0.9, 0.45, "C8", "Okvir naziva", ispuna=T.BACKGROUND_2, b=True)
    traka = _celija(s, X0 + 1.0, Y0, gw - 1.0, 0.45, "", "Traka formule")
    traka.text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
    traka.text_frame.margin_left = Pt(6)
    _run(traka.text_frame.paragraphs[0], "fx   =K8/I8", 14, T.TEXT_2, b=True)
    stupci, retci = "ABCDE", 6
    cw = (gw - 0.5) / len(stupci)
    rh = 0.48
    y0 = Y0 + 0.65
    _celija(s, X0, y0, 0.5, rh, "", "Kut mreže", ispuna=T.BACKGROUND_2)
    for i, st in enumerate(stupci):
        _celija(s, X0 + 0.5 + i * cw, y0, cw, rh, st, f"Stupac {st}", ispuna=T.BACKGROUND_2, b=True)
    for r in range(retci):
        y = y0 + (r + 1) * rh
        _celija(s, X0, y, 0.5, rh, str(6 + r), f"Redak {6 + r}", ispuna=T.BACKGROUND_2, b=True)
        for i, st in enumerate(stupci):
            odabrana = st == "C" and r == 2
            o = _celija(s, X0 + 0.5 + i * cw, y, cw, rh, "12,47" if odabrana else "",
                        f"Ćelija {st}{6 + r}")
            if odabrana:
                o.line.color.theme_color = T.ACCENT_5
                o.line.width = Pt(2.5)
    ky = y0 + (retci + 1) * rh + 0.15
    for i, ime in enumerate(("Sinusov poučak", "Kosinusov poučak", "+")):
        kw = 1.9 if i < 2 else 0.45
        kx = X0 + 0.5 + sum((1.9, 1.9)[:i]) + 0.1 * i
        _celija(s, kx, ky, kw, 0.4, ime, f"List {i + 1}", ispuna=T.BACKGROUND_1 if i == 0
                else T.BACKGROUND_2, b=i == 0, sz=14)
    rx = X0 + gw + 0.5
    _popis(s, rx, Y0, W - X0 - rx, Y1 - Y0, [
        "Radna knjiga: datoteka .xlsx",
        "Radni list: kartica pri dnu (jedan zadatak – jedan list)",
        "Ćelija: sjecište stupca i retka, adresa npr. C8",
        "Raspon: C8:E10 – od C8 do E10",
        "Traka formule: prikaz i unos formule odabrane ćelije",
    ], ime="Pojmovi", sz=20 if W > 12 else 15, razmak=12)


def _vrpca(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Kartice vrpce", biljeske=(
        "Za vježbu 2 najvažnije su Polazno (oblik broja) i Formule (umetanje funkcije, "
        "praćenje prethodnika)."))
    kartice = [
        ("Datoteka", "spremi kao, izvoz u PDF, ispis"),
        ("Polazno", "font, poravnanje, oblik broja, decimale"),
        ("Umetanje", "tablice, grafikoni, slike, oblici"),
        ("Izgled stranice", "margine, orijentacija, područje ispisa"),
        ("Formule", "biblioteka funkcija, praćenje formula"),
        ("Podaci", "sortiranje, filtriranje, uvoz podataka"),
        ("Pregled", "pravopis, komentari, zaštita lista"),
        ("Prikaz", "zamrzavanje okna, zumiranje, rešetka"),
    ]
    stupaca = 4 if W > 12 else 2
    for i, (okv, (naslov, tekst)) in enumerate(zip(_mreza(8, stupaca, X0, Y0, W - 2 * X0, Y1 - Y0),
                                                     kartice, strict=True)):
        _kartica(s, *okv, naslov, tekst, ime=f"Kartica {naslov}", sidro=MSO_ANCHOR.MIDDLE)


def _formule(prs, W) -> None:
    s = _slajd(prs, p.DVA_SADRZAJA, "Pisanje formula", biljeske=(
        "U hrvatskim postavkama argumenti funkcije odvajaju se točkom sa zarezom, a "
        "decimalni znak je zarez."))
    _natuknice(_ph(s, 1), [
        "Formula počinje znakom =",
        "Operatori: +  −  *  /  ^ (potencija)",
        "Redoslijed: ^, zatim * i /, zatim + i −; zagrade mijenjaju redoslijed",
        "Argumenti funkcije odvajaju se s ; (npr. =ROUND(A1;2))",
        "Formula se poziva na ćelije, ne na prepisane brojeve",
    ], naslov="Pravila")
    desno = _ph(s, 2)
    x, w = desno.left / 914400, desno.width / 914400
    _ukloni(desno)
    primjeri = [
        ("=K8/I8", "dijeljenje vrijednosti dviju ćelija"),
        ("=SUM(C8:C10)", "zbroj raspona"),
        ("=SQRT(J12)", "drugi korijen"),
        ("=G8^2", "kvadrat broja"),
    ]
    for i, (okv, (formula, opis)) in enumerate(zip(_mreza(4, 1, x, Y0 + 0.1, w, 5.1, 0.2),
                                                    primjeri, strict=True)):
        _kartica(s, *okv, formula, opis, ime=f"Primjer {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=16,
                 boja_naslova=T.ACCENT_3)


def _adrese(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Relativne i apsolutne adrese", biljeske=(
        "Pri kopiranju formule relativna adresa se pomiče, a apsolutna ostaje. Tipka F4 "
        "u traci formule mijenja vrstu adrese."))
    adrese = [
        ("A1", "relativna – pomiče se pri kopiranju"),
        ("$A$1", "apsolutna – uvijek ista ćelija"),
        ("A$1", "redak zaključan"),
        ("$A1", "stupac zaključan"),
    ]
    oblici = []
    for i, (okv, (adresa, opis)) in enumerate(zip(_mreza(4, 4 if W > 12 else 2, X0, Y0,
                                                         W - 2 * X0, 2.4 if W > 12 else 2.9),
                                                   adrese, strict=True)):
        o = _kartica(s, *okv, adresa, opis, ime=f"Adresa {adresa}", sidro=MSO_ANCHOR.MIDDLE, sz=16,
                     boja_naslova=T.ACCENT_1)
        o.text_frame.paragraphs[0].runs[0].font.size = Pt(32)
        for odlomak in o.text_frame.paragraphs:
            odlomak.alignment = PP_ALIGN.CENTER
        oblici.append(o)
    y = Y0 + (2.8 if W > 12 else 3.3)
    _popis(s, X0, y, W - 2 * X0, Y1 - y, [
        "F4: A1 → $A$1 → A$1 → $A1",
        "Primjer: b u K9 je =$I$12*I9; kopirana u K10 postaje =$I$12*I10 (c = m · sin γ′)",
    ], ime="Napomene", sz=20, razmak=10)
    _animacije(s, [oblici[1:]])


def _kutovi(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Kutovi u Excelu", biljeske=(
        "Najčešća pogreška: =SIN(30) računa sinus 30 radijana, a ne 30°. Uvijek pretvorite "
        "kut funkcijom RADIANS."))
    koraci = [
        ("°′″ → decimalni stupnjevi", "=C8+D8/60+E8/3600"),
        ("stupnjevi → radijani", "=SIN(RADIANS(kut))\nisto za COS i TAN"),
        ("arkus-funkcije → stupnjevi", "=DEGREES(ASIN(x))\nisto za ACOS i ATAN"),
    ]
    strelica = 0.45
    bw = (W - 2 * X0 - 2 * (strelica + 0.3)) / 3
    oblici = []
    for i, (naslov, opis) in enumerate(koraci):
        x = X0 + i * (bw + strelica + 0.3)
        oblici.append(_kartica(s, x, Y0, bw, 2.4, naslov, opis, ime=f"Pretvorba {i + 1}",
                               sidro=MSO_ANCHOR.MIDDLE, sz=16 if W > 12 else 14,
                               ispuna=T.TEXT_2 if i == 0 else T.BACKGROUND_2,
                               boja_naslova=T.BACKGROUND_1 if i == 0 else T.TEXT_2,
                               boja_teksta=T.BACKGROUND_1 if i == 0 else T.TEXT_1))
        if i < 2:
            oblici.append(_strelica(s, x + bw + 0.15, Y0 + 0.95, strelica, 0.5,
                                    ime=f"Strelica {i + 1}"))
    _popis(s, X0, Y0 + 2.8, W - 2 * X0, Y1 - Y0 - 2.8, [
        "Trigonometrijske funkcije računaju u radijanima",
        "PI() = 3,14159…; 180° = PI() radijana",
        "Kotangens: =1/TAN(RADIANS(kut)) ili =COT(RADIANS(kut))",
    ], ime="Napomene", sz=20, razmak=10)
    _animacije(s, [oblici[1:3], oblici[3:]])


def _dms(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Rezultat u stupnjevima, minutama i sekundama", biljeske=(
        "Minute i sekunde moraju biti od 0 do 60. Ako sekunde zaokružite nakon INT-a za "
        "minute, 59,96″ postaje 60,0″ – zato zaokružujte ukupne sekunde."))
    koraci = [
        ("1. Kut u sekundama", "pomoćna ćelija, npr. N8:\n=ROUND(kut*3600;1)"),
        ("2. Stupnjevi", "=INT(N8/3600)"),
        ("3. Minute", "=INT(MOD(N8;3600)/60)"),
        ("4. Sekunde", "=MOD(N8;60)"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(4, 2, X0, Y0, W - 2 * X0, 3.6),
                                                   koraci, strict=True)):
        x, y, w, h = okv
        _kartica(s, x, y, w, h, naslov, opis, ime=f"Korak {i + 1}", sidro=MSO_ANCHOR.MIDDLE,
                 sz=16 if W > 12 else 14, uvlaka=0.85)
        _krug(s, x + 0.2, y + h / 2 - 0.33, 0.66, ("″", "°", "′", "″")[i],
              ime=f"Oznaka koraka {i + 1}", sz=22)
    savjet = _kartica(s, X0, Y0 + 3.9, W - 2 * X0, Y1 - Y0 - 3.9, "Pazite",
                      "minute i sekunde od 0 do 60 · popravke kutova raspoređujte u cijelim "
                      "sekundama", ime="Savjet", sidro=MSO_ANCHOR.MIDDLE, sz=18, uvlaka=0.85)
    _krug(s, X0 + 0.2, savjet.top / 914400 + savjet.height / 914400 / 2 - 0.33, 0.66, "!",
          ime="Oznaka savjeta", ispuna=T.ACCENT_6)


def _funkcije(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Osnovne funkcije", biljeske=(
        "Ove funkcije su dovoljne za sve zadatke. Druge funkcije nisu zabranjene, ali ih "
        "nastavnik dodatno pregleda."))
    skupine = [
        ("Trigonometrijske", "SIN · COS · TAN · COT\nASIN · ACOS · ATAN · ATAN2"),
        ("Kutovi", "RADIANS · DEGREES · PI"),
        ("Matematičke", "SQRT · POWER · ABS · SIGN\nROUND · INT · TRUNC · MOD"),
        ("Zbroj i usporedba", "SUM · MIN · MAX"),
        ("Logičke", "IF · AND · OR · NOT"),
        ("Umetanje funkcije", "Formule → Umetni funkciju (fx)\nili upišite =naziv("),
    ]
    stupaca = 3 if W > 12 else 2
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, stupaca, X0, Y0, W - 2 * X0, Y1 - Y0),
                                                   skupine, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Funkcije {i + 1}", sidro=MSO_ANCHOR.MIDDLE,
                 sz=16 if W > 12 else 14)


def _odjeljak(prs) -> None:
    s = _slajd(prs, p.ODJELJAK, "Vježba 2 – Računanje trokuta")
    _ph(s, 1).text_frame.text = "Opis zadataka, obrasci i postupak izrade"


def _zadatak(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Zadatak", biljeske=(
        "Svaki student dobiva osobni predložak s vlastitim mjerenim podacima i jednim "
        "zadatkom. Ulazni podaci su zaključani."))
    brojke = [("1", "zadatak po studentu"), ("3", "vrste zadataka"),
              ("osobni", "ulazni podaci"), (".xlsx", "Excel radna knjiga")]
    for i, (okv, (broj, opis)) in enumerate(zip(_mreza(4, 4, X0, Y0, W - 2 * X0, 1.9), brojke,
                                                 strict=True)):
        o = _kartica(s, *okv, broj, opis, ime=f"Zahtjev {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=16,
                     boja_naslova=T.ACCENT_1)
        o.text_frame.paragraphs[0].runs[0].font.size = Pt(40 if W > 12 else 28)
        for odlomak in o.text_frame.paragraphs:
            odlomak.alignment = PP_ALIGN.CENTER
    _popis(s, X0, Y0 + 2.3, W - 2 * X0, Y1 - Y0 - 2.3, [
        "Otvorite svoj osobni predložak – zadatak i mjereni podaci već su upisani",
        "Sve rezultate izračunajte formulama u označenim ćelijama obrasca",
        "Datoteku predajte pod nazivom Ime_Prezime_GiG_OG_Vjezba_2.xlsx",
    ], ime="Opis zadatka", sz=20, razmak=12)


def _tri_zadatka(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Tri vrste zadataka", biljeske=(
        "Zadaci se dodjeljuju redom po popisu studenata: sinusov, kosinusov, tangensov "
        "poučak, pa ponovno sinusov…"))
    zadaci = [
        ("Sinusov poučak", "obrazac br. 13\n\nzadano: mjereni kutovi α, β, γ i stranica a\n"
                           "traži se: izjednačeni kutovi, stranice b i c"),
        ("Kosinusov poučak", "obrazac br. 14 – cos\n\nzadano: stranice b, c i kut α između njih\n"
                             "traži se: stranica a, kutovi β i γ"),
        ("Tangensov poučak", "obrazac br. 14 – tan\n\nzadano: stranice b, c i kut α između njih\n"
                             "traži se: kutovi β i γ, stranica a"),
    ]
    oblici = []
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(3, 3 if W > 12 else 1, X0, Y0, W - 2 * X0,
                                                         Y1 - Y0, 0.3 if W > 12 else 0.2),
                                                   zadaci, strict=True)):
        oblici.append(_kartica(s, *okv, naslov, opis, ime=f"Zadatak {i + 1}",
                               sidro=MSO_ANCHOR.MIDDLE, sz=20 if W > 12 else 14))
    _animacije(s, [[oblici[1]], [oblici[2]]])


def _obrazac(prs, W, naslov: str, koraci: list[tuple[str, str]], kontrola: str,
             biljeske: str) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, naslov, biljeske=biljeske)
    n = len(koraci)
    visina = (Y1 - Y0 - 1.0) / n
    for i, (oznaka, formula) in enumerate(koraci):
        y = Y0 + i * visina
        _krug(s, X0, y + (visina - 0.55) / 2, 0.55, str(i + 1), ime=f"Korak {i + 1}", sz=18)
        o = _okvir(s, X0 + 0.8, y, W - 2 * X0 - 0.8, visina, ime=f"Formula {i + 1}",
                   sidro=MSO_ANCHOR.MIDDLE)
        odlomak = o.text_frame.paragraphs[0]
        _run(odlomak, oznaka + ":  ", 20 if W > 12 else 17, T.TEXT_2, b=True)
        _run(odlomak, formula, 20 if W > 12 else 17)
    k = _kartica(s, X0, Y1 - 0.85, W - 2 * X0, 0.85, "Kontrola:  ", "", ime="Kontrola",
                 sidro=MSO_ANCHOR.MIDDLE, sz=18, ispuna=T.TEXT_2, boja_naslova=T.BACKGROUND_1)
    _run(k.text_frame.paragraphs[0], kontrola, 18, T.BACKGROUND_1)


def _sinus(prs, W) -> None:
    _obrazac(prs, W, "Sinusov poučak (obrazac 13)", [
        ("Odstupanje", "fβ = 180° − (α + β + γ)"),
        ("Popravak", "vβ = fβ / 3; v₁ + v₂ + v₃ = fβ u cijelim sekundama"),
        ("Izjednačeni kutovi", "α′ = α + v₁,  β′ = β + v₂,  γ′ = γ + v₃"),
        ("Modul", "m = a / sin α′"),
        ("Stranice", "b = m · sin β′,  c = m · sin γ′"),
    ], "α′ + β′ + γ′ = 180° 00′ 00″ · a = b · cos γ′ + c · cos β′", (
        "Mjereni kutovi su na 10″, pa fβ najčešće nije djeljivo s 3. Popravke rasporedite "
        "na kutove u cijelim sekundama tako da im je zbroj točno fβ."))


def _kosinus(prs, W) -> None:
    _obrazac(prs, W, "Kosinusov poučak (obrazac 14 – cos)", [
        ("Kvadrati", "b², c²"),
        ("Stranica a", "a² = b² + c² − 2bc · cos α,  a = √a²"),
        ("Kut β", "cos β = (a² + c² − b²) / 2ac,  β = arccos(cos β)"),
        ("Kut γ", "cos γ = (a² + b² − c²) / 2ab,  γ = arccos(cos γ)"),
    ], "α + β + γ = 180° · a = (b / sin β) · sin α = (c / sin γ) · sin α", (
        "Kutove β i γ izrazite u stupnjevima, minutama i sekundama (postupak s INT i MOD)."))


def _tangens(prs, W) -> None:
    _obrazac(prs, W, "Tangensov poučak (obrazac 14 – tan)", [
        ("Pomoćne veličine", "B = cot(α / 2),  A = (b − c) / (b + c)"),
        ("Polurazlika", "(β − γ)/2 = arctan(A · B); predznak + ako je b > c"),
        ("Poluzbroj", "(β + γ)/2 = 90° − α/2"),
        ("Kutovi", "β = (β + γ)/2 + (β − γ)/2,  γ = (β + γ)/2 − (β − γ)/2"),
        ("Stranica a", "a² = b² + c² − 2bc · cos α"),
    ], "α + β + γ = 180° · a = (b / sin β) · sin α", (
        "Ako je b < c, polurazlika je negativna – kut tada ima predznak minus u ćeliji "
        "predznaka obrasca."))


_KORACI_1 = [
    ("Osobni predložak", "otvorite svoju datoteku iz e-učenja i provjerite ime i zadatak"),
    ("Spremanje", "Datoteka → Spremi kao: Ime_Prezime_GiG_OG_Vjezba_2.xlsx"),
    ("Ulazni podaci", "mjereni podaci su zaključani – ne mijenjajte ih"),
    ("Formule", "svaki rezultat formulom, pozivom na ćelije obrasca"),
]
_KORACI_2 = [
    ("Kutovi", "radijani za SIN/COS/TAN, rezultat u °′″ s INT i MOD"),
    ("Kontrola", "provjerite zbroj kutova i kontrolu stranice"),
    ("Web provjera", "učitajte datoteku i ispravite stavke označene s ✗"),
    ("Predaja", "spremite u Excelu i predajte u e-učenju"),
]


def _provjera(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Što se provjerava", biljeske=(
        f"Prije predaje provjerite datoteku na {POVEZNICA}. Provjera formulu računa i s "
        "drugim ulaznim podacima – prepisani broj ili formula koja vrijedi samo za vaše "
        "podatke ne prolazi."))
    lw = (W - 2 * X0 - 0.4) * 0.6
    stavke = [
        "Naziv Ime_Prezime_GiG_OG_Vjezba_2.xlsx",
        "List dodijeljenog zadatka i JMBAG u zaglavlju",
        "Ulazni podaci nepromijenjeni",
        "Svaki rezultat je formula, ne upisan broj",
        "Vrijednost rezultata točna",
        "Formula vrijedi i za druge ulazne podatke",
        "Kutovi: minute i sekunde od 0 do 60",
        "Popravci kutova u cijelim sekundama",
    ]
    _oblik(s, MSO_SHAPE.ROUNDED_RECTANGLE, X0, Y0, lw, Y1 - Y0, ime="Podloga pravila",
           zaobljenje=0.04)
    sz = 18 if W > 12 else 15
    _popis(s, X0 + 0.2, Y0 + 0.1, lw - 0.4, Y1 - Y0 - 0.2, stavke, ime="Pravila", sz=sz,
           znak="✓", boja_znaka="accent5", razmak=6, naslov="Provjerava se", oznake=False)
    rx = X0 + lw + 0.4
    _kartica(s, rx, Y0, W - X0 - rx, Y1 - Y0, "Web provjera",
             f"{POVEZNICA}\n\nodaberite Vježbu 2 i učitajte .xlsx\n\n"
             "datoteka se ne sprema i ne šalje nastavniku", ime="Web provjera",
             sidro=MSO_ANCHOR.MIDDLE, sz=16 if W > 12 else 14)


_POGRESKE = [
    ("Upisan broj", "rezultat mora biti formula"),
    ("Stupnjevi u SIN", "=SIN(RADIANS(kut)), ne =SIN(kut)"),
    ("60 sekundi", "zaokružite ukupne sekunde, ne nakon INT-a"),
    ("Promijenjeni podaci", "mjereni podaci ostaju kakvi jesu"),
    ("Pomaknute adrese", "$ za ćeliju koja se ne smije pomicati"),
    ("Nije spremljeno u Excelu", "spremite datoteku u Excelu prije predaje"),
]


def izradi(omjer: str) -> bytes:
    """Prezentacija auditornih vježbi 2 u omjeru ``"16:9"`` ili ``"4:3"``."""
    prs = predlozak.osnova(omjer)
    W = predlozak.sirina_in(omjer)
    prs.core_properties.title = "Proračunske tablice – Excel"
    prs.core_properties.subject = "Osnove geoinformatike – auditorne vježbe"
    prs.core_properties.author = "doc. dr. sc. Saša Vranić"

    naslovni(prs, "Proračunske tablice – Excel", (
        "Cilj vježbe: upoznati Excel, formule i rad s kutovima, a zatim riješiti trokut "
        "po trigonometrijskom obrascu."))
    _sto_je(prs, W)
    _radna_knjiga(prs, W)
    _vrpca(prs, W)
    _formule(prs, W)
    _adrese(prs, W)
    _kutovi(prs, W)
    _dms(prs, W)
    _funkcije(prs, W)
    _odjeljak(prs)
    _zadatak(prs, W)
    _tri_zadatka(prs, W)
    _sinus(prs, W)
    _kosinus(prs, W)
    _tangens(prs, W)
    _postupak(prs, W, _KORACI_1, 1, "1/2")
    _postupak(prs, W, _KORACI_2, 5, "2/2")
    _provjera(prs, W)
    _pogreske_mreza(prs, W, _POGRESKE)
    _zavrsni(prs)
    return zavrsi(prs)
