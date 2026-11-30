"""15. predavanje: propisi, norme i standardi za izmjeru te sinteza kolegija.

Polazi od mape regulativa (TS za određivanje koordinata v2, TS za geodetske elaborate v3, TS
za DKP i DGE v3.0, Zbirka kartografskih znakova 2025, upute DGU) i ishoda 5 opisa predmeta.
"""

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

from provjera.powerpoint.adapteri.auditorne import (
    X0,
    Y0,
    Y1,
    T,
    _kartica,
    _krug,
    _mreza,
    _popis,
    _run,
    _slajd,
    _strelica,
    zavrsi,
)
from provjera.powerpoint.jezgra import predlozak as p
from provjera.powerpoint.mir import zajednicko as z

NASLOV = "Propisi, norme i standardi"


def _hijerarhija(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Hijerarhija propisa", biljeske=(
        "Zakon određuje što se radi, pravilnici kako, a tehničke specifikacije DGU daju "
        "konkretne tehničke zahtjeve, predloške i šifrarnike. Upute DGU objašnjavaju postupanje "
        "u pojedinim slučajevima."))
    razine = [
        ("Zakon", "Zakon o državnoj izmjeri i katastru nekretnina"),
        ("Pravilnici", "o načinu izvođenja osnovnih geodetskih radova (NN 112/2017) · "
                       "o geodetskim elaboratima (NN 7/26)"),
        ("Tehničke specifikacije DGU", "određivanje koordinata v2 · geodetski elaborati v3 · "
                                       "DKP i DGE v3.0"),
        ("Zbirke i upute", "Zbirka kartografskih znakova 2025 · upute (parcelacije, ceste, "
                           "zgrade)"),
    ]
    for i, (naslov, opis) in enumerate(razine):
        w = W - 2 * X0 - i * 1.2
        x = X0 + i * 0.6
        y = Y0 + i * 1.3
        _kartica(s, x, y, w, 1.15, naslov, opis, ime=f"Razina {i + 1}", sidro=MSO_ANCHOR.MIDDLE,
                 sz=16, ispuna=T.TEXT_2 if i == 0 else T.BACKGROUND_2,
                 boja_naslova=T.BACKGROUND_1 if i == 0 else T.ACCENT_1,
                 boja_teksta=T.BACKGROUND_1 if i == 0 else T.TEXT_1)


def _ts_koordinate(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "TS za određivanje koordinata", biljeske=(
        "Najvažnije za izmjeru na terenu – koristili smo ih kroz cijeli semestar: pomoćne točke "
        "(P08), CROPOS i RTK uvjeti (P13), terestričke metode i redukcije (P07, P12), "
        "transformacija T7D (P02)."))
    stavke = [
        ("Pomoćne točke", "CROPOS ili terestrički; IV. razred; privremena stabilizacija"),
        ("CROPOS / GNSS", "≥ 6 satelita, PDOP ≤ 5, VPPS/GPPS, ≤ 5 km, ≥ 5 s"),
        ("Terestrička mjerenja", "polarna, ortogonalna, lučni presjek; reducirane duljine"),
        ("Stereoizmjera", "dva neovisna modela ili model + kontrola"),
        ("Kvaliteta", "prema Pravilniku o geodetskim elaboratima"),
        ("Transformacija", "Helmert 7P ili T7D (HDKS ↔ HTRS96)"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(6, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.25),
                                                  stavke, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Stavka {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=17)


def _elaborat(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Sastavni dijelovi geodetskog elaborata", biljeske=(
        "Prema TS za geodetske elaborate v3 (pogl. II.B). Na vježbi 6 izradili ste popis "
        "koordinata i skicu izmjere – dva temeljna priloga. Predlošci su u Dodatku 2 TS-a."))
    dijelovi = ["Naslovna stranica", "Sadržaj", "Službeni podaci", "Popis koordinata",
                "Skica izmjere", "Iskaz površina", "Prijavni list i kopija plana (katastar)",
                "Prijavni list i kopija plana (ZK)", "Nacrt novog stanja (GML)",
                "Izvješće s prilozima"]
    for i, (okv, naslov) in enumerate(zip(_mreza(10, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.15),
                                          dijelovi, strict=True)):
        x, y, w, h = okv
        vjezba = naslov in ("Popis koordinata", "Skica izmjere")
        _kartica(s, x, y, w, h, naslov, "vježba 6" if vjezba else "", ime=f"Dio {i + 1}",
                 uvlaka=0.6, sidro=MSO_ANCHOR.MIDDLE, sz=15,
                 boja_naslova=T.ACCENT_1 if vjezba else T.TEXT_2)
        _krug(s, x + 0.12, y + h / 2 - 0.2, 0.4, str(i + 1), ime=f"Broj {i + 1}", sz=13,
              ispuna=T.ACCENT_1 if vjezba else T.TEXT_2)


def _dkp(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "TS za DKP i DGE i Zbirka kartografskih znakova", biljeske=(
        "Grafički dio elaborata izrađuje se prema TS za DKP i DGE: propisani slojevi, "
        "atributni blokovi, šifrarnici (vrsta, stabilizacija, nastanak točaka) i stilovi "
        "ispisa (.ctb). Kartografski znakovi i blokovi su u Zbirci DGU."))
    _popis(s, X0, Y0 + 0.1, (W - 2 * X0) / 2 - 0.2, 5.2, [
        "Slojevi: 1_kc, 2_zg, 3_uporaba, 8_tocke…",
        "Atributni blokovi: 'tocke', 'kc', 'zg'…",
        "Šifrarnici točaka: vrsta, stabilizacija, nastanak",
        "Točke na dvije decimale",
        "Stilovi ispisa: G-DGE .ctb (dodatak TS)",
    ], ime="DKP i DGE", sz=18, razmak=10, naslov="TS za DKP i DGE")
    x = X0 + (W - 2 * X0) / 2 + 0.2
    _popis(s, x, Y0 + 0.1, W - x - X0, 5.2, [
        "Zbirka kartografskih znakova 2025 (PDF)",
        "Blokovi za mjerila 1 : 1000, 1 : 5000, 1 : 25 000",
        "Tipovi linija (.lin), oblici (.shx), ispune (.pat)",
        "Koristiti samo službene blokove",
    ], ime="Zbirka", sz=18, razmak=10, naslov="Zbirka DGU")


def _struka(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Struka, norme i odgovornost", biljeske=(
        "Geodetske elaborate izrađuju i potpisuju ovlašteni inženjeri geodezije (HKOIG). "
        "Norme ISO 17123 propisuju terenske postupke ispitivanja instrumenata. Za prostorne "
        "podatke važni su i standardi razmjene (GML, DXF) i infrastruktura prostornih podataka."))
    stavke = [
        ("Ovlašteni inženjer geodezije", "izrađuje i potpisuje elaborat (HKOIG)"),
        ("ISO 17123", "terensko ispitivanje geodetskih instrumenata"),
        ("Formati razmjene", "DXF (grafika), CSV (koordinate), GML (nacrt novog stanja)"),
        ("Upute DGU", "parcelacijski elaborati, ceste, evidentiranje zgrada"),
    ]
    for i, (okv, (naslov, opis)) in enumerate(zip(_mreza(4, 2, X0, Y0, W - 2 * X0, Y1 - Y0, 0.25),
                                                  stavke, strict=True)):
        _kartica(s, *okv, naslov, opis, ime=f"Struka {i + 1}", sidro=MSO_ANCHOR.MIDDLE, sz=18)


def _sinteza(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Sinteza: od terena do elaborata", biljeske=(
        "Cijeli kolegij u jednom pogledu: svaki korak ima svoje predavanje i vježbu."))
    koraci = [("Sustav", "HTRS96/TM, HVRS71\nP02–P03"),
              ("Osnova", "CROPOS, poligonski\nvlak · P08–P09, V4"),
              ("Mjerenja", "kutovi, duljine, visine\nP05–P11, V3, V5"),
              ("Detalj", "tahimetrija, RTK\nP12–P13, V6"),
              ("Elaborat", "popis, skica, TS DGU\nP15, V6")]
    sirina = (W - 2 * X0 - 4 * 0.45) / 5
    for i, (naslov, opis) in enumerate(koraci):
        x = X0 + i * (sirina + 0.45)
        o = _kartica(s, x, Y0 + 0.3, sirina, 2.2, naslov, opis, ime=f"Korak {i + 1}",
                     sidro=MSO_ANCHOR.MIDDLE, sz=15, ispuna=T.TEXT_2, boja_naslova=T.BACKGROUND_1,
                     boja_teksta=T.BACKGROUND_1)
        for odlomak in o.text_frame.paragraphs:
            odlomak.alignment = PP_ALIGN.CENTER
        if i < 4:
            _strelica(s, x + sirina + 0.07, Y0 + 1.2, 0.3, 0.4, ime=f"Strelica {i + 1}")
    _popis(s, X0, Y0 + 3.0, W - 2 * X0, 2.3, [
        "Kontrola na svakom koraku: nesuglasice, tolerancije, kontrolne mjere",
        "Točnost primjerena svrsi – i propisana (TS, pravilnici)",
        "Nove tehnologije nadopunjuju klasične metode, ne zamjenjuju propise",
    ], ime="Poruke", sz=19, razmak=10)


def _ispit(prs, W) -> None:
    s = _slajd(prs, p.SAMO_NASLOV, "Kolokvij 2 i završni ispit", biljeske=(
        "Kolokvij 2 obuhvaća predavanja 8–15 (Moodle). Usmeni ispit je obavezan za sve."))
    _popis(s, X0, Y0 + 0.1, W - 2 * X0, 5.2, [
        "Kolokvij 2 (Moodle): predavanja 8–15 – geodetska osnova, poligonometrija, nivelman, "
        "izmjera detalja, GNSS, nove tehnologije, propisi",
        "Uvjeti: sve vježbe predane, praktični kolokvij položen, prisutnost na terenima",
        "Uspješni kolokviji oslobađaju pismenog ispita",
        "Usmeni ispit je obavezan za sve studente",
    ], ime="Ispit", sz=20, razmak=14)


def izradi() -> bytes:
    prs, W = z.osnova(NASLOV, "15. predavanje")
    z.naslovni_predavanja(prs, 15, NASLOV, (
        "Hijerarhija propisa, TS DGU (koordinate, elaborati, DKP i DGE), Zbirka kartografskih "
        "znakova, struka i norme, sinteza kolegija i ispit."))
    _hijerarhija(prs, W)
    _ts_koordinate(prs, W)
    _elaborat(prs, W)
    _dkp(prs, W)
    _struka(prs, W)
    z.odjeljak(prs, "Sinteza kolegija", "Od terena do elaborata")
    _sinteza(prs, W)
    _ispit(prs, W)
    z.zavrsni(prs)
    return zavrsi(prs)
