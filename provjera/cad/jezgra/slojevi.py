"""Slojevi DKP za Vježbu 5 prema TS za DKP i DGE v3.0 (tablice 1a i 1b) i blokovi iz tablice 2.2.

``PREDLOZAK`` su slojevi koje predložak već sadrži, a ``STUDENT`` slojevi koje student sam
izrađuje (učenje: novi sloj, boja iz indeksa ili palete boja, tip linije iz .lin datoteke,
debljina linije i isključen ispis). Boje su ACI indeksi (1 crvena, 3 zelena, 4 cijan …).
"""

from dataclasses import dataclass


@dataclass(frozen=True)
class Sloj:
    ime: str
    boja: int  # ACI
    tip_linije: str = "Continuous"
    opis: str = ""
    rgb: tuple[int, int, int] | None = None  # True Color / Color Book
    knjiga_boja: str | None = None  # npr. "1000$1000-2" (paleta boja Zbirke)
    # AutoCAD 2000 DXF nema True Color: pri spremanju boja prelazi u najbliži ACI.
    zamjenski_aci: tuple[int, ...] = ()
    debljina: int | None = None  # lineweight u 1/100 mm; None = Default
    ispis: bool = True


PREDLOZAK: tuple[Sloj, ...] = (
    Sloj("1_kc_medja", 3, opis="međe katastarskih čestica"),
    Sloj("1_kc_medja_spor", 1, "90202-1", "sporne međe"),
    Sloj("1_kc_medja_ko", 6, "90104-1", "granica katastarske općine"),
    Sloj("1_kc_broj", 3, opis="centroid katastarske čestice (blok kc)"),
    Sloj("1_kc_broj_m", 3, opis="centroid dijela čestice koja je multipoligon (blok kc)"),
    Sloj("2_zg", 4, opis="linija zgrade"),
    Sloj("2_zg_broj", 4, opis="centroid zgrade – način uporabe (blok zg)"),
    Sloj("2_zg_p", 4, "20402-1", "linija podzemne zgrade"),
    Sloj("2_zg_p_broj", 4, opis="centroid podzemne zgrade (blok zg)"),
    Sloj("2_zg_rb", 241, opis="redni broj zgrade (blok rb_z)"),
    Sloj("2_k_broj", 30, opis="kućni broj (blok kb)"),
    Sloj("3_uporaba", 5, "90203-1", "granica načina uporabe"),
    Sloj("3_uporaba_broj", 5, opis="centroid načina uporabe (blok uporaba)"),
    Sloj("4_sl_00", 8, opis="opća strukturna linija"),
    Sloj("6_z", 3, opis="znak pripadnosti"),
    Sloj("7_mjerilo", 5, opis="mjerilo izvornog plana"),
    Sloj("8_tocke", 190, opis="detaljne točke (blok tocke)"),
    Sloj("8_tocke_ogi", 190, opis="točke geodetske osnove (blok 10301-1)"),
    Sloj("10_linija_p_kc", 2, opis="privremeno zatvaranje katastarskih čestica"),
    Sloj("10_linija_p_z", 2, opis="privremeno zatvaranje zgrada"),
    Sloj("13_adrese", 2, opis="poligon adrese"),
    Sloj("13_adrese_naziv", 2, opis="centroid – naziv poligona adrese (blok adresa)"),
    Sloj("plot_okvir_500", 6, opis="područje u modelu koje se ispisuje (mjerilo 1:500)"),
    Sloj("plot_opis", 7, opis="zaglavlje i opis kopije plana (layout)"),
)

STUDENT: tuple[Sloj, ...] = (
    Sloj("4_sl_11", 8, opis="linije granice kolnika"),
    Sloj("4_sl_12", 8, opis="linije granice pločnika"),
    Sloj("plot_pmp", 155, "10406-1", "obodna linija područja mjerenih podataka (PMP)",
         debljina=30, ispis=False),
    Sloj("plot_kkp_hatch_150", 252, opis="ispune zgrada za stanovanje i poslovnih zgrada",
         rgb=(150, 150, 150), knjiga_boja="1000$1000-2", zamjenski_aci=(252, 253)),
    Sloj("plot_kkp_hatch_215", 254, opis="ispune gospodarskih i pomoćnih zgrada",
         rgb=(215, 215, 215), knjiga_boja="1000$1000-3", zamjenski_aci=(254,)),
)

SVI = {s.ime: s for s in PREDLOZAK + STUDENT}

# Tipovi linija koje predložak učitava iz 1000.lin (Zbirka kartografskih znakova 2018).
# 10406-1 student učitava sam (LINETYPE → Load → 1000.lin).
TIPOVI_PREDLOSKA = ("90202-1", "90104-1", "20402-1", "90203-1", "90209-1")

# Blokovi (TS, tablica 2.2): naziv → sloj i obavezni atribut.
BLOK_CESTICE, ATR_CESTICE = "kc", "KC_BROJ"
BLOK_ZGRADE, ATR_ZGRADE = "zg", "VRSTA"
BLOK_TOCKE, ATR_TOCKE = "tocke", "TOCKA"
BLOK_OSNOVE, ATR_OSNOVE = "10301-1", "TOCKA"

BOJE_ACI = {1: "crvena", 2: "žuta", 3: "zelena", 4: "cijan", 5: "plava", 6: "magenta", 7: "bijela/crna",
            8: "siva", 30: "narančasta (30)", 155: "plava (155)", 190: "ljubičasta (190)", 241: "ružičasta (241)"}


def opis_boje(aci: int) -> str:
    return BOJE_ACI.get(aci, f"indeks {aci}")
