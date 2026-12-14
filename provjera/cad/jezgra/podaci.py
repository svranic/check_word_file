"""Osobni podaci Vježbe 5 po Rbr.: dvije katastarske čestice, dvije zgrade, strukturne linije i točke.

Svaki student dobiva svoje područje u HTRS96/TM (E, N u metrima; u CAD-u je X = E, Y = N),
pa se predaja može provjeriti prema točnim koordinatama. Isto sjeme i Rbr. uvijek daju iste
podatke; koriste ih studentska aplikacija, tablica za nastavnika, nastavničko rješenje i provjera.

Raspored (lokalno: s uzduž regulacijske linije T1–T3, t okomito prema česticama)::

        T6 ─────── T5 ─────── T4
        │  čestica  │  čestica  │
        │   …/1     │   …/2     │
        T1 ─────── T2 ─────── T3      ← regulacijska linija (međa prema ulici)
        ════════ granica pločnika (4_sl_12) ════════
        ════════ granica kolnika  (4_sl_11) ════════
           O1                         O2     ← točke geodetske osnove (8_tocke_ogi)

Zgrada 1 (stambena) zadaje se konstrukcijom: pročelje je paralelno s regulacijskom linijom na
zadanoj udaljenosti, a bočni zid na zadanoj udaljenosti od međe T1–T6. Zgrada 2 (pomoćna)
zadaje se koordinatama prvog vrha, smjernim kutom prve stranice i dimenzijama (polarne
koordinate u CAD-u). Svi kutovi su geodetski smjerni kutovi (od sjevera, u smjeru kazaljke).
"""

import math
import random
from dataclasses import dataclass

from provjera.cad.jezgra.profil import Podaci
from provjera.zajednicko import geodezija

Tocka = tuple[float, float]  # (E, N)

# Ishodište mreže područja (HTRS96/TM, okolica Varaždina) i razmak područja po Rbr.
_E0, _N0 = 486_000.0, 5_128_000.0
_KORAK = 250.0
_STUPACA = 10

STAMBENE = {101: "kuća", 102: "stambena zgrada", 103: "zgrada mješovite uporabe"}
POMOCNE = {401: "garaža", 403: "drvarnica", 404: "spremište", 406: "pomoćna zgrada"}


@dataclass(frozen=True)
class Detaljna:
    broj: str
    e: float
    n: float

    @property
    def tocka(self) -> Tocka:
        return (self.e, self.n)


@dataclass(frozen=True)
class Cestica:
    broj: str
    vrhovi: tuple[str, ...]  # brojevi detaljnih točaka redom oko čestice


@dataclass(frozen=True)
class Zgrada:
    oznaka: str  # „Zgrada 1”
    vrsta: int  # način uporabe zgrade (TS, tablica 3.1)
    opis_vrste: str
    sloj_srafure: str
    vrhovi: tuple[Tocka, ...]  # 4 vrha redom (izračunati, za provjeru)
    duljina: float  # prva stranica (pročelje)
    sirina: float


@dataclass(frozen=True)
class Strukturna:
    sloj: str
    opis: str
    udaljenost: float  # od regulacijske linije T1–T3, na strani ulice
    produljenje: float  # preko okomica kroz T1 i T3
    pocetak: Tocka
    kraj: Tocka


@dataclass(frozen=True)
class OsobniPodaci:
    rbr: int
    katastarska_opcina: str
    mbr: str
    detaljni_list: str
    mjerilo: int
    izvorno_mjerilo: int
    tocke: tuple[Detaljna, ...]  # T1–T6 (8_tocke)
    osnova: tuple[Detaljna, ...]  # točke geodetske osnove (8_tocke_ogi)
    cestice: tuple[Cestica, ...]
    zgrade: tuple[Zgrada, ...]
    strukturne: tuple[Strukturna, ...]
    # Konstrukcijski parametri (tekst zadatka)
    smjer_regulacije: float  # smjerni kut T1→T3 (°)
    z1_od_regulacije: float
    z1_od_medje: float
    z2_pocetak: Tocka
    z2_smjer: float  # smjerni kut prve stranice zgrade 2 (°), zaokružen na 10″

    def tocka(self, broj: str) -> Tocka:
        return next(t.tocka for t in self.tocke + self.osnova if t.broj == broj)

    def poligon(self, cestica: Cestica) -> tuple[Tocka, ...]:
        return tuple(self.tocka(b) for b in cestica.vrhovi)

    @property
    def obod(self) -> tuple[Tocka, ...]:
        """Obodna linija područja mjerenih podataka (plot_pmp): T1–T2–T3–T4–T5–T6."""
        return tuple(t.tocka for t in self.tocke)

    @property
    def medje(self) -> tuple[tuple[str, str], ...]:
        """Sve međe bez ponavljanja (zajednička međa T2–T5 jednom)."""
        vidjeno: list[tuple[str, str]] = []
        for c in self.cestice:
            for a, b in zip(c.vrhovi, c.vrhovi[1:] + c.vrhovi[:1]):
                if (a, b) not in vidjeno and (b, a) not in vidjeno:
                    vidjeno.append((a, b))
        return tuple(vidjeno)


# --- vektori u ravnini (E, N) ------------------------------------------------------------


def _plus(a: Tocka, b: Tocka, k: float = 1.0) -> Tocka:
    return (a[0] + k * b[0], a[1] + k * b[1])


def _jedinicni(smjer: float) -> Tocka:
    """Jedinični vektor smjernog kuta (°): E = sin ν, N = cos ν."""
    r = math.radians(smjer)
    return (math.sin(r), math.cos(r))


def _zaokruzi(t: Tocka) -> Tocka:
    return (round(t[0], 2), round(t[1], 2))


def _sjeciste(p: Tocka, u: Tocka, q: Tocka, w: Tocka) -> Tocka:
    """Sjecište pravaca p + a·u i q + b·w."""
    det = u[0] * (-w[1]) - u[1] * (-w[0])
    dx, dy = q[0] - p[0], q[1] - p[1]
    a = (dx * (-w[1]) - dy * (-w[0])) / det
    return _plus(p, u, a)


def udaljenost_od_duzine(t: Tocka, a: Tocka, b: Tocka) -> float:
    ax, ay = b[0] - a[0], b[1] - a[1]
    duljina2 = ax * ax + ay * ay
    k = 0.0 if duljina2 == 0 else max(0.0, min(1.0, ((t[0] - a[0]) * ax + (t[1] - a[1]) * ay) / duljina2))
    return math.dist(t, (a[0] + k * ax, a[1] + k * ay))


def unutar(t: Tocka, poligon: tuple[Tocka, ...]) -> bool:
    """Točka unutar poligona (zrakom), rub se ne računa pouzdano."""
    unutra = False
    for (x1, y1), (x2, y2) in zip(poligon, poligon[1:] + poligon[:1]):
        if (y1 > t[1]) != (y2 > t[1]):
            x = x1 + (t[1] - y1) * (x2 - x1) / (y2 - y1)
            if t[0] < x:
                unutra = not unutra
    return unutra


def povrsina(poligon: tuple[Tocka, ...]) -> float:
    return abs(sum(x1 * y2 - x2 * y1 for (x1, y1), (x2, y2) in zip(poligon, poligon[1:] + poligon[:1]))) / 2


def _odmak(t: Tocka, poligon: tuple[Tocka, ...]) -> float:
    """Najmanja udaljenost točke od ruba poligona."""
    return min(udaljenost_od_duzine(t, a, b) for a, b in zip(poligon, poligon[1:] + poligon[:1]))


def _sigurno_unutar(vrhovi, poligon, odmak: float) -> bool:
    return all(unutar(v, poligon) and _odmak(v, poligon) >= odmak for v in vrhovi)


# --- izrada podataka ----------------------------------------------------------------------


def _stepen(rng: random.Random, od: float, do: float, korak: float) -> float:
    return round(rng.randrange(round(od / korak), round(do / korak) + 1) * korak, 2)


def izradi(rbr: int, podaci: Podaci) -> OsobniPodaci:
    if not 1 <= rbr <= podaci.najvise_rbr:
        raise ValueError(f"Rbr. mora biti od 1 do {podaci.najvise_rbr}")
    rng = random.Random(f"{podaci.sjeme}:{rbr}")
    ishodiste = (_E0 + (rbr - 1) % _STUPACA * _KORAK + rng.randint(40, 80) + rng.randint(0, 99) / 100,
                 _N0 + (rbr - 1) // _STUPACA * _KORAK + rng.randint(60, 100) + rng.randint(0, 99) / 100)
    smjer = rng.uniform(58, 122)
    u = _jedinicni(smjer)
    v = _jedinicni(smjer - 90)  # okomito prema česticama (lijevo od smjera T1→T3)

    def lokalno(s: float, t: float) -> Tocka:
        return _zaokruzi(_plus(_plus(ishodiste, u, s), v, t))

    a, b = rng.randint(1900, 2600) / 100, rng.randint(1900, 2600) / 100
    t_tocke = {
        "1": lokalno(0, 0),
        "2": lokalno(a, 0),
        "3": lokalno(a + b, 0),
        "4": lokalno(a + b + rng.uniform(-2.5, 2.5), rng.uniform(30, 38)),
        "5": lokalno(a + rng.uniform(-2, 2), rng.uniform(30, 38)),
        "6": lokalno(rng.uniform(-2.5, 2.5), rng.uniform(30, 38)),
    }
    tocke = tuple(Detaljna(k, *t) for k, t in t_tocke.items())
    pa = tuple(t_tocke[k] for k in ("1", "2", "5", "6"))
    pb = tuple(t_tocke[k] for k in ("2", "3", "4", "5"))

    # Regulacijska linija iz zaokruženih T1 i T3 (ono što student stvarno ima u crtežu).
    t1, t3 = t_tocke["1"], t_tocke["3"]
    smjer_reg = geodezija.smjerni_kut(t1[0], t1[1], t3[0], t3[1])
    ur, vr = _jedinicni(smjer_reg), _jedinicni(smjer_reg - 90)

    # Zgrada 1: konstrukcija (paralele s regulacijom i međom T1–T6, sjecište).
    t6 = t_tocke["6"]
    w = (t6[0] - t1[0], t6[1] - t1[1])
    dw = math.hypot(*w)
    w = (w[0] / dw, w[1] / dw)
    n = (w[1], -w[0])
    if n[0] * (t_tocke["2"][0] - t1[0]) + n[1] * (t_tocke["2"][1] - t1[1]) < 0:
        n = (-n[0], -n[1])
    for _ in range(500):
        od_reg = _stepen(rng, 3, 6, 0.5)
        od_medje = _stepen(rng, 2.5, 4, 0.5)
        d1, s1 = rng.randint(900, 1300) / 100, rng.randint(800, 1100) / 100
        z1 = _sjeciste(_plus(t1, vr, od_reg), ur, _plus(t1, n, od_medje), w)
        vrhovi1 = (z1, _plus(z1, ur, d1), _plus(_plus(z1, ur, d1), vr, s1), _plus(z1, vr, s1))
        if _sigurno_unutar(vrhovi1, pa, 1.5):
            break
    else:  # pragma: no cover - parametri su odabrani tako da se ovo ne događa
        raise RuntimeError("zgrada 1 ne stane u česticu")

    # Zgrada 2: prvi vrh koordinatama, smjerni kut prve stranice i dimenzije (polarno).
    for _ in range(2000):
        z5 = lokalno(a + rng.uniform(2.5, b - 8), rng.uniform(7, 22))
        kut = geodezija.iz_dms(*geodezija.u_dms(smjer_reg + rng.uniform(-30, 30)))
        kut = round(kut * 360) / 360  # na 10″
        d2, s2 = rng.randint(500, 800) / 100, rng.randint(400, 600) / 100
        uk, vk = _jedinicni(kut), _jedinicni(kut + 90)  # zgrada se razvija udesno od prve stranice
        vrhovi2 = (z5, _plus(z5, uk, d2), _plus(_plus(z5, uk, d2), vk, s2), _plus(z5, vk, s2))
        if _sigurno_unutar(vrhovi2, pb, 1.5):
            break
    else:  # pragma: no cover
        raise RuntimeError("zgrada 2 ne stane u česticu")

    stambena = rng.choice(sorted(STAMBENE))
    pomocna = rng.choice(sorted(POMOCNE))
    zgrade = (
        Zgrada("Zgrada 1", stambena, STAMBENE[stambena], "plot_kkp_hatch_150", vrhovi1, d1, s1),
        Zgrada("Zgrada 2", pomocna, POMOCNE[pomocna], "plot_kkp_hatch_215", vrhovi2, d2, s2),
    )

    plocnik = _stepen(rng, 1.5, 2.5, 0.5)
    kolnik = _stepen(rng, 5.5, 7.0, 0.5)
    produljenje = 5.0

    def strukturna(sloj: str, opis: str, udaljenost: float, prod: float) -> Strukturna:
        pocetak = _plus(_plus(t1, vr, -udaljenost), ur, -prod)
        kraj = _plus(_plus(t3, vr, -udaljenost), ur, prod)
        return Strukturna(sloj, opis, udaljenost, prod, pocetak, kraj)

    strukturne = (
        strukturna("4_sl_12", "granica pločnika", plocnik, 0.0),
        strukturna("4_sl_11", "granica kolnika", plocnik + kolnik, produljenje),
    )
    dubina_ulice = plocnik + kolnik + 2.0
    osnova = (
        Detaljna("1001", *_zaokruzi(_plus(_plus(t1, vr, -dubina_ulice), ur, -rng.uniform(3, 6)))),
        Detaljna("1002", *_zaokruzi(_plus(_plus(t3, vr, -dubina_ulice), ur, rng.uniform(3, 6)))),
    )
    osnova_broj = rng.randint(120, 980)
    cestice = (
        Cestica(f"{osnova_broj}/1", ("1", "2", "5", "6")),
        Cestica(f"{osnova_broj}/2", ("2", "3", "4", "5")),
    )
    return OsobniPodaci(
        rbr=rbr,
        katastarska_opcina=podaci.katastarska_opcina,
        mbr=podaci.mbr,
        detaljni_list=str(rbr),
        mjerilo=podaci.mjerilo,
        izvorno_mjerilo=podaci.izvorno_mjerilo,
        tocke=tocke,
        osnova=osnova,
        cestice=cestice,
        zgrade=zgrade,
        strukturne=strukturne,
        smjer_regulacije=smjer_reg,
        z1_od_regulacije=od_reg,
        z1_od_medje=od_medje,
        z2_pocetak=_zaokruzi(z5),
        z2_smjer=kut,
    )


def cad_kut(smjerni: float) -> float:
    """Geodetski smjerni kut → kut u CAD-u (od osi X, suprotno kazaljci): 90° − ν (0–360°)."""
    return (90.0 - smjerni) % 360.0


def broj_hr(x: float, decimala: int = 2) -> str:
    return f"{x:.{decimala}f}".replace(".", ",")
