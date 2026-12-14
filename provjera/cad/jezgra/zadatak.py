"""Tekst osobnog zadatka Vježbe 5 (isti u studentskoj aplikaciji, primjeru zadaće i tablici za nastavnika)."""

from dataclasses import dataclass

from provjera.cad.jezgra.podaci import OsobniPodaci, broj_hr
from provjera.zajednicko import geodezija


@dataclass(frozen=True)
class Odjeljak:
    naslov: str
    tekst: tuple[str, ...] = ()
    tablica: tuple[tuple[str, ...], ...] = ()  # prvi redak je zaglavlje


def _koordinate(tocke) -> tuple[tuple[str, ...], ...]:
    return (("Točka", "E (Y) [m]", "N (X) [m]"),) + tuple(
        (t.broj, broj_hr(t.e), broj_hr(t.n)) for t in tocke)


def odjeljci(p: OsobniPodaci) -> tuple[Odjeljak, ...]:
    z1, z2 = p.zgrade
    plocnik, kolnik = p.strukturne
    return (
        Odjeljak("1. Zaglavlje kopije plana", tablica=(
            ("Podatak", "Vrijednost"),
            ("Katastarska općina", p.katastarska_opcina),
            ("MBR", p.mbr),
            ("Detaljni list", p.detaljni_list),
            ("Mjerilo / izvorno mjerilo", f"1:{p.mjerilo} / 1:{p.izvorno_mjerilo}"),
        )),
        Odjeljak("2. Detaljne točke (sloj 8_tocke, blok tocke, atribut TOCKA)", (
            "Koordinate su u HTRS96/TM. U AutoCAD-u je X = E (Y), a Y = N (X): upisuj „E,N”, "
            "npr. 486072.87,5128069.70 (decimalna točka).",
        ), _koordinate(p.tocke)),
        Odjeljak("3. Katastarske čestice (međe na 1_kc_medja, blok kc na 1_kc_broj)", (
            "Zajedničku među 2–5 nacrtaj samo jednom. Linija 1–2–3 je regulacijska linija (međa prema ulici).",
        ), (("Broj čestice", "Vrhovi (redom)"),) + tuple((c.broj, "–".join(c.vrhovi)) for c in p.cestice)),
        Odjeljak("4. Točke geodetske osnove (sloj 8_tocke_ogi, blok 10301-1)", tablica=_koordinate(p.osnova)),
        Odjeljak(f"5. {z1.oznaka} – {z1.opis_vrste} (način uporabe {z1.vrsta}; čestica {p.cestice[0].broj})", (
            f"Vrh Z1 je sjecište dviju paralela unutar čestice: s regulacijskom linijom 1–3 na udaljenosti "
            f"{broj_hr(p.z1_od_regulacije)} m i s međom 1–6 na udaljenosti {broj_hr(p.z1_od_medje)} m "
            "(OFFSET pa sjecište, npr. FILLET s radijusom 0 ili TRIM).",
            f"Pročelje ide od Z1 paralelno s regulacijskom linijom prema točki 2, duljine {broj_hr(z1.duljina)} m. "
            f"Zgrada je pravokutnik dubine {broj_hr(z1.sirina)} m (okomito na pročelje, prema unutrašnjosti čestice).",
            "Pomoćne linije konstrukcije obriši (ili ih crtaj na sloju 0 pa obriši) prije predaje.",
            "Šrafura: plot_kkp_hatch_150; blok zg (atribut VRSTA) unutar zgrade na 2_zg_broj.",
        )),
        Odjeljak(f"6. {z2.oznaka} – {z2.opis_vrste} (način uporabe {z2.vrsta}; čestica {p.cestice[1].broj})", (
            f"Prvi vrh Z5: E = {broj_hr(p.z2_pocetak[0])}, N = {broj_hr(p.z2_pocetak[1])}.",
            f"Prva stranica: smjerni kut ν = {geodezija.dms_tekst(p.z2_smjer)}, duljina {broj_hr(z2.duljina)} m.",
            f"Zgrada se od prve stranice nastavlja udesno (smjerni kut ν + 90°), dubine {broj_hr(z2.sirina)} m.",
            "Smjerni kut mjeri se od sjevera u smjeru kazaljke na satu; kut u AutoCAD-u mjeri se od osi X "
            "suprotno kazaljci, pa je kut u AutoCAD-u = 90° − ν (ako je negativan, dodaj 360°). "
            "Upis: @duljina<kut, npr. @6.25<21d18'30\".",
            "Šrafura: plot_kkp_hatch_215; blok zg (atribut VRSTA) unutar zgrade na 2_zg_broj.",
        )),
        Odjeljak("7. Strukturne linije (slojeve izradi sam: siva boja 8, Continuous)", tablica=(
            ("Sloj", "Opis", "Udaljenost od regulacijske linije 1–3 (strana ulice)", "Duljina"),
            (plocnik.sloj, plocnik.opis, f"{broj_hr(plocnik.udaljenost)} m", "od okomice kroz 1 do okomice kroz 3"),
            (kolnik.sloj, kolnik.opis, f"{broj_hr(kolnik.udaljenost)} m",
             f"produljena za {broj_hr(kolnik.produljenje)} m preko obje okomice"),
        )),
        Odjeljak("8. Područje mjerenih podataka (sloj plot_pmp – izradi sam)", (
            "Zatvorena polilinija po obodu obiju čestica (1–2–3–4–5–6). Sloj: boja 155, tip linije 10406-1 "
            "(učitaj iz 1000.lin), debljina 0,30 mm, ispis isključen (ne ispisuje se na kopiji plana).",
        )),
    )


def koordinate_csv(p: OsobniPodaci) -> str:
    """Popis koordinata za preuzimanje (broj;E;N), kako ga daje geodetski elaborat."""
    retci = ["tocka;E;N"] + [f"{t.broj};{t.e:.2f};{t.n:.2f}" for t in p.tocke + p.osnova]
    return "\n".join(retci) + "\n"
