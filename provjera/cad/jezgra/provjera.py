"""Provjera predane DXF datoteke Vježbe 5 (kopija katastarskog plana) prema osobnim podacima.

Svaka stavka je **obavezna** (odlučuje je li rad spreman za predaju) ili **upozorenje**
(preporuka). Koordinate se uspoređuju s tolerancijom iz profila (1 cm). Poruke ne otkrivaju
točne vrijednosti (koordinate, udaljenosti): student ih ima u svojim podacima.
"""

import io
import math
import re
from collections import Counter
from dataclasses import dataclass

import ezdxf
from ezdxf import recover
from ezdxf.document import Drawing

from provjera.cad.jezgra import slojevi
from provjera.cad.jezgra.podaci import OsobniPodaci, Tocka, povrsina, unutar
from provjera.cad.jezgra.profil import ProfilCad
from provjera.zajednicko import naziv
from provjera.zajednicko.status import Status
from provjera.zajednicko.ulaz import RazlogOdbijanja

_UNICODE = re.compile(r"\\U\+([0-9A-Fa-f]{4})")
BYLAYER = 256
OZNAKE_ZAGLAVLJA = ("[k.o.]", "[MBR]", "[broj]", "[Ime i prezime]", "[JMBAG]", "[mjesec i godina]")
_ZAKLJUCAN = 16384
# Slojevi DKP koje student koristi u crtežu (provjeravaju se boja i tip linije).
KORISTENI = ("1_kc_medja", "1_kc_broj", "2_zg", "2_zg_broj", "8_tocke", "8_tocke_ogi")


@dataclass(frozen=True)
class Stavka:
    kljuc: str
    opis: str
    status: Status
    obavezno: bool = True
    poruke: tuple[str, ...] = ()

    @property
    def upozorenje(self) -> bool:
        return not self.obavezno and self.status is not Status.PROSLO


@dataclass(frozen=True)
class IzvjestajCad:
    naziv_datoteke: str
    odbijeno: RazlogOdbijanja | None
    stavke: tuple[Stavka, ...] = ()
    rbr: int | None = None

    @property
    def obavezne(self) -> tuple[Stavka, ...]:
        return tuple(s for s in self.stavke if s.obavezno)

    @property
    def upozorenja(self) -> tuple[Stavka, ...]:
        return tuple(s for s in self.stavke if s.upozorenje)

    @property
    def status(self) -> Status:
        if self.odbijeno is not None:
            return Status.NE_PROLAZI
        statusi = {s.status for s in self.obavezne}
        if Status.NE_PROLAZI in statusi:
            return Status.NE_PROLAZI
        if Status.NEPROVJERLJIVO in statusi:
            return Status.NEPROVJERLJIVO
        return Status.PROSLO

    def broj(self, status: Status) -> int:
        return sum(1 for s in self.obavezne if s.status is status)


def _stavka(kljuc: str, opis: str, greske: list[str], uputa: str = "", *, obavezno: bool = True) -> Stavka:
    if not greske:
        return Stavka(kljuc, opis, Status.PROSLO, obavezno)
    return Stavka(kljuc, opis, Status.NE_PROLAZI, obavezno, tuple(greske) + ((uputa,) if uputa else ()))


def tekst(vrijednost: str) -> str:
    """Tekst iz DXF-a: \\U+XXXX → znak, bez razmaka na rubovima."""
    return _UNICODE.sub(lambda m: chr(int(m.group(1), 16)), vrijednost or "").strip()


# --- čitanje ---------------------------------------------------------------------------


def _ucitaj(sadrzaj: bytes) -> Drawing | None:
    try:
        doc, _ = recover.read(io.BytesIO(sadrzaj))
    except (ezdxf.DXFError, ValueError, UnicodeDecodeError, IndexError, KeyError, TypeError, EOFError):
        return None
    return doc


def _razlog(naziv_datoteke: str, sadrzaj: bytes, najveca_mb: int) -> RazlogOdbijanja | None:
    if not sadrzaj:
        return RazlogOdbijanja.PRAZNA
    if len(sadrzaj) > najveca_mb * 1024 * 1024:
        return RazlogOdbijanja.PREVELIKA
    if not naziv_datoteke.lower().endswith(".dxf") or sadrzaj[:4] == b"AC10" or sadrzaj[:2] == b"PK":
        return RazlogOdbijanja.NEISPRAVAN_FORMAT
    return None


# --- geometrija ------------------------------------------------------------------------

Segment = tuple[Tocka, Tocka]


def _xy(t) -> Tocka:
    return (float(t[0]), float(t[1]))


def _vrhovi_polilinije(e) -> tuple[list[Tocka], bool]:
    if e.dxftype() == "LWPOLYLINE":
        return [(float(p[0]), float(p[1])) for p in e.get_points("xy")], bool(e.closed)
    vrhovi = [_xy(v.dxf.location) for v in e.vertices]
    return vrhovi, bool(e.is_closed)


def _zatvoreni(vrhovi: list[Tocka], zatvoren: bool, tol: float) -> list[Tocka] | None:
    """Vrhovi zatvorene polilinije bez ponovljenog zadnjeg vrha; None ako nije zatvorena."""
    if len(vrhovi) > 2 and math.dist(vrhovi[0], vrhovi[-1]) <= tol:
        return vrhovi[:-1]
    return vrhovi if zatvoren else None


def segmenti(doc: Drawing, sloj: str) -> list[Segment]:
    msp = doc.modelspace()
    izlaz: list[Segment] = []
    for e in msp:
        if e.dxf.layer.lower() != sloj.lower():
            continue
        if e.dxftype() == "LINE":
            izlaz.append((_xy(e.dxf.start), _xy(e.dxf.end)))
        elif e.dxftype() in ("LWPOLYLINE", "POLYLINE") and (e.dxftype() == "LWPOLYLINE" or e.is_2d_polyline):
            vrhovi, zatvoren = _vrhovi_polilinije(e)
            parovi = list(zip(vrhovi, vrhovi[1:]))
            if zatvoren and len(vrhovi) > 2:
                parovi.append((vrhovi[-1], vrhovi[0]))
            izlaz += parovi
    return izlaz


def _intervali(a: Tocka, b: Tocka, segs: list[Segment], tol: float) -> list[tuple[float, float]]:
    """Dijelovi pravca a→b (parametar u metrima od a) koje pokrivaju kolinearni segmenti."""
    duljina = math.dist(a, b)
    if duljina == 0:
        return []
    ux, uy = (b[0] - a[0]) / duljina, (b[1] - a[1]) / duljina
    intervali = []
    for p, q in segs:
        if all(abs((t[0] - a[0]) * uy - (t[1] - a[1]) * ux) <= tol for t in (p, q)):
            sp = (p[0] - a[0]) * ux + (p[1] - a[1]) * uy
            sq = (q[0] - a[0]) * ux + (q[1] - a[1]) * uy
            if math.dist(p, q) > tol:
                intervali.append((min(sp, sq), max(sp, sq)))
    intervali.sort()
    spojeni: list[list[float]] = []
    for od, do in intervali:
        if spojeni and od <= spojeni[-1][1] + tol:
            spojeni[-1][1] = max(spojeni[-1][1], do)
        else:
            spojeni.append([od, do])
    return [(od, do) for od, do in spojeni]


def pokriveno(a: Tocka, b: Tocka, segs: list[Segment], tol: float) -> bool:
    duljina = math.dist(a, b)
    return any(od <= tol and do >= duljina - tol for od, do in _intervali(a, b, segs, tol))


def tocno_pokriveno(a: Tocka, b: Tocka, segs: list[Segment], tol: float) -> bool:
    """Pravac je nacrtan točno od a do b (ni kraći ni dulji)."""
    duljina = math.dist(a, b)
    intervali = _intervali(a, b, segs, tol)
    return len(intervali) == 1 and abs(intervali[0][0]) <= 2 * tol and abs(intervali[0][1] - duljina) <= 2 * tol


@dataclass(frozen=True)
class Umetak:
    blok: str
    sloj: str
    tocka: Tocka
    mjerilo: float
    atributi: dict


def umetci(doc: Drawing) -> list[Umetak]:
    izlaz = []
    for e in doc.modelspace().query("INSERT"):
        atributi = {a.dxf.tag.upper(): tekst(a.dxf.text) for a in e.attribs}
        izlaz.append(Umetak(e.dxf.name, e.dxf.layer, _xy(e.dxf.insert), float(e.dxf.xscale), atributi))
    return izlaz


def _isti(a: str, b: str) -> bool:
    return a.lower() == b.lower()


# --- pojedine provjere -------------------------------------------------------------------


def _naziv(naziv_datoteke: str, profil: ProfilCad) -> Stavka:
    greske = [] if naziv.odgovara_obrascu(naziv_datoteke, profil) else [
        f"Naziv „{naziv_datoteke}” ne odgovara obrascu {profil.naziv_datoteke.obrazac}."]
    return _stavka("naziv", "Naziv datoteke", greske, "Spremi kao Ime_Prezime_GiG_OG_Vjezba_5.dxf (bez razmaka).")


def _verzija(doc: Drawing, profil: ProfilCad) -> Stavka:
    trazena = profil.pravila.dxf_verzija
    greske = [] if not trazena or doc.dxfversion == trazena else [
        f"Datoteka je spremljena kao {ezdxf.const.acad_release.get(doc.dxfversion, doc.dxfversion)} DXF."]
    return _stavka("verzija", "DXF format AutoCAD 2000 (TS za DKP i DGE)", greske,
                   "Spremi kao (Save As) → vrsta datoteke „AutoCAD 2000/LT2000 DXF (*.dxf)”.")


def _sloj_greske(doc: Drawing, s: slojevi.Sloj) -> list[str]:
    if not doc.layers.has_entry(s.ime):
        return [f"Sloj {s.ime} ne postoji."]
    sloj = doc.layers.get(s.ime)
    greske = []
    boja = abs(sloj.dxf.color)
    if s.rgb:
        rgb = sloj.rgb
        if not (rgb == s.rgb or (rgb is None and boja in s.zamjenski_aci)):
            greske.append(f"Sloj {s.ime}: boja nije {s.knjiga_boja.split('$')[1]} iz palete boja 1000 "
                          f"(RGB {','.join(map(str, s.rgb))}).")
    elif boja != s.boja:
        greske.append(f"Sloj {s.ime}: boja treba biti {slojevi.opis_boje(s.boja)} (ACI {s.boja}).")
    if not _isti(sloj.dxf.linetype, s.tip_linije):
        greske.append(f"Sloj {s.ime}: tip linije treba biti {s.tip_linije}.")
    if s.debljina is not None and sloj.dxf.lineweight != s.debljina:
        greske.append(f"Sloj {s.ime}: debljina linije (Lineweight) treba biti {s.debljina / 100:.2f} mm.")
    if not s.ispis and sloj.dxf.plot:
        greske.append(f"Sloj {s.ime} se ne smije ispisivati (isključi Plot u Layer Properties).")
    return greske


def _slojevi_predloska(doc: Drawing) -> Stavka:
    greske = [g for ime in KORISTENI for g in _sloj_greske(doc, slojevi.SVI[ime])]
    return _stavka("slojevi_predloska", "Slojevi DKP iz predloška (boja i tip linije)", greske,
                   "Ne mijenjaj svojstva slojeva iz predloška: boje i tipovi linija propisani su TS za DKP.")


def _slojevi_studenta(doc: Drawing) -> Stavka:
    greske = [g for s in slojevi.STUDENT for g in _sloj_greske(doc, s)]
    return _stavka("slojevi_studenta", "Novi slojevi (4_sl_11, 4_sl_12, plot_pmp, plot_kkp_hatch_150/215)",
                   greske, "Slojeve izradi u Layer Properties Manageru prema tablici iz zadatka.")


def _bylayer(doc: Drawing) -> Stavka:
    brojac: Counter[str] = Counter()
    for e in doc.modelspace():
        if e.dxftype() in ("VIEWPORT",):
            continue
        boja = e.dxf.get("color", BYLAYER)
        tip = e.dxf.get("linetype", "BYLAYER")
        debljina = e.dxf.get("lineweight", -1)
        if boja != BYLAYER or tip.upper() != "BYLAYER" or debljina != -1:
            brojac[f"{e.dxftype()} na sloju {e.dxf.layer}"] += 1
    greske = [f"{opis}: boja, tip ili debljina linije nisu ByLayer ({n}×)." for opis, n in sorted(brojac.items())]
    return _stavka("bylayer", "Svojstva objekata ByLayer", greske,
                   "Odaberi objekte i u Properties postavi Color, Linetype i Lineweight na ByLayer.")


def _nepoznati_slojevi(doc: Drawing) -> Stavka:
    brojac: Counter[str] = Counter()
    for e in doc.modelspace():
        if e.dxf.layer not in slojevi.SVI or e.dxf.layer == "0":
            brojac[e.dxf.layer] += 1
    greske = [f"Na sloju {sloj} je {n} objekata – taj sloj nije sloj DKP-a." if sloj != "0" else
              f"Na sloju 0 je {n} objekata – sloj 0 mora ostati prazan." for sloj, n in sorted(brojac.items())]
    return _stavka("nepoznati_slojevi", "Svi objekti na slojevima DKP-a", greske,
                   "Premjesti objekte na propisani sloj (Properties → Layer) ili ih obriši.")


def _medje(doc: Drawing, p: OsobniPodaci, tol: float) -> Stavka:
    segs = segmenti(doc, "1_kc_medja")
    greske = []
    for a, b in p.medje:
        if not pokriveno(p.tocka(a), p.tocka(b), segs, tol):
            greske.append(f"Međa {a}–{b} nije nacrtana na sloju 1_kc_medja (ili nije na zadanim koordinatama).")
    return _stavka("medje", "Međe katastarskih čestica (1_kc_medja)", greske,
                   "Crtaj LINE ili PLINE upisom koordinata: X = E (Y), Y = N (X), npr. 486072.87,5128069.70.")


def _dvostruke_medje(doc: Drawing, p: OsobniPodaci, tol: float) -> Stavka:
    segs = segmenti(doc, "1_kc_medja")
    ukupno = sum(math.dist(a, b) for a, b in segs)
    potrebno = sum(math.dist(p.tocka(a), p.tocka(b)) for a, b in p.medje)
    greske = [] if ukupno <= potrebno + 0.05 else [
        "Na sloju 1_kc_medja ima više linija nego što je međa (dvostruke linije ili višak)."]
    return _stavka("dvostruke_medje", "Bez dvostrukih linija međa", greske,
                   "Zajedničku među crtaj samo jednom; OVERKILL uklanja preklopljene linije.", obavezno=False)


def _tocke(umetnuti: list[Umetak], tocke, blok: str, sloj: str, atribut: str, tol: float, opis: str) -> list[str]:
    greske = []
    for t in tocke:
        blizu = [u for u in umetnuti if math.dist(u.tocka, t.tocka) <= tol]
        tocan = [u for u in blizu if _isti(u.blok, blok)]
        if not tocan:
            greske.append(f"{opis} {t.broj}: na zadanim koordinatama nema bloka {blok}.")
            continue
        u = tocan[0]
        if not _isti(u.sloj, sloj):
            greske.append(f"{opis} {t.broj}: blok {blok} je na sloju {u.sloj}, a treba biti na {sloj}.")
        if u.atributi.get(atribut, "") != t.broj:
            greske.append(f"{opis} {t.broj}: atribut {atribut} ne odgovara broju točke.")
    return greske


def _detaljne(umetnuti, p: OsobniPodaci, tol: float) -> Stavka:
    greske = _tocke(umetnuti, p.tocke, slojevi.BLOK_TOCKE, "8_tocke", slojevi.ATR_TOCKE, tol, "Točka")
    return _stavka("tocke", "Detaljne točke (blok tocke na 8_tocke)", greske,
                   "INSERT → blok tocke, točka umetanja upisom koordinata, mjerilo 0,5; upiši broj točke.")


def _osnova(umetnuti, p: OsobniPodaci, tol: float) -> Stavka:
    greske = _tocke(umetnuti, p.osnova, slojevi.BLOK_OSNOVE, "8_tocke_ogi", slojevi.ATR_OSNOVE, tol,
                    "Točka osnove")
    return _stavka("osnova", "Točke geodetske osnove (blok 10301-1 na 8_tocke_ogi)", greske,
                   "INSERT → blok 10301-1, točka umetanja upisom koordinata, mjerilo 0,5.")


def _polilinije(doc: Drawing, sloj: str, tol: float) -> list[list[Tocka]]:
    izlaz = []
    for e in doc.modelspace().query("LWPOLYLINE POLYLINE"):
        if e.dxf.layer.lower() == sloj.lower() and (e.dxftype() == "LWPOLYLINE" or e.is_2d_polyline):
            vrhovi = _zatvoreni(*_vrhovi_polilinije(e), tol)
            if vrhovi is not None:
                izlaz.append(vrhovi)
    return izlaz


def _odgovara(vrhovi: list[Tocka], ocekivani: tuple[Tocka, ...], tol: float) -> bool:
    return len(vrhovi) == len(ocekivani) and all(any(math.dist(v, o) <= tol for v in vrhovi) for o in ocekivani)


def _zgrade(doc: Drawing, p: OsobniPodaci, tol: float) -> Stavka:
    polilinije = _polilinije(doc, "2_zg", tol)
    segs = segmenti(doc, "2_zg")
    greske = []
    for z in p.zgrade:
        if any(_odgovara(v, z.vrhovi, tol) for v in polilinije):
            continue
        stranice = list(zip(z.vrhovi, z.vrhovi[1:] + z.vrhovi[:1]))
        if all(pokriveno(a, b, segs, tol) for a, b in stranice):
            greske.append(f"{z.oznaka} je nacrtana linijama: nacrtaj je kao zatvorenu poliliniju (PLINE … Close).")
        else:
            greske.append(f"{z.oznaka}: na sloju 2_zg nema zatvorene polilinije sa zadanim vrhovima "
                          "(provjeri konstrukciju, duljine i smjer).")
    return _stavka("zgrade", "Zgrade (zatvorene polilinije na 2_zg)", greske)


def _centroidi(umetnuti, p: OsobniPodaci) -> Stavka:
    greske = []
    for c in p.cestice:
        poligon = p.poligon(c)
        kandidati = [u for u in umetnuti if _isti(u.blok, slojevi.BLOK_CESTICE) and unutar(u.tocka, poligon)]
        if not kandidati:
            greske.append(f"Čestica {c.broj}: unutar čestice nema bloka kc.")
        elif not any(u.atributi.get(slojevi.ATR_CESTICE) == c.broj for u in kandidati):
            greske.append(f"Čestica {c.broj}: atribut KC_BROJ ne odgovara broju čestice.")
        elif not any(_isti(u.sloj, "1_kc_broj") for u in kandidati):
            greske.append(f"Čestica {c.broj}: blok kc treba biti na sloju 1_kc_broj.")
    for z in p.zgrade:
        kandidati = [u for u in umetnuti if _isti(u.blok, slojevi.BLOK_ZGRADE) and unutar(u.tocka, z.vrhovi)]
        if not kandidati:
            greske.append(f"{z.oznaka}: unutar zgrade nema bloka zg.")
        elif not any(u.atributi.get(slojevi.ATR_ZGRADE) == str(z.vrsta) for u in kandidati):
            greske.append(f"{z.oznaka}: atribut VRSTA ne odgovara načinu uporabe zgrade.")
        elif not any(_isti(u.sloj, "2_zg_broj") for u in kandidati):
            greske.append(f"{z.oznaka}: blok zg treba biti na sloju 2_zg_broj.")
    return _stavka("centroidi", "Brojevi čestica (kc) i načini uporabe zgrada (zg)", greske,
                   "Blok kc umetni unutar čestice na 1_kc_broj, blok zg unutar zgrade na 2_zg_broj.")


def _strukturne(doc: Drawing, p: OsobniPodaci, tol: float) -> Stavka:
    greske = []
    for s in p.strukturne:
        segs = segmenti(doc, s.sloj)
        if not segs:
            greske.append(f"Na sloju {s.sloj} nema linija ({s.opis}).")
        elif not tocno_pokriveno(s.pocetak, s.kraj, segs, tol):
            if pokriveno(s.pocetak, s.kraj, segs, tol):
                greske.append(f"{s.opis.capitalize()} ({s.sloj}) je predugačka.")
            elif _intervali(s.pocetak, s.kraj, segs, tol):
                greske.append(f"{s.opis.capitalize()} ({s.sloj}) je na dobroj udaljenosti, ali nije dovoljno "
                              "dugačka (provjeri produljenje).")
            else:
                greske.append(f"{s.opis.capitalize()} ({s.sloj}) nije na zadanoj udaljenosti od regulacijske "
                              "linije T1–T3.")
    return _stavka("strukturne", "Strukturne linije (4_sl_11, 4_sl_12)", greske,
                   "OFFSET međa T1–T2 i T2–T3 za zadanu udaljenost, zatim LENGTHEN (DElta) za produljenje.")


def _hatch_vrhovi(e) -> list[Tocka]:
    vrhovi: list[Tocka] = []
    for put in e.paths:
        if hasattr(put, "vertices"):
            vrhovi += [(float(v[0]), float(v[1])) for v in put.vertices]
        else:
            for rub in put.edges:
                if rub.type.name == "LINE" or getattr(rub, "EDGE_TYPE", "") == "LineEdge":
                    vrhovi += [_xy(rub.start), _xy(rub.end)]
    return vrhovi


def _srafure(doc: Drawing, p: OsobniPodaci, tol: float) -> Stavka:
    srafure = list(doc.modelspace().query("HATCH"))
    greske = []
    for z in p.zgrade:
        tocne = [h for h in srafure if all(any(math.dist(v, o) <= max(tol, 0.02) for v in _hatch_vrhovi(h))
                                           for o in z.vrhovi)]
        if not tocne:
            greske.append(f"{z.oznaka}: zgrada nije šrafirana (HATCH, Pick points unutar zgrade).")
        elif not any(_isti(h.dxf.layer, z.sloj_srafure) for h in tocne):
            greske.append(f"{z.oznaka}: šrafura treba biti na sloju {z.sloj_srafure}.")
    return _stavka("srafure", "Šrafure zgrada (plot_kkp_hatch_150 i _215)", greske,
                   "Stambena zgrada: plot_kkp_hatch_150; pomoćna zgrada: plot_kkp_hatch_215.")


def _pmp(doc: Drawing, p: OsobniPodaci, tol: float) -> Stavka:
    ocekivana = povrsina(p.obod)
    kutovi = [p.tocka(b) for b in ("1", "3", "4", "6")]
    dobre = [v for v in _polilinije(doc, "plot_pmp", tol)
             if abs(povrsina(tuple(v)) - ocekivana) <= 0.05 and all(any(math.dist(x, k) <= tol for x in v)
                                                                   for k in kutovi)]
    greske = [] if dobre else ["Na sloju plot_pmp nema zatvorene polilinije po obodu obiju čestica."]
    return _stavka("pmp", "Područje mjerenih podataka (plot_pmp)", greske,
                   "PLINE kroz točke 1, 2, 3, 4, 5, 6 i Close (ili BOUNDARY oko obiju čestica).")


def _layout(doc: Drawing):
    for ime in doc.layouts.names_in_taborder():
        if ime.lower() == "model":
            continue
        layout = doc.layouts.get(ime)
        vps = [v for v in layout.query("VIEWPORT") if v.dxf.get("id", 0) != 1 and v.dxf.status != 1]
        if vps:
            return layout, vps
    return None, []


def sredina_pogleda(vp) -> Tocka:
    """Središte pogleda viewporta u WCS-u.

    ``view_center_point`` je u DCS-u, tj. relativno na ``view_target_point``: AutoCAD ga
    nakon PAN/ZOOM često zapisuje kao malen pomak od targeta, a ne kao apsolutnu koordinatu.
    """
    cx, cy = _xy(vp.dxf.view_center_point)
    tx, ty = _xy(vp.dxf.get("view_target_point", (0.0, 0.0)))
    return (cx + tx, cy + ty)


def _vidljivo(vp, tocke: list[Tocka]) -> bool:
    cx, cy = sredina_pogleda(vp)
    pola_h = vp.dxf.view_height / 2
    pola_w = pola_h * vp.dxf.width / vp.dxf.height
    return all(abs(t[0] - cx) <= pola_w and abs(t[1] - cy) <= pola_h for t in tocke)


def _mjerilo(vp) -> float:
    return vp.dxf.view_height * 1000 / vp.dxf.height if vp.dxf.height else 0.0


def _ispis(doc: Drawing, p: OsobniPodaci, profil: ProfilCad) -> list[Stavka]:
    layout, vps = _layout(doc)
    if layout is None:
        return [_stavka("layout", "Layout KKP s viewportom", ["U crtežu nema layouta s viewportom."],
                        "Koristi layout KKP iz predloška.")]
    tocke = [t.tocka for t in p.tocke + p.osnova]
    greske = []
    vp = next((v for v in vps if _vidljivo(v, tocke)), None)
    if vp is None:
        greske.append("Viewport ne prikazuje cijelo tvoje područje (sve čestice i točke).")
        vp = vps[0]
    if abs(_mjerilo(vp) - p.mjerilo) > p.mjerilo * 0.002:
        greske.append(f"Mjerilo viewporta nije 1:{p.mjerilo}.")
    stavke = [_stavka("viewport", f"Viewport u mjerilu 1:{p.mjerilo} prikazuje tvoje područje", greske,
                      f"Dvoklik u viewport, PAN na svoje područje, zatim Viewport Scale 1:{p.mjerilo} "
                      "(ili ZOOM 2xp).")]

    zakljucan = bool(vp.dxf.flags & _ZAKLJUCAN)
    stavke.append(_stavka("zakljucan", "Viewport je zaključan", [] if zakljucan else
                          ["Viewport nije zaključan (Display Locked: No)."],
                          "Odaberi okvir viewporta → Properties → Display locked: Yes.", obavezno=False))

    ctb = layout.dxf_layout.dxf.get("current_style_sheet", "") or ""
    stavke.append(_stavka("ctb", f"Page Setup: tablica stilova ispisa {profil.pravila.ctb}",
                          [] if ctb.lower().endswith(profil.pravila.ctb.lower()) else
                          [f"Odabrana tablica stilova ispisa je „{ctb or 'None'}”."],
                          f"PAGESETUP → Modify → Plot style table: {profil.pravila.ctb} (kopiraj je u mapu Plot Styles)."))

    sirina = layout.dxf_layout.dxf.get("paper_width", 0)
    visina = layout.dxf_layout.dxf.get("paper_height", 0)
    a4 = sorted((round(sirina), round(visina))) == [210, 297]
    stavke.append(_stavka("papir", "Format papira A4", [] if a4 else
                          ["Papir u Page Setupu nije A4."], "PAGESETUP → Paper size: ISO full bleed A4."))

    tekstovi = [tekst(t.dxf.text) for t in layout.query("TEXT")] + [tekst(m.plain_text()) for m in layout.query("MTEXT")]
    greske = [f"U zaglavlju je ostalo „{o}”." for o in OZNAKE_ZAGLAVLJA if any(o in t for t in tekstovi)]
    for vrijednost, opis in ((p.katastarska_opcina, "katastarska općina"), (p.mbr, "MBR"),
                             (p.detaljni_list, "detaljni list (tvoj Rbr.)")):
        if vrijednost not in tekstovi:
            greske.append(f"U zaglavlju nije upisan/a {opis}.")
    stavke.append(_stavka("zaglavlje", "Zaglavlje kopije plana ispunjeno", greske,
                          "Dvoklik na tekst u layoutu i upiši svoje podatke umjesto teksta u [zagradama]."))

    logo = any(True for _ in layout.query("IMAGE"))
    stavke.append(_stavka("logo", "Logo Sveučilišta Sjever u zaglavlju", [] if logo else
                          ["Logo je obrisan iz layouta."], "Vrati logo iz predloška (IMAGEATTACH).", obavezno=False))
    return stavke


def _mjerilo_blokova(umetnuti: list[Umetak]) -> Stavka:
    dkp = {slojevi.BLOK_CESTICE, slojevi.BLOK_ZGRADE, slojevi.BLOK_TOCKE, slojevi.BLOK_OSNOVE}
    krivi = sorted({u.blok for u in umetnuti if u.blok.lower() in dkp and abs(u.mjerilo - 0.5) > 1e-6})
    greske = [f"Blok {b} nije umetnut s mjerilom 0,5 (za 1:500)." for b in krivi]
    return _stavka("mjerilo_blokova", "Blokovi umetnuti u mjerilu 0,5 (1:500)", greske,
                   "Blokovi su definirani za 1:1000; za 1:500 u INSERT upiši Scale 0.5.", obavezno=False)


# --- ulazna točka --------------------------------------------------------------------------


def provjeri(naziv_datoteke: str, sadrzaj: bytes, profil: ProfilCad, podaci: OsobniPodaci) -> IzvjestajCad:
    razlog = _razlog(naziv_datoteke, sadrzaj, profil.pravila.najveca_mb)
    if razlog is not None:
        return IzvjestajCad(naziv_datoteke, razlog, rbr=podaci.rbr)
    doc = _ucitaj(sadrzaj)
    if doc is None:
        return IzvjestajCad(naziv_datoteke, RazlogOdbijanja.OSTECENA, rbr=podaci.rbr)
    tol = profil.pravila.tolerancija_m
    umetnuti = umetci(doc)
    stavke = [
        _naziv(naziv_datoteke, profil),
        _verzija(doc, profil),
        _slojevi_predloska(doc),
        _slojevi_studenta(doc),
        _nepoznati_slojevi(doc),
        _bylayer(doc),
        _medje(doc, podaci, tol),
        _detaljne(umetnuti, podaci, tol),
        _osnova(umetnuti, podaci, tol),
        _zgrade(doc, podaci, tol),
        _centroidi(umetnuti, podaci),
        _strukturne(doc, podaci, tol),
        _srafure(doc, podaci, tol),
        _pmp(doc, podaci, tol),
        *_ispis(doc, podaci, profil),
        _dvostruke_medje(doc, podaci, tol),
        _mjerilo_blokova(umetnuti),
    ]
    return IzvjestajCad(naziv_datoteke, None, tuple(stavke), podaci.rbr)
