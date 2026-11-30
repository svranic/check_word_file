"""Čitač .pptx paketa bez python-pptx (AD-1): slajdovi, rasporedi, tekst, slike, animacije.

Čita se samo ono što provjera treba. Veličina fonta računa se kao u PowerPointu: run →
popis stilova oblika → rezervirano mjesto rasporeda → rezervirano mjesto matrice → tekstni
stil matrice (naslov ili tijelo); tekstni okviri nasljeđuju zadani stil prezentacije.
Rezultat se množi smanjenjem teksta pri prelijevanju (``normAutofit fontScale``).
Ulaz mora prije proći ``provjera.zajednicko.ulaz.provjeri_ulaz(..., POWERPOINT)``.
"""

import hashlib
import io
import posixpath
import struct
import zipfile
from dataclasses import dataclass
from xml.etree import ElementTree as ET

_NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "dc": "http://purl.org/dc/elements/1.1/",
}
_A, _P, _R, _MC = (f"{{{_NS[k]}}}" for k in ("a", "p", "r", "mc"))
_SVG_BLIP = "{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip"
_NAJVECI_DIO = 60 * 1024 * 1024
_RASTERSKE = {".png", ".jpg", ".jpeg", ".jpe", ".gif", ".bmp", ".tif", ".tiff", ".webp"}
# Vrste animacija (presetClass) koje se broje: ulaz, naglasak, izlaz, putanja.
_VRSTE_ANIMACIJA = {"entr", "emph", "exit", "path"}
ZADANA_VELICINA_PT = 18.0
EMU_PO_PT = 12700


class GreskaPaketa(Exception):
    """Paket nije čitljiva PowerPoint prezentacija."""


@dataclass(frozen=True)
class Odlomak:
    tekst: str
    razina: int
    velicine: tuple[float, ...]  # efektivna veličina (pt) svakog runa s tekstom


@dataclass(frozen=True)
class Tekst:
    """Oblik s tekstom; ``ph_tip`` je ``None`` za tekstni okvir ili običan oblik."""

    ime: str
    ph_tip: str | None
    odlomci: tuple[Odlomak, ...]
    fontovi: frozenset[str]  # izravno postavljeni fontovi (ne fontovi teme)

    @property
    def tekst(self) -> str:
        return "\n".join(o.tekst for o in self.odlomci).strip()


@dataclass(frozen=True)
class Slika:
    ime: str
    opis: str  # zamjenski tekst
    sha256: str | None
    nastavak: str
    vektorska: bool  # SVG ikona (s PNG zamjenom), EMF, WMF
    px: tuple[int, int] | None  # širina i visina u pikselima
    exif_zakrenuta: bool  # JPEG s EXIF orijentacijom 5–8 (prikazuje se zakrenuto)
    obrez: tuple[float, float, float, float]  # lijevo, gore, desno, dolje (udio slike)
    okvir: tuple[int, int, int, int]  # x, y, širina, visina u EMU

    @property
    def izoblicenje(self) -> float | None:
        """Relativna razlika omjera okvira i (obrezane) slike; ``None`` ako se ne zna."""
        if self.px is None or self.okvir[2] <= 0 or self.okvir[3] <= 0:
            return None
        l, t, d, b = self.obrez
        omjer_okvira = self.okvir[2] / self.okvir[3]
        razlike = []
        for sirina, visina in {self.px, self.px[::-1]} if self.exif_zakrenuta else {self.px}:
            sw, sh = sirina * (1 - l - d), visina * (1 - t - b)
            if sw > 0 and sh > 0:
                razlike.append(abs(omjer_okvira / (sw / sh) - 1))
        return min(razlike) if razlike else None


@dataclass(frozen=True)
class Slajd:
    broj: int
    raspored: str
    tekstovi: tuple[Tekst, ...]
    slike: tuple[Slika, ...]
    animacije: int
    prijelaz: str  # oznaka efekta prijelaza; "" bez prijelaza
    vrijeme_ms: int | None  # uvježbano vrijeme slajda (advTm)
    biljeske: str
    skriven: bool

    def rezervirana(self, *tipovi: str) -> tuple[Tekst, ...]:
        return tuple(t for t in self.tekstovi if t.ph_tip in tipovi)

    @property
    def naslov(self) -> str:
        return " ".join(t.tekst for t in self.rezervirana("title", "ctrTitle")).strip()


@dataclass(frozen=True)
class Svojstva:
    autor: str = ""
    zadnji_izmijenio: str = ""


@dataclass(frozen=True)
class Prezentacija:
    sirina: int
    visina: int
    slajdovi: tuple[Slajd, ...]
    rasporedi: tuple[str, ...]  # imena svih rasporeda u matricama
    slike_matrice: frozenset[str]  # SHA-256 slika matrica i rasporeda (logotip predloška)
    tema: str
    svojstva: Svojstva


# --- paket -----------------------------------------------------------------


class _Paket:
    def __init__(self, arhiva: zipfile.ZipFile):
        self._arhiva = arhiva
        self._stavke = {i.filename.lower(): i for i in arhiva.infolist()}
        self._xml: dict[str, ET.Element | None] = {}

    def bajtovi(self, ime: str) -> bytes | None:
        stavka = self._stavke.get(ime.lower())
        if stavka is None:
            return None
        if stavka.file_size > _NAJVECI_DIO:
            raise GreskaPaketa(f"dio {ime} je prevelik")
        return self._arhiva.read(stavka)

    def xml(self, ime: str) -> ET.Element | None:
        if ime not in self._xml:
            sadrzaj = self.bajtovi(ime)
            try:
                self._xml[ime] = None if sadrzaj is None else ET.fromstring(sadrzaj)
            except ET.ParseError as e:
                raise GreskaPaketa(f"neispravan XML u {ime}") from e
        return self._xml[ime]

    def veze(self, ime: str) -> dict[str, tuple[str, str]]:
        """rId → (vrsta veze bez prefiksa, apsolutna putanja cilja); vanjske veze se preskaču."""
        mapa, datoteka = posixpath.split(ime)
        korijen = self.xml(posixpath.join(mapa, "_rels", datoteka + ".rels"))
        if korijen is None:
            return {}
        veze = {}
        for v in korijen.findall("rel:Relationship", _NS):
            if v.get("TargetMode") == "External":
                continue
            cilj = v.get("Target", "")
            putanja = cilj.lstrip("/") if cilj.startswith("/") else posixpath.normpath(
                posixpath.join(mapa, cilj))
            veze[v.get("Id", "")] = (v.get("Type", "").rsplit("/", 1)[-1], putanja)
        return veze

    def cilj(self, ime: str, vrsta: str) -> str | None:
        return next((c for v, c in self.veze(ime).values() if v == vrsta), None)


# --- slike -----------------------------------------------------------------


def _exif_orijentacija(tiff: bytes) -> int:
    try:
        red = "<" if tiff[:2] == b"II" else ">"
        pomak = struct.unpack(red + "I", tiff[4:8])[0]
        broj = struct.unpack(red + "H", tiff[pomak:pomak + 2])[0]
        for i in range(broj):
            unos = tiff[pomak + 2 + 12 * i: pomak + 14 + 12 * i]
            if struct.unpack(red + "H", unos[:2])[0] == 0x0112:
                return struct.unpack(red + "H", unos[8:10])[0]
    except struct.error:
        pass
    return 1


def _jpeg(b: bytes) -> tuple[tuple[int, int] | None, int]:
    i, orijentacija = 2, 1
    while i + 4 <= len(b):
        if b[i] != 0xFF:
            i += 1
            continue
        oznaka = b[i + 1]
        if oznaka == 0xFF:
            i += 1
            continue
        if oznaka in (0xD8, 0x01) or 0xD0 <= oznaka <= 0xD7:
            i += 2
            continue
        duljina = struct.unpack(">H", b[i + 2:i + 4])[0]
        if oznaka == 0xE1 and b[i + 4:i + 10] == b"Exif\x00\x00":
            orijentacija = _exif_orijentacija(b[i + 10:i + 2 + duljina])
        if 0xC0 <= oznaka <= 0xCF and oznaka not in (0xC4, 0xC8, 0xCC):
            visina, sirina = struct.unpack(">HH", b[i + 5:i + 9])
            return (sirina, visina), orijentacija
        if oznaka == 0xDA:
            break
        i += 2 + duljina
    return None, orijentacija


def dimenzije(b: bytes) -> tuple[tuple[int, int] | None, int]:
    """(širina, visina) u pikselima i EXIF orijentacija (1 ako je nema)."""
    try:
        if b[:8] == b"\x89PNG\r\n\x1a\n":
            return struct.unpack(">II", b[16:24]), 1
        if b[:6] in (b"GIF87a", b"GIF89a"):
            return struct.unpack("<HH", b[6:10]), 1
        if b[:2] == b"BM":
            sirina, visina = struct.unpack("<ii", b[18:26])
            return (abs(sirina), abs(visina)), 1
        if b[:2] == b"\xff\xd8":
            return _jpeg(b)
    except struct.error:
        pass
    return None, 1


# --- veličina fonta ----------------------------------------------------------


@dataclass(frozen=True)
class _Mjesto:
    """Rezervirano mjesto rasporeda ili matrice."""

    tip: str
    idx: int | None
    stil: ET.Element | None  # a:lstStyle


def _vrsta(tip: str) -> str:
    if tip in ("title", "ctrTitle"):
        return "title"
    if tip in ("dt", "ftr", "sldNum", "hdr"):
        return tip
    return "body"


def _ph(element: ET.Element) -> tuple[str, int | None] | None:
    """(tip, idx) rezerviranog mjesta oblika ili ``None``; tip bez atributa je ``obj``."""
    ph = element.find("./*/p:nvPr/p:ph", _NS)
    if ph is None:
        return None
    idx = ph.get("idx")
    return ph.get("type", "obj"), int(idx) if idx and idx.isdigit() else None


def _mjesta(korijen: ET.Element | None) -> list[_Mjesto]:
    if korijen is None:
        return []
    mjesta = []
    for sp in korijen.iter(f"{_P}sp"):
        ph = _ph(sp)
        if ph:
            mjesta.append(_Mjesto(ph[0], ph[1], sp.find("p:txBody/a:lstStyle", _NS)))
    return mjesta


def _nadi(mjesta: list[_Mjesto], tip: str, idx: int | None, po_idx: bool) -> _Mjesto | None:
    if po_idx and idx is not None:
        for m in mjesta:
            if m.idx == idx:
                return m
    return next((m for m in mjesta if _vrsta(m.tip) == _vrsta(tip)), None)


def _velicina_stila(stil: ET.Element | None, razina: int) -> float | None:
    if stil is None:
        return None
    rpr = stil.find(f"a:lvl{razina + 1}pPr/a:defRPr", _NS)
    sz = rpr.get("sz") if rpr is not None else None
    return int(sz) / 100 if sz and sz.isdigit() else None


@dataclass(frozen=True)
class _Stilovi:
    """Sve iz čega rezervirano mjesto slajda nasljeđuje veličinu fonta."""

    raspored: list[_Mjesto]
    matrica: list[_Mjesto]
    naslov: ET.Element | None
    tijelo: ET.Element | None
    ostalo: ET.Element | None
    zadani: ET.Element | None  # p:defaultTextStyle prezentacije

    def lanac(self, ph: tuple[str, int | None] | None) -> list[ET.Element | None]:
        if ph is None:
            return [self.zadani]
        tip, idx = ph
        u_rasporedu = _nadi(self.raspored, tip, idx, po_idx=True)
        u_matrici = _nadi(self.matrica, u_rasporedu.tip if u_rasporedu else tip, None, po_idx=False)
        vrsta = _vrsta(tip)
        glavni = self.naslov if vrsta == "title" else self.tijelo if vrsta == "body" else self.ostalo
        return [u_rasporedu.stil if u_rasporedu else None, u_matrici.stil if u_matrici else None,
                glavni, self.zadani]


# --- oblici slajda ---------------------------------------------------------------


def _tekst_oblika(sp: ET.Element, stilovi: _Stilovi) -> Tekst | None:
    tijelo = sp.find("p:txBody", _NS)
    ph = _ph(sp)
    if tijelo is None and ph is None:
        return None
    ime = (sp.find("./*/p:cNvPr", _NS).get("name", "") if sp.find("./*/p:cNvPr", _NS) is not None
           else "")
    if tijelo is None:
        return Tekst(ime, ph[0], (), frozenset())
    lanac = [tijelo.find("a:lstStyle", _NS)] + stilovi.lanac(ph)
    autofit = tijelo.find("a:bodyPr/a:normAutofit", _NS)
    skala = int(autofit.get("fontScale", "100000")) / 100000 if autofit is not None else 1.0
    odlomci, fontovi = [], set()
    for p in tijelo.findall("a:p", _NS):
        ppr = p.find("a:pPr", _NS)
        razina = int(ppr.get("lvl", "0")) if ppr is not None else 0
        dijelovi, velicine = [], []
        for run in p:
            if run.tag not in (f"{_A}r", f"{_A}fld"):
                continue
            t = run.findtext("a:t", "", _NS)
            dijelovi.append(t)
            rpr = run.find("a:rPr", _NS)
            if rpr is not None:
                latin = rpr.find("a:latin", _NS)
                if latin is not None and not latin.get("typeface", "+").startswith("+"):
                    fontovi.add(latin.get("typeface", ""))
            if not t.strip():
                continue
            sz = rpr.get("sz") if rpr is not None else None
            velicina = int(sz) / 100 if sz and sz.isdigit() else None
            for stil in lanac:
                if velicina is not None:
                    break
                velicina = _velicina_stila(stil, razina)
            velicine.append(round((velicina or ZADANA_VELICINA_PT) * skala, 2))
        odlomci.append(Odlomak("".join(dijelovi), razina, tuple(velicine)))
    return Tekst(ime, ph[0] if ph else None, tuple(odlomci), frozenset(fontovi))


def _okvir(element: ET.Element, mjerilo: tuple[float, float, float, float]) -> tuple[int, int, int, int]:
    """Položaj i veličina u EMU, preračunani kroz transformacije grupa (``mjerilo``)."""
    xfrm = element.find("p:spPr/a:xfrm", _NS)
    if xfrm is None:
        return 0, 0, 0, 0
    off, ext = xfrm.find("a:off", _NS), xfrm.find("a:ext", _NS)
    x, y = (int(off.get("x", 0)), int(off.get("y", 0))) if off is not None else (0, 0)
    w, h = (int(ext.get("cx", 0)), int(ext.get("cy", 0))) if ext is not None else (0, 0)
    sx, sy, dx, dy = mjerilo
    return round(x * sx + dx), round(y * sy + dy), round(w * sx), round(h * sy)


def _obrez(blip_fill: ET.Element) -> tuple[float, float, float, float]:
    rect = blip_fill.find("a:srcRect", _NS)
    if rect is None:
        return 0.0, 0.0, 0.0, 0.0
    return tuple(int(rect.get(k, "0")) / 100000 for k in ("l", "t", "r", "b"))  # type: ignore[return-value]


class _Slike:
    """Slike paketa, svaka pročitana jednom (sažetak i dimenzije)."""

    def __init__(self, paket: _Paket):
        self._paket = paket
        self._podaci: dict[str, tuple[str | None, tuple[int, int] | None, int]] = {}

    def podaci(self, putanja: str) -> tuple[str | None, tuple[int, int] | None, int]:
        if putanja not in self._podaci:
            b = self._paket.bajtovi(putanja)
            if b is None:
                self._podaci[putanja] = (None, None, 1)
            else:
                px, orijentacija = dimenzije(b)
                self._podaci[putanja] = (hashlib.sha256(b).hexdigest(), px, orijentacija)
        return self._podaci[putanja]


def _slika(element: ET.Element, blip_fill: ET.Element, veze: dict[str, tuple[str, str]],
           slike: _Slike, mjerilo) -> Slika | None:
    blip = blip_fill.find("a:blip", _NS)
    if blip is None or blip.get(f"{_R}embed") not in veze:
        return None
    _, putanja = veze[blip.get(f"{_R}embed")]
    nastavak = posixpath.splitext(putanja)[1].lower()
    sha, px, orijentacija = slike.podaci(putanja)
    cnvpr = element.find("./*/p:cNvPr", _NS)
    return Slika(
        ime=cnvpr.get("name", "") if cnvpr is not None else "",
        opis=(cnvpr.get("descr", "") if cnvpr is not None else "").strip(),
        sha256=sha,
        nastavak=nastavak,
        vektorska=nastavak not in _RASTERSKE or blip.find(f".//{_SVG_BLIP}") is not None,
        px=px,
        exif_zakrenuta=orijentacija >= 5,
        obrez=_obrez(blip_fill),
        okvir=_okvir(element, mjerilo),
    )


def _oblici(stablo: ET.Element, stilovi: _Stilovi, veze, slike: _Slike, tekstovi: list[Tekst],
            nadene: list[Slika], mjerilo=(1.0, 1.0, 0.0, 0.0)) -> None:
    for el in stablo:
        if el.tag == f"{_MC}AlternateContent":
            izbor = el.find("mc:Fallback", _NS)
            if izbor is None:
                izbor = el.find("mc:Choice", _NS)
            if izbor is not None:
                _oblici(izbor, stilovi, veze, slike, tekstovi, nadene, mjerilo)
        elif el.tag == f"{_P}sp":
            tekst = _tekst_oblika(el, stilovi)
            if tekst is not None:
                tekstovi.append(tekst)
            ispuna = el.find("p:spPr/a:blipFill", _NS)
            if ispuna is not None and (s := _slika(el, ispuna, veze, slike, mjerilo)):
                nadene.append(s)
        elif el.tag == f"{_P}pic":
            nvpr = el.find("p:nvPicPr/p:nvPr", _NS)
            if nvpr is not None and (nvpr.find("a:videoFile", _NS) is not None
                                     or nvpr.find("a:audioFile", _NS) is not None):
                continue
            ispuna = el.find("p:blipFill", _NS)
            if ispuna is not None and (s := _slika(el, ispuna, veze, slike, mjerilo)):
                nadene.append(s)
        elif el.tag == f"{_P}grpSp":
            xfrm = el.find("p:grpSpPr/a:xfrm", _NS)
            novo = mjerilo
            if xfrm is not None:
                vrijednosti = {}
                for oznaka in ("off", "ext", "chOff", "chExt"):
                    e = xfrm.find(f"a:{oznaka}", _NS)
                    vrijednosti[oznaka] = (
                        (int(e.get("x", e.get("cx", 0))), int(e.get("y", e.get("cy", 0))))
                        if e is not None else None)
                if all(vrijednosti.values()) and vrijednosti["chExt"][0] and vrijednosti["chExt"][1]:
                    gx = vrijednosti["ext"][0] / vrijednosti["chExt"][0]
                    gy = vrijednosti["ext"][1] / vrijednosti["chExt"][1]
                    ox = vrijednosti["off"][0] - vrijednosti["chOff"][0] * gx
                    oy = vrijednosti["off"][1] - vrijednosti["chOff"][1] * gy
                    sx, sy, dx, dy = mjerilo
                    novo = (sx * gx, sy * gy, dx + ox * sx, dy + oy * sy)
            _oblici(el, stilovi, veze, slike, tekstovi, nadene, novo)


def _prijelaz(slajd: ET.Element) -> tuple[str, int | None]:
    oznaka, vrijeme = None, None
    for prijelaz in slajd.iter(f"{_P}transition"):
        if oznaka is None:
            efekt = next(iter(prijelaz), None)
            oznaka = efekt.tag.rsplit("}", 1)[-1] if efekt is not None else ""
        adv = prijelaz.get("advTm")
        if adv and adv.isdigit():
            vrijeme = max(vrijeme or 0, int(adv))
    return oznaka or "", vrijeme


def _biljeske(paket: _Paket, putanja: str | None) -> str:
    korijen = paket.xml(putanja) if putanja else None
    if korijen is None:
        return ""
    dijelovi = []
    for sp in korijen.iter(f"{_P}sp"):
        ph = _ph(sp)
        if ph and ph[0] == "body":
            dijelovi += ["".join(t.text or "" for t in p.iter(f"{_A}t")) for p in sp.iter(f"{_A}p")]
    return "\n".join(dijelovi).strip()


def _ime_rasporeda(paket: _Paket, putanja: str | None) -> str:
    korijen = paket.xml(putanja) if putanja else None
    csld = korijen.find("p:cSld", _NS) if korijen is not None else None
    return csld.get("name", "") if csld is not None else ""


def ucitaj(sadrzaj: bytes) -> Prezentacija:
    try:
        with zipfile.ZipFile(io.BytesIO(sadrzaj)) as arhiva:
            return _ucitaj(_Paket(arhiva))
    except (zipfile.BadZipFile, KeyError, ValueError, TypeError) as e:
        raise GreskaPaketa(str(e)) from e


def _ucitaj(paket: _Paket) -> Prezentacija:
    glavni = "ppt/presentation.xml"
    prez = paket.xml(glavni)
    if prez is None:
        raise GreskaPaketa("nedostaje presentation.xml")
    veze = paket.veze(glavni)
    velicina = prez.find("p:sldSz", _NS)
    sirina = int(velicina.get("cx", 0)) if velicina is not None else 0
    visina = int(velicina.get("cy", 0)) if velicina is not None else 0
    zadani = prez.find("p:defaultTextStyle", _NS)
    slike = _Slike(paket)

    rasporedi, slike_matrice, tema = [], set(), ""
    for sid in prez.findall("p:sldMasterIdLst/p:sldMasterId", _NS):
        matrica = veze.get(sid.get(f"{_R}id", ""), ("", ""))[1]
        if not tema and (put_teme := paket.cilj(matrica, "theme")):
            korijen_teme = paket.xml(put_teme)
            tema = korijen_teme.get("name", "") if korijen_teme is not None else ""
        for dio in [matrica] + [c for v, c in paket.veze(matrica).values() if v == "slideLayout"]:
            for vrsta, cilj in paket.veze(dio).values():
                if vrsta == "image" and (sha := slike.podaci(cilj)[0]):
                    slike_matrice.add(sha)
            if dio != matrica:
                rasporedi.append(_ime_rasporeda(paket, dio))

    slajdovi = []
    for broj, sid in enumerate(prez.findall("p:sldIdLst/p:sldId", _NS), start=1):
        putanja = veze.get(sid.get(f"{_R}id", ""), ("", ""))[1]
        korijen = paket.xml(putanja)
        if korijen is None:
            raise GreskaPaketa(f"nedostaje slajd {putanja}")
        veze_slajda = paket.veze(putanja)
        raspored = paket.cilj(putanja, "slideLayout")
        matrica = paket.cilj(raspored, "slideMaster") if raspored else None
        korijen_matrice = paket.xml(matrica) if matrica else None
        tekstni = korijen_matrice.find("p:txStyles", _NS) if korijen_matrice is not None else None
        stilovi = _Stilovi(
            raspored=_mjesta(paket.xml(raspored) if raspored else None),
            matrica=_mjesta(korijen_matrice),
            naslov=tekstni.find("p:titleStyle", _NS) if tekstni is not None else None,
            tijelo=tekstni.find("p:bodyStyle", _NS) if tekstni is not None else None,
            ostalo=tekstni.find("p:otherStyle", _NS) if tekstni is not None else None,
            zadani=zadani,
        )
        tekstovi: list[Tekst] = []
        nadene: list[Slika] = []
        stablo = korijen.find("p:cSld/p:spTree", _NS)
        if stablo is not None:
            _oblici(stablo, stilovi, veze_slajda, slike, tekstovi, nadene)
        animacije = sum(1 for ctn in korijen.iter(f"{_P}cTn")
                        if ctn.get("presetClass") in _VRSTE_ANIMACIJA)
        prijelaz, vrijeme = _prijelaz(korijen)
        slajdovi.append(Slajd(
            broj=broj,
            raspored=_ime_rasporeda(paket, raspored),
            tekstovi=tuple(tekstovi),
            slike=tuple(nadene),
            animacije=animacije,
            prijelaz=prijelaz,
            vrijeme_ms=vrijeme,
            biljeske=_biljeske(paket, paket.cilj(putanja, "notesSlide")),
            skriven=korijen.get("show") == "0",
        ))
    if not slajdovi:
        raise GreskaPaketa("prezentacija nema slajdova")

    core = paket.xml("docProps/core.xml")
    svojstva = Svojstva(
        autor=(core.findtext("dc:creator", "", _NS) or "").strip() if core is not None else "",
        zadnji_izmijenio=(core.findtext("cp:lastModifiedBy", "", _NS) or "").strip()
        if core is not None else "",
    )
    return Prezentacija(sirina, visina, tuple(slajdovi), tuple(rasporedi), frozenset(slike_matrice),
                        tema, svojstva)
