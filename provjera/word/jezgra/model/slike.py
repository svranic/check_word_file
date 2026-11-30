"""Umetnute slike i tablice tijela dokumenta (Vježba 4: tehničko izvješće).

Slika je DrawingML slika (``pic:pic`` s ``a:blip``) u odlomku tijela, u retku s tekstom
(``wp:inline``) ili plutajuća (``wp:anchor``). Slike u tekstnim okvirima, izbrisanom
sadržaju i zamjenskoj grani ``mc:Fallback`` se ne broje. Tablica je ``w:tbl`` na razini
tijela (i u kontroli sadržaja); ugniježđene tablice pripadaju ćeliji vanjske.
"""

from collections.abc import Iterator
from dataclasses import dataclass

from docx.oxml.ns import qn

_WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_PIC = "{http://schemas.openxmlformats.org/drawingml/2006/picture}"
_MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
_R_EMBED = qn("r:embed")
# Sadržaj u kojem se slike ne broje: izbrisano, tekstni okviri, zamjenska grana.
_PRESKOCI = {qn("w:del"), qn("w:moveFrom"), qn("w:txbxContent"), f"{_MC}Fallback", qn("w:pPr")}


@dataclass(frozen=True)
class Slika:
    """Slika u odlomku ``odlomak`` (globalni 1-bazirani indeks odlomka tijela).

    ``sirina``/``visina`` su prikazana veličina u EMU (``wp:extent``), ``izrez`` je
    ``a:srcRect`` (lijevo, gore, desno, dolje) u tisućinkama postotka. ``podaci`` su
    bajtovi slike iz paketa (``None`` za povezanu sliku).
    """

    odlomak: int
    sekcija: int
    u_retku: bool
    u_tablici: bool
    sirina: int
    visina: int
    izrez: tuple[int, int, int, int]
    podaci: bytes | None
    zamjenski_tekst: str = ""


@dataclass(frozen=True)
class Tablica:
    """Tablica tijela: tekst ćelija po retcima i raspon indeksa njezinih odlomaka."""

    sekcija: int
    prvi_odlomak: int | None
    zadnji_odlomak: int | None
    retci: tuple[tuple[str, ...], ...]
    # Poravnanje tablice na stranici (w:tblPr/w:jc tablice ili njezina stila): "center", "left" …
    poravnanje: str = "left"
    # Tablica preko cijele širine teksta (w:tblW 100 %): položaj je tada svejedno.
    puna_sirina: bool = False


def _crteze(element) -> Iterator:
    """``wp:inline`` i ``wp:anchor`` u elementu, bez izbrisanog sadržaja i okvira."""
    for dijete in element.iterchildren():
        oznaka = dijete.tag
        if not isinstance(oznaka, str) or oznaka in _PRESKOCI:
            continue
        if oznaka in (f"{_WP}inline", f"{_WP}anchor"):
            yield dijete
        else:
            yield from _crteze(dijete)


def _cijeli(vrijednost: str | None) -> int:
    try:
        return int(vrijednost or 0)
    except ValueError:
        return 0


def slike_odlomka(p, odlomak: int, sekcija: int, u_tablici: bool, dio) -> list[Slika]:
    """Slike u odlomku ``p``; ``dio`` je dio paketa (za bajtove slike po ``r:embed``)."""
    if next(p.iter(f"{_A}blip"), None) is None:
        return []
    slike = []
    for crtez in _crteze(p):
        pic = next(crtez.iter(f"{_PIC}pic"), None)
        blip = next(pic.iter(f"{_A}blip"), None) if pic is not None else None
        if blip is None:
            continue  # oblik, tekstni okvir ili grafikon, ne slika
        opseg = crtez.find(f"{_WP}extent")
        izrez = next(pic.iter(f"{_A}srcRect"), None)
        podaci = None
        r_id = blip.get(_R_EMBED)
        if r_id:
            try:
                podaci = dio.related_parts[r_id].blob
            except (KeyError, AttributeError):
                podaci = None
        opis = crtez.find(f"{_WP}docPr")
        slike.append(Slika(
            odlomak=odlomak,
            sekcija=sekcija,
            u_retku=crtez.tag == f"{_WP}inline",
            u_tablici=u_tablici,
            sirina=_cijeli(opseg.get("cx")) if opseg is not None else 0,
            visina=_cijeli(opseg.get("cy")) if opseg is not None else 0,
            izrez=tuple(_cijeli(izrez.get(k)) if izrez is not None else 0 for k in "ltrb"),
            podaci=podaci,
            zamjenski_tekst=((opis.get("descr") or opis.get("title") or "") if opis is not None else ""),
        ))
    return slike


def _tablice_spremnika(spremnik) -> Iterator:
    for dijete in spremnik.iterchildren():
        if dijete.tag == qn("w:tbl"):
            yield dijete
        elif dijete.tag == qn("w:sdt"):
            sadrzaj = dijete.find(qn("w:sdtContent"))
            if sadrzaj is not None:
                yield from _tablice_spremnika(sadrzaj)


def _celije(redak) -> Iterator:
    for dijete in redak.iterchildren():
        if dijete.tag == qn("w:tc"):
            yield dijete
        elif dijete.tag in (qn("w:sdt"), qn("w:customXml")):
            sadrzaj = dijete.find(qn("w:sdtContent")) if dijete.tag == qn("w:sdt") else dijete
            if sadrzaj is not None:
                yield from _celije(sadrzaj)


def _svojstvo_tablice(tbl, stilovi, oznaka: str):
    """Element iz w:tblPr tablice ili, ako ga nema, iz lanca stilova tablice (basedOn)."""
    tblpr = tbl.find(qn("w:tblPr"))
    element = tblpr.find(qn(oznaka)) if tblpr is not None else None
    if element is not None or stilovi is None or tblpr is None:
        return element
    stil = tblpr.find(qn("w:tblStyle"))
    stil_id, vidjeni = (stil.get(qn("w:val")) if stil is not None else None), set()
    while stil_id and stil_id not in vidjeni:
        vidjeni.add(stil_id)
        definicija = next((s for s in stilovi.iterchildren(qn("w:style"))
                           if s.get(qn("w:styleId")) == stil_id), None)
        if definicija is None:
            return None
        element = definicija.find(f"{qn('w:tblPr')}/{qn(oznaka)}")
        if element is not None:
            return element
        osnova = definicija.find(qn("w:basedOn"))
        stil_id = osnova.get(qn("w:val")) if osnova is not None else None
    return None


def tablice(tijelo, odlomci: dict, sekcija_odlomka: dict[int, int], stilovi=None) -> tuple[Tablica, ...]:
    """Tablice tijela; ``odlomci`` preslikava ``w:p`` u (indeks, tekst) postojećeg odlomka."""
    rezultat = []
    for tbl in _tablice_spremnika(tijelo):
        jc = _svojstvo_tablice(tbl, stilovi, "w:jc")
        sirina = _svojstvo_tablice(tbl, stilovi, "w:tblW")
        indeksi = [odlomci[p][0] for p in tbl.iter(qn("w:p")) if p in odlomci]
        retci = []
        for tr in tbl.iterchildren(qn("w:tr")):
            retci.append(tuple(
                "\n".join(odlomci[p][1] for p in tc.iter(qn("w:p")) if p in odlomci)
                for tc in _celije(tr)
            ))
        prvi = min(indeksi) if indeksi else None
        rezultat.append(Tablica(
            sekcija=sekcija_odlomka.get(prvi, 1) if prvi else 1,
            prvi_odlomak=prvi,
            zadnji_odlomak=max(indeksi) if indeksi else None,
            retci=tuple(retci),
            poravnanje=(jc.get(qn("w:val")) if jc is not None else None) or "left",
            puna_sirina=sirina is not None and sirina.get(qn("w:type")) == "pct"
            and sirina.get(qn("w:w"), "") in ("5000", "100%"),
        ))
    return tuple(rezultat)
