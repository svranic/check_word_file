"""Nastavnički materijali Vježbe 4: osobne fotografije, tablica zadataka (Excel) i opis zadaće.

    uv run python -m provjera.word vjezba-4 izlaz/ --popis isvu.xlsx

U ``izlaz/`` nastaju: ``GiG_OG_Vjezba_4_predlozak.docx`` (predložak izvješća za studente),
``GiG_OG_Vjezba_4_Zadaca.docx`` (opis zadaće s tablicom zadataka), ``GiG_OG_Vjezba_4_primjer.docx``
(ispunjeni primjer), ``fotografije/`` (osobna fotografija za svaki Rbr.) i
``GiG_OG_Vjezba_4_tablica_zadataka.xlsx`` (popis zadataka i, po studentu, dodijeljena fotografija
s parametrima koje provjera očekuje – samo za nastavnika).
"""

import io
from collections.abc import Sequence
from dataclasses import dataclass
from pathlib import Path

import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt, RGBColor
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from provjera.word.adapteri import predlozak_izvjesca
from provjera.word.jezgra import fotografija
from provjera.word.jezgra.profil import Profil

# (br., zadatak, naredba u IrfanViewu, što zapisati, gdje u izvješću)
ZADACI: tuple[tuple[str, str, str, str, str], ...] = (
    ("1", "Preuzmi svoju fotografiju", "web provjera → Vježba 4 → upiši Rbr. → Preuzmi fotografiju",
     "naziv datoteke i Rbr.", "naslovnica, pogl. 2, Slika 1"),
    ("2", "Parametri izvorne fotografije", "Image → Information (tipka I)",
     "DPI, širina i visina (px), veličina ispisa (cm), boje (BPP), veličina datoteke (MB)",
     "Tablica 1, Slika 2"),
    ("3", "Rezolucija 300 DPI", "Image → Resize/Resample → DPI: 300 (pikseli ostaju isti) → "
     "File → Save as (JPG) → zatvori i ponovno otvori", "isti parametri kao u zadatku 2",
     "Tablica 1, Slika 3"),
    ("4", "Rezolucija 600 DPI", "kao zadatak 3, DPI: 600 (iz izvorne fotografije)",
     "isti parametri; je li kvaliteta poboljšana?", "Tablica 1"),
    ("5", "Rezolucija 72 DPI", "kao zadatak 3, DPI: 72 (iz izvorne fotografije)",
     "isti parametri; je li kvaliteta narušena?", "Tablica 1"),
    ("6", "Siva slika", "izvorna → Image → Convert to Grayscale (Ctrl+G) → Save as JPG",
     "isti parametri", "Tablica 2, Slika 4"),
    ("7", "Crno-bijela slika", "izvorna → Image → Decrease Color Depth → 2 Colors (1 BPP) → Save as PNG",
     "isti parametri", "Tablica 2, Slika 5"),
    ("8", "Formati slika na mobitelu", "postavke kamere vlastitog mobitela",
     "model mobitela i podržani formati (JPEG, HEIF, RAW/DNG …)", "pogl. 4"),
    ("9", "Usporedba formata", "izvorna → File → Save as: JPG, JP2, PNG, GIF, RAW, TIF → "
     "ponovno otvori svaku datoteku", "širina, visina (px), boje (BPP), veličina (MB), kompresija",
     "Tablica 3"),
    ("10", "Zaključci", "–", "odgovori na pitanja i zaključci", "pogl. 2, 3, 5 i 6"),
)
ZAGLAVLJE_ZADATAKA = ("Br.", "Zadatak", "Naredba u IrfanViewu", "Što zapisati", "Gdje u izvješću")


@dataclass(frozen=True)
class Student:
    rbr: int
    ime: str = ""
    prezime: str = ""
    jmbag: str = ""


def _hr(broj: float, decimala: int = 2) -> float:
    return round(broj, decimala)


def tablica_zadataka(profil: Profil, studenti: Sequence[Student]) -> bytes:
    """Excel: list „Zadaci” (isti za sve) i list „Fotografije” (Rbr. → fotografija i parametri)."""
    knjiga = Workbook()
    zadaci = knjiga.active
    zadaci.title = "Zadaci"
    zadaci.append(ZAGLAVLJE_ZADATAKA)
    for redak in ZADACI:
        zadaci.append(redak)
    for i, sirina in enumerate((6, 28, 60, 48, 24), start=1):
        zadaci.column_dimensions[get_column_letter(i)].width = sirina

    foto = knjiga.create_sheet("Fotografije")
    zaglavlje = ("Rbr.", "Prezime", "Ime", "JMBAG", "Fotografija", "Osnovna fotografija",
                 "Širina (px)", "Visina (px)", "DPI", "Ispis širina (cm)", "Ispis visina (cm)",
                 "Boje (BPP)", "Veličina (MB)", "Veličina (bajtova)", "RAW (MB)",
                 "Ispis 300 DPI (cm)", "Ispis 600 DPI (cm)", "Ispis 72 DPI (cm)")
    foto.append(zaglavlje)
    for s in studenti:
        f = fotografija.izradi(s.rbr, profil.fotografija.sjeme)
        p = f.parametri
        sirina, visina = p.ispis_cm()
        ispisi = ["{:.1f} × {:.1f}".format(*p.ispis_cm(d)).replace(".", ",") for d in (300, 600, 72)]
        foto.append((s.rbr, s.prezime, s.ime, s.jmbag, p.naziv, p.osnova, p.sirina, p.visina, p.dpi,
                     _hr(sirina, 1), _hr(visina, 1), p.bpp, _hr(f.mb), f.bajtova,
                     _hr(p.sirina * p.visina * 3 / 1048576), *ispisi))
    for i, sirina in enumerate((6, 16, 14, 13, 38, 24) + (12,) * 12, start=1):
        foto.column_dimensions[get_column_letter(i)].width = sirina
    for list_ in (zadaci, foto):
        for celija in list_[1]:
            celija.font = Font(bold=True)
            celija.fill = PatternFill("solid", fgColor="D9E2F3")
        for red in list_.iter_rows(min_row=2):
            for celija in red:
                celija.alignment = Alignment(wrap_text=True, vertical="top")
        list_.freeze_panes = "A2"
    izlaz = io.BytesIO()
    knjiga.save(izlaz)
    return izlaz.getvalue()


def fotografije(profil: Profil, studenti: Sequence[Student], mapa: Path) -> list[Path]:
    mapa.mkdir(parents=True, exist_ok=True)
    putanje = []
    for s in studenti:
        f = fotografija.izradi(s.rbr, profil.fotografija.sjeme)
        putanja = mapa / f.parametri.naziv
        putanja.write_bytes(f.podaci)
        putanje.append(putanja)
    return putanje


def zadaca(profil: Profil) -> bytes:
    """Opis zadaće (kao dosadašnji GiG_OG_Vjezba_4_Zadaca.docx) s tablicom zadataka."""
    d = docx.Document()
    normal = d.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(11)
    for sekcija in d.sections:
        sekcija.left_margin = sekcija.right_margin = Cm(2.5)
        sekcija.top_margin = sekcija.bottom_margin = Cm(2)

    def odlomak(tekst: str = "", *, b: bool = False, sz: float | None = None, sredina: bool = False,
                stil: str | None = None):
        o = d.add_paragraph(style=stil)
        if sredina:
            o.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if tekst:
            r = o.add_run(tekst)
            r.bold = b
            if sz:
                r.font.size = Pt(sz)
        return o

    for tekst in ("Sveučilište Sjever", "Sveučilišni centar Varaždin",
                  "Sveučilišni prijediplomski studij Geodezija i geomatika"):
        odlomak(tekst, sredina=True)
    odlomak("Vježba br. 4", b=True, sz=16, sredina=True)
    odlomak("Osnove geoinformatike", b=True, sredina=True)
    odlomak("Varaždin", sredina=True)
    odlomak("Opis zadaće", b=True, sz=13)
    odlomak("Zadaća obuhvaća obradu fotografije u softveru IrfanView (https://www.irfanview.com/) i "
            "izradu tehničkog izvješća prema predlošku GiG_OG_Vjezba_4_predlozak.docx. Svaki student "
            "obrađuje svoju fotografiju: u web provjeri odaberi Vježbu 4, upiši svoj redni broj (Rbr.) "
            "s popisa studenata i preuzmi fotografiju. Rezultate zapiši u tablice predloška i dodaj "
            "snimke zaslona (Image information) te slike.")
    odlomak("Tablica zadataka", b=True, sz=13)
    t = d.add_table(rows=1 + len(ZADACI), cols=len(ZAGLAVLJE_ZADATAKA))
    t.style = d.styles["Table Grid"]
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, naziv in enumerate(ZAGLAVLJE_ZADATAKA):
        r = t.rows[0].cells[i].paragraphs[0].add_run(naziv)
        r.bold, r.font.size = True, Pt(9)
    for j, redak in enumerate(ZADACI, start=1):
        for i, tekst in enumerate(redak):
            r = t.rows[j].cells[i].paragraphs[0].add_run(tekst)
            r.font.size = Pt(9)
            r.bold = i == 1
    for i, sirina in enumerate((1.0, 3.2, 5.6, 4.2, 2.8)):
        for redak in t.rows:
            redak.cells[i].width = Cm(sirina)

    odlomak("Napomene", b=True, sz=13)
    for tekst in (
        "Rezolucija (DPI) mijenja se u Image → Resize/Resample samo u polju DPI; broj piksela ostaje "
        "isti, a mijenja se veličina ispisa (broj piksela / DPI × 2,54 cm).",
        "Svaku obradu (zadaci 3–7 i 9) radi iz izvorne fotografije.",
        "VAŽNO: nakon svake promjene pohrani datoteku, zatvori i ponovno pokreni IrfanView; parametre "
        "očitaj iz ponovno otvorene datoteke (Image → Information).",
        "Za formate JP2 i RAW instaliraj i IrfanView PlugIns (https://www.irfanview.com/plugins.htm).",
        "Slike umetni u retku s tekstom, centrirane i bez izobličenja, s opisom „Slika n.“ ispod; "
        "tablice su centrirane i imaju opis „Tablica n.“ iznad. Opise umetni naredbom Reference → "
        "Umetni opis (Insert Caption) – kao polja, ne kao upisani tekst – i na njih se u tekstu "
        "pozivaj unakrsnom referencom (Reference → Unakrsna referenca).",
        "Ne mijenjaj zaglavlja ni prve stupce tablica iz predloška.",
    ):
        odlomak(tekst, stil="List Bullet")
    odlomak("Postavke dokumenta (kao u Vježbi 1)", b=True, sz=13)
    tekst = profil.pravila["R-TEKST"]
    for redak in (
        "Margine: naslovnica 2,5 cm sa svih strana; rad lijevo 3 cm, gore, dolje i desno 2,5 cm",
        f"Tekst: Calibri 12 pt, stil Normal, poravnanje obostrano, razmak ispred i iza 6 pt, prored "
        f"jednostruki" if tekst.font == "Calibri" else "Tekst: prema predlošku",
        "Nazivi poglavlja: Calibri 12 pt podebljano, stil Heading 1 (Naslov 1), numeracija 1., 2., …",
        "Sažetak: Calibri 12 pt, obostrano, uvlaka 3,5 cm lijevo i desno",
        "Numeriranje stranica: dno stranice, Calibri 10 pt, naslovnica bez broja",
        "Poglavlja: " + ", ".join(profil.uloge.poglavlja),
    ):
        odlomak(redak, stil="List Bullet")
    odlomak("Predaja", b=True, sz=13)
    odlomak(f"Prije predaje provjeri izvješće u web provjeri ({profil.vjezba.poveznica}) – uz isti Rbr. "
            "provjera uspoređuje vrijednosti u tablicama s tvojom fotografijom.")
    odlomak("Predaja Word datoteke u sustavu e-učenja (Vježba 4 – predaja zadaće). Datoteka mora "
            f"imati naziv: {profil.naziv_datoteke.obrazac}")
    for r in d.paragraphs[-1].runs:
        r.font.color.rgb = RGBColor(0, 0, 0)
    izlaz = io.BytesIO()
    d.save(izlaz)
    return izlaz.getvalue()


def izradi_sve(profil: Profil, izlaz: Path, studenti: Sequence[Student], primjer_rbr: int = 1) -> list[Path]:
    izlaz.mkdir(parents=True, exist_ok=True)
    datoteke = {
        "GiG_OG_Vjezba_4_predlozak.docx": predlozak_izvjesca.izradi(profil),
        "GiG_OG_Vjezba_4_Zadaca.docx": zadaca(profil),
        "GiG_OG_Vjezba_4_primjer.docx": predlozak_izvjesca.izradi(
            profil, fotografija.izradi(primjer_rbr, profil.fotografija.sjeme)),
        "GiG_OG_Vjezba_4_tablica_zadataka.xlsx": tablica_zadataka(profil, studenti),
    }
    putanje = []
    for naziv, sadrzaj in datoteke.items():
        (izlaz / naziv).write_bytes(sadrzaj)
        putanje.append(izlaz / naziv)
    return putanje + fotografije(profil, studenti, izlaz / "fotografije")
