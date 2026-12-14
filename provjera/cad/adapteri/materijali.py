"""Nastavnički materijali Vježbe 5: predložak (paket za studente), zadaća, tablica podataka i rješenje.

    uv run python -m provjera.cad materijali samples/cad/nastava --popis isvu.xlsx

U ``izlaz/`` nastaju:

* ``predlozak/`` – GiG_OG_Vjezba_5_predlozak.dxf (+ .dwg i .dwt ako je instaliran ODA File
  Converter), logo, G-DGE.ctb, 1000.lin, 1000.shx, 1000.acb; isto i kao ``GiG_OG_Vjezba_5_predlozak.zip``,
* ``GiG_OG_Vjezba_5_Zadaca.docx`` – opis zadaće (isti za sve) s primjerom osobnih podataka,
* ``GiG_OG_Vjezba_5_tablica_podataka.xlsx`` – osobni podaci svih studenata (samo za nastavnika),
* ``rjesenje/`` – nastavničko rješenje za primjer Rbr. (DXF, pregled ispisa PDF/PNG).
"""

import io
import zipfile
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

from provjera.cad.adapteri import dwg, predlozak, pregled, rjesenje
from provjera.cad.jezgra import podaci as podaci_modul
from provjera.cad.jezgra import slojevi, zadatak
from provjera.cad.jezgra.profil import ProfilCad
from provjera.zajednicko import geodezija

NAZIV = "GiG_OG_Vjezba_5"
POVEZNICA = "https://provjera-word.streamlit.app/"


@dataclass(frozen=True)
class Student:
    rbr: int
    ime: str = ""
    prezime: str = ""
    jmbag: str = ""


# (br., zadatak, naredbe AutoCAD-a)
KORACI: tuple[tuple[str, str, str], ...] = (
    ("1", "Priprema: raspakiraj paket predloška u jednu mapu. G-DGE.ctb kopiraj u mapu stilova ispisa, "
          "mapu s 1000.acb dodaj u Color Book Locations, a mapu s 1000.shx u Support File Search Path.",
     "STYLESMANAGER, OPTIONS → Files"),
    ("2", "Otvori predložak (.dwt) i odmah spremi crtež kao Ime_Prezime_GiG_OG_Vjezba_5.dwg.",
     "NEW (odaberi .dwt), SAVEAS"),
    ("3", "U web provjeri odaberi Vježbu 5, upiši svoj Rbr. i preuzmi svoje podatke.", "–"),
    ("4", "Izradi slojeve 4_sl_11 i 4_sl_12 (boja 8), plot_kkp_hatch_150 i plot_kkp_hatch_215 (Color Books → "
          "1000 → 1000-2 i 1000-3) i plot_pmp (boja 155, tip linije 10406-1 iz 1000.lin, debljina 0,30 mm, "
          "ispis isključen).", "LAYER, LINETYPE → Load"),
    ("5", "Umetni detaljne točke 1–6: blok tocke na sloju 8_tocke, mjerilo 0,5, točka umetanja upisom koordinata "
          "(E,N), atribut TOCKA = broj točke.", "INSERT, ATTDIA"),
    ("6", "Nacrtaj međe obiju čestica na sloju 1_kc_medja (zajedničku među 2–5 samo jednom).",
     "LINE / PLINE, OSNAP Node / Insertion"),
    ("7", "Umetni točke geodetske osnove: blok 10301-1 na sloju 8_tocke_ogi, mjerilo 0,5.", "INSERT"),
    ("8", "Konstruiraj zgradu 1 (paralele, sjecište, pravokutnik) i nacrtaj je kao zatvorenu poliliniju na 2_zg. "
          "Pomoćne linije obriši.", "OFFSET, FILLET (R = 0), PLINE, @dx,dy / @d<kut, ERASE"),
    ("9", "Nacrtaj zgradu 2 polarnim koordinatama (kut u AutoCAD-u = 90° − smjerni kut).",
     "PLINE, @d<kut, Close"),
    ("10", "Nacrtaj strukturne linije (granica pločnika i kolnika) na 4_sl_12 i 4_sl_11.",
     "OFFSET, LENGTHEN (DElta), MATCHPROP / Properties"),
    ("11", "Šrafiraj zgrade punom ispunom (SOLID) na slojevima plot_kkp_hatch_150 i plot_kkp_hatch_215.",
     "HATCH (Pick points), DRAWORDER"),
    ("12", "Umetni blok kc unutar svake čestice (1_kc_broj) i blok zg unutar svake zgrade (2_zg_broj), mjerilo 0,5.",
     "INSERT"),
    ("13", "Nacrtaj obod obiju čestica (zatvorena polilinija) na sloju plot_pmp.", "PLINE, Close"),
    ("14", "Layout KKP: pomakni pogled viewporta na svoje područje, postavi mjerilo 1:500 i zaključaj viewport; "
           "ispuni zaglavlje (tekst u [zagradama]).", "MSPACE, PAN, Viewport Scale, Display locked, TEXTEDIT"),
    ("15", "Page Setup: DWG To PDF.pc3, ISO full bleed A4, Plot style table G-DGE.ctb, mjerilo 1:1, područje Layout. "
           "Ispiši PDF Ime_Prezime_GiG_OG_Vjezba_5.pdf.", "PAGESETUP, PLOT"),
    ("16", "Spremi crtež kao AutoCAD 2000 DXF (Ime_Prezime_GiG_OG_Vjezba_5.dxf), provjeri ga u web provjeri i predaj "
           "DXF i PDF.", "SAVEAS → AutoCAD 2000/LT2000 DXF"),
)


# --- paket predloška ------------------------------------------------------------------------


def paket_predloska(mapa: Path) -> list[Path]:
    mapa.mkdir(parents=True, exist_ok=True)
    dxf = mapa / f"{NAZIV}_predlozak.dxf"
    dxf.write_bytes(predlozak.izradi())
    putanje = [dxf]
    for ime, sadrzaj in predlozak.prateci().items():
        (mapa / ime).write_bytes(sadrzaj)
        putanje.append(mapa / ime)
    if dwg.pretvarac() is not None:
        dwg_datoteka = dwg.u_dwg(dxf, mapa)
        dwt = dwg_datoteka.with_suffix(".dwt")
        dwt.write_bytes(dwg_datoteka.read_bytes())
        putanje += [dwg_datoteka, dwt]
    return putanje


def zip_predloska(putanje: Sequence[Path]) -> bytes:
    izlaz = io.BytesIO()
    with zipfile.ZipFile(izlaz, "w", zipfile.ZIP_DEFLATED) as arhiva:
        for p in putanje:
            arhiva.write(p, f"{NAZIV}_predlozak/{p.name}")
    return izlaz.getvalue()


# --- zadaća (.docx) ----------------------------------------------------------------------------


def _tablica(d, retci: Sequence[Sequence[str]], sirine_cm: Sequence[float], sz: float = 9) -> None:
    t = d.add_table(rows=len(retci), cols=len(retci[0]))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for r, redak in enumerate(retci):
        for c, vrijednost in enumerate(redak):
            celija = t.cell(r, c)
            celija.width = Cm(sirine_cm[c])
            celija.text = ""
            run = celija.paragraphs[0].add_run(vrijednost)
            run.font.size = Pt(sz)
            run.bold = r == 0
    d.add_paragraph()


def zadaca(profil: ProfilCad, primjer: podaci_modul.OsobniPodaci, slika_primjera: bytes) -> bytes:
    d = docx.Document()
    normal = d.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(11)
    for sekcija in d.sections:
        sekcija.left_margin = sekcija.right_margin = Cm(2.2)
        sekcija.top_margin = sekcija.bottom_margin = Cm(2)

    def odlomak(tekst: str = "", *, b: bool = False, sz: float | None = None, sredina: bool = False):
        p = d.add_paragraph()
        run = p.add_run(tekst)
        run.bold = b
        if sz:
            run.font.size = Pt(sz)
        if sredina:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        return p

    def naslov(tekst: str) -> None:
        p = odlomak(tekst, b=True, sz=13)
        p.runs[0].font.color.rgb = RGBColor(0xC0, 0x1E, 0x2E)
        p.paragraph_format.keep_with_next = True

    odlomak("Osnove geoinformatike", sz=10, sredina=True)
    odlomak("Vježba 5 – Kopija katastarskog plana (CAD)", b=True, sz=16, sredina=True)

    naslov("Cilj vježbe")
    odlomak("Prema modelu podataka digitalnog katastarskog plana (Tehničke specifikacije za izradu DKP i DGE, "
            "v3.0) nacrtati dvije katastarske čestice, dvije zgrade, strukturne linije i geodetske točke te "
            "izraditi kopiju katastarskog plana u mjerilu 1:500 i ispisati je u PDF pomoću CTB datoteke.")
    odlomak("Naučit ćete: crtanje upisom koordinata (apsolutne, relativne i polarne), konstrukcije (OFFSET, "
            "sjecište, LENGTHEN), rad sa slojevima (boja iz indeksa i palete boja, tip linije iz .lin datoteke, "
            "debljina linije, isključen ispis), umetanje blokova s atributima, šrafiranje, layout i viewport u "
            "mjerilu te ispis s tablicom stilova ispisa (CTB).")

    naslov("Datoteke")
    _tablica(d, [
        ("Datoteka", "Namjena"),
        (f"{NAZIV}_predlozak.dwt / .dwg / .dxf", "predložak: slojevi DKP, blokovi, tipovi linija, layout KKP"),
        ("logo_sveuciliste_sjever.jpg", "logo u zaglavlju layouta (mora biti u istoj mapi kao crtež)"),
        ("G-DGE.ctb", "tablica stilova ispisa (TS za DKP i DGE, dodatak 1): boja → crna, debljina linije"),
        ("1000.lin, 1000.shx", "tipovi linija Zbirke kartografskih znakova (mjerilo 1:1000)"),
        ("1000.acb", "paleta boja Zbirke (Color Book): 1000-2 = RGB 150,150,150; 1000-3 = RGB 215,215,215"),
    ], (6.5, 10.5))

    naslov("Osobni podaci")
    odlomak(f"Svaki student ima svoje koordinate. Otvori web provjeru {POVEZNICA}, odaberi Vježbu 5 i upiši "
            "svoj redni broj (Rbr.) s popisa studenata. Prikazat će se tvoji podaci (kao u primjeru niže) i "
            "popis koordinata za preuzimanje.")

    naslov("Postupak")
    _tablica(d, [("Br.", "Zadatak", "Naredbe")] + [list(k) for k in KORACI], (1.0, 11.2, 4.8))

    naslov("Slojevi DKP koje koristiš")
    retci = [("Sloj", "Sadržaj", "Boja", "Tip linije", "Izrađuje")]
    for ime in ("1_kc_medja", "1_kc_broj", "2_zg", "2_zg_broj", "8_tocke", "8_tocke_ogi"):
        s = slojevi.SVI[ime]
        retci.append((s.ime, s.opis, f"{s.boja} ({slojevi.opis_boje(s.boja)})", s.tip_linije, "predložak"))
    for s in slojevi.STUDENT:
        boja = (f"paleta 1000: {s.knjiga_boja.split('$')[1]}" if s.knjiga_boja else
                f"{s.boja} ({slojevi.opis_boje(s.boja)})")
        dodatno = ", 0,30 mm, bez ispisa" if not s.ispis else ""
        retci.append((s.ime, s.opis, boja, s.tip_linije + dodatno, "student"))
    _tablica(d, retci, (3.6, 6.2, 3.2, 2.8, 1.6), sz=8.5)

    naslov(f"Primjer osobnih podataka (Rbr. {primjer.rbr})")
    for o in zadatak.odjeljci(primjer):
        odlomak(o.naslov, b=True, sz=10.5).paragraph_format.keep_with_next = True
        for t in o.tekst:
            odlomak(t, sz=10)
        if o.tablica:
            sirina = 17.0 / len(o.tablica[0])
            _tablica(d, o.tablica, [sirina] * len(o.tablica[0]), sz=9)

    naslov("Izgled kopije katastarskog plana (primjer)")
    p = d.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(io.BytesIO(slika_primjera), width=Cm(12))

    naslov("Predaja")
    odlomak(f"U sustavu e-učenja predaj dvije datoteke: {profil.naziv_datoteke.obrazac} (AutoCAD 2000 DXF, "
            "prethodno provjeren u web provjeri) i Ime_Prezime_GiG_OG_Vjezba_5.pdf (ispis layouta KKP s G-DGE.ctb).")
    izlaz = io.BytesIO()
    d.save(izlaz)
    return izlaz.getvalue()


# --- tablica podataka (.xlsx) -------------------------------------------------------------------


def tablica_podataka(profil: ProfilCad, studenti: Sequence[Student]) -> bytes:
    knjiga = Workbook()
    ws = knjiga.active
    ws.title = "Podaci"
    zaglavlje = ["Rbr.", "Prezime", "Ime", "JMBAG", "Čestica 1", "Čestica 2", "P1 (m²)", "P2 (m²)"]
    zaglavlje += [f"{t} {k}" for t in ("1", "2", "3", "4", "5", "6", "1001", "1002") for k in ("E", "N")]
    zaglavlje += ["Zgrada 1 vrsta", "Z1 od regulacije", "Z1 od međe 1–6", "Z1 duljina", "Z1 dubina",
                  "Zgrada 2 vrsta", "Z5 E", "Z5 N", "Z2 smjerni kut", "Z2 kut CAD (°)", "Z2 duljina", "Z2 dubina",
                  "Pločnik (m)", "Kolnik (m)"]
    ws.append(zaglavlje)
    for s in studenti:
        p = podaci_modul.izradi(s.rbr, profil.podaci)
        z1, z2 = p.zgrade
        redak = [s.rbr, s.prezime, s.ime, s.jmbag, p.cestice[0].broj, p.cestice[1].broj,
                 round(podaci_modul.povrsina(p.poligon(p.cestice[0])), 2),
                 round(podaci_modul.povrsina(p.poligon(p.cestice[1])), 2)]
        for t in p.tocke + p.osnova:
            redak += [t.e, t.n]
        redak += [z1.vrsta, p.z1_od_regulacije, p.z1_od_medje, z1.duljina, z1.sirina,
                  z2.vrsta, p.z2_pocetak[0], p.z2_pocetak[1], geodezija.dms_tekst(p.z2_smjer),
                  round(podaci_modul.cad_kut(p.z2_smjer), 4), z2.duljina, z2.sirina,
                  p.strukturne[0].udaljenost, p.strukturne[1].udaljenost]
        ws.append(redak)
    for i in range(1, len(zaglavlje) + 1):
        ws.column_dimensions[get_column_letter(i)].width = 13
    for celija in ws[1]:
        celija.font = Font(bold=True)
        celija.fill = PatternFill("solid", fgColor="D9E2F3")
        celija.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "E2"

    koraci = knjiga.create_sheet("Postupak")
    koraci.append(("Br.", "Zadatak", "Naredbe"))
    for k in KORACI:
        koraci.append(k)
    for i, sirina in enumerate((6, 90, 40), start=1):
        koraci.column_dimensions[get_column_letter(i)].width = sirina
    izlaz = io.BytesIO()
    knjiga.save(izlaz)
    return izlaz.getvalue()


# --- sve -----------------------------------------------------------------------------------------


def izradi_sve(profil: ProfilCad, izlaz: Path, studenti: Sequence[Student], primjer_rbr: int = 1) -> list[Path]:
    izlaz.mkdir(parents=True, exist_ok=True)
    putanje = paket_predloska(izlaz / "predlozak")
    zip_putanja = izlaz / f"{NAZIV}_predlozak.zip"
    zip_putanja.write_bytes(zip_predloska(putanje))

    primjer = podaci_modul.izradi(primjer_rbr, profil.podaci)
    doc = rjesenje.izradi_dokument(primjer)
    mapa_rjesenja = izlaz / "rjesenje"
    mapa_rjesenja.mkdir(exist_ok=True)
    ime = f"{NAZIV}_rjesenje_Rbr_{primjer_rbr}"
    (mapa_rjesenja / f"{ime}.dxf").write_bytes(predlozak.u_bajtove(doc))
    (mapa_rjesenja / predlozak.NAZIV_LOGA).write_bytes(predlozak.LOGO.read_bytes())
    slika = pregled.layout_png(doc, dpi=200)
    (mapa_rjesenja / f"{ime}_pregled.pdf").write_bytes(pregled.pdf(slika, 200))
    mala = pregled.layout_png(doc, dpi=130)
    (mapa_rjesenja / f"{ime}_pregled.png").write_bytes(pregled.png(mala))

    datoteke = {
        f"{NAZIV}_Zadaca.docx": zadaca(profil, primjer, pregled.png(mala)),
        f"{NAZIV}_tablica_podataka.xlsx": tablica_podataka(profil, studenti),
    }
    for naziv, sadrzaj in datoteke.items():
        (izlaz / naziv).write_bytes(sadrzaj)
    return putanje + [zip_putanja] + [izlaz / n for n in datoteke] + sorted(mapa_rjesenja.iterdir())

