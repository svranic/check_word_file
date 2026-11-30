"""Generator referentnog skupa Vježbe 4: ispravno izvješće i pokvarene varijante.

Pokretanje: ``uv run python tests/word/alati/generator_vjezba_4.py`` zapisuje .docx primjere i
``ocekivano.toml`` u ``tests/word/referentni/vjezba_4/``. Ime i JMBAG su izmišljeni.
"""

import io
import re
import zipfile
from pathlib import Path

from provjera.word.adapteri import predlozak_izvjesca
from provjera.word.jezgra import fotografija, profil

KORIJEN = Path(__file__).resolve().parents[3]
MAPA = KORIJEN / "tests" / "word" / "referentni" / "vjezba_4"
PROFIL = profil.ucitaj((KORIJEN / "profili" / "word" / "vjezba_4.toml").read_bytes())
RBR = 54
NAZIV = "Ana_Horvat_GiG_OG_Vjezba_4.docx"


def _dokument(xml_promjena=None, rbr: int = RBR) -> bytes:
    sadrzaj = predlozak_izvjesca.izradi(PROFIL, fotografija.izradi(rbr, PROFIL.fotografija.sjeme),
                                        ("Ana Horvat", "0000000000", str(RBR)))
    if xml_promjena is None:
        return sadrzaj
    ulaz, izlaz = zipfile.ZipFile(io.BytesIO(sadrzaj)), io.BytesIO()
    with zipfile.ZipFile(izlaz, "w", zipfile.ZIP_DEFLATED) as novi:
        for stavka in ulaz.infolist():
            podaci = ulaz.read(stavka)
            if stavka.filename == "word/document.xml":
                podaci = xml_promjena(podaci.decode("utf-8")).encode("utf-8")
            novi.writestr(stavka, podaci)
    return izlaz.getvalue()


def _opis_slike_kao_tekst(xml: str) -> str:
    """Polje SEQ prvog opisa slike zamijenjeno je upisanim brojem."""
    pocetak = xml.index('<w:t xml:space="preserve">Slika </w:t>')
    polje = re.compile(r'<w:r><w:fldChar w:fldCharType="begin"/></w:r>.*?'
                       r'<w:t>(\d+)</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>', re.S)
    pogodak = polje.search(xml, pocetak)
    return xml[:pogodak.start()] + f"<w:r><w:t>{pogodak[1]}</w:t></w:r>" + xml[pogodak.end():]


def _tablica_lijevo(xml: str) -> str:
    return xml.replace('<w:tblW w:type="auto" w:w="0"/><w:jc w:val="center"/>',
                       '<w:tblW w:type="auto" w:w="0"/>', 1)


PRIMJERI = {
    "ispravan": (lambda: _dokument(), []),
    "prazan_predlozak": (lambda: predlozak_izvjesca.izradi(PROFIL),
                         ["R-NASLOVNICA", "R-TEKST", "R-SLIKE", "R-TABLICE"]),
    "tuda_fotografija": (lambda: _dokument(rbr=RBR + 1), ["R-SLIKE", "R-TABLICE"]),
    "opis_slike_tekst": (lambda: _dokument(_opis_slike_kao_tekst), ["R-SLIKE"]),
    "tablica_necentrirana": (lambda: _dokument(_tablica_lijevo), ["R-TABLICE"]),
}


def main() -> None:
    MAPA.mkdir(parents=True, exist_ok=True)
    redovi = [
        "# Referentni skup Vježbe 4: za svaki primjer skup pravila koja ne smiju proći.",
        "# Primjere generira tests/word/alati/generator_vjezba_4.py; ime i JMBAG su izmišljeni.",
        "",
        f"rbr = {RBR}",
        f'naziv = "{NAZIV}"',
    ]
    for ime, (izradi, padaju) in PRIMJERI.items():
        (MAPA / f"{ime}.docx").write_bytes(izradi())
        redovi += ["", f"[primjeri.{ime}]", "padaju = [" + ", ".join(f'"{p}"' for p in padaju) + "]"]
    (MAPA / "ocekivano.toml").write_text("\n".join(redovi) + "\n", encoding="utf-8")
    print(MAPA)


if __name__ == "__main__":
    main()
