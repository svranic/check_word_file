"""Pretvorba DXF → DWG/DWT s ODA File Converterom (besplatan, https://www.opendesign.com/guestfiles).

Python (ezdxf) piše samo DXF. Ako je ODA File Converter instaliran, predložak se pretvara u
DWG (AutoCAD 2018) i DWT (isti format, drugi nastavak: AutoCAD ga otvara kao predložak).
"""

import os
import shutil
import subprocess
import tempfile
from pathlib import Path

VERZIJA = "ACAD2018"


def pretvarac() -> Path | None:
    """Putanja do ODAFileConverter.exe (varijabla ODA_FILE_CONVERTER ili uobičajene mape)."""
    zadano = os.environ.get("ODA_FILE_CONVERTER")
    if zadano and Path(zadano).is_file():
        return Path(zadano)
    for korijen in (Path("C:/Program Files/ODA"), Path("C:/Program Files (x86)/ODA")):
        if korijen.is_dir():
            nadeni = sorted(korijen.glob("*/ODAFileConverter.exe"), reverse=True)
            if nadeni:
                return nadeni[0]
    nadeni = shutil.which("ODAFileConverter")
    return Path(nadeni) if nadeni else None


def u_dwg(dxf: Path, odrediste: Path, verzija: str = VERZIJA) -> Path:
    """DXF → DWG u mapi ``odrediste`` (isto ime, nastavak .dwg)."""
    exe = pretvarac()
    if exe is None:
        raise FileNotFoundError("ODA File Converter nije instaliran")
    with tempfile.TemporaryDirectory() as ulaz, tempfile.TemporaryDirectory() as izlaz:
        shutil.copy2(dxf, Path(ulaz) / dxf.name)
        subprocess.run([str(exe), ulaz, izlaz, verzija, "DWG", "0", "1", dxf.name],
                       check=True, capture_output=True, timeout=300)
        rezultat = Path(izlaz) / (dxf.stem + ".dwg")
        if not rezultat.is_file():
            raise RuntimeError(f"ODA File Converter nije izradio {rezultat.name}")
        odrediste.mkdir(parents=True, exist_ok=True)
        cilj = odrediste / rezultat.name
        shutil.copy2(rezultat, cilj)
    return cilj
