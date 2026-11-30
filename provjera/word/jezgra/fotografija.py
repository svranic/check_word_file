"""Osobne fotografije Vježbe 4 (IrfanView): svaki Rbr. dobiva drugačiju fotografiju.

Fotografija se izrađuje iz jedne od osnovnih CC0 fotografija (``fotografije/``, izvori u
``IZVORI.md``): dulja stranica je ``DULJINA_MIN + KORAK · (Rbr − 1)`` piksela, pa nijedna
dva studenta nemaju iste dimenzije, a rezolucija (DPI) bira se iz ``DPI_IZBOR`` (nikad
72, 300 ni 600, jer te vrijednosti student postavlja u zadatku). Izrada je deterministička:
isti Rbr. i sjeme uvijek daju iste bajtove, pa provjera zna točne parametre fotografije.
"""

import io
import random
from dataclasses import dataclass
from functools import lru_cache
from importlib import resources

from PIL import Image, ImageOps, TiffImagePlugin

OSNOVNE = (
    "varazdin_stari_grad",
    "varazdin_korzo",
    "trakoscan",
    "zagorje_vinograd",
    "sveti_rok",
    "cakovec_zima",
    "totalna_stanica_prizma",
    "totalna_stanica_leica",
)
DPI_IZBOR = (96, 120, 144, 150, 180, 200, 240, 254)
DULJINA_MIN = 3200
KORAK = 5
# Do 4000 piksela (najveća osnovna fotografija), dakle najviše 161 student.
NAJVISE = (4000 - DULJINA_MIN) // KORAK + 1
KVALITETA = 90
IZREZ = 0.9
_BAJTOVA_PO_MB = 1024 * 1024


@dataclass(frozen=True)
class Parametri:
    """Parametri izvorne fotografije kako ih prikazuje IrfanView (Image information)."""

    rbr: int
    osnova: str
    sirina: int
    visina: int
    dpi: int
    # Dubina boje izvorne fotografije (JPEG u boji): 24 BitsPerPixel.
    bpp: int = 24

    @property
    def naziv(self) -> str:
        return f"GiG_OG_Vjezba_4_fotografija_{self.rbr:03d}.jpg"

    def ispis_cm(self, dpi: int | None = None) -> tuple[float, float]:
        """Veličina ispisa (Print size from DPI) u cm za zadani DPI."""
        d = dpi or self.dpi
        return self.sirina / d * 2.54, self.visina / d * 2.54


@dataclass(frozen=True)
class Fotografija:
    parametri: Parametri
    podaci: bytes

    @property
    def bajtova(self) -> int:
        return len(self.podaci)

    @property
    def mb(self) -> float:
        """Veličina na disku u MB kako je prikazuje IrfanView (1 MB = 1024 · 1024 bajta)."""
        return self.bajtova / _BAJTOVA_PO_MB


class NeispravanRbr(ValueError):
    pass


def _osnove(sjeme: int) -> list[str]:
    redoslijed = list(OSNOVNE)
    random.Random(sjeme).shuffle(redoslijed)
    return redoslijed


@lru_cache(maxsize=len(OSNOVNE))
def _velicina_osnove(osnova: str) -> tuple[int, int]:
    with Image.open(io.BytesIO(_bajtovi_osnove(osnova))) as slika:
        return slika.size


def _bajtovi_osnove(osnova: str) -> bytes:
    return (resources.files(__package__) / "fotografije" / f"{osnova}.jpg").read_bytes()


def parametri(rbr: int, sjeme: int) -> Parametri:
    """Parametri fotografije bez izrade slike (brzo)."""
    if not 1 <= rbr <= NAJVISE:
        raise NeispravanRbr(f"Rbr. mora biti od 1 do {NAJVISE}")
    osnove = _osnove(sjeme)
    osnova = osnove[(rbr - 1) % len(osnove)]
    w0, h0 = _velicina_osnove(osnova)
    dulja = DULJINA_MIN + KORAK * (rbr - 1)
    kraca = round(dulja * min(w0, h0) / max(w0, h0))
    sirina, visina = (dulja, kraca) if w0 >= h0 else (kraca, dulja)
    dpi = random.Random(sjeme * 1009 + rbr).choice(DPI_IZBOR)
    return Parametri(rbr, osnova, sirina, visina, dpi)


def izradi(rbr: int, sjeme: int) -> Fotografija:
    """Osobna fotografija (JPEG) za Rbr.; uvijek isti bajtovi za iste ulaze."""
    p = parametri(rbr, sjeme)
    with Image.open(io.BytesIO(_bajtovi_osnove(p.osnova))) as osnova:
        slika = ImageOps.exif_transpose(osnova).convert("RGB")
    # Izrez od IZREZ kadra na položaju ovisnom o Rbr.: studenti s istom osnovnom
    # fotografijom nemaju isti kadar.
    w0, h0 = slika.size
    cw, ch = round(w0 * IZREZ), round(h0 * IZREZ)
    rnd = random.Random(sjeme * 7919 + rbr)
    x, y = rnd.randint(0, w0 - cw), rnd.randint(0, h0 - ch)
    slika = slika.resize((p.sirina, p.visina), Image.Resampling.LANCZOS, box=(x, y, x + cw, y + ch))
    exif = Image.Exif()
    exif[0x010E] = f"Osnove geoinformatike - Vjezba 4 - fotografija {p.rbr:03d}"  # ImageDescription
    exif[0x0131] = "Osnove geoinformatike"  # Software
    exif[0x8298] = "CC0 (Wikimedia Commons)"  # Copyright
    exif[0x011A] = TiffImagePlugin.IFDRational(p.dpi, 1)  # XResolution
    exif[0x011B] = TiffImagePlugin.IFDRational(p.dpi, 1)  # YResolution
    exif[0x0128] = 2  # ResolutionUnit: inči
    izlaz = io.BytesIO()
    slika.save(izlaz, "JPEG", quality=KVALITETA, dpi=(p.dpi, p.dpi), exif=exif.tobytes())
    return Fotografija(p, izlaz.getvalue())


# --- usporedba umetnutih slika s dodijeljenom fotografijom ------------------------

_HASH = 16


def otisak(podaci: bytes) -> int | None:
    """Razlikovni otisak (dHash 16 × 16) slike; ``None`` ako se slika ne može otvoriti.

    Otisak ne ovisi o veličini, kompresiji ni pretvorbi u sivu sliku, pa prepoznaje
    dodijeljenu fotografiju i kad je Word umanji ili student umetne sivu inačicu.
    """
    try:
        with Image.open(io.BytesIO(podaci)) as slika:
            slika.draft("L", (_HASH * 8, _HASH * 8))
            mala = ImageOps.exif_transpose(slika).convert("L").resize(
                (_HASH + 1, _HASH), Image.Resampling.BOX)
    except MemoryError:
        raise
    except Exception:  # noqa: BLE001 — nečitljiva slika (npr. EMF) samo nema otisak
        return None
    px = list(mala.getdata())
    bitovi = 0
    for r in range(_HASH):
        for s in range(_HASH):
            bitovi = (bitovi << 1) | (px[r * (_HASH + 1) + s] > px[r * (_HASH + 1) + s + 1])
    return bitovi


BITOVA_OTISKA = _HASH * _HASH


def razlika(a: int, b: int) -> int:
    """Broj različitih bitova dvaju otisaka (0 = iste slike)."""
    return (a ^ b).bit_count()


def velicina_slike(podaci: bytes) -> tuple[int, int] | None:
    """Širina i visina slike u pikselima (s obzirom na EXIF orijentaciju)."""
    try:
        with Image.open(io.BytesIO(podaci)) as slika:
            w, h = slika.size
            orijentacija = slika.getexif().get(0x0112, 1)
    except MemoryError:
        raise
    except Exception:  # noqa: BLE001 — format koji Pillow ne čita (EMF, WMF, SVG)
        return None
    return (h, w) if orijentacija in (5, 6, 7, 8) else (w, h)
