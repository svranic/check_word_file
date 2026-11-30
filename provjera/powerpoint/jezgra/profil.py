"""Profil PowerPoint vježbe: TOML datoteka validirana pydanticom (kao profil Excel vježbe)."""

import tomllib
from typing import Literal

from pydantic import BaseModel, ConfigDict, Field, ValidationError, model_validator

from provjera.powerpoint.jezgra.predlozak import OMJERI


class GreskaProfila(Exception):
    pass


class _Odjeljak(BaseModel):
    model_config = ConfigDict(extra="forbid", frozen=True)


class Vjezba(_Odjeljak):
    id: str = Field(pattern=r"^[a-z0-9_]+$")
    naziv: str = Field(min_length=1)
    # false: vježba se ne nudi u studentskoj aplikaciji (nacrt).
    objavljeno: bool = True


class NazivDatoteke(_Odjeljak):
    sufiks: str = Field(min_length=1)
    nastavak: str = Field(default=".pptx", pattern=r"^\.pptx$")

    @property
    def obrazac(self) -> str:
        return f"Ime_Prezime{self.sufiks}{self.nastavak}"


class Pravila(_Odjeljak):
    # Omjeri predloška koje predaja smije imati (oba ako se studentima daju obje inačice).
    omjeri: tuple[Literal["16:9", "4:3"], ...] = OMJERI
    najmanje_slajdova: int = Field(default=4, ge=2)
    najvise_slajdova: int = Field(default=6, ge=2)
    # Po slajdu, bez naslova: neprazni odlomci (natuknice) i riječi.
    najvise_natuknica: int = Field(default=6, ge=1)
    najvise_rijeci: int = Field(default=40, ge=1)
    # Najmanja stvarna veličina teksta (uz smanjenje pri prelijevanju), osim podnožja.
    najmanji_font_pt: float = Field(default=18, gt=0)
    najmanje_fotografija: int = Field(default=2, ge=0)
    # Fotografija je rasterska slika barem ove kraće stranice (manje su ikone i sličice).
    najmanja_fotografija_px: int = Field(default=200, ge=1)
    # Dopuštena razlika omjera slike i okvira (0,03 = 3 %).
    tolerancija_izoblicenja: float = Field(default=0.03, gt=0, lt=1)
    najmanje_animacija: int = Field(default=1, ge=0)
    najvise_animacija_po_slajdu: int = Field(default=5, ge=1)
    # Uvježbano trajanje (Projekcija → Uvježbaj vremenski raspored): "ne" ne provjerava,
    # "upozorenje" ili "obavezno" traži ukupno trajanje unutar raspona.
    trajanje: Literal["ne", "upozorenje", "obavezno"] = "ne"
    trajanje_s: tuple[int, int] = (90, 150)

    @model_validator(mode="after")
    def _rasponi(self) -> "Pravila":
        if self.najmanje_slajdova > self.najvise_slajdova:
            raise ValueError("najmanje_slajdova je veće od najvise_slajdova")
        if self.trajanje_s[0] > self.trajanje_s[1]:
            raise ValueError("trajanje_s mora biti [najmanje, najviše]")
        if not self.omjeri:
            raise ValueError("omjeri ne smiju biti prazni")
        return self


class ProfilPowerPoint(_Odjeljak):
    vjezba: Vjezba
    naziv_datoteke: NazivDatoteke
    pravila: Pravila = Pravila()


def ucitaj(sadrzaj: bytes) -> ProfilPowerPoint:
    try:
        return ProfilPowerPoint.model_validate(tomllib.loads(sadrzaj.decode("utf-8")))
    except (UnicodeDecodeError, tomllib.TOMLDecodeError) as e:
        raise GreskaProfila(f"profil nije ispravan TOML: {e}") from e
    except ValidationError as e:
        raise GreskaProfila(str(e)) from e
