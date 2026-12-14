"""Profil CAD vježbe: TOML datoteka validirana pydanticom (kao profili ostalih vježbi)."""

import tomllib

from pydantic import BaseModel, ConfigDict, Field, ValidationError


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
    nastavak: str = Field(default=".dxf", pattern=r"^\.dxf$")

    @property
    def obrazac(self) -> str:
        return f"Ime_Prezime{self.sufiks}{self.nastavak}"


class Podaci(_Odjeljak):
    """Osobni podaci po Rbr.: isto sjeme uvijek daje iste koordinate."""

    sjeme: int
    najvise_rbr: int = Field(default=150, ge=1, le=400)
    katastarska_opcina: str = Field(min_length=1)
    mbr: str = Field(pattern=r"^\d{6}$")
    # Mjerilo kopije katastarskog plana i izvorno mjerilo plana (zaglavlje).
    mjerilo: int = Field(default=500, ge=100)
    izvorno_mjerilo: int = Field(default=1000, ge=100)
    mjesto: str = "Varaždin"


class Pravila(_Odjeljak):
    # Dopušteno odstupanje koordinata (m); student crta točno po koordinatama.
    tolerancija_m: float = Field(default=0.01, gt=0, le=0.5)
    # AutoCAD 2000 DXF (AC1015) propisuje TS za DKP i DGE; prazno = bilo koja verzija.
    dxf_verzija: str = "AC1015"
    ctb: str = "G-DGE.ctb"
    # Najveća DXF datoteka (MB); predložak s blokovima ima oko 0,3 MB.
    najveca_mb: int = Field(default=15, ge=1, le=50)


class ProfilCad(_Odjeljak):
    vjezba: Vjezba
    naziv_datoteke: NazivDatoteke
    podaci: Podaci
    pravila: Pravila = Pravila()


def ucitaj(sadrzaj: bytes) -> ProfilCad:
    try:
        return ProfilCad.model_validate(tomllib.loads(sadrzaj.decode("utf-8")))
    except (UnicodeDecodeError, tomllib.TOMLDecodeError) as e:
        raise GreskaProfila(f"profil nije ispravan TOML: {e}") from e
    except ValidationError as e:
        raise GreskaProfila(str(e)) from e
