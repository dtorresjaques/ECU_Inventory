from typing import Optional
from datetime import date
from sqlmodel import SQLModel, Field


# ===========================
# COMPUTADORAS
# ===========================

class Computadora(SQLModel, table=True):

    id: Optional[int] = Field(default=None, primary_key=True)

    numero_parte: str

    marca: str
    modelo: str
    anio: int
    motor: Optional[str] = None

    tipo: str = "Motor"

    precio_venta: Optional[float] = None

    estado: str = "En Stock"

    observaciones: Optional[str] = None

    foto: Optional[str] = None

    fecha_ingreso: date = Field(default_factory=date.today)


# ===========================
# COMPATIBILIDADES
# ===========================

class Compatibilidad(SQLModel, table=True):

    id: Optional[int] = Field(default=None, primary_key=True)

    computadora_id: int = Field(foreign_key="computadora.id")

    marca: str
    modelo: str
    anio: int
    motor: Optional[str] = None