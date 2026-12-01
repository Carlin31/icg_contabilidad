"""Historial de cálculos en SQL Server (o SQLite para pruebas)."""
from __future__ import annotations

from datetime import datetime

from sqlalchemy import (Boolean, DateTime, Float, ForeignKey, Integer, Unicode as String, UnicodeText as Text,
                        create_engine, select)
from sqlalchemy.orm import DeclarativeBase, Mapped, mapped_column, relationship, sessionmaker


class Base(DeclarativeBase):
    pass


class CalculoIVA(Base):
    """Cada vez que se calcula un mes queda un registro. El que se declara se marca como definitivo."""
    __tablename__ = "iva_calculos"

    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    anio: Mapped[int] = mapped_column(Integer, index=True)
    mes: Mapped[int] = mapped_column(Integer, index=True)
    creado_en: Mapped[datetime] = mapped_column(DateTime, default=datetime.now)
    usuario: Mapped[str | None] = mapped_column(String(100))
    motor: Mapped[str | None] = mapped_column(String(20))
    definitivo: Mapped[bool] = mapped_column(Boolean, default=False)

    # capturas del contador
    ajuste_l57: Mapped[float | None] = mapped_column(Float)
    acreditado: Mapped[float | None] = mapped_column(Float)
    remanente_inicio: Mapped[float | None] = mapped_column(Float)

    # resultados
    ventas_16: Mapped[float | None] = mapped_column(Float)
    ventas_0: Mapped[float | None] = mapped_column(Float)
    iva_trasladado: Mapped[float | None] = mapped_column(Float)
    iva_acreditable: Mapped[float | None] = mapped_column(Float)
    saldo_mes: Mapped[float | None] = mapped_column(Float)
    saldo_final: Mapped[float | None] = mapped_column(Float)
    remanente_cierre: Mapped[float | None] = mapped_column(Float)
    sugerencia_acreditar: Mapped[float | None] = mapped_column(Float)
    estado_general: Mapped[str | None] = mapped_column(String(30))

    archivo_resultado: Mapped[str | None] = mapped_column(String(500))
    carpeta: Mapped[str | None] = mapped_column(String(500))
    notas: Mapped[str | None] = mapped_column(Text)

    verificaciones: Mapped[list["VerificacionIVA"]] = relationship(
        back_populates="calculo", cascade="all, delete-orphan", order_by="VerificacionIVA.id")
    archivos: Mapped[list["ArchivoEntrada"]] = relationship(
        back_populates="calculo", cascade="all, delete-orphan", order_by="ArchivoEntrada.id")

    @property
    def todo_ok(self):
        return self.estado_general == "TODO OK"


class VerificacionIVA(Base):
    __tablename__ = "iva_verificaciones"

    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    calculo_id: Mapped[int] = mapped_column(ForeignKey("iva_calculos.id"), index=True)
    numero: Mapped[str] = mapped_column(String(10))
    descripcion: Mapped[str | None] = mapped_column(Text)
    valor_a: Mapped[str | None] = mapped_column(String(60))
    valor_b: Mapped[str | None] = mapped_column(String(60))
    diferencia: Mapped[str | None] = mapped_column(String(60))
    estado: Mapped[str | None] = mapped_column(String(30))

    calculo: Mapped[CalculoIVA] = relationship(back_populates="verificaciones")

    @property
    def ok(self):
        return self.estado in ("OK", "N/A")


class ArchivoEntrada(Base):
    __tablename__ = "iva_archivos_entrada"

    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    calculo_id: Mapped[int] = mapped_column(ForeignKey("iva_calculos.id"), index=True)
    tipo: Mapped[str] = mapped_column(String(10))
    nombre_tipo: Mapped[str | None] = mapped_column(String(120))
    archivo: Mapped[str] = mapped_column(String(300))
    hoja: Mapped[str | None] = mapped_column(String(120))
    renglones: Mapped[int | None] = mapped_column(Integer)
    resumen: Mapped[str | None] = mapped_column(String(300))
    sha256: Mapped[str | None] = mapped_column(String(64))

    calculo: Mapped[CalculoIVA] = relationship(back_populates="archivos")


_Sesion = None


def iniciar_bd(url: str):
    global _Sesion
    kwargs = {"future": True}
    if url.startswith("mssql"):
        kwargs["fast_executemany"] = True
    motor = create_engine(url, **kwargs)
    Base.metadata.create_all(motor)
    _Sesion = sessionmaker(bind=motor, expire_on_commit=False)
    return motor


def sesion():
    if _Sesion is None:
        raise RuntimeError("La base de datos no está iniciada")
    return _Sesion()


def calculo_anterior(s, mes: int, anio: int):
    """Cálculo del mes anterior: el definitivo si lo hay; si no, el más reciente."""
    m, a = (12, anio - 1) if mes == 1 else (mes - 1, anio)
    q = (select(CalculoIVA).where(CalculoIVA.mes == m, CalculoIVA.anio == a)
         .order_by(CalculoIVA.definitivo.desc(), CalculoIVA.creado_en.desc()))
    return s.scalars(q).first()
