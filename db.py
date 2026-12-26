# -*- coding: utf-8 -*-
"""
Capa de datos de Frappés POS.

- Con DATABASE_URL (PostgreSQL / Supabase / Neon) los datos viven en la nube
  y sobreviven a reinicios de Streamlit Cloud.
- Sin DATABASE_URL usa SQLite local (frappes.db, modo WAL), que funciona
  sin internet cuando la app corre en la computadora de la tienda.
- Cada venta es una transacción atómica: descuenta stock, guarda el detalle
  y registra el movimiento de kardex, o no hace nada.
- Si se corta la conexión, las ventas se guardan en una cola local
  (pendientes_ventas.json) y se sincronizan solas al volver el internet.
"""
import hashlib
import json
import math
import re
import uuid
from datetime import datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd
from sqlalchemy import (
    Boolean, Column, Float, Integer, MetaData, String, Table, Text,
    create_engine, event, inspect, insert, select, text, update, delete, func,
)
from sqlalchemy.exc import OperationalError, InterfaceError

TZ = ZoneInfo("America/La_Paz")
BASE_DIR = Path(__file__).resolve().parent
PEND_FILE = BASE_DIR / "pendientes_ventas.json"
SUC_DEFECTO = "Principal"
TODAS = "*"                      # vista consolidada (solo lectura)

CATEGORIAS = ["Frappés", "Extras", "Bebidas", "Postres", "Otros"]
TIPOS_MOV = ["Inicial", "Entrada", "Venta", "Anulación", "Merma", "Ajuste"]
UNIDADES_INSUMO = ["g", "ml", "unid"]

INVENTARIO_INICIAL = {
    "Frappé Clásico Café": ("Frappés", 20.0, 7.0, 50, 10),
    "Frappé Oreo Deluxe": ("Frappés", 25.0, 9.0, 40, 10),
    "Frappé Caramel Macchiato": ("Frappés", 24.0, 8.5, 30, 8),
    "Frappé Matcha Premium": ("Frappés", 28.0, 10.0, 25, 8),
    "Bobas de Tapioca": ("Extras", 5.0, 1.5, 100, 20),
    "Bobas Explosivas Frutilla": ("Extras", 6.0, 2.0, 80, 20),
    "Chantilly Extra": ("Extras", 3.0, 1.0, 60, 15),
}


class NegocioError(Exception):
    """Error de reglas del negocio (stock insuficiente, venta ya anulada...)."""


def ahora():
    return datetime.now(TZ)


# ---------------------------------------------------------------- esquema
md = MetaData()

T_PROD = Table(
    "productos", md,
    Column("nombre", String(120), primary_key=True),
    Column("categoria", String(40), nullable=False, default="Frappés"),
    Column("precio", Float, nullable=False, default=0),
    Column("costo", Float, nullable=False, default=0),
    Column("stock", Integer, nullable=False, default=0),
    Column("stock_min", Integer, nullable=False, default=5),
    Column("activo", Boolean, nullable=False, default=True),
    Column("usa_receta", Boolean, default=False),         # se prepara con receta: descuenta insumos
)

T_VENTAS = Table(
    "ventas", md,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("uid", String(40), unique=True),
    Column("fecha", String(10), index=True),
    Column("hora", String(8)),
    Column("cliente", String(120)),
    Column("modalidad", String(40)),
    Column("pago", String(40)),
    Column("notas", Text),
    Column("subtotal", Float, default=0),                 # antes del descuento
    Column("descuento", Float, default=0),
    Column("total", Float, nullable=False, default=0),    # lo que se cobró
    Column("costo", Float, nullable=False, default=0),
    Column("ganancia", Float, nullable=False, default=0),
    Column("estado", String(20), nullable=False, default="Completada"),
    Column("motivo_anulacion", Text),
    Column("anulada_en", String(20)),
    Column("sucursal", String(60), default="Principal", index=True),
)

T_DET = Table(
    "venta_detalle", md,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("venta_id", Integer, index=True, nullable=False),
    Column("producto", String(120), nullable=False),
    Column("categoria", String(40)),
    Column("cantidad", Integer, nullable=False),
    Column("precio", Float, nullable=False),
    Column("costo", Float, nullable=False),
    Column("subtotal", Float, nullable=False),
    Column("costo_total", Float, nullable=False),
    Column("ganancia", Float, nullable=False),
)

T_MOV = Table(
    "movimientos", md,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("fecha", String(10), index=True),
    Column("hora", String(8)),
    Column("producto", String(120), index=True),
    Column("tipo", String(20)),
    Column("cantidad", Integer, nullable=False),          # con signo
    Column("stock_resultante", Integer),
    Column("motivo", Text),
    Column("referencia", String(40)),
    Column("sucursal", String(60), default="Principal", index=True),
)

T_GAS = Table(
    "gastos", md,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("fecha", String(10), index=True),
    Column("concepto", String(160), nullable=False),
    Column("categoria", String(40)),
    Column("monto", Float, nullable=False),
    Column("notas", Text),
    Column("pago", String(30), default="Efectivo"),
    Column("hora", String(8), default=""),
    Column("sucursal", String(60), default="Principal", index=True),
)

T_CAJA = Table(
    "caja", md,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("abierta_en", String(20), nullable=False),
    Column("cerrada_en", String(20)),
    Column("apertura", Float, nullable=False, default=0),
    Column("pedidos", Integer, default=0),
    Column("ventas_total", Float, default=0),
    Column("ventas_efectivo", Float, default=0),
    Column("ventas_qr", Float, default=0),
    Column("ventas_tarjeta", Float, default=0),
    Column("gastos_efectivo", Float, default=0),
    Column("esperado", Float, default=0),
    Column("contado", Float, default=0),
    Column("diferencia", Float, default=0),
    Column("estado", String(12), nullable=False, default="Abierta"),
    Column("notas", Text),
    Column("sucursal", String(60), default="Principal", index=True),
)

T_INS = Table(
    "insumos", md,
    Column("nombre", String(120), primary_key=True),
    Column("unidad", String(12), nullable=False, default="g"),
    Column("stock", Float, nullable=False, default=0),
    Column("stock_min", Float, nullable=False, default=0),
    Column("costo", Float, nullable=False, default=0),    # costo por unidad (promedio ponderado)
    Column("activo", Boolean, nullable=False, default=True),
)

T_REC = Table(
    "recetas", md,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("producto", String(120), index=True, nullable=False),
    Column("insumo", String(120), nullable=False),
    Column("cantidad", Float, nullable=False),
)

T_MINS = Table(
    "mov_insumos", md,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("fecha", String(10), index=True),
    Column("hora", String(8)),
    Column("insumo", String(120), index=True),
    Column("tipo", String(20)),
    Column("cantidad", Float, nullable=False),            # con signo
    Column("stock_resultante", Float),
    Column("motivo", Text),
    Column("referencia", String(40)),
    Column("sucursal", String(60), default="Principal", index=True),
)

T_AUD = Table(
    "auditoria", md,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("momento", String(20), index=True),
    Column("usuario", String(20)),
    Column("accion", String(40)),
    Column("detalle", Text),
    Column("sucursal", String(60), default="Principal", index=True),
)

T_SUC = Table(
    "sucursales", md,
    Column("nombre", String(60), primary_key=True),
    Column("direccion", String(200), default=""),
    Column("telefono", String(40), default=""),
    Column("activa", Boolean, nullable=False, default=True),
    Column("pin_hash", String(80), default=""),            # PIN del cajero de esa sucursal (hash)
    Column("creada", String(20)),
)

T_STK = Table(
    "stock_suc", md,                                       # stock de productos por sucursal
    Column("sucursal", String(60), primary_key=True),
    Column("producto", String(120), primary_key=True),
    Column("stock", Integer, nullable=False, default=0),
    Column("stock_min", Integer, nullable=False, default=0),
)

T_ISTK = Table(
    "insumos_suc", md,                                     # stock de insumos por sucursal
    Column("sucursal", String(60), primary_key=True),
    Column("insumo", String(120), primary_key=True),
    Column("stock", Float, nullable=False, default=0),
    Column("stock_min", Float, nullable=False, default=0),
)

T_TRASP = Table(
    "traspasos", md,
    Column("id", Integer, primary_key=True, autoincrement=True),
    Column("momento", String(20), index=True),
    Column("origen", String(60)),
    Column("destino", String(60)),
    Column("tipo", String(10)),                            # producto | insumo
    Column("item", String(120)),
    Column("cantidad", Float, nullable=False),
    Column("nota", Text),
    Column("usuario", String(20)),
)

T_CFG = Table(
    "config", md,
    Column("clave", String(60), primary_key=True),
    Column("valor", Text),
)

CATEGORIAS_GASTO = [
    "Insumos", "Alquiler", "Servicios básicos", "Sueldos",
    "Marketing", "Mantenimiento", "Impuestos", "Otros",
]


# ---------------------------------------------------------------- motor
def normalizar_url(url: str) -> str:
    url = url.strip()
    if url.startswith("postgres://"):
        return "postgresql+psycopg2://" + url[len("postgres://"):]
    if url.startswith("postgresql://"):
        return "postgresql+psycopg2://" + url[len("postgresql://"):]
    return url


def crear_motor(url: str | None = None, ruta_sqlite: Path | None = None):
    """Devuelve (engine, modo) donde modo es 'nube' o 'local'."""
    if url:
        url_n = normalizar_url(url)
        pg = url_n.startswith("postgresql")
        eng = create_engine(
            url_n,
            pool_pre_ping=True,
            pool_recycle=280,
            connect_args={"connect_timeout": 8} if pg else {},
        )
        return eng, "nube" if pg else "local"

    ruta = ruta_sqlite or (BASE_DIR / "frappes.db")
    eng = create_engine(
        f"sqlite:///{ruta}",
        connect_args={"check_same_thread": False, "timeout": 20},
    )

    @event.listens_for(eng, "connect")
    def _pragmas(dbapi_con, _):
        cur = dbapi_con.cursor()
        cur.execute("PRAGMA journal_mode=WAL")     # no se corrompe si se corta la luz
        cur.execute("PRAGMA synchronous=FULL")
        cur.close()

    return eng, "local"


ERRORES_CONEXION = (OperationalError, InterfaceError, TimeoutError, OSError)


def hay_conexion(eng) -> bool:
    try:
        with eng.connect() as c:
            c.execute(text("SELECT 1"))
        return True
    except Exception:
        return False


def crear_esquema(eng):
    md.create_all(eng)
    migrar(eng)
    migrar_sucursales(eng)


def _literal(col, dialecto="sqlite"):
    d = col.default.arg if col.default is not None and not callable(col.default.arg) else None
    if d is None:
        return ""
    if isinstance(d, bool):
        return " DEFAULT " + (("true" if d else "false") if dialecto == "postgresql" else str(int(d)))
    if isinstance(d, (int, float)):
        return f" DEFAULT {d}"
    return " DEFAULT '" + str(d).replace("'", "''") + "'"


def migrar(eng):
    """Agrega columnas nuevas a tablas que ya existían (sin perder datos)."""
    insp = inspect(eng)
    agregado_subtotal = False
    with eng.begin() as c:
        for t in md.sorted_tables:
            if not insp.has_table(t.name):
                continue
            existentes = {x["name"] for x in insp.get_columns(t.name)}
            for col in t.columns:
                if col.name in existentes or col.primary_key:
                    continue
                tipo = col.type.compile(eng.dialect)
                c.execute(text(f"ALTER TABLE {t.name} ADD COLUMN {col.name} {tipo}{_literal(col, eng.dialect.name)}"))
                if t.name == "ventas" and col.name == "subtotal":
                    agregado_subtotal = True
        if agregado_subtotal:
            c.execute(text("UPDATE ventas SET subtotal = total WHERE subtotal IS NULL OR subtotal = 0"))


def migrar_sucursales(eng):
    """Crea la sucursal «Principal» y pasa el stock que ya tenías a stock por sucursal (sin perder nada)."""
    with eng.begin() as c:
        if not c.execute(select(func.count()).select_from(T_SUC)).scalar():
            c.execute(insert(T_SUC).values(nombre=SUC_DEFECTO, direccion="", telefono="", activa=True,
                                           pin_hash="", creada=ahora().strftime("%Y-%m-%d %H:%M:%S")))
        if not c.execute(select(func.count()).select_from(T_STK)).scalar():
            for n, st, mn in c.execute(select(T_PROD.c.nombre, T_PROD.c.stock, T_PROD.c.stock_min)).all():
                c.execute(insert(T_STK).values(sucursal=SUC_DEFECTO, producto=n, stock=int(st or 0), stock_min=int(mn or 0)))
        if not c.execute(select(func.count()).select_from(T_ISTK)).scalar():
            for n, st, mn in c.execute(select(T_INS.c.nombre, T_INS.c.stock, T_INS.c.stock_min)).all():
                c.execute(insert(T_ISTK).values(sucursal=SUC_DEFECTO, insumo=n, stock=float(st or 0), stock_min=float(mn or 0)))


# ---------------------------------------------------------------- configuración
CFG_DEFECTO = {"meta_diaria": "300", "meta_mensual": "9000", "dias_cobertura": "14", "nombre": ""}


def cfg_leer(eng) -> dict:
    out = dict(CFG_DEFECTO)
    with eng.connect() as c:
        for k, v in c.execute(select(T_CFG.c.clave, T_CFG.c.valor)):
            out[k] = v
    return out


def cfg_guardar(eng, clave: str, valor):
    with eng.begin() as c:
        if c.execute(select(T_CFG.c.clave).where(T_CFG.c.clave == clave)).first():
            c.execute(update(T_CFG).where(T_CFG.c.clave == clave).values(valor=str(valor)))
        else:
            c.execute(insert(T_CFG).values(clave=clave, valor=str(valor)))


def sembrar_si_vacio(eng):
    with eng.begin() as c:
        if c.execute(select(func.count()).select_from(T_PROD)).scalar():
            return
        f = ahora()
        for nombre, (cat, precio, costo, stock, minimo) in INVENTARIO_INICIAL.items():
            c.execute(insert(T_PROD).values(nombre=nombre, categoria=cat, precio=precio, costo=costo,
                                            stock=0, stock_min=minimo, activo=True))
            c.execute(insert(T_STK).values(sucursal=SUC_DEFECTO, producto=nombre, stock=stock, stock_min=minimo))
            _mov(c, nombre, "Inicial", stock, "Stock inicial", "", f, SUC_DEFECTO)


# ---------------------------------------------------------------- lectura
def leer(eng, tabla) -> pd.DataFrame:
    with eng.connect() as c:
        return pd.read_sql(select(tabla), c)


def _cache_file(suc):
    return BASE_DIR / f"cache_productos_{slug(suc)}.json"


def slug(texto) -> str:
    return re.sub(r"[^a-z0-9]+", "_", str(texto).lower()).strip("_") or "sucursal"


def leer_productos(eng, solo_activos=False, suc=SUC_DEFECTO) -> pd.DataFrame:
    """Catálogo + stock de UNA sucursal (o la suma de todas con suc=TODAS)."""
    q = select(T_PROD.c.nombre, T_PROD.c.categoria, T_PROD.c.precio, T_PROD.c.costo,
               T_PROD.c.stock_min.label("min_def"), T_PROD.c.activo, T_PROD.c.usa_receta)
    if solo_activos:
        q = q.where(T_PROD.c.activo.is_(True))
    with eng.connect() as c:
        df = pd.read_sql(q, c)
        stk = pd.read_sql(select(T_STK), c)
    if suc == TODAS:
        agg = stk.groupby("producto").agg(stock=("stock", "sum"), stock_min=("stock_min", "sum")) if len(stk) else \
            pd.DataFrame(columns=["stock", "stock_min"])
    else:
        agg = stk[stk.sucursal == suc].set_index("producto")[["stock", "stock_min"]] if len(stk) else \
            pd.DataFrame(columns=["stock", "stock_min"])
    df = df.merge(agg, left_on="nombre", right_index=True, how="left")
    df["stock"] = df["stock"].fillna(0).astype(int)
    df["stock_min"] = df["stock_min"].fillna(df["min_def"]).fillna(0).astype(int)
    df = df[["nombre", "categoria", "precio", "costo", "stock", "stock_min", "activo", "usa_receta"]]
    df = df.sort_values(["categoria", "nombre"]).reset_index(drop=True)
    try:
        _cache_file(suc).write_text(df.to_json(orient="records", force_ascii=False))
    except OSError:
        pass
    return df


def leer_insumos(eng, suc=SUC_DEFECTO) -> pd.DataFrame:
    with eng.connect() as c:
        df = pd.read_sql(select(T_INS.c.nombre, T_INS.c.unidad, T_INS.c.costo, T_INS.c.activo,
                                T_INS.c.stock_min.label("min_def")), c)
        stk = pd.read_sql(select(T_ISTK), c)
    if suc == TODAS:
        agg = stk.groupby("insumo").agg(stock=("stock", "sum"), stock_min=("stock_min", "sum")) if len(stk) else \
            pd.DataFrame(columns=["stock", "stock_min"])
    else:
        agg = stk[stk.sucursal == suc].set_index("insumo")[["stock", "stock_min"]] if len(stk) else \
            pd.DataFrame(columns=["stock", "stock_min"])
    df = df.merge(agg, left_on="nombre", right_index=True, how="left")
    df["stock"] = df["stock"].fillna(0.0).astype(float)
    df["stock_min"] = df["stock_min"].fillna(df["min_def"]).fillna(0.0).astype(float)
    return df[["nombre", "unidad", "stock", "stock_min", "costo", "activo"]].sort_values("nombre").reset_index(drop=True)


def productos_en_cache(suc=SUC_DEFECTO) -> pd.DataFrame:
    try:
        return pd.DataFrame(json.loads(_cache_file(suc).read_text()))
    except Exception:
        return pd.DataFrame(columns=["nombre", "categoria", "precio", "costo", "stock", "stock_min", "activo", "usa_receta"])


# ---------------------------------------------------------------- movimientos
def _stk(c, suc, producto, crear=True):
    """(stock, stock_min) del producto en la sucursal; crea la fila en cero si no existe."""
    r = c.execute(select(T_STK.c.stock, T_STK.c.stock_min)
                  .where(T_STK.c.sucursal == suc, T_STK.c.producto == producto)).first()
    if r is None and crear:
        mn = c.execute(select(T_PROD.c.stock_min).where(T_PROD.c.nombre == producto)).scalar() or 0
        c.execute(insert(T_STK).values(sucursal=suc, producto=producto, stock=0, stock_min=int(mn)))
        return 0, int(mn)
    return (int(r[0]), int(r[1])) if r else None


def _istk(c, suc, insumo, crear=True):
    r = c.execute(select(T_ISTK.c.stock, T_ISTK.c.stock_min)
                  .where(T_ISTK.c.sucursal == suc, T_ISTK.c.insumo == insumo)).first()
    if r is None and crear:
        mn = c.execute(select(T_INS.c.stock_min).where(T_INS.c.nombre == insumo)).scalar() or 0
        c.execute(insert(T_ISTK).values(sucursal=suc, insumo=insumo, stock=0, stock_min=float(mn)))
        return 0.0, float(mn)
    return (float(r[0]), float(r[1])) if r else None


def _mov(c, producto, tipo, delta, motivo, ref, f=None, suc=SUC_DEFECTO):
    f = f or ahora()
    stock = c.execute(select(T_STK.c.stock).where(T_STK.c.sucursal == suc, T_STK.c.producto == producto)).scalar()
    c.execute(insert(T_MOV).values(
        fecha=f.strftime("%Y-%m-%d"), hora=f.strftime("%H:%M:%S"),
        producto=producto, tipo=tipo, cantidad=int(delta),
        stock_resultante=stock, motivo=motivo, referencia=str(ref), sucursal=suc))


# ---------------------------------------------------------------- ventas
def registrar_venta(eng, cab: dict, items: list[dict], uid: str | None = None) -> int:
    """
    cab:   fecha, hora, cliente, modalidad, pago, notas, descuento, sucursal
    items: producto, categoria, cantidad, precio, costo
    Atómica e idempotente (si el uid ya existe, devuelve esa venta). Descuenta de la sucursal indicada.
    """
    if not items:
        raise NegocioError("El carrito está vacío.")
    suc = cab.get("sucursal") or SUC_DEFECTO
    uid = uid or uuid.uuid4().hex

    det = []
    for it in items:
        q = int(it["cantidad"])
        sub = round(q * float(it["precio"]), 2)
        ct = round(q * float(it["costo"]), 2)
        det.append(dict(
            producto=it["producto"], categoria=it.get("categoria", ""),
            cantidad=q, precio=float(it["precio"]), costo=float(it["costo"]),
            subtotal=sub, costo_total=ct, ganancia=round(sub - ct, 2)))
    bruto = round(sum(d["subtotal"] for d in det), 2)
    descuento = round(min(max(float(cab.get("descuento") or 0), 0.0), bruto), 2)
    total = round(bruto - descuento, 2)
    costo = round(sum(d["costo_total"] for d in det), 2)

    with eng.begin() as c:
        previa = c.execute(select(T_VENTAS.c.id).where(T_VENTAS.c.uid == uid)).scalar()
        if previa:
            return int(previa)

        res = c.execute(insert(T_VENTAS).values(
            uid=uid, fecha=cab["fecha"], hora=cab["hora"],
            cliente=cab.get("cliente") or "Mostrador",
            modalidad=cab.get("modalidad", ""), pago=cab.get("pago", ""),
            notas=cab.get("notas", ""), subtotal=bruto, descuento=descuento,
            total=total, costo=costo, ganancia=round(total - costo, 2), estado="Completada",
            sucursal=suc))
        vid = int(res.inserted_primary_key[0])

        f = datetime.strptime(f"{cab['fecha']} {cab['hora']}", "%Y-%m-%d %H:%M:%S")
        for d in det:
            usa = c.execute(select(T_PROD.c.usa_receta).where(T_PROD.c.nombre == d["producto"])).scalar()
            if usa:
                receta = c.execute(select(T_REC.c.insumo, T_REC.c.cantidad)
                                   .where(T_REC.c.producto == d["producto"])).all()
                if not receta:
                    raise NegocioError(f"«{d['producto']}» no tiene receta configurada.")
                for insumo, cant in receta:
                    need = round(float(cant) * d["cantidad"], 6)
                    r = c.execute(update(T_ISTK)
                                  .where(T_ISTK.c.sucursal == suc, T_ISTK.c.insumo == insumo,
                                         T_ISTK.c.stock >= need - 1e-9)
                                  .values(stock=T_ISTK.c.stock - need))
                    if r.rowcount != 1:
                        raise NegocioError(f"Falta «{insumo}» en {suc} para preparar «{d['producto']}».")
                    _mov_ins(c, insumo, "Consumo", -need, f"Venta #{vid} · {d['producto']}", f"V{vid}", f, suc)
            else:
                r = c.execute(update(T_STK)
                              .where(T_STK.c.sucursal == suc, T_STK.c.producto == d["producto"],
                                     T_STK.c.stock >= d["cantidad"])
                              .values(stock=T_STK.c.stock - d["cantidad"]))
                if r.rowcount != 1:
                    raise NegocioError(f"Stock insuficiente de «{d['producto']}» en {suc}.")
                _mov(c, d["producto"], "Venta", -d["cantidad"], f"Venta #{vid}", f"V{vid}", f, suc)
            c.execute(insert(T_DET).values(venta_id=vid, **d))
    return vid


def anular_venta(eng, venta_id: int, motivo: str):
    if not motivo.strip():
        raise NegocioError("Escribe el motivo de la anulación.")
    with eng.begin() as c:
        v = c.execute(select(T_VENTAS).where(T_VENTAS.c.id == venta_id)).mappings().first()
        if not v:
            raise NegocioError("La venta no existe.")
        if v["estado"] != "Completada":
            raise NegocioError("Esa venta ya estaba anulada.")
        suc = v["sucursal"] or SUC_DEFECTO
        for d in c.execute(select(T_DET).where(T_DET.c.venta_id == venta_id)).mappings().all():
            usa = c.execute(select(T_PROD.c.usa_receta).where(T_PROD.c.nombre == d["producto"])).scalar()
            if usa:
                continue                                     # sus insumos se devuelven abajo
            _stk(c, suc, d["producto"])
            c.execute(update(T_STK).where(T_STK.c.sucursal == suc, T_STK.c.producto == d["producto"])
                      .values(stock=T_STK.c.stock + d["cantidad"]))
            _mov(c, d["producto"], "Anulación", d["cantidad"],
                 f"Anulación venta #{venta_id}: {motivo.strip()}", f"V{venta_id}", None, suc)
        for m in c.execute(select(T_MINS).where(T_MINS.c.referencia == f"V{venta_id}",
                                                T_MINS.c.tipo == "Consumo")).mappings().all():
            _istk(c, suc, m["insumo"])
            c.execute(update(T_ISTK).where(T_ISTK.c.sucursal == suc, T_ISTK.c.insumo == m["insumo"])
                      .values(stock=T_ISTK.c.stock - m["cantidad"]))   # cantidad es negativa: suma
            _mov_ins(c, m["insumo"], "Anulación", -m["cantidad"],
                     f"Anulación venta #{venta_id}: {motivo.strip()}", f"V{venta_id}", None, suc)
        c.execute(update(T_VENTAS).where(T_VENTAS.c.id == venta_id).values(
            estado="Anulada", motivo_anulacion=motivo.strip(),
            anulada_en=ahora().strftime("%Y-%m-%d %H:%M:%S")))


# ---------------------------------------------------------------- inventario
def mover_stock(eng, producto: str, tipo: str, valor: int, motivo: str = "",
                costo_total: float | None = None, suc: str = SUC_DEFECTO):
    """
    tipo 'Entrada' -> suma `valor`   ·   'Merma' -> resta `valor`
    tipo 'Ajuste'  -> deja el stock exactamente en `valor` (conteo físico)
    """
    valor = int(valor)
    with eng.begin() as c:
        fila = c.execute(select(T_PROD.c.costo, T_PROD.c.usa_receta)
                         .where(T_PROD.c.nombre == producto)).first()
        if fila is None:
            raise NegocioError("El producto no existe.")
        costo_actual, usa = fila
        if usa:
            raise NegocioError("Este producto se prepara con receta: repón sus insumos, no el producto.")
        actual, _ = _stk(c, suc, producto)
        if tipo == "Entrada":
            delta = valor
        elif tipo == "Merma":
            delta = -valor
        elif tipo == "Ajuste":
            delta = valor - actual
        else:
            raise NegocioError("Tipo de movimiento no válido.")
        if actual + delta < 0:
            raise NegocioError(f"No hay stock suficiente (disponible: {actual}).")
        if delta == 0:
            raise NegocioError("El movimiento no cambia el stock.")
        nuevo_costo = costo_actual
        if tipo == "Entrada" and costo_total and float(costo_total) > 0 and delta > 0:
            total_todas = int(c.execute(select(func.coalesce(func.sum(T_STK.c.stock), 0))
                                        .where(T_STK.c.producto == producto)).scalar() or 0)
            base = max(total_todas, 0)
            nuevo_costo = round((base * float(costo_actual or 0) + float(costo_total)) / (base + delta), 4)
            c.execute(update(T_PROD).where(T_PROD.c.nombre == producto).values(costo=nuevo_costo))
        c.execute(update(T_STK).where(T_STK.c.sucursal == suc, T_STK.c.producto == producto)
                  .values(stock=T_STK.c.stock + delta))
        _mov(c, producto, tipo, delta, motivo or tipo, "", None, suc)


def crear_producto(eng, nombre, categoria, precio, costo, stock, stock_min, suc: str = SUC_DEFECTO):
    nombre = nombre.strip()
    if not nombre:
        raise NegocioError("Escribe el nombre del producto.")
    with eng.begin() as c:
        if c.execute(select(T_PROD.c.nombre).where(T_PROD.c.nombre == nombre)).first():
            raise NegocioError("Ya existe un producto con ese nombre.")
        c.execute(insert(T_PROD).values(
            nombre=nombre, categoria=categoria, precio=float(precio),
            costo=float(costo), stock=0, stock_min=int(stock_min), activo=True))
        c.execute(insert(T_STK).values(sucursal=suc, producto=nombre, stock=int(stock), stock_min=int(stock_min)))
        if int(stock) > 0:
            _mov(c, nombre, "Inicial", int(stock), "Stock inicial", "", None, suc)


def editar_producto(eng, nombre, categoria, precio, costo, stock_min, activo, suc: str = SUC_DEFECTO):
    with eng.begin() as c:
        c.execute(update(T_PROD).where(T_PROD.c.nombre == nombre).values(
            categoria=categoria, precio=float(precio), costo=float(costo), activo=bool(activo)))
        if suc != TODAS:
            _stk(c, suc, nombre)
            c.execute(update(T_STK).where(T_STK.c.sucursal == suc, T_STK.c.producto == nombre)
                      .values(stock_min=int(stock_min)))


# ---------------------------------------------------------------- gastos
def registrar_gasto(eng, fecha, concepto, categoria, monto, notas="", pago="Efectivo", suc: str = SUC_DEFECTO):
    if not concepto.strip():
        raise NegocioError("Escribe el concepto del gasto.")
    if float(monto) <= 0:
        raise NegocioError("El monto debe ser mayor a cero.")
    with eng.begin() as c:
        c.execute(insert(T_GAS).values(
            fecha=str(fecha), concepto=concepto.strip(), categoria=categoria,
            monto=float(monto), notas=notas, pago=pago, hora=ahora().strftime("%H:%M:%S"), sucursal=suc))


def eliminar_gasto(eng, gasto_id: int):
    with eng.begin() as c:
        c.execute(delete(T_GAS).where(T_GAS.c.id == int(gasto_id)))


# ---------------------------------------------------------------- cola sin conexión
def leer_pendientes() -> list[dict]:
    try:
        return json.loads(PEND_FILE.read_text())
    except Exception:
        return []


def guardar_pendientes(lista: list[dict]):
    tmp = PEND_FILE.with_suffix(".tmp")
    tmp.write_text(json.dumps(lista, ensure_ascii=False, indent=1))
    tmp.replace(PEND_FILE)


def encolar_venta(cab, items, uid):
    lista = leer_pendientes()
    if not any(p["uid"] == uid for p in lista):
        lista.append(dict(uid=uid, cab=cab, items=items, error=""))
        guardar_pendientes(lista)


def sincronizar_pendientes(eng) -> tuple[int, int]:
    """Devuelve (sincronizadas, con_conflicto). Se detiene si no hay conexión."""
    lista = leer_pendientes()
    if not lista:
        return 0, 0
    ok, resto = 0, []
    sin_red = False
    for p in lista:
        if sin_red:
            resto.append(p)
            continue
        try:
            registrar_venta(eng, p["cab"], p["items"], p["uid"])
            ok += 1
        except NegocioError as e:
            p["error"] = str(e)
            resto.append(p)
        except ERRORES_CONEXION:
            sin_red = True
            resto.append(p)
    guardar_pendientes(resto)
    return ok, sum(1 for p in resto if p.get("error"))


# ---------------------------------------------------------------- reducción de stock
def calcular_reduccion(prod: pd.DataFrame, mov: pd.DataFrame, d1: str, d2: str) -> pd.DataFrame:
    """Stock al inicio y cierre del periodo, entradas, ventas, mermas y % de reducción."""
    filas = []
    for _, p in prod.iterrows():
        m = mov[mov.producto == p.nombre] if not mov.empty else mov
        if m.empty:
            posterior = periodo = m
        else:
            posterior = m[m.fecha >= d1]
            periodo = m[(m.fecha >= d1) & (m.fecha <= d2)]
        stock_ini = int(p.stock - (posterior.cantidad.sum() if len(posterior) else 0))
        entradas = int(periodo[periodo.tipo.isin(["Entrada", "Inicial", "Traspaso entrada"])].cantidad.sum()) if len(periodo) else 0
        ventas = int(-periodo[periodo.tipo.isin(["Venta", "Anulación"])].cantidad.sum()) if len(periodo) else 0
        mermas = int(-periodo[periodo.tipo.isin(["Merma", "Ajuste", "Traspaso salida"])].cantidad.sum()) if len(periodo) else 0
        base = stock_ini + entradas
        reduccion = ventas + mermas
        if p.stock <= 0:
            estado = "Agotado"
        elif p.stock <= p.stock_min:
            estado = "Stock bajo"
        else:
            estado = "OK"
        filas.append(dict(
            producto=p.nombre, categoria=p.categoria, stock_inicio=stock_ini,
            entradas=entradas, ventas=ventas, mermas=mermas,
            stock_cierre=stock_ini + entradas - ventas - mermas,
            reduccion=reduccion,
            pct_reduccion=(reduccion / base) if base > 0 else 0.0,
            stock_actual=int(p.stock), stock_min=int(p.stock_min),
            estado=estado, costo=float(p.costo), precio=float(p.precio),
            valor_costo=float(p.stock * p.costo)))
    return pd.DataFrame(filas)


# ---------------------------------------------------------------- migración desde tu Excel anterior
def importar_excel_antiguo(eng, archivo, suc: str = SUC_DEFECTO) -> dict:
    """Importa frappes_database.xlsx (hojas Inventario y Ventas) del sistema anterior."""
    xls = pd.ExcelFile(archivo)
    res = dict(productos=0, ventas=0, omitidas=0)

    with eng.begin() as c:
        if "Inventario" in xls.sheet_names:
            df = pd.read_excel(xls, "Inventario").fillna(0)
            for _, r in df.iterrows():
                nombre = str(r.get("Producto", "")).strip()
                if not nombre or nombre.lower() == "nan":
                    continue
                stock = int(float(r.get("Stock", 0)))
                if c.execute(select(T_PROD.c.nombre).where(T_PROD.c.nombre == nombre)).first():
                    c.execute(update(T_PROD).where(T_PROD.c.nombre == nombre).values(
                        categoria=str(r.get("Categoria", "Frappés")),
                        precio=float(r.get("Precio", 0)), costo=float(r.get("Costo", 0))))
                    _stk(c, suc, nombre)
                    c.execute(update(T_STK).where(T_STK.c.sucursal == suc, T_STK.c.producto == nombre)
                              .values(stock=stock))
                else:
                    c.execute(insert(T_PROD).values(
                        nombre=nombre, categoria=str(r.get("Categoria", "Frappés")),
                        precio=float(r.get("Precio", 0)), costo=float(r.get("Costo", 0)),
                        stock=0, stock_min=5, activo=True))
                    c.execute(insert(T_STK).values(sucursal=suc, producto=nombre, stock=stock, stock_min=5))
                    if stock:
                        _mov(c, nombre, "Inicial", stock, "Importado del Excel anterior", "", None, suc)
                res["productos"] += 1

        if "Ventas" in xls.sheet_names:
            df = pd.read_excel(xls, "Ventas")
            for _, r in df.iterrows():
                try:
                    uid = f"import-{int(r['ID'])}"
                    if c.execute(select(T_VENTAS.c.id).where(T_VENTAS.c.uid == uid)).first():
                        res["omitidas"] += 1
                        continue
                    raw = r.get("Detalles_JSON", "[]")
                    detalles = json.loads(raw if isinstance(raw, str) else "[]")
                    vid = c.execute(insert(T_VENTAS).values(
                        uid=uid, fecha=str(r["Fecha"])[:10], hora=str(r["Hora"]),
                        cliente=str(r["Cliente"]), modalidad=str(r["Modalidad"]),
                        pago=str(r["Metodo_Pago"]), notas=str(r.get("Notas", "")),
                        subtotal=float(r["Total_Venta"]), descuento=0.0,
                        total=float(r["Total_Venta"]), costo=float(r["Costo_Total"]),
                        ganancia=float(r["Ganancia_Neta"]), estado=str(r["Estado"]), sucursal=suc,
                    )).inserted_primary_key[0]
                    for d in detalles:
                        c.execute(insert(T_DET).values(
                            venta_id=vid, producto=d["producto"],
                            categoria=d.get("categoria", ""), cantidad=int(d["cantidad"]),
                            precio=float(d["precio"]), costo=float(d["costo"]),
                            subtotal=float(d["subtotal"]),
                            costo_total=float(d["costo_total"]),
                            ganancia=float(d["ganancia_item"])))
                    res["ventas"] += 1
                except (ValueError, TypeError, KeyError, json.JSONDecodeError):
                    res["omitidas"] += 1
    return res


# ---------------------------------------------------------------- caja (apertura, arqueo y cierre)
def caja_abierta(eng, suc: str = SUC_DEFECTO):
    with eng.connect() as c:
        r = c.execute(select(T_CAJA).where(T_CAJA.c.estado == "Abierta", T_CAJA.c.sucursal == suc)
                      .order_by(T_CAJA.c.id.desc())).mappings().first()
    return dict(r) if r else None


def abrir_caja(eng, apertura: float, notas: str = "", suc: str = SUC_DEFECTO):
    if float(apertura) < 0:
        raise NegocioError("El fondo inicial no puede ser negativo.")
    with eng.begin() as c:
        if c.execute(select(T_CAJA.c.id).where(T_CAJA.c.estado == "Abierta", T_CAJA.c.sucursal == suc)).first():
            raise NegocioError("Ya hay una caja abierta en esta sucursal.")
        c.execute(insert(T_CAJA).values(
            abierta_en=ahora().strftime("%Y-%m-%d %H:%M:%S"), apertura=float(apertura),
            estado="Abierta", notas=notas, sucursal=suc))


def resumen_caja(eng, caja: dict) -> dict:
    desde = caja["abierta_en"]
    d0 = desde[:10]
    suc = caja.get("sucursal") or SUC_DEFECTO
    with eng.connect() as c:
        v = pd.read_sql(select(T_VENTAS).where(T_VENTAS.c.fecha >= d0, T_VENTAS.c.estado == "Completada",
                                               T_VENTAS.c.sucursal == suc), c)
        g = pd.read_sql(select(T_GAS).where(T_GAS.c.fecha >= d0, T_GAS.c.sucursal == suc), c)
    if not v.empty:
        v = v[(v.fecha + " " + v.hora) >= desde]
    if not g.empty:
        g = g[(g.fecha + " " + g.hora.fillna("")) >= desde]
    suma = lambda df, col: float(df[col].sum()) if len(df) else 0.0
    ef = suma(v[v.pago == "Efectivo"], "total") if len(v) else 0.0
    qr = suma(v[v.pago == "QR / Transferencia"], "total") if len(v) else 0.0
    tj = suma(v[v.pago == "Tarjeta"], "total") if len(v) else 0.0
    gas_ef = suma(g[g.pago.fillna("Efectivo") == "Efectivo"], "monto") if len(g) else 0.0
    apertura = float(caja["apertura"])
    return dict(pedidos=len(v), ventas_total=suma(v, "total"), ventas_efectivo=ef, ventas_qr=qr,
                ventas_tarjeta=tj, gastos_efectivo=gas_ef, apertura=apertura,
                esperado=round(apertura + ef - gas_ef, 2), ventas=v)


def cerrar_caja(eng, caja_id: int, contado: float, notas: str = "") -> dict:
    with eng.connect() as c:
        row = c.execute(select(T_CAJA).where(T_CAJA.c.id == caja_id, T_CAJA.c.estado == "Abierta")).mappings().first()
    if not row:
        raise NegocioError("Esa caja ya no está abierta.")
    caja = dict(row)
    r = resumen_caja(eng, caja)
    contado = round(float(contado), 2)
    dif = round(contado - r["esperado"], 2)
    with eng.begin() as c:
        c.execute(update(T_CAJA).where(T_CAJA.c.id == caja_id).values(
            cerrada_en=ahora().strftime("%Y-%m-%d %H:%M:%S"), pedidos=r["pedidos"],
            ventas_total=r["ventas_total"], ventas_efectivo=r["ventas_efectivo"],
            ventas_qr=r["ventas_qr"], ventas_tarjeta=r["ventas_tarjeta"],
            gastos_efectivo=r["gastos_efectivo"], esperado=r["esperado"],
            contado=contado, diferencia=dif, estado="Cerrada",
            notas=((caja.get("notas") or "") + (" | " if caja.get("notas") and notas else "") + notas)))
    r["contado"], r["diferencia"] = contado, dif
    return r


# ---------------------------------------------------------------- cobertura y reposición
def calcular_cobertura(prod: pd.DataFrame, mov: pd.DataFrame, hasta: str,
                       dias: int = 30, objetivo: int = 14) -> pd.DataFrame:
    """Ritmo de venta, días que dura el stock y cuánto comprar para cubrir `objetivo` días."""
    h = datetime.strptime(hasta, "%Y-%m-%d").date()
    ini = (h - timedelta(days=dias - 1)).strftime("%Y-%m-%d")
    filas = []
    for _, p in prod.iterrows():
        m = mov[(mov.producto == p.nombre) & (mov.fecha >= ini) & (mov.fecha <= hasta)
                & (mov.tipo.isin(["Venta", "Anulación"]))] if not mov.empty else mov
        vendido = int(-m.cantidad.sum()) if len(m) else 0
        tasa = vendido / dias
        cobertura = (p.stock / tasa) if tasa > 0 else None
        sugerido = max(0, math.ceil(tasa * objetivo - p.stock - 1e-9))
        if p.stock <= 0:
            prio = "Urgente"
        elif p.stock <= p.stock_min or (cobertura is not None and cobertura <= 3):
            prio = "Alta"
        elif sugerido > 0:
            prio = "Media"
        else:
            prio = "OK"
        filas.append(dict(producto=p.nombre, categoria=p.categoria, stock=int(p.stock),
                          stock_min=int(p.stock_min), vendido=vendido, por_dia=tasa,
                          cobertura=cobertura, sugerido=int(sugerido), costo=float(p.costo),
                          inversion=float(sugerido * p.costo), prioridad=prio))
    return pd.DataFrame(filas)


# ---------------------------------------------------------------- insumos y recetas
def _mov_ins(c, insumo, tipo, delta, motivo, ref, f=None, suc=SUC_DEFECTO):
    f = f or ahora()
    stock = c.execute(select(T_ISTK.c.stock).where(T_ISTK.c.sucursal == suc, T_ISTK.c.insumo == insumo)).scalar()
    c.execute(insert(T_MINS).values(
        fecha=f.strftime("%Y-%m-%d"), hora=f.strftime("%H:%M:%S"), insumo=insumo, tipo=tipo,
        cantidad=float(delta), stock_resultante=round(float(stock or 0), 4), motivo=motivo,
        referencia=str(ref), sucursal=suc))


def _recalcular_costo_receta(c, producto):
    filas = c.execute(select(T_REC.c.cantidad, T_INS.c.costo)
                      .join(T_INS, T_INS.c.nombre == T_REC.c.insumo)
                      .where(T_REC.c.producto == producto)).all()
    total = round(sum(float(q) * float(k) for q, k in filas), 4)
    c.execute(update(T_PROD).where(T_PROD.c.nombre == producto).values(costo=total))
    return total


def _recalcular_recetas_de(c, insumo):
    for (p,) in c.execute(select(T_REC.c.producto).where(T_REC.c.insumo == insumo).distinct()).all():
        _recalcular_costo_receta(c, p)


def crear_insumo(eng, nombre, unidad, stock, stock_min, costo_unitario, suc: str = SUC_DEFECTO):
    nombre = nombre.strip()
    if not nombre:
        raise NegocioError("Escribe el nombre del insumo.")
    if unidad not in UNIDADES_INSUMO:
        raise NegocioError("Unidad no válida.")
    with eng.begin() as c:
        if c.execute(select(T_INS.c.nombre).where(T_INS.c.nombre == nombre)).first():
            raise NegocioError("Ya existe un insumo con ese nombre.")
        c.execute(insert(T_INS).values(nombre=nombre, unidad=unidad, stock=0, stock_min=float(stock_min),
                                       costo=float(costo_unitario), activo=True))
        c.execute(insert(T_ISTK).values(sucursal=suc, insumo=nombre, stock=float(stock), stock_min=float(stock_min)))
        if float(stock) > 0:
            _mov_ins(c, nombre, "Inicial", float(stock), "Stock inicial", "", None, suc)


def editar_insumo(eng, nombre, unidad, stock_min, costo_unitario, activo, suc: str = SUC_DEFECTO):
    with eng.begin() as c:
        c.execute(update(T_INS).where(T_INS.c.nombre == nombre).values(
            unidad=unidad, costo=float(costo_unitario), activo=bool(activo)))
        if suc != TODAS:
            _istk(c, suc, nombre)
            c.execute(update(T_ISTK).where(T_ISTK.c.sucursal == suc, T_ISTK.c.insumo == nombre)
                      .values(stock_min=float(stock_min)))
        _recalcular_recetas_de(c, nombre)


def mover_insumo(eng, insumo, tipo, valor, motivo="", costo_total=None, suc: str = SUC_DEFECTO):
    """Entrada (con costo promedio ponderado opcional), Merma o Ajuste (conteo físico)."""
    valor = float(valor)
    with eng.begin() as c:
        fila = c.execute(select(T_INS.c.costo).where(T_INS.c.nombre == insumo)).first()
        if fila is None:
            raise NegocioError("El insumo no existe.")
        costo_actual = float(fila[0])
        actual, _ = _istk(c, suc, insumo)
        if tipo == "Entrada":
            delta = valor
        elif tipo == "Merma":
            delta = -valor
        elif tipo == "Ajuste":
            delta = valor - actual
        else:
            raise NegocioError("Tipo de movimiento no válido.")
        if actual + delta < -1e-9:
            raise NegocioError(f"No hay suficiente (disponible: {actual:g}).")
        if abs(delta) < 1e-12:
            raise NegocioError("El movimiento no cambia el stock.")
        nuevo_costo = costo_actual
        if tipo == "Entrada" and costo_total and float(costo_total) > 0:
            total_todas = float(c.execute(select(func.coalesce(func.sum(T_ISTK.c.stock), 0.0))
                                          .where(T_ISTK.c.insumo == insumo)).scalar() or 0.0)
            base = max(total_todas, 0.0)
            nuevo_costo = round((base * costo_actual + float(costo_total)) / (base + delta), 6)
            c.execute(update(T_INS).where(T_INS.c.nombre == insumo).values(costo=nuevo_costo))
        c.execute(update(T_ISTK).where(T_ISTK.c.sucursal == suc, T_ISTK.c.insumo == insumo)
                  .values(stock=round(actual + delta, 6)))
        _mov_ins(c, insumo, tipo, delta, motivo or tipo, "", None, suc)
        if nuevo_costo != costo_actual:
            _recalcular_recetas_de(c, insumo)


def guardar_receta(eng, producto: str, items: list[tuple[str, float]]) -> float:
    """Reemplaza la receta del producto. Devuelve el costo calculado por porción."""
    limpio = {}
    for insumo, cant in items:
        if insumo and float(cant) > 0:
            limpio[insumo] = limpio.get(insumo, 0.0) + float(cant)
    if not limpio:
        raise NegocioError("Agrega al menos un insumo con cantidad mayor a cero.")
    with eng.begin() as c:
        if not c.execute(select(T_PROD.c.nombre).where(T_PROD.c.nombre == producto)).first():
            raise NegocioError("El producto no existe.")
        existentes = {r[0] for r in c.execute(select(T_INS.c.nombre))}
        faltan = [i for i in limpio if i not in existentes]
        if faltan:
            raise NegocioError(f"Insumo(s) inexistente(s): {', '.join(faltan)}")
        c.execute(delete(T_REC).where(T_REC.c.producto == producto))
        for insumo, cant in limpio.items():
            c.execute(insert(T_REC).values(producto=producto, insumo=insumo, cantidad=cant))
        c.execute(update(T_PROD).where(T_PROD.c.nombre == producto).values(usa_receta=True))
        return _recalcular_costo_receta(c, producto)


def quitar_receta(eng, producto: str):
    with eng.begin() as c:
        c.execute(delete(T_REC).where(T_REC.c.producto == producto))
        c.execute(update(T_PROD).where(T_PROD.c.nombre == producto).values(usa_receta=False))


def calcular_porciones(prod: pd.DataFrame, ins: pd.DataFrame, rec: pd.DataFrame) -> dict:
    """Cuántas porciones se pueden preparar hoy de cada producto con receta."""
    out = {}
    if prod.empty or rec.empty or ins.empty:
        return out
    stock = ins.set_index("nombre").stock.to_dict()
    for nombre, g in rec.groupby("producto"):
        out[nombre] = int(min((stock.get(r.insumo, 0.0) + 1e-9) // r.cantidad for r in g.itertuples()))
    return out


def calcular_cobertura_insumos(ins: pd.DataFrame, mins: pd.DataFrame, hasta: str,
                               dias: int = 30, objetivo: int = 14) -> pd.DataFrame:
    h = datetime.strptime(hasta, "%Y-%m-%d").date()
    ini = (h - timedelta(days=dias - 1)).strftime("%Y-%m-%d")
    filas = []
    for _, p in ins.iterrows():
        m = mins[(mins.insumo == p.nombre) & (mins.fecha >= ini) & (mins.fecha <= hasta)
                 & (mins.tipo.isin(["Consumo", "Anulación"]))] if not mins.empty else mins
        consumo = float(-m.cantidad.sum()) if len(m) else 0.0
        tasa = consumo / dias
        cobertura = (p.stock / tasa) if tasa > 0 else None
        sugerido = max(0, math.ceil(tasa * objetivo - p.stock - 1e-9))
        if p.stock <= 0:
            prio = "Urgente"
        elif p.stock <= p.stock_min or (cobertura is not None and cobertura <= 3):
            prio = "Alta"
        elif sugerido > 0:
            prio = "Media"
        else:
            prio = "OK"
        filas.append(dict(insumo=p.nombre, unidad=p.unidad, stock=float(p.stock), stock_min=float(p.stock_min),
                          consumo=consumo, por_dia=tasa, cobertura=cobertura, sugerido=float(sugerido),
                          costo=float(p.costo), inversion=float(sugerido * p.costo), prioridad=prio))
    return pd.DataFrame(filas)


# ---------------------------------------------------------------- auditoría (bitácora)
def evento(eng, usuario: str, accion: str, detalle: str = "", suc: str = SUC_DEFECTO):
    """Registra quién hizo qué. Nunca debe romper la operación principal."""
    try:
        with eng.begin() as c:
            c.execute(insert(T_AUD).values(momento=ahora().strftime("%Y-%m-%d %H:%M:%S"),
                                           usuario=usuario, accion=accion, detalle=detalle[:2000], sucursal=suc))
    except Exception:  # noqa: BLE001
        pass




# ---------------------------------------------------------------- sucursales
def _hash_pin(nombre: str, pin: str) -> str:
    return hashlib.sha256(f"frappes|{nombre}|{pin}".encode()).hexdigest()


def listar_sucursales(eng, solo_activas: bool = True) -> pd.DataFrame:
    q = select(T_SUC.c.nombre, T_SUC.c.direccion, T_SUC.c.telefono, T_SUC.c.activa, T_SUC.c.creada,
               (T_SUC.c.pin_hash != "").label("tiene_pin"))
    if solo_activas:
        q = q.where(T_SUC.c.activa.is_(True))
    with eng.connect() as c:
        return pd.read_sql(q.order_by(T_SUC.c.nombre), c)


def sucursal_por_pin(eng, pin: str):
    """Nombre de la sucursal cuyo cajero usa ese PIN (o None)."""
    if not pin:
        return None
    with eng.connect() as c:
        for nombre, h in c.execute(select(T_SUC.c.nombre, T_SUC.c.pin_hash)
                                   .where(T_SUC.c.activa.is_(True), T_SUC.c.pin_hash != "")).all():
            if h and h == _hash_pin(nombre, pin):
                return nombre
    return None


def crear_sucursal(eng, nombre: str, direccion: str = "", telefono: str = "", pin: str = ""):
    nombre = nombre.strip()
    if not nombre or nombre == TODAS:
        raise NegocioError("Escribe un nombre válido para la sucursal.")
    if len(nombre) > 60:
        raise NegocioError("El nombre es demasiado largo (máximo 60 caracteres).")
    pin = (pin or "").strip()
    if pin and len(pin) < 4:
        raise NegocioError("El PIN del cajero debe tener al menos 4 caracteres.")
    if pin and sucursal_por_pin(eng, pin):
        raise NegocioError("Ese PIN ya lo usa otra sucursal. Elige uno distinto.")
    with eng.begin() as c:
        existentes = [r[0].lower() for r in c.execute(select(T_SUC.c.nombre)).all()]
        if nombre.lower() in existentes:
            raise NegocioError("Ya existe una sucursal con ese nombre.")
        c.execute(insert(T_SUC).values(nombre=nombre, direccion=direccion.strip(), telefono=telefono.strip(),
                                       activa=True, pin_hash=_hash_pin(nombre, pin) if pin else "",
                                       creada=ahora().strftime("%Y-%m-%d %H:%M:%S")))


def editar_sucursal(eng, nombre: str, direccion: str, telefono: str, activa: bool, pin: str | None = None):
    valores = dict(direccion=direccion.strip(), telefono=telefono.strip(), activa=bool(activa))
    if pin:
        pin = pin.strip()
        if len(pin) < 4:
            raise NegocioError("El PIN del cajero debe tener al menos 4 caracteres.")
        otra = sucursal_por_pin(eng, pin)
        if otra and otra != nombre:
            raise NegocioError("Ese PIN ya lo usa otra sucursal. Elige uno distinto.")
        valores["pin_hash"] = _hash_pin(nombre, pin)
    with eng.begin() as c:
        if not bool(activa) and c.execute(select(func.count()).select_from(T_SUC).where(
                T_SUC.c.activa.is_(True), T_SUC.c.nombre != nombre)).scalar() == 0:
            raise NegocioError("Debe quedar al menos una sucursal activa.")
        c.execute(update(T_SUC).where(T_SUC.c.nombre == nombre).values(**valores))


# ---------------------------------------------------------------- traspasos entre sucursales
def traspasar(eng, tipo: str, item: str, cantidad: float, origen: str, destino: str,
              nota: str = "", usuario: str = ""):
    """Mueve stock de una sucursal a otra, de forma atómica, con kardex en ambas."""
    cantidad = float(cantidad)
    if origen == destino:
        raise NegocioError("El origen y el destino deben ser distintos.")
    if cantidad <= 0:
        raise NegocioError("La cantidad debe ser mayor a cero.")
    f = ahora()
    with eng.begin() as c:
        activas = {r[0] for r in c.execute(select(T_SUC.c.nombre).where(T_SUC.c.activa.is_(True)))}
        if origen not in activas or destino not in activas:
            raise NegocioError("Elige sucursales activas.")
        if tipo == "producto":
            usa = c.execute(select(T_PROD.c.usa_receta).where(T_PROD.c.nombre == item)).scalar()
            if usa is None:
                raise NegocioError("El producto no existe.")
            if usa:
                raise NegocioError("Ese producto se prepara con receta: traspasa sus insumos.")
            q = int(cantidad)
            if q != cantidad:
                raise NegocioError("Los productos se traspasan en unidades enteras.")
            disp, _ = _stk(c, origen, item)
            if disp < q:
                raise NegocioError(f"En {origen} solo hay {disp} unidad(es).")
            _stk(c, destino, item)
            c.execute(update(T_STK).where(T_STK.c.sucursal == origen, T_STK.c.producto == item)
                      .values(stock=T_STK.c.stock - q))
            c.execute(update(T_STK).where(T_STK.c.sucursal == destino, T_STK.c.producto == item)
                      .values(stock=T_STK.c.stock + q))
            _mov(c, item, "Traspaso salida", -q, f"Hacia {destino}. {nota}".strip(), "TR", f, origen)
            _mov(c, item, "Traspaso entrada", q, f"Desde {origen}. {nota}".strip(), "TR", f, destino)
        elif tipo == "insumo":
            if c.execute(select(T_INS.c.nombre).where(T_INS.c.nombre == item)).first() is None:
                raise NegocioError("El insumo no existe.")
            disp, _ = _istk(c, origen, item)
            if disp + 1e-9 < cantidad:
                raise NegocioError(f"En {origen} solo hay {disp:g}.")
            _istk(c, destino, item)
            c.execute(update(T_ISTK).where(T_ISTK.c.sucursal == origen, T_ISTK.c.insumo == item)
                      .values(stock=T_ISTK.c.stock - cantidad))
            c.execute(update(T_ISTK).where(T_ISTK.c.sucursal == destino, T_ISTK.c.insumo == item)
                      .values(stock=T_ISTK.c.stock + cantidad))
            _mov_ins(c, item, "Traspaso salida", -cantidad, f"Hacia {destino}. {nota}".strip(), "TR", f, origen)
            _mov_ins(c, item, "Traspaso entrada", cantidad, f"Desde {origen}. {nota}".strip(), "TR", f, destino)
        else:
            raise NegocioError("Tipo de traspaso no válido.")
        c.execute(insert(T_TRASP).values(momento=f.strftime("%Y-%m-%d %H:%M:%S"), origen=origen, destino=destino,
                                         tipo=tipo, item=item, cantidad=cantidad, nota=nota, usuario=usuario))


# ---------------------------------------------------------------- copiar una base a otra (SQLite local -> Supabase)
ORDEN_COPIA = [T_SUC, T_CFG, T_PROD, T_STK, T_INS, T_ISTK, T_REC, T_VENTAS, T_DET, T_MOV, T_MINS,
               T_GAS, T_CAJA, T_AUD, T_TRASP]


def copiar_base(origen, destino, tam_bloque: int = 500) -> dict:
    """Copia TODO el negocio a una base vacía (por ejemplo, de tu PC a Supabase), conservando los números de pedido."""
    crear_esquema(destino)
    with destino.connect() as c:
        for t in (T_VENTAS, T_PROD, T_STK):
            if c.execute(select(func.count()).select_from(t)).scalar():
                raise NegocioError("La base de destino ya tiene datos. Usa una base nueva y vacía.")
    out = {}
    with destino.begin() as cd:
        cd.execute(delete(T_SUC))                              # quita la sucursal automática; vendrá la del origen
    for t in ORDEN_COPIA:
        with origen.connect() as co:
            filas = [dict(r._mapping) for r in co.execute(select(t))]
        with destino.begin() as cd:
            for i in range(0, len(filas), tam_bloque):
                cd.execute(insert(t), filas[i:i + tam_bloque])
        out[t.name] = len(filas)
    if destino.dialect.name == "postgresql":
        with destino.begin() as cd:
            for t in ORDEN_COPIA:
                if "id" in t.c and t.c.id.autoincrement is not False and t.c.id.primary_key:
                    cd.execute(text(
                        f"SELECT setval(pg_get_serial_sequence('{t.name}', 'id'), "
                        f"COALESCE((SELECT MAX(id) FROM {t.name}), 1), (SELECT MAX(id) FROM {t.name}) IS NOT NULL)"))
    return out


def probar_conexion(url: str) -> dict:
    """Prueba una URL de conexión sin guardar nada. Devuelve datos útiles para el asistente."""
    eng, modo = crear_motor(url.strip())
    try:
        with eng.connect() as c:
            version = c.execute(text("select version()")).scalar() if eng.dialect.name == "postgresql" else "SQLite"
        insp = inspect(eng)
        return dict(ok=True, version=str(version)[:60], tiene_tablas=insp.has_table("ventas"), motor=eng.dialect.name)
    except Exception as e:  # noqa: BLE001
        return dict(ok=False, error=str(e).splitlines()[0][:300])
    finally:
        eng.dispose()


def construir_url(host: str, puerto: int | str, usuario: str, clave: str, base: str = "postgres") -> str:
    """Arma la URL escapando caracteres especiales de la contraseña (@, #, /, ?...)."""
    from urllib.parse import quote_plus
    return f"postgresql://{quote_plus(usuario)}:{quote_plus(clave)}@{host.strip()}:{puerto}/{base.strip()}"
