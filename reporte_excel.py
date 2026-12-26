# -*- coding: utf-8 -*-
"""
Reporte Excel de Frappés POS (v2).

Hojas
  Portada               índice con enlaces, KPIs y hallazgos
  Dashboard Ventas      KPIs, meta del período y 6 gráficos
  Resultados            estado de resultados mensual (ingresos, costos, gastos, utilidad neta)
  Mapa de calor         pedidos e ingresos por hora y día de la semana
  Pareto ABC            qué productos sostienen el negocio
  Cuentas               un renglón por pedido (con descuento y utilidad acumulada)
  Detalle               un renglón por producto vendido
  Dashboard Inventario  stock al inicio/cierre, reducción y % de reducción (fechas editables)
  Reposición            ritmo de venta, cobertura y cuánto comprar
  Inventario / Kardex / Gastos / Caja   datos de respaldo

Los totales son fórmulas (SUMIFS / COUNTIFS) sobre las hojas de datos: si corriges
o agregas filas en Excel, los paneles se recalculan.
"""
import io
from datetime import date, datetime, timedelta

import pandas as pd
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name, xl_rowcol_to_cell

from db import CATEGORIAS_GASTO, calcular_cobertura, calcular_cobertura_insumos, calcular_reduccion

CAFE, CAFE_CLARO, CREMA = "#3B2B22", "#6B4E3D", "#FBF6EF"
MATCHA, CARAMELO, FRUTILLA, HIELO, GRIS = "#7FA83A", "#C98A3B", "#C2456B", "#3A9D91", "#8A7F76"
PALETA = [MATCHA, CARAMELO, FRUTILLA, HIELO, CAFE_CLARO, "#9B7EDE", "#E3B23C", "#5B8DEF"]
BORDE = "#E6DCCF"

FMT_BS = '"Bs." #,##0.00;[Red]-"Bs." #,##0.00;"Bs." 0.00'
FMT_INT = "#,##0;[Red]-#,##0;0"
FMT_PCT = "0.0%"
DIAS = ["Lun", "Mar", "Mié", "Jue", "Vie", "Sáb", "Dom"]
DV = "'Dashboard Ventas'"          # nombre citado para fórmulas entre hojas

# columnas de la hoja Cuentas
CU = dict(id="A", fecha="B", hora="C", h="D", cliente="E", mod="F", pago="G", bruto="H",
          desc="I", total="J", costo="K", util="L", estado="M", acum="N", dow="O", notas="P", suc="Q")


def cr(k):
    return f"Cuentas!${CU[k]}:${CU[k]}"


def _fecha(s):
    return datetime.strptime(str(s)[:10], "%Y-%m-%d")


def _dt(d):
    return datetime(d.year, d.month, d.day)


def _sig_mes(d):
    return date(d.year + (d.month == 12), (d.month % 12) + 1, 1)


def _periodos(desde, hasta):
    filas = []
    if (hasta - desde).days <= 62:
        d = desde
        while d <= hasta:
            filas.append((_dt(d), _dt(d), "dd/mm"))
            d += timedelta(days=1)
    else:
        d = date(desde.year, desde.month, 1)
        while d <= hasta:
            nxt = _sig_mes(d)
            filas.append((_dt(max(d, desde)), _dt(min(nxt - timedelta(days=1), hasta)), "mmm yy"))
            d = nxt
    return filas


def _meses(desde, hasta, tope=12):
    out, cur = [], date(desde.year, desde.month, 1)
    while cur <= date(hasta.year, hasta.month, 1):
        out.append(cur)
        cur = _sig_mes(cur)
    return out[-tope:]


def _estado_fmt(wb, ws, r1, c1, r2, c2):
    reglas = [("Agotado", "#F8D7DE", "#9B1C3B"), ("Stock bajo", "#FCE9C7", "#8A5A00"),
              ("OK", "#DCF0C4", "#3C6A0E"), ("Urgente", "#F8D7DE", "#9B1C3B"),
              ("Alta", "#FCE9C7", "#8A5A00"), ("Media", "#FFF3C4", "#7A6200")]
    for texto, fondo, letra in reglas:
        ws.conditional_format(r1, c1, r2, c2, {
            "type": "cell", "criteria": "==", "value": f'"{texto}"',
            "format": wb.add_format({"bg_color": fondo, "font_color": letra, "bold": True})})


def generar_excel(ventas, det, prod, mov, gas, caja, desde: date, hasta: date,
                  negocio: str = "Frappés POS", meta: float = 0.0, dias_cob: int = 14,
                  ins=None, rec=None, mins=None, sucursales=None, alcance="", stock_matriz=None,
                  traspasos=None) -> bytes:
    d1, d2 = desde.strftime("%Y-%m-%d"), hasta.strftime("%Y-%m-%d")
    generado = datetime.now().strftime("%d/%m/%Y %H:%M")

    # ---- preparación de datos
    ins = ins if ins is not None else pd.DataFrame(columns=["nombre", "unidad", "stock", "stock_min", "costo", "activo"])
    rec = rec if rec is not None else pd.DataFrame(columns=["producto", "insumo", "cantidad"])
    mins = mins if mins is not None else pd.DataFrame(columns=["fecha", "insumo", "tipo", "cantidad"])
    sucursales = list(sucursales or [])
    multi = len(sucursales) > 1 and alcance.lower().startswith("todas")
    for _df in (ventas, mov, gas, caja):
        if _df is not None and not _df.empty and "sucursal" not in _df.columns:
            _df["sucursal"] = "Principal"
    prod_all = prod.copy()
    es_receta = prod["usa_receta"].fillna(False).astype(bool) if "usa_receta" in prod.columns else pd.Series(False, index=prod.index)
    prod = prod[~es_receta]                        # los productos con receta se controlan por insumos
    ventas = ventas.copy()
    if not ventas.empty:
        sub = ventas["subtotal"].fillna(0)
        ventas["subtotal"] = sub.where(sub > 0, ventas["total"])
        ventas["descuento"] = ventas["descuento"].fillna(0.0)
        ventas = ventas.sort_values("id").reset_index(drop=True)
    det_v = det.merge(ventas[["id", "fecha", "estado"]], left_on="venta_id", right_on="id",
                      suffixes=("", "_v")) if not det.empty else det
    en_periodo = lambda df: df[(df.fecha >= d1) & (df.fecha <= d2)] if not df.empty else df
    v_ok = en_periodo(ventas[ventas.estado == "Completada"]) if not ventas.empty else ventas
    det_ok = en_periodo(det_v[det_v.estado == "Completada"]) if not det_v.empty else det_v
    gas = gas.copy()
    if not gas.empty:
        gas["pago"] = gas["pago"].fillna("Efectivo")
    gas_p = en_periodo(gas)

    out = io.BytesIO()
    wb = xlsxwriter.Workbook(out, {"in_memory": True, "default_date_format": "dd/mm/yyyy"})
    wb.formats[0].set_font_name("Arial")
    wb.formats[0].set_font_size(10)
    wb.set_properties({"title": f"{negocio} - Reporte", "author": negocio,
                       "comments": "Generado por Frappés POS"})
    _cache = {}

    def F(**kw):
        key = tuple(sorted(kw.items()))
        if key not in _cache:
            base = {"font_name": "Arial", "font_size": 10, "valign": "vcenter"}
            base.update(kw)
            _cache[key] = wb.add_format(base)
        return _cache[key]

    f_head = F(bold=True, font_color="#FFFFFF", bg_color=CAFE, align="center", border=1,
               border_color=CAFE, text_wrap=True)
    cel = dict(border=1, border_color=BORDE)
    f_txt, f_center = F(**cel), F(align="center", **cel)
    f_date = F(num_format="dd/mm/yyyy", align="center", **cel)
    f_int, f_bs, f_pct = F(num_format=FMT_INT, **cel), F(num_format=FMT_BS, **cel), F(num_format=FMT_PCT, **cel)
    f_title = F(bold=True, font_size=22, font_color=CAFE, bg_color=CREMA)
    f_sub = F(italic=True, font_color=GRIS, bg_color=CREMA)
    f_bg = F(bg_color=CREMA)
    f_sec = F(bold=True, font_size=12, font_color=CAFE)
    f_lbl = F(bold=True, font_color=CAFE_CLARO, bg_color=CREMA, align="right")
    f_in_date = F(num_format="dd/mm/yyyy", font_color="#0000FF", bg_color="#FFF8CC", border=1,
                  border_color=CARAMELO, align="center", bold=True)
    f_in_num = F(num_format="#,##0.##", font_color="#0000FF", bg_color="#FFF8CC", border=1,
                 border_color=CARAMELO, align="center", bold=True)
    f_note = F(italic=True, font_color=GRIS, font_size=9)
    f_fixed_date = F(num_format="dd/mm/yyyy", bold=True, align="center", bg_color="#FFFFFF",
                     border=1, border_color=CARAMELO)

    def kpi(ws, row, col, label, formula, value, numfmt, color):
        fl = F(bold=True, font_color="#FFFFFF", bg_color=color, align="center", border=2, border_color=CREMA)
        fv = F(bold=True, font_size=20, font_color=CAFE, bg_color="#FFFFFF", align="center",
               num_format=numfmt, border=2, border_color=CREMA)
        ws.merge_range(row, col, row, col + 3, label, fl)
        ws.merge_range(row + 1, col, row + 1, col + 3, "", fv)
        ws.write_formula(row + 1, col, formula, fv, value)
        ws.set_row(row, 20)
        ws.set_row(row + 1, 38)
        return xl_rowcol_to_cell(row + 1, col, row_abs=True, col_abs=True)

    def lienzo(ws, filas=140, cols=26, ancho=11):
        ws.hide_gridlines(2)
        for r in range(filas):
            ws.set_row(r, None, f_bg)
        ws.set_column(0, cols, ancho, f_bg)

    def titulo(ws, texto, sub, hasta_col=15):
        ws.merge_range(0, 0, 0, hasta_col, texto, f_title)
        ws.set_row(0, 38)
        ws.merge_range(1, 0, 1, hasta_col, sub, f_sub)

    def encabezados(ws, fila, textos, col0=0, alto=30):
        for j, h in enumerate(textos):
            ws.write(fila, col0 + j, h, f_head)
        ws.set_row(fila, alto)

    def estilo(ch, titulo_, w=640, h=300, legend="bottom"):
        ch.set_title({"name": titulo_, "name_font": {"name": "Arial", "size": 12, "color": CAFE}})
        ch.set_size({"width": w, "height": h})
        ch.set_chartarea({"border": {"color": BORDE}, "fill": {"color": "#FFFFFF"}})
        ch.set_plotarea({"fill": {"color": "#FFFFFF"}})
        ch.set_legend({"position": legend, "font": {"name": "Arial", "size": 9}} if legend else {"none": True})

    grid = {"major_gridlines": {"visible": True, "line": {"color": "#EEE5D8"}}}
    S = lambda df, c: float(df[c].sum()) if len(df) else 0.0

    # ------------------------------------------------------------------ hojas (orden de pestañas)
    ws_po = wb.add_worksheet("Portada")
    ws_dv = wb.add_worksheet("Dashboard Ventas")
    ws_su = wb.add_worksheet("Sucursales") if multi else None
    ws_re = wb.add_worksheet("Resultados")
    ws_mc = wb.add_worksheet("Mapa de calor")
    ws_pa = wb.add_worksheet("Pareto ABC")
    ws_cu = wb.add_worksheet("Cuentas")
    ws_de = wb.add_worksheet("Detalle")
    ws_di = wb.add_worksheet("Dashboard Inventario")
    ws_rp = wb.add_worksheet("Reposición")
    ws_is = wb.add_worksheet("Insumos")
    ws_rc = wb.add_worksheet("Recetas")
    ws_in = wb.add_worksheet("Inventario")
    ws_sk = wb.add_worksheet("Stock por sucursal") if multi else None
    ws_ka = wb.add_worksheet("Kardex")
    ws_ga = wb.add_worksheet("Gastos")
    ws_ca = wb.add_worksheet("Caja")
    ws_tr = wb.add_worksheet("Traspasos") if multi else None
    colores = [(ws_po, CAFE), (ws_dv, MATCHA), (ws_re, MATCHA), (ws_mc, MATCHA), (ws_pa, MATCHA),
               (ws_cu, CARAMELO), (ws_de, CARAMELO), (ws_di, HIELO), (ws_rp, HIELO), (ws_is, FRUTILLA), (ws_rc, FRUTILLA), (ws_in, HIELO),
               (ws_ka, HIELO), (ws_ga, FRUTILLA), (ws_ca, FRUTILLA)]
    colores += [(w_, HIELO) for w_ in (ws_su, ws_sk, ws_tr) if w_ is not None]
    for w, c in colores:
        w.set_tab_color(c)
        w.set_landscape()
        w.set_paper(9)
        w.fit_to_pages(1, 0)

    # ================================================================== CUENTAS
    cols = ["ID", "Fecha", "Hora", "Hora (0-23)", "Cliente", "Modalidad", "Método de pago",
            "Subtotal (Bs.)", "Descuento (Bs.)", "Total cobrado (Bs.)", "Costo (Bs.)", "Utilidad (Bs.)",
            "Estado", "Utilidad acumulada (Bs.)", "Día (1=Lun)", "Notas", "Sucursal"]
    encabezados(ws_cu, 0, cols)
    acumulado = 0.0
    for i, v in enumerate(ventas.itertuples(index=False) if not ventas.empty else [], start=1):
        r = i + 1
        ok = v.estado == "Completada"
        util = v.total - v.costo
        acumulado += util if ok else 0
        fecha = _fecha(v.fecha)
        ws_cu.write_number(i, 0, v.id, f_center)
        ws_cu.write_datetime(i, 1, fecha, f_date)
        ws_cu.write(i, 2, v.hora, f_center)
        ws_cu.write_number(i, 3, int(str(v.hora)[:2] or 0), f_center)
        ws_cu.write(i, 4, v.cliente, f_txt)
        ws_cu.write(i, 5, v.modalidad, f_txt)
        ws_cu.write(i, 6, v.pago, f_txt)
        ws_cu.write_number(i, 7, v.subtotal, f_bs)
        ws_cu.write_number(i, 8, v.descuento, f_bs)
        ws_cu.write_formula(i, 9, f"=H{r}-I{r}", f_bs, v.subtotal - v.descuento)
        ws_cu.write_number(i, 10, v.costo, f_bs)
        ws_cu.write_formula(i, 11, f"=J{r}-K{r}", f_bs, util)
        ws_cu.write(i, 12, v.estado, f_center)
        prev = f"N{r-1}+" if i > 1 else ""
        ws_cu.write_formula(i, 13, f'={prev}IF(M{r}="Completada",L{r},0)', f_bs, acumulado)
        ws_cu.write_formula(i, 14, f"=WEEKDAY(B{r},2)", f_center, fecha.isoweekday())
        ws_cu.write(i, 15, v.notas or "", f_txt)
        ws_cu.write(i, 16, getattr(v, "sucursal", "Principal") or "Principal", f_center)
    n_cu = len(ventas)
    for j, w in enumerate([8, 12, 10, 11, 22, 16, 20, 14, 14, 16, 14, 14, 13, 18, 11, 30, 16]):
        ws_cu.set_column(j, j, w)
    ws_cu.freeze_panes(1, 0)
    ws_cu.autofilter(0, 0, max(n_cu, 1), len(cols) - 1)
    ws_cu.conditional_format(1, 0, max(n_cu, 1), len(cols) - 1, {
        "type": "formula", "criteria": '=$M2="Anulada"',
        "format": wb.add_format({"font_color": "#9A9A9A", "font_strikeout": True})})

    # ================================================================== DETALLE
    cols = ["ID Pedido", "Fecha", "Producto", "Categoría", "Cantidad", "Precio unit. (Bs.)",
            "Costo unit. (Bs.)", "Ingreso bruto (Bs.)", "Costo (Bs.)", "Utilidad (Bs.)", "Estado"]
    encabezados(ws_de, 0, cols)
    n_de = 0
    if not det_v.empty:
        for i, d in enumerate(det_v.sort_values(["venta_id", "id"]).itertuples(index=False), start=1):
            r = i + 1
            n_de = i
            ws_de.write_number(i, 0, d.venta_id, f_center)
            ws_de.write_datetime(i, 1, _fecha(d.fecha), f_date)
            ws_de.write(i, 2, d.producto, f_txt)
            ws_de.write(i, 3, d.categoria, f_txt)
            ws_de.write_number(i, 4, d.cantidad, f_int)
            ws_de.write_number(i, 5, d.precio, f_bs)
            ws_de.write_number(i, 6, d.costo, f_bs)
            ws_de.write_formula(i, 7, f"=E{r}*F{r}", f_bs, d.cantidad * d.precio)
            ws_de.write_number(i, 8, d.costo_total, f_bs)        # el costo exacto guardado en la venta (no se recalcula)
            ws_de.write_formula(i, 9, f"=H{r}-I{r}", f_bs, d.subtotal - d.costo_total)
            ws_de.write(i, 10, d.estado, f_center)
    for j, w in enumerate([10, 12, 28, 14, 10, 16, 16, 18, 14, 14, 13]):
        ws_de.set_column(j, j, w)
    ws_de.freeze_panes(1, 0)
    ws_de.autofilter(0, 0, max(n_de, 1), len(cols) - 1)
    ws_de.conditional_format(1, 0, max(n_de, 1), len(cols) - 1, {
        "type": "formula", "criteria": '=$K2="Anulada"',
        "format": wb.add_format({"font_color": "#9A9A9A", "font_strikeout": True})})

    # ================================================================== INVENTARIO
    cols = ["Producto", "Categoría", "Precio (Bs.)", "Costo (Bs.)", "Stock", "Stock mínimo", "Estado",
            "Valor a costo (Bs.)", "Valor a precio (Bs.)", "Margen unit. (Bs.)", "Activo"]
    encabezados(ws_in, 0, cols)
    for i, p in enumerate(prod.itertuples(index=False), start=1):
        r = i + 1
        est = "Agotado" if p.stock <= 0 else ("Stock bajo" if p.stock <= p.stock_min else "OK")
        ws_in.write(i, 0, p.nombre, f_txt)
        ws_in.write(i, 1, p.categoria, f_txt)
        ws_in.write_number(i, 2, p.precio, f_bs)
        ws_in.write_number(i, 3, p.costo, f_bs)
        ws_in.write_number(i, 4, p.stock, f_int)
        ws_in.write_number(i, 5, p.stock_min, f_int)
        ws_in.write_formula(i, 6, f'=IF(E{r}=0,"Agotado",IF(E{r}<=F{r},"Stock bajo","OK"))', f_center, est)
        ws_in.write_formula(i, 7, f"=E{r}*D{r}", f_bs, p.stock * p.costo)
        ws_in.write_formula(i, 8, f"=E{r}*C{r}", f_bs, p.stock * p.precio)
        ws_in.write_formula(i, 9, f"=C{r}-D{r}", f_bs, p.precio - p.costo)
        ws_in.write(i, 10, "Sí" if p.activo else "No", f_center)
    n_in = len(prod)
    for j, w in enumerate([28, 14, 13, 13, 9, 13, 13, 18, 18, 16, 9]):
        ws_in.set_column(j, j, w)
    ws_in.freeze_panes(1, 1)
    ws_in.autofilter(0, 0, max(n_in, 1), len(cols) - 1)
    _estado_fmt(wb, ws_in, 1, 6, max(n_in, 1), 6)
    ws_in.conditional_format(1, 4, max(n_in, 1), 4, {"type": "data_bar", "bar_color": MATCHA, "bar_solid": True})

    # ================================================================== KARDEX
    cols = ["Fecha", "Hora", "Producto", "Tipo", "Cantidad", "Stock resultante", "Motivo", "Referencia", "Sucursal"]
    encabezados(ws_ka, 0, cols)
    n_ka = 0
    if not mov.empty:
        for i, m in enumerate(mov.sort_values("id").itertuples(index=False), start=1):
            n_ka = i
            ws_ka.write_datetime(i, 0, _fecha(m.fecha), f_date)
            ws_ka.write(i, 1, m.hora, f_center)
            ws_ka.write(i, 2, m.producto, f_txt)
            ws_ka.write(i, 3, m.tipo, f_center)
            ws_ka.write_number(i, 4, m.cantidad, f_int)
            ws_ka.write_number(i, 5, m.stock_resultante or 0, f_int)
            ws_ka.write(i, 6, m.motivo or "", f_txt)
            ws_ka.write(i, 7, m.referencia or "", f_center)
            ws_ka.write(i, 8, getattr(m, "sucursal", "Principal") or "Principal", f_center)
    for j, w in enumerate([12, 10, 28, 16, 10, 16, 42, 12, 16]):
        ws_ka.set_column(j, j, w)
    ws_ka.freeze_panes(1, 0)
    ws_ka.autofilter(0, 0, max(n_ka, 1), len(cols) - 1)

    # ================================================================== GASTOS
    cols = ["Fecha", "Concepto", "Categoría", "Monto (Bs.)", "Pagado en", "Notas", "Sucursal"]
    encabezados(ws_ga, 0, cols)
    n_ga = 0
    if not gas.empty:
        for i, g in enumerate(gas.sort_values(["fecha", "id"]).itertuples(index=False), start=1):
            n_ga = i
            ws_ga.write_datetime(i, 0, _fecha(g.fecha), f_date)
            ws_ga.write(i, 1, g.concepto, f_txt)
            ws_ga.write(i, 2, g.categoria or "", f_txt)
            ws_ga.write_number(i, 3, g.monto, f_bs)
            ws_ga.write(i, 4, g.pago or "Efectivo", f_center)
            ws_ga.write(i, 5, g.notas or "", f_txt)
            ws_ga.write(i, 6, getattr(g, "sucursal", "Principal") or "Principal", f_center)
    for j, w in enumerate([12, 34, 20, 16, 14, 34, 16]):
        ws_ga.set_column(j, j, w)
    ws_ga.freeze_panes(1, 0)
    ws_ga.autofilter(0, 0, max(n_ga, 1), len(cols) - 1)

    # ================================================================== CAJA
    cols = ["Apertura", "Cierre", "Fondo inicial", "Pedidos", "Ventas (Bs.)", "En efectivo", "QR / Transf.",
            "Tarjeta", "Gastos en efectivo", "Efectivo esperado", "Efectivo contado", "Diferencia", "Estado", "Notas", "Sucursal"]
    encabezados(ws_ca, 0, cols, alto=32)
    n_ca = 0
    if caja is not None and not caja.empty:
        for i, c in enumerate(caja.sort_values("id").itertuples(index=False), start=1):
            r = i + 1
            n_ca = i
            esperado = c.apertura + (c.ventas_efectivo or 0) - (c.gastos_efectivo or 0)
            ws_ca.write(i, 0, c.abierta_en, f_center)
            ws_ca.write(i, 1, c.cerrada_en or "", f_center)
            ws_ca.write_number(i, 2, c.apertura, f_bs)
            ws_ca.write_number(i, 3, c.pedidos or 0, f_int)
            ws_ca.write_number(i, 4, c.ventas_total or 0, f_bs)
            ws_ca.write_number(i, 5, c.ventas_efectivo or 0, f_bs)
            ws_ca.write_number(i, 6, c.ventas_qr or 0, f_bs)
            ws_ca.write_number(i, 7, c.ventas_tarjeta or 0, f_bs)
            ws_ca.write_number(i, 8, c.gastos_efectivo or 0, f_bs)
            ws_ca.write_formula(i, 9, f"=C{r}+F{r}-I{r}", f_bs, esperado)
            ws_ca.write_number(i, 10, c.contado or 0, f_bs)
            if c.estado == "Cerrada":
                ws_ca.write_formula(i, 11, f"=K{r}-J{r}", f_bs, (c.contado or 0) - esperado)
            else:
                ws_ca.write(i, 11, "", f_txt)
            ws_ca.write(i, 12, c.estado, f_center)
            ws_ca.write(i, 13, c.notas or "", f_txt)
            ws_ca.write(i, 14, getattr(c, "sucursal", "Principal") or "Principal", f_center)
    for j, w in enumerate([19, 19, 14, 10, 14, 14, 14, 14, 16, 16, 16, 14, 11, 30, 16]):
        ws_ca.set_column(j, j, w)
    ws_ca.freeze_panes(1, 0)
    ws_ca.autofilter(0, 0, max(n_ca, 1), len(cols) - 1)
    ws_ca.conditional_format(1, 11, max(n_ca, 1), 11, {
        "type": "cell", "criteria": "<", "value": -0.005,
        "format": wb.add_format({"bg_color": "#F8D7DE", "font_color": "#9B1C3B", "bold": True})})
    ws_ca.conditional_format(1, 11, max(n_ca, 1), 11, {
        "type": "cell", "criteria": ">", "value": 0.005,
        "format": wb.add_format({"bg_color": "#FCE9C7", "font_color": "#8A5A00", "bold": True})})

    # ================================================================== DASHBOARD VENTAS
    ws = ws_dv
    lienzo(ws, 150)
    titulo(ws, f"{negocio} · Panel de ventas",
           f"{alcance + ' · ' if alcance else ''}Generado el {generado}. Cifras de pedidos Completados; los anulados no suman.")
    ws.write(2, 1, "Desde", f_lbl)
    ws.write_datetime(2, 2, _dt(desde), f_fixed_date)
    ws.write(2, 4, "Hasta", f_lbl)
    ws.write_datetime(2, 5, _dt(hasta), f_fixed_date)
    ws.write(2, 7, "Meta (Bs.)", f_lbl)
    ws.write_number(2, 8, float(meta or 0), f_in_num)
    ws.write(2, 10, "Celda amarilla = editable. Escribe tu meta para el período.", f_note)
    DESDE, HASTA, META = "$C$3", "$F$3", "$I$3"
    crit = f'{cr("estado")},"Completada",{cr("fecha")},">="&{DESDE},{cr("fecha")},"<="&{HASTA}'
    critd = f'Detalle!$K:$K,"Completada",Detalle!$B:$B,">="&{DESDE},Detalle!$B:$B,"<="&{HASTA}'

    ing, cos, descu = S(v_ok, "total"), S(v_ok, "costo"), S(v_ok, "descuento")
    gas_t, ped = S(gas_p, "monto"), len(v_ok)
    bruta, neta = ing - cos, ing - cos - gas_t
    unid = int(det_ok.cantidad.sum()) if len(det_ok) else 0

    c_ing = kpi(ws, 4, 0, "Ingresos (cobrado)", f'=SUMIFS({cr("total")},{crit})', ing, FMT_BS, MATCHA)
    c_cos = kpi(ws, 4, 4, "Costo de lo vendido", f'=SUMIFS({cr("costo")},{crit})', cos, FMT_BS, CARAMELO)
    c_bru = kpi(ws, 4, 8, "Utilidad bruta", f"={c_ing}-{c_cos}", bruta, FMT_BS, HIELO)
    c_gas = kpi(ws, 4, 12, "Gastos del período",
                f'=SUMIFS(Gastos!$D:$D,Gastos!$A:$A,">="&{DESDE},Gastos!$A:$A,"<="&{HASTA})', gas_t, FMT_BS, FRUTILLA)
    c_net = kpi(ws, 7, 0, "Utilidad neta", f"={c_bru}-{c_gas}", neta, FMT_BS, CAFE)
    c_mar = kpi(ws, 7, 4, "Margen neto", f"=IF({c_ing}=0,0,{c_net}/{c_ing})", (neta / ing) if ing else 0, FMT_PCT, CAFE_CLARO)
    c_ped = kpi(ws, 7, 8, "Pedidos", f"=COUNTIFS({crit})", ped, FMT_INT, HIELO)
    kpi(ws, 7, 12, "Ticket promedio", f"=IF({c_ped}=0,0,{c_ing}/{c_ped})", (ing / ped) if ped else 0, FMT_BS, MATCHA)
    kpi(ws, 10, 0, "Descuentos otorgados", f'=SUMIFS({cr("desc")},{crit})', descu, FMT_BS, FRUTILLA)
    kpi(ws, 10, 4, "Meta del período", f"={META}", float(meta or 0), FMT_BS, CAFE_CLARO)
    kpi(ws, 10, 8, "Cumplimiento de la meta", f"=IF({META}=0,0,{c_ing}/{META})",
        (ing / meta) if meta else 0, FMT_PCT, CARAMELO)
    kpi(ws, 10, 12, "Unidades vendidas", f"=SUMIFS(Detalle!$E:$E,{critd})", unid, FMT_INT, HIELO)
    ws.conditional_format(11, 8, 11, 8, {"type": "cell", "criteria": ">=", "value": 1,
                                         "format": wb.add_format({"font_color": "#3C6A0E"})})
    ws.conditional_format(11, 8, 11, 8, {"type": "cell", "criteria": "<", "value": 1,
                                         "format": wb.add_format({"font_color": "#B26A00"})})

    T0 = 64
    ws.write(T0 - 2, 0, "Datos del panel (alimentan los gráficos; se recalculan solos)", f_sec)
    periodos = _periodos(desde, hasta)
    encabezados(ws, T0, ["Inicio", "Fin", "Ingresos (Bs.)", "Utilidad (Bs.)", "Pedidos"])
    for i, (ini, fin, nf) in enumerate(periodos, start=1):
        r, rr = T0 + i, T0 + i + 1
        sel = v_ok[(v_ok.fecha >= ini.strftime("%Y-%m-%d")) & (v_ok.fecha <= fin.strftime("%Y-%m-%d"))] if len(v_ok) else v_ok
        cond = f'{cr("estado")},"Completada",{cr("fecha")},">="&$A{rr},{cr("fecha")},"<="&$B{rr}'
        fd = F(num_format=nf, align="center", **cel)
        ws.write_datetime(r, 0, ini, fd)
        ws.write_datetime(r, 1, fin, fd)
        ws.write_formula(r, 2, f'=SUMIFS({cr("total")},{cond})', f_bs, S(sel, "total"))
        ws.write_formula(r, 3, f'=SUMIFS({cr("util")},{cond})', f_bs, S(sel, "ganancia"))
        ws.write_formula(r, 4, f"=COUNTIFS({cond})", f_int, len(sel))
    n_per = len(periodos)
    nf_x = periodos[0][2] if periodos else "dd/mm"

    encabezados(ws, T0, ["Producto", "Categoría", "Unidades", "Ingresos brutos (Bs.)", "Costos (Bs.)",
                         "Utilidad (Bs.)", "Margen"], col0=6)
    cat_de = prod_all.set_index("nombre").categoria.to_dict() if not prod_all.empty else {}
    agg = det_ok.groupby("producto").agg(u=("cantidad", "sum"), i=("subtotal", "sum"),
                                         c=("costo_total", "sum")).to_dict("index") if len(det_ok) else {}
    nombres = sorted(set(cat_de) | set(agg), key=lambda n: (-agg.get(n, {"i": 0})["i"], n))
    for i, n in enumerate(nombres, start=1):
        r, rr = T0 + i, T0 + i + 1
        a = agg.get(n, {"u": 0, "i": 0.0, "c": 0.0})
        ws.write(r, 6, n, f_txt)
        ws.write(r, 7, cat_de.get(n, ""), f_txt)
        ws.write_formula(r, 8, f"=SUMIFS(Detalle!$E:$E,Detalle!$C:$C,$G{rr},{critd})", f_int, a["u"])
        ws.write_formula(r, 9, f"=SUMIFS(Detalle!$H:$H,Detalle!$C:$C,$G{rr},{critd})", f_bs, a["i"])
        ws.write_formula(r, 10, f"=SUMIFS(Detalle!$I:$I,Detalle!$C:$C,$G{rr},{critd})", f_bs, a["c"])
        ws.write_formula(r, 11, f"=J{rr}-K{rr}", f_bs, a["i"] - a["c"])
        ws.write_formula(r, 12, f"=IF(J{rr}=0,0,L{rr}/J{rr})", f_pct, (a["i"] - a["c"]) / a["i"] if a["i"] else 0)
    n_prd = len(nombres)

    metodos = sorted({"Efectivo", "QR / Transferencia", "Tarjeta"} | set(v_ok.pago.dropna().unique() if len(v_ok) else []))
    P0 = T0
    encabezados(ws, P0, ["Método de pago", "Ingresos (Bs.)", "Pedidos"], col0=14)
    for i, m in enumerate(metodos, start=1):
        r, rr = P0 + i, P0 + i + 1
        sel = v_ok[v_ok.pago == m] if len(v_ok) else v_ok
        ws.write(r, 14, m, f_txt)
        ws.write_formula(r, 15, f'=SUMIFS({cr("total")},{cr("pago")},$O{rr},{crit})', f_bs, S(sel, "total"))
        ws.write_formula(r, 16, f'=COUNTIFS({cr("pago")},$O{rr},{crit})', f_int, len(sel))
    C0 = P0 + len(metodos) + 3
    encabezados(ws, C0, ["Categoría", "Ingresos brutos (Bs.)", "Unidades"], col0=14)
    cats = sorted(set(cat_de.values()))
    for i, c in enumerate(cats, start=1):
        r, rr = C0 + i, C0 + i + 1
        sel = det_ok[det_ok.categoria == c] if len(det_ok) else det_ok
        ws.write(r, 14, c, f_txt)
        ws.write_formula(r, 15, f"=SUMIFS(Detalle!$H:$H,Detalle!$D:$D,$O{rr},{critd})", f_bs, S(sel, "subtotal"))
        ws.write_formula(r, 16, f"=SUMIFS(Detalle!$E:$E,Detalle!$D:$D,$O{rr},{critd})", f_int,
                         int(sel.cantidad.sum()) if len(sel) else 0)
    W0 = C0 + len(cats) + 3
    encabezados(ws, W0, ["Día", "Nº", "Pedidos"], col0=14)
    wk = v_ok.assign(d=pd.to_datetime(v_ok.fecha).dt.dayofweek + 1) if len(v_ok) else v_ok
    for k in range(7):
        r, rr = W0 + 1 + k, W0 + 2 + k
        ws.write(r, 14, DIAS[k], f_txt)
        ws.write_number(r, 15, k + 1, f_center)
        ws.write_formula(r, 16, f'=COUNTIFS({cr("dow")},$P{rr},{crit})', f_int, int((wk.d == k + 1).sum()) if len(v_ok) else 0)
    encabezados(ws, T0, ["Hora", "Pedidos"], col0=19)
    hh = v_ok.assign(h=v_ok.hora.str[:2].astype(int)) if len(v_ok) else v_ok
    for k in range(24):
        r, rr = T0 + 1 + k, T0 + 2 + k
        ws.write_number(r, 19, k, F(num_format='00"h"', align="center", **cel))
        ws.write_formula(r, 20, f'=COUNTIFS({cr("h")},$T{rr},{crit})', f_int, int((hh.h == k).sum()) if len(v_ok) else 0)
    ws.set_column(6, 6, 26)
    ws.set_column(14, 14, 20)

    def ref(c1, r1, c2, r2):
        return ["Dashboard Ventas", r1, c1, r2, c2]

    ws.write(12, 0, "Gráficos", f_sec)
    if ped == 0:
        ws.merge_range(14, 0, 17, 15, "No hay pedidos Completados en este período todavía.",
                       F(italic=True, font_color=GRIS, bg_color="#FFFFFF", align="center", border=1, border_color=BORDE))
    else:
        r1, r2 = T0 + 1, T0 + n_per
        ch = wb.add_chart({"type": "line"})
        for nombre, col, color, marca in [("Ingresos", 2, MATCHA, "circle"), ("Utilidad", 3, CARAMELO, "diamond")]:
            ch.add_series({"name": nombre, "categories": ref(0, r1, 0, r2), "values": ref(col, r1, col, r2),
                           "line": {"color": color, "width": 2.5},
                           "marker": {"type": marca, "size": 5, "fill": {"color": color}, "border": {"color": color}}})
        estilo(ch, "Ingresos y utilidad por " + ("día" if nf_x == "dd/mm" else "mes"))
        ch.set_x_axis({"num_format": nf_x, "num_font": {"name": "Arial", "size": 9, "rotation": -45}})
        ch.set_y_axis({"num_format": "#,##0", **grid})
        ws.insert_chart(13, 0, ch)

        p1, p2 = T0 + 1, T0 + n_prd
        ch = wb.add_chart({"type": "bar"})
        ch.add_series({"name": "Ingresos", "categories": ref(6, p1, 6, p2), "values": ref(9, p1, 9, p2),
                       "fill": {"color": MATCHA}, "gap": 60,
                       "data_labels": {"value": True, "num_format": "#,##0", "font": {"size": 9}}})
        estilo(ch, "Ingresos brutos por producto (Bs.)", legend=None)
        ch.set_y_axis({"reverse": True})
        ch.set_x_axis({"num_format": "#,##0", **grid})
        ws.insert_chart(13, 8, ch)

        ch = wb.add_chart({"type": "pie"})
        ch.add_series({"name": "Métodos de pago", "categories": ref(14, P0 + 1, 14, P0 + len(metodos)),
                       "values": ref(15, P0 + 1, 15, P0 + len(metodos)),
                       "points": [{"fill": {"color": PALETA[i % len(PALETA)]}} for i in range(len(metodos))],
                       "data_labels": {"percentage": True, "category": True, "separator": "\n",
                                       "position": "outside_end", "leader_lines": True, "font": {"size": 9}}})
        estilo(ch, "Cómo pagan tus clientes", legend=None)
        ws.insert_chart(29, 0, ch)

        ch = wb.add_chart({"type": "doughnut"})
        ch.add_series({"name": "Categorías", "categories": ref(14, C0 + 1, 14, C0 + len(cats)),
                       "values": ref(15, C0 + 1, 15, C0 + len(cats)),
                       "points": [{"fill": {"color": PALETA[(i + 1) % len(PALETA)]}} for i in range(len(cats))],
                       "data_labels": {"percentage": True, "font": {"size": 9, "color": "#FFFFFF", "bold": True}}})
        estilo(ch, "Ventas por categoría")
        ch.set_hole_size(55)
        ws.insert_chart(29, 8, ch)

        ch = wb.add_chart({"type": "column"})
        ch.add_series({"name": "Pedidos", "categories": ref(19, T0 + 1, 19, T0 + 24),
                       "values": ref(20, T0 + 1, 20, T0 + 24), "fill": {"color": HIELO}, "gap": 40})
        estilo(ch, "¿A qué hora se vende más?", legend=None)
        ch.set_x_axis({"num_format": '00"h"'})
        ch.set_y_axis(grid)
        ws.insert_chart(45, 0, ch)

        ch = wb.add_chart({"type": "column"})
        ch.add_series({"name": "Pedidos", "categories": ref(14, W0 + 1, 14, W0 + 7),
                       "values": ref(16, W0 + 1, 16, W0 + 7), "fill": {"color": FRUTILLA}, "gap": 50,
                       "data_labels": {"value": True, "font": {"size": 9}}})
        estilo(ch, "¿Qué días se vende más?", legend=None)
        ch.set_y_axis(grid)
        ws.insert_chart(45, 8, ch)

    # ================================================================== SUCURSALES
    if multi:
        ws = ws_su
        lienzo(ws, 70, 14, 14)
        titulo(ws, f"{negocio} · Comparativo de sucursales",
               "Quién vende más, quién deja más utilidad y cómo se reparte el negocio (mismas fechas del Dashboard Ventas).", 10)
        per_s = f'{cr("estado")},"Completada",{cr("fecha")},">="&{DV}!{DESDE},{cr("fecha")},"<="&{DV}!{HASTA}'
        encabezados(ws, 3, ["Sucursal", "Pedidos", "Ingresos (Bs.)", "Costo (Bs.)", "Utilidad bruta (Bs.)", "Gastos (Bs.)",
                            "Utilidad neta (Bs.)", "Margen neto", "Ticket promedio", "% de ingresos"], alto=32)
        n_s = len(sucursales)
        for i, nom in enumerate(sucursales):
            r0 = 4 + i
            r = r0 + 1
            vs = v_ok[v_ok.sucursal == nom] if len(v_ok) else v_ok
            gs = gas_p[gas_p.sucursal == nom] if len(gas_p) else gas_p
            ing_s, cos_s, gas_s = S(vs, "total"), S(vs, "costo"), S(gs, "monto")
            ws.write(r0, 0, nom, f_txt)
            ws.write_formula(r0, 1, f'=COUNTIFS({cr("suc")},$A{r},{per_s})', f_int, len(vs))
            ws.write_formula(r0, 2, f'=SUMIFS({cr("total")},{cr("suc")},$A{r},{per_s})', f_bs, ing_s)
            ws.write_formula(r0, 3, f'=SUMIFS({cr("costo")},{cr("suc")},$A{r},{per_s})', f_bs, cos_s)
            ws.write_formula(r0, 4, f"=C{r}-D{r}", f_bs, ing_s - cos_s)
            ws.write_formula(r0, 5, f'=SUMIFS(Gastos!$D:$D,Gastos!$G:$G,$A{r},Gastos!$A:$A,">="&{DV}!{DESDE},Gastos!$A:$A,"<="&{DV}!{HASTA})', f_bs, gas_s)
            ws.write_formula(r0, 6, f"=E{r}-F{r}", f_bs, ing_s - cos_s - gas_s)
            ws.write_formula(r0, 7, f"=IF(C{r}=0,0,G{r}/C{r})", f_pct, (ing_s - cos_s - gas_s) / ing_s if ing_s else 0)
            ws.write_formula(r0, 8, f"=IF(B{r}=0,0,C{r}/B{r})", f_bs, (ing_s / len(vs)) if len(vs) else 0)
            ws.write_formula(r0, 9, f"=IF(SUM($C$5:$C${4+n_s})=0,0,C{r}/SUM($C$5:$C${4+n_s}))", f_pct,
                             ing_s / ing if ing else 0)
        rt = 4 + n_s
        ft = F(bold=True, bg_color="#EFE4D3", num_format=FMT_BS, **cel)
        ws.write(rt, 0, "TOTAL", F(bold=True, bg_color="#EFE4D3", **cel))
        ws.write_formula(rt, 1, f"=SUM(B5:B{rt})", F(bold=True, bg_color="#EFE4D3", num_format=FMT_INT, **cel), ped)
        for j, val in [(2, ing), (3, cos), (4, ing - cos), (5, gas_t), (6, neta)]:
            L_ = xl_col_to_name(j)
            ws.write_formula(rt, j, f"=SUM({L_}5:{L_}{rt})", ft, val)
        ws.write_formula(rt, 7, f"=IF(C{rt+1}=0,0,G{rt+1}/C{rt+1})", F(bold=True, bg_color="#EFE4D3", num_format=FMT_PCT, **cel), (neta / ing) if ing else 0)
        ws.write_formula(rt, 8, f"=IF(B{rt+1}=0,0,C{rt+1}/B{rt+1})", ft, (ing / ped) if ped else 0)
        ws.write(rt, 9, "", ft)
        ws.conditional_format(4, 2, 3 + n_s, 2, {"type": "data_bar", "bar_color": MATCHA, "bar_solid": True})
        ws.conditional_format(4, 6, 3 + n_s, 6, {"type": "data_bar", "bar_color": CARAMELO, "bar_solid": True})
        ch = wb.add_chart({"type": "column"})
        cat = ["Sucursales", 4, 0, 3 + n_s, 0]
        ch.add_series({"name": "Ingresos", "categories": cat, "values": ["Sucursales", 4, 2, 3 + n_s, 2], "fill": {"color": MATCHA}, "gap": 70,
                       "data_labels": {"value": True, "num_format": "#,##0", "font": {"size": 9}}})
        ch.add_series({"name": "Utilidad neta", "categories": cat, "values": ["Sucursales", 4, 6, 3 + n_s, 6], "fill": {"color": CARAMELO}})
        estilo(ch, "Ingresos y utilidad neta por sucursal", w=620, h=320)
        ch.set_y_axis({"num_format": "#,##0", **grid})
        ws.insert_chart(rt + 3, 0, ch)
        ch = wb.add_chart({"type": "pie"})
        ch.add_series({"name": "Ingresos", "categories": cat, "values": ["Sucursales", 4, 2, 3 + n_s, 2],
                       "points": [{"fill": {"color": PALETA[i % len(PALETA)]}} for i in range(n_s)],
                       "data_labels": {"percentage": True, "category": True, "separator": "\n", "position": "outside_end",
                                       "leader_lines": True, "font": {"size": 9}}})
        estilo(ch, "¿Cómo se reparte el negocio?", w=520, h=320, legend=None)
        ws.insert_chart(rt + 3, 7, ch)
        ws.set_column(0, 0, 22, f_bg)

        # ---- stock por sucursal
        ws = ws_sk
        lienzo(ws, 80, 14, 14)
        titulo(ws, f"{negocio} · Stock por sucursal", "Dónde está cada producto hoy (foto al generar el archivo) y cuánto dinero hay en cada lugar.", 3 + n_s)
        mat = stock_matriz if stock_matriz is not None else pd.DataFrame()
        encabezados(ws, 3, ["Producto"] + sucursales + ["Total", "Costo unit. (Bs.)", "Valor a costo (Bs.)"], alto=32)
        costos_p = prod.set_index("nombre").costo.to_dict() if not prod.empty else {}
        n_m = len(mat)
        for i, (nom, fila) in enumerate(mat.iterrows()):
            r0 = 4 + i
            r = r0 + 1
            ws.write(r0, 0, nom, f_txt)
            for j, suc_ in enumerate(sucursales):
                ws.write_number(r0, 1 + j, int(fila.get(suc_, 0)), f_int)
            cT = xl_col_to_name(1 + n_s)
            ws.write_formula(r0, 1 + n_s, f"=SUM(B{r}:{xl_col_to_name(n_s)}{r})", F(bold=True, num_format=FMT_INT, **cel), int(sum(int(fila.get(x, 0)) for x in sucursales)))
            ws.write_number(r0, 2 + n_s, float(costos_p.get(nom, 0)), f_bs)
            ws.write_formula(r0, 3 + n_s, f"={cT}{r}*{xl_col_to_name(2 + n_s)}{r}", f_bs,
                             sum(int(fila.get(x, 0)) for x in sucursales) * float(costos_p.get(nom, 0)))
        if n_m:
            ws.conditional_format(4, 1, 3 + n_m, n_s, {"type": "3_color_scale", "min_color": "#F8D7DE", "mid_color": "#FFF3C4", "max_color": "#DCF0C4"})
            ws.write(4 + n_m, 0, "TOTAL", F(bold=True, bg_color="#EFE4D3", **cel))
            for j in range(n_s + 1):
                L_ = xl_col_to_name(1 + j)
                ws.write_formula(4 + n_m, 1 + j, f"=SUM({L_}5:{L_}{4+n_m})", F(bold=True, bg_color="#EFE4D3", num_format=FMT_INT, **cel),
                                 int(sum(int(mat.iloc[:, j].sum()) for _ in [0])) if j < n_s else int(mat.sum().sum()))
            ws.write(4 + n_m, 2 + n_s, "", F(bg_color="#EFE4D3", **cel))
            L_ = xl_col_to_name(3 + n_s)
            ws.write_formula(4 + n_m, 3 + n_s, f"=SUM({L_}5:{L_}{4+n_m})", F(bold=True, bg_color="#EFE4D3", num_format=FMT_BS, **cel),
                             sum(int(mat.loc[n_, :].sum()) * float(costos_p.get(n_, 0)) for n_ in mat.index))
        ws.set_column(0, 0, 28, f_bg)
        ws.set_column(1, 3 + n_s, 14, f_bg)

        # ---- traspasos
        ws = ws_tr
        cols = ["Momento", "Origen", "Destino", "Tipo", "Ítem", "Cantidad", "Nota", "Usuario"]
        encabezados(ws, 0, cols)
        if traspasos is not None and not traspasos.empty:
            for i, t in enumerate(traspasos.sort_values("id").itertuples(index=False), start=1):
                ws.write(i, 0, t.momento, f_center)
                ws.write(i, 1, t.origen, f_txt)
                ws.write(i, 2, t.destino, f_txt)
                ws.write(i, 3, t.tipo, f_center)
                ws.write(i, 4, t.item, f_txt)
                ws.write_number(i, 5, t.cantidad, F(num_format="#,##0.##", **cel))
                ws.write(i, 6, t.nota or "", f_txt)
                ws.write(i, 7, t.usuario or "", f_center)
        for j, w in enumerate([19, 18, 18, 10, 28, 12, 34, 12]):
            ws.set_column(j, j, w)
        ws.freeze_panes(1, 0)
        ws.autofilter(0, 0, max(len(traspasos) if traspasos is not None else 0, 1), len(cols) - 1)

    # ================================================================== RESULTADOS
    ws = ws_re
    lienzo(ws, 80, 22, 13)
    ms = _meses(desde, hasta)
    nm = len(ms)
    titulo(ws, f"{negocio} · Estado de resultados",
           "Mes a mes: cuánto entró, cuánto costó, cuánto gastaste y cuánto te quedó (fórmulas sobre Cuentas y Gastos).",
           3 + nm)
    HR = 3
    ws.write(HR, 0, "Concepto", f_head)
    fmes = F(num_format="mmm yy", bold=True, font_color="#FFFFFF", bg_color=CAFE, align="center", border=1, border_color=CAFE)
    for j, m in enumerate(ms):
        ws.write_datetime(HR, 1 + j, _dt(m), fmes)
    COLT = 1 + nm
    ws.write(HR, COLT, "Total", f_head)
    ws.write(HR, COLT + 1, "Tendencia", f_head)
    ws.set_row(HR, 26)

    def stats_mes(m):
        a = m.strftime("%Y-%m-%d")
        b = (_sig_mes(m) - timedelta(days=1)).strftime("%Y-%m-%d")
        vv = ventas[(ventas.estado == "Completada") & (ventas.fecha >= a) & (ventas.fecha <= b)] if not ventas.empty else ventas
        gg = gas[(gas.fecha >= a) & (gas.fecha <= b)] if not gas.empty else gas
        return vv, gg

    cats_gasto = list(CATEGORIAS_GASTO)
    for c in (gas.categoria.dropna().unique() if not gas.empty else []):
        if c not in cats_gasto:
            cats_gasto.append(c)
    filas = [("Ventas brutas", "bruto"), ("(−) Descuentos", "desc"), ("Ingresos netos", "neto"),
             ("(−) Costo de lo vendido", "costo"), ("Utilidad bruta", "ubruta"), ("Margen bruto", "mbruto"),
             ("Gastos operativos", "hdr")] + [(c, f"g:{c}") for c in cats_gasto] + [
        ("Total gastos", "tgas"), ("Utilidad neta", "uneta"), ("Margen neto", "mneta"),
        ("Pedidos", "ped"), ("Ticket promedio", "tick")]
    pos = {k: HR + 1 + i for i, (_, k) in enumerate(filas)}
    xr = lambda k: pos[k] + 1
    negrita = {"neto", "ubruta", "uneta"}
    vals = {}
    for j, m in enumerate(ms):
        vv, gg = stats_mes(m)
        bruto_, de_, ne_, co_ = S(vv, "subtotal"), S(vv, "descuento"), S(vv, "total"), S(vv, "costo")
        gsum = {c: S(gg[gg.categoria == c], "monto") if len(gg) else 0.0 for c in cats_gasto}
        tg = sum(gsum.values())
        ub = ne_ - co_
        vals[j] = dict(bruto=bruto_, desc=-de_, neto=ne_, costo=-co_, ubruta=ub, mbruto=(ub / ne_) if ne_ else 0,
                       tgas=-tg, uneta=ub - tg, mneta=((ub - tg) / ne_) if ne_ else 0, ped=len(vv),
                       tick=(ne_ / len(vv)) if len(vv) else 0, **{f"g:{c}": -v for c, v in gsum.items()})
    for etiqueta, k in filas:
        r = pos[k]
        if k == "hdr":
            ws.merge_range(r, 0, r, COLT, etiqueta, F(bold=True, font_color=CAFE_CLARO, bg_color="#EFE4D3", border=1, border_color=BORDE))
            continue
        b = k in negrita
        ws.write(r, 0, etiqueta, F(bold=b, bg_color="#EFE4D3" if b else "#FFFFFF", **cel))
        for j in range(nm):
            col = xl_col_to_name(1 + j)
            crit_m = f'{cr("estado")},"Completada",{cr("fecha")},">="&{col}${HR+1},{cr("fecha")},"<="&EOMONTH({col}${HR+1},0)'
            if k == "bruto":
                fx = f'=SUMIFS({cr("bruto")},{crit_m})'
            elif k == "desc":
                fx = f'=-SUMIFS({cr("desc")},{crit_m})'
            elif k == "neto":
                fx = f"={col}{xr('bruto')}+{col}{xr('desc')}"
            elif k == "costo":
                fx = f'=-SUMIFS({cr("costo")},{crit_m})'
            elif k == "ubruta":
                fx = f"={col}{xr('neto')}+{col}{xr('costo')}"
            elif k == "mbruto":
                fx = f"=IF({col}{xr('neto')}=0,0,{col}{xr('ubruta')}/{col}{xr('neto')})"
            elif k.startswith("g:"):
                fx = (f'=-SUMIFS(Gastos!$D:$D,Gastos!$C:$C,$A{r+1},Gastos!$A:$A,">="&{col}${HR+1},'
                      f'Gastos!$A:$A,"<="&EOMONTH({col}${HR+1},0))')
            elif k == "tgas":
                fx = f"=SUM({col}{xr('g:' + cats_gasto[0])}:{col}{xr('g:' + cats_gasto[-1])})"
            elif k == "uneta":
                fx = f"={col}{xr('ubruta')}+{col}{xr('tgas')}"
            elif k == "mneta":
                fx = f"=IF({col}{xr('neto')}=0,0,{col}{xr('uneta')}/{col}{xr('neto')})"
            elif k == "ped":
                fx = f"=COUNTIFS({crit_m})"
            else:
                fx = f"=IF({col}{xr('ped')}=0,0,{col}{xr('neto')}/{col}{xr('ped')})"
            fm = F(num_format=FMT_PCT if k in ("mbruto", "mneta") else (FMT_INT if k == "ped" else FMT_BS),
                   bold=b, bg_color="#EFE4D3" if b else "#FFFFFF", **cel)
            ws.write_formula(r, 1 + j, fx, fm, vals[j][k])
        cT = xl_col_to_name(COLT)
        rngm = f"B{r+1}:{xl_col_to_name(nm)}{r+1}"
        tot_ = lambda key: sum(vals[j][key] for j in range(nm))
        if k in ("mbruto", "mneta"):
            num, den = ("ubruta", "neto") if k == "mbruto" else ("uneta", "neto")
            fx = f"=IF({cT}{xr(den)}=0,0,{cT}{xr(num)}/{cT}{xr(den)})"
            v_ = (tot_(num) / tot_(den)) if tot_(den) else 0
        elif k == "tick":
            fx = f"=IF({cT}{xr('ped')}=0,0,{cT}{xr('neto')}/{cT}{xr('ped')})"
            v_ = (tot_("neto") / tot_("ped")) if tot_("ped") else 0
        else:
            fx, v_ = f"=SUM({rngm})", tot_(k)
        fm = F(num_format=FMT_PCT if k in ("mbruto", "mneta") else (FMT_INT if k == "ped" else FMT_BS),
               bold=True, bg_color="#EFE4D3", **cel)
        ws.write_formula(r, COLT, fx, fm, v_)
        if k in ("neto", "uneta", "ped"):
            ws.add_sparkline(r, COLT + 1, {"range": f"Resultados!B{r+1}:{xl_col_to_name(nm)}{r+1}", "type": "column",
                                           "series_color": MATCHA if k != "uneta" else FRUTILLA})
    ws.set_column(0, 0, 34, f_bg)
    ws.set_column(1, COLT, 14, f_bg)
    ws.set_column(COLT + 1, COLT + 1, 16, f_bg)
    ws.conditional_format(pos["uneta"], 1, pos["uneta"], COLT, {
        "type": "cell", "criteria": "<", "value": 0, "format": wb.add_format({"font_color": "#B3261E", "bold": True})})
    if nm:
        ch = wb.add_chart({"type": "column"})
        cat_ref = ["Resultados", HR, 1, HR, nm]
        ch.add_series({"name": "Ingresos netos", "categories": cat_ref, "values": ["Resultados", pos["neto"], 1, pos["neto"], nm],
                       "fill": {"color": MATCHA}, "gap": 70})
        ch.add_series({"name": "Utilidad neta", "categories": cat_ref, "values": ["Resultados", pos["uneta"], 1, pos["uneta"], nm],
                       "fill": {"color": CARAMELO}})
        lin = wb.add_chart({"type": "line"})
        lin.add_series({"name": "Margen neto", "categories": cat_ref, "values": ["Resultados", pos["mneta"], 1, pos["mneta"], nm],
                        "y2_axis": True, "line": {"color": CAFE, "width": 2.25},
                        "marker": {"type": "circle", "size": 6, "fill": {"color": CAFE}, "border": {"color": CAFE}}})
        ch.combine(lin)
        estilo(ch, "Ingresos, utilidad neta y margen por mes", w=760, h=320)
        ch.set_y_axis({"num_format": "#,##0", **grid})
        ch.set_x_axis({"num_format": "mmm yy"})
        lin.set_y2_axis({"num_format": "0%"})
        ws.insert_chart(pos["tick"] + 3, 0, ch)

    # ================================================================== MAPA DE CALOR
    ws = ws_mc
    lienzo(ws, 90, 14, 12)
    titulo(ws, f"{negocio} · Mapa de calor de ventas",
           "Cuanto más oscuro el verde, más se vende. Usa las mismas fechas del Dashboard Ventas.", 9)
    HORAS = list(range(6, 24))
    hv = v_ok.assign(h=v_ok.hora.str[:2].astype(int), d=pd.to_datetime(v_ok.fecha).dt.dayofweek + 1) if len(v_ok) else v_ok
    per = f'{cr("estado")},"Completada",{cr("fecha")},">="&{DV}!{DESDE},{cr("fecha")},"<="&{DV}!{HASTA}'
    escala = {"type": "3_color_scale", "min_color": "#FFFFFF", "mid_color": "#F2D58A", "max_color": MATCHA}

    def matriz(r0, nombre, es_dinero):
        ws.write(r0 - 1, 0, nombre, f_sec)
        for k in range(7):
            ws.write_number(r0, 1 + k, k + 1, F(font_size=8, font_color="#B8AEA5", align="center", bg_color=CREMA))
        encabezados(ws, r0 + 1, ["Hora"] + DIAS + ["Total"], alto=22)
        nf = FMT_BS if es_dinero else FMT_INT
        for i, h in enumerate(HORAS):
            r, rr = r0 + 2 + i, r0 + 3 + i
            ws.write_number(r, 0, h, F(num_format='00"h"', bold=True, align="center", **cel))
            for k in range(7):
                col = xl_col_to_name(1 + k)
                if es_dinero:
                    fx = f'=SUMIFS({cr("total")},{cr("h")},$A{rr},{cr("dow")},{col}${r0+1},{per})'
                    val = S(hv[(hv.h == h) & (hv.d == k + 1)], "total") if len(hv) else 0.0
                else:
                    fx = f'=COUNTIFS({cr("h")},$A{rr},{cr("dow")},{col}${r0+1},{per})'
                    val = int(((hv.h == h) & (hv.d == k + 1)).sum()) if len(hv) else 0
                ws.write_formula(r, 1 + k, fx, F(num_format=nf, **cel), val)
            tot_h = (S(hv[hv.h == h], "total") if es_dinero else int((hv.h == h).sum())) if len(hv) else 0
            ws.write_formula(r, 8, f"=SUM(B{rr}:H{rr})", F(bold=True, num_format=nf, **cel), tot_h)
        rt = r0 + 2 + len(HORAS)
        ws.write(rt, 0, "Total", F(bold=True, bg_color="#EFE4D3", **cel))
        for k in range(8):
            col = xl_col_to_name(1 + k)
            if k < 7:
                tv = (S(hv[hv.d == k + 1], "total") if es_dinero else int((hv.d == k + 1).sum())) if len(hv) else 0
            else:
                tv = (S(hv, "total") if es_dinero else len(hv)) if len(hv) else 0
            ws.write_formula(rt, 1 + k, f"=SUM({col}{r0+3}:{col}{rt})", F(bold=True, bg_color="#EFE4D3", num_format=nf, **cel), tv)
        ws.conditional_format(r0 + 2, 1, rt - 1, 7, escala)
        return rt

    R1 = 5
    rt1 = matriz(R1, "Pedidos por hora y día", False)
    matriz(rt1 + 5, "Ingresos (Bs.) por hora y día", True)
    ws.set_column(0, 0, 9, f_bg)
    ws.set_column(1, 8, 12, f_bg)
    ws.write(4, 10, "Lo que dice el mapa", f_sec)
    tot_dias = [int((hv.d == k + 1).sum()) if len(hv) else 0 for k in range(7)]
    tot_hrs = [int((hv.h == h).sum()) if len(hv) else 0 for h in HORAS]
    dia_f = DIAS[tot_dias.index(max(tot_dias))] if any(tot_dias) else "—"
    hr_f = f"{HORAS[tot_hrs.index(max(tot_hrs))]:02d}h" if any(tot_hrs) else "—"
    fila_tot = rt1 + 1                                # fila Excel de totales de la 1.ª matriz
    h_ini, h_fin = R1 + 3, rt1                        # filas Excel de las horas
    ws.write(5, 10, "Día más fuerte", f_lbl)
    ws.write_formula(5, 11, f'=IF(MAX(B{fila_tot}:H{fila_tot})=0,"—",INDEX(B{R1+2}:H{R1+2},MATCH(MAX(B{fila_tot}:H{fila_tot}),B{fila_tot}:H{fila_tot},0)))',
                     F(bold=True, align="center", bg_color="#FFFFFF", **cel), dia_f)
    ws.write(6, 10, "Hora pico", f_lbl)
    ws.write_formula(6, 11, f'=IF(MAX(I{h_ini}:I{h_fin})=0,"—",TEXT(INDEX(A{h_ini}:A{h_fin},MATCH(MAX(I{h_ini}:I{h_fin}),I{h_ini}:I{h_fin},0)),"00")&"h")',
                     F(bold=True, align="center", bg_color="#FFFFFF", **cel), hr_f)
    ws.set_column(10, 10, 16, f_bg)
    ws.set_column(11, 11, 12, f_bg)
    ws.write(8, 10, "Idea: refuerza personal y stock en las horas oscuras;", f_note)
    ws.write(9, 10, "lanza promociones en las horas claras para llenarlas.", f_note)

    # ================================================================== PARETO ABC
    ws = ws_pa
    lienzo(ws, 70, 12, 14)
    titulo(ws, f"{negocio} · Pareto ABC de productos",
           "A = los pocos productos que dan ~80% de tus ingresos. B = el siguiente 15%. C = el resto.", 9)
    items = sorted(nombres, key=lambda n: (-agg.get(n, {"i": 0})["i"], n))
    n_pa = len(items)
    encabezados(ws, 4, ["N°", "Producto", "Ingresos brutos (Bs.)", "% del total", "% acumulado", "Clase"])
    total_i = sum(agg.get(n, {"i": 0.0})["i"] for n in items)
    cum, clases = 0.0, []
    for i, n in enumerate(items):
        r, rr = 5 + i, 6 + i
        val = agg.get(n, {"i": 0.0})["i"]
        share = (val / total_i) if total_i else 0
        antes = cum
        cum += share
        cl = "A" if antes < 0.8 else ("B" if antes < 0.95 else "C")
        clases.append(cl)
        ws.write_number(r, 0, i + 1, f_center)
        ws.write(r, 1, n, f_txt)
        ws.write_formula(r, 2, (f'=SUMIFS(Detalle!$H:$H,Detalle!$C:$C,$B{rr},Detalle!$K:$K,"Completada",'
                                f'Detalle!$B:$B,">="&{DV}!{DESDE},Detalle!$B:$B,"<="&{DV}!{HASTA})'), f_bs, val)
        ws.write_formula(r, 3, f"=IF(SUM($C$6:$C${5+n_pa})=0,0,C{rr}/SUM($C$6:$C${5+n_pa}))", f_pct, share)
        ws.write_formula(r, 4, f"=D{rr}" if i == 0 else f"=E{rr-1}+D{rr}", f_pct, cum)
        ws.write_formula(r, 5, f'=IF(E{rr}-D{rr}<0.8,"A",IF(E{rr}-D{rr}<0.95,"B","C"))', f_center, cl)
    if n_pa:
        for texto, fondo, letra in [("A", "#DCF0C4", "#3C6A0E"), ("B", "#FFF3C4", "#7A6200"), ("C", "#F8D7DE", "#9B1C3B")]:
            ws.conditional_format(5, 5, 4 + n_pa, 5, {"type": "cell", "criteria": "==", "value": f'"{texto}"',
                                                       "format": wb.add_format({"bg_color": fondo, "font_color": letra, "bold": True})})
        ws.conditional_format(5, 2, 4 + n_pa, 2, {"type": "data_bar", "bar_color": MATCHA, "bar_solid": True})
        for k, (cl, color) in enumerate([("A", MATCHA), ("B", CARAMELO), ("C", FRUTILLA)]):
            ws.write(5 + k, 8, f"Clase {cl}", F(bold=True, font_color="#FFFFFF", bg_color=color, align="center", border=1, border_color=color))
            ws.write_formula(5 + k, 9, f'=COUNTIF($F$6:$F${5+n_pa},"{cl}")', F(num_format='0" productos"', align="center", **cel), clases.count(cl))
        ch = wb.add_chart({"type": "column"})
        ch.add_series({"name": "Ingresos", "categories": ["Pareto ABC", 5, 1, 4 + n_pa, 1], "values": ["Pareto ABC", 5, 2, 4 + n_pa, 2],
                       "fill": {"color": MATCHA}, "gap": 50})
        lin = wb.add_chart({"type": "line"})
        lin.add_series({"name": "% acumulado", "categories": ["Pareto ABC", 5, 1, 4 + n_pa, 1], "values": ["Pareto ABC", 5, 4, 4 + n_pa, 4],
                        "y2_axis": True, "line": {"color": FRUTILLA, "width": 2.5},
                        "marker": {"type": "circle", "size": 6, "fill": {"color": FRUTILLA}, "border": {"color": FRUTILLA}}})
        ch.combine(lin)
        estilo(ch, "Pareto: ingresos por producto y % acumulado", w=720, h=340)
        ch.set_y_axis({"num_format": "#,##0", **grid})
        lin.set_y2_axis({"num_format": "0%", "max": 1, "min": 0})
        ws.insert_chart(10, 8, ch)
    ws.set_column(0, 0, 6, f_bg)
    ws.set_column(1, 1, 30, f_bg)
    ws.set_column(2, 5, 16, f_bg)

    # ================================================================== DASHBOARD INVENTARIO
    ws = ws_di
    lienzo(ws, 150, 25, 12)
    titulo(ws, f"{negocio} · Panel de inventario", "¿Cuánto bajó cada producto? Cambia las fechas amarillas y todo se recalcula.")
    ws.write(2, 1, "Desde", f_lbl)
    ws.write_datetime(2, 2, _dt(desde), f_in_date)
    ws.write(2, 4, "Hasta", f_lbl)
    ws.write_datetime(2, 5, _dt(hasta), f_in_date)
    ws.write(2, 7, "Celdas amarillas con letra azul = datos que puedes editar.", f_note)
    D, H = "$C$3", "$F$3"
    red = calcular_reduccion(prod, mov, d1, d2) if not prod.empty else pd.DataFrame()
    n_t = len(red)
    TI = 45
    first, last = TI + 2, TI + 1 + n_t
    t_row = lambda i: TI + 1 + i
    col_sum = lambda letra: f"SUM({letra}{first}:{letra}{last})" if n_t else "0"
    tot = lambda c: float(red[c].sum()) if n_t else 0.0
    kpi(ws, 4, 0, "Valor del inventario (a costo)", "=SUM(Inventario!$H:$H)", tot("valor_costo"), FMT_BS, CAFE)
    kpi(ws, 4, 4, "Valor a precio de venta", "=SUM(Inventario!$I:$I)", float((prod.stock * prod.precio).sum()) if n_t else 0.0, FMT_BS, MATCHA)
    kpi(ws, 4, 8, "Productos activos", '=COUNTIF(Inventario!$K:$K,"Sí")', int(prod.activo.sum()) if n_t else 0, FMT_INT, HIELO)
    kpi(ws, 4, 12, "Con stock bajo", '=COUNTIF(Inventario!$G:$G,"Stock bajo")', int((red.estado == "Stock bajo").sum()) if n_t else 0, FMT_INT, CARAMELO)
    kpi(ws, 7, 0, "Agotados", '=COUNTIF(Inventario!$G:$G,"Agotado")', int((red.estado == "Agotado").sum()) if n_t else 0, FMT_INT, FRUTILLA)
    kpi(ws, 7, 4, "Unidades vendidas (netas)", f"={col_sum('E')}", tot("ventas"), FMT_INT, MATCHA)
    kpi(ws, 7, 8, "Reducción total (unid.)", f"={col_sum('H')}", tot("reduccion"), FMT_INT, CAFE_CLARO)
    base = tot("stock_inicio") + tot("entradas")
    kpi(ws, 7, 12, "Reducción sobre lo disponible",
        f"=IF(({col_sum('C')}+{col_sum('D')})=0,0,{col_sum('H')}/({col_sum('C')}+{col_sum('D')}))",
        (tot("reduccion") / base) if base else 0, FMT_PCT, HIELO)
    ws.write(9, 0, "Gráficos", f_sec)
    ws.write(TI - 1, 0, "Detalle por producto en el período", f_sec)
    encabezados(ws, TI, ["Producto", "Categoría", "Stock al inicio", "Entradas", "Ventas netas", "Mermas, ajustes y traspasos",
                         "Stock al cierre", "Reducción (unid.)", "% de reducción", "Stock actual", "Stock mínimo",
                         "Estado", "Valor a costo (Bs.)"], alto=32)
    kd = lambda tipo, r: (f'SUMIFS(Kardex!$E:$E,Kardex!$C:$C,$A{r},Kardex!$D:$D,"{tipo}",'
                          f'Kardex!$A:$A,">="&{D},Kardex!$A:$A,"<="&{H})')
    for i, x in enumerate(red.itertuples(index=False) if n_t else []):
        r0 = t_row(i)
        r = r0 + 1
        ws.write(r0, 0, x.producto, f_txt)
        ws.write(r0, 1, x.categoria, f_txt)
        ws.write_formula(r0, 2, f'=J{r}-SUMIFS(Kardex!$E:$E,Kardex!$C:$C,$A{r},Kardex!$A:$A,">="&{D})', f_int, x.stock_inicio)
        ws.write_formula(r0, 3, f'={kd("Entrada", r)}+{kd("Inicial", r)}+{kd("Traspaso entrada", r)}', f_int, x.entradas)
        ws.write_formula(r0, 4, f'=-({kd("Venta", r)}+{kd("Anulación", r)})', f_int, x.ventas)
        ws.write_formula(r0, 5, f'=-({kd("Merma", r)}+{kd("Ajuste", r)}+{kd("Traspaso salida", r)})', f_int, x.mermas)
        ws.write_formula(r0, 6, f"=C{r}+D{r}-E{r}-F{r}", f_int, x.stock_cierre)
        ws.write_formula(r0, 7, f"=E{r}+F{r}", f_int, x.reduccion)
        ws.write_formula(r0, 8, f"=IF(C{r}+D{r}=0,0,H{r}/(C{r}+D{r}))", f_pct, x.pct_reduccion)
        ws.write_formula(r0, 9, f"=INDEX(Inventario!$E:$E,MATCH($A{r},Inventario!$A:$A,0))", f_int, x.stock_actual)
        ws.write_formula(r0, 10, f"=INDEX(Inventario!$F:$F,MATCH($A{r},Inventario!$A:$A,0))", f_int, x.stock_min)
        ws.write_formula(r0, 11, f'=IF(J{r}=0,"Agotado",IF(J{r}<=K{r},"Stock bajo","OK"))', f_center, x.estado)
        ws.write_formula(r0, 12, f"=J{r}*INDEX(Inventario!$D:$D,MATCH($A{r},Inventario!$A:$A,0))", f_bs, x.valor_costo)
    if n_t:
        rt = t_row(n_t)
        ft = F(bold=True, bg_color="#EFE4D3", num_format=FMT_INT, **cel)
        fb = F(bold=True, bg_color="#EFE4D3", num_format=FMT_BS, **cel)
        fp = F(bold=True, bg_color="#EFE4D3", num_format=FMT_PCT, **cel)
        ws.write(rt, 0, "TOTAL", F(bold=True, bg_color="#EFE4D3", **cel))
        ws.write(rt, 1, "", ft)
        for j, key in [(2, "stock_inicio"), (3, "entradas"), (4, "ventas"), (5, "mermas"), (6, "stock_cierre"), (7, "reduccion"), (9, "stock_actual")]:
            L = xl_col_to_name(j)
            ws.write_formula(rt, j, f"=SUM({L}{first}:{L}{last})", ft, tot(key))
        ws.write_formula(rt, 8, f"=IF(C{rt+1}+D{rt+1}=0,0,H{rt+1}/(C{rt+1}+D{rt+1}))", fp, (tot("reduccion") / base) if base else 0)
        ws.write(rt, 10, "", ft)
        ws.write(rt, 11, "", ft)
        ws.write_formula(rt, 12, f"=SUM(M{first}:M{last})", fb, tot("valor_costo"))
        _estado_fmt(wb, ws, t_row(0), 11, t_row(n_t - 1), 11)
        ws.conditional_format(t_row(0), 8, t_row(n_t - 1), 8, {"type": "data_bar", "bar_color": FRUTILLA, "bar_solid": True})
        ws.conditional_format(t_row(0), 9, t_row(n_t - 1), 9, {"type": "data_bar", "bar_color": MATCHA, "bar_solid": True})
    ws.set_column(0, 0, 28)
    ws.set_column(1, 1, 14)
    if n_t:
        refi = lambda c1, c2: ["Dashboard Inventario", t_row(0), c1, t_row(n_t - 1), c2]
        ch = wb.add_chart({"type": "bar"})
        ch.add_series({"name": "Stock al inicio", "categories": refi(0, 0), "values": refi(2, 2), "fill": {"color": CARAMELO}, "gap": 50})
        ch.add_series({"name": "Stock al cierre", "categories": refi(0, 0), "values": refi(6, 6), "fill": {"color": MATCHA}})
        estilo(ch, "Stock: inicio vs. cierre del período")
        ch.set_y_axis({"reverse": True})
        ch.set_x_axis(grid)
        ws.insert_chart(10, 0, ch)
        col = wb.add_chart({"type": "column"})
        col.add_series({"name": "Reducción (unid.)", "categories": refi(0, 0), "values": refi(7, 7), "fill": {"color": FRUTILLA},
                        "gap": 60, "data_labels": {"value": True, "font": {"size": 9}}})
        lin = wb.add_chart({"type": "line"})
        lin.add_series({"name": "% de reducción", "categories": refi(0, 0), "values": refi(8, 8), "y2_axis": True,
                        "line": {"color": CAFE, "width": 2.25},
                        "marker": {"type": "circle", "size": 6, "fill": {"color": CAFE}, "border": {"color": CAFE}}})
        col.combine(lin)
        estilo(col, "Cuánto bajó cada producto")
        col.set_y_axis(grid)
        lin.set_y2_axis({"num_format": "0%"})
        ws.insert_chart(10, 8, col)
        ch = wb.add_chart({"type": "column", "subtype": "stacked"})
        ch.add_series({"name": "Ventas netas", "categories": refi(0, 0), "values": refi(4, 4), "fill": {"color": MATCHA}, "gap": 55})
        ch.add_series({"name": "Mermas y ajustes", "categories": refi(0, 0), "values": refi(5, 5), "fill": {"color": FRUTILLA}})
        estilo(ch, "¿Por qué salió el stock?")
        ch.set_y_axis(grid)
        ws.insert_chart(26, 0, ch)
        ch = wb.add_chart({"type": "doughnut"})
        ch.add_series({"name": "Valor a costo", "categories": refi(0, 0), "values": refi(12, 12),
                       "points": [{"fill": {"color": PALETA[i % len(PALETA)]}} for i in range(n_t)],
                       "data_labels": {"percentage": True, "font": {"size": 9, "color": "#FFFFFF", "bold": True}}})
        estilo(ch, "¿Dónde está el dinero en inventario?")
        ch.set_hole_size(50)
        ws.insert_chart(26, 8, ch)

    # ================================================================== REPOSICIÓN
    ws = ws_rp
    lienzo(ws, 90, 14, 13)
    titulo(ws, f"{negocio} · Reposición inteligente",
           "Cuánto vendes por día, cuántos días te dura el stock y cuánto comprar para no quedarte sin producto.", 11)
    ws.write(2, 1, "Días a analizar", f_lbl)
    ws.write_number(2, 2, 30, f_in_num)
    ws.write(2, 4, "Cobertura objetivo (días)", f_lbl)
    ws.write_number(2, 5, int(dias_cob), f_in_num)
    ws.write(2, 7, "Fecha de corte", f_lbl)
    ws.write_datetime(2, 8, _dt(hasta), f_in_date)
    cob = calcular_cobertura(prod, mov, d2, 30, int(dias_cob)) if not prod.empty else pd.DataFrame()
    n_c = len(cob)
    HC = 9
    f1, l1 = HC + 2, HC + 1 + n_c
    kpi(ws, 4, 0, "Productos por reponer", f'=COUNTIF(G{f1}:G{l1},">0")' if n_c else "=0",
        int((cob.sugerido > 0).sum()) if n_c else 0, FMT_INT, CARAMELO)
    kpi(ws, 4, 4, "Inversión sugerida", f"=SUM(I{f1}:I{l1})" if n_c else "=0", float(cob.inversion.sum()) if n_c else 0.0, FMT_BS, MATCHA)
    kpi(ws, 4, 8, "Urgentes y de prioridad alta",
        f'=COUNTIF(J{f1}:J{l1},"Urgente")+COUNTIF(J{f1}:J{l1},"Alta")' if n_c else "=0",
        int(cob.prioridad.isin(["Urgente", "Alta"]).sum()) if n_c else 0, FMT_INT, FRUTILLA)
    encabezados(ws, HC, ["Producto", "Stock actual", "Stock mínimo", "Vendido (netas)", "Ventas por día", "Cobertura (días)",
                         "Sugerido comprar", "Costo unit. (Bs.)", "Inversión (Bs.)", "Prioridad"], alto=32)
    idx = lambda hoja_col, r: f"INDEX(Inventario!${hoja_col}:${hoja_col},MATCH($A{r},Inventario!$A:$A,0))"
    for i, x in enumerate(cob.itertuples(index=False) if n_c else []):
        r0 = HC + 1 + i
        r = r0 + 1
        ws.write(r0, 0, x.producto, f_txt)
        ws.write_formula(r0, 1, f"={idx('E', r)}", f_int, x.stock)
        ws.write_formula(r0, 2, f"={idx('F', r)}", f_int, x.stock_min)
        rango = 'Kardex!$A:$A,">="&($I$3-$C$3+1),Kardex!$A:$A,"<="&$I$3'
        ws.write_formula(r0, 3, (f'=-(SUMIFS(Kardex!$E:$E,Kardex!$C:$C,$A{r},Kardex!$D:$D,"Venta",{rango})'
                                 f'+SUMIFS(Kardex!$E:$E,Kardex!$C:$C,$A{r},Kardex!$D:$D,"Anulación",{rango}))'), f_int, x.vendido)
        ws.write_formula(r0, 4, f"=D{r}/$C$3", F(num_format="0.00", **cel), x.por_dia)
        ws.write_formula(r0, 5, f'=IF(E{r}=0,"Sin ventas",B{r}/E{r})', F(num_format="0.0", align="center", **cel),
                         x.cobertura if x.cobertura is not None else "Sin ventas")
        ws.write_formula(r0, 6, f"=MAX(0,ROUNDUP(E{r}*$F$3-B{r},0))", f_int, x.sugerido)
        ws.write_formula(r0, 7, f"={idx('D', r)}", f_bs, x.costo)
        ws.write_formula(r0, 8, f"=G{r}*H{r}", f_bs, x.inversion)
        ws.write_formula(r0, 9, f'=IF(B{r}=0,"Urgente",IF(OR(B{r}<=C{r},IF(E{r}>0,B{r}/E{r}<=3,FALSE)),"Alta",IF(G{r}>0,"Media","OK")))',
                         f_center, x.prioridad)
    if n_c:
        _estado_fmt(wb, ws, HC + 1, 9, HC + n_c, 9)
        ws.conditional_format(HC + 1, 6, HC + n_c, 6, {"type": "data_bar", "bar_color": CARAMELO, "bar_solid": True})
        alto = max(280, 46 * n_c)
        ch = wb.add_chart({"type": "bar"})
        cat = ["Reposición", HC + 1, 0, HC + n_c, 0]
        ch.add_series({"name": "Stock actual", "categories": cat, "values": ["Reposición", HC + 1, 1, HC + n_c, 1],
                       "fill": {"color": MATCHA}, "gap": 50})
        ch.add_series({"name": "Sugerido comprar", "categories": cat, "values": ["Reposición", HC + 1, 6, HC + n_c, 6],
                       "fill": {"color": CARAMELO}})
        estilo(ch, "Stock actual vs. lo que conviene comprar", w=760, h=alto)
        ch.set_y_axis({"reverse": True})
        ch.set_x_axis(grid)
        ws.insert_chart(HC + n_c + 3, 0, ch)
    ws.set_column(0, 0, 28, f_bg)
    ws.write(HC + n_c + 2, 0,
             "Prioridad: Urgente = agotado · Alta = en el mínimo o dura 3 días o menos · Media = conviene comprar · OK = sin acción.", f_note)

    # ================================================================== INSUMOS
    ws = ws_is
    lienzo(ws, 90, 14, 13)
    titulo(ws, f"{negocio} · Insumos",
           "Lo que realmente consumes al preparar: stock, costo por unidad, ritmo de consumo y compras sugeridas.", 11)
    ws.write(2, 1, "Cobertura objetivo (días)", f_lbl)
    ws.write_number(2, 3, int(dias_cob), f_in_num)
    ws.write(2, 5, "Consumo medido en los 30 días previos al corte; el stock es el actual.", f_note)
    cin = calcular_cobertura_insumos(ins, mins, d2, 30, int(dias_cob)) if not ins.empty else pd.DataFrame()
    n_i = len(cin)
    HI = 8
    fi, li = HI + 2, HI + 1 + n_i
    f_k4 = F(num_format='"Bs." #,##0.0000', **cel)
    kpi(ws, 4, 0, "Valor de insumos (a costo)", f"=SUM(G{fi}:G{li})" if n_i else "=0",
        float((cin.stock * cin.costo).sum()) if n_i else 0.0, FMT_BS, CAFE)
    kpi(ws, 4, 4, "Insumos en alerta", f'=COUNTIF(E{fi}:E{li},"Stock bajo")+COUNTIF(E{fi}:E{li},"Agotado")' if n_i else "=0",
        int(((cin.stock <= cin.stock_min)).sum()) if n_i else 0, FMT_INT, FRUTILLA)
    kpi(ws, 4, 8, "Inversión sugerida", f"=SUM(L{fi}:L{li})" if n_i else "=0",
        float(cin.inversion.sum()) if n_i else 0.0, FMT_BS, MATCHA)
    encabezados(ws, HI, ["Insumo", "Unidad", "Stock", "Mínimo", "Estado", "Costo unit. (Bs.)", "Valor (Bs.)",
                         "Consumo 30 días", "Consumo por día", "Días de stock", "Sugerido comprar", "Inversión (Bs.)"], alto=32)
    f_dec = F(num_format="#,##0.##", **cel)
    for i, x in enumerate(cin.itertuples(index=False) if n_i else []):
        r0 = HI + 1 + i
        r = r0 + 1
        est = "Agotado" if x.stock <= 0 else ("Stock bajo" if x.stock <= x.stock_min else "OK")
        ws.write(r0, 0, x.insumo, f_txt)
        ws.write(r0, 1, x.unidad, f_center)
        ws.write_number(r0, 2, x.stock, f_dec)
        ws.write_number(r0, 3, x.stock_min, f_dec)
        ws.write_formula(r0, 4, f'=IF(C{r}<=0,"Agotado",IF(C{r}<=D{r},"Stock bajo","OK"))', f_center, est)
        ws.write_number(r0, 5, x.costo, f_k4)
        ws.write_formula(r0, 6, f"=C{r}*F{r}", f_bs, x.stock * x.costo)
        ws.write_number(r0, 7, x.consumo, f_dec)
        ws.write_formula(r0, 8, f"=H{r}/30", F(num_format="#,##0.00", **cel), x.por_dia)
        ws.write_formula(r0, 9, f'=IF(I{r}=0,"Sin consumo",C{r}/I{r})', F(num_format="0.0", align="center", **cel),
                         x.cobertura if x.cobertura is not None else "Sin consumo")
        ws.write_formula(r0, 10, f"=MAX(0,ROUNDUP(I{r}*$D$3-C{r},0))", f_dec, x.sugerido)
        ws.write_formula(r0, 11, f"=K{r}*F{r}", f_bs, x.inversion)
    if n_i:
        _estado_fmt(wb, ws, HI + 1, 4, HI + n_i, 4)
        ws.conditional_format(HI + 1, 6, HI + n_i, 6, {"type": "data_bar", "bar_color": CARAMELO, "bar_solid": True})
        ch = wb.add_chart({"type": "doughnut"})
        ch.add_series({"name": "Valor a costo", "categories": ["Insumos", HI + 1, 0, HI + n_i, 0],
                       "values": ["Insumos", HI + 1, 6, HI + n_i, 6],
                       "points": [{"fill": {"color": PALETA[i % len(PALETA)]}} for i in range(n_i)],
                       "data_labels": {"percentage": True, "font": {"size": 9, "color": "#FFFFFF", "bold": True}}})
        estilo(ch, "¿Dónde está el dinero en insumos?", w=520, h=300)
        ch.set_hole_size(50)
        ws.insert_chart(HI + n_i + 3, 0, ch)
        ch = wb.add_chart({"type": "bar"})
        ch.add_series({"name": "Consumo 30 días", "categories": ["Insumos", HI + 1, 0, HI + n_i, 0],
                       "values": ["Insumos", HI + 1, 7, HI + n_i, 7], "fill": {"color": FRUTILLA}, "gap": 50})
        estilo(ch, "Consumo de los últimos 30 días", w=520, h=300, legend=None)
        ch.set_y_axis({"reverse": True})
        ch.set_x_axis(grid)
        ws.insert_chart(HI + n_i + 3, 6, ch)
    else:
        ws.merge_range(HI + 1, 0, HI + 3, 8, "Aún no hay insumos. Créalos en la app: Inventario → Insumos y recetas.",
                       F(italic=True, font_color=GRIS, bg_color="#FFFFFF", align="center", border=1, border_color=BORDE))
    ws.set_column(0, 0, 26, f_bg)

    # ================================================================== RECETAS
    ws = ws_rc
    lienzo(ws, 90, 14, 13)
    titulo(ws, f"{negocio} · Recetas y costo real por producto",
           "Cuánto cuesta preparar cada producto con el costo actual de tus insumos, y cuánto te queda de margen.", 11)
    if rec.empty:
        ws.merge_range(4, 0, 7, 8, "Aún no hay recetas. Créalas en la app: Inventario → Insumos y recetas.",
                       F(italic=True, font_color=GRIS, bg_color="#FFFFFF", align="center", border=1, border_color=BORDE))
    else:
        costo_i = ins.set_index("nombre").costo.to_dict()
        unidad_i = ins.set_index("nombre").unidad.to_dict()
        precio_p = prod_all.set_index("nombre").precio.to_dict()
        rec_s = rec.sort_values(["producto", "id"] if "id" in rec.columns else ["producto"]).reset_index(drop=True)
        HR2 = 4
        encabezados(ws, HR2, ["Producto", "Insumo", "Cantidad", "Unidad", "Costo unit. (Bs.)", "Costo (Bs.)"], alto=30)
        costo_por_prod = {}
        for i, x in enumerate(rec_s.itertuples(index=False)):
            r0 = HR2 + 1 + i
            r = r0 + 1
            cu = costo_i.get(x.insumo, 0.0)
            costo_por_prod[x.producto] = costo_por_prod.get(x.producto, 0.0) + x.cantidad * cu
            ws.write(r0, 0, x.producto, f_txt)
            ws.write(r0, 1, x.insumo, f_txt)
            ws.write_number(r0, 2, x.cantidad, f_dec)
            ws.write_formula(r0, 3, f"=INDEX(Insumos!$B:$B,MATCH($B{r},Insumos!$A:$A,0))", f_center, unidad_i.get(x.insumo, ""))
            ws.write_formula(r0, 4, f"=INDEX(Insumos!$F:$F,MATCH($B{r},Insumos!$A:$A,0))", f_k4, cu)
            ws.write_formula(r0, 5, f"=C{r}*E{r}", F(num_format='"Bs." #,##0.0000', **cel), x.cantidad * cu)
        n_rec = len(rec_s)
        productos_r = list(dict.fromkeys(rec_s.producto))
        encabezados(ws, HR2, ["Producto", "Precio de venta", "Costo de la receta", "Margen (Bs.)", "Margen %"], col0=7, alto=30)
        for i, p in enumerate(productos_r):
            r0 = HR2 + 1 + i
            r = r0 + 1
            pr, co = float(precio_p.get(p, 0.0)), costo_por_prod.get(p, 0.0)
            ws.write(r0, 7, p, f_txt)
            ws.write_number(r0, 8, pr, f_bs)
            ws.write_formula(r0, 9, f"=SUMIFS($F$6:$F${5+n_rec},$A$6:$A${5+n_rec},$H{r})", f_bs, co)
            ws.write_formula(r0, 10, f"=I{r}-J{r}", f_bs, pr - co)
            ws.write_formula(r0, 11, f"=IF(I{r}=0,0,K{r}/I{r})", f_pct, (pr - co) / pr if pr else 0)
        n_pr = len(productos_r)
        ws.conditional_format(HR2 + 1, 11, HR2 + n_pr, 11, {"type": "data_bar", "bar_color": MATCHA, "bar_solid": True})
        ch = wb.add_chart({"type": "column"})
        cat = ["Recetas", HR2 + 1, 7, HR2 + n_pr, 7]
        ch.add_series({"name": "Precio de venta", "categories": cat, "values": ["Recetas", HR2 + 1, 8, HR2 + n_pr, 8],
                       "fill": {"color": MATCHA}, "gap": 60})
        ch.add_series({"name": "Costo de la receta", "categories": cat, "values": ["Recetas", HR2 + 1, 9, HR2 + n_pr, 9],
                       "fill": {"color": CARAMELO}})
        lin = wb.add_chart({"type": "line"})
        lin.add_series({"name": "Margen %", "categories": cat, "values": ["Recetas", HR2 + 1, 11, HR2 + n_pr, 11],
                        "y2_axis": True, "line": {"color": CAFE, "width": 2.25},
                        "marker": {"type": "circle", "size": 6, "fill": {"color": CAFE}, "border": {"color": CAFE}}})
        ch.combine(lin)
        estilo(ch, "Precio, costo y margen por producto", w=700, h=320)
        ch.set_y_axis({"num_format": "#,##0", **grid})
        lin.set_y2_axis({"num_format": "0%"})
        ws.insert_chart(HR2 + max(n_rec, n_pr) + 3, 0, ch)
    ws.set_column(0, 0, 28, f_bg)
    ws.set_column(7, 7, 28, f_bg)

    # ================================================================== PORTADA
    ws = ws_po
    lienzo(ws, 60, 16, 12)
    ws.merge_range(0, 0, 0, 15, f"{negocio}", F(bold=True, font_size=30, font_color=CAFE, bg_color=CREMA))
    ws.set_row(0, 52)
    ws.merge_range(1, 0, 1, 15, f"{alcance + ' · ' if alcance else ''}Reporte del {desde:%d/%m/%Y} al {hasta:%d/%m/%Y} · generado el {generado}", f_sub)
    kpi(ws, 3, 0, "Ingresos", f"={DV}!{c_ing}", ing, FMT_BS, MATCHA)
    kpi(ws, 3, 4, "Utilidad neta", f"={DV}!{c_net}", neta, FMT_BS, CAFE)
    kpi(ws, 3, 8, "Margen neto", f"={DV}!{c_mar}", (neta / ing) if ing else 0, FMT_PCT, CARAMELO)
    kpi(ws, 3, 12, "Pedidos", f"={DV}!{c_ped}", ped, FMT_INT, HIELO)
    ws.write(6, 0, "Índice (toca un nombre para ir)", f_sec)
    indice = [("Dashboard Ventas", "KPIs, meta del período y 6 gráficos"),
              ("Resultados", "Estado de resultados mes a mes: ingresos, costos, gastos y utilidad neta"),
              ("Mapa de calor", "A qué hora y qué día se vende más"),
              ("Pareto ABC", "Qué productos sostienen tu negocio"),
              ("Cuentas", "Un renglón por pedido, con descuento y utilidad acumulada"),
              ("Detalle", "Un renglón por producto vendido"),
              ("Dashboard Inventario", "Cuánto bajó cada producto (fechas editables)"),
              ("Reposición", "Cuántos días te dura el stock y cuánto comprar"),
              ("Insumos", "Leche, café, hielo…: stock, costo, consumo y compras sugeridas"),
              ("Recetas", "Cuánto cuesta preparar cada producto y su margen real"),
              ("Inventario", "Existencias, estado y valor"), ("Kardex", "Todos los movimientos de stock"),
              ("Gastos", "Egresos del negocio"), ("Caja", "Aperturas, arqueos y diferencias de caja")]
    if multi:
        indice[1:1] = [("Sucursales", "Comparativo: ventas, utilidad y reparto entre sucursales")]
        indice += [("Stock por sucursal", "Dónde está cada producto hoy"), ("Traspasos", "Movimientos de stock entre sucursales")]
    f_link = F(font_color="#0563C1", underline=1, bold=True, bg_color=CREMA)
    for i, (hoja, desc_) in enumerate(indice):
        ws.write_url(7 + i, 0, f"internal:'{hoja}'!A1", f_link, string=hoja)
        ws.write(7 + i, 3, desc_, F(font_color=CAFE_CLARO))
    base_h = 7 + len(indice) + 1
    ws.write(base_h, 0, "Hallazgos al generar el reporte", f_sec)
    hall = []
    if agg:
        top = max(agg, key=lambda n: agg[n]["i"])
        hall.append(f"Producto estrella: {top} (Bs. {agg[top]['i']:,.2f} en ventas brutas).")
    if ped:
        hall.append(f"Día más fuerte: {dia_f} · hora pico: {hr_f}.")
        hall.append(f"Ticket promedio: Bs. {ing / ped:,.2f} · descuentos otorgados: Bs. {descu:,.2f}.")
    hall.append(f"Utilidad neta del período: Bs. {neta:,.2f}" + (f" ({neta / ing * 100:.1f}% de margen)." if ing else "."))
    if n_t and tot("reduccion"):
        rmax = red.loc[red.reduccion.idxmax()]
        hall.append(f"Producto que más bajó de stock: {rmax.producto} ({int(rmax.reduccion)} unidades).")
    if n_c:
        urg = cob[cob.prioridad.isin(["Urgente", "Alta"])]
        hall.append(f"Productos urgentes o de prioridad alta para reponer: {len(urg)}"
                    + (f" ({', '.join(urg.producto.head(3))}{'…' if len(urg) > 3 else ''})." if len(urg) else "."))
    if meta:
        hall.append(f"Cumplimiento de la meta: {ing / meta * 100:.0f}% (meta Bs. {meta:,.2f}).")
    for i, t in enumerate(hall):
        ws.write(base_h + 1 + i, 0, "•  " + t, F(font_color=CAFE))
    ws.write(base_h + 2 + len(hall), 0,
             "Los hallazgos son una foto del momento de generar el archivo; los demás números son fórmulas y se recalculan.", f_note)

    ws_po.activate()
    wb.close()
    return out.getvalue()
