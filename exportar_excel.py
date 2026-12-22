# Copyright (c) 2026 Juan Luis Barrancos (GitHub: ChanLixs-Eng). Todos los derechos reservados.
# Muestra de portafolio. Prohibido copiar, modificar o reutilizar sin autorización escrita del autor.
# Ver el archivo LICENSE.
"""
Exporta un lote de documentos leídos a un libro de Excel (.xlsx) con cuatro hojas:

- Facturas: una fila por documento, con su estado ("ok", "revisar" o "error").
- Detalle: una fila por ítem.
- Comprobaciones: cada cuenta que se rehízo y si cuadró.
- Resumen: totales por moneda, con fórmulas que leen la hoja Facturas (si se
  corrige una fila a mano, el resumen se actualiza solo).

Los importes se escriben como números (desde Decimal, sin pasar por float) y las
fechas como fechas, para poder sumar y filtrar. Los textos que vienen del
documento se guardan siempre como texto: aunque empiecen con "=", Excel no los
ejecuta como fórmula.
"""

from __future__ import annotations

import io
from datetime import date
from decimal import Decimal

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

_AZUL = PatternFill("solid", start_color="14335C")
_AMARILLO = PatternFill("solid", start_color="FFF6DD")
_ROJO = PatternFill("solid", start_color="FDE2E1")
_BLANCO_NEGRITA = Font(bold=True, color="FFFFFF")
_IMPORTE = "#,##0.00"
_FECHA = "dd/mm/yyyy"
_NOMBRE_TIPO = {"factura": "Factura", "recibo": "Recibo", "otro": "Otro"}
MAX_FILAS = 5000  # alcance de las fórmulas del resumen


def _escribir(hoja, fila: int, columna: int, valor, formato: str | None = None):
    """Escribe una celda. Los str se fuerzan a texto para que nunca se interpreten como fórmula."""
    celda = hoja.cell(row=fila, column=columna)
    if valor is None or valor == "":
        return celda
    celda.value = valor
    if isinstance(valor, str):
        celda.data_type = "s"
    elif formato:
        celda.number_format = formato
    return celda


def _numero(texto: str) -> Decimal | None:
    return Decimal(texto) if texto else None


def _fecha(texto: str) -> date | None:
    return date.fromisoformat(texto) if texto else None


def _encabezado(hoja, titulos: list[tuple[str, int]]) -> None:
    for columna, (titulo, ancho) in enumerate(titulos, start=1):
        celda = hoja.cell(row=1, column=columna, value=titulo)
        celda.font, celda.fill = _BLANCO_NEGRITA, _AZUL
        celda.alignment = Alignment(vertical="center", wrap_text=True)
        hoja.column_dimensions[get_column_letter(columna)].width = ancho
    hoja.row_dimensions[1].height = 30
    hoja.freeze_panes = "A2"


def construir_excel(resultados: list[dict]) -> bytes:
    """Devuelve el contenido del archivo .xlsx para la lista de resultados del extractor."""
    libro = Workbook()

    # --- Facturas -----------------------------------------------------------
    facturas = libro.active
    facturas.title = "Facturas"
    _encabezado(facturas, [("Archivo", 34), ("Estado", 10), ("Tipo", 10), ("Número", 10), ("Fecha", 12),
                           ("Emisor", 36), ("NIT emisor", 14), ("Cliente", 30), ("NIT/CI cliente", 15),
                           ("Moneda", 9), ("Subtotal", 13), ("Descuento", 12), ("Total", 13), ("Ítems", 7),
                           ("Cód. autorización", 36), ("Observaciones", 70), ("Leído con", 16)])
    for fila, r in enumerate(resultados, start=2):
        d = r["datos"]
        observaciones = r["error"] or " ".join(c["detalle"] for c in r["comprobaciones"] if not c["ok"])
        valores = [r["archivo"], r["estado"]]
        if d:
            valores += [_NOMBRE_TIPO[d["tipo_documento"]], d["numero"], _fecha(d["fecha_emision"]), d["emisor_nombre"],
                        d["emisor_nit"], d["cliente_nombre"], d["cliente_documento"], d["moneda"],
                        _numero(d["subtotal"]), _numero(d["descuento"]), _numero(d["total"]), len(d["items"]),
                        d["codigo_autorizacion"]]
        else:
            valores += [None] * 13
        valores += [observaciones, r["lector"]]
        for columna, valor in enumerate(valores, start=1):
            formato = _FECHA if columna == 5 else _IMPORTE if columna in (11, 12, 13) else None
            _escribir(facturas, fila, columna, valor, formato)
        facturas.cell(row=fila, column=16).alignment = Alignment(wrap_text=True, vertical="top")
        if r["estado"] != "ok":
            relleno = _ROJO if r["estado"] == "error" else _AMARILLO
            for columna in range(1, 18):
                facturas.cell(row=fila, column=columna).fill = relleno
    facturas.auto_filter.ref = f"A1:Q{max(len(resultados) + 1, 2)}"

    # --- Detalle ------------------------------------------------------------
    detalle = libro.create_sheet("Detalle")
    _encabezado(detalle, [("Archivo", 34), ("Número", 10), ("Emisor", 36), ("Ítem", 6), ("Descripción", 52),
                          ("Cantidad", 10), ("Precio unitario", 15), ("Descuento", 12), ("Subtotal", 13)])
    fila = 2
    for r in resultados:
        if not r["datos"]:
            continue
        for n, item in enumerate(r["datos"]["items"], start=1):
            valores = [r["archivo"], r["datos"]["numero"], r["datos"]["emisor_nombre"], n, item["descripcion"],
                       _numero(item["cantidad"]), _numero(item["precio_unitario"]), _numero(item["descuento"]),
                       _numero(item["subtotal"])]
            for columna, valor in enumerate(valores, start=1):
                _escribir(detalle, fila, columna, valor, _IMPORTE if columna >= 7 else None)
            fila += 1
    detalle.auto_filter.ref = f"A1:I{max(fila - 1, 2)}"

    # --- Comprobaciones -----------------------------------------------------
    comprobaciones = libro.create_sheet("Comprobaciones")
    _encabezado(comprobaciones, [("Archivo", 34), ("Comprobación", 32), ("Resultado", 11), ("Detalle", 100)])
    fila = 2
    for r in resultados:
        lineas = r["comprobaciones"] or [{"nombre": "Lectura", "ok": False, "detalle": r["error"] or ""}]
        for c in lineas:
            for columna, valor in enumerate([r["archivo"], c["nombre"], "cuadra" if c["ok"] else "revisar",
                                             c["detalle"]], start=1):
                celda = _escribir(comprobaciones, fila, columna, valor)
                if not c["ok"]:
                    celda.fill = _AMARILLO
            fila += 1
    comprobaciones.auto_filter.ref = f"A1:D{max(fila - 1, 2)}"

    # --- Resumen (fórmulas sobre la hoja Facturas) ----------------------------
    resumen = libro.create_sheet("Resumen")
    _encabezado(resumen, [("Moneda", 12), ("Documentos", 13), ("Total sin observaciones", 24),
                          ("Total por revisar", 20), ("Total general", 16)])
    estado, moneda, total = (f"Facturas!${c}$2:${c}${MAX_FILAS}" for c in "BJM")
    monedas = sorted({r["datos"]["moneda"] for r in resultados if r["datos"] and r["datos"]["moneda"]})
    for fila, codigo in enumerate(monedas, start=2):
        _escribir(resumen, fila, 1, codigo)
        resumen.cell(row=fila, column=2, value=f"=COUNTIF({moneda},$A{fila})")
        resumen.cell(row=fila, column=3, value=f'=SUMIFS({total},{moneda},$A{fila},{estado},"ok")')
        resumen.cell(row=fila, column=4, value=f'=SUMIFS({total},{moneda},$A{fila},{estado},"revisar")')
        resumen.cell(row=fila, column=5, value=f"=C{fila}+D{fila}")
        for columna in (3, 4, 5):
            resumen.cell(row=fila, column=columna).number_format = _IMPORTE
    pie = len(monedas) + 3
    _escribir(resumen, pie, 1, "Documentos leídos")
    resumen.cell(row=pie, column=2, value=f"=COUNTA(Facturas!$A$2:$A${MAX_FILAS})")
    for desplazamiento, nombre in enumerate(("ok", "revisar", "error"), start=1):
        _escribir(resumen, pie + desplazamiento, 1, f"Estado «{nombre}»")
        resumen.cell(row=pie + desplazamiento, column=2, value=f'=COUNTIF({estado},"{nombre}")')
    _escribir(resumen, pie + 5, 1, "Los totales salen de la hoja Facturas: si corriges allí un importe o un estado, "
                                   "este resumen se actualiza.").font = Font(italic=True, color="666666")

    libro.calculation.fullCalcOnLoad = True  # que Excel calcule las fórmulas al abrir
    salida = io.BytesIO()
    libro.save(salida)
    return salida.getvalue()
