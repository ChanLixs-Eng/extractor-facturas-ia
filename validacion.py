# Copyright (c) 2026 Juan Luis Barrancos (GitHub: ChanLixs-Eng). Todos los derechos reservados.
# Muestra de portafolio. Prohibido copiar, modificar o reutilizar sin autorización escrita del autor.
# Ver el archivo LICENSE.
"""
Normalización y comprobación de los datos extraídos de una factura o recibo.

Quien lee el documento (Claude o el lector por reglas) solo copia lo que ve.
Este módulo hace el resto, sin IA y con decimal.Decimal (nunca float):

- Deja importes, cantidades, fechas y números en un formato único.
- Vuelve a hacer las cuentas del documento (cantidad x precio, suma de ítems,
  subtotal menos descuento) y marca "revisar" lo que no cuadra.
- Detecta documentos repetidos dentro del mismo lote.

Un campo vacío ("") significa que el documento no muestra ese dato.
"""

from __future__ import annotations

import re
import unicodedata
from datetime import date
from decimal import ROUND_HALF_UP, Decimal

CENTAVO = Decimal("0.01")
TOLERANCIA = Decimal("0.01")  # diferencia máxima aceptada al rehacer una cuenta

TIPOS = ("factura", "recibo", "otro")
CAMPOS_ITEM = ("descripcion", "cantidad", "precio_unitario", "descuento", "subtotal")
CAMPOS = ("tipo_documento", "emisor_nombre", "emisor_nit", "numero", "codigo_autorizacion", "fecha_emision",
          "cliente_nombre", "cliente_documento", "moneda", "items", "subtotal", "descuento", "total")
MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre",
         "octubre", "noviembre", "diciembre"]
DUPLICADO = "Posible duplicado"


class ErrorDeLectura(Exception):
    """El documento no se pudo leer. El mensaje se le muestra al usuario tal cual."""


# ---------------------------------------------------------------------------
# Importes y cantidades
# ---------------------------------------------------------------------------

_SIMBOLOS = re.compile(r"(?i)bs\.?|bob|usd|\$us\.?|us\$|\$|\s|\u00a0")


def a_decimal(texto, miles_con_punto: bool = True) -> Decimal | None:
    """Convierte un importe escrito de cualquier forma habitual en Decimal. None si no es un número.

    "1.250,50", "1,250.50", "Bs 1250.5" y "1 250,50" son todos 1250.50.

    Con un solo separador hay un caso ambiguo: "1.250" puede ser mil doscientos
    cincuenta o uno coma veinticinco. Regla: si el separador va seguido de
    exactamente tres cifras y la parte entera no es cero, es separador de miles.
    `miles_con_punto=False` desactiva esa regla para el punto; se usa con la
    salida de Claude, a quien se le pide el punto siempre como separador decimal.
    """
    t = _SIMBOLOS.sub("", str(texto if texto is not None else ""))
    negativo = t.startswith("-") or (t.startswith("(") and t.endswith(")"))
    t = t.strip("-()").rstrip(".,")
    if not re.fullmatch(r"\d[\d.,]*", t):
        return None

    puntos, comas = t.count("."), t.count(",")
    if puntos and comas:
        decimal, miles = (".", ",") if t.rfind(".") > t.rfind(",") else (",", ".")
        if t.count(decimal) > 1:
            return None
        t = t.replace(miles, "").replace(decimal, ".")
    elif puntos or comas:
        sep = "." if puntos else ","
        grupos = t.split(sep)
        if len(grupos) > 2:  # 1.250.000: solo puede ser separador de miles
            if not all(len(g) == 3 for g in grupos[1:]):
                return None
            t = "".join(grupos)
        else:
            entero, resto = grupos
            regla_de_miles = miles_con_punto or sep == ","
            if regla_de_miles and len(resto) == 3 and len(entero) <= 3 and entero.strip("0"):
                t = entero + resto
            else:
                t = f"{entero}.{resto}"
    valor = Decimal(t)
    return -valor if negativo else valor


def texto_importe(valor: Decimal | None) -> str:
    """Decimal -> "1250.50". Dos decimales, o más si el original los traía (p. ej. un precio de 0.955)."""
    if valor is None:
        return ""
    redondeado = valor.quantize(CENTAVO, rounding=ROUND_HALF_UP)
    return f"{redondeado}" if redondeado == valor else format(valor.normalize(), "f")


def texto_cantidad(valor: Decimal | None) -> str:
    """Decimal -> "12" o "1.5" (sin ceros de relleno)."""
    if valor is None:
        return ""
    return str(int(valor)) if valor == valor.to_integral_value() else format(valor.normalize(), "f")


def formato_bs(valor: Decimal | str) -> str:
    """Para mostrar: 1250.5 -> "1.250,50"."""
    d = Decimal(valor).quantize(CENTAVO, rounding=ROUND_HALF_UP)
    return f"{d:,.2f}".replace(",", "#").replace(".", ",").replace("#", ".")


# ---------------------------------------------------------------------------
# Fechas y textos
# ---------------------------------------------------------------------------

def sin_tildes(texto: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", texto) if unicodedata.category(c) != "Mn")


_MES = "|".join(MESES + ["setiembre"])
_FECHAS = (
    (re.compile(r"\b(\d{4})-(\d{1,2})-(\d{1,2})\b"), lambda m: (m[1], m[2], m[3])),
    (re.compile(r"\b(\d{1,2})[/.-](\d{1,2})[/.-](\d{4}|\d{2})\b"), lambda m: (m[3], m[2], m[1])),
    (re.compile(rf"\b(\d{{1,2}})\s+de\s+({_MES})\s+(?:de\s+|del\s+)?(\d{{4}})\b"),
     lambda m: (m[3], 9 if m[2] == "setiembre" else MESES.index(m[2]) + 1, m[1])),
)


def normalizar_fecha(texto) -> str:
    """Primera fecha que aparece en el texto, como AAAA-MM-DD. "" si no hay ninguna válida.

    Entiende 2026-03-14, 14/03/2026, 14-03-26 y "14 de marzo de 2026". Con barras
    se asume día/mes/año, que es como se escribe en Bolivia.
    """
    t = sin_tildes(str(texto or "")).lower()
    candidatas = []
    for patron, partes in _FECHAS:
        for m in patron.finditer(t):
            anio, mes, dia = (int(x) for x in partes(m))
            candidatas.append((m.start(), anio + 2000 if anio < 100 else anio, mes, dia))
    for _, anio, mes, dia in sorted(candidatas):
        try:
            return date(anio, mes, dia).isoformat()
        except ValueError:  # 31/02/2026 y parecidos
            continue
    return ""


def _limpio(valor) -> str:
    return re.sub(r"\s+", " ", str(valor if valor is not None else "")).strip()


def _numero_de_documento(valor) -> str:
    t = re.sub(r"(?i)^(?:n[°ºo]\.?|nro\.?|#)\s*", "", _limpio(valor))
    return (t.lstrip("0") or "0") if t.isdigit() else t


def _moneda(valor) -> str:
    t = sin_tildes(_limpio(valor)).upper().rstrip(".")
    if t in ("BS", "BOB", "BOLIVIANOS", "BOLIVIANO"):
        return "BOB"
    if t in ("USD", "$US", "US$", "$", "DOLARES", "DOLAR"):
        return "USD"
    return t[:3] if re.fullmatch(r"[A-Z]{3}", t) else ""


# ---------------------------------------------------------------------------
# Normalización de un documento
# ---------------------------------------------------------------------------

def normalizar_documento(crudo: dict, miles_con_punto: bool = True) -> tuple[dict, list[str]]:
    """Pasa lo que devolvió un lector al formato único. Devuelve (documento, notas).

    Las notas avisan de valores que el lector entregó pero no se pudieron
    interpretar; cada nota deja el documento en estado "revisar".
    """
    notas: list[str] = []

    def importe(valor, nombre: str) -> str:
        if not _limpio(valor):
            return ""
        d = a_decimal(valor, miles_con_punto)
        if d is None:
            notas.append(f"No pude interpretar {nombre}: «{_limpio(valor)}».")
        return texto_importe(d)

    def cantidad(valor, nombre: str) -> str:
        if not _limpio(valor):
            return ""
        d = a_decimal(valor, miles_con_punto)
        if d is None:
            notas.append(f"No pude interpretar {nombre}: «{_limpio(valor)}».")
        return texto_cantidad(d)

    tipo = sin_tildes(_limpio(crudo.get("tipo_documento"))).lower()
    fecha_cruda = _limpio(crudo.get("fecha_emision"))
    fecha = normalizar_fecha(fecha_cruda)
    if fecha_cruda and not fecha:
        notas.append(f"No pude interpretar la fecha: «{fecha_cruda}».")

    items = []
    for n, item in enumerate(crudo.get("items") or [], start=1):
        if not isinstance(item, dict):
            continue
        normalizado = {
            "descripcion": _limpio(item.get("descripcion")),
            "cantidad": cantidad(item.get("cantidad"), f"la cantidad del ítem {n}"),
            "precio_unitario": importe(item.get("precio_unitario"), f"el precio del ítem {n}"),
            "descuento": importe(item.get("descuento"), f"el descuento del ítem {n}"),
            "subtotal": importe(item.get("subtotal"), f"el subtotal del ítem {n}"),
        }
        if any(normalizado.values()):
            items.append(normalizado)

    documento = {
        "tipo_documento": tipo if tipo in TIPOS else "otro",
        "emisor_nombre": _limpio(crudo.get("emisor_nombre")),
        "emisor_nit": re.sub(r"[\s.]", "", _limpio(crudo.get("emisor_nit"))),
        "numero": _numero_de_documento(crudo.get("numero")),
        "codigo_autorizacion": _limpio(crudo.get("codigo_autorizacion")),
        "fecha_emision": fecha,
        "cliente_nombre": _limpio(crudo.get("cliente_nombre")),
        "cliente_documento": re.sub(r"[\s.]", "", _limpio(crudo.get("cliente_documento"))),
        "moneda": _moneda(crudo.get("moneda")),
        "items": items,
        "subtotal": importe(crudo.get("subtotal"), "el subtotal"),
        "descuento": importe(crudo.get("descuento"), "el descuento"),
        "total": importe(crudo.get("total"), "el total"),
    }
    for nota in crudo.get("notas_de_lectura") or []:
        if _limpio(nota):
            notas.append(_limpio(nota))
    return documento, notas


# ---------------------------------------------------------------------------
# Comprobaciones
# ---------------------------------------------------------------------------

def _d(texto: str) -> Decimal | None:
    return Decimal(texto) if texto else None


def _cuadra(a: Decimal, b: Decimal) -> bool:
    return abs(a - b) <= TOLERANCIA


def comprobar(doc: dict, notas: list[str] | None = None) -> list[dict]:
    """Rehace las cuentas del documento. Devuelve una lista de {"nombre", "ok", "detalle"}.

    Una comprobación solo aparece si el documento trae los datos para hacerla.
    """
    resultado: list[dict] = []

    def anotar(nombre: str, ok: bool, detalle: str) -> None:
        resultado.append({"nombre": nombre, "ok": ok, "detalle": detalle})

    etiquetas = {"numero": "el número", "fecha_emision": "la fecha", "emisor_nombre": "el emisor", "total": "el total"}
    faltan = [texto for campo, texto in etiquetas.items() if not doc[campo]]
    anotar("Datos obligatorios", not faltan,
           f"Falta {', '.join(faltan)}." if faltan else "Tiene número, fecha, emisor y total.")

    nit = doc["emisor_nit"]
    if nit:
        anotar("NIT del emisor", nit.isdigit(),
               "Solo tiene dígitos." if nit.isdigit() else f"«{nit}» tiene caracteres que no son dígitos.")
    elif doc["tipo_documento"] == "factura":
        anotar("NIT del emisor", False, "La factura no muestra el NIT del emisor.")

    items = doc["items"]
    if not items:
        anotar("Detalle de ítems", False, "No se encontró ningún ítem.")

    errores, revisados = [], 0
    for n, item in enumerate(items, start=1):
        cantidad, precio, subtotal = _d(item["cantidad"]), _d(item["precio_unitario"]), _d(item["subtotal"])
        if cantidad is None or precio is None or subtotal is None:
            continue
        revisados += 1
        descuento = _d(item["descuento"]) or Decimal(0)
        esperado = (cantidad * precio - descuento).quantize(CENTAVO, rounding=ROUND_HALF_UP)
        if not _cuadra(esperado, subtotal):
            cuenta = f"{texto_cantidad(cantidad)} × {formato_bs(precio)}"
            if descuento:
                cuenta += f" − {formato_bs(descuento)}"
            errores.append(f"Ítem {n}: {cuenta} = {formato_bs(esperado)}, pero el documento dice {formato_bs(subtotal)}.")
    if revisados:
        anotar("Cantidad × precio de cada ítem", not errores,
               " ".join(errores) if errores else f"Cuadra en los {revisados} ítems que traen cantidad y precio.")

    subtotal, total = _d(doc["subtotal"]), _d(doc["total"])
    descuento = _d(doc["descuento"]) or Decimal(0)
    if items and all(item["subtotal"] for item in items):
        suma = sum((Decimal(item["subtotal"]) for item in items), Decimal(0))
        if subtotal is not None:
            ok = _cuadra(suma, subtotal)
            anotar("Suma de los ítems", ok, f"Los ítems suman {formato_bs(suma)}" + (
                " y coincide con el subtotal." if ok else f", pero el subtotal dice {formato_bs(subtotal)}."))
        elif total is not None:
            ok = _cuadra(suma - descuento, total)
            anotar("Suma de los ítems", ok, f"Los ítems suman {formato_bs(suma - descuento)}" + (
                " y coincide con el total." if ok else f", pero el total dice {formato_bs(total)}."))

    if subtotal is not None and total is not None:
        ok = _cuadra(subtotal - descuento, total)
        anotar("Subtotal − descuento = total", ok,
               f"{formato_bs(subtotal)} − {formato_bs(descuento)} = {formato_bs(subtotal - descuento)}" + (
                   "." if ok else f", pero el total dice {formato_bs(total)}."))

    for nota in notas or []:
        anotar("Lectura", False, nota)
    return resultado


def estado_de(comprobaciones: list[dict]) -> str:
    return "ok" if all(c["ok"] for c in comprobaciones) else "revisar"


# ---------------------------------------------------------------------------
# Lote: duplicados y resumen
# ---------------------------------------------------------------------------

def marcar_duplicados(resultados: list[dict]) -> None:
    """Marca "revisar" los documentos con el mismo emisor, tipo y número que uno anterior del lote.

    Se puede llamar varias veces sobre la misma lista: primero quita las marcas previas.
    """
    vistos: dict[tuple, str] = {}
    for r in resultados:
        if r["estado"] == "error":
            continue
        r["comprobaciones"] = [c for c in r["comprobaciones"] if c["nombre"] != DUPLICADO]
        doc = r["datos"]
        emisor = doc["emisor_nit"] or sin_tildes(doc["emisor_nombre"]).lower()
        if emisor and doc["numero"]:
            clave = (emisor, doc["tipo_documento"], doc["numero"])
            if clave in vistos:
                r["comprobaciones"].append({"nombre": DUPLICADO, "ok": False,
                                            "detalle": f"Mismo emisor y número que «{vistos[clave]}»."})
            else:
                vistos[clave] = r["archivo"]
        r["estado"] = estado_de(r["comprobaciones"])


def resumir(resultados: list[dict]) -> dict:
    """Totales del lote, calculados con Decimal. Los importes se suman por moneda."""
    por_moneda: dict[str, dict] = {}
    for r in resultados:
        if r["estado"] == "error" or not r["datos"]["total"]:
            continue
        fila = por_moneda.setdefault(r["datos"]["moneda"] or "sin moneda",
                                     {"documentos": 0, "ok": Decimal(0), "revisar": Decimal(0)})
        fila["documentos"] += 1
        fila[r["estado"]] += Decimal(r["datos"]["total"])
    return {
        "documentos": len(resultados),
        "ok": sum(r["estado"] == "ok" for r in resultados),
        "revisar": sum(r["estado"] == "revisar" for r in resultados),
        "error": sum(r["estado"] == "error" for r in resultados),
        "totales": [{"moneda": moneda, "documentos": fila["documentos"],
                     "total_ok": texto_importe(fila["ok"]), "total_revisar": texto_importe(fila["revisar"])}
                    for moneda, fila in sorted(por_moneda.items())],
    }
