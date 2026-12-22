# Copyright (c) 2026 Juan Luis Barrancos (GitHub: ChanLixs-Eng). Todos los derechos reservados.
# Muestra de portafolio. Prohibido copiar, modificar o reutilizar sin autorización escrita del autor.
# Ver el archivo LICENSE.
"""
Lector por reglas (sin IA): saca los datos de un PDF que trae texto.

Es el "modo simulado" del extractor: no llama a ninguna API. Lee el texto del
PDF con pypdf conservando las columnas y busca cada dato con expresiones
regulares. Entiende los cuatro formatos de facturas_ejemplo/ (factura clásica,
factura de servicios, ticket de rollo y recibo) y otros que usen rótulos
parecidos. No lee fotos ni PDF escaneados: eso lo hace el modo con IA.

Este módulo solo copia lo que encuentra, tal como está escrito. Dejar los
importes y fechas en formato único, y revisar las cuentas, es tarea de validacion.py.
"""

from __future__ import annotations

import io
import logging
import re

from validacion import ErrorDeLectura, sin_tildes

# pypdf avisa por consola de cada rareza de un PDF dañado; aquí ese caso ya se le informa al usuario.
logging.getLogger("pypdf").setLevel(logging.ERROR)

MAX_PAGINAS = 10
_IMPORTE = r"\d[\d.,]*"
_FIN_DE_TABLA = re.compile(r"(?i)^\s*(?:sub\s*-?\s*total|total|descuento|son\s*:)")

# Rótulo de cada columna de una tabla de ítems. El orden importa:
# "DESCRIPCIÓN" y "DESCUENTO" empiezan igual, así que la descripción se prueba antes.
_COLUMNAS = (
    ("codigo", r"c[oó]d"),
    ("cantidad", r"cant"),
    ("descripcion", r"descrip|concepto|detalle"),
    ("precio_unitario", r"precio|p\.?\s*unit|unitario"),
    ("descuento", r"desc|dcto"),
    ("subtotal", r"sub\s*-?\s*total|importe|total"),
)


def texto_del_pdf(contenido: bytes) -> str:
    """Texto del PDF, con las columnas separadas por espacios como se ven en la hoja."""
    from pypdf import PdfReader
    from pypdf.errors import PyPdfError

    try:
        lector = PdfReader(io.BytesIO(contenido))
        if lector.is_encrypted:
            raise ErrorDeLectura("El PDF está protegido con contraseña.")
        paginas = [p.extract_text(extraction_mode="layout") or "" for p in lector.pages[:MAX_PAGINAS]]
    except ErrorDeLectura:
        raise
    except (PyPdfError, ValueError, KeyError, IndexError, TypeError, AttributeError, RecursionError) as e:
        raise ErrorDeLectura("El archivo no es un PDF válido o está dañado.") from e
    texto = "\n".join(paginas)
    if len(re.sub(r"\s", "", texto)) < 20:
        raise ErrorDeLectura("El PDF no trae texto (parece escaneado): solo se puede leer en el modo con IA.")
    return texto


def _celdas(linea: str) -> list[str]:
    return [c for c in re.split(r"\s{2,}", linea.strip()) if c]


def _buscar(patron: str, texto: str) -> str:
    m = re.search(patron, texto, re.IGNORECASE | re.MULTILINE)
    return m.group(1).strip() if m else ""


def _clave_de_columna(rotulo: str) -> str | None:
    for clave, patron in _COLUMNAS:
        if re.match(patron, rotulo.strip(), re.IGNORECASE):
            return clave
    return None


def _items_de_tabla(lineas: list[str], notas: list[str]) -> list[dict]:
    """Ítems de una tabla con fila de títulos (Cantidad, Descripción, Precio...)."""
    for i, linea in enumerate(lineas):
        claves = [_clave_de_columna(c) for c in _celdas(linea)]
        if "descripcion" in claves and len(claves) >= 3 and None not in claves:
            break
    else:
        return []

    items = []
    for linea in lineas[i + 1:]:
        if _FIN_DE_TABLA.match(linea):
            break
        celdas = _celdas(linea)
        if not celdas:
            continue
        if len(celdas) != len(claves):
            notas.append(f"No pude separar en columnas esta fila de la tabla: «{' | '.join(celdas)}».")
            continue
        items.append(dict(zip(claves, celdas)))
    return items


def _items_de_ticket(lineas: list[str]) -> list[dict]:
    """Ítems de un ticket: la descripción en un renglón y debajo "2 x 65.00     130.00"."""
    patron = re.compile(rf"^\s*(\d+(?:[.,]\d+)?)\s*[xX]\s*({_IMPORTE})\s+({_IMPORTE})\s*$")
    items = []
    for i, linea in enumerate(lineas):
        m = patron.match(linea)
        anterior = next((l.strip() for l in reversed(lineas[:i]) if l.strip()), "")
        if m and anterior and not patron.match(anterior):
            items.append({"descripcion": anterior, "cantidad": m.group(1), "precio_unitario": m.group(2),
                          "subtotal": m.group(3)})
    return items


def extraer_de_texto(texto: str) -> dict:
    """Busca cada dato en el texto de un documento. Devuelve los valores tal como están escritos."""
    lineas = texto.splitlines()
    plano = sin_tildes(texto)  # para buscar rótulos sin depender de las tildes
    notas: list[str] = []

    es_recibo = re.search(r"(?i)\brecibo\b", plano) and not re.search(r"(?i)\bfactura\b", plano)
    tipo = "recibo" if es_recibo else "factura" if re.search(r"(?i)\bfactura\b", plano) else "otro"

    primera = next((l for l in lineas if l.strip()), "")
    emisor = _celdas(primera)[0] if primera.strip() else ""

    # "NIT: 123" o "NIT 123" del emisor, pero no "NIT/CI/CEX:" ni "NIT cliente:", que son del comprador.
    nit = _buscar(r"\bNIT(?![/\w]|\s+cliente)\s*:?\s*(\d{5,15})\b", plano)
    numero = _buscar(r"\b(?:factura|recibo)\s*(?:nro\.?|n[°ºo]\.?|#)\s*:?\s*(\d+)\b", texto)

    codigo = ""
    for i, linea in enumerate(lineas):
        if re.search(r"(?i)cod(?:igo|\.)?\s*(?:de\s+)?autorizacion", sin_tildes(linea)):
            # El código puede ir en el mismo renglón o debajo. Se reconoce por ser una
            # tira larga de mayúsculas y cifras con al menos una cifra (no una palabra).
            cercanas = " ".join([linea.split(":", 1)[-1]] + lineas[i + 1:i + 3])
            m = re.search(r"\b(?=[0-9A-Z]*\d)[0-9A-Z]{12,}\b", cercanas)
            codigo = m.group(0) if m else ""
            break

    fecha = _buscar(r"\bFecha(?:\s+de\s+emision)?\s*:\s*(.+?)(?:\s{2,}|$)", plano)
    if not fecha:  # sin rótulo: "Cochabamba, 1 de junio de 2026"
        fecha = _buscar(r"\b(\d{1,2}\s+de\s+[a-z]+\s+(?:de\s+|del\s+)?\d{4}|\d{1,2}/\d{1,2}/\d{4})\b", plano)

    cliente = _buscar(r"^\s*(?:Nombre\s*/\s*Raz[oó]n\s+Social|Se[ñn]or(?:\(es\)|es)?|Cliente|Recib[ií]\s+de)\s*:\s*"
                      r"(.+?)(?:\s{2,}|$)", texto)
    documento = _buscar(r"^\s*(?:NIT\s*/\s*CI(?:\s*/\s*CEX)?|NIT\s+(?:del\s+)?cliente|C\.?\s?I\.?)\s*:\s*([\w-]+)", plano)

    subtotal = _buscar(rf"^\s*sub\s*-?\s*total\b[^\d\n]*({_IMPORTE})\s*$", plano)
    descuento = _buscar(rf"^\s*descuento\b[^\d\n]*({_IMPORTE})\s*$", plano)
    total = _buscar(rf"^\s*total(?:\s+a\s+pagar)?\b[^\d\n]*({_IMPORTE})\s*$", plano)
    if not total:  # recibo sin la palabra "total": el importe va suelto, "Bs 2.400,00"
        total = _buscar(rf"\bBs\.?\s*({_IMPORTE})", plano)

    items = _items_de_tabla(lineas, notas) or _items_de_ticket(lineas)
    if not items:
        concepto = _buscar(r"^\s*(?:Por\s+)?concepto(?:\s+de)?\s*:\s*(.+?)\s*$", texto)
        if concepto:
            items = [{"descripcion": concepto, "subtotal": total}]

    if re.search(r"(?i)\bBs\b|bolivianos", plano):
        moneda = "BOB"
    elif re.search(r"(?i)\$us|\bUSD\b|dolares", plano):
        moneda = "USD"
    else:
        moneda = ""

    return {
        "tipo_documento": tipo, "emisor_nombre": emisor, "emisor_nit": nit, "numero": numero,
        "codigo_autorizacion": codigo, "fecha_emision": fecha, "cliente_nombre": cliente,
        "cliente_documento": documento, "moneda": moneda, "items": items, "subtotal": subtotal,
        "descuento": descuento, "total": total, "notas_de_lectura": notas,
    }


def extraer(contenido: bytes) -> dict:
    return extraer_de_texto(texto_del_pdf(contenido))
