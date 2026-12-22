# Copyright (c) 2026 Juan Luis Barrancos (GitHub: ChanLixs-Eng). Todos los derechos reservados.
# Muestra de portafolio. Prohibido copiar, modificar o reutilizar sin autorización escrita del autor.
# Ver el archivo LICENSE.
"""
Dibuja los documentos de ejemplo de la carpeta facturas_ejemplo/.

Los datos salen de facturas_ejemplo/esperado.json (empresas, personas y NIT ficticios).
Hay cuatro formatos de PDF distintos a propósito (factura clásica, factura de
servicios, ticket de rollo y recibo) y una imagen que imita la foto de un recibo.

De cada PDF guarda además una imagen en facturas_ejemplo/vistas/, que es la que
la página web muestra al lado de los datos.

Los archivos ya vienen generados en el repositorio; este script solo hace falta
para volver a crearlos. Necesita tres paquetes que el extractor no usa:

    pip install reportlab pillow pypdfium2
    python generar_ejemplos.py
"""

from __future__ import annotations

import json
import random
import shutil
from datetime import date
from decimal import Decimal
from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas

BASE = Path(__file__).resolve().parent
CARPETA = BASE / "facturas_ejemplo"
MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre",
         "octubre", "noviembre", "diciembre"]
AVISO = "Documento ficticio para demostración. No tiene validez tributaria."
AZUL = colors.HexColor("#14335c")
GRIS = colors.HexColor("#666666")


def miles(importe: str, estilo: str) -> str:
    """"1250.50" -> "1,250.50" (estilo "punto") o "1.250,50" (estilo "coma")."""
    texto = f"{Decimal(importe):,.2f}"
    if estilo == "coma":
        texto = texto.replace(",", "#").replace(".", ",").replace("#", ".")
    return texto


def fecha_larga(iso: str) -> str:
    f = date.fromisoformat(iso)
    return f"{f.day} de {MESES[f.month - 1]} de {f.year}"


def fecha_corta(iso: str) -> str:
    f = date.fromisoformat(iso)
    return f"{f.day:02d}/{f.month:02d}/{f.year}"


def nuevo_pdf(ruta: Path, tamano, titulo: str) -> canvas.Canvas:
    # invariant=1: el mismo contenido produce siempre el mismo archivo (sin fecha de creación).
    c = canvas.Canvas(str(ruta), pagesize=tamano, invariant=1)
    c.setTitle(titulo)
    c.setAuthor("Juan Luis Barrancos (datos ficticios)")
    return c


# ---------------------------------------------------------------------------
# Plantilla 1: factura clásica en hoja carta, con tabla de seis columnas
# ---------------------------------------------------------------------------

def factura_clasica(ruta: Path, d: dict, p: dict) -> None:
    ancho, alto = letter
    c = nuevo_pdf(ruta, letter, f"Factura {d['numero']}")
    izq, der = 45, ancho - 45

    c.setFillColor(AZUL)
    c.setFont("Helvetica-Bold", 16)
    c.drawString(izq, alto - 62, d["emisor_nombre"])
    c.setFillColor(GRIS)
    c.setFont("Helvetica", 9)
    for i, linea in enumerate(["Casa matriz"] + p["direccion"]):
        c.drawString(izq, alto - 78 - i * 12, linea)

    # Recuadro con los datos fiscales
    c.setStrokeColor(AZUL)
    c.roundRect(der - 215, alto - 112, 215, 66, 6)
    c.setFillColor(colors.black)
    filas = [("NIT:", d["emisor_nit"]), ("FACTURA N°:", d["numero"]), ("CÓD. AUTORIZACIÓN:", "")]
    for i, (rotulo, valor) in enumerate(filas):
        y = alto - 62 - i * 14
        c.setFont("Helvetica-Bold", 9)
        c.drawString(der - 205, y, rotulo)
        c.setFont("Helvetica", 9)
        c.drawRightString(der - 10, y, valor)
    c.setFont("Helvetica", 8)
    c.drawString(der - 205, alto - 104, d["codigo_autorizacion"])

    c.setFont("Helvetica-Bold", 15)
    c.drawCentredString(ancho / 2, alto - 142, "FACTURA")
    c.setFont("Helvetica", 8.5)
    c.drawCentredString(ancho / 2, alto - 155, "(Con Derecho a Crédito Fiscal)")

    y = alto - 185
    for rotulo, valor in (("Fecha:", fecha_corta(d["fecha_emision"])),
                          ("Nombre/Razón Social:", d["cliente_nombre"]),
                          ("NIT/CI/CEX:", d["cliente_documento"])):
        c.setFont("Helvetica-Bold", 9.5)
        c.drawString(izq, y, rotulo)
        c.setFont("Helvetica", 9.5)
        c.drawString(izq + 115, y, valor)
        y -= 15

    # Tabla
    y -= 10
    x_cod, x_cant, x_desc, x_precio, x_dcto, x_sub = izq + 6, izq + 110, izq + 122, der - 150, der - 80, der - 6
    c.setFillColor(AZUL)
    c.rect(izq, y - 6, der - izq, 20, stroke=0, fill=1)
    c.setFillColor(colors.white)
    c.setFont("Helvetica-Bold", 8.5)
    c.drawString(x_cod, y, "CÓDIGO")
    c.drawRightString(x_cant, y, "CANTIDAD")
    c.drawString(x_desc, y, "DESCRIPCIÓN")
    c.drawRightString(x_precio, y, "PRECIO UNITARIO")
    c.drawRightString(x_dcto, y, "DESCUENTO")
    c.drawRightString(x_sub, y, "SUBTOTAL")
    c.setFillColor(colors.black)
    c.setFont("Helvetica", 9.5)
    y -= 22
    for codigo, item in zip(p["codigos"], d["items"]):
        c.drawString(x_cod, y, codigo)
        c.drawRightString(x_cant, y, item["cantidad"])
        c.drawString(x_desc, y, item["descripcion"])
        c.drawRightString(x_precio, y, miles(item["precio_unitario"], "punto"))
        c.drawRightString(x_dcto, y, miles(item["descuento"], "punto"))
        c.drawRightString(x_sub, y, miles(item["subtotal"], "punto"))
        c.setStrokeColor(colors.HexColor("#dddddd"))
        c.line(izq, y - 6, der, y - 6)
        y -= 19

    y -= 8
    for rotulo, valor, negrita in (("SUBTOTAL Bs", d["subtotal"], False), ("DESCUENTO Bs", d["descuento"], False),
                                   ("TOTAL Bs", d["total"], True)):
        c.setFont("Helvetica-Bold" if negrita else "Helvetica", 10.5 if negrita else 9.5)
        c.drawRightString(x_dcto, y, rotulo)
        c.drawRightString(x_sub, y, miles(valor, "punto"))
        y -= 16

    y -= 6
    c.setFont("Helvetica", 9.5)
    c.drawString(izq, y, f"Son: {p['literal']}")
    pie(c, ancho, izq)
    c.save()


# ---------------------------------------------------------------------------
# Plantilla 2: factura de servicios, con importes "1.250,00" y fecha en palabras
# ---------------------------------------------------------------------------

def factura_servicios(ruta: Path, d: dict, p: dict) -> None:
    ancho, alto = letter
    c = nuevo_pdf(ruta, letter, f"Factura {d['numero']}")
    izq, der = 55, ancho - 55

    c.setFillColor(colors.HexColor("#2f5d50"))
    c.rect(0, alto - 26, ancho, 26, stroke=0, fill=1)
    c.setFillColor(colors.black)
    c.setFont("Times-Bold", 19)
    c.drawString(izq, alto - 66, d["emisor_nombre"])
    c.setFont("Times-Roman", 10.5)
    c.drawString(izq, alto - 83, " · ".join(p["direccion"]))
    c.drawString(izq, alto - 98, f"NIT: {d['emisor_nit']}")

    c.setFont("Times-Bold", 13)
    c.drawRightString(der, alto - 66, f"Factura Nro. {int(d['numero']):06d}")
    c.setFont("Times-Roman", 10.5)
    c.drawRightString(der, alto - 83, f"Fecha de emisión: {fecha_larga(d['fecha_emision'])}")

    c.setStrokeColor(colors.HexColor("#2f5d50"))
    c.line(izq, alto - 112, der, alto - 112)
    c.setFont("Times-Bold", 10.5)
    c.drawString(izq, alto - 132, "Cliente:")
    c.drawString(izq, alto - 148, "NIT cliente:")
    c.setFont("Times-Roman", 10.5)
    c.drawString(izq + 70, alto - 132, d["cliente_nombre"])
    c.drawString(izq + 70, alto - 148, d["cliente_documento"])

    y = alto - 186
    x_cant, x_concepto, x_precio, x_importe = izq + 30, izq + 48, der - 95, der
    c.setFont("Times-Bold", 10.5)
    c.drawRightString(x_cant, y, "Cant.")
    c.drawString(x_concepto, y, "Concepto")
    c.drawRightString(x_precio, y, "P. unitario")
    c.drawRightString(x_importe, y, "Importe")
    c.line(izq, y - 6, der, y - 6)
    c.setFont("Times-Roman", 10.5)
    y -= 22
    for item in d["items"]:
        c.drawRightString(x_cant, y, item["cantidad"])
        c.drawString(x_concepto, y, item["descripcion"])
        c.drawRightString(x_precio, y, miles(item["precio_unitario"], "coma"))
        c.drawRightString(x_importe, y, miles(item["subtotal"], "coma"))
        y -= 18
    c.line(izq, y + 8, der, y + 8)

    y -= 10
    for rotulo, valor, negrita in (("Subtotal", d["subtotal"], False), ("Descuento", d["descuento"], False),
                                   ("Total a pagar", d["total"], True)):
        c.setFont("Times-Bold" if negrita else "Times-Roman", 12 if negrita else 10.5)
        c.drawRightString(x_precio, y, rotulo)
        c.drawRightString(x_importe, y, f"Bs {miles(valor, 'coma')}")
        y -= 17

    y -= 8
    c.setFont("Times-Italic", 10.5)
    c.drawString(izq, y, f"Son: {p['literal']}")
    pie(c, ancho, izq)
    c.save()


# ---------------------------------------------------------------------------
# Plantilla 3: ticket de rollo de 80 mm
# ---------------------------------------------------------------------------

def factura_ticket(ruta: Path, d: dict, p: dict) -> None:
    ancho, alto = 227, 330 + 24 * len(d["items"])
    c = nuevo_pdf(ruta, (ancho, alto), f"Factura {d['numero']}")
    izq, der, centro = 12, ancho - 12, ancho / 2
    y = alto - 24

    def centrado(texto: str, fuente: str = "Courier", cuerpo: float = 8.5, salto: float = 11) -> None:
        nonlocal y
        c.setFont(fuente, cuerpo)
        c.drawCentredString(centro, y, texto)
        y -= salto

    def renglon(izquierda: str, derecha: str, fuente: str = "Courier", cuerpo: float = 8.5, salto: float = 11) -> None:
        nonlocal y
        c.setFont(fuente, cuerpo)
        c.drawString(izq, y, izquierda)
        c.drawRightString(der, y, derecha)
        y -= salto

    def raya() -> None:
        nonlocal y
        c.setDash(2, 2)
        c.line(izq, y + 4, der, y + 4)
        c.setDash()
        y -= 8

    centrado(d["emisor_nombre"], "Courier-Bold", 10, 13)
    for linea in p["direccion"]:
        centrado(linea)
    centrado(f"NIT {d['emisor_nit']}")
    y -= 4
    centrado(f"FACTURA No {d['numero']}", "Courier-Bold", 10, 13)
    raya()
    renglon(f"Fecha: {fecha_corta(d['fecha_emision'])} {p['hora']}", "")
    renglon(f"Señor(es): {d['cliente_nombre']}", "")
    renglon(f"NIT/CI: {d['cliente_documento']}", "")
    raya()
    for item in d["items"]:
        renglon(item["descripcion"], "")
        renglon(f"  {item['cantidad']} x {miles(item['precio_unitario'], 'punto')}", miles(item["subtotal"], "punto"), salto=13)
    raya()
    renglon("TOTAL Bs", miles(d["total"], "punto"), "Courier-Bold", 10.5, 14)
    c.setFont("Courier", 7.5)
    for linea in partir(f"Son: {p['literal']}", 42):
        c.drawString(izq, y, linea)
        y -= 9.5
    y -= 6
    centrado("¡Gracias por su preferencia!")
    c.setFont("Courier", 6)
    c.setFillColor(GRIS)
    for linea in partir(AVISO, 52):
        c.drawCentredString(centro, y, linea)
        y -= 8
    c.save()


# ---------------------------------------------------------------------------
# Plantilla 4: recibo sin tabla
# ---------------------------------------------------------------------------

def recibo(ruta: Path, d: dict, p: dict) -> None:
    ancho, alto = 612, 396  # media carta apaisada
    c = nuevo_pdf(ruta, (ancho, alto), f"Recibo {d['numero']}")
    izq, der = 50, ancho - 50

    c.setStrokeColor(colors.HexColor("#7a4b1f"))
    c.setLineWidth(1.5)
    c.rect(28, 28, ancho - 56, alto - 56)
    c.setLineWidth(1)

    c.setFont("Helvetica-Bold", 14)
    c.drawString(izq, alto - 62, d["emisor_nombre"])
    c.setFont("Helvetica", 9)
    c.setFillColor(GRIS)
    c.drawString(izq, alto - 76, " · ".join(p["direccion"]))
    c.drawString(izq, alto - 88, f"NIT {d['emisor_nit']}")
    c.setFillColor(colors.black)

    c.setFont("Helvetica-Bold", 16)
    c.drawRightString(der, alto - 62, f"RECIBO N° {int(d['numero']):04d}")
    c.roundRect(der - 150, alto - 100, 150, 26, 5)
    c.setFont("Helvetica-Bold", 13)
    c.drawCentredString(der - 75, alto - 92, f"Bs {miles(d['total'], 'coma')}")

    y = alto - 136
    c.setFont("Helvetica", 10.5)
    c.drawRightString(der, y, f"{p['ciudad']}, {fecha_larga(d['fecha_emision'])}")
    y -= 30
    for rotulo, valor in (("Recibí de:", d["cliente_nombre"]), ("CI:", d["cliente_documento"]),
                          ("La suma de:", p["literal"]), ("Por concepto de:", d["items"][0]["descripcion"])):
        c.setFont("Helvetica-Bold", 10.5)
        c.drawString(izq, y, rotulo)
        c.setFont("Helvetica", 10.5)
        c.drawString(izq + 105, y, valor)
        c.setStrokeColor(colors.HexColor("#bbbbbb"))
        c.line(izq + 105, y - 4, der, y - 4)
        y -= 26

    c.setStrokeColor(colors.black)
    c.line(der - 190, 74, der, 74)
    c.setFont("Helvetica", 9)
    c.drawCentredString(der - 95, 62, "Firma y sello")
    pie(c, ancho, izq, y=40)
    c.save()


# ---------------------------------------------------------------------------
# Plantilla 5: imagen que imita la foto de un recibo de talonario
# ---------------------------------------------------------------------------

def foto_recibo(ruta: Path, d: dict, p: dict) -> None:
    from PIL import Image, ImageDraw, ImageFilter, ImageFont

    def fuente(nombre: str, cuerpo: int):
        try:
            return ImageFont.truetype(nombre, cuerpo)
        except OSError:
            return ImageFont.load_default(cuerpo)

    azar = random.Random(198)  # semilla fija: la imagen sale igual cada vez
    papel = Image.new("RGB", (900, 1100), "#f6f1e3")
    t = ImageDraw.Draw(papel)
    titulo, normal, mano = fuente("arialbd.ttf", 44), fuente("arial.ttf", 28), fuente("segoepr.ttf", 34)
    tinta, boli = "#2a2a2a", "#1c2f7a"

    t.text((60, 50), d["emisor_nombre"], font=titulo, fill=tinta)
    t.text((60, 110), " - ".join(p["direccion"]), font=normal, fill=tinta)
    t.text((60, 175), "RECIBO", font=titulo, fill="#a02020")
    t.text((560, 180), f"N° {int(d['numero']):04d}", font=titulo, fill="#a02020")
    t.line((60, 245, 840, 245), fill=tinta, width=3)

    t.text((60, 275), "Fecha:", font=normal, fill=tinta)
    t.text((180, 265), fecha_corta(d["fecha_emision"]), font=mano, fill=boli)
    t.text((60, 345), "Cliente:", font=normal, fill=tinta)
    t.text((180, 335), d["cliente_nombre"], font=mano, fill=boli)

    t.line((60, 420, 840, 420), fill=tinta, width=2)
    t.text((60, 435), "Cant.", font=normal, fill=tinta)
    t.text((170, 435), "Detalle", font=normal, fill=tinta)
    t.text((700, 435), "Importe", font=normal, fill=tinta)
    t.line((60, 480, 840, 480), fill=tinta, width=2)
    y = 500
    for item in d["items"]:
        t.text((85, y), item["cantidad"], font=mano, fill=boli)
        t.text((170, y), item["descripcion"], font=mano, fill=boli)
        t.text((700, y), miles(item["subtotal"], "coma"), font=mano, fill=boli)
        y += 75
        t.line((60, y - 10, 840, y - 10), fill="#b9b3a3", width=1)
    for _ in range(3):  # renglones vacíos del talonario
        y += 75
        t.line((60, y - 10, 840, y - 10), fill="#b9b3a3", width=1)

    t.text((480, y + 25), "TOTAL Bs", font=titulo, fill=tinta)
    t.text((700, y + 22), miles(d["total"], "coma"), font=mano, fill=boli)
    t.text((60, 1010), "Imagen ficticia para demostración.", font=fuente("arial.ttf", 20), fill="#8a8473")

    # Aspecto de foto: mesa de fondo, hoja algo girada, sombra y un poco de ruido.
    mesa = Image.new("RGB", (1200, 1400), "#6b5a48")
    hoja = papel.rotate(-2.4, expand=True, resample=Image.BICUBIC, fillcolor="#6b5a48")
    sombra = Image.new("RGB", hoja.size, "#4a3d30").filter(ImageFilter.GaussianBlur(8))
    mesa.paste(sombra, (148, 138))
    mesa.paste(hoja, (130, 120))
    pixeles = mesa.load()
    for _ in range(26000):
        x, yy = azar.randrange(mesa.width), azar.randrange(mesa.height)
        r, g, b = pixeles[x, yy]
        delta = azar.randint(-18, 18)
        pixeles[x, yy] = (max(0, min(255, r + delta)), max(0, min(255, g + delta)), max(0, min(255, b + delta)))
    mesa.filter(ImageFilter.GaussianBlur(0.6)).save(ruta, "JPEG", quality=82)


# ---------------------------------------------------------------------------

def partir(texto: str, ancho: int) -> list[str]:
    lineas, actual = [], ""
    for palabra in texto.split():
        if actual and len(actual) + 1 + len(palabra) > ancho:
            lineas.append(actual)
            actual = palabra
        else:
            actual = f"{actual} {palabra}".strip()
    return lineas + ([actual] if actual else [])


def pie(c: canvas.Canvas, ancho: float, izq: float, y: float = 46) -> None:
    c.setFont("Helvetica", 7.5)
    c.setFillColor(GRIS)
    c.drawString(izq, y, AVISO)
    c.setFillColor(colors.black)


PLANTILLAS = {"clasica": factura_clasica, "servicios": factura_servicios, "ticket": factura_ticket,
              "recibo": recibo, "foto": foto_recibo}


def vista_previa(ruta: Path) -> None:
    """Guarda en vistas/ una imagen de la primera página del PDF, para mostrarla en la página web."""
    import pypdfium2

    (CARPETA / "vistas").mkdir(exist_ok=True)
    pdf = pypdfium2.PdfDocument(str(ruta))
    try:
        imagen = pdf[0].render(scale=1.6).to_pil().convert("RGB")
    finally:
        pdf.close()
    imagen.quantize(colors=128).save(CARPETA / "vistas" / f"{ruta.name}.png", optimize=True)


def main() -> None:
    with open(CARPETA / "esperado.json", encoding="utf-8") as f:
        documentos = json.load(f)["documentos"]
    for doc in documentos:
        ruta = CARPETA / doc["archivo"]
        if "copia_de" in doc:
            shutil.copyfile(CARPETA / doc["copia_de"], ruta)
        else:
            PLANTILLAS[doc["plantilla"]](ruta, doc["datos"], doc["presentacion"])
        if ruta.suffix == ".pdf":
            vista_previa(ruta)
        print(f"  {doc['archivo']}  ({ruta.stat().st_size:,} bytes)")
    print(f"Listo: {len(documentos)} documentos en {CARPETA.name}/")


if __name__ == "__main__":
    main()
