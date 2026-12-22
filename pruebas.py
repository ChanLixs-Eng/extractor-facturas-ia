# Copyright (c) 2026 Juan Luis Barrancos (GitHub: ChanLixs-Eng). Todos los derechos reservados.
# Muestra de portafolio. Prohibido copiar, modificar o reutilizar sin autorización escrita del autor.
# Ver el archivo LICENSE.
"""
Pruebas del extractor de facturas.

- El lector por reglas se prueba de punta a punta: lee cada PDF de
  facturas_ejemplo/ y el resultado se compara, campo por campo, con
  facturas_ejemplo/esperado.json (los datos con que se dibujaron los PDF).
- Las comprobaciones aritméticas se contrastan con un cálculo INDEPENDIENTE
  hecho con centavos enteros (validacion.py usa decimal.Decimal; aquí a
  propósito se usa otro camino).
- Del lector con IA se prueba todo lo que no necesita la API: la petición que se
  arma, el esquema de salida y qué se hace con cada tipo de respuesta.

Ninguna prueba llama a la API.

Uso:
    python pruebas.py
"""

from __future__ import annotations

import base64
import http.client
import io
import json
import os
import sys
import threading
import unittest
import urllib.error
import urllib.request
from datetime import datetime
from decimal import Decimal
from http.server import ThreadingHTTPServer
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

os.environ["EXTRACTOR_MODO_SIMULADO"] = "1"  # las pruebas nunca llaman a la API

import openpyxl  # noqa: E402

import exportar_excel  # noqa: E402
import extractor  # noqa: E402
import lector_ia  # noqa: E402
import lector_reglas  # noqa: E402
import validacion  # noqa: E402
from validacion import ErrorDeLectura, a_decimal, comprobar, normalizar_documento, normalizar_fecha  # noqa: E402

BASE = Path(__file__).resolve().parent
EJEMPLOS = BASE / "facturas_ejemplo"
with open(EJEMPLOS / "esperado.json", encoding="utf-8") as f:
    DOCUMENTOS = json.load(f)["documentos"]
CON_DATOS = [d for d in DOCUMENTOS if "datos" in d and not d.get("solo_ia")]   # los PDF con datos propios
FOTO = next(d for d in DOCUMENTOS if d.get("solo_ia"))


def leer_ejemplos() -> list[dict]:
    """Lee toda la carpeta de ejemplos como lo hace la consola: en orden alfabético."""
    rutas = extractor.reunir_archivos([str(EJEMPLOS)])
    return extractor.leer_lote([(p.name, p.read_bytes()) for p in rutas])


def documento(**cambios) -> dict:
    """Un documento válido y pequeño para las pruebas de comprobaciones."""
    base = {
        "tipo_documento": "factura", "emisor_nombre": "Comercial Prueba", "emisor_nit": "1234567890", "numero": "7",
        "codigo_autorizacion": "", "fecha_emision": "2026-01-15", "cliente_nombre": "Cliente", "cliente_documento": "111",
        "moneda": "BOB",
        "items": [
            {"descripcion": "A", "cantidad": "2", "precio_unitario": "10.00", "descuento": "", "subtotal": "20.00"},
            {"descripcion": "B", "cantidad": "3", "precio_unitario": "5.50", "descuento": "1.50", "subtotal": "15.00"},
        ],
        "subtotal": "35.00", "descuento": "5.00", "total": "30.00",
    }
    base.update(cambios)
    return base


def veredicto(comprobaciones: list[dict], nombre: str) -> bool | None:
    return next((c["ok"] for c in comprobaciones if c["nombre"] == nombre), None)


# ---------------------------------------------------------------------------
# Cálculo independiente (centavos enteros, sin Decimal ni float)
# ---------------------------------------------------------------------------

def centavos(importe: str) -> int:
    """"186.50" -> 18650. Convierte el texto sin pasar por float."""
    entero, _, decimales = importe.partition(".")
    return int(entero) * 100 + int((decimales + "00")[:2])


def cuadra_a_mano(datos: dict) -> bool:
    """¿Cuadran las cuentas del documento? Hecho con enteros, para contrastar con validacion.comprobar."""
    suma = 0
    for item in datos["items"]:
        if item["cantidad"] and item["precio_unitario"]:
            esperado = int(item["cantidad"]) * centavos(item["precio_unitario"]) - centavos(item["descuento"] or "0")
            if esperado != centavos(item["subtotal"]):
                return False
        suma += centavos(item["subtotal"])
    descuento = centavos(datos["descuento"] or "0")
    if datos["subtotal"]:
        return suma == centavos(datos["subtotal"]) and centavos(datos["subtotal"]) - descuento == centavos(datos["total"])
    return suma - descuento == centavos(datos["total"])


# ---------------------------------------------------------------------------
# Normalización de importes, fechas y documentos
# ---------------------------------------------------------------------------

class PruebasDeNormalizacion(unittest.TestCase):

    def test_importes_en_los_dos_estilos(self):
        casos = {
            "1.250,50": "1250.50", "1,250.50": "1250.50", "1250.5": "1250.5", "1250,5": "1250.5",
            "Bs 3.240,00": "3240.00", "Bs. 350": "350", "$us 1,200.00": "1200.00", "1 250,50": "1250.50",
            "1.250.000,75": "1250000.75", "2,500,000": "2500000", "0,95": "0.95", "0.955": "0.955",
            "12,5": "12.5", "8,242.70": "8242.70", "-45,00": "-45.00", "(45.00)": "-45.00", "7": "7",
        }
        for texto, esperado in casos.items():
            with self.subTest(texto=texto):
                self.assertEqual(a_decimal(texto), Decimal(esperado))

    def test_un_separador_con_tres_cifras_es_de_miles(self):
        self.assertEqual(a_decimal("1.250"), Decimal("1250"))
        self.assertEqual(a_decimal("1,250"), Decimal("1250"))
        self.assertEqual(a_decimal("0.250"), Decimal("0.250"))       # con cero delante es un decimal
        self.assertEqual(a_decimal("1250.500"), Decimal("1250.5"))   # cuatro cifras delante: no es de miles
        # A Claude se le pide el punto siempre como decimal: ahí "1.250" es uno coma veinticinco.
        self.assertEqual(a_decimal("1.250", miles_con_punto=False), Decimal("1.250"))
        self.assertEqual(a_decimal("1250.50", miles_con_punto=False), Decimal("1250.50"))

    def test_lo_que_no_es_un_importe(self):
        for texto in ("", None, "abc", "Bs", "12a", "1.2.3,4,5", "1,25,00", "--"):
            with self.subTest(texto=texto):
                self.assertIsNone(a_decimal(texto))

    def test_texto_de_importes_y_cantidades(self):
        self.assertEqual(validacion.texto_importe(Decimal("1250.5")), "1250.50")
        self.assertEqual(validacion.texto_importe(Decimal("0.955")), "0.955")   # no se pierden decimales del original
        self.assertEqual(validacion.texto_importe(Decimal("3")), "3.00")
        self.assertEqual(validacion.texto_importe(None), "")
        self.assertEqual(validacion.texto_cantidad(Decimal("12.00")), "12")
        self.assertEqual(validacion.texto_cantidad(Decimal("1.50")), "1.5")
        self.assertEqual(validacion.formato_bs("1234567.5"), "1.234.567,50")
        self.assertEqual(validacion.formato_bs(Decimal("0")), "0,00")

    def test_fechas(self):
        casos = {
            "14/03/2026": "2026-03-14", "2026-03-14": "2026-03-14", "5 de abril de 2026": "2026-04-05",
            "Cochabamba, 1 de junio del 2026": "2026-06-01", "02/05/2026 13:45": "2026-05-02", "9-8-26": "2026-08-09",
            "3 de Setiembre de 2026": "2026-09-03", "29/02/2028": "2028-02-29", "1.12.2026": "2026-12-01",
            "31/02/2026": "", "marzo de 2026": "", "sin fecha": "", "": "",
        }
        for texto, esperado in casos.items():
            with self.subTest(texto=texto):
                self.assertEqual(normalizar_fecha(texto), esperado)

    def test_documento_en_formato_unico(self):
        crudo = {
            "tipo_documento": "Factura", "emisor_nombre": "  Comercial   Prueba ", "emisor_nit": "1 234.567", "numero": "N° 000087",
            "fecha_emision": "5 de abril de 2026", "cliente_documento": "45 678", "moneda": "Bs.",
            "items": [{"descripcion": "Tornillos", "cantidad": "2,5", "precio_unitario": "1.250,00", "subtotal": "3.125,00"},
                      {"descripcion": "", "cantidad": ""}, "no es un ítem"],
            "subtotal": "3.125,00", "total": "Bs 3.125,00",
        }
        datos, notas = normalizar_documento(crudo)
        self.assertEqual(notas, [])
        self.assertEqual(list(datos), list(validacion.CAMPOS))
        self.assertEqual((datos["tipo_documento"], datos["emisor_nombre"], datos["emisor_nit"]), ("factura", "Comercial Prueba", "1234567"))
        self.assertEqual((datos["numero"], datos["fecha_emision"], datos["cliente_documento"], datos["moneda"]),
                         ("87", "2026-04-05", "45678", "BOB"))
        self.assertEqual(datos["items"], [{"descripcion": "Tornillos", "cantidad": "2.5", "precio_unitario": "1250.00",
                                           "descuento": "", "subtotal": "3125.00"}])   # los ítems vacíos se descartan
        self.assertEqual((datos["subtotal"], datos["descuento"], datos["total"]), ("3125.00", "", "3125.00"))
        self.assertEqual(datos["codigo_autorizacion"], "")   # un campo que el lector no entregó queda vacío

    def test_valores_que_no_se_entienden_dejan_nota(self):
        datos, notas = normalizar_documento({"tipo_documento": "boleta", "total": "mil", "fecha_emision": "ayer",
                                             "items": [{"descripcion": "X", "cantidad": "dos"}],
                                             "notas_de_lectura": ["El NIT está borroso.", "  "]})
        self.assertEqual((datos["tipo_documento"], datos["total"], datos["fecha_emision"]), ("otro", "", ""))
        self.assertEqual(len(notas), 4)
        self.assertIn("El NIT está borroso.", notas)
        self.assertTrue(any("«mil»" in n for n in notas))


# ---------------------------------------------------------------------------
# Comprobaciones aritméticas
# ---------------------------------------------------------------------------

class PruebasDeComprobaciones(unittest.TestCase):

    def test_documento_que_cuadra(self):
        resultado = comprobar(documento())
        self.assertTrue(all(c["ok"] for c in resultado), resultado)
        self.assertEqual([c["nombre"] for c in resultado],
                         ["Datos obligatorios", "NIT del emisor", "Cantidad × precio de cada ítem", "Suma de los ítems",
                          "Subtotal − descuento = total"])
        self.assertEqual(validacion.estado_de(resultado), "ok")

    def test_item_mal_multiplicado(self):
        doc = documento()
        doc["items"][1]["subtotal"] = "16.50"   # 3 × 5,50 − 1,50 son 15,00
        doc["subtotal"], doc["total"] = "36.50", "31.50"
        resultado = comprobar(doc)
        self.assertIs(veredicto(resultado, "Cantidad × precio de cada ítem"), False)
        detalle = next(c["detalle"] for c in resultado if not c["ok"])
        self.assertIn("Ítem 2", detalle)
        self.assertIn("15,00", detalle)
        self.assertIn("16,50", detalle)
        self.assertIs(veredicto(resultado, "Suma de los ítems"), True)   # el resto sí cuadra
        self.assertEqual(validacion.estado_de(resultado), "revisar")

    def test_suma_de_items_distinta_del_subtotal(self):
        resultado = comprobar(documento(subtotal="40.00", total="35.00"))
        self.assertIs(veredicto(resultado, "Suma de los ítems"), False)
        self.assertIs(veredicto(resultado, "Subtotal − descuento = total"), True)

    def test_total_distinto_de_subtotal_menos_descuento(self):
        resultado = comprobar(documento(total="35.00"))   # se olvidó restar el descuento
        self.assertIs(veredicto(resultado, "Subtotal − descuento = total"), False)
        self.assertIs(veredicto(resultado, "Suma de los ítems"), True)

    def test_sin_subtotal_la_suma_se_compara_con_el_total(self):
        self.assertIs(veredicto(comprobar(documento(subtotal="", descuento="", total="35.00")), "Suma de los ítems"), True)
        self.assertIs(veredicto(comprobar(documento(subtotal="", descuento="5.00", total="30.00")), "Suma de los ítems"), True)
        resultado = comprobar(documento(subtotal="", descuento="", total="30.00"))
        self.assertIs(veredicto(resultado, "Suma de los ítems"), False)
        self.assertIsNone(veredicto(resultado, "Subtotal − descuento = total"))   # sin subtotal no hay qué comparar

    def test_se_acepta_un_centavo_de_redondeo(self):
        items = [{"descripcion": "Tela", "cantidad": "3", "precio_unitario": "3.333", "descuento": "", "subtotal": "10.00"}]
        self.assertIs(veredicto(comprobar(documento(items=items, subtotal="10.00", descuento="", total="10.00")),
                                "Cantidad × precio de cada ítem"), True)
        items[0]["subtotal"] = "10.02"
        self.assertIs(veredicto(comprobar(documento(items=items, subtotal="10.02", descuento="", total="10.02")),
                                "Cantidad × precio de cada ítem"), False)

    def test_items_sin_cantidad_o_precio_no_se_multiplican(self):
        items = [{"descripcion": "Alquiler", "cantidad": "", "precio_unitario": "", "descuento": "", "subtotal": "500.00"}]
        resultado = comprobar(documento(tipo_documento="recibo", emisor_nit="", items=items, subtotal="", descuento="",
                                        total="500.00"))
        self.assertIsNone(veredicto(resultado, "Cantidad × precio de cada ítem"))
        self.assertIsNone(veredicto(resultado, "NIT del emisor"))   # a un recibo no se le exige NIT
        self.assertEqual(validacion.estado_de(resultado), "ok")

    def test_datos_que_faltan(self):
        resultado = comprobar(documento(numero="", fecha_emision="", items=[]))
        self.assertIs(veredicto(resultado, "Datos obligatorios"), False)
        detalle = next(c["detalle"] for c in resultado if c["nombre"] == "Datos obligatorios")
        self.assertIn("el número", detalle)
        self.assertIn("la fecha", detalle)
        self.assertIs(veredicto(resultado, "Detalle de ítems"), False)

    def test_nit_del_emisor(self):
        self.assertIs(veredicto(comprobar(documento(emisor_nit="")), "NIT del emisor"), False)        # factura sin NIT
        self.assertIs(veredicto(comprobar(documento(emisor_nit="12345A789")), "NIT del emisor"), False)
        self.assertIs(veredicto(comprobar(documento(emisor_nit="1029384756")), "NIT del emisor"), True)

    def test_una_nota_de_lectura_deja_el_documento_en_revisar(self):
        resultado = comprobar(documento(), ["El total está borroso."])
        self.assertEqual(resultado[-1], {"nombre": "Lectura", "ok": False, "detalle": "El total está borroso."})
        self.assertEqual(validacion.estado_de(resultado), "revisar")

    def test_los_ejemplos_coinciden_con_el_calculo_independiente(self):
        """El veredicto de validacion.py para cada ejemplo es el mismo que sale de rehacer las cuentas con enteros."""
        for doc in CON_DATOS + [FOTO]:
            with self.subTest(archivo=doc["archivo"]):
                cuadra = validacion.estado_de(comprobar(doc["datos"])) == "ok"
                self.assertEqual(cuadra, cuadra_a_mano(doc["datos"]))
                if "estado_esperado" in doc:
                    self.assertEqual("ok" if cuadra else "revisar", doc["estado_esperado"])

    def test_duplicados(self):
        def resultado(archivo: str, **cambios) -> dict:
            datos = documento(**cambios)
            comprobaciones = comprobar(datos)
            return {"archivo": archivo, "estado": validacion.estado_de(comprobaciones), "datos": datos,
                    "comprobaciones": comprobaciones, "error": None, "lector": "prueba"}

        lote = [resultado("a.pdf"), resultado("b.pdf", numero="8"), resultado("c.pdf"),
                resultado("d.pdf", tipo_documento="recibo"), resultado("e.pdf", emisor_nit="999"),
                {"archivo": "f.jpg", "estado": "error", "datos": None, "comprobaciones": [], "error": "x", "lector": "p"}]
        for _ in range(2):   # llamarlo dos veces no duplica las marcas
            validacion.marcar_duplicados(lote)
            self.assertEqual([r["estado"] for r in lote], ["ok", "ok", "revisar", "ok", "ok", "error"])
            marcas = [c for c in lote[2]["comprobaciones"] if c["nombre"] == validacion.DUPLICADO]
            self.assertEqual(len(marcas), 1)
            self.assertIn("a.pdf", marcas[0]["detalle"])
        del lote[0]   # si se quita el original, la copia deja de ser duplicado
        validacion.marcar_duplicados(lote)
        self.assertEqual(lote[1]["estado"], "ok")


# ---------------------------------------------------------------------------
# Lector por reglas, de punta a punta con los PDF de ejemplo
# ---------------------------------------------------------------------------

class PruebasDelLectorPorReglas(unittest.TestCase):

    def test_cada_pdf_de_ejemplo_se_lee_igual_que_los_datos_con_que_se_dibujo(self):
        self.assertEqual(len(CON_DATOS), 6)
        for doc in CON_DATOS:
            with self.subTest(archivo=doc["archivo"]):
                resultado = extractor.leer_documento(doc["archivo"], (EJEMPLOS / doc["archivo"]).read_bytes())
                self.assertIsNone(resultado["error"])
                self.assertEqual(resultado["datos"], doc["datos"])
                self.assertEqual(resultado["estado"], doc["estado_esperado"])
                self.assertEqual(resultado["lector"], "reglas (sin IA)")

    def test_los_cuatro_formatos_estan_cubiertos(self):
        self.assertEqual({d["plantilla"] for d in CON_DATOS}, {"clasica", "servicios", "ticket", "recibo"})

    def test_lote_completo(self):
        resultados = leer_ejemplos()
        estados = {r["archivo"]: r["estado"] for r in resultados}
        self.assertEqual(len(estados), len(DOCUMENTOS))
        for doc in DOCUMENTOS:
            self.assertEqual(estados[doc["archivo"]], "error" if doc.get("solo_ia") else doc["estado_esperado"], doc["archivo"])
        copia = next(r for r in resultados if "copia" in r["archivo"])
        self.assertIn("factura_ferreteria_001245.pdf", copia["comprobaciones"][-1]["detalle"])
        con_error = next(r for r in resultados if r["archivo"] == "factura_imprenta_000912.pdf")
        fallas = [c for c in con_error["comprobaciones"] if not c["ok"]]
        self.assertEqual([c["nombre"] for c in fallas], ["Subtotal − descuento = total"])
        self.assertIn("2.330,00", fallas[0]["detalle"])
        self.assertIn("2.430,00", fallas[0]["detalle"])

    def test_resumen_del_lote(self):
        resultados = leer_ejemplos()
        resumen = validacion.resumir(resultados)
        self.assertEqual((resumen["documentos"], resumen["ok"], resumen["revisar"], resumen["error"]), (8, 5, 2, 1))
        por_archivo = {d["archivo"]: d for d in DOCUMENTOS}
        total_ok = total_revisar = 0
        for doc in DOCUMENTOS:
            if doc.get("solo_ia"):
                continue
            datos = por_archivo[doc.get("copia_de", doc["archivo"])]["datos"]
            if doc["estado_esperado"] == "ok":
                total_ok += centavos(datos["total"])
            else:
                total_revisar += centavos(datos["total"])
        self.assertEqual(len(resumen["totales"]), 1)
        self.assertEqual(resumen["totales"][0]["moneda"], "BOB")
        self.assertEqual(centavos(resumen["totales"][0]["total_ok"]), total_ok)
        self.assertEqual(centavos(resumen["totales"][0]["total_revisar"]), total_revisar)

    def test_texto_con_otros_rotulos(self):
        """Un formato que no está entre los ejemplos, para comprobar que las reglas no dependen de ellos."""
        texto = "\n".join([
            "Librería El Saber                                  NIT 7071234015",
            "Calle Sucre 45                                     Factura # 55",
            "",
            "Fecha de emisión: 2026-09-30",
            "Señores:    Unidad Educativa Aurora",
            "NIT del cliente:   3344556",
            "",
            "Cantidad    Detalle                       Precio      Dcto.     Total",
            "20          Cuaderno universitario        18,50       0,00      370,00",
            "5           Caja de lápices x 12          24,00       6,00      114,00",
            "",
            "Sub-total      $us 484,00",
            "Total          $us 484,00",
        ])
        datos, notas = normalizar_documento(lector_reglas.extraer_de_texto(texto))
        self.assertEqual(notas, [])
        self.assertEqual((datos["emisor_nombre"], datos["emisor_nit"], datos["numero"], datos["fecha_emision"]),
                         ("Librería El Saber", "7071234015", "55", "2026-09-30"))
        self.assertEqual((datos["cliente_nombre"], datos["cliente_documento"], datos["moneda"]),
                         ("Unidad Educativa Aurora", "3344556", "USD"))
        self.assertEqual(datos["items"][1], {"descripcion": "Caja de lápices x 12", "cantidad": "5",
                                             "precio_unitario": "24.00", "descuento": "6.00", "subtotal": "114.00"})
        self.assertEqual((datos["subtotal"], datos["total"]), ("484.00", "484.00"))
        self.assertEqual(validacion.estado_de(comprobar(datos, notas)), "ok")

    def test_fila_que_no_se_separa_en_columnas_queda_para_revisar(self):
        texto = "\n".join([
            "Comercial Prueba", "NIT: 1234567890", "FACTURA N° 9", "Fecha: 01/02/2026",
            "Cant.    Concepto          P. unitario    Importe",
            "2        Lápiz             1,00           2,00",
            "3        Borrador 1,50 4,50",          # columnas pegadas: no se puede separar con seguridad
            "Total    Bs 6,50",
        ])
        datos, notas = normalizar_documento(lector_reglas.extraer_de_texto(texto))
        self.assertEqual(len(datos["items"]), 1)
        self.assertEqual(len(notas), 1)
        self.assertIn("Borrador", notas[0])
        self.assertEqual(validacion.estado_de(comprobar(datos, notas)), "revisar")

    def test_archivos_que_no_se_pueden_leer(self):
        from pypdf import PdfWriter
        en_blanco = io.BytesIO()
        escritor = PdfWriter()
        escritor.add_blank_page(width=200, height=200)
        escritor.write(en_blanco)
        foto = (EJEMPLOS / FOTO["archivo"]).read_bytes()
        casos = [
            (en_blanco.getvalue(), "no trae texto"),              # PDF escaneado
            (b"%PDF-1.7\nesto no es un pdf de verdad", "no es un PDF válido"),
            (foto, "modo con IA"),                                # el modo simulado no lee fotos
            (b"hola, soy un archivo de texto", "Formato no admitido"),
            (b"", "vacío"),
            (b"%PDF-" + b"0" * extractor.MAX_BYTES, "límite"),
        ]
        for contenido, mensaje in casos:
            with self.subTest(mensaje=mensaje):
                resultado = extractor.leer_documento("archivo", contenido)
                self.assertEqual(resultado["estado"], "error")
                self.assertIsNone(resultado["datos"])
                self.assertIn(mensaje, resultado["error"])

    def test_el_tipo_sale_del_contenido_y_no_del_nombre(self):
        self.assertEqual(extractor.detectar_tipo((EJEMPLOS / "recibo_alquiler_0042.pdf").read_bytes()), "application/pdf")
        self.assertEqual(extractor.detectar_tipo((EJEMPLOS / FOTO["archivo"]).read_bytes()), "image/jpeg")
        self.assertEqual(extractor.detectar_tipo(b"\x89PNG\r\n\x1a\n...."), "image/png")
        self.assertEqual(extractor.detectar_tipo(b"RIFF\x00\x00\x00\x00WEBPVP8 "), "image/webp")
        self.assertIsNone(extractor.detectar_tipo(b"MZ\x90\x00 un programa disfrazado de factura.pdf"))


# ---------------------------------------------------------------------------
# Lector con IA: todo lo que se puede probar sin llamar a la API
# ---------------------------------------------------------------------------

def respuesta_falsa(texto: str, stop_reason: str = "end_turn"):
    return SimpleNamespace(stop_reason=stop_reason, content=[SimpleNamespace(type="thinking", thinking=""),
                                                             SimpleNamespace(type="text", text=texto)])


class PruebasDelLectorConIA(unittest.TestCase):

    def test_las_pruebas_no_cargan_el_sdk(self):
        self.assertTrue(extractor.MODO_SIMULADO)
        self.assertNotIn("anthropic", sys.modules)   # el modo simulado no necesita el paquete

    def test_peticion_para_un_pdf(self):
        contenido = (EJEMPLOS / "factura_servicios_000087.pdf").read_bytes()
        peticion = lector_ia.construir_peticion(contenido, "application/pdf")
        self.assertEqual(peticion["model"], "claude-opus-5-5")
        archivo, instruccion = peticion["messages"][0]["content"]
        self.assertEqual(archivo["type"], "document")
        self.assertEqual(archivo["source"]["media_type"], "application/pdf")
        self.assertEqual(base64.standard_b64decode(archivo["source"]["data"]), contenido)   # el archivo viaja intacto
        self.assertEqual(instruccion["type"], "text")
        self.assertEqual(peticion["output_config"]["format"], {"type": "json_schema", "schema": lector_ia.ESQUEMA})
        self.assertEqual(peticion["system"][0]["cache_control"], {"type": "ephemeral"})
        self.assertNotIn("thinking", peticion)       # en este modelo el razonamiento no se configura a mano
        self.assertNotIn("temperature", peticion)
        json.dumps(peticion)                         # toda la petición se puede enviar como JSON

    def test_peticion_para_una_foto(self):
        contenido = (EJEMPLOS / FOTO["archivo"]).read_bytes()
        archivo = lector_ia.construir_peticion(contenido, "image/jpeg")["messages"][0]["content"][0]
        self.assertEqual(archivo["type"], "image")
        self.assertEqual(archivo["source"]["media_type"], "image/jpeg")
        self.assertEqual(base64.standard_b64decode(archivo["source"]["data"]), contenido)

    def test_esquema_estricto_y_con_los_mismos_campos_que_el_validador(self):
        def revisar(esquema: dict) -> None:
            if esquema["type"] == "object":
                self.assertIs(esquema["additionalProperties"], False)
                self.assertEqual(esquema["required"], list(esquema["properties"]))
                for hijo in esquema["properties"].values():
                    revisar(hijo)
            elif esquema["type"] == "array":
                revisar(esquema["items"])

        revisar(lector_ia.ESQUEMA)
        self.assertEqual(list(lector_ia.ESQUEMA["properties"]), list(validacion.CAMPOS) + ["notas_de_lectura"])
        self.assertEqual(list(lector_ia.ESQUEMA["properties"]["items"]["items"]["properties"]), list(validacion.CAMPOS_ITEM))
        self.assertEqual(lector_ia.ESQUEMA["properties"]["tipo_documento"]["enum"], list(validacion.TIPOS))

    def test_interpretar_respuestas(self):
        self.assertEqual(lector_ia.interpretar_respuesta(respuesta_falsa('{"total": "430.00"}')), {"total": "430.00"})
        for respuesta, mensaje in ((respuesta_falsa("", "refusal"), "declinó"),
                                   (respuesta_falsa('{"total": "43', "max_tokens"), "demasiado largo"),
                                   (respuesta_falsa("no es json"), "formato esperado"),
                                   (respuesta_falsa("[1, 2]"), "formato esperado"),
                                   (SimpleNamespace(stop_reason="end_turn", content=[]), "formato esperado")):
            with self.subTest(mensaje=mensaje):
                with self.assertRaises(ErrorDeLectura) as error:
                    lector_ia.interpretar_respuesta(respuesta)
                self.assertIn(mensaje, str(error.exception))

    def test_flujo_completo_con_un_lector_de_mentira(self):
        """Mismo camino que el modo con IA, cambiando solo la llamada a la API por una respuesta fija."""
        contenido = (EJEMPLOS / FOTO["archivo"]).read_bytes()
        recibido = {}

        def lector(datos: bytes, tipo: str) -> dict:
            recibido["tipo"] = tipo
            return dict(FOTO["datos"], notas_de_lectura=[])

        with mock.patch.object(extractor, "MODO_SIMULADO", False), mock.patch.object(lector_ia, "extraer", lector):
            resultado = extractor.leer_documento(FOTO["archivo"], contenido)
            self.assertEqual(recibido["tipo"], "image/jpeg")
            self.assertEqual(resultado["datos"], FOTO["datos"])
            self.assertEqual((resultado["estado"], resultado["lector"]), ("ok", "claude-opus-5-5"))

            # Si el modelo avisa de una duda, el documento queda para revisar aunque las cuentas cuadren.
            with mock.patch.object(lector_ia, "extraer", lambda d, t: dict(FOTO["datos"], notas_de_lectura=["El total está tapado."])):
                self.assertEqual(extractor.leer_documento("foto.jpg", contenido)["estado"], "revisar")

            # En la salida de Claude el punto es siempre decimal: "1.250" no se convierte en 1250.
            con_punto = dict(FOTO["datos"], total="1.250", items=[], notas_de_lectura=[])
            with mock.patch.object(lector_ia, "extraer", lambda d, t: con_punto):
                self.assertEqual(extractor.leer_documento("foto.jpg", contenido)["datos"]["total"], "1.25")

            def sin_credenciales(datos: bytes, tipo: str) -> dict:
                raise ErrorDeLectura("Faltan credenciales de Anthropic.")

            with mock.patch.object(lector_ia, "extraer", sin_credenciales):
                resultado = extractor.leer_documento("foto.jpg", contenido)
                self.assertEqual((resultado["estado"], resultado["error"]), ("error", "Faltan credenciales de Anthropic."))


# ---------------------------------------------------------------------------
# Excel
# ---------------------------------------------------------------------------

class PruebasDelExcel(unittest.TestCase):

    @classmethod
    def setUpClass(cls):
        cls.resultados = leer_ejemplos()
        cls.libro = openpyxl.load_workbook(io.BytesIO(exportar_excel.construir_excel(cls.resultados)))

    def test_hojas(self):
        self.assertEqual(self.libro.sheetnames, ["Facturas", "Detalle", "Comprobaciones", "Resumen"])

    def test_una_fila_por_documento_con_numeros_y_fechas_de_verdad(self):
        hoja = self.libro["Facturas"]
        self.assertEqual(hoja.max_row, len(self.resultados) + 1)
        titulos = [c.value for c in hoja[1]]
        por_archivo = {d["archivo"]: d for d in DOCUMENTOS}
        for fila, resultado in zip(hoja.iter_rows(min_row=2), self.resultados):
            valores = dict(zip(titulos, fila))
            doc = por_archivo[resultado["archivo"]]
            with self.subTest(archivo=resultado["archivo"]):
                self.assertEqual(valores["Archivo"].value, resultado["archivo"])
                self.assertEqual(valores["Estado"].value, resultado["estado"])
                if doc.get("solo_ia"):
                    self.assertIsNone(valores["Total"].value)
                    self.assertIn("modo con IA", valores["Observaciones"].value)
                    continue
                datos = por_archivo[doc.get("copia_de", doc["archivo"])]["datos"]
                self.assertEqual(round(valores["Total"].value * 100), centavos(datos["total"]))
                self.assertEqual(valores["Total"].number_format, "#,##0.00")
                self.assertIsInstance(valores["Fecha"].value, datetime)
                self.assertEqual(valores["Fecha"].value.date().isoformat(), datos["fecha_emision"])
                self.assertEqual(valores["Número"].value, datos["numero"])        # texto: un número de factura no se suma
                self.assertEqual(valores["NIT emisor"].value, datos["emisor_nit"])
                self.assertEqual(valores["Ítems"].value, len(datos["items"]))
                if datos["subtotal"]:
                    self.assertEqual(round(valores["Subtotal"].value * 100), centavos(datos["subtotal"]))
                else:
                    self.assertIsNone(valores["Subtotal"].value)                  # lo que no figura queda en blanco
                self.assertEqual(bool(valores["Observaciones"].value), resultado["estado"] != "ok")

    def test_detalle_de_items(self):
        hoja = self.libro["Detalle"]
        esperados = [(r["archivo"], item) for r in self.resultados if r["datos"] for item in r["datos"]["items"]]
        self.assertEqual(hoja.max_row, len(esperados) + 1)
        suma_excel = suma_esperada = 0
        for fila, (archivo, item) in zip(hoja.iter_rows(min_row=2, values_only=True), esperados):
            self.assertEqual((fila[0], fila[4]), (archivo, item["descripcion"]))
            suma_excel += round(fila[8] * 100)
            suma_esperada += centavos(item["subtotal"])
        self.assertEqual(suma_excel, suma_esperada)

    def test_comprobaciones_y_resumen(self):
        filas = list(self.libro["Comprobaciones"].iter_rows(min_row=2, values_only=True))
        self.assertEqual(len(filas), sum(len(r["comprobaciones"]) or 1 for r in self.resultados))
        self.assertEqual(sum(f[2] == "revisar" for f in filas), 3)   # total mal sumado, duplicado y la foto sin leer
        resumen = self.libro["Resumen"]
        self.assertEqual(resumen["A2"].value, "BOB")
        self.assertEqual(resumen["C2"].value, '=SUMIFS(Facturas!$M$2:$M$5000,Facturas!$J$2:$J$5000,$A2,Facturas!$B$2:$B$5000,"ok")')
        self.assertEqual(resumen["D2"].value, '=SUMIFS(Facturas!$M$2:$M$5000,Facturas!$J$2:$J$5000,$A2,Facturas!$B$2:$B$5000,"revisar")')
        self.assertEqual(resumen["E2"].value, "=C2+D2")
        titulos = [c.value for c in self.libro["Facturas"][1]]
        self.assertEqual((titulos[1], titulos[9], titulos[12]), ("Estado", "Moneda", "Total"))   # columnas B, J y M

    def test_un_texto_del_documento_nunca_se_vuelve_formula(self):
        peligroso = '=HYPERLINK("http://ejemplo.invalid","Ver factura")'
        datos = documento(emisor_nombre=peligroso, cliente_nombre="+SUM(1,1)", numero="=1+1")
        datos["items"][0]["descripcion"] = "@comando"
        comprobaciones = comprobar(datos)
        resultado = {"archivo": "=trampa.pdf", "estado": validacion.estado_de(comprobaciones), "datos": datos,
                     "comprobaciones": comprobaciones, "error": None, "lector": "prueba"}
        libro = openpyxl.load_workbook(io.BytesIO(exportar_excel.construir_excel([resultado])))
        fila = libro["Facturas"][2]
        for celda, esperado in ((fila[0], "=trampa.pdf"), (fila[3], "=1+1"), (fila[5], peligroso), (fila[7], "+SUM(1,1)"),
                                (libro["Detalle"]["E2"], "@comando"), (libro["Comprobaciones"]["A2"], "=trampa.pdf")):
            self.assertEqual(celda.value, esperado)
            self.assertEqual(celda.data_type, "s", celda.coordinate)   # "s" = texto; una fórmula sería "f"


# ---------------------------------------------------------------------------
# Servidor web (en un puerto libre, modo simulado)
# ---------------------------------------------------------------------------

class PruebasDelServidor(unittest.TestCase):

    @classmethod
    def setUpClass(cls):
        cls.log_original = extractor.Handler.log_message
        extractor.Handler.log_message = lambda *args: None   # sin ruido en la salida de las pruebas
        cls.servidor = ThreadingHTTPServer(("127.0.0.1", 0), extractor.Handler)
        cls.puerto = cls.servidor.server_address[1]
        cls.url = f"http://127.0.0.1:{cls.puerto}"
        threading.Thread(target=cls.servidor.serve_forever, daemon=True).start()

    @classmethod
    def tearDownClass(cls):
        cls.servidor.shutdown()
        cls.servidor.server_close()
        extractor.Handler.log_message = cls.log_original

    def get(self, ruta: str) -> tuple[bytes, str]:
        with urllib.request.urlopen(self.url + ruta, timeout=10) as respuesta:
            return respuesta.read(), respuesta.headers.get("Content-Type", "")

    def post(self, ruta: str, datos: dict) -> dict:
        peticion = urllib.request.Request(self.url + ruta, data=json.dumps(datos).encode("utf-8"),
                                          headers={"Content-Type": "application/json"})
        with urllib.request.urlopen(peticion, timeout=10) as respuesta:
            return json.loads(respuesta.read().decode("utf-8"))

    def codigo(self, ruta: str, cuerpo: bytes | None = None) -> int:
        try:
            with urllib.request.urlopen(urllib.request.Request(self.url + ruta, data=cuerpo), timeout=10) as respuesta:
                return respuesta.status
        except urllib.error.HTTPError as error:
            error.close()
            return error.code

    def test_pagina_y_estado(self):
        html, tipo = self.get("/")
        self.assertIn("text/html", tipo)
        self.assertIn("Juan Luis Barrancos", html.decode("utf-8"))
        estado = json.loads(self.get("/api/estado")[0])
        self.assertEqual(estado["modo"], "simulado")
        self.assertEqual([e["archivo"] for e in estado["ejemplos"]], [d["archivo"] for d in DOCUMENTOS])
        self.assertEqual(sum(e["vista"] for e in estado["ejemplos"]), 7)   # cada PDF tiene su imagen de vista previa

    def test_leer_un_archivo_subido_y_descargar_el_excel(self):
        doc = CON_DATOS[2]
        contenido = (EJEMPLOS / doc["archivo"]).read_bytes()
        respuesta = self.post("/api/leer", {"sesion": "subida", "nombre": "C:\\facturas\\abril.pdf",
                                            "datos_b64": base64.b64encode(contenido).decode("ascii")})
        self.assertTrue(respuesta["ok"])
        self.assertEqual(respuesta["indice"], 0)
        self.assertEqual(respuesta["resultados"][0]["archivo"], "abril.pdf")   # del nombre solo queda el archivo
        self.assertEqual(respuesta["resultados"][0]["datos"], doc["datos"])
        self.assertEqual(respuesta["resumen"]["totales"][0]["total_ok"], doc["datos"]["total"])

        segunda = self.post("/api/leer", {"sesion": "subida", "ejemplo": doc["archivo"]})   # la misma factura otra vez
        self.assertEqual([r["estado"] for r in segunda["resultados"]], ["ok", "revisar"])

        excel, tipo = self.get("/api/excel?sesion=subida")
        self.assertIn("spreadsheetml", tipo)
        hoja = openpyxl.load_workbook(io.BytesIO(excel))["Facturas"]
        self.assertEqual([hoja["A2"].value, hoja["A3"].value], ["abril.pdf", doc["archivo"]])
        self.assertEqual(round(hoja["M2"].value * 100), centavos(doc["datos"]["total"]))

        self.assertTrue(self.post("/api/reiniciar", {"sesion": "subida"})["ok"])
        self.assertEqual(self.codigo("/api/excel?sesion=subida"), 404)   # la lista quedó vacía

    def test_las_sesiones_no_se_mezclan(self):
        self.post("/api/leer", {"sesion": "una", "ejemplo": CON_DATOS[0]["archivo"]})
        otra = self.post("/api/leer", {"sesion": "otra", "ejemplo": CON_DATOS[0]["archivo"]})
        self.assertEqual(len(otra["resultados"]), 1)
        self.assertEqual(otra["resultados"][0]["estado"], "ok")   # no es duplicado: está en otra lista

    def test_solo_se_sirven_los_archivos_de_ejemplo(self):
        pdf, tipo = self.get("/ejemplos/" + CON_DATOS[0]["archivo"])
        self.assertEqual((pdf[:5], tipo), (b"%PDF-", "application/pdf"))
        png, tipo = self.get(f"/ejemplos/vistas/{CON_DATOS[0]['archivo']}.png")
        self.assertEqual((png[:4], tipo), (b"\x89PNG", "image/png"))
        for ruta in ("/ejemplos/esperado.json", "/ejemplos/..%2Fextractor.py", "/ejemplos/%2e%2e/LICENSE",
                     "/ejemplos/vistas/..%2F..%2Fextractor.py.png", "/ejemplos/no_existe.pdf", "/extractor.py"):
            with self.subTest(ruta=ruta):
                self.assertEqual(self.codigo(ruta), 404)

    def test_peticiones_invalidas(self):
        casos = (("/api/leer", b"{no es json", 400), ("/api/leer", b"[1, 2]", 400), ("/api/leer", b"{}", 400),
                 ("/api/leer", b'{"nombre": "a.pdf", "datos_b64": "esto no es base64!"}', 400),
                 ("/api/leer", b'{"ejemplo": "../extractor.py"}', 404), ("/api/otra", b"{}", 404))
        for ruta, cuerpo, esperado in casos:
            with self.subTest(ruta=ruta, cuerpo=cuerpo):
                self.assertEqual(self.codigo(ruta, cuerpo), esperado)

    def test_un_archivo_que_no_es_factura_no_rompe_el_servidor(self):
        respuesta = self.post("/api/leer", {"sesion": "raro", "nombre": "virus.exe.pdf",
                                            "datos_b64": base64.b64encode(b"MZ\x90\x00 no soy un pdf").decode("ascii")})
        self.assertTrue(respuesta["ok"])
        self.assertEqual(respuesta["resultados"][0]["estado"], "error")
        self.assertIn("Formato no admitido", respuesta["resultados"][0]["error"])

    def test_se_rechaza_un_envio_demasiado_grande_sin_leerlo(self):
        conexion = http.client.HTTPConnection("127.0.0.1", self.puerto, timeout=10)
        try:
            conexion.putrequest("POST", "/api/leer")
            conexion.putheader("Content-Type", "application/json")
            conexion.putheader("Content-Length", str(extractor.MAX_BYTES * 3))
            conexion.endheaders()
            self.assertEqual(conexion.getresponse().status, 413)
        finally:
            conexion.close()


if __name__ == "__main__":
    unittest.main(verbosity=2)
