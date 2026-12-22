# Copyright (c) 2026 Juan Luis Barrancos (GitHub: ChanLixs-Eng). Todos los derechos reservados.
# Muestra de portafolio. Prohibido copiar, modificar o reutilizar sin autorización escrita del autor.
# Ver el archivo LICENSE.
"""
Extractor de facturas con IA (demo de portafolio).

Lee facturas y recibos en PDF o foto y devuelve sus datos ordenados en Excel:
emisor, NIT, número, fecha, cliente, cada ítem y los totales.

- La lectura la hace Claude (lector_ia.py) o, en modo simulado, un lector por
  reglas sin IA que entiende PDF con texto (lector_reglas.py).
- Quien lee solo copia. Las cuentas de cada documento las vuelve a hacer
  validacion.py con decimal.Decimal, y lo que no cuadra queda en "revisar".
- Sirve una página web en http://localhost:8000 para arrastrar archivos, ver el
  documento junto a sus datos y descargar el Excel. También funciona por consola.

Uso:
    python extractor.py                          # página web
    python extractor.py facturas_ejemplo         # lee una carpeta y escribe facturas_extraidas.xlsx
    python extractor.py a.pdf b.jpg --salida marzo.xlsx
    set EXTRACTOR_MODO_SIMULADO=1                # lector por reglas, sin llamar a la API

Credenciales (solo para el modo con IA): `ant auth login` o la variable ANTHROPIC_API_KEY.
"""

from __future__ import annotations

import argparse
import base64
import binascii
import json
import os
import sys
import threading
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, unquote, urlparse

import lector_ia
import lector_reglas
from exportar_excel import construir_excel
from validacion import (ErrorDeLectura, comprobar, estado_de, formato_bs, marcar_duplicados, normalizar_documento,
                        resumir)

BASE = Path(__file__).resolve().parent
CARPETA_EJEMPLOS = BASE / "facturas_ejemplo"

MODO_SIMULADO = os.environ.get("EXTRACTOR_MODO_SIMULADO") == "1"
PUERTO = int(os.environ.get("EXTRACTOR_PUERTO", "8000"))
MAX_BYTES = 5 * 1024 * 1024       # tamaño máximo de cada archivo
MAX_DOCUMENTOS = 200              # por sesión de la página web
MAX_SESIONES = 50
EXTENSIONES = (".pdf", ".jpg", ".jpeg", ".png", ".webp")
PDF = "application/pdf"

_lock = threading.Lock()
_sesiones: dict[str, list[dict]] = {}


# ---------------------------------------------------------------------------
# Lectura de un documento
# ---------------------------------------------------------------------------

def detectar_tipo(contenido: bytes) -> str | None:
    """Tipo del archivo según sus primeros bytes (no según su nombre). None si no se admite."""
    if b"%PDF-" in contenido[:1024]:
        return PDF
    if contenido.startswith(b"\xff\xd8\xff"):
        return "image/jpeg"
    if contenido.startswith(b"\x89PNG\r\n\x1a\n"):
        return "image/png"
    if contenido[:4] == b"RIFF" and contenido[8:12] == b"WEBP":
        return "image/webp"
    return None


def leer_documento(nombre: str, contenido: bytes) -> dict:
    """Lee un archivo y devuelve su resultado: datos, comprobaciones y estado ("ok", "revisar" o "error")."""
    resultado = {"archivo": nombre, "lector": "reglas (sin IA)" if MODO_SIMULADO else lector_ia.MODEL,
                 "estado": "error", "datos": None, "comprobaciones": [], "error": None}
    try:
        if not contenido:
            raise ErrorDeLectura("El archivo está vacío.")
        if len(contenido) > MAX_BYTES:
            raise ErrorDeLectura(f"El archivo pasa del límite de {MAX_BYTES // (1024 * 1024)} MB.")
        tipo = detectar_tipo(contenido)
        if tipo is None:
            raise ErrorDeLectura("Formato no admitido. Usa un PDF o una imagen JPG, PNG o WEBP.")
        if MODO_SIMULADO:
            if tipo != PDF:
                raise ErrorDeLectura("Las fotos solo se leen en el modo con IA. El modo simulado lee PDF con texto.")
            crudo = lector_reglas.extraer(contenido)
        else:
            crudo = lector_ia.extraer(contenido, tipo)
    except ErrorDeLectura as e:
        resultado["error"] = str(e)
        return resultado

    # A Claude se le pide el punto como separador decimal; el lector por reglas copia los
    # importes como están impresos, así que ahí sí se aplica la regla del separador de miles.
    datos, notas = normalizar_documento(crudo, miles_con_punto=MODO_SIMULADO)
    resultado["datos"] = datos
    resultado["comprobaciones"] = comprobar(datos, notas)
    resultado["estado"] = estado_de(resultado["comprobaciones"])
    return resultado


def leer_lote(archivos: list[tuple[str, bytes]]) -> list[dict]:
    resultados = [leer_documento(nombre, contenido) for nombre, contenido in archivos]
    marcar_duplicados(resultados)
    return resultados


# ---------------------------------------------------------------------------
# Documentos de ejemplo
# ---------------------------------------------------------------------------

def ejemplos() -> list[dict]:
    """Documentos de facturas_ejemplo/, en el orden de esperado.json."""
    with open(CARPETA_EJEMPLOS / "esperado.json", encoding="utf-8") as f:
        documentos = json.load(f)["documentos"]
    return [{"archivo": d["archivo"], "nota": d.get("nota", ""), "solo_ia": bool(d.get("solo_ia")),
             "vista": (CARPETA_EJEMPLOS / "vistas" / f"{d['archivo']}.png").is_file()}
            for d in documentos if (CARPETA_EJEMPLOS / d["archivo"]).is_file()]


# ---------------------------------------------------------------------------
# Sesiones de la página web (en memoria)
# ---------------------------------------------------------------------------

def agregar_a_sesion(sesion: str, nombre: str, contenido: bytes) -> dict:
    with _lock:
        if len(_sesiones.get(sesion, [])) >= MAX_DOCUMENTOS:
            return {"ok": False, "error": f"La lista ya tiene {MAX_DOCUMENTOS} documentos. Descarga el Excel y vacíala."}
    resultado = leer_documento(nombre, contenido)  # fuera del candado: puede tardar
    with _lock:
        if sesion not in _sesiones and len(_sesiones) >= MAX_SESIONES:
            _sesiones.pop(next(iter(_sesiones)))  # se descarta la sesión más antigua
        lote = _sesiones.setdefault(sesion, [])
        lote.append(resultado)
        marcar_duplicados(lote)
        return {"ok": True, "indice": len(lote) - 1, "resultados": list(lote), "resumen": resumir(lote)}


def lote_de(sesion: str) -> list[dict]:
    with _lock:
        return list(_sesiones.get(sesion, []))


def reiniciar(sesion: str) -> None:
    with _lock:
        _sesiones.pop(sesion, None)


def estado() -> dict:
    return {
        "modo": "simulado" if MODO_SIMULADO else lector_ia.MODEL,
        "limite_mb": MAX_BYTES // (1024 * 1024),
        "ejemplos": ejemplos(),
    }


# ---------------------------------------------------------------------------
# Servidor web
# ---------------------------------------------------------------------------

class Handler(SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=str(BASE / "web"), **kwargs)

    def log_message(self, fmt, *args):  # solo registra llamadas a la API
        if args and "/api/" in str(args[0]):
            super().log_message(fmt, *args)

    def _responder(self, codigo: int, cuerpo: bytes, tipo: str, extra: dict | None = None) -> None:
        self.send_response(codigo)
        self.send_header("Content-Type", tipo)
        self.send_header("Content-Length", str(len(cuerpo)))
        self.send_header("X-Content-Type-Options", "nosniff")
        for nombre, valor in (extra or {}).items():
            self.send_header(nombre, valor)
        self.end_headers()
        self.wfile.write(cuerpo)

    def _json(self, codigo: int, datos: dict | list) -> None:
        self._responder(codigo, json.dumps(datos, ensure_ascii=False).encode("utf-8"), "application/json; charset=utf-8")

    def do_GET(self):
        url = urlparse(self.path)
        if url.path == "/api/estado":
            return self._json(200, estado())
        if url.path == "/api/excel":
            sesion = (parse_qs(url.query).get("sesion") or ["web"])[0][:64]
            lote = lote_de(sesion)
            if not lote:
                return self._json(404, {"ok": False, "error": "Todavía no hay documentos leídos."})
            return self._responder(
                200, construir_excel(lote),
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                {"Content-Disposition": 'attachment; filename="facturas_extraidas.xlsx"'})
        if url.path.startswith("/ejemplos/"):
            # Solo se sirven los archivos listados en esperado.json (y la imagen de vista previa
            # de cada uno); el nombre que llega nunca se usa como ruta libre.
            nombre = unquote(url.path[len("/ejemplos/"):])
            permitidos = {e["archivo"]: CARPETA_EJEMPLOS / e["archivo"] for e in ejemplos()}
            permitidos |= {f"vistas/{e['archivo']}.png": CARPETA_EJEMPLOS / "vistas" / f"{e['archivo']}.png"
                           for e in ejemplos() if e["vista"]}
            if nombre not in permitidos:
                return self._json(404, {"ok": False, "error": "Ejemplo no encontrado"})
            contenido = permitidos[nombre].read_bytes()
            return self._responder(200, contenido, detectar_tipo(contenido) or "application/octet-stream")
        if url.path == "/":
            self.path = "/index.html"
        return super().do_GET()

    def do_POST(self):
        ruta = urlparse(self.path).path
        try:
            largo = int(self.headers.get("Content-Length", 0))
        except ValueError:
            largo = -1
        # En base64 el archivo ocupa un tercio más; se deja margen para el resto del JSON.
        if largo < 0 or largo > MAX_BYTES * 4 // 3 + 4096:
            return self._json(413, {"ok": False, "error": f"El archivo pasa del límite de {MAX_BYTES // (1024 * 1024)} MB."})
        try:
            datos = json.loads(self.rfile.read(largo) or b"{}")
        except (json.JSONDecodeError, UnicodeDecodeError):
            return self._json(400, {"ok": False, "error": "JSON inválido"})
        if not isinstance(datos, dict):
            return self._json(400, {"ok": False, "error": "JSON inválido"})

        sesion = str(datos.get("sesion") or "web")[:64]
        if ruta == "/api/leer":
            if datos.get("ejemplo"):
                nombre = str(datos["ejemplo"])
                if nombre not in {e["archivo"] for e in ejemplos()}:
                    return self._json(404, {"ok": False, "error": "Ejemplo no encontrado"})
                contenido = (CARPETA_EJEMPLOS / nombre).read_bytes()
            else:
                nombre = Path(str(datos.get("nombre") or "documento").replace("\\", "/")).name[:120] or "documento"
                try:
                    contenido = base64.b64decode(str(datos.get("datos_b64") or ""), validate=True)
                except (binascii.Error, ValueError):
                    return self._json(400, {"ok": False, "error": "El archivo no llegó completo."})
                if not contenido:
                    return self._json(400, {"ok": False, "error": "Falta el archivo."})
            return self._json(200, agregar_a_sesion(sesion, nombre, contenido))
        if ruta == "/api/reiniciar":
            reiniciar(sesion)
            return self._json(200, {"ok": True})
        return self._json(404, {"ok": False, "error": "Ruta no encontrada"})


def servir() -> None:
    servidor = ThreadingHTTPServer(("127.0.0.1", PUERTO), Handler)
    modo = "SIMULADO (lector por reglas, sin API)" if MODO_SIMULADO else f"Claude ({lector_ia.MODEL})"
    print(f"Extractor de facturas listo en http://localhost:{PUERTO}  |  modo: {modo}")
    print("Ctrl+C para detener.")
    try:
        servidor.serve_forever()
    except KeyboardInterrupt:
        pass


# ---------------------------------------------------------------------------
# Consola
# ---------------------------------------------------------------------------

def reunir_archivos(rutas: list[str]) -> list[Path]:
    """Archivos a leer: los indicados, y de cada carpeta sus PDF e imágenes en orden alfabético."""
    archivos: list[Path] = []
    for ruta in map(Path, rutas):
        if ruta.is_dir():
            archivos += sorted(p for p in ruta.iterdir() if p.is_file() and p.suffix.lower() in EXTENSIONES)
        elif ruta.is_file():
            archivos.append(ruta)
        else:
            raise SystemExit(f"No existe: {ruta}")
    return archivos


def procesar_por_consola(rutas: list[str], salida: str) -> int:
    archivos = reunir_archivos(rutas)
    if not archivos:
        raise SystemExit("No encontré ningún PDF ni imagen en esas rutas.")
    print(f"Leyendo {len(archivos)} documentos ({'modo simulado' if MODO_SIMULADO else lector_ia.MODEL})...\n")
    resultados = leer_lote([(p.name, p.read_bytes()) for p in archivos])

    for r in resultados:
        d = r["datos"]
        if d:
            total = f"{d['moneda']} {formato_bs(d['total'])}" if d["total"] else "sin total"
            print(f"[{r['estado']:^7}] {r['archivo']}: {d['tipo_documento']} {d['numero']} del "
                  f"{d['fecha_emision'] or 'sin fecha'}, {d['emisor_nombre']}, {total}")
        else:
            print(f"[{r['estado']:^7}] {r['archivo']}")
        for linea in [r["error"]] if r["error"] else [c["detalle"] for c in r["comprobaciones"] if not c["ok"]]:
            print(f"            -> {linea}")

    resumen = resumir(resultados)
    print(f"\n{resumen['documentos']} documentos: {resumen['ok']} sin observaciones, "
          f"{resumen['revisar']} por revisar, {resumen['error']} sin leer.")
    for t in resumen["totales"]:
        print(f"  {t['moneda']}: {formato_bs(t['total_ok'])} sin observaciones y {formato_bs(t['total_revisar'])} por revisar")

    destino = Path(salida)
    destino.write_bytes(construir_excel(resultados))
    print(f"\nExcel guardado en {destino}")
    return 0


def main() -> int:
    for flujo in (sys.stdout, sys.stderr):  # una consola antigua no debe fallar por un carácter que no conoce
        if hasattr(flujo, "reconfigure"):
            flujo.reconfigure(errors="replace")
    analizador = argparse.ArgumentParser(
        description="Lee facturas y recibos (PDF o foto) y devuelve sus datos en Excel. Sin argumentos abre la página web.")
    analizador.add_argument("rutas", nargs="*", help="archivos o carpetas a leer")
    analizador.add_argument("--salida", default="facturas_extraidas.xlsx", help="archivo Excel a escribir")
    opciones = analizador.parse_args()
    if not opciones.rutas:
        servir()
        return 0
    return procesar_por_consola(opciones.rutas, opciones.salida)


if __name__ == "__main__":
    raise SystemExit(main())
