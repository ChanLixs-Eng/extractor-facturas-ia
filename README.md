# Extractor de facturas con IA (demo de portafolio)

Lee facturas y recibos en PDF o en foto y devuelve sus datos ordenados en Excel: emisor, NIT,
número, fecha, cliente, cada ítem y los totales. Antes de entregar el Excel vuelve a hacer las
cuentas de cada documento y marca los que no cuadran o están repetidos.

Está pensado para el trabajo de un área contable o de un estudio que recibe decenas de facturas
de proveedores en formatos distintos y hoy las transcribe a mano.

Las empresas, personas, NIT y facturas de los ejemplos son ficticios.

## Demostración

![Demostración del extractor](capturas/demo.jpg)

A la izquierda, los documentos leídos. Al centro, la factura original. A la derecha, sus datos y
las cuentas revisadas: en esta factura el total impreso no coincide con el subtotal menos el
descuento, y el programa lo señala. La captura es del modo simulado.

El archivo [salida_de_ejemplo.xlsx](salida_de_ejemplo.xlsx) es el Excel que resulta de leer la
carpeta de ejemplos.

Estado de esta muestra: el modo simulado (lector por reglas), la validación, el Excel, la página
web y las 45 pruebas están verificados de punta a punta. El modo con IA necesita credenciales
propias: su código está escrito y probado hasta el punto de la llamada a la API, pero la lectura
real con el modelo hay que probarla con esas credenciales antes de usarla con clientes.

## Qué hace

- Recibe PDF, JPG, PNG o WEBP, de a uno o por carpetas, desde la página web o por consola.
- Extrae los datos de cabecera, el detalle de ítems y los totales.
- Deja importes, fechas y números en un formato único, vengan como `1.250,50` o `1,250.50`,
  como `14/03/2026` o `14 de marzo de 2026`.
- Rehace las cuentas de cada documento y le pone un estado:
  - **ok**: todo cuadra.
  - **revisar**: algo no cuadra, falta un dato obligatorio, hay una lectura dudosa o es un posible
    duplicado. Indica qué y por qué.
  - **error**: el archivo no se pudo leer (formato no admitido, PDF dañado, etc.).
- Muestra el documento original al lado de sus datos, para revisar sin abrir otra ventana.
- Exporta un Excel con cuatro hojas: Facturas, Detalle, Comprobaciones y Resumen.

Comprobaciones que hace el programa:

| Comprobación | Qué revisa |
|---|---|
| Datos obligatorios | Que haya número, fecha, emisor y total. |
| NIT del emisor | Que una factura lo traiga y que tenga solo dígitos. |
| Cantidad × precio de cada ítem | Que cantidad por precio, menos el descuento, dé el subtotal del ítem. |
| Suma de los ítems | Que los ítems sumen el subtotal (o el total, si el documento no trae subtotal). |
| Subtotal − descuento = total | Que el total impreso sea el que corresponde. |
| Posible duplicado | Que no haya otro documento del mismo emisor, tipo y número en el lote. |
| Lectura | Dudas que dejó el lector: un dato borroso, una fila que no se pudo separar, un valor que no es un número. |

Una comprobación solo se aplica si el documento trae los datos para hacerla. Se acepta una
diferencia de un centavo por redondeo.

## El principio: quien lee, solo copia

**Ni el modelo de lenguaje ni el lector por reglas hacen cuentas ni completan datos.**

- Al lector se le pide transcribir lo que está impreso. Si un dato no figura, el campo queda vacío;
  si un total está mal sumado, se copia igual.
- Las sumas y multiplicaciones las repite `validacion.py` con `decimal.Decimal` (sin `float`), y lo
  que no cuadra queda en "revisar" con la cuenta a la vista: `2.330,00 − 0,00 = 2.330,00, pero el
  total dice 2.430,00`.
- En el modo con IA la respuesta sale con un esquema JSON fijo (salida estructurada), así que
  siempre trae los mismos campos. El modelo puede además dejar notas de lectura cuando algo no se
  ve bien, y cada nota deja el documento en "revisar".
- En el Excel, los importes son números y las fechas son fechas, escritos desde `Decimal` sin
  pasar por `float`. Los textos que vienen del documento se guardan siempre como texto: aunque una
  factura traiga algo como `=HYPERLINK(...)`, Excel no lo ejecuta como fórmula.

## Los dos modos de lectura

| | Modo con IA | Modo simulado |
|---|---|---|
| Quién lee | Claude (`lector_ia.py`) | Reglas y expresiones regulares (`lector_reglas.py`) |
| Qué lee | PDF de cualquier formato, escaneos y fotos | PDF que traen texto, con rótulos habituales |
| Necesita credenciales | Sí | No |
| Para qué sirve | El uso real | Probar la demo y correr las pruebas sin costo |

Los dos entregan los datos en el mismo formato y pasan por la misma validación y el mismo Excel.

## Archivos

| Archivo | Para qué sirve |
|---|---|
| `extractor.py` | Programa principal: elige el lector, arma el resultado de cada documento, sirve la página web y atiende la consola. |
| `lector_ia.py` | Lectura con Claude: instrucciones, esquema de salida y llamada a la API. |
| `lector_reglas.py` | Lectura sin IA de PDF con texto (modo simulado). |
| `validacion.py` | Formato único de importes y fechas, comprobaciones aritméticas, duplicados y resumen del lote. |
| `exportar_excel.py` | Arma el libro de Excel. |
| `pruebas.py` | Las 45 pruebas. |
| `web/index.html` | Página web: carga de archivos, documento original, datos y descarga del Excel. |
| `facturas_ejemplo/` | Siete PDF en cuatro formatos y una foto, con `esperado.json` (los datos de cada uno). |
| `generar_ejemplos.py` | Dibuja los documentos de ejemplo a partir de `esperado.json`. |
| `salida_de_ejemplo.xlsx` | El Excel que sale de leer `facturas_ejemplo/`. |
| `requirements.txt` | Dependencias: el SDK de Anthropic, `pypdf` y `openpyxl`. |

Los ejemplos incluyen a propósito una factura con el total mal sumado, una factura repetida y una
foto, para mostrar los tres estados.

## Cómo correrlo

Requisitos: Python 3.12 o superior.

Desde la carpeta del proyecto:

```powershell
pip install -r requirements.txt
```

Para probarlo sin credenciales ni costo, activa el modo simulado:

```powershell
$env:EXTRACTOR_MODO_SIMULADO = "1"
```

Para el modo con IA, en cambio, hacen falta credenciales de Anthropic (una vez):

```powershell
ant auth login
```

o bien define la variable `ANTHROPIC_API_KEY` con una clave creada en la Consola de Anthropic.

Arrancar la página web:

```powershell
python extractor.py
```

Abre http://localhost:8000 en el navegador y pulsa "Probar con ejemplos" o arrastra tus archivos.
Para usar otro puerto: `$env:EXTRACTOR_PUERTO = "8080"`. La dirección
http://localhost:8000/?ejemplos=1 carga los ejemplos al abrir.

### Por consola

Lee una carpeta (o archivos sueltos) y escribe el Excel:

```powershell
python extractor.py facturas_ejemplo --salida marzo.xlsx
```

```text
[  ok   ] factura_ferreteria_001245.pdf: factura 1245 del 2026-03-14, Ferretería El Tornillo Feliz S.R.L., BOB 8.242,70
[revisar] factura_ferreteria_001245_copia.pdf: factura 1245 del 2026-03-14, Ferretería El Tornillo Feliz S.R.L., BOB 8.242,70
            -> Mismo emisor y número que «factura_ferreteria_001245.pdf».
[revisar] factura_imprenta_000912.pdf: factura 912 del 2026-07-18, Imprenta Gráfica Kantuta, BOB 2.430,00
            -> 2.330,00 − 0,00 = 2.330,00, pero el total dice 2.430,00.
[ error ] recibo_taller_foto.jpg
            -> Las fotos solo se leen en el modo con IA. El modo simulado lee PDF con texto.

8 documentos: 5 sin observaciones, 2 por revisar, 1 sin leer.
  BOB: 15.113,20 sin observaciones y 10.672,70 por revisar
```

(La salida real lista los ocho documentos; aquí se muestran cuatro.)

## El Excel

| Hoja | Contenido |
|---|---|
| Facturas | Una fila por documento: estado, tipo, número, fecha, emisor, NIT, cliente, moneda, subtotal, descuento, total, cantidad de ítems y observaciones. Las filas por revisar van resaltadas. |
| Detalle | Una fila por ítem: descripción, cantidad, precio unitario, descuento y subtotal. |
| Comprobaciones | Cada cuenta rehecha, con su resultado y el detalle. |
| Resumen | Totales por moneda, separados en "sin observaciones" y "por revisar". Son fórmulas sobre la hoja Facturas: si se corrige allí un importe o un estado, el resumen se actualiza. |

Lo que un documento no muestra queda en blanco, no en cero.

## Pruebas

```powershell
python pruebas.py
```

Son 45 pruebas con `unittest`, sin llamar a la API:

- **Lector por reglas, de punta a punta (8 pruebas).** Lee cada PDF de `facturas_ejemplo/` y compara
  el resultado, campo por campo, con `esperado.json`, que son los datos con que se dibujaron los
  PDF. También prueba un formato que no está entre los ejemplos, una fila que no se puede separar
  en columnas y archivos que no se pueden leer (PDF sin texto, PDF dañado, un archivo que no es lo
  que su nombre dice).
- **Comprobaciones (12 pruebas).** Cada tipo de error aritmético, la tolerancia de un centavo, los
  datos que faltan y los duplicados. El veredicto sobre cada ejemplo se contrasta con un cálculo
  independiente hecho con centavos enteros en vez de `Decimal`.
- **Formato único (7 pruebas).** Importes en los dos estilos de separadores, fechas y documentos.
- **Lector con IA sin la API (6 pruebas).** La petición que se arma para un PDF y para una foto, el
  esquema de salida, qué se hace con cada tipo de respuesta (rechazo, respuesta cortada, JSON
  inválido) y el recorrido completo con un lector de mentira en lugar de la llamada.
- **Excel (5 pruebas).** Se vuelve a abrir el archivo generado y se revisan hojas, tipos de celda,
  importes, fórmulas del resumen y que un texto con `=` no quede como fórmula.
- **Servidor (7 pruebas).** La página, la subida de un archivo, la descarga del Excel, el
  aislamiento entre listas, peticiones inválidas y que no se sirva ningún archivo fuera de los
  ejemplos.

## Límites conocidos

- El modo simulado no lee fotos ni PDF escaneados, y depende de que el PDF use rótulos habituales
  ("Factura N°", "NIT", "Fecha", "Total"...) y una tabla con columnas separadas. Toma como emisor
  la primera línea del documento. Para formatos libres está el modo con IA.
- Un importe con un solo separador y tres cifras detrás, como `1.250`, se toma como mil doscientos
  cincuenta. Es la lectura habitual en facturas, pero es una regla, no una certeza.
- Con fechas de solo números se asume día/mes/año.
- Cada archivo puede pesar hasta 5 MB y se lee como un solo documento (un PDF con varias facturas
  no se separa).
- El duplicado se detecta dentro del lote que se está leyendo, no contra facturas de meses
  anteriores.
- El programa revisa la aritmética del documento. No verifica el NIT ni la factura contra
  Impuestos Nacionales.
- La página web guarda los resultados en memoria mientras el programa está abierto y solo atiende
  en el propio equipo (`127.0.0.1`).

## Detalles técnicos

- Modelo: `claude-opus-5-5` por la API de Anthropic (SDK oficial de Python). El PDF viaja como
  documento y la foto como imagen, en base64, sin pasar por un OCR aparte.
- Salida estructurada con un esquema JSON estricto: todos los campos son obligatorios, y los
  importes y fechas van como texto; un campo vacío significa que el dato no figura.
- Las instrucciones del sistema son las mismas en todas las llamadas y se envían marcadas para
  caché de prompt.
- Se activa el respaldo automático del lado del servidor (`fallbacks`): si el modelo principal
  declina un documento, la API lo reintenta con un modelo alternativo en la misma llamada.
- Las instrucciones indican tratar el contenido del documento como datos: si una factura trae
  texto que parece una orden para el modelo, no se sigue.
- El tipo de archivo se decide por sus primeros bytes, no por el nombre.
- Servidor: `http.server` de la biblioteca estándar, sin framework web. El texto del PDF se obtiene
  con `pypdf` y el Excel se escribe con `openpyxl`.
- Los documentos de ejemplo se generan con `python generar_ejemplos.py` (necesita `reportlab`,
  `pillow` y `pypdfium2`, que el extractor no usa) y ya vienen incluidos en el repositorio.

Siguientes pasos para producción (no incluidos en esta demo):

- Medir la exactitud del modo con IA sobre facturas reales del cliente antes de confiarle el volumen.
- Pantalla para corregir un dato y volver a validar sin salir de la página.
- Detección de duplicados contra el histórico, en una base de datos.
- Carga directa al sistema contable o ERP en lugar del Excel.
- Lectura del código QR de la factura para contrastar los datos.
- Inicio de sesión y registro de quién subió y aprobó cada documento.

## Autor y licencia

Desarrollado por **Juan Luis Barrancos** ([GitHub](https://github.com/ChanLixs-Eng) · [LinkedIn](https://www.linkedin.com/in/juan-luis-barrancos-878686290)).

© 2026 Juan Luis Barrancos. Todos los derechos reservados.

Este repositorio es una muestra de portafolio. Puedes ver el código y ejecutarlo para evaluarlo, pero no está permitido copiarlo, modificarlo, redistribuirlo ni usarlo en otros proyectos sin autorización escrita del autor. El detalle está en el archivo [LICENSE](LICENSE).

¿Necesitas pasar facturas a Excel o a tu sistema sin transcribirlas a mano? Escríbeme por LinkedIn.
