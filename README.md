# Listado de compras desde XML

Convierte los XML de facturas electrónicas que llegan a las carpetas "Compras Med - Carat / Latin / Humans" en el Excel de compras que hoy prepara Karin. Ese Excel se carga en el generador de TXT de detracciones, que no cambia.

No envía, no paga y no modifica los XML. Lo que el XML no trae se deja marcado para el personal operativo; no se inventa.

En producción corre automático desde n8n: cada lunes lee las carpetas de Karin y le envía por correo el Excel con las facturas nuevas. El flujo de n8n y su guía de instalación (`n8n/INSTALACION.md`) no se publican en este repositorio. Este README describe el generador, que también se puede usar a mano.

## Uso

```powershell
python -m pip install -r requirements.txt
python generar_listado.py --entrada "carpeta con los XML" --salida "carpeta de resultados" --periodo 202611
```

`--entrada` se recorre completa, con subcarpetas (ATL, Digital…). `--periodo` es opcional: los comprobantes emitidos en otro mes quedan en incidencias. `--lote` (opcional) nombra los archivos; n8n lo usa en lugar del periodo. El resumen sale en JSON por consola para que n8n lo lea.

Códigos de salida: 0 listo, 1 no hay XML, 2 ya existe un resultado para exactamente esos XML (mismos nombres y contenido). Un XML ilegible no detiene el lote: queda como ERROR en incidencias. Si una ejecución se interrumpe a la fuerza puede quedar una subcarpeta incompleta: borrarla antes de reintentar.

## Resultados

Cada ejecución crea la subcarpeta `LISTADO XML <lote o periodo> <huella>` dentro de `--salida`; nunca se sobrescribe una existente.

| Archivo | Para qué |
|---|---|
| `LISTADO XML <lote o periodo> <huella>.xlsx` | Hojas CARAT, LATIN y HUMANS con las 32 columnas del listado actual. Se carga en el generador de TXT. |
| `… - cuentas BN.csv` | Cuentas de detracción que declaró cada proveedor en su XML. Se carga con **Importar cuentas BN** del generador de TXT. |
| `… - incidencias.csv` | XML ilegibles, de otra empresa, fuera de periodo o repetidos. |

Las columnas AG a AI (Origen DT, Alertas, Archivo XML) son para revisión. El generador de TXT lee solo hasta AF y las ignora. Antes de cargar el Excel, filtrar **Alertas** no vacías.

## Reglas

- **Empresa:** por RUC del adquiriente, no por nombre ni carpeta.
- **Código DT:** el que declara el proveedor en el XML. Si el bloque de detracción viene sin código, o no hay bloque y la factura supera S/700 (o trae la leyenda de detracción, o es en dólares sin T/C), DT queda vacía con alerta. Ojo: el generador de TXT trata DT vacía como 022.
- **Dólares:** los montos van en soles con el T/C del proveedor. El XML no trae T/C; se deduce del monto de detracción en soles que declara el proveedor, solo si con 3 decimales reproduce ese monto al céntimo (si el proveedor redondeó la detracción, el T/C deducido puede diferir en milésimas: por eso la alerta pide verificarlo con el PDF) y queda entre 2.5 y 5.0 (fuera de ese rango el proveedor declaró mal el monto). Si no, los montos y el T/C quedan vacíos con alerta "T/C PENDIENTE" (el generador de TXT rechaza la fila hasta completarlos).
- **Alertas:** porcentaje que no corresponde al código, código distinto de 019/022/037, monto del proveedor que difiere en más de S/1 del calculado o en otra moneda, cuenta BN inválida, cuentas distintas para un mismo proveedor, RUC del proveedor inválido, IGV que no es 18% ni 10.5%, tributos sin columna, bases e impuestos que no suman el total, total con impuestos distinto del importe a pagar.
- **Textos del proveedor** que empiezan con `=`, `+`, `-` o `@` se guardan como texto, no como fórmula.
- **Fecha Ven.:** la de la cuota que vence primero si el XML no trae vencimiento general.
- **Repetidos:** el mismo comprobante (adquiriente, RUC, tipo, serie, número) con los mismos datos aparece una vez. Con datos distintos aparecen ambos con alerta y el generador de TXT los rechaza.
- **Sin dato a propósito:** O., T.Bien y D. Número quedan vacías; D. Fecha lleva `/  /` como en el listado manual. El XML no dice si una detracción ya se pagó.

## Servicio para n8n

`servicio.py` expone `POST /procesar` dentro de la red interna de Docker. Recibe `{"lote": "LOTE AAAA-MM-DD", "periodo": "AAAAMM" (opcional), "adjuntos": [{"nombre", "origen", "contenido" (base64)}]}`, saca los XML de los .rar/.zip/.7z con bsdtar leyéndolos a memoria, con nombres propios (nunca usa las rutas internas, y rechaza comprimidos con nombres que se pisan), corre el generador en una carpeta temporal y devuelve el resumen con los tres archivos en base64. Un adjunto dañado no detiene el lote: vuelve en `adjuntos_con_error`. Exige `Authorization: Bearer <SERVICIO_TOKEN>`.

### Despliegue en Easypanel

1. En el mismo proyecto donde corre n8n: **+ Service → App**, nombre `detracciones-xml`.
2. **Source:** GitHub, este repositorio, rama `main`.
3. **Build:** Dockerfile (está en la raíz).
4. **Environment:** `SERVICIO_TOKEN=<64 caracteres aleatorios>` (mínimo 32). n8n usa el mismo valor en su credencial Header Auth: `Authorization: Bearer <token>`.
5. **Domains:** ninguno. El servicio escucha en el puerto 8080 y solo debe ser accesible desde n8n por la red interna.
6. **Deploy.** Desde n8n, el servicio queda en `http://<proyecto>_detracciones-xml:8080/procesar`. Confirmar el nombre interno en el panel del servicio.

## Pruebas

Las pruebas no se publican en este repositorio porque incluyen datos reales de un proveedor (RUC y cuenta BN).
