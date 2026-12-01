# Gestor de facturación y presupuestos

Aplicación de gestión interna hecha en **Python**, sin frameworks: servidor HTTP propio, base de datos **SQLite** y una interfaz web de una sola página en JavaScript. Se abre en el navegador, pero solo escucha en `127.0.0.1`, así que nadie más de la red puede acceder.

Pensada para llevar el seguimiento de facturas pendientes de una pequeña empresa o agencia.

## ✨ Funcionalidades

- **Clientes y proyectos**: ficha de cliente, proyectos con importe total y costes asociados para controlar el margen.
- **Facturas**: estados *en curso / pendiente / emitida*, fechas previstas y de emisión, y control de cobro.
- **Facturación recurrente**: genera automáticamente las facturas mensuales de los clientes con cuota fija (días de cobro configurables, fecha de inicio y fin) para los próximos meses.
- **Pagos fraccionados**: divide un proyecto en varios pagos con un solo paso.
- **Presupuestos**: líneas con unidades, precio, descuento e IVA, cálculo automático de subtotal/IVA/total, reparto de pago en porcentajes, estados (enviado, aceptado…), notas de seguimiento y duplicado de presupuestos.
- **De presupuesto a factura**: al aceptar un presupuesto se preparan las facturas vinculadas por porcentaje o importe.
- **Documentos**: exportación a **PDF**, **Excel editable** y vista de impresión.
- **Panel y calendario**: vistas de resumen, calendario, facturas, presupuestos, proyectos y clientes.
- **Copias de seguridad**: una copia diaria automática en `copias_seguridad/`, conservando las últimas 14.

## 🛠️ Tecnologías

Python 3.9+ · SQLite · `http.server` · HTML/CSS/JavaScript (sin dependencias en el frontend) · `openpyxl` y `reportlab` para Excel y PDF

## 🚀 Uso

```bash
# Solo si quieres exportar a Excel y PDF
pip install openpyxl reportlab

python facturacion_esentia_presupuestos.py
```

Se abrirá el navegador en `http://127.0.0.1:8765/`. Para cerrar, usa el botón **Cerrar programa** o `Ctrl+C`.

Los datos se guardan en `facturacion.db`, junto al script.

## 🔒 Privacidad

Todo funciona en local: no hay servidores externos ni envío de datos.