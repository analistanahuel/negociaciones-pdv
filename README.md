# Negociaciones PDV

App instalable (Android y iPhone) con la negociación de cada punto de venta de Vifood:
vencimientos, descuentos en factura, contratos, volumen por mes y polo gastronómico.

- **Promotor:** ve solo sus clientes.
- **Supervisor:** ve los clientes de su mesa y puede filtrar por promotor.
- **Jefe de ventas:** ve todas las mesas.

Cada usuario entra con su número de celular. La contraseña se revisa del lado de Google.

## Dónde están los datos

Este repositorio tiene **solo el código de la app**. Los clientes, descuentos, usuarios y
celulares están en una planilla privada de Google, que la app consulta a través de un
Apps Script (`apps_script/Code.gs`).

Cada mes se pegan en la planilla las bases del Mapeo General (NEGOCIACIONES, BULTOS, PADRON
y la tabla dinámica de VENTA) y se usa el menú **Negociaciones PDV > Actualizar datos de la app**.
La pestaña LEEME de la planilla tiene el paso a paso.

## Archivos

- `index.html`: la app.
- `manifest.webmanifest`, `icons/`: para instalarla en el celular.
- `sw.js`: guarda la app para abrirla sin señal (los datos los guarda cada celular).
- `apps_script/Code.gs`: el script que va en la planilla de Google.
