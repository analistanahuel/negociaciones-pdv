# Negociaciones PDV

App instalable (Android y iPhone) con la negociación de cada punto de venta de Vifood:
vencimientos, descuentos en factura, contratos, volumen por mes y polo gastronómico.

- **Promotor:** ve solo sus clientes.
- **Supervisor:** ve los clientes de su mesa y puede filtrar por promotor.
- **Jefe de ventas:** ve todas las mesas.

Cada usuario entra con su número de celular. La contraseña se revisa del lado de Google.

## Dónde están los datos

Este repositorio tiene **solo el código de la app**. Los clientes, descuentos, usuarios y
celulares están en una planilla privada de Google ("Negociaciones_PDV_datos"), que la app
consulta a través de un Apps Script (`apps_script/Code.gs`).

| Pestaña | Qué tiene |
|---|---|
| PDV | Una fila por cliente con negociación |
| VENTA | Venta por cliente y mes (bultos e importes) |
| CONTRATOS | Lo que dice cada contrato y su link al Drive |
| PENDIENTES | Contratos pendientes de lectura |
| USUARIOS | Perfil, nombre, VDR o mesa, celular y si está activo |
| CONFIG | Fuente y fecha de los datos |

Para actualizar los datos se edita la planilla: la app toma los cambios la próxima vez que
cada usuario la abre o toca **Actualizar**.

## Archivos

- `index.html`: la app.
- `manifest.webmanifest`, `icons/`: para instalarla en el celular.
- `sw.js`: guarda la app para abrirla sin señal (los datos los guarda cada celular).
- `apps_script/Code.gs`: el script que va en la planilla de Google.
