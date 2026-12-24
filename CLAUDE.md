# Localizador del almacén – Luxury Skincar's

Link: https://almacen.luxuryskincars.com · Repositorio: KriikeTT/almacen · Carpeta: `C:\Luxury Skincars Claude\almacen`

## Qué hace

Busca un piso por vehículo, código (CM-xxx) o pieza (DI, DD, 2F, 3F) y muestra el anaquel (A a G) y el nivel, en un plano y en la
vista frontal. Pensado para iPad y celular. No muestra precios.

## Cómo está armado

- `plantilla.html`: aquí se edita la página. `index.html` es generado.
- `construir.ps1`: lee `ALMACEN.xlsx` (dibujo de los 7 anaqueles) y `MODELOS.xlsx` del Escritorio de OneDrive y genera `index.html`. También usa el logo de `..\shalom-form\img-logo.txt`.
- El rango de celdas de cada anaquel está al inicio de `construir.ps1`; la posición y `NIVEL_1_ABAJO`, al inicio del script de `plantilla.html`.
- MODELOS.xlsx necesita los encabezados VEHICULO, FILAS, MODELO, AÑO y PRECIO, en cualquier orden. Si sale "0 modelos" o un error de encabezados, revisar esa fila.
- Los pisos sin código se relacionan por nombre y año (`modeloPorNombre`). Con código CM es un proveedor y sin código es otro: nunca se mezclan, y lo que no trae código solo se busca entre los modelos sin código de MODELOS.
- El nombre muestra el año completo, tal cual está escrito en MODELOS.

## Cómo se despliega

`powershell -NoProfile -ExecutionPolicy Bypass -File construir.ps1`, revisar el diff, commit y `git push`. GitHub Pages lo publica en 1 o 2 minutos.
Cloudflare solo tiene el DNS (CNAME `almacen`, "solo DNS"); no hay Worker. No borrar `CNAME` ni `.nojekyll`.

## Pendiente

- Nada pendiente. El 23/12/2026 la web coincidía con los Excel.

## Regla para Claude (siempre)

1. Antes de empezar: `git pull --rebase` (se trabaja desde dos equipos, la PC y la laptop).
2. Después de cada cambio: agrega una línea arriba del todo en "Historial de cambios" (`- DD/MM/AAAA — qué cambió`), actualiza "Pendiente" si corresponde y sube todo a GitHub en el mismo commit.
3. Este repositorio es PÚBLICO y este archivo se puede leer en internet: nunca escribas aquí claves, PIN, tokens, tarifas de pago, costos ni datos de clientes.
4. Responde en español.

## Historial de cambios

<!-- historial: lo más nuevo arriba -->
- 24/12/2026 — Pisos con y sin código siempre separados (son de proveedores distintos), también en las sugerencias; año completo tal cual MODELOS; se muestra todo lo escrito en el Excel, sin quitar repetidos
- 23/12/2026 — Changan X7 y Avanza 2022+ sin código ya no salen como CM-518 (agotado) ni CM-535; sin repetidos en un mismo nivel; Excel de las 16:57 (Changan X7 Plus completo en E6)
- 23/12/2026 — Anaqueles reordenados según ALMACEN.xlsx (22/12) y lista de modelos regenerada con MODELOS 23/12
- 23/12/2026 — Lista de modelos actualizada (MODELOS 23/12): agotados Rush mecánico CM-531, Picanto, Mazda CX5, Changan X7 Plus CM-518 y Elantra CM-554. Anaqueles sin cambios (no se leyó ALMACEN.xlsx)
- 21/12/2026 — Anaqueles reordenados según ALMACEN.xlsx (20/12) y lista de modelos: nuevos Changan CS35 Plus y Hyundai Accent 2024+; Tucson CM-516 disponible
- 19/12/2026 — Se crea este CLAUDE.md con el contexto del proyecto para trabajar también desde la laptop
- 18/12/2026 — Corregir Triton L200 (Mitsubishi), CR-V 2012-2016 y CX-30 CM-546
- 17/12/2026 — Almacen: DI + DD Santa Fe (17/12/2026)
- 17/12/2026 — Lista de modelos y almacen 17/12/2026 (23:41)
- 17/12/2026 — Lista de modelos y almacen 17/12/2026 (23:32)
- 17/12/2026 — Lista de modelos 17/12/2026: leer columnas del Excel por su encabezado
- 15/12/2026 — Almacen: quitar agotados CM-538, CM-549 y Kia Carens
- 15/12/2026 — Almacen: quitar agotados CM-516, CM-589 y Outlander; corregir Santa Fe
- 15/12/2026 — Actualizar lista de modelos y almacen (15/12/2026)
- 15/12/2026 — Actualizar lista de modelos (15/12/2026)
- 02/12/2026 — Actualizar con MODELOS.xlsx nuevo (02/12/2026)
- 01/12/2026 — Hilux con CM-507 en Anaquel A nivel 1
- 01/12/2026 — Actualizar almacén desde ALMACEN.xlsx (01/12/2026 22:18)
- 01/12/2026 — Actualizar almacén (01/12/2026): Ford Territory en G5
- 01/12/2026 — Mostrar nombre y año de cada piso (también los que no tienen código en el Excel)
- 01/12/2026 — Resaltar por completo el nivel y el producto encontrado
- 01/12/2026 — Anaqueles con el orden real (G arriba … A abajo) y sugerencias mientras escribes
- 01/12/2026 — Localizador del almacén (plano + vista del anaquel)
