# Cambios

Formato: una entrada por versión publicada, la más nueva arriba. La versión es la de
`installer/setup.iss` (`MyAppVersion`), `actualizador.py` (`VERSION`) y el tag de la release.

## 1.4.0 - 2026-12-07

### Nuevo
- **Actualización desde la app**: al abrir consulta si hay una versión nueva y el pie de la
  ventana ofrece **Actualizar a x.x.x**. Descarga el instalador, comprueba su SHA-256 contra el
  `SHA256SUMS.txt` de la release, lo instala y la app vuelve a abrir sola. Ya no hace falta bajar
  el instalador a mano (salvo para llegar a esta versión).
- El pie de la ventana muestra la versión instalada y el botón **Buscar actualizaciones**.
- Sin conexión la app funciona igual. Lo único que usa la red es esa consulta y la descarga, a
  GitHub; no se envía ningún dato de ventas ni de reglas.

### Interno
- `actualizador.py` (solo biblioteca estándar) lleva `VERSION`; una prueba controla que coincida
  con `installer/setup.iss` y con este archivo.
- El instalador vuelve a abrir la app también en modo silencioso.

## 1.3.1 - 2026-12-07

### Arreglos
- Dos condiciones de una regla sobre la **misma columna** ahora son alternativas (usuario A o
  usuario B). Antes se exigían las dos a la vez, algo que no se cumple nunca, y la regla no
  reasignaba nada: las ventas quedaban en la sucursal de origen.
- La rueda del mouse ya no cambia el valor de los desplegables. Al recorrer la lista de reglas
  con la rueda, "Buscar en" pasaba sola a la columna siguiente y la regla dejaba de coincidir.
  Ahora la rueda mueve la lista de reglas.

## 1.3.0 - 2026-12-07

### Nuevo
- **Reglas con varias condiciones**: el botón **+ Y** suma otra condición a una regla (hasta
  tres) y la regla se aplica solo a las ventas que cumplen todas. Sirve, por ejemplo, para un
  usuario que factura en un punto de venta puntual para un canal.
- **Más campos para buscar** en las reglas: punto de venta, tipo (FCV, NCV, NDV), letra, cliente
  (razón social) y CUIT del cliente.
- **Comparar por "contiene" o "es igual"**. Con "es igual" el punto de venta se compara por
  número (`5` es `00005` y no agarra el `15`); al elegir punto, tipo o letra la app lo propone.
- Los perfiles guardados con versiones anteriores siguen funcionando sin tocarlos.

### Arreglos
- Un texto de regla que es solo un número (por ejemplo `5`) ya no puede volver como `5.0` al
  recargar el perfil.
- Las celdas vacías del Excel ya no coinciden con textos como "na" o "nan".
- Una regla que nombra una columna que el Excel no trae no se aplica (antes pasaba lo mismo con
  la única condición; ahora vale para cualquiera de las tres).

### Interno
- `core.mascara_regla()` devuelve las filas que cumple una regla; `generar_reporte()` la usa.
- La ventana abre más ancha (1080 px) para que entre la columna de comparación.

## 1.2.0 - 2026-11-03

### Nuevo
- Pestaña **Excluir facturas**: buscá comprobantes del Excel cargado por cliente (razón social),
  punto de venta, número o tipo (FCV, NCV, NDV) en campos separados; no lista nada hasta buscar.
  Excluí las seleccionadas o todas las listadas, con motivo opcional. Lista de excluidas con
  filtro y **Restaurar**.
- Las exclusiones persisten en `%APPDATA%\RankingVentas\facturas_excluidas.csv` y se aplican en
  cada reporte, aunque se vuelva a procesar el mismo mes. No dependen del perfil de reglas.
- El reporte descarta esas facturas antes de las reglas, lo registra y agrega una hoja
  **Excluidas** con el detalle y el motivo.
- La app ahora entiende la estructura del export "Resumido" del ERP (fila de cliente + filas de
  comprobante): cada comprobante sabe su cliente y CUIT, y su número se desarma en letra,
  punto de venta y número (`Localidad Documento`); el tipo sale de `Dirección Tipo`.

### Interno
- `core.leer_erp()` lee el Excel una sola vez para las reglas y para excluir facturas;
  `generar_reporte()` acepta `archivo_exclusiones`.

## 1.1.2 - 2026-11-03

### Nuevo
- Ícono propio (barras de ranking sobre azul) en la ventana, la barra de tareas, el `.exe`,
  el instalador y el desinstalador. Se genera con `installer/hacer_icono.py` (solo biblioteca
  estándar).

### Arreglos
- El botón dice "Generar reporte", sin el glifo.
- Los nombres de perfil reservados de Windows (`CON`, `NUL`, `COM1`, `LPT1`..., con o sin
  extensión) y los que terminan en punto o espacio se rechazan al crear o guardar un perfil.
- El tema de la interfaz se aplica sin `except/pass`; docstrings sin referencias a la versión
  web vieja.

## 1.1.1 - 2026-11-03

### Arreglos
- Las reglas se leen en el hilo principal antes de lanzar la generación (antes el hilo de
  trabajo tocaba variables de la interfaz).
- Las reglas que se crean en el primer uso (perfil `Default`) son ejemplos genéricos que no
  coinciden con datos reales; muestran los tres casos típicos. Los perfiles existentes no
  cambian.
- Si una sucursal se llama igual que una razón social, el reporte ya no falla al armar los
  datos de los gráficos.

## 1.1.0 - 2026-11-03

### Nuevo
- Las reglas pueden buscar en `Razon Social Empresa - Division` (la razón social tal como
  viene del ERP, con la división). Sirve para separar las ventas "Empresa" de las "Prueba" de
  una misma sucursal: por ejemplo, *contiene "Prueba" → sucursal "CENTRO PRUEBA"*. El
  autocompletado ofrece los valores reales con división.
- Una regla con "Nueva Sucursal" vacía deja la sucursal como está y solo reasigna la razón
  social (antes la dejaba vacía).
- Pruebas automáticas de `core.py` (`tests/test_core.py`, `unittest`, Excel sintético).

### Arreglos
- El cuadro de error al generar el reporte nunca aparecía (`NameError`: la excepción ya no
  existía cuando corría el aviso). Lo mismo pasaba con la etiqueta de autodetección.
- El histórico acumulado se guarda recién cuando el Excel quedó escrito. Si la generación
  falla o se cancela el guardado, `datos_acumulados.csv` no cambia.
- Si no se puede guardar el reporte (típico: el archivo está abierto en Excel), aparece un
  aviso con la ruta y el histórico no se toca. Antes el error se perdía.
- Si todas las ventas quedan excluidas (reglas `EXCLUIR`, fechas inválidas, sin sucursal), se
  avisa con un mensaje claro en vez de fallar.
- Una razón social vacía ya no hace fallar el resumen del mes ni la hoja del reporte
  (se muestra `N/A`).
- La columna de la tabla de reglas dice "Contiene el texto" (antes "Texto Exacto", que era
  engañoso: la comparación siempre fue "contiene").

## 1.0.1 - 2026-09-29

- Neutraliza la inyección de fórmulas en el Excel de salida (`celda_segura`).
- Instalador Inno Setup con `SHA256SUMS.txt` en la release.

## 1.0.0 - 2026-09-29

- Primera versión de escritorio (Tkinter): reglas por perfil, histórico acumulado mes a mes,
  reporte con rankings y gráficos.
