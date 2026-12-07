# JZSellRanks (Ranking de Ventas)

App de escritorio para Windows que arma, mes a mes, el ranking de ventas por sucursal y por
razón social a partir del Excel exportado del ERP. Trabaja sin navegador y sin internet: la red
solo se usa para avisar y bajar actualizaciones. Parte de **JZTech Suite**.

- Aplica **reglas configurables** para reasignar ventas a otra sucursal o razón social (por
  vendedor, usuario creador, localidad o sucursal), guardadas en **perfiles**.
- Autocompleta las reglas con los valores reales que detecta en el Excel cargado.
- Mantiene un **histórico acumulado**: cada mes procesado se suma a los anteriores.
- Genera un Excel con ranking de locales y de empresas, variación de posición contra el mes
  anterior, gráficos de evolución y de torta.

- [Instalación (usuarios)](#instalación-usuarios)
- [Cómo se usa](#cómo-se-usa)
- [Detalle técnico](#detalle-técnico)
- [Configuración y datos](#configuración-y-datos)
- [Desarrollo: correr desde el código](#desarrollo-correr-desde-el-código)
- [Construir el ejecutable y el instalador](#construir-el-ejecutable-y-el-instalador)
- [Limitaciones conocidas](#limitaciones-conocidas)
- [Contribuir y licencia](#contribuir-y-licencia)

---

## Instalación (usuarios)

1. Descargar `RankingVentas_Setup_x.x.x.exe` desde
   [Releases](https://github.com/Jonnyonz/JZSellRanks/releases/latest).
2. Ejecutarlo y seguir el asistente. **No requiere permisos de administrador** (instala para el
   usuario actual; el asistente permite elegir instalar para todos).
3. Queda en el menú Inicio y, opcionalmente, en el Escritorio.

No hace falta instalar Python: el ejecutable trae todo. Es una app de escritorio (no usa
servidor ni Docker) para Windows de 64 bits.

### Actualizar

Desde la 1.4.0 la app se actualiza sola, sin bajar el instalador a mano:

- Al abrir consulta si hay una versión nueva. El pie de la ventana muestra la versión instalada
  y, si hay otra, el botón **Actualizar a x.x.x**. También se puede pedir con **Buscar
  actualizaciones**.
- Al aceptar, descarga el instalador de la release, comprueba su SHA-256 contra el
  `SHA256SUMS.txt` publicado (si no coincide, no instala nada), lo ejecuta, se cierra y vuelve a
  abrir en la versión nueva. Los perfiles de reglas, las facturas excluidas y el histórico se
  conservan. Conviene guardar antes los cambios de reglas.
- Sin conexión la app funciona igual: solo avisa que no pudo comprobar.
- Lo único que sale de la PC es la consulta a `api.github.com` y la descarga desde
  `github.com`; no se envía ningún dato de ventas ni de reglas.
- Para pasar de una versión anterior a la 1.4.0 hay que instalar esa una vez a mano, como
  arriba.

---

## Cómo se usa

### 1. El Excel de entrada

El archivo exportado del ERP tiene que ser `.xlsx` con:

- una hoja llamada **`Sheet2`**,
- los encabezados en la **fila 2**,
- estas columnas (los nombres tienen que coincidir; se ignoran espacios en los extremos y
  saltos de línea):

| Columna | Obligatoria | Uso |
|---|---|---|
| `Sucursal` | Sí | Agrupación principal. Las filas sin sucursal se descartan. |
| `Código Fecha Documento` | Sí | Mes de la venta. Las fechas inválidas se descartan. |
| `Total Total` | Sí | Total. |
| `Neto Gravado Neto Gravado` | Sí | Subtotal. |
| `IVA IVA` | Sí | IVA. |
| `Razon Social Empresa - Division` | Sí | Razón social (sin tilde en "Razon"). Para el reporte se le quita la división (" - Empresa" / " - Prueba"); en las reglas se busca sobre el valor completo. |
| `Vendedor`, `Usuario Creador`, `Localidad Documento` | No | Solo para las reglas. |

Los montos que no son números se toman como 0.

### 2. Las reglas (pestaña "Reglas y Razones Sociales")

Cada regla dice: *si la columna X **contiene** (o **es igual** a) el texto T, sin distinguir
mayúsculas, opcionalmente solo cuando la sucursal actual es S, asignar la sucursal A (si se
indica) y la razón social R (si se indica)*.

- La columna X puede ser `Vendedor`, `Usuario Creador`, `Localidad Documento`, `Sucursal` o
  `Razon Social Empresa - Division`. Esta última es la razón social tal como viene del ERP,
  **con la división**: sirve para separar las ventas "Empresa" de las "Prueba" de una misma
  sucursal (por ejemplo, *contiene "Prueba" → sucursal "CENTRO PRUEBA"*).
- También puede ser un dato que la app arma de cada comprobante: `Punto` (punto de venta),
  `Tipo` (FCV, NCV, NDV), `Letra`, `Cliente` (razón social del cliente) y `CUIT Cliente`.
- **Comparar**: "contiene" o "es igual". Con "es igual" el punto de venta se compara por número
  (`5` es lo mismo que `00005`, y no agarra el `15`). Al elegir `Punto`, `Tipo` o `Letra` la app
  propone "es igual".
- **Varias condiciones**: el botón **+ Y** suma otra condición a la regla, hasta tres. La regla
  se aplica solo a las ventas que cumplen **todas** (por ejemplo, *Usuario Creador contiene
  "ana" y además Punto es igual a 5 → sucursal "CANAL WEB"*). Una condición sin texto no cuenta.
  Si dos condiciones miran la **misma columna** son alternativas: *Punto es igual a 20 y además
  Usuario Creador es igual a "Ana" y además Usuario Creador es igual a "Beto"* toma el punto 20
  facturado por cualquiera de los dos.
- Si se deja vacío "Nueva Sucursal", la sucursal no cambia (solo se reasigna la razón social).
- Se aplican **en orden**, de arriba hacia abajo: una regla ve el resultado de las anteriores.
- Asignar la sucursal **`EXCLUIR`** (en mayúsculas) saca esas ventas del reporte.
- Las reglas se guardan en **perfiles** (Nuevo, Guardar como, Eliminar). Siempre queda al
  menos uno.
- Al elegir un Excel en la otra pestaña, la app lee sus valores reales (vendedores, usuarios,
  localidades, sucursales, razones sociales) y los ofrece en los desplegables de las reglas.

### 3. Generar (pestaña "Ejecutar Reporte")

Elegir el Excel, generar y elegir dónde guardar. El nombre sugerido es
`Reporte_<Mes>_<Año>.xlsx`, o `Reporte_Acumulado_<Mes1>_a_<MesN>.xlsx` si hay varios meses.

El reporte incluye **todos los meses del histórico**. Si el Excel nuevo trae un mes que ya
estaba, ese mes se reemplaza por los datos nuevos. El botón de reinicio borra el histórico.

### 3b. Excluir facturas (pestaña "Excluir facturas")

Hay comprobantes que por distintos motivos no deben sumar en el ranking. Con el Excel ya elegido
en la otra pestaña:

- Buscá por **cliente** (razón social, "contiene"), **punto de venta**, **número** o **tipo**
  (FCV factura, NCV nota de crédito, NDV nota de débito), en campos separados. No se lista nada
  hasta que buscás.
- Seleccioná los comprobantes y apretá **Excluir seleccionadas** (o **Excluir todas las
  listadas**). Se pide un motivo opcional.
- Las exclusiones quedan guardadas en `facturas_excluidas.csv` (ver "Configuración y datos") y se
  aplican cada vez que generás el reporte, aunque vuelvas a procesar el mismo mes. No dependen
  del perfil de reglas. Abajo está la lista de excluidas, con filtro y **Restaurar**.
- El reporte descarta esas facturas antes de aplicar las reglas, lo dice en el registro y agrega
  una hoja **Excluidas** con el detalle (tipo, documento, fecha, cliente, sucursal, total, motivo).

Cómo identifica la app cada factura: el export "Resumido" del ERP intercala una fila de cliente
(sin sucursal: razón social, CUIT, código) y debajo sus comprobantes, y cada columna tiene dos
sentidos. En las filas de comprobante, `Dirección Tipo` trae el tipo y `Localidad Documento` el
número (`A00005-00012345` = letra, punto de venta, número). La clave es `tipo|documento`.

### 4. Qué contiene el Excel generado

- Hoja **Análisis**: tres gráficos de barras (total de la empresa, por razón social con línea
  de tendencia, y por sucursal apilado).
- Una hoja **por mes** ("Agosto 2026", etc.):
  - **TOP POR LOCALES:** posición, variación contra el mes anterior (`+N`, `-N` o `=`),
    posición anterior, razón social, local, subtotal, IVA y total, con escala de color.
  - **TOP POR EMPRESAS:** lo mismo agrupado por razón social.
  - Dos gráficos de torta (locales y razones sociales).
- Una hoja oculta `Data_Oculta` con los datos de los gráficos.
- Si hay facturas excluidas a mano en los meses del reporte, una hoja **Excluidas** con el detalle.

---

## Detalle técnico

| Componente | Detalle |
|---|---|
| Lenguaje | Python 3.11+ |
| Interfaz | Tkinter / ttk (biblioteca estándar) |
| Datos | `pandas==3.0.6` (lectura y cálculo), `openpyxl==3.1.5` (Excel de salida y gráficos) |
| Empaquetado | PyInstaller (un solo `.exe`, sin consola) + Inno Setup 6 (instalador) |

```
JZSellRanks/
├── core.py               # Lógica: lectura del Excel, reglas, perfiles, histórico, reporte
├── desktop_app.py        # Interfaz Tkinter (pestañas de reporte y de reglas)
├── actualizador.py       # Actualización desde la app (release de GitHub + SHA-256); lleva VERSION
├── requirements.txt      # pandas y openpyxl, fijados
├── RankingVentas.spec    # Configuración de PyInstaller
├── installer/setup.iss   # Script de Inno Setup
├── installer/hacer_icono.py  # Genera installer/icono.ico e icono.png (solo stdlib)
├── tests/test_core.py    # Pruebas de core con un Excel sintético
└── tests/test_actualizador.py  # Pruebas de la actualización, sin red
```

`core.py` no depende de la interfaz: `generar_reporte(ruta_excel, reglas, archivo_acumulado,
log)` devuelve el libro de Excel, el nombre sugerido y el histórico actualizado (sin
escribirlo); la interfaz guarda el Excel y recién entonces persiste el histórico con
`guardar_acumulado()`. La interfaz corre la lectura y la generación en hilos para no congelar
la ventana.

**Seguridad del Excel de salida:** todo texto que viene del archivo de entrada y empieza con
`=`, `+`, `-`, `@`, tabulación o salto de línea se guarda con un apóstrofo delante, para que
Excel no lo interprete como fórmula (inyección de fórmulas / CSV injection).

---

## Configuración y datos

No hay archivo de configuración: todo se maneja desde la interfaz. Los datos del usuario se
guardan en **`%APPDATA%\RankingVentas\`**, sin importar dónde esté instalado el programa:

| Archivo | Contenido |
|---|---|
| `datos_acumulados.csv` | Histórico mensual por sucursal (lo que alimenta el reporte acumulado) |
| `perfiles_reglas\<perfil>.csv` | Reglas de cada perfil. Columnas: `Sucursal Origen (Opcional)`, `Columna a Buscar`, `Contiene el Texto`, `Asignar a Sucursal`, `Asignar a Razón Social`, y desde la 1.3.0 `Comparación`, `Columna 2`, `Comparación 2`, `Texto 2`, `Columna 3`, `Comparación 3`, `Texto 3` (los perfiles de versiones anteriores, sin esas columnas, se leen igual) |
| `facturas_excluidas.csv` | Facturas excluidas a mano. Columnas: `Clave` (`tipo\|documento`), `Tipo`, `Documento`, `Fecha`, `Cliente`, `Sucursal`, `Total`, `Motivo`, `Excluida el` |

En el primer uso se crea el perfil `Default` (a partir de un `reglas_parametrizacion.csv`
viejo si lo encuentra junto al programa, o con reglas de ejemplo). Para hacer una copia de
seguridad o pasar la configuración a otra PC, copiar esa carpeta. El desinstalador no la borra.

---

## Desarrollo: correr desde el código

```powershell
git clone https://github.com/Jonnyonz/JZSellRanks.git
cd JZSellRanks
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python desktop_app.py
```

Pruebas (no necesitan datos reales, arman un Excel sintético):

```powershell
python -m unittest discover -s tests -v
```

---

## Construir el ejecutable y el instalador

```powershell
pip install pyinstaller
# Usar el .spec versionado (no regenerarlo con opciones sueltas, que lo pisan):
pyinstaller RankingVentas.spec --distpath dist_desktop --workpath build_desktop
```

Queda `dist_desktop\RankingVentas.exe`. Después, con
[Inno Setup 6](https://jrsoftware.org/isinfo.php):

```powershell
& "C:\Program Files (x86)\Inno Setup 6\ISCC.exe" installer\setup.iss
```

Queda `dist_installer\RankingVentas_Setup_<versión>.exe`. La versión se define en
`installer\setup.iss` (`MyAppVersion`) y en `actualizador.py` (`VERSION`): subir las dos antes de
cada release (una prueba falla si no coinciden entre sí y con el CHANGELOG). La release tiene
que llevar el instalador **y** `SHA256SUMS.txt`: sin los dos, la app no ofrece la actualización.
Publicar:

```powershell
gh release create vX.Y.Z dist_installer\RankingVentas_Setup_X.Y.Z.exe dist_installer\SHA256SUMS.txt --title "vX.Y.Z" --notes "Cambios"
```

---

## Limitaciones conocidas

- La lectura del Excel espera el formato exacto de arriba (hoja `Sheet2`, encabezados en la
  fila 2, nombres de columna fijos). Si falta algo, el reporte falla.
- Los reemplazos de algunas razones sociales y los nombres de columna están fijos en el código.
- Cuando una sucursal vende con varias razones sociales en el mismo mes, todo su total se
  atribuye a la más frecuente. Para separarlas, usar una regla sobre
  `Razon Social Empresa - Division` que asigne otra sucursal.
- Las pruebas cubren `core.py`; la interfaz Tkinter se prueba a mano.

---

## Contribuir y licencia

Las contribuciones son bienvenidas: ver `CONTRIBUTING.md`. Cada commit tiene que llevar `Signed-off-by`
(`git commit -s`, Developer Certificate of Origin) y ser un único cambio probado. Sin emojis en
la interfaz.

Licencia: **AGPLv3** (GNU Affero General Public License v3). Ver `LICENSE`. Si ofrecés una versión modificada como servicio en red, tenés que publicar su código fuente.
