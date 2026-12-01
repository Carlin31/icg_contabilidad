# Contabilidad ICG · Cálculo mensual de IVA

Programa para que contabilidad calcule el IVA del mes sin tocar fórmulas: se suben los archivos que manda el contador y el sistema arma el papel de trabajo **PT IVA SAT**, revisa las 20 verificaciones y guarda el historial.

Por dentro usa la **plantilla validada por el contador** (`plantilla/PT IVA SAT - PLANTILLA BASE.xlsx`, copia de la AUTOMATIZADA de octubre 2026). Hace lo mismo que antes se hacía a mano: borra las hojas de entrada, pega los valores del mes, recalcula con Excel y guarda. Por eso las cifras son idénticas a las de la plantilla.

Prueba de referencia: octubre 2026 debe salir igual a lo validado por el contador, con estado **TODO OK** (ver `scripts/probar_octubre.py`).

> **Este repositorio es público y solo tiene código.** La plantilla (`plantilla/`), las cifras de referencia (`scripts/referencia_octubre.json`), los archivos de Excel y los datos calculados tienen información de la empresa: no se suben (están en `.gitignore`) y se copian a mano en cada PC.

## Para contabilidad: uso cada mes

1. Doble clic en **iniciar.bat**. Se abre el navegador con el programa (la primera vez tarda unos minutos en prepararse).
2. **Calcular IVA de un mes**: elige el mes y arrastra todos los archivos del contador juntos, sin importar el orden ni el nombre.
3. Revisa la lista de archivos reconocidos. Todos deben tener ✓. Si alguno dice "Falta", agrégalo. Si sale "!", lee el aviso; por ejemplo, avisa cuando un archivo parece de otro mes.
4. Revisa los datos del contador. Salen prellenados con el mes anterior:
   - **Remanente de saldo a favor al inicio del mes**: es el remanente al cierre del mes anterior.
   - **Saldo a favor que se acredita**: en positivo. Si no se sabe, déjalo en 0; el resultado muestra el máximo permitido.
   - **Ajuste DR 59 + DR 67**: nota al margen, no cambia el saldo.
5. **Calcular IVA**. Si sale "Todo cuadra", descarga el PT IVA y envíalo al contador. Si hay alertas, cada una dice qué hacer.
6. Cuando el contador confirme, usa **Marcar como definitivo**. Su remanente al cierre se propone para el mes siguiente.

Si el contador cambia un dato, usa **Recalcular con otros datos del contador**; se recalcula con los mismos archivos. Cada cálculo queda guardado en el historial.

Para quitar un cálculo que salió mal, usa **Eliminar este cálculo** en su página, o **Eliminar** en el historial si es el único de ese mes. Se borran también su PT IVA y sus archivos de entrada, y no se puede deshacer. Si el PT IVA está abierto en Excel, primero hay que cerrarlo.

También se puede abrir con `python app.py` desde la carpeta del programa. Si ese Python no es el de `.venv`, el programa se vuelve a abrir solo con el de `.venv`, que es donde están las dependencias. `python app.py --dev` lo abre en modo desarrollo, que se recarga solo al cambiar el código.

### Archivos que se necesitan

| Qué | Dónde viene (octubre 2026) | Va a la hoja |
|---|---|---|
| Balanza de comprobación | `BALANZA, IVA ACRE 1026.xlsx`, hoja `BC 10 26` | BC (desde B1) |
| Póliza de deducciones por descuentos directos | `DR51 DED X DSCDRFVCRE1 1026.xlsx` (la de **deducciones**, no la PDR 50 de ingresos) | DESC (desde A3) |
| Ventas cobradas ICG1 y ICG2 | `3 PT OCT 26 1-30 VTAS COBRADAS.xlsx`, hojas `PTVC…` y `PTVCXAL` | VC ICG1 / VC ICG2 |
| DIOT definitiva | El archivo `.xlsx` de la DIOT definitiva que manda el contador | DIOT SAT |
| PT COMPRAS del contador | `_ EDO CTA PROV 10 26.xlsx`, hoja `PT COMPRAS 10 26` | PT COMPRAS |
| Auxiliar 1200-002 | `NUEVO IVA ACREDITABLE 10 26.xlsx`, o la hoja `IVA ACRE` de la balanza | AUX |

El sistema reconoce cada hoja por su contenido. Descarta la DIOT del papel de trabajo (Hoja2), la PT COMPRAS AUTO y las hojas duplicadas. Los archivos `.xls` antiguos hay que guardarlos antes como `.xlsx`.

## Para sistemas: instalación

Requisitos en la PC de contabilidad: **Python 3.11 o más nuevo** (marcar "Add to PATH" al instalar) y **Microsoft Excel**. Para usar SQL Server se necesita además el **ODBC Driver 17 o 18 for SQL Server**.

1. Copia la carpeta del programa a la PC, por ejemplo a `C:\ContabilidadICG`.
2. Ejecuta `iniciar.bat` una vez. Crea el entorno `.venv`, instala las dependencias y copia `.env.ejemplo` a `.env`.
3. Edita `.env`:
   - `DATABASE_URL`: la conexión a SQL Server. Sin ella se usa SQLite en `datos\historial.db`, solo para pruebas. Crea la base `ContabilidadICG` (o ejecuta `sql/crear_tablas.sql`); las tablas se crean solas al iniciar.
   - `CARPETA_DATOS`: dónde se guarda cada mes calculado (`AAAA-MM\calculo <fecha>\entradas` + `PT IVA SAT MM-AAAA.xlsx` + `resumen.json`).
4. Prueba de regresión contra octubre (debe decir PRUEBA SUPERADA):
   ```
   .venv\Scripts\python.exe scripts\probar_octubre.py "C:\...\1 Plantilla y entradas"
   ```
   Con `--registrar` también guarda octubre en el historial como definitivo, para que noviembre tome de ahí el remanente inicial.
5. Para el uso diario, crea un acceso directo a `iniciar.bat` en el escritorio.

El programa solo escucha en `127.0.0.1` (la misma PC). No se expone a la red.

### Cuándo hay que tocar la plantilla

La lógica fiscal está en la plantilla, no en el código. Si aparece una subcuenta 4200 nueva (lo avisan las verificaciones 4, 5 o 6), o el contador cambia una regla, se edita `plantilla/PT IVA SAT - PLANTILLA BASE.xlsx` en Excel y se vuelve a correr la prueba de octubre. Lo que el código sí supone de la plantilla:

- Hojas de entrada `BC, DESC, PT COMPRAS, DIOT SAT, AUX, VC ICG1, VC ICG2` (se borran y se pegan cada mes).
- Capturas en `Parámetros` B4 (mes), B5 (año), B12, B13 (en negativo) y B15.
- Resultados en `IVA10` F10, F22, H10, H122, N10, O118, O131, O135; `Parámetros` B14; `Verificaciones` desde el renglón 5 hasta "ESTADO GENERAL".

Si cambian esas celdas, se ajustan `PARAMETROS` y `RESULTADOS` en `iva/motor.py`.

## Programa de escritorio (para el contador)

El contador no necesita Python, el editor ni el navegador. Recibe un instalador, y el programa se abre en su propia ventana desde un ícono en el escritorio.

**Qué necesita su PC:** Windows 10/11 de 64 bits y **Microsoft Excel**. Windows 11 ya trae el componente Edge WebView2; en Windows 10 se descarga gratis si faltara.

**Dónde guarda sus datos:** `Documentos\Contabilidad ICG\` (historial, meses calculados, `registro.log`). Cada quien tiene el suyo. No se borran al actualizar ni al desinstalar. Si ahí se crea un `configuracion.env`, funciona igual que el `.env` (por ejemplo, para usar SQL Server).

### Armar el instalador (en tu PC)

1. Una sola vez: instala **Inno Setup** (6 o 7) (gratuito, https://jrsoftware.org/isdl.php).
2. Doble clic en `instalador\construir.bat`. Deja en `build\` el archivo **`Instalar Contabilidad ICG 1.1.0.exe`**, que es el que se le manda al contador.

El instalador no pide contraseña de administrador, crea los accesos directos (escritorio y menú Inicio) y se instala encima de la versión anterior al actualizar.

**Versión nueva:** sube el número en `iva\__init__.py`, `instalador\version.txt` y `instalador\ContabilidadICG.iss`, y vuelve a correr `construir.bat`.

**Antes de mandarlo:** desde el `.exe` armado corre la prueba de octubre:
```
"build\dist\Contabilidad ICG\Contabilidad ICG.exe" --diagnostico "C:\...\1 Plantilla y entradas"
```
Se abre `diagnostico.txt` y debe decir PRUEBA SUPERADA.

**Soporte:** si algo falla en la PC del contador, que abra *Inicio → Contabilidad ICG → Diagnóstico para soporte* y te mande el `diagnostico.txt` y el `registro.log` de `Documentos\Contabilidad ICG\`.

**Aviso de Windows SmartScreen:** como el programa no está firmado digitalmente, la primera vez puede salir "Windows protegió su PC". Se pasa con *Más información → Ejecutar de todas formas*.

Para probar la ventana desde el código, sin armar nada: `.venv\Scripts\python.exe escritorio.py`

## Estructura

```
app.py                 Flask: pantallas y rutas
escritorio.py          programa de escritorio: ventana propia (pywebview), instancia única, registro
instalador/            PyInstaller (.spec), Inno Setup (.iss), ícono y construir.bat
iva/rutas.py           dónde están los recursos y los datos (código fuente vs. programa instalado)
iva/detector.py        reconoce cada archivo por su contenido y extrae lo que se pega
iva/motor.py           llena la plantilla y recalcula (Excel por COM; LibreOffice de respaldo)
iva/servicio.py        une todo: lotes de archivos, cálculo, historial, ayudas de verificaciones
iva/modelos.py         tablas del historial (SQLAlchemy: SQL Server o SQLite)
templates/, static/    interfaz
scripts/probar_octubre.py   prueba de regresión
sql/crear_tablas.sql   tablas para SQL Server
```

### Motor de respaldo sin Excel

`MOTOR_CALCULO=libreoffice` llena la plantilla con openpyxl y recalcula con LibreOffice; así se probó en Linux. LibreOffice anterior a 24.8 no tiene la función `LET`, así que las verificaciones 15 y 16 se recalculan en Python con la misma regla. El Excel resultante se recalcula al abrirlo en Excel.

## Siguientes pasos posibles

- Generar la hoja PT COMPRAS desde el estado de cuenta de proveedores (ya hay avance en `_ EDO CTA PROV 10 26 - AUTOMATIZADO.xlsx`, con sus ajustes manuales en `PT AJUSTES`).
- Agregar otros procesos contables como módulos nuevos: la barra de navegación y el historial en SQL Server ya están pensados para crecer.
