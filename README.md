# TW → Rex+ Migración de Liquidaciones

App Streamlit que transforma el archivo de liquidaciones de **TeamWork** al formato de importación de **Rex+**.

## Requisitos

```bash
pip install -r requirements.txt
```

`python-calamine` (lectura) y `xlsxwriter` (escritura) hacen la app unas 5 veces más rápida. Si faltan, la app funciona igual con openpyxl, pero más lenta, y lo avisa en pantalla.

Si cambias el código, detén la app (Ctrl+C) y vuelve a iniciarla; los resultados de una sesión anterior se descartan solos al detectar el cambio.

## Uso

```bash
streamlit run tw_to_rex_app.py
```

Luego abre el navegador en `http://localhost:8501` y sigue las instrucciones de la interfaz.

## Empresas (perfiles)

Arriba de la pantalla se elige la empresa de TeamWork:

| Perfil | Equivalencias | EmpleadosTW | Archivo mensual |
|---|---|---|---|
| **Teamwork EST** (`EST`) | `Equivalencias Tw.xlsx` | todos los contratos | `<MES AAAA>.xlsx` |
| **Teamwork RRHH** (`TWRRHH`) | `Equivalencias TWRRHH.xlsx` | solo `Id empresa = TWRRHH`, contrato vigente en el mes | `CIERRE TWRRHH <MES AAAA>.xlsx` |

TWRRHH entrega el mismo informe con otros nombres de columna. El perfil (`PERFILES` en
`imp_sin_lic.py`) los traduce a los de EST al leer el archivo mensual y la Equivalencias
(p. ej. `DIAS LICENCIA MEDICA` → `DIAS LICENCIA`, `LIQUIDO A PAGO` → `LIQUIDO`); la
columna repetida `SEGURO CESANTIA` se lee como `SEG SES TRAB` (trabajador) y
`SEGURO CESANTIA EMPLEADOR`. En TWRRHH, `SUELDO VACACIONES` es parte del imponible.
Los archivos no se modifican. EST funciona igual que antes.

Por línea de comandos (solo Etapa 1): `python imp_sin_lic.py "CIERRE TWRRHH MAYO 2026.xlsx" TWRRHH`
(la empresa se detecta sola si no se indica).

## Flujo (una sola pantalla)

1. **Archivos:** los meses de TeamWork se suben juntos (el mes a procesar y los anteriores);
   la app lee el período de la fila 2 ("Mes a procesar") y propone el más reciente (se puede cambiar).
   Los archivos de referencia se suben de a uno: `EmpleadosTW.xlsx`, `Equivalencias Tw.xlsx`,
   `parametrosMesuales.xlsx`, `cot_afp_hist.xlsx` y `Asig Inst LD.xlsx` (opcional).
2. **Etapa 1 — Archivo de entrada:** inserta junto a `DIAS LICENCIA` las columnas
   - `IMP SIN LIC`: si hay licencia, imponible del último mes anterior sin licencia
     = menor entre la suma de haberes afectos y `topeImp_pesos_afp` de ese mes (0 si no hay licencia).
   - `IMP SL SIS` = (IMP SIN LIC / 30) × DIAS LICENCIA (máximo 30 días).
   Si no hay mes sin licencia se puede ingresar el imponible a mano; si no, IMP SIN LIC queda
   "Imp no encontrado" e IMP SL SIS = (Sueldo Base del listado de empleados / 30) × DIAS LICENCIA (máx. 30).
   Si Sueldo Base viene vacío se usa `Base contrato` de la misma fila. Sin ninguno de los dos, IMP SL SIS
   también queda "Imp no encontrado".
   Descargas: `<MES AAAA> IMP SIN LIC.xlsx` e informe `ImpSinLic <MES AAAA>.xlsx` (RUT, FICHA, CONTRATO, SUELDO CONTRATO, DIAS LICENCIA, ULT IMP SIN LIC, IMP IMP SIS).
3. **Etapa 2 — Archivo de salida:** transforma el archivo de la Etapa 1 al formato Rex+.
   Las fichas con licencia con IMP SIN LIC e IMP SL SIS = "Imp no encontrado" (sin imponible sin licencia
   ni sueldo base) quedan **fuera de la salida completas** y se informan en
   `Fichas sin imponible <MES AAAA>.xlsx`, para que el cliente informe el último imponible sin licencia.
   Con ese dato se ingresa el imponible en la Etapa 1 y se vuelve a generar. Aplica a EST y TWRRHH.

Cada etapa muestra una barra de avance por pasos (paso actual, % y tiempo transcurrido) y la lista de pasos terminados con su duración. En los pasos que no se pueden medir (abrir o guardar un Excel) la barra sigue avanzando sola hasta el 95 % del paso.

## Archivos necesarios

| Archivo | Descripción |
|---|---|
| `<MES AAAA>.xlsx` | Exportación mensual de TeamWork (mes a procesar y meses anteriores) |
| `Equivalencias Tw.xlsx` | Mapeo de conceptos TW → Rex+ |
| `parametrosMesuales.xlsx` | UF, tope AFP, cotizaciones del mes |
| `cot_afp_hist.xlsx` | Cotizaciones AFP históricas |
| `EmpleadosTW.xlsx` | Listado de empleados (FICHA → contrato) |
| `Asig Inst LD.xlsx` | Instituciones por concepto (opcional) |

## Archivos de salida

- `salida_rex_YYYY-MM.xlsx` — archivo listo para importar en Rex+ (Migraciones)

## Notas

- Las columnas `DESCTO. HORAS ATRASO`, `DESCTO. HORAS ATRASO PT`, `HORAS NO TRABAJADAS $` y `DESC. PAGO EN EXC. IMPONIBLE` (en TWRRHH: `$ HORAS NO TRABAJADAS`, `HORAS NO TRAB. PT`, `DES.PAGO EXCESO IMPO.`) se restan de la base imponible aunque estén clasificadas como haber afecto.
- El tope AFP (83,3 UF) se aplica automáticamente.
