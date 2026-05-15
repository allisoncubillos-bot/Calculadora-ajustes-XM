# asic-ajustes — Calculadora de Ajustes ASIC / XM

Calcula los **deltas (ajustes)** del Mercado Regulado entre versiones sucesivas de liquidación XM (TXF → TX3 → TX4 → TX5 …) para el agente **BIAC** (BIA Energy) y genera un Excel **con fórmulas** y formato profesional.

---

## Procedimiento de uso (resumen)

### 1. Configurar UNA sola vez la ruta de insumos

Edita [settings.json](settings.json):

```json
{
  "base_input_path": "C:/Users/User/Documents/Insumos tarifas/{year}/{month}/Ajustes",
  "default_output_dir": "C:/Users/User/projects/asic-ajustes/output",
  "output_filename_pattern": "Calculadora_Ajustes_{year}-{month}_{month_name}.xlsx"
}
```

Los placeholders `{year}` y `{month}` se reemplazan automáticamente con el período que pases por CLI. No vuelves a tocar este archivo a menos que cambies de carpeta raíz.

### 2. Procesar un período

```powershell
python main.py periodo 2026-05
```

Eso es todo. El script:
1. Lee `C:/Users/User/Documents/Insumos tarifas/2026/05/Ajustes` (resuelta desde `settings.json`)
2. Agrupa archivos por mes (afac09, trsm09, tserv09…)
3. Ordena por versión (`txf < tx3 < tx4 < tx5 …`)
4. Genera un ajuste por cada par consecutivo (ej. `tx3 → tx4`, `tx4 → tx5`)
5. Detecta el año correcto de cada mes (si el archivo es de un mes posterior al período, asume año anterior)
6. Escribe el Excel en `output/Calculadora_Ajustes_2026-05_Mayo.xlsx`

### 3. Sobrescribir si se necesita

```powershell
# Carpeta puntual
python main.py periodo 2026-05 --input-dir "D:\otra_ruta\Ajustes"

# Nombre de archivo
python main.py periodo 2026-05 -o "C:\Users\User\Desktop\custom.xlsx"

# Verbose
python main.py periodo 2026-05 -v
```

### 4. Modo manual (caso raro)

```powershell
python main.py manual `
  --nueva afac09.tx4 trsm09.tx4 tserv09.tx4 `
  --base  afac09.tx3 trsm09.tx3 tserv09.tx3 `
  --mes "Sep/2025" `
  -o salida.xlsx
```

---

## Excel de salida

El archivo tiene **3 hojas con fórmulas reales** (no valores hard-coded):

### Hoja 1 · `Resumen` (portada ejecutiva)
- Título, agente, período, fecha de generación
- Lista de ajustes incluidos
- Tabla destacada de **Δ A CARGAR del mes** por variable
- Cada total apunta vía fórmula a `Detalle!$B$<fila>`, así si editas valores en `Detalle`, el `Resumen` se actualiza solo

### Hoja 2 · `Detalle`
- Columna A: nombre de variable
- Columna B: **Δ A CARGAR del mes** = suma de todos los `ajuste mes` (fórmula `=F5+J5+N5+…`)
- Bloques horizontales de 3 columnas por ajuste:
  - `tx_nueva` (amarillo)
  - `tx_base` (amarillo)
  - `ajuste mes` = `=tx_nueva − tx_base` (fórmula)
- Formato condicional: verde si delta > 0, rojo si delta < 0
- Freeze panes (las primeras 4 filas y 3 columnas quedan fijas al hacer scroll)

### Hoja 3 · `Fuentes`
- Trazabilidad: por cada ajuste y variable, qué archivo se leyó y qué filtro se aplicó
- Auto-filter activado para buscar rápido

---

## Variables que calcula

| # | Variable | Origen | Formato |
|---|----------|--------|---------|
| 1 | MC | `trsm` / código `MC` | 6 decimales |
| 2 | Restricciones Aliviadas | `afac` / `RESTRICCIONES ALIVIADAS ($)` | $ COP |
| 3 | Rentas en Congestion | `afac` / `RENTAS DE CONGESTION ($)` | $ COP |
| 4 | Ventas en Desviacion | `afac` / `VENTAS EN DESVIACION ($)` | $ COP |
| 5 | CND | `tserv` / concepto `CND` | $ COP |
| 6 | SIC | `tserv` / concepto `SIC` | $ COP |
| 7 | IVA | `tserv` / concepto `SIC_IVA` | $ COP |

---

## Instalación

```powershell
cd C:\Users\User\projects\asic-ajustes
C:\Users\User\AppData\Local\Programs\Python\Python312\python.exe -m pip install -r requirements.txt
```

(Si quieres venv: `python -m venv .venv` y `.\.venv\Scripts\activate` primero.)

---

## Tests

```powershell
python -m pytest tests/ -v
```

---

## Estructura

```
asic-ajustes/
├── settings.json           # Configuración persistente (editar aquí la ruta base)
├── settings.py             # Loader de settings + parser de periodo
├── main.py                 # CLI con subcomandos: periodo / manual
├── config.py               # Constantes inmutables (BIAC, columnas, conceptos)
├── parser/                 # Lectura de los .tx*
├── calculator/             # Cálculo de deltas
├── exporter/               # Generación de Excel (con fórmulas)
├── models/                 # Dataclasses
├── utils/                  # Detección de versión/mes/tipo
└── tests/                  # Pytest + sample_data
```

---

## Reglas de negocio

- `delta_var = valor_TX_nueva − valor_TX_base` (calculado por **fórmula Excel**)
- `Δ A CARGAR` = suma de `delta_var` de todos los ajustes (calculado por **fórmula Excel**)
- Si BIAC no aparece en `afac` o `tserv` → `0` con warning
- Si `MC` falta en `trsm` → **error** (es obligatorio)
- Match de columnas en `afac` es robusto (sin tildes, mayúsculas, espacios normalizados)
- Los archivos `.txf`, `.tx3`, `.tx4`… son texto plano (latin-1, separador `;`)
