# Manual de Uso para Técnicos — MSProject_Gemini_Bridge

Guía operativa para técnicos de obra y planificadores que utilicen **MSProject_Gemini_Bridge** en Windows para transformar presupuestos **FIEBDC-3 (`.bc3`)** o **Excel** en cronogramas editables de **Microsoft Project**, auditar su calidad y gestionar su seguimiento diario con asistencia de **Google Gemini**.

---

## 1. Qué es la aplicación y principios de trabajo

**MSProject_Gemini_Bridge** es una aplicación de escritorio web local (`http://127.0.0.1:8765`) que conecta cuatro piezas:

1. **Presupuesto origen**: ficheros nativos FIEBDC-3 (`.bc3`) o libros Excel (`.xlsx` / `.xlsm`, p. ej. la hoja `PBL `).
2. **Motor de cálculo determinista (`formualizer`)**: evalúa en memoria costes PEM, costes con Costes Indirectos (CI), rendimientos, cuadrillas, duraciones y dependencias sin errores ocultos.
3. **Asistente IA (Google Gemini vía MCP)**: interpreta tus preguntas en lenguaje natural, ejecuta herramientas controladas y te ayuda a cuestionar, ajustar o auditar el cronograma.
4. **Microsoft Project Desktop**: recibe y actualiza el plan `.mpp` activo mediante automatización local COM (`pywin32`).

```mermaid
flowchart LR
    A["Archivo .bc3 o Excel"] --> B["Motor Determinista (formualizer)"]
    B --> C["Propuesta Editable (PROP-XXXX)"]
    C --> D["Consulta, Alertas y Edición"]
    D --> C
    D --> E["Vista Previa HITL (confirmado=False)"]
    E -->|"Confirmación explícita"| F["MS Project Desktop (.mpp)"]
    F --> G["Seguimiento, CPM, Curva S y DCMA-14"]
```

### Las 3 garantías de seguridad

> [!IMPORTANT]
> **1. Cálculo determinista (la IA no inventa cifras).** Todas las duraciones, importes BAC, rendimientos, holguras, Curvas S e índices DCMA-14 los calcula Python/`formualizer` en tu equipo. Gemini solo interpreta y propone cambios.

> [!IMPORTANT]
> **2. Control Humano Obligatorio (HITL — *Human-in-the-Loop*).** Ninguna herramienta puede crear, modificar, vincular, asignar recursos ni volcar un presupuesto en Microsoft Project sin pasar antes por una vista previa (`confirmado=False`) que muestra un resumen claro con botones **Confirmar** y **Cancelar**.

> [!NOTE]
> **3. Regla 1 (prohibición de mapeo 1:1 masivo) y trazabilidad `[CBS_TRACE]`.** El sistema bloquea automáticamente el volcado de más de 15 partidas sueltas como tareas individuales del Gantt. Obliga a agruparlas en **Elementos de Ejecución** ($E_k$) con trazabilidad `[CBS_TRACE:{...}]` en las Notas de cada tarea en MS Project.

---

## 2. Requisitos, instalación y puesta en marcha en Windows

### Requisitos previos

- **Windows** con **Microsoft Project Desktop** instalado.
- **Python 3.10 o superior**.
- **Git** instalado.
- Una clave gratuita o de pago de **Google Gemini (`GEMINI_API_KEY`)**, obtenible en `https://aistudio.google.com/apikey`.

### Instalación inicial (solo la primera vez, en PowerShell)

```powershell
cd C:\Users\bsevi\msproject_mcp
python -m venv .venv
.\.venv\Scripts\pip.exe install -e .
```

### Actualizar a la última versión (en PowerShell)

```powershell
cd C:\Users\bsevi\msproject_mcp
git pull origin main
```

Si la ventana de la aplicación estaba abierta, ciérrala antes de volver a iniciarla.

### Arranque diario

1. **Abre tu archivo `.mpp` en Microsoft Project** (o un proyecto nuevo en blanco si vas a volcar un presupuesto).
2. Haz doble clic en **`Iniciar_Chat_MSProject.bat`** (o ejecuta `.\.venv\Scripts\msproject-chat.exe` en PowerShell).
3. Se abrirá automáticamente una ventana independiente apuntando a `http://127.0.0.1:8765`.
4. **Primera configuración de la clave API**: si arriba ves el aviso `Falta clave Gemini`, pulsa **`🔑 Clave API`**, pega tu clave `AIza...` y pulsa **`Guardar en .env`**. Se guardará localmente en el archivo `.env` para futuras sesiones.
5. **Selector de modelo Gemini**: en la cabecera puedes elegir entre `gemini-3.6-flash` (recomendado por defecto), `gemini-3.8-flash`, `gemini-3.5-flash-lite` y `gemini-2.5-flash-lite`. Si el modelo seleccionado devuelve errores temporales de saturación (503), el orquestador cambia automáticamente al siguiente modelo de respaldo.

---

## 3. Las 3 pestañas de la aplicación

En la parte superior verás el estado del servidor (badge **`MCP listo (23 tools · 7 res)`**) y tres pestañas:

| Pestaña | Para qué sirve |
| :--- | :--- |
| **`💬 Chat en Lenguaje Natural`** | Conversar con Gemini para analizar el proyecto, cuestionar una propuesta, pedir informes o preparar cambios en MS Project. Incluye **Acciones rápidas** (chips clicables), historial de sesión, botón **`Nueva conversación`** y el interruptor **`🔊 Verborrear LLM`** (activo por defecto: muestra en tiempo real qué está pensando la IA, qué herramientas MCP ejecuta y cuánto tarda). Cada operación de escritura genera una tarjeta **HITL** con resumen legible, botones **Confirmar y aplicar en MS Project** / **Cancelar** y detalle JSON desplegable. |
| **`📋 Propuesta BC3 → EE`** | Entorno interactivo de trabajo para subir un `.bc3` (o elegir una hoja Excel), generar una propuesta de Elementos de Ejecución sin tocar MS Project, revisar sus KPIs y alertas, editar partidas/duraciones/dependencias y volcar el resultado final con confirmación HITL. |
| **`🛠️ Inspector Técnico MCP`** | Panel para ejecutar manualmente cualquiera de las **23 herramientas** y leer los **7 recursos** directamente por JSON (útil para diagnósticos o consultas precisas **sin consumir tokens de Gemini**). |

---

## 4. Flujo completo: de archivo `.bc3` (o Excel) a cronograma en MS Project

Este flujo se realiza en la pestaña **`📋 Propuesta BC3 → EE`** (y puede combinarse en cualquier momento con el **Chat**).

### Paso 1 — Importar el presupuesto y generar la propuesta

1. **Origen de datos**:
   - **Archivo `.bc3` nativo**: pulsa **`📂 Subir .bc3`** y selecciona el archivo FIEBDC-3. Se guarda en `data/bc3_imports/`, se autodetecta su codificación (`UTF-8`, `CP850` o `CP1252`) y se valida al instante (capítulos, partidas, importe con CI y zonas `~M` / BIM si existen). También puedes escribir manualmente una ruta local en el campo `Ruta .bc3 (vacío = Excel)`.
   - **Libro Excel**: deja vacío el campo de ruta `.bc3` e indica la hoja en `Hoja Excel` (por defecto `PBL `).
2. **Alcance opcional**: en `Cap. opcional` puedes acotar a un único capítulo (p. ej. `02.02.01`). Si lo dejas vacío, procesa el presupuesto completo.
3. **Criterio de condensación** (`subcapitulos_y_lotes` recomendado):

| Criterio | Cuándo usarlo |
| :--- | :--- |
| `subcapitulos_y_lotes` *(por defecto)* | Gantt completo de obra (200+ líneas): combina la jerarquía real de subcapítulos con subdivisión por lotes de oficio (`LOTE-DEM`…`LOTE-URB`). |
| `subcapitulos` | Agrupa directamente por subcapítulo del presupuesto (estructura más compacta). |
| `lotes_subcontrata` | Agrupa por paquetes de contratación / oficios. |
| `sistemas_constructivos` | Agrupa por sistemas de la obra (movimiento de tierras, drenaje, estructuras, firmes, instalaciones, urbanización). |
| `zonificacion` | Desdobla las partidas por zonas o fases (usando las etiquetas de medición `~M` en `.bc3` si existen). |

4. **Opciones de red y plazo**:
   - **Modo red**: `constructiva` (recomendado: orden tecnológico + frentes escalonados en paralelo con vínculos `CC` y relevos `FC`), `secuencial` (lineal) o `ninguna` (sin vínculos automáticos).
   - **Líneas**: número aproximado de líneas WBS deseadas (p. ej. `240`); si lo dejas vacío (`auto`), se calcula automáticamente.
   - **Plazo (m)**: plazo objetivo en meses; refuerza iterativamente las cuadrillas de las tareas más largas para intentar cumplirlo.
   - **Casilla `Ing.`**: activa por defecto el criterio ingenieril (hamacas LOE, banco de rendimientos y cuadrillas automáticas).
5. Pulsa **`⚡ Generar Propuesta`**. Se creará un borrador persistido con identificador `PROP-0001` (versión `v1`) en `data/propuestas/` **sin modificar MS Project**.

> [!TIP]
> Si ya tienes varias propuestas guardadas, puedes cambiar entre ellas en el desplegable **`Propuesta activa`** o pulsar **`🔄`** para recargar el listado.

---

### Paso 2 — Consultar y cuestionar la propuesta

En la parte superior verás la barra de **KPIs**:

- **Propuesta / Versión**: ID (`PROP-0001`) y número de versión (`v1`, `v2`…) que aumenta con cada edición.
- **Partidas → EE (Ratio)**: cuántas partidas CBS origen se condensan en cuántos Elementos de Ejecución y su factor de reducción.
- **BAC c/CI · Cobertura**: presupuesto total con Costes Indirectos y porcentaje asignado (en verde si cubre el 100 %; en ámbar si faltan partidas por asignar).
- **Plazo Red**: duración total estimada de la red en días laborables y meses.
- **Cuestionamientos**: número de observaciones detectadas y partidas sin asignar (`s/a`).

#### Alertas cuestionables automáticas

Si existen hallazgos, aparecerá el banner desplegable **Cuestionamientos detectados**:

| Tipo de alerta | Severidad | Significado y acción recomendada |
| :--- | :--- | :--- |
| `cobertura_parcial` | alta | Hay partidas sin asignar al 100 % (p. ej. tras eliminar un EE). Reasígnalas a otro EE o crea uno nuevo. |
| `duracion_elevada` | media | El EE supera el umbral de tajo (`duracion_maxima_tajo_dias`, 44 días por defecto). Considera aumentar cuadrillas o dividirlo. |
| `concentracion_coste` | media | Un EE con varias partidas concentra más del 15 % del BAC total. Valora dividirlo por frente, zona o lote. |
| `fallback_produccion_eur` | baja | La partida conductora no tenía rendimiento APU ni entrada en el banco físico y se estimó por ratio económica (`€/día`). Conviene asignar un rendimiento físico real. |
| `hamacas_loe` | info | Contiene partidas de nivel de esfuerzo (alquileres `ud·mes`, vigilancia, seguridad y salud, residuos) que no gobiernan el calendario físico. |

#### Inspeccionar un elemento en detalle

- Usa los filtros de la barra intermedia (`Filtrar código, nombre o partida...`, `Todos los cap.` o la casilla `Solo cuestionables`).
- Pulsa **`🔎`** en cualquier fila (o **`Ver`** dentro del banner de alertas) para abrir su **panel derecho de detalle**, que muestra:
  - **Justificación ingenieril**: fórmula aplicada (`MAX` paralelo vs `SUM` secuencial), % sobre el BAC total y datos exactos de la **partida conductora** (código, resumen, modo de duración, rendimiento y equipos).
  - **Contrafactual**: cuánto duraría ese mismo elemento en **`Paralelo (MAX)`** frente a **`Secuencial (SUM)`**.
  - **Sucesoras**: qué otros elementos dependen de él en la red.
- Pulsa **`💬`** (en la fila, en una alerta o en el detalle) para saltar automáticamente al **Chat** con una pregunta preparada sobre ese EE para debatir posibles mejoras con Gemini.

---

### Paso 3 — Editar la propuesta antes de volcar

Todos los cambios se recalculan al instante con `formualizer`, incrementan la versión y muestran el impacto antes/después en duración, BAC y cobertura:

| Acción | Cómo hacerlo en la pestaña `Propuesta BC3 → EE` |
| :--- | :--- |
| **Renombrar / editar EE** | En el panel derecho modifica `Nombre tarea`, `Relación interna` (`paralelo` MAX o `secuencial` SUM), `Predecesoras` separadas por comas (ej. `EE-01:FC, EE-02:CC+3d, EE-03:FF-1d`), `Equipos EE (override)`, `Duración fija (d)` o `Notas de usuario`, y pulsa **`Guardar cambios EE`**. Usa **`Quitar duración fija`** para volver al cálculo automático. |
| **Dividir un EE** | En la caja **Dividir Elemento**: si marcas casillas de partidas abajo, divide por subconjunto seleccionado; si no marcas ninguna, divide proporcionalmente por el factor (p. ej. `0.5` = 50 % / 50 %). Elige el vínculo entre partes (`FC`, `CC` o `paralelo`) y pulsa **`✂️ Dividir`**. |
| **Mover partidas** | En la tabla **Partidas asignadas**, marca las casillas de las partidas, elige el EE destino, indica opcionalmente el factor (`0..1`; vacío = 100 %) y pulsa **`Mover marcadas`**. Si el EE origen se queda vacío, se elimina automáticamente y se reescriben sus predecesoras. |
| **Ajustar rendimiento o equipos de una partida concreta** | Escribe el nuevo rendimiento o número de equipos en las columnas **`Rend.`** / **`Eq.`** de la partida deseada y pulsa **`Aplicar rend./eq.`**. El ajuste queda vinculado a esa ocurrencia única (`#orden`), sin afectar a partidas homónimas de otros subcapítulos. |
| **Fusionar varios EE** | Marca 2 o más casillas en la tabla principal y pulsa **`🔗 Fusionar seleccionados`**. Une partidas, suma factores si coincide `#orden`, limpia vínculos internos y reescribe las sucesoras externas. |
| **Crear un nuevo EE** | Pulsa **`➕ Nuevo EE`**, introduce el nombre y los códigos de partida (o `#orden`, p. ej. `P001, #5`). Si estaban en otro EE o sin asignar, se agrupan en el nuevo elemento. |
| **Eliminar un EE** | Pulsa **`🗑️`** en la fila. Sus partidas pasan a `sin asignar` (la cobertura baja de 100 % y se puentean las dependencias en la red). |
| **Regenerar red de dependencias** | Cambia el desplegable de modo de red (`constructiva`, `secuencial`, `ninguna`) y pulsa **`🕸️ Regenerar Red`** para recalcular todas las precedencias automáticamente. |
| **Deshacer cambios** | Pulsa **`↩️ Deshacer`** (guarda hasta **20 pasos** previos en la sesión actual). |

> [!NOTE]
> **Códigos repetidos entre subcapítulos.** En presupuestos reales (como `PBL `, donde una partida como `C321b0ac` aparece 49 veces), cada ocurrencia tiene un identificador único `#orden` visible bajo su código. Tanto la interfaz como las herramientas MCP editan por `#orden` para evitar sobreasignaciones falsas.

> [!WARNING]
> **Rollback automático.** Si una edición viola la Regla 1 (p. ej. intentar trocear un capítulo en >15 tareas 1:1 de una sola partida) o provoca sobreasignación presupuestaria (>100 %), la aplicación rechaza el cambio y deja intacta la versión anterior.

También puedes pedir cualquier edición por escrito en el **Chat** (p. ej. *"En la propuesta PROP-0001, divide el elemento X al 50 % con vínculo FC y cambia el rendimiento de la partida #12 a 45 m3/día"*).

---

### Paso 4 — Volcar la propuesta revisada a Microsoft Project

1. Asegúrate de tener abierto tu `.mpp` destino en Microsoft Project.
2. Pulsa **`🚀 Volcar a MS Project...`**. Se abrirá el modal de **Confirmación HITL**.
3. Opcionalmente indica:
   - **`Fecha inicio (ISO opcional)`** en formato `AAAA-MM-DD` (ej. `2027-01-11`).
   - **`Tarea resumen padre ID`** si quieres colgar la estructura dentro de un capítulo ya existente en el `.mpp`.
   - **`Predecesora ID global`** y **`Tipo vínculo global`** (`FC`, `CC`, `FF`, `CF`).
   Si cambias alguno de estos campos, pulsa **`🔄 Recalcular vista previa`**.
4. Revisa el resumen (número de elementos, ratio, BAC, cobertura %, duración estimada y aviso si la cobertura es parcial) y, si es correcto, pulsa **`✅ Confirmar y Volcar en Microsoft Project`**.
5. El volcado se ejecuta en bloque dentro de una **transacción de deshacer** de MS Project (`OpenUndoTransaction`), suspende el redibujado durante la carga y ejecuta `CalculateProject()` al final. Si necesitas revertirlo en MS Project, un único **`Ctrl+Z`** deshace toda la inserción.

---

## 5. Motor de cálculo y criterio ingenieril

### Duración de un Elemento de Ejecución ($E_k$)

- **En paralelo (`MAX`, por defecto)**:
  $$D(E_k) = \max_i d_i$$
- **En serie (`SUM`, secuencial)**:
  $$D(E_k) = \sum_i d_i$$

### Jerarquía de cálculo para cada partida ($d_i$)

El motor aplica el primer nivel disponible en este orden:

1. **Override explícito del técnico**: rendimiento o número de equipos fijado por partida/elemento.
2. **APU del archivo `.bc3`**: horas del recurso crítico (mano de obra o maquinaria en `~D`) respecto a la jornada (`horas_jornada = 8 h`).
3. **Hamacas LOE (con `Ing.` activo)**: partidas `ud·mes`, alquileres (vallas, casetas, semáforos, bombas, grupos) y soporte (seguridad y salud, gestión de residuos, auscultación, control arqueológico/calidad, vigilancia) **no inflan el plazo físico** cuando conviven con partidas productivas; si un EE es 100 % LOE, se acota al horizonte productivo de la red. Su BAC se conserva siempre al 100 %.
4. **Banco de productividad por oficio/unidad (con `Ing.` activo)**:

| Lote | Oficio | Prod. referencia (€/día) | Máx. cuadrillas/frente |
| :--- | :--- | :---: | :---: |
| `LOTE-DEM` | Demolición | 6 000 | 3 |
| `LOTE-TIE` | Movimiento de tierras | 14 000 | 4 |
| `LOTE-DRE` | Drenaje y tuberías | 5 000 | 3 |
| `LOTE-EST` | Estructuras y hormigón | 9 000 | 4 |
| `LOTE-MET` | Estructura metálica | 7 000 | 3 |
| `LOTE-FIR` | Firmes y vía | 16 000 | 3 |
| `LOTE-INS` | Instalaciones y sistemas | 4 500 | 3 |
| `LOTE-SEG` | Seguridad y control | 3 000 | 1 |
| `LOTE-URB` | Urbanización y remates | 4 000 | 3 |

   Si la unidad y palabras clave coinciden con el banco físico (p. ej. hormigón `60 m³/d`, encofrado `55 m²/d`, acero `1 800 kg/d`, terraplén `900 m³/d`, aglomerado `450 t/d`) y su valor diario resulta coherente con la referencia del oficio, aplica rendimiento físico; si no, usa la producción económica de referencia del oficio.
5. **Fallback económico genérico**: `produccion_diaria_eur` (`5 000 €/día` por defecto).

### Ajustes constructivos adicionales

- **Dimensionado automático de cuadrillas**: si una partida supera `duracion_maxima_tajo_dias` (`44` días por defecto), el motor aumenta el número de cuadrillas hasta el tope del lote.
- **Curado de hormigón**: en red constructiva con `Ing.` activo, convierte vínculos `FC` salientes de elementos cuya conductora sea hormigón estructural (`m³`/`m²`) a `FC+7d` (`dias_curado_hormigon`).
- **Clima y turnos**: `factor_climatico_pct` amplía la duración productiva y `turnos_por_dia` (1 a 3) la reduce según capacidad efectiva.
- **Curva S de la propuesta**: incluida en `supuestos_ingenieriles` con `curva_s_mensual` y `ratio_pico_promedio` (avisa si el pico mensual supera 2,5× el promedio en obras de 6 o más meses).

---

## 6. Operación diaria sobre un proyecto abierto (Guía de prompts)

En la pestaña **`💬 Chat en Lenguaje Natural`** puedes copiar o adaptar estos ejemplos:

- **Resumen ejecutivo y ruta crítica**:
  > *"Hazme un resumen ejecutivo del proyecto activo, tareas en ruta crítica y cobertura CBS."*
- **Auditoría de calidad del cronograma (DCMA-14)**:
  > *"Audita la calidad del cronograma activo con las reglas DCMA-14 y coherencia constructiva. ¿Qué puntos debo corregir?"*
- **Análisis CPM y línea base**:
  > *"Analiza la ruta crítica: cadena conductora, holguras, tareas casi críticas (< 5 días) y desviaciones frente a la línea base."*
- **Curva S EVM y exportación a Excel**:
  > *"Genera la evolución de producción mensual exportándola a xlsx e indícame el mes pico, SPI y CPI."*
- **Carga de recursos y cuellos de botella**:
  > *"Consulta la carga de trabajo de los recursos de trabajo y dime quién está sobreasignado y en qué meses."*
- **Crear y asignar equipos a tareas (con HITL)**:
  > *"Crea el recurso Retroexcavadora CAT (grupo Maquinaria, 65 EUR/h) y asígnalo a la tarea ID 3 con 1 unidad."*
  *(Indica siempre el **ID o nombre de la tarea**; si no se indica tarea, el recurso solo se da de alta en la Hoja de Recursos / catálogo.)*
- **Registrar avance real (con HITL)**:
  > *"Marca la tarea ID 5 como completada al 100 % con inicio real 2027-01-12 y fin real 2027-01-25."*
- **Modificar tareas y vínculos avanzados (con HITL)**:
  > *"Modifica la duración de la tarea ID 8 a 14 días y vincúlala con la tarea ID 9 mediante vínculo CC con 3 días de retardo."*
- **Crear resúmenes e hitos (con HITL)**:
  > *"Crea un hito llamado 'Hito: Puesta en marcha' con predecesora ID 22."*

---

## 7. Referencia rápida (Herramientas, Recursos y Archivos locales)

### Las 23 herramientas MCP

| Grupo | Herramientas | Tipo |
| :--- | :--- | :---: |
| **Presupuesto Excel / BC3** | `buscar_presupuesto_excel`, `calcular_parametros_tarea_excel`, `analizar_archivo_bc3` | Lectura |
| **Propuesta editable BC3 → EE** | `proponer_elementos_ejecucion`, `consultar_propuesta_elementos`, `editar_propuesta_elementos`, `volcar_propuesta_ms_project` | Borrador / HITL en volcado |
| **Condensación / importación directa** | `condensar_elementos_ejecucion_ms_project`, `importar_capitulo_excel_a_ms_project` | HITL |
| **Edición de cronograma y recursos** | `crear_tarea_ms_project`, `crear_hito_ms_project`, `crear_tarea_resumen_ms_project`, `actualizar_avance_tareas_ms_project`, `modificar_tarea_ms_project`, `vincular_tareas_ms_project`, `asignar_equipos_ms_project` | HITL |
| **Informes y auditoría** | `generar_informe_estado_proyecto`, `analizar_ruta_critica`, `auditar_calidad_cronograma_ms_project`, `generar_informe_evolucion_produccion_mensual`, `consultar_carga_trabajo_recursos`, `consultar_detalle_asignaciones_recurso`, `consultar_equipos_y_costes` | Lectura |

### Los 7 recursos MCP de solo lectura

- `project://presupuesto/estructura` — Índice jerárquico de capítulos y subcapítulos del Excel activo.
- `project://conocimiento/cbs-wbs-evm` — Reglas de integración CBS–WBS, fórmulas y las 5 reglas operativas MCP.
- `project://estado/resumen` — Resumen ejecutivo del proyecto activo.
- `project://ruta-critica/analisis` — Análisis CPM, holguras, cadena conductora y línea base.
- `project://produccion/mensual` — Serie mensual de producción y Curva S.
- `project://recursos/carga` — Ocupación, capacidad y sobreasignaciones.
- `project://equipos/costes` — Equipos asociados, tarifas y costes por tarea.

### Archivos y carpetas locales

| Ruta | Contenido |
| :--- | :--- |
| `.env` | Clave `GEMINI_API_KEY` y variables locales (no se sube a Git). |
| `data/216_2023.CON_PRESUPUESTO_ConCostesIndirectos_v2.xlsm` | Libro presupuestario Excel de ejemplo incluido. |
| `data/bc3_imports/` | Archivos `.bc3` subidos desde la pestaña `Propuesta BC3 → EE` (local, ignorado en Git). |
| `data/propuestas/` | Borradores persistidos `PROP-XXXX.json` (local, ignorado en Git). |

### Variables de entorno opcionales

| Variable | Por defecto | Uso |
| :--- | :--- | :--- |
| `GEMINI_API_KEY` | — | Clave de Google Gemini (obligatoria para el Chat). |
| `GEMINI_MODEL` | `gemini-3.6-flash` | Modelo Gemini inicial. |
| `GEMINI_THINKING_LEVEL` | `low` | Nivel de razonamiento para modelos `gemini-3*` (`low`, `medium`, `high`, `minimal`, `off`). |
| `MSPROJECT_EXCEL_PATH` | `.xlsm` en `data/` | Ruta alternativa a otro presupuesto Excel. |
| `MSPROJECT_BC3_PATH` | — | Ruta opcional por defecto a un `.bc3`. |
| `MSPROJECT_ALLOW_DISPATCH_FALLBACK` | `1` | Con `0`, solo conecta a una instancia ya abierta de MS Project. |

---

## 8. Resolución de problemas frecuentes en Windows

| Síntoma / Error | Causa probable | Solución |
| :--- | :--- | :--- |
| `msproject_not_running` | No hay ningún proyecto abierto en MS Project o no coinciden privilegios. | Abre tu `.mpp` en MS Project Desktop y asegúrate de abrir tanto MS Project como `Iniciar_Chat_MSProject.bat` con el mismo usuario (ambos sin Administrador o ambos como Administrador). |
| `No se encontro el entorno virtual .venv\Scripts\python.exe` | Falta crear el entorno virtual. | Ejecuta en PowerShell: `python -m venv .venv` y después `.\.venv\Scripts\pip.exe install -e .`. |
| Error `503 UNAVAILABLE` o `429` de Gemini | Saturación temporal o límite de cuota. | Espera unos segundos o cambia en la cabecera a `gemini-3.5-flash-lite` o `gemini-2.5-flash-lite`. El orquestador ya reintenta y hace fallback automático ante 503. |
| `asignar_equipos_ms_project` no muestra el recurso en el Gantt | No se indicó `tarea_id` / `tareas_ids` / `nombre_tarea` o el recurso quedó solo en la Hoja de Recursos. | Revisa el mensaje verde tras confirmar: si indica `SOLO en el catálogo / Hoja de Recursos`, repite indicando explícitamente el **ID de la tarea** (p. ej. *"asigna X a la tarea ID 3"*). En MS Project, comprueba también la columna **Nombres de los recursos** y la **Hoja de Recursos**. |
| Error de fecha COM al crear tareas/hitos | Formato de fecha no reconocido por la configuración regional. | Usa siempre fechas ISO `AAAA-MM-DD` (p. ej. `2027-08-03`). La aplicación las convierte automáticamente a la hora laboral `08:00` compatible con MS Project en español. |
| `cbs_1to1_mapping_blocked` | Se intentó crear >15 tareas individuales sin agrupar. | Agrupa las partidas en Elementos de Ejecución (`subcapitulos_y_lotes`, `fusionar` o menos particiones) conforme a la Regla 1. |
| `cbs_over_allocation` | La suma de factores de alguna partida supera el 100 %. | Revisa que no hayas asignado la misma partida (`#orden`) a dos EE sumando >1,0 o usa el botón `↩️ Deshacer`. |
| `incomplete_budget_coverage` | Intentaste volcar con `permitir_cobertura_parcial=False` habiendo partidas sin asignar. | Consulta las **Partidas sin asignar** en la pestaña `Propuesta BC3 → EE` y reasígnalas, o permite cobertura parcial si el volcado es intencionadamente parcial. |
| No veo los cambios tras hacer `git pull` | Quedó abierta una ventana antigua del servidor. | Cierra completamente la ventana y consola de `Iniciar_Chat_MSProject.bat` y vuelve a ejecutarla. |
| El botón `↩️ Deshacer` aparece desactivado tras reiniciar | La pila de deshacer vive en memoria durante la sesión activa (el JSON persistido conserva la última versión). | Mantén la ventana abierta mientras haces una serie de ediciones o guarda copias de referencia si vas a comparar escenarios distintos. |
