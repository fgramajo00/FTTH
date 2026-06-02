# Pipeline de Supervisión de Calidad FTTH

**Telecom Argentina — Región Tucumán**
**Supervisor a cargo:** Federico Gramajo (u178516)
**Versión:** 3.1 — Mayo 2026

---

## 1. Objetivo del proyecto

Automatizar el análisis de calidad técnica FTTH en la zona Tucumán para detectar OTs problemáticas (reincidentes, con señal degradada o sin señal) y notificar de forma proactiva a supervisores y técnicos de campo.

Reemplaza un proceso manual que tomaba 4-6 horas diarias por uno automatizado de ~50 minutos sin intervención humana (salvo dos logins manuales).

---

## 2. Arquitectura general

```
┌─────────────────────────────────────────────────────────────────┐
│  DASHBOARD WEB (Flask)  →  http://localhost:5000                │
│  ─ Estado pipeline ─ Alertas ─ Métricas ─ Chat ─ WhatsApp       │
└─────────────────────────┬───────────────────────────────────────┘
                          │ dispara
                          ▼
┌─────────────────────────────────────────────────────────────────┐
│  ORQUESTADOR (orquestador.py)                                   │
│                                                                  │
│  Etapa 1 — INSUMOS     │ descargar + procesar OTs               │
│  Etapa 2 — SALESFORCE  │ login manual + completar seriales      │
│  Etapa 3 — DB          │ carga a pipeline.db                    │
│  Etapa 4 — TAU         │ login manual + análisis ONT            │
│  Etapa 5 — ALERTAS     │ queries SQL detectan patrones          │
│  Etapa 6 — NOTIFICAR   │ informes + mails + WhatsApp            │
└─────────────────────────┬───────────────────────────────────────┘
                          │
                          ▼
┌─────────────────────────────────────────────────────────────────┐
│  pipeline.db (SQLite)  +  Excel reports  +  Outlook + WhatsApp  │
└─────────────────────────────────────────────────────────────────┘
```

---

## 3. Estructura de archivos

### `C:\Dx_pipeline\` — Raíz del proyecto (todo acá, nada en OneDrive)

```
C:\Dx_pipeline\
│
├── orquestador.py              ← motor del pipeline
├── dashboard.py                ← servidor Flask
├── templates\index.html        ← UI del dashboard
│
├── tau_problematicas_v3.py     ← análisis TAU (delta + rescate + backoff)
├── db_loader.py                ← carga OTs y lecturas TAU a pipeline.db
├── procesar_unificado.py       ← procesa OTs del Excel de cumplimiento
├── completar_seriales_sf.py    ← extrae seriales de Salesforce
├── descargar_insumos.py        ← descarga archivos fuente
├── cargar_contactos.py         ← sincroniza tecnicos_contactos.xlsx → DB
│
├── generar_informe.py          ← genera informes Excel por supervisor
├── notificar_desfasados.py     ← genera .eml por supervisor
├── enviar_mails.py             ← envía .eml via Outlook COM (desactivado)
├── enviar_resumen_gerencial.py ← mail consolidado a jefatura
│
├── ml_labeler.py               ← genera labels de reiteración
├── ml_feature_engineering.py   ← calcula features
├── ml_train_v2.py              ← entrena LightGBM
├── ml_score.py                 ← scorea OTs nuevas
├── ml_decision_engine.py       ← convierte scores en niveles
│
├── perfilador_tecnicos.py      ← perfilamiento longitudinal por técnico (post-TAU)
│
├── pipeline_config.py          ← módulo compartido (config + MVP)
├── requirements.txt            ← dependencias
│
├── tau_cache_loc.json          ← cache de localización de ONTs
├── tau_inalcanzables.json      ← seriales que TAU no encuentra (7 días)
├── tau_ultima_corrida.json     ← timestamp de última corrida (delta)
│
├── venv\                       ← entorno virtual Python
├── models\                     ← modelos LightGBM entrenados
├── trash\                      ← logs por corrida
│
├── descargas_sop\              ← archivos fuente descargados
│   ├── Cumplimiento OT Domiciliarias y BH.xlsx   ← SOP CUMOTD2020
│   ├── Calidad_Tecnica.xlsx                       ← SOP CALTECRPGR
│   ├── PAF - Salud de Red FTTH.csv                ← Power BI (manual)
│   ├── ExpParque.csv                              ← SOP Spooler (manual)
│   └── report.csv                                 ← Salesforce (manual)
│
├── datos\                      ← datos procesados del día
│   ├── final.xlsx                              ← salida de procesar_unificado
│   ├── final_con_tau_v3_*.xlsx                 ← salida TAU (con timestamp)
│   ├── tecnicos_contactos.xlsx                 ← maestro de contactos
│   │
│   ├── informes\informe_YYYYMMDD\
│   │   └── informe_FEDERICO_GRAMAJO.xlsx       ← informe ejecutivo por supervisor
│   │
│   ├── por_supervisor\analisis_v3_YYYYMMDD\
│   │   └── analisis_FEDERICO_GRAMAJO.xlsx      ← análisis detallado por supervisor
│   │
│   └── notificaciones\
│       ├── mail_FEDERICO_GRAMAJO_*.eml         ← .eml listos para enviar
│       ├── whatsapp_FEDERICO_GRAMAJO_*.xlsx    ← Excel con links wa.me por técnico
│       └── enviados\                           ← .eml ya enviados (auto-mueve)
│
└── db\                         ← datos persistentes
    ├── pipeline.db             ← SQLite ~75 MB
    └── config.json             ← credenciales y configuración
```

**Decisión de diseño:** Todo bajo `C:\Dx_pipeline\` para evitar latencia de sincronización de OneDrive. La DB y config se mueven de `C:\Dx_db\` a `C:\Dx_pipeline\db\`. Las descargas van a `descargas_sop\` dentro del mismo árbol.

---

## 4. Configuración (`C:\Dx_pipeline\db\config.json`)

### Secciones principales

| Sección | Propósito |
|---|---|
| `mvp` | Limita el pipeline a un supervisor para pruebas |
| `smtp` | Credenciales Gmail (App Password de 16 chars) |
| `mail_gerencial_to` / `cc` | Destinatarios del mail consolidado a jefatura |
| `supervisores_mail` | Mail de cada supervisor para mails individuales |
| `whatsapp` | Token Meta Cloud API + Phone Number ID |
| `paths` | Rutas absolutas (db, datos, scripts) |
| `tau` | Delays y timeouts para consultas a TAU |
| `pipeline` | Puerto del dashboard, hora de scheduler |
| `ml` | Umbrales para activación automática del modelo |
| `alertas` | Umbrales para queries de alertas SQL |
| `edge` | Configuración de Edge en modo debug |
| `urls` | URLs de Salesforce y TAU |

### Modo MVP

Permite probar el pipeline con un solo supervisor sin afectar al resto:

```json
"mvp": {
    "activo": true,
    "supervisor": "FEDERICO GRAMAJO"
}
```

Cuando está activo, filtran por supervisor:
- `tau_problematicas_v3.py` (no consulta TAU para OTs de otros)
- `notificar_desfasados.py` (no genera `.eml` para otros)
- `generar_informe.py` (no genera Excel para otros)
- `enviar_mails.py` (no manda `.eml` de otros)
- `enviar_resumen_gerencial.py` (CC solo al supervisor MVP)
- `dashboard.py` (métricas filtradas por supervisor)

Para pasar a masivo: `"activo": false`. Sin más cambios.

---

## 5. Base de datos (`pipeline.db`)

### Tablas principales

| Tabla | Filas (aprox.) | Propósito |
|---|---|---|
| `ot_intervenciones` | ~9.000 | Histórico de OTs cerradas |
| `tau_lecturas` | ~25.000 | Lecturas de estado ONT (con timestamp) |
| `tau_corrida_resumen` | ~10 por corrida | Totales por estado para el dashboard |
| `tecnicos_contactos` | ~50 | Mail y WhatsApp por técnico |
| `ont_excluidas` | variable | ONTs a ignorar (reemplazo, baja, etc.) |
| `pipeline_estado` | 1 por etapa | Estado en vivo de cada corrida |
| `ml_readiness` | 1 por corrida | Progreso para activar ML |

### Tablas del perfilador de técnicos

| Tabla | Filas (aprox.) | Propósito |
|---|---|---|
| `perfil_tecnicos` | ~11 por corrida (MVP) | Métricas agregadas por técnico: curva de salud, tasas, tendencias |
| `perfil_detalle_ot` | ~800 por corrida | Detalle por OT con checkpoints de salud post-cierre |
| `alertas_infraestructura` | variable | Puntos de red (OLT/slot/port) con fallas multi-técnico |
| `clientes_ciclo` | variable | Clientes con 3+ visitas en 60d atrapados en loop |
| `alertas_tempranas` | variable | ONTs en degradación activa — reclamo inminente si no se actúa |

### Tablas ML (silenciosas hasta tener datos suficientes)

| Tabla | Filas |
|---|---|
| `labels_reiterado` | ~9.500 |
| `features_ot` | ~7.000 |
| `predicciones` | ~60.000 |
| `modelo_versiones` | ~30 |
| `feedback_predicciones` | 0 (vacío) |
| `notificaciones_enviadas` | variable |

### ML — condiciones para activación automática

Evaluadas por `db_loader.py` al final de cada corrida:

1. ≥ 90 días de historial TAU con `rx_ont` no nulo
2. ≥ 300 labels positivos con lectura TAU
3. ≥ 2.000 OTs con `rx_ont` no nulo en `tau_lecturas`

Cuando se cumplen las 3 → banner verde en dashboard + línea en mail gerencial.

---

## 5.1. Schemas SQL de `pipeline.db`

Schemas exactos de todas las tablas. Referencia obligatoria para cualquier módulo nuevo que interactúe con la DB.

### Tablas operativas

```sql
CREATE TABLE ot_intervenciones (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    periodo         TEXT,
    base_red        TEXT,
    tecnico         TEXT,
    supervisor      TEXT,
    fecha_cierre    TEXT,           -- formato YYYY-MM-DD
    codcaso         TEXT,
    id_ot           TEXT,
    appointmentnumber TEXT,
    tipo_trabajo    TEXT,
    clasificacion_ot TEXT,          -- Services | Instalacion | Reparacion | Mudanza | etc.
    estado_ot       TEXT,           -- Cumplida | Cancelada | Pendiente | etc.
    numero_identificacion TEXT,     -- DNI normalizado (8 dígitos)
    telef_contacto  TEXT,
    calle           TEXT,
    localidad       TEXT,
    equipos         TEXT,
    serial_number   TEXT,
    pod2d           REAL,
    pod1d           REAL,
    corrida         TEXT,           -- timestamp de la corrida que lo cargó
    fecha_carga     TEXT,           -- fecha de inserción en la DB
    UNIQUE(codcaso, id_ot)
);

CREATE TABLE tau_lecturas (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    serial_number   TEXT,
    codcaso         TEXT,
    id_ot           TEXT,
    tecnico         TEXT,
    supervisor      TEXT,
    rx_ont          REAL,           -- potencia óptica recibida en dBm
    estado_servicio TEXT,           -- OK | REDUCED_ROBUSTNESS | DEGRADED | INTERRUPTED | SWITCHED_OFF | DESCONOCIDO | UNKNOW
    olt             TEXT,
    slot            TEXT,
    port            TEXT,
    ont_id          TEXT,
    fecha_lectura   TEXT,           -- timestamp de la lectura TAU
    corrida         TEXT,           -- timestamp de la corrida
    UNIQUE(serial_number, corrida)
);

CREATE TABLE tau_corrida_resumen (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    corrida         TEXT,
    supervisor      TEXT,
    total_ots       INTEGER,
    ok              INTEGER DEFAULT 0,
    reduced_robustness INTEGER DEFAULT 0,
    degraded        INTEGER DEFAULT 0,
    interrupted     INTEGER DEFAULT 0,
    switched_off    INTEGER DEFAULT 0,
    desconocido     INTEGER DEFAULT 0,
    unknow          INTEGER DEFAULT 0,
    sin_serial      INTEGER DEFAULT 0,
    fecha           TEXT,
    UNIQUE(corrida, supervisor)
);

CREATE TABLE tecnicos_contactos (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    tecnico         TEXT UNIQUE,    -- nombre completo en mayúsculas
    supervisor      TEXT,
    mail            TEXT,
    whatsapp        TEXT,           -- número con código país (ej: 5493816XXXXXX)
    activo          INTEGER DEFAULT 1
);

CREATE TABLE ont_excluidas (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    serial_number   TEXT UNIQUE,
    motivo          TEXT,           -- reemplazo | baja | error_datos
    fecha_exclusion TEXT
);

CREATE TABLE pipeline_estado (
    etapa           TEXT PRIMARY KEY,  -- INSUMOS | SALESFORCE | DB | TAU | ALERTAS | NOTIFICAR
    estado          TEXT,              -- pendiente | ejecutando | ok | error | omitida
    inicio          TEXT,
    fin             TEXT,
    duracion_seg    REAL,
    detalle         TEXT,              -- mensaje descriptivo o error
    corrida         TEXT
);

CREATE TABLE ml_readiness (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    corrida         TEXT UNIQUE,
    dias_historial  INTEGER,
    labels_positivos_con_tau INTEGER,
    ots_con_rx_ont  INTEGER,
    cumple_dias     INTEGER DEFAULT 0,  -- 1 si ≥ 90
    cumple_labels   INTEGER DEFAULT 0,  -- 1 si ≥ 300
    cumple_ots      INTEGER DEFAULT 0,  -- 1 si ≥ 2000
    fecha           TEXT
);
```

### Tablas ML

```sql
CREATE TABLE labels_reiterado (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    codcaso         TEXT UNIQUE,
    id_ot           TEXT,
    tecnico         TEXT,
    supervisor      TEXT,
    numero_identificacion TEXT,
    serial_number   TEXT,
    fecha_cierre    TEXT,
    reiterado_30d   INTEGER DEFAULT 0,  -- 1 si el cliente reiteró dentro de 30 días
    fecha_label     TEXT                -- fecha en que se calculó el label
);

CREATE TABLE features_ot (
    codcaso         TEXT PRIMARY KEY,
    tecnico         TEXT,
    supervisor      TEXT,
    rx_ont          REAL,
    estado_servicio TEXT,
    ots_previas_cliente     INTEGER,    -- OTs históricas del mismo DNI
    dias_desde_ultima_ot    REAL,       -- días entre esta OT y la anterior del cliente
    ratio_reiterados_tecnico REAL,      -- % reiterados del técnico en ventana móvil
    ots_totales_tecnico     INTEGER,    -- OTs totales del técnico en ventana
    interrupted_ratio_tecnico REAL,     -- % de INTERRUPTED del técnico
    fecha_calculo   TEXT
);

CREATE TABLE predicciones (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    codcaso         TEXT,
    modelo_version  TEXT,
    score           REAL,              -- probabilidad de reiteración (0-1)
    nivel           TEXT,              -- ALTO | MEDIO | BAJO (definido por ml_decision_engine)
    fecha_prediccion TEXT,
    UNIQUE(codcaso, modelo_version)
);

CREATE TABLE modelo_versiones (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    version         TEXT UNIQUE,       -- ej: lgbm_v2_20260515
    fecha_entrenamiento TEXT,
    metricas        TEXT,              -- JSON con pr_auc, f1, threshold, etc.
    activo          INTEGER DEFAULT 0  -- solo 1 activo a la vez
);

CREATE TABLE feedback_predicciones (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    codcaso         TEXT,
    prediccion_score REAL,
    resultado_real  INTEGER,           -- 1 si efectivamente reiteró, 0 si no
    fecha_feedback  TEXT
);

CREATE TABLE notificaciones_enviadas (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    tipo            TEXT,              -- mail | whatsapp | mail_gerencial
    destinatario    TEXT,              -- mail o número WhatsApp
    tecnico         TEXT,
    supervisor      TEXT,
    corrida         TEXT,
    fecha           TEXT,
    estado          TEXT               -- enviado | error | pendiente
);
```

### Tablas del perfilador de técnicos (generadas por `perfilador_tecnicos.py`)

```sql
CREATE TABLE perfil_tecnicos (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    tecnico         TEXT,
    supervisor      TEXT,
    corrida         TEXT,              -- timestamp de la corrida que generó el perfil
    -- Volumen
    ots_totales     INTEGER,           -- OTs con estado_ot='Cumplida' en ventana
    ots_services    INTEGER,
    ots_instalacion INTEGER,
    ots_reparacion  INTEGER,
    ots_otras       INTEGER,
    -- Curva de salud post-cierre (% de ONTs en estado OK)
    salud_dia_1     REAL,
    salud_dia_7     REAL,
    salud_dia_14    REAL,
    salud_dia_21    REAL,
    salud_dia_30    REAL,
    -- Tasas de falla (% INTERRUPTED+DEGRADED+DESCONOCIDO, excluyendo SWITCHED_OFF)
    tasa_falla_30d  REAL,
    tasa_falla_60d  REAL,
    tasa_falla_90d  REAL,
    -- Velocidad de cambio
    delta_tasa_30d  REAL,              -- tasa_30d - tasa_60d (positivo = empeorando)
    aceleracion     REAL,              -- delta actual vs delta anterior
    -- Desglose por clasificacion_ot (tasa de falla por tipo)
    tasa_services   REAL,
    tasa_instalacion REAL,
    tasa_reparacion REAL,
    -- Perfil operativo
    carga_diaria_promedio REAL,        -- OTs/día promedio en el periodo
    tasa_falla_carga_baja REAL,        -- tasa cuando hace 1-3 OTs/día
    tasa_falla_carga_media REAL,       -- tasa cuando hace 4-6 OTs/día
    tasa_falla_carga_alta REAL,        -- tasa cuando hace 7+ OTs/día
    varianza_semanal REAL,             -- varianza de tasa de falla entre semanas (consistencia)
    dias_en_dataset INTEGER,           -- antigüedad del técnico en el historial (para curva de aprendizaje)
    tasa_falla_primer_mes REAL,        -- tasa en su primer mes (si tiene datos)
    -- Alertas tempranas
    onts_riesgo_alto INTEGER DEFAULT 0, -- ONTs con degradación activa que va a generar reclamo
    onts_riesgo_medio INTEGER DEFAULT 0,
    -- Fecha
    fecha_calculo   TEXT,
    UNIQUE(tecnico, corrida)
);

CREATE TABLE perfil_detalle_ot (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    codcaso         TEXT,
    tecnico         TEXT,
    supervisor      TEXT,
    clasificacion_ot TEXT,
    fecha_cierre    TEXT,
    serial_number   TEXT,
    numero_identificacion TEXT,
    -- Lecturas TAU en checkpoints post-cierre
    estado_dia_1    TEXT,
    rx_ont_dia_1    REAL,
    estado_dia_7    TEXT,
    rx_ont_dia_7    REAL,
    estado_dia_14   TEXT,
    rx_ont_dia_14   REAL,
    estado_dia_21   TEXT,
    rx_ont_dia_21   REAL,
    estado_dia_30   TEXT,
    rx_ont_dia_30   REAL,
    -- Ubicación de red
    olt             TEXT,
    slot            TEXT,
    port            TEXT,
    -- Flags
    degradacion_progresiva INTEGER DEFAULT 0,  -- 1 si pasó de OK a problema entre checkpoints
    falla_inmediata INTEGER DEFAULT 0,         -- 1 si día 1 ya era problema
    corrida         TEXT,
    UNIQUE(codcaso, corrida)
);

CREATE TABLE alertas_infraestructura (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    olt             TEXT,
    slot            TEXT,
    port            TEXT,
    tecnicos_afectados TEXT,           -- JSON array de nombres
    cant_tecnicos   INTEGER,
    cant_fallas     INTEGER,
    cant_ots_total  INTEGER,
    tasa_falla_port REAL,
    tasa_falla_olt  REAL,             -- para comparar port vs OLT
    corrida         TEXT,
    fecha           TEXT,
    UNIQUE(olt, slot, port, corrida)
);

CREATE TABLE clientes_ciclo (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    numero_identificacion TEXT,        -- DNI
    cant_ots        INTEGER,           -- OTs en ventana de 60 días
    tecnicos_involucrados TEXT,        -- JSON array de nombres
    codcasos        TEXT,              -- JSON array de codcasos ordenados por fecha
    patron          TEXT,              -- ok_luego_degrada | falla_inmediata_repetida | mixto
    corrida         TEXT,
    fecha           TEXT,
    UNIQUE(numero_identificacion, corrida)
);

CREATE TABLE alertas_tempranas (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    serial_number   TEXT,
    codcaso         TEXT,              -- OT que generó la instalación/reparación
    tecnico         TEXT,
    supervisor      TEXT,
    fecha_cierre    TEXT,
    dias_desde_cierre INTEGER,
    -- Lecturas TAU
    rx_ont_actual   REAL,
    rx_ont_anterior REAL,              -- lectura de la corrida previa (para calcular pendiente)
    estado_actual   TEXT,
    -- Clasificación de riesgo
    riesgo          TEXT,              -- alto | medio | bajo
    motivo_riesgo   TEXT,              -- rx_cayendo | marginal | desconocido_persistente
    pendiente_rx    REAL,              -- dBm/día de caída (negativo = empeorando)
    -- Red
    olt             TEXT,
    slot            TEXT,
    port            TEXT,
    corrida         TEXT,
    fecha           TEXT,
    UNIQUE(serial_number, corrida)
);
```

### Columnas de `final.xlsx` (entrada al pipeline)

Referencia de las columnas que produce `procesar_unificado.py` y que alimentan `db_loader.py`:

```
Periodo, Base_Red, tecnico, fecha_cierre, codcaso, id_ot,
Appointmentnumber, tipo_trabajo, clasificacion_ot, estado_ot,
numero_identificacion, Telef_Contacto, Calle, Localidad,
equipos, Serial Number, pod2d, pod1d
```

Notas:
- `numero_identificacion`: DNI normalizado a 8 dígitos (sin código país).
- `Serial Number`: completado por cascada PAF → ExpParque → Salesforce. Puede quedar vacío (~5% de los casos).
- `pod2d` / `pod1d`: potencia óptica histórica del parque (no siempre presente).
- `clasificacion_ot`: tipo de intervención (Services, Instalacion, Reparacion, Mudanza, etc.).
- `estado_ot`: estado de la OT. El perfilador solo procesa `estado_ot = 'Cumplida'`.
- El campo `supervisor` se agrega en `db_loader.py` al cargar a la DB, no viene en el Excel.

---

## 6. Etapas del pipeline

### Etapa 1 — INSUMOS (automática, ~10 min)
1. `descargar_insumos.py` → baja Excel de cumplimiento (n-1 a n-30) y otros archivos fuente
2. `procesar_unificado.py` → unifica las distintas fuentes en `final.xlsx` (todas las clasificaciones de OT, no solo Services)

### Etapa 2 — SALESFORCE (login + automática, ~2 min)
1. Orquestador mata Edge y lo abre en modo debug apuntando a SF
2. Usuario se loguea manualmente (detección automática por CSS `.slds-global-header`)
3. `completar_seriales_sf.py` se conecta al Edge debug y extrae seriales faltantes

### Etapa 3 — BASE DE DATOS (automática, <1 min)
- `db_loader.py` carga OTs nuevas, lecturas TAU y evalúa ML readiness
- Idempotente: si una corrida ya está cargada la ignora

### Etapa 4 — TAU (login + automática, ~30-40 min)
- `tau_problematicas_v3.py` abre su propio Edge (no el del orquestador)
- Usuario escanea QR cuando aparece (token cache si está vigente)
- Fases internas:
  - **LOCALIZAR** (LastMetricsByOnt) → identifica OLT/slot/port
  - **ESTADO** (metricsGrid) → estado de servicio cada 5 min
  - **RESCATE** (gpon/values) → reintenta DESCONOCIDO/UNKNOW con rxOnt online
  - **DETALLE** (gpon/values + cliente) → info completa de problemáticas
- Optimizaciones v3.1:
  - Delta diario con cache de localización
  - Backoff exponencial (5s → 10s → 20s) en 429/5xx
  - Cache de ONTs inalcanzables (7 días)
  - Dedup in-run por serial
- Después corre `db_loader.py --solo-tau` para cargar las lecturas

### Etapa 4.5 — PERFILAMIENTO (automática, <1 min)
- `perfilador_tecnicos.py` calcula métricas longitudinales por técnico
- Lee `ot_intervenciones` (todas las clasificaciones, solo `estado_ot = 'Cumplida'`) + `tau_lecturas` históricas
- Genera: curva de salud post-cierre, tendencia de tasa de falla, desglose por tipo de trabajo, concentración por OLT/port, perfil operativo (carga vs calidad, consistencia), clientes en ciclo, alertas tempranas de degradación
- Escribe a tablas `perfil_tecnicos`, `perfil_detalle_ot`, `alertas_infraestructura`, `clientes_ciclo`, `alertas_tempranas`
- Exporta JSON/Excel para alimentar al agente de calidad (proyecto Claude)
- MVP: filtrado por `supervisor = 'FEDERICO GRAMAJO'`

### Etapa 5 — ALERTAS (automática, <10 seg)
5 queries SQL contra `pipeline.db`:
1. Técnicos con ratio de reiterados en alza (30d vs 60d)
2. OLTs con concentración de INTERRUPTED (≥3 ONTs)
3. Clientes hiper-recurrentes (≥4 OTs en 60 días)
4. Comparación semana actual vs anterior
5. DESCONOCIDO concentrados por OLT (≥5)

Resultado guardado en `pipeline_estado` para el dashboard y mails.

### Etapa 6 — NOTIFICACIÓN (~2 min)
1. `generar_informe.py` → informe ejecutivo Excel por supervisor
2. `notificar_desfasados.py` → `.eml` con HTML + adjuntos por supervisor
3. `enviar_mails.py` → **desactivado por ahora** (envío manual desde Outlook)
4. `enviar_resumen_gerencial.py` → mail consolidado a HJAcuna
5. WhatsApp a técnicos via Meta Cloud API (con `verify=False` por proxy corporativo)

---

## 7. Dashboard web

### URL: `http://localhost:5000`

### Arranque
```bat
cd C:\Dx_pipeline
venv\Scripts\python dashboard.py
```

### Secciones
1. **Header** — reloj, próximo schedule (15:00), estado del pipeline
2. **Métricas (6 KPIs)** — OTs, OK, INTERRUPTED, DESCONOCIDO, técnicos, % reit
3. **Pipeline** — timeline visual de las 6 etapas con duración
4. **Log en tiempo real** — SSE desde el archivo de log del orquestador
5. **Alertas** — las 5 detectadas por la etapa 5
6. **Distribución ONT** — barras horizontales por estado
7. **ML Readiness** — progreso de las 3 condiciones (X/3)
8. **ONTs Excluidas** — gestión visual (agregar/quitar)
9. **WhatsApp** — estado de envíos del día
10. **Chat agente** — consultas SQL en lenguaje natural

### Scheduler automático
- APScheduler dentro del proceso Flask (sin permisos de administrador)
- Primera corrida diaria: manual (porque el Excel de cumplimiento puede no estar actualizado)
- Segunda corrida automática: **15:00** todos los días, etapas 4-6 (TAU + alertas + notificación)

---

## 8. WhatsApp (Meta Cloud API)

### Modo prueba
- Phone Number ID: `1100484763147515` (sandbox de Meta, número de prueba +1 555)
- Máximo 5 números habilitados para recibir
- 1.000 conversaciones gratis por mes
- Token temporal de 24hs (hay que regenerarlo diariamente)

### Pasaje a producción
Para mandar a cualquier número sin restricciones:
1. Conseguir SIM prepaga dedicada para el pipeline
2. Verificar el número con Meta
3. Generar token permanente desde Business Manager
4. Cambiar `phone_number_id` en `config.json`
5. `modo_prueba: false`

### Fix SSL aplicado
Telecom tiene proxy corporativo con certificado autofirmado:
```python
import urllib3
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
r = requests.post(url, ..., verify=False)
```

---

## 9. Operación diaria

### Setup inicial
```bat
cd C:\Dx_pipeline
python -m venv venv
venv\Scripts\activate
pip install -r requirements.txt
python venv\Scripts\pywin32_postinstall.py -install
python cargar_contactos.py
```

### Operación normal (cada día)
```bat
cd C:\Dx_pipeline
venv\Scripts\python dashboard.py    ← dejar corriendo
```
Abrir `http://localhost:5000` y click "Ejecutar Pipeline".

A las 15:00 se dispara solo la segunda corrida (etapas 4-6).

### Actualizar contactos de técnicos
1. Editar `tecnicos_contactos.xlsx` en la carpeta de datos
2. Correr `python cargar_contactos.py` (idempotente, no duplica)

---

## 10. Bugs conocidos resueltos

| # | Bug | Resolución |
|---|---|---|
| 1 | `db_loader` solo leía `final_con_tau_v2_*` | Ahora lee v2 y v3 |
| 2 | `notificar_desfasados` solo leía v2 | Idem |
| 3 | María Cecilia Diaz Falcao no estaba en destinatarios | Agregada al dict |
| 4 | Casos nuevos/persistentes eran globales | Ahora por supervisor |
| 5 | Saludo del mail hardcodeado a "Federico" | Usa primer nombre del supervisor |
| 6 | Sin warning cuando supervisor no estaba en dict | Loguea ⚠ y sigue |
| 7 | Métricas del dashboard mostraban 95 OTs (`tau_lecturas`) | Lee de `tau_corrida_resumen` |
| 8 | Técnicos contaba a los 74 globales | Filtra por MVP |
| 9 | Mail gerencial CC a todos con MVP activo | Solo al supervisor MVP |
| 10 | UNKNOW no contaba en `Resumen_Global` | Fix de matching dual-key |
| 11 | DESCONOCIDO con rxOnt válido no se rescataban | Fase RESCATE agregada |
| 12 | TAU 429 hacía abortar el script | Backoff exponencial |
| 13 | ONTs ya reemplazadas seguían apareciendo | Tabla `ont_excluidas` |
| 14 | Pipeline viejo de `Tesis\` corría en paralelo | Carpeta renombrada a `Tesis_OLD` |
| 15 | Scripts antiguos arrancaban en Inicio de Windows | `.lnk` borrados |
| 16 | Outlook arrastraba mails viejos en cola interna | Filtro por nombre de archivo + `SendAndReceive` |
| 17 | Token TAU temporal expira a las 24hs | Cache JSON con fecha de expiración |

---

## 11. Bugs/Pendientes abiertos

| # | Issue | Workaround actual |
|---|---|---|
| A | Log en tiempo real del dashboard no se actualiza en vivo | Mirar el log directo con PowerShell `Get-Content -Wait` |
| B | Outlook cuarentena mails que vienen de Gmail (`smtp.gmail.com`) | Envío manual de `.eml` desde Outlook por doble click |
| C | ML PR-AUC 0.174 (apenas mejor que azar) | ML desactivado del pipeline diario, acumula datos en silencio |
| D | Token WhatsApp expira cada 24hs (sandbox de Meta) | Regenerar diariamente desde el portal de Meta |
| E | Detección inconsistencia `estado=INTERRUPTED + rxOnt válido` | Backlog para feature ML futura |
| F | `enviar_mails.py` no envía automático (decisión consciente) | Generar `.eml` con el pipeline, enviar manual |

---

## 12. Próximas mejoras

### Corto plazo
- [ ] Validar fix SSL de WhatsApp en corrida real
- [ ] Reactivar `enviar_mails.py` una vez resuelto el tema de Outlook/cuarentena
- [ ] Mejorar log en tiempo real del dashboard

### Mediano plazo (post-MVP)
- [ ] Pasar a modo masivo (`mvp.activo: false`) con los 5 supervisores
- [ ] Conseguir SIM dedicada para WhatsApp en producción
- [ ] Feature `inconsistencia_estado_rxont` en el ML
- [ ] Dashboard con vista por supervisor (no solo global)

### Largo plazo
- [ ] Activación automática del modelo ML cuando lleguen las 3 condiciones
- [ ] Predicción proactiva: marcar OTs con alto riesgo antes que reiteren
- [ ] Integración con sistema de despacho de TAREAS (no solo notificación)
- [ ] Dashboard accesible por web corporativa (no solo localhost)

---

## 13. Stack técnico

| Capa | Tecnología |
|---|---|
| Lenguaje | Python 3.12 |
| Web | Flask 3 + JavaScript vanilla (no React) |
| Base de datos | SQLite (WAL mode) |
| Browser automation | Selenium + Edge (modo debug) |
| ML | LightGBM 4 |
| Procesamiento de datos | Pandas 2 + OpenPyXL |
| Scheduler | APScheduler (in-process) |
| Email | smtplib (Gmail) + Outlook COM (`win32com`) |
| WhatsApp | Meta Cloud API via `requests` |

---

## 14. Equipo Tucumán

### Supervisores actuales (mayo 2026)
- **Claudio Maciel Medina** — CMMedina@personal.com.ar
- **Lucas Ezequiel Femenias** — LEFemenias@personal.com.ar
- **Federico Gramajo** (autor del proyecto) — FGramajo@teco.com.ar
- **Amado Horacio Silva** (reemplazó a Victor Casares) — AHSilva@personal.com.ar
- **María Cecilia Diaz Falcao** — MCDiazFalcao@personal.com.ar

### Reporte gerencial
- **Hernán J Acuña** — HJAcuna@teco.com.ar

---

## 15. Contacto / mantenimiento

**Autor:** Federico Gramajo
**Legajo:** u178516
**Email:** FGramajo@teco.com.ar
**Repositorio local:** `C:\Dx_pipeline\`

Este proyecto se construyó con asistencia de Claude (Anthropic) en sesiones de pair-programming a lo largo de mayo de 2026.

---

*Última actualización: 21 de mayo de 2026*
