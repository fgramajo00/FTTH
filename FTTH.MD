# Estado del Proyecto — Pipeline Calidad FTTH

**Última actualización:** 29 de mayo de 2026
**Análisis sobre:** código fuente completo (zip de C:\Dx_pipeline\) + corridas del 22/05, 26/05, 27/05 y 28/05 + diseño del módulo de acompañamiento

---

## 1. Estado de los scripts

| Script | Estado | Función |
|---|---|---|
| `tau_problematicas_v3.py` | ✅ Actualizado 27/05 | Consulta TAU para DEGRADED/INTERRUPTED/DESCONOCIDO. DESCONOCIDO con rxOnt > -25 se reclasifica como OK |
| `tau_universo.py` | ⏸ Desactivado | TAU no expone rxOnt para ONTs sanas (confirmado 25/05) |
| `db_loader.py` | ✅ Actualizado 27/05 | Carga OTs y lecturas TAU + limpia alertas stale (actualizar_onts_resueltas) |
| `perfilador_tecnicos.py` | ✅ Corregido 26/05 | DESCONOCIDO excluido de tasa de falla y curva de salud |
| `orquestador.py` | ✅ Actualizado 26/05 | Incluye perfilador en etapa 4, tau_universo desactivado |
| `agente_web.py` | ✅ Corregido 29/05 | System prompt completo desde archivo + rutas de descarga + 6 bugs SQL corregidos |
| `procesar_unificado.py` | ✅ Actualizado 27/05 | Ahora incluye Reinstalaciones (columna G) además de Services |
| `pipeline_config.py` | ✅ Activo | Config compartida, filtro MVP |
| `ml_feature_engineering.py` | ⚠ Limitado | Usa features de PAF (pod*d), NO rxOnt de tau_lecturas |
| `ml_labeler.py` | ✅ Activo | Genera labels de reiteración |
| `ml_score.py` | ⏸ Inactivo | ML desactivado (PR-AUC 0.174) |
| `ml_train_v2.py` | ⏸ Inactivo | Entrena LightGBM, no se usa hasta tener datos balanceados |
| `ml_decision_engine.py` | ⏸ Inactivo | Convierte scores en niveles |
| `completar_seriales_sf.py` | ✅ Activo | Extrae seriales de Salesforce |
| `descargar_insumos.py` | ✅ Activo | Descarga archivos fuente |
| `cargar_contactos.py` | ✅ Activo | Sincroniza contactos de técnicos |
| `dashboard.py` | ✅ Activo | Servidor Flask, dashboard web (puerto 5000) |
| `agente_web.py` | ✅ Activo | Agente de calidad con chat + descargas (puerto 5001) |
| `generar_informe.py` | ✅ Activo | Informes Excel por supervisor |
| `notificar_desfasados.py` | ✅ Activo | Genera .eml por supervisor |
| `enviar_mails.py` | ⏸ Desactivado | Envío manual de .eml por decisión consciente |
| `enviar_resumen_gerencial.py` | ✅ Activo | Mail consolidado a jefatura |
| `db_init.py` | ✅ Activo | Inicialización de schema |
| `diagnostico.py` | ✅ Activo | Diagnóstico del sistema |
| `kpi_reiterados.py` | ✅ Activo | KPIs de reiteración |

---

## 2. Limitaciones confirmadas de TAU

### TAU no expone rxOnt para ONTs sanas

Confirmado 25/05/2026 con pruebas contra `metricsCards` y `gpon/values`:
- `metricsCards` devuelve HTTP 206 "No se encontraron datos" para ONTs en estado OK
- `gpon/values` devuelve `rxOnt: "NaN"` para ONTs en estado OK
- Un compañero de Federico confirmó el mismo comportamiento

Consecuencias:
- `tau_universo.py` desactivado — no aporta dato hasta que TAU lo resuelva
- `tau_lecturas.rx_ont` solo tiene valor para ONTs en falla (INTERRUPTED/DEGRADED/DESCONOCIDO)
- El perfilador y el agente trabajan con `estado_servicio` como métrica principal, no con rxOnt
- El ML no puede usar rxOnt como feature predictiva hasta que haya línea de base

### DESCONOCIDO es bug de TAU, no falla real

Escalado a plataforma. ONTs con `estado_servicio = DESCONOCIDO` y `rx_ont > -25 dBm` son falsos positivos confirmados — la señal es buena pero TAU reporta estado incorrecto.

Cambios aplicados:
- `perfilador_tecnicos.py`: DESCONOCIDO y UNKNOW excluidos de `ESTADOS_FALLA` y de `ESTADOS_EXCLUIR_DENOM`
- `tau_problematicas_v3.py`: fase RESCATE reclasifica DESCONOCIDO con rxOnt > -25 como OK
- `agente_web.py`: DESCONOCIDO excluido de todas las queries SQL y del system prompt
- `PROMPT_AGENTE_CALIDAD.md`: principio #7, umbrales actualizados

Impacto en tasas de falla (corrida 26/05):

| Técnico | Tasa inflada (con DESCONOCIDO) | Tasa real (sin DESCONOCIDO) | Reducción |
|---|---|---|---|
| RAMIREZ | 43.8% | 25.0% | -18.8% |
| GARCIA | 15.4% | 8.3% | -7.1% |
| ALBORNOZ | 28.6% | 23.1% | -5.5% |
| BASUALDO | 36.4% | 33.3% | -3.1% |

---

## 3. Cambios realizados

### 29/05/2026

**agente_web.py — mejoras completas:**
- System prompt: ya no está hardcodeado. Lee `README/PROMPT_AGENTE_CALIDAD.md` al arrancar. Si se actualiza el prompt, solo reiniciar el agente.
- Dos nuevos endpoints: `GET /api/descargas` lista archivos del pipeline, `GET /api/descargar/<ruta>` sirve el archivo para descarga.
- Archivos disponibles: perfil JSON/Excel del perfilador, informes por supervisor, análisis detallado, final_con_tau.

**agente.html (templates\):**
- Botón `⬇ Informes` en el header (aparece post-login).
- Panel lateral con lista de archivos agrupados por tipo (Perfil, Informe, Análisis, TAU).
- Botón `↓ Bajar` por cada archivo con descarga directa.
- Integrado sobre el template con avatar animado, tema claro.

### 27/05/2026

**tau_problematicas_v3.py:**
- Fase RESCATE: DESCONOCIDO con rxOnt > -25 dBm se reclasifica como OK automáticamente.
- Log muestra `✅ SERIAL: DESCONOCIDO → OK (rxOnt=-19.7 dBm)`.

**db_loader.py:**
- Nueva función `actualizar_onts_resueltas()`: detecta ONTs que estaban INTERRUPTED/DEGRADED y ahora están OK, inserta fila de resolución en `tau_lecturas`. Limpia alertas stale automáticamente.
- Se ejecuta dentro de `--solo-tau`.

**agente_web.py — 6 bugs SQL corregidos:**
1. JOIN fan-out en query de tasas (`tau_lecturas ON serial_number` sin dedup). Ahora usa `ROW_NUMBER()`.
2. DESCONOCIDO contaba como falla. Removido.
3. Alertas tempranas no filtraba por corrida → alertas stale. Ahora filtra por `MAX(corrida)`.
4. Infraestructura no filtraba por corrida → stale. Corregido.
5. ONTs problemáticas duplicadas por JOIN sin GROUP BY. Corregido.
6. Formato de porcentajes: 0.25 se mostraba como "0.2%" en vez de "25.0%". Multiplicado por 100.

**procesar_unificado.py:**
- Etapa 1: también explota "Reinstalaciones" de columna G de la tabla dinámica.
- Etapa 2: filtro acepta `clasificacion_ot` = "Services" o que empiece con "reinstal".
- Log muestra desglose: cuántas Services y cuántas Reinstalaciones.
- Efecto: +199 OTs en corrida del 28/05 (2.336 → 2.535).

### 26/05/2026

**perfilador_tecnicos.py:**
- `ESTADOS_FALLA` = `{INTERRUPTED, DEGRADED}`
- `ESTADOS_EXCLUIR_DENOM` = `{SWITCHED_OFF, DESCONOCIDO, UNKNOW}`
- Curva de salud: DESCONOCIDO excluido del denominador.
- `_clasificar_riesgo`: DESCONOCIDO con rxOnt > -25 → "bajo" / "bug_tau_desconocido".

**orquestador.py:**
- `tau_universo.py` desactivado.
- `perfilador_tecnicos.py` integrado en etapa 4.

**PROMPT_AGENTE_CALIDAD.md:**
- Principio #7: "DESCONOCIDO no es falla".
- Umbrales: DESCONOCIDO separado de fallas reales.
- Tabla de patrones: "armado de conectores" (técnicos de campo, no empalmadores).
- Formato crítico: decimales × 100 = porcentajes.
- Lección: TAU no expone rxOnt para ONTs sanas.

### 24-25/05/2026

**tau_universo.py** (ajustado pero desactivado):
- `PAUSA_ENTRE_ONTS`: 0.05 → 0.3
- `DELAY_REINTENTO`: 2 → 5
- Filtro MVP + filtro de `ont_excluidas`
- Argumento `--test N` para pruebas
- Switch de `consultar_rxont_cached` a `consultar_gpon_values`

---

## 4. Hallazgos del análisis de código

### ml_feature_engineering.py NO usa rxOnt de tau_lecturas

Las features de red son del PAF, no de TAU:
```python
"red_pod_actual":    pod1d
"red_caida_pod_7d":  pod1d - pod7d
"red_caida_pod_14d": pod1d - pod14d
"red_volatilidad":   std(pod1d..pod7d)
```
Pendiente: agregar `red_rx_ont` cuando TAU habilite rxOnt para ONTs sanas.

### Config.json tiene paths inconsistentes

```json
"paths": {
    "db":    "C:\\Dx_db\\pipeline.db",         // debería ser C:\Dx_pipeline\db\
    "datos": "C:\\Users\\u178516\\OneDrive..."  // debería evitar OneDrive
}
```

### Desglose por tipo de trabajo en null

`calcular_tasas_por_tipo()` busca valores exactos que no matchean la DB.
Pendiente: `SELECT clasificacion_ot, COUNT(*) FROM ot_intervenciones GROUP BY clasificacion_ot;`

### Schema de DB real difiere del README

`tau_lecturas` usa `id_ot + fecha_consulta` como clave, no `serial_number + corrida`. El perfilador se adaptó. El README necesita actualización.

---

## 5. Análisis de corridas

### Corrida 28/05/2026 — Estado del equipo con tasas en baja

**Resumen:** 12 técnicos | 2.535 OTs (+199 por reinstalaciones) | 0 alertas | 0 infraestructura

Tasas bajando — las OTs problemáticas del 13-14/05 salen de la ventana de 30 días:

| Técnico | 26/05 | 28/05 | Tendencia | Patrón |
|---|---|---|---|---|
| VERA | 66.7% | 22.2% | ⬇ se normalizó | Era muestra chica |
| BASUALDO | 33.3% | 25.9% | ⬇ bajando | Degradación post-cierre (OK día 1, falla día 7-14) |
| RAMIREZ | 25.0% | 23.1% | ⬇ leve | Falla inmediata (10% falla al día 1) |
| ALBORNOZ | 23.1% | 16.7% | ⬇ bajando | MUS801/8/4 resuelto |
| GARCIA | 8.3% | 7.7% | ⬇ leve | Monitorear |
| JUAREZ | 0% | 0% | = | Limpio |

### Corrida 27/05/2026 — Primer día limpio

0 alertas alto, 0 infraestructura. Las 4 INTERRUPTED stale se limpiaron con `actualizar_onts_resueltas`. MUS801/8/4 resuelto.

### Semana del 22/05 — Primer impacto medible

5 reclamos prevenidos. Pipeline detectó INTERRUPTED en 5 ONTs (8-14 días post-cierre), se intervino preventivamente antes del reclamo.

---

## 6. Patrones técnicos confirmados

**BASUALDO** — Conector mal armado. 100% OK al día 1, cae a 91-94% entre día 7 y 30. La conexión no aguanta en el tiempo.
Acción: acompañar en campo, revisar armado de conectores y tendido.

**RAMIREZ** — Error de procedimiento. 10% falla inmediata al día 1, las que sobreviven se mantienen al 100%.
Acción: supervisión de procedimiento de conexión/activación.

**MUS801/8/4** — Problema de infraestructura resuelto. Afectaba a BASUALDO y ALBORNOZ inflando sus tasas. Regla aplicada: 2+ técnicos en mismo port = infraestructura, no técnico.

---

## 7. Próximos pasos

### Inmediato

- [x] Excluir DESCONOCIDO de tasas de falla y curva de salud
- [x] Integrar perfilador en orquestador (etapa 4)
- [x] Primer análisis real con el agente
- [x] Corregir agente_web.py (duplicación, formato, alertas stale)
- [x] Reclasificar DESCONOCIDO con rxOnt válido como OK
- [x] Agregar limpieza de alertas stale en db_loader.py
- [x] Sumar Reinstalaciones a procesar_unificado.py
- [x] MUS801/8/4 escalado y resuelto
- [x] System prompt completo en agente_web.py
- [x] Panel de descargas en agente.html
- [ ] Presentación gerencial (01/06/2026) — prompt para Gamma.app generado

### Esta semana

- [ ] Verificar valores reales de `clasificacion_ot` en la DB (fix del desglose null)
- [ ] Supervisión en campo de BASUALDO y RAMIREZ
- [ ] Confirmar n de OTs de VERA en 30d

### Corto plazo

- [ ] Unificar paths en config.json (todo bajo `C:\Dx_pipeline\db\`)
- [ ] Actualizar README con schema real de DB
- [ ] Agregar 4ta condición a `ml_readiness`: `pct_rx_ont_en_ok >= 60%`

### Mediano plazo

- [ ] Escalar a modo masivo (5 supervisores) post-presentación
- [ ] Reactivar tau_universo.py cuando TAU habilite rxOnt para ONTs sanas
- [ ] Reentrenar ML con feature de rxOnt real (post tau_universo)

---

## 8. Arquitectura del flujo de datos

```
┌─ Etapa 1-3 ──────────────────────────────────────────────┐
│ descargar_insumos → procesar_unificado → final.xlsx      │
│   └─ Services (col D) + Reinstalaciones (col G)          │
│ completar_seriales_sf → seriales faltantes               │
│ db_loader → ot_intervenciones (pipeline.db)               │
└──────────────────────────────────────────────────────────┘
                          │
┌─ Etapa 4 ────────────────────────────────────────────────┐
│ tau_problematicas_v3.py                                   │
│   └─ estado + rxOnt de DEGRADED/INTERRUPTED/DESCONOCIDO  │
│   └─ DESCONOCIDO con rxOnt > -25 → reclasificado OK     │
│   └─ db_loader --solo-tau → tau_lecturas                 │
│   └─ actualizar_onts_resueltas → limpia alertas stale   │
│                                                           │
│ tau_universo.py — DESACTIVADO                             │
│   └─ TAU no expone rxOnt para ONTs sanas                 │
│                                                           │
│ perfilador_tecnicos.py (automático post-TAU)              │
│   └─ curva de salud, tasas, alertas tempranas            │
│   └─ DESCONOCIDO excluido de tasas (bug TAU)             │
│   └─ perfil_YYYYMMDD.json + .xlsx                        │
└──────────────────────────────────────────────────────────┘
                          │
┌─ Etapa 5-6 ──────────────────────────────────────────────┐
│ Alertas SQL → Notificaciones → Mail + WhatsApp           │
└──────────────────────────────────────────────────────────┘
                          │
┌─ Agente de Calidad ──────────────────────────────────────┐
│ Proyecto Claude (Knowledge: README + PROMPT + FTTH.MD)   │
│   └─ Recibe perfil_YYYYMMDD.json                        │
│   └─ Analiza 3 dimensiones                              │
│                                                           │
│ Agente Web (agente_web.py — localhost:5001)               │
│   └─ Lee directo de pipeline.db                          │
│   └─ System prompt completo desde PROMPT_AGENTE.md      │
│   └─ Queries corregidas: sin duplicación, sin stale      │
│   └─ Panel de descargas: perfil, informes, TAU           │
└──────────────────────────────────────────────────────────┘
```

---

## 9. Métricas de éxito (para presentación 01/06)

| Métrica | Valor actual | Objetivo |
|---|---|---|
| Reclamos prevenidos/semana | 5 (semana del 22/05) | Detectar todos + los que se escapan |
| % problemas infraestructura vs técnico | 1 port (MUS801/8/4) vs 4 alertas de técnico | Cuantificar semanalmente |
| Tiempo de detección | 8-14 días post-cierre | Reducir a <7 días |
| Falsos positivos en alertas | 0 (DESCONOCIDO corregido) | <10% |
| Tiempo manual supervisor | ~50 min automático vs 4-6h manual | Mantener |
| OTs analizadas por corrida | 2.535 (con reinstalaciones) | Escalar a ~4.000 con 5 supervisores |

---

## 10. Módulo de Acompañamiento — Diseño (29/05/2026)

### Problema que resuelve

El pipeline detecta fallas y notifica, pero no sabe qué pasó después. El acompañamiento queda en papel y no retroalimenta al sistema. Sin ese cierre, el agente no puede distinguir entre:

- **Problema de aptitud** → técnico no sabe hacerlo → responde a capacitación
- **Problema de actitud** → técnico sabe pero no quiere → no responde a ninguna intervención técnica

### Dos flujos de origen

**Flujo A — Reiterados con OT** (Excel de calidad, tabla dinámica)
- Tiene codcaso, DNI, técnico — estructurado y recuperable automáticamente
- Falta: qué hizo el supervisor y cómo resultó

**Flujo B — Detectados por el pipeline** (sin OT asociada)
- ONTs degradadas detectadas antes de que generen reclamo
- Identificadas solo por serial_number
- Son el valor real del sistema — hoy no tienen registro en ningún lado

### Schema acordado — tabla `intervenciones_supervisor`

```sql
CREATE TABLE intervenciones_supervisor (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    tecnico         TEXT,
    supervisor      TEXT,
    fecha           TEXT,           -- fecha del acompañamiento (YYYY-MM-DD)
    tipo            TEXT,           -- acompañamiento | capacitacion | llamado | observacion
    motivo          TEXT,           -- qué disparó la intervención (texto libre)
    codcasos_ref    TEXT,           -- JSON array de OTs relacionadas (Flujo A), null si Flujo B
    serial_ref      TEXT,           -- serial de la ONT (Flujo B), null si Flujo A
    corrida_ref     TEXT,           -- corrida TAU de referencia (para medir delta antes/después)
    resultado_obs   TEXT,           -- lo que se observó en campo (texto libre)
    calificacion    INTEGER,        -- 1 a 5: 1=no quiso mejorar, 5=absorbió y aplicó
    registrado_por  TEXT,           -- supervisor que registra
    fecha_registro  TEXT            -- timestamp de inserción
);
```

### Lógica de aprendizaje automático

Después de cada acompañamiento registrado, el perfilador mide en corridas posteriores:
- Estado de la ONT (serial_ref) a T+14d y T+30d
- Tasa de falla del técnico en los 30 días post-intervención vs los 30 días previos

Cruza eso con la `calificacion` del supervisor para detectar:

| Calificación | Delta tasa de falla | Interpretación |
|---|---|---|
| 4-5 | Baja en 30d | Problema de **aptitud** → respondió bien |
| 1-2 | Igual o sube | Problema de **actitud** → no responde a intervención |
| 3 | Baja lento | En proceso, necesita más tiempo |
| 1-2 | Baja en 30d | Mejoró pese a evaluación baja → revisar calificación |

Con ~20+ registros el agente puede:
1. Predecir si un técnico va a responder a la intervención antes de hacerla
2. Separar definitivamente aptitud de actitud con evidencia objetiva
3. Recomendar tipo de intervención según historial del técnico

### Datos del papel existente

Federico tiene registros en papel con: fecha + nombre del técnico + descripción de lo que se hizo. Se cargan como seed inicial via pantalla de carga en `agente_web.py`. La calificación 1-5 se asigna retrospectivamente según la descripción.

### Pantalla de carga (agente_web.py — localhost:5001)

Nuevo endpoint y UI a desarrollar:
- Técnico (dropdown desde `tecnicos_contactos`)
- Tipo de intervención (dropdown: acompañamiento / capacitación / llamado / observación)
- Fecha del acompañamiento (date picker)
- OTs relacionadas (texto libre, opcional — Flujo A)
- Serial ONT (texto libre, opcional — Flujo B)
- Descripción (textarea)
- Calificación 1-5 con etiqueta descriptiva
- Guardar → INSERT en `intervenciones_supervisor`

Tiempo objetivo: 30 segundos por registro.

### Tareas de implementación

- [ ] Crear tabla `intervenciones_supervisor` en `db_init.py`
- [ ] Agregar endpoint `POST /api/intervenciones` en `agente_web.py`
- [ ] Agregar pantalla de carga en `agente.html`
- [ ] Cargar registros históricos del papel como seed
- [ ] Agregar función `medir_impacto_intervencion()` en `perfilador_tecnicos.py`
- [ ] El agente incorpora historial de intervenciones en el análisis de cada técnico
