# Guía de Configuración — Formulario de Acompañamiento FTTH

**Pipeline de Calidad FTTH — Telecom Argentina, Región Tucumán**
**Autor:** Federico Gramajo (u178516)
**Fecha:** Mayo 2026

---

## 1. Crear el formulario en Microsoft Forms

1. Ir a [https://forms.office.com](https://forms.office.com)
2. Click en **"Nuevo formulario"**
3. Título: **"Registro de Acompañamiento Técnico FTTH"**
4. Descripción: *"Registro de intervenciones de supervisión sobre técnicos FTTH. Completar después de cada acompañamiento, capacitación o llamado."*

---

## 2. Campos del formulario (en este orden exacto)

### Campo 1 — Supervisor
- **Tipo:** Opción (Choice)
- **Pregunta:** "Supervisor que registra"
- **Opciones:**
  - Federico Gramajo
  - Claudio Maciel Medina
  - Lucas Ezequiel Femenias
  - Amado Horacio Silva
  - María Cecilia Diaz Falcao
- **Obligatorio:** ✅ Sí

### Campo 2 — Técnico
- **Tipo:** Opción (Choice)
- **Pregunta:** "Técnico intervenido"
- **Opciones:** (lista completa de técnicos del MVP + los de otros supervisores)
  - ALBORNOZ
  - ARCE
  - BASUALDO
  - GARCIA
  - GONZALEZ
  - IBAÑEZ
  - JUAREZ
  - MUS
  - PALMERI
  - RAMIREZ
  - VERA
  - VILLAGRA
  - *(agregar los de otros supervisores cuando se escale)*
- **Obligatorio:** ✅ Sí
- **Nota:** Activar "Agregar opción 'Otro'" por si falta algún técnico

### Campo 3 — Fecha del acompañamiento
- **Tipo:** Fecha (Date)
- **Pregunta:** "Fecha del acompañamiento"
- **Obligatorio:** ✅ Sí

### Campo 4 — Tipo de intervención
- **Tipo:** Opción (Choice)
- **Pregunta:** "Tipo de intervención"
- **Opciones:**
  - Acompañamiento en campo
  - Capacitación
  - Llamado telefónico
  - Observación sin intervención
- **Obligatorio:** ✅ Sí

### Campo 5 — ¿Tiene OT asociada?
- **Tipo:** Opción (Choice)
- **Pregunta:** "¿La intervención tiene OT asociada?"
- **Opciones:**
  - Sí (reiterado con OT)
  - No (detectado por pipeline / preventivo)
- **Obligatorio:** ✅ Sí
- **Nota:** Este campo bifurca el Flujo A vs Flujo B

### Campo 6a — Número de OT (Flujo A)
- **Tipo:** Texto (Text)
- **Pregunta:** "Número/s de OT o codcaso (separados por coma si son varios)"
- **Obligatorio:** ❌ No
- **Configurar ramificación:** Solo aparece si Campo 5 = "Sí (reiterado con OT)"
- **Texto de ayuda:** *"Ej: 12345678, 12345679"*

### Campo 6b — Serial ONT (Flujo B)
- **Tipo:** Texto (Text)
- **Pregunta:** "Serial de la ONT"
- **Obligatorio:** ❌ No
- **Configurar ramificación:** Solo aparece si Campo 5 = "No (detectado por pipeline / preventivo)"
- **Texto de ayuda:** *"Serial de 12 caracteres alfanuméricos"*

### Campo 7 — ¿Qué se trabajó?
- **Tipo:** Opción (Choice) — **Activar "Respuestas múltiples"**
- **Pregunta:** "¿Qué aspectos se trabajaron?"
- **Opciones:**
  - Armado de conectores / pulido
  - Tendido de fibra / radio de curvatura
  - Procedimiento de conexión y activación
  - Uso de herramienta (clivadora, pulidora)
  - Actitud y disposición al trabajo
  - Cobertura de ONT / Ubicación
  - Identificación de falla en red (splitter, port)
  - Otro
- **Obligatorio:** ✅ Sí

### Campo 8 — Observación adicional
- **Tipo:** Texto largo (Long text)
- **Pregunta:** "Observación adicional (opcional)"
- **Obligatorio:** ❌ No
- **Texto de ayuda:** *"Contexto extra que no entra en las categorías anteriores"*

### Campo 9 — Calificación
- **Tipo:** Clasificación (Rating) — escala de 1 a 5
- **Pregunta:** "Evaluación del técnico en la intervención"
- **Escala:** 1 a 5
- **Obligatorio:** ✅ Sí
- **Nota:** Forms no permite etiquetas por nivel en Rating. Agregar en la descripción de la pregunta:
  > *1 = No mostró disposición a mejorar*
  > *2 = Mejoría mínima, resistencia alta*
  > *3 = Receptivo pero sin cambio claro aún*
  > *4 = Absorbió y aplicó con seguimiento*
  > *5 = Cambio inmediato y sostenido*

---

## 3. Configurar ramificación (branching)

1. Click en **"..."** (menú del formulario) → **"Ramificación"**
2. En **Campo 5** ("¿Tiene OT asociada?"):
   - Si responde **"Sí (reiterado con OT)"** → ir a **Campo 6a** (Número de OT)
   - Si responde **"No (detectado por pipeline)"** → ir a **Campo 6b** (Serial ONT)
3. Tanto Campo 6a como Campo 6b → ir a **Campo 7** (¿Qué se trabajó?)

---

## 4. Vincular respuestas a Excel

1. En el formulario, click en **"Respuestas"** (pestaña superior)
2. Click en **"Abrir en Excel"** → esto crea un archivo `.xlsx` en OneDrive
3. **Importante:** anotar la ruta exacta del archivo. Será algo como:
   ```
   C:\Users\u178516\OneDrive - Telecom\Documents\Registro de Acompañamiento Técnico FTTH.xlsx
   ```
4. Esa ruta se configura en `config.json` del pipeline:
   ```json
   "acompañamiento": {
       "forms_excel": "C:\\Users\\u178516\\OneDrive - Telecom\\Documents\\Registro de Acompañamiento Técnico FTTH.xlsx"
   }
   ```

---

## 5. Columnas del Excel generado por Forms

Forms genera automáticamente estas columnas (en este orden):

| Columna | Contenido | Ejemplo |
|---|---|---|
| A | ID (autoincremental) | 1 |
| B | Hora de inicio | 2026-05-29T14:30:00 |
| C | Hora de finalización | 2026-05-29T14:31:15 |
| D | Correo electrónico | FGramajo@teco.com.ar |
| E | Nombre | Federico Gramajo |
| F | Supervisor que registra | Federico Gramajo |
| G | Técnico intervenido | BASUALDO |
| H | Fecha del acompañamiento | 2026-05-20 |
| I | Tipo de intervención | Acompañamiento en campo |
| J | ¿Tiene OT asociada? | Sí (reiterado con OT) |
| K | Número/s de OT | 12345678, 12345679 |
| L | Serial de la ONT | *(vacío si Flujo A)* |
| M | ¿Qué aspectos se trabajaron? | Armado de conectores / pulido;Tendido de fibra / radio de curvatura |
| N | Observación adicional | Conector mal clivado en 3 de 5 empalmes |
| O | Evaluación del técnico | 4 |

**Nota:** Las respuestas múltiples del Campo 7 vienen separadas por punto y coma (`;`).

---

## 6. Compartir el formulario

1. Click en **"Compartir"** (botón superior derecho)
2. Elegir **"Cualquier persona con el vínculo puede responder"**
3. Copiar el link
4. Guardarlo en favoritos del celular de cada supervisor
5. Opción: crear un acceso directo en la pantalla de inicio del celular

---

## 7. Verificación post-configuración

Antes de usar en producción:

- [ ] Completar 2-3 respuestas de prueba (una Flujo A, una Flujo B)
- [ ] Verificar que el Excel en OneDrive se actualiza
- [ ] Verificar que la ramificación funciona (Flujo A muestra OT, Flujo B muestra Serial)
- [ ] Verificar que las respuestas múltiples del Campo 7 llegan separadas por `;`
- [ ] Verificar que la calificación llega como número (1-5)
- [ ] Correr `cargar_acompañamientos.py --test` para validar lectura del Excel
- [ ] Borrar las respuestas de prueba del Excel

---

## 8. Operación diaria

1. Supervisor hace acompañamiento en la calle
2. Abre el link del formulario desde el celular
3. Completa los campos (~30 segundos)
4. El pipeline carga las respuestas nuevas a `pipeline.db` automáticamente al correr `cargar_acompañamientos.py`
5. El perfilador mide el impacto en corridas posteriores (T+14d, T+30d)
6. El agente de calidad incorpora el historial de intervenciones en el análisis de cada técnico
