# Instructivo: Crear el Agente de Calidad FTTH en Claude

Guía paso a paso para armar el proyecto en claude.ai.
Tiempo estimado: 10 minutos.

\---

## Requisito

Cuenta Claude Pro ($20/mes). Los proyectos no están disponibles en el plan gratuito.

\---

## Paso 1 — Crear el proyecto

1. Abrí claude.ai
2. En el panel izquierdo, hacé click en **Projects** (icono de carpeta)
3. Click en **+ New project**
4. Nombre: `Calidad FTTH Tucumán`
5. Descripción (opcional): `Agente de inteligencia de calidad técnica FTTH — MVP supervisor Gramajo`

\---

## Paso 2 — Configurar las instrucciones del proyecto

Las instrucciones del proyecto son el "system prompt" que Claude lee al inicio de cada conversación dentro del proyecto.

1. Dentro del proyecto recién creado, buscá **Set project instructions** (o el ícono de engranaje / lápiz a la derecha)
2. Copiá **todo el contenido** del archivo `PROMPT\\\\\\\_AGENTE\\\\\\\_CALIDAD.md` — desde `## SYSTEM PROMPT — INICIO` hasta `## SYSTEM PROMPT — FIN`
3. Pegalo en el campo de instrucciones
4. Guardá

**Importante:** no incluyas las líneas de metadata del principio del archivo (el título y la nota sobre cómo usarlo). Arrancá directamente desde `Sos un agente de inteligencia de calidad técnica FTTH...`

\---

## Paso 3 — Subir el Knowledge (base de conocimiento)

El Knowledge son archivos que Claude puede consultar en todas las conversaciones del proyecto. Acá va la documentación técnica.

1. En el panel derecho del proyecto, buscá **Project knowledge** → **Add content**
2. Subí el archivo `README.md`
3. Verificá que aparezca listado en el Knowledge

Con eso el agente tiene acceso a la arquitectura completa del pipeline, los schemas SQL de todas las tablas, las rutas, la configuración y el historial de bugs.

\---

## Paso 4 — Verificar que funciona

1. Dentro del proyecto, abrí una nueva conversación (click en **New chat**)
2. Escribí: `Arrancamos`
3. El agente debería responder según la sección "Primera acción" del prompt:

   * Confirmar la misión en una línea
   * Verificar que tiene el README
   * Preguntar si tenés datos de una corrida para analizar o si primero hay que construir el perfilador

Si en cambio responde de forma genérica o pregunta de qué se trata el proyecto, las instrucciones no se cargaron bien. Revisá el paso 2.

\---

## Paso 5 — Uso diario (Fase 2)

Una vez que el `perfilador\\\\\\\_tecnicos.py` esté generando output, el flujo diario es:

1. Correr el pipeline como siempre (el perfilador corre automático en la etapa 4.5)
2. El perfilador exporta un archivo con los datos procesados (JSON o Excel)
3. Abrir una conversación nueva dentro del proyecto `Calidad FTTH Tucumán`
4. Adjuntar el archivo del perfilador
5. Escribir: `Corrida del \\\\\\\[fecha]. Analizá.`
6. El agente entrega el análisis: alertas tempranas, técnicos con anomalía, infraestructura, resumen ejecutivo

Para preguntas de seguimiento dentro de la misma corrida, seguí en la misma conversación. Para la corrida del día siguiente, abrí una conversación nueva (así el contexto no se mezcla).

\---

## Estructura final del proyecto

```
Proyecto: Calidad FTTH Tucumán
│
├── Instrucciones del proyecto
│   └── (contenido de PROMPT\\\\\\\_AGENTE\\\\\\\_CALIDAD.md)
│
├── Knowledge
│   └── README.md
│
└── Conversaciones
    ├── Corrida 21/05 — análisis
    ├── Corrida 22/05 — análisis
    ├── Construcción del perfilador
    └── ...
```

\---

## Tips

**Modelo:** Claude selecciona automáticamente el modelo más capaz disponible para el proyecto. No necesitás configurar nada.

**Cada conversación nueva arranca con contexto.** No tenés que volver a explicar el proyecto — las instrucciones y el Knowledge se cargan solos. Solo adjuntá los datos y pedí el análisis.

**Si la conversación se hace larga** (mucho ida y vuelta sobre un técnico específico o un problema de red), pedile al agente que genere un checkpoint. Eso te da un resumen que podés copiar a la próxima conversación si necesitás retomar.

**Actualizar el Knowledge.** Si cambiás schemas o agregás tablas al pipeline, actualizá el README.md en el Knowledge del proyecto (borrá el viejo y subí el nuevo). Las instrucciones del proyecto solo las tocás si cambia la misión o las dimensiones de análisis.

**No mezclar temas.** El proyecto es exclusivamente para el análisis de calidad. Si necesitás ayuda con otros scripts del pipeline (procesar\_unificado, descargar\_insumos, etc.), usá una conversación fuera del proyecto o en otro proyecto.

\---

## Siguiente paso

Con el proyecto creado, lo que sigue es construir `perfilador\\\\\\\_tecnicos.py` dentro de este mismo proyecto — el agente tiene todo el contexto para diseñarlo y escribirlo.

