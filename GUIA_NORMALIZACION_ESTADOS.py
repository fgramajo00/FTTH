# Guía de integración — Normalización de estados TAU
# ════════════════════════════════════════════════════
# Fecha: 29/05/2026
# Objetivo: que TODOS los scripts trabajen con estados limpios
#
# Fuente de verdad: normalizar_estados.py
# Umbrales: rx >= -24.5 → OK | -24.5 a -30 → REDUCED_ROBUSTNESS | < -30 → INTERRUPTED
# ════════════════════════════════════════════════════


# ═══════════════════════════════════════════════════════════════════
# PASO 0 — Correr migración one-time
# ═══════════════════════════════════════════════════════════════════
#
# Esto arregla todos los registros existentes en tau_lecturas:
#
#   cd C:\Dx_pipeline
#   python normalizar_estados.py
#
# Idempotente — se puede correr N veces sin problemas.
# Va a reclasificar los ~89 DESCONOCIDO y ~19 UNKNOW existentes.


# ═══════════════════════════════════════════════════════════════════
# PASO 1 — db_loader.py
# ═══════════════════════════════════════════════════════════════════
#
# Este es el punto crítico: normalizar AL MOMENTO DE ESCRIBIR a tau_lecturas.
#
# 1. Agregar al inicio del archivo:
#
#     from normalizar_estados import normalizar_tau_lecturas
#
# 2. Buscar la función que carga lecturas TAU (probablemente se llama
#    algo como cargar_lecturas_tau() o similar).
#    DESPUÉS de hacer el INSERT a tau_lecturas, agregar:
#
#     resultado = normalizar_tau_lecturas(conn=conn)
#     log.info(f"✅ Estados normalizados: {resultado['total_modificados']} registros")
#
# Esto se ejecuta dentro de la misma transacción y conexión.
# El perfilador y el agente van a leer datos ya limpios.


# ═══════════════════════════════════════════════════════════════════
# PASO 2 — tau_problematicas_v3.py
# ═══════════════════════════════════════════════════════════════════
#
# La fase RESCATE actualmente reclasifica DESCONOCIDO con rx > -25 como OK.
# Cambios:
#
# 1. Actualizar el umbral de -25 a -24.5:
#    Buscar la línea que dice algo como:
#      if rx_ont > -25:    # o rxOnt > -25
#    Cambiar a:
#      if rx_ont >= -24.5:
#
# 2. Agregar reclasificación a REDUCED_ROBUSTNESS:
#    Actualmente solo va a OK. Debería cubrir los 3 rangos:
#
#      if rx_ont >= -24.5:
#          estado = "OK"
#      elif rx_ont >= -30:
#          estado = "REDUCED_ROBUSTNESS"
#      else:
#          estado = "INTERRUPTED"
#
# 3. Cubrir UNKNOW además de DESCONOCIDO (si no lo hace ya):
#    Buscar el filtro de estados en la fase RESCATE.
#    Asegurar que incluya tanto DESCONOCIDO como UNKNOW.
#
# Con estos cambios, tau_problematicas_v3.py y normalizar_estados.py
# usan la misma lógica. Si alguno no corre, el otro lo cubre.


# ═══════════════════════════════════════════════════════════════════
# PASO 3 — agente_web.py (queries SQL)
# ═══════════════════════════════════════════════════════════════════
#
# Las queries del agente web ya no necesitan excluir DESCONOCIDO/UNKNOW
# de forma especial — los datos en la DB van a estar normalizados.
#
# Buscar todas las ocurrencias de:
#   estado_servicio IN ('INTERRUPTED','DEGRADED','DESCONOCIDO','UNKNOW')
# Reemplazar por:
#   estado_servicio IN ('INTERRUPTED','DEGRADED','REDUCED_ROBUSTNESS')
#
# Y buscar cualquier exclusión tipo:
#   AND estado_servicio NOT IN ('DESCONOCIDO','UNKNOW')
# Eliminarla — ya no es necesaria.
#
# También actualizar las queries que filtran alertas para incluir
# REDUCED_ROBUSTNESS como señal de degradación.


# ═══════════════════════════════════════════════════════════════════
# PASO 4 — perfilador_tecnicos.py
# ═══════════════════════════════════════════════════════════════════
#
# El perfilador ya tiene la reclasificación integrada como fallback.
# Con la DB normalizada desde db_loader, la reclasificación del
# perfilador va a encontrar 0 registros para reclasificar (el log
# va a decir "Reclasificados por rx_ont: 0").
#
# No hay que tocar nada — funciona como safety net.


# ═══════════════════════════════════════════════════════════════════
# PASO 5 — generar_informe.py / notificar_desfasados.py
# ═══════════════════════════════════════════════════════════════════
#
# Estos scripts leen de tau_lecturas y generan reportes/mails.
# Con la DB normalizada, los informes van a mostrar estados correctos
# automáticamente. No debería ser necesario tocar código.
#
# Verificar que no tengan lógica hardcodeada tipo:
#   if estado == 'DESCONOCIDO': contar_como_problema()
# Si la tienen, eliminarla.


# ═══════════════════════════════════════════════════════════════════
# PASO 6 — orquestador.py
# ═══════════════════════════════════════════════════════════════════
#
# Opción A (recomendada): que db_loader.py llame a normalizar_tau_lecturas()
#                         internamente (Paso 1). Nada que tocar en orquestador.
#
# Opción B (si no querés tocar db_loader): agregar una llamada explícita
#          después de la etapa 4 (TAU):
#
#     from normalizar_estados import normalizar_tau_lecturas
#     resultado = normalizar_tau_lecturas()
#     log.info(f"✅ Estados TAU normalizados: {resultado['total_modificados']}")
#
# Opción A es mejor porque normaliza en el mismo momento que se escribe.


# ═══════════════════════════════════════════════════════════════════
# RESUMEN — Orden de ejecución
# ═══════════════════════════════════════════════════════════════════
#
# 1. Copiar normalizar_estados.py a C:\Dx_pipeline\
# 2. Correr: python normalizar_estados.py  (migración one-time)
# 3. Editar db_loader.py (Paso 1)
# 4. Editar tau_problematicas_v3.py (Paso 2)
# 5. Editar agente_web.py (Paso 3)
# 6. Verificar generar_informe.py / notificar_desfasados.py (Paso 5)
# 7. Correr el pipeline completo y verificar que el log del perfilador
#    diga "Reclasificados por rx_ont: 0" (= la DB ya viene limpia)
#
# Tiempo estimado: 30-45 minutos de edición + 1 corrida de verificación.


# ═══════════════════════════════════════════════════════════════════
# MODELO FINAL DE ESTADOS
# ═══════════════════════════════════════════════════════════════════
#
# ┌──────────────────────┬──────────────────────┬──────────────────┐
# │ Estado en DB         │ Significado          │ Tasa de falla    │
# ├──────────────────────┼──────────────────────┼──────────────────┤
# │ OK                   │ Sano (incl. Nokia)   │ Denominador      │
# │ INTERRUPTED          │ LOSi, corte brusco   │ Numerador        │
# │ DEGRADED             │ BIP > 100 downstream │ Numerador        │
# │ REDUCED_ROBUSTNESS   │ rx < -24.5, BIP < 100│ Alerta temprana  │
# │ SWITCHED_OFF         │ Dying Gasp           │ Excluido         │
# │ DESCONOCIDO/UNKNOW   │ Sin rx_ont, indeter. │ Excluido         │
# └──────────────────────┴──────────────────────┴──────────────────┘
