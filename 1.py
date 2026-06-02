
import sqlite3
c = sqlite3.connect(r'C:\Dx_db\pipeline.db')

print('=== Q1 — Fallas por OLT/slot/port ===')
try:
    r = c.execute('''
        SELECT tl.olt, tl.slot, tl.port, COUNT(*) as fallas
        FROM ot_intervenciones oi
        JOIN tau_lecturas tl ON oi.serial_number = tl.serial_number
        WHERE oi.tecnico LIKE \"%RAMIREZ%\"
          AND oi.supervisor = \"FEDERICO GRAMAJO\"
          AND oi.fecha_cierre >= DATE(\"now\", \"-30 days\")
          AND tl.estado_servicio IN (\"INTERRUPTED\",\"DEGRADED\",\"DESCONOCIDO\",\"UNKNOW\")
          AND tl.fecha_consulta = (SELECT MAX(t2.fecha_consulta) FROM tau_lecturas t2 WHERE t2.serial_number = tl.serial_number)
        GROUP BY tl.olt, tl.slot, tl.port ORDER BY fallas DESC
    ''').fetchall()
    [print(x) for x in r] if r else print('Sin resultados')
except Exception as e:
    print('ERROR:', e)

print()
print('=== Q2 — OTs fallidas con dias hasta falla ===')
try:
    r = c.execute('''
        SELECT oi.serial_number, oi.fecha_cierre, tl.olt, tl.slot, tl.port,
               tl.estado_servicio, tl.rx_ont,
               CAST(JULIANDAY(tl.fecha_consulta) - JULIANDAY(oi.fecha_cierre) AS INTEGER) as dias
        FROM ot_intervenciones oi
        JOIN tau_lecturas tl ON oi.serial_number = tl.serial_number
        WHERE oi.tecnico LIKE \"%RAMIREZ%\"
          AND oi.supervisor = \"FEDERICO GRAMAJO\"
          AND oi.fecha_cierre >= DATE(\"now\", \"-30 days\")
          AND tl.estado_servicio IN (\"INTERRUPTED\",\"DEGRADED\",\"DESCONOCIDO\",\"UNKNOW\")
          AND tl.fecha_consulta = (SELECT MAX(t2.fecha_consulta) FROM tau_lecturas t2 WHERE t2.serial_number = tl.serial_number)
        ORDER BY dias ASC
    ''').fetchall()
    [print(x) for x in r] if r else print('Sin resultados')
except Exception as e:
    print('ERROR:', e)

print()
print('=== Q3 — Volumen por clasificacion ===')
try:
    r = c.execute('''
        SELECT COALESCE(clasificacion_ot, \"Sin clasificar\"), COUNT(*)
        FROM ot_intervenciones
        WHERE tecnico LIKE \"%RAMIREZ%\"
          AND supervisor = \"FEDERICO GRAMAJO\"
          AND fecha_cierre >= DATE(\"now\", \"-30 days\")
        GROUP BY clasificacion_ot ORDER BY COUNT(*) DESC
    ''').fetchall()
    [print(x) for x in r] if r else print('Sin resultados')
except Exception as e:
    print('ERROR:', e)

print()
print('=== Q4 — Otros tecnicos en mismos ports ===')
try:
    r = c.execute('''
        SELECT tl.olt, tl.slot, tl.port,
               COUNT(DISTINCT oi.tecnico) as tecnicos_distintos,
               GROUP_CONCAT(DISTINCT oi.tecnico) as tecnicos,
               COUNT(*) as fallas_totales
        FROM ot_intervenciones oi
        JOIN tau_lecturas tl ON oi.serial_number = tl.serial_number
        WHERE oi.supervisor = \"FEDERICO GRAMAJO\"
          AND oi.fecha_cierre >= DATE(\"now\", \"-30 days\")
          AND tl.estado_servicio IN (\"INTERRUPTED\",\"DEGRADED\",\"DESCONOCIDO\",\"UNKNOW\")
          AND tl.fecha_consulta = (SELECT MAX(t2.fecha_consulta) FROM tau_lecturas t2 WHERE t2.serial_number = tl.serial_number)
          AND (tl.olt || \"|\" || tl.slot || \"|\" || tl.port) IN (
              SELECT tl2.olt || \"|\" || tl2.slot || \"|\" || tl2.port
              FROM ot_intervenciones oi2
              JOIN tau_lecturas tl2 ON oi2.serial_number = tl2.serial_number
              WHERE oi2.tecnico LIKE \"%RAMIREZ%\"
                AND oi2.supervisor = \"FEDERICO GRAMAJO\"
                AND oi2.fecha_cierre >= DATE(\"now\", \"-30 days\")
                AND tl2.estado_servicio IN (\"INTERRUPTED\",\"DEGRADED\",\"DESCONOCIDO\",\"UNKNOW\")
                AND tl2.fecha_consulta = (SELECT MAX(t3.fecha_consulta) FROM tau_lecturas t3 WHERE t3.serial_number = tl2.serial_number)
          )
        GROUP BY tl.olt, tl.slot, tl.port
        ORDER BY tecnicos_distintos DESC, fallas_totales DESC
    ''').fetchall()
    [print(x) for x in r] if r else print('Sin resultados')
except Exception as e:
    print('ERROR:', e)
