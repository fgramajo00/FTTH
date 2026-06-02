import sqlite3
conn = sqlite3.connect(r'C:\Dx_db\pipeline.db')
rows = conn.execute('SELECT supervisor, ot_totales, ot_ok, ot_interrumpidas FROM tau_corrida_resumen ORDER BY id').fetchall()
for r in rows: print(r)
conn.close()
