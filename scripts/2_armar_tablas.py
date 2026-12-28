import os
import json
import sqlite3

DB_PATH = "data/m365.db"
SQL_PATH = "scripts/2_consultas.sql"
OUT_JSON = "data/m365_data.json"


def consultar_filas(conn: sqlite3.Connection, query: str) -> list:
    cur = conn.execute(query)
    columnas = [col[0] for col in cur.description]
    return [dict(zip(columnas, fila)) for fila in cur.fetchall()]


def main():
    if not os.path.exists(DB_PATH):
        raise FileNotFoundError(f"No existe {DB_PATH}. Ejecuta primero scripts/1_extraer_api.py")

    with open(SQL_PATH, "r", encoding="utf-8") as f_sql:
        script_sql = f_sql.read()

    with sqlite3.connect(DB_PATH) as conn:
        conn.executescript(script_sql)

        meta_rows = consultar_filas(conn, "SELECT clave, valor FROM meta_sync")
        meta = {r["clave"]: r["valor"] for r in meta_rows}

        kpis_lista = consultar_filas(conn, "SELECT * FROM vw_kpis_directorio")
        kpis = kpis_lista[0] if kpis_lista else {}

        salida = {
            "ultima_actualizacion_col": meta.get("ultima_actualizacion_col", "Sincronizado"),
            "mes_actual_clave": meta.get("mes_actual_clave", ""),
            "kpis_directorio": kpis,
            "cuentas_mca": consultar_filas(conn, "SELECT * FROM vw_cuentas_mca"),
            "historial_pagos": consultar_filas(conn, "SELECT * FROM vw_historial_pagos"),
            "historial_mensual": consultar_filas(conn, "SELECT * FROM vw_historial_mensual"),
            "proximos_cortes": consultar_filas(conn, "SELECT * FROM vw_proximos_cortes"),
            "licencias": consultar_filas(conn, "SELECT * FROM vw_licencias_consola"),
            "departamentos": consultar_filas(conn, "SELECT * FROM vw_departamentos"),
            "usuarios": consultar_filas(conn, "SELECT * FROM vw_usuarios"),
        }

    with open(OUT_JSON, "w", encoding="utf-8") as out:
        json.dump(salida, out, ensure_ascii=False, indent=2)

    print(f"Paso 2 completado: Tablas SQL exportadas en {OUT_JSON}")


if __name__ == "__main__":
    main()
