import os
import json
from datetime import datetime, timedelta, timezone
import requests

TENANT_ID = os.environ["M365_TENANT_ID"]
CLIENT_ID = os.environ["M365_CLIENT_ID"]
CLIENT_SECRET = os.environ["M365_CLIENT_SECRET"]

TZ_COLOMBIA = timezone(timedelta(hours=-5))

MESES_ES = [
    "Ene", "Feb", "Mar", "Abr", "May", "Jun",
    "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"
]


def formatear_mes_es(ym: str) -> str:
    try:
        anio, mes = ym.split("-")
        return f"{MESES_ES[int(mes) - 1]} {anio}"
    except Exception:
        return ym


def sumar_meses(anio: int, mes: int, delta: int) -> str:
    total = (anio * 12 + (mes - 1)) + delta
    nuevo_anio = total // 12
    nuevo_mes = (total % 12) + 1
    return f"{nuevo_anio:04d}-{nuevo_mes:02d}"


def limpiar_billing_id(raw_id: str) -> str:
    limpio = raw_id.strip().rstrip("/")
    if "/billingAccounts/" in limpio:
        limpio = limpio.split("/billingAccounts/")[-1].split("/")[0]
    return limpio


def obtener_lista_cuentas_facturacion() -> list:
    brutos = [
        os.environ.get("M365_BILLING_ACCOUNT_ID", ""),
        os.environ.get("M365_BILLING_ACCOUNT_ID_2", ""),
    ]
    cuentas = []
    for bloque in brutos:
        for parte in bloque.split(","):
            cid = limpiar_billing_id(parte)
            if cid and cid not in cuentas:
                cuentas.append(cid)
    return cuentas


def obtener_token(scope: str) -> str:
    url = f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/token"
    payload = {
        "client_id": CLIENT_ID,
        "client_secret": CLIENT_SECRET,
        "scope": scope,
        "grant_type": "client_credentials",
    }
    resp = requests.post(url, data=payload, timeout=30)
    resp.raise_for_status()
    return resp.json()["access_token"]


def graph_get_all(endpoint: str, token: str) -> list:
    headers = {"Authorization": f"Bearer {token}"}
    resultados = []
    url = endpoint
    while url:
        resp = requests.get(url, headers=headers, timeout=30)
        resp.raise_for_status()
        data = resp.json()
        resultados.extend(data.get("value", []))
        url = data.get("@odata.nextLink")
    return resultados


def traducir_estado_factura(status: str) -> str:
    mapa = {
        "Paid": "Pagada",
        "Due": "Pendiente de pago",
        "PastDue": "Vencida",
        "Void": "Anulada",
    }
    return mapa.get(status, status or "Emitida")


def descargar_facturas_cuenta_mca(billing_id: str, headers: dict, hoy_date) -> list:
    """Consulta los últimos ~6 meses en dos ventanas de 95 días para evitar límites de rango."""
    ventanas = [
        (hoy_date - timedelta(days=95), hoy_date),
        (hoy_date - timedelta(days=190), hoy_date - timedelta(days=95)),
    ]
    por_nombre = {}

    for inicio, fin in ventanas:
        url = (
            f"https://management.azure.com/providers/Microsoft.Billing/"
            f"billingAccounts/{billing_id}/invoices"
            f"?api-version=2024-04-01&periodStartDate={inicio}&periodEndDate={fin}"
        )
        resp = requests.get(url, headers=headers, timeout=30)
        if resp.status_code == 400 and not por_nombre:
            url_fallback = (
                f"https://management.azure.com/providers/Microsoft.Billing/"
                f"billingAccounts/{billing_id}/invoices?api-version=2024-04-01"
            )
            resp = requests.get(url_fallback, headers=headers, timeout=30)
            if resp.status_code in (401, 403):
                resp.raise_for_status()
            resp.raise_for_status()
            for item in resp.json().get("value", []):
                por_nombre[item.get("name")] = item
            break

        if resp.status_code in (401, 403):
            raise PermissionError(
                f"Permiso denegado ({resp.status_code}). Verifica el rol 'Lector de cuenta de facturación' en IAM."
            )

        resp.raise_for_status()
        for item in resp.json().get("value", []):
            por_nombre[item.get("name")] = item

    return list(por_nombre.values())


def construir_analitica_facturacion(
    config: dict,
    costo_comprado_total: float,
    ahora_col: datetime,
) -> dict:
    cuentas_ids = obtener_lista_cuentas_facturacion()
    mes_actual_clave = ahora_col.strftime("%Y-%m")
    anio_act = ahora_col.year
    mes_act = ahora_col.month

    todas_facturas = []
    avisos_api = []

    if cuentas_ids:
        try:
            arm_token = obtener_token("https://management.azure.com/.default")
        except Exception as exc:
            arm_token = None
            avisos_api.append(f"No se pudo obtener token ARM para facturación: {exc}")

        if arm_token:
            headers = {"Authorization": f"Bearer {arm_token}"}
            hoy_utc = datetime.now(timezone.utc).date()

            for idx, billing_id in enumerate(cuentas_ids, start=1):
                etiqueta_cuenta = f"Cuenta MCA #{idx}"
                try:
                    items = descargar_facturas_cuenta_mca(billing_id, headers, hoy_utc)
                except Exception as exc:
                    msg = f"{etiqueta_cuenta}: {exc}"
                    print(f"[Aviso Facturación] {msg}")
                    avisos_api.append(msg)
                    continue

                for inv in items:
                    props = inv.get("properties", {})
                    if props.get("status") == "Void" or props.get("invoiceType") == "CreditNote":
                        continue

                    fecha_str = (props.get("invoiceDate") or "")[:10]
                    if len(fecha_str) < 7:
                        continue

                    mes_clave = fecha_str[:7]
                    try:
                        dia_corte = int(fecha_str[8:10])
                    except Exception:
                        dia_corte = 1

                    sub_obj = props.get("subTotal") or props.get("billedAmount") or props.get("totalAmount") or {}
                    tax_obj = props.get("taxAmount") or {}
                    tot_obj = props.get("totalAmount") or props.get("billedAmount") or sub_obj

                    subtotal_bruto = round(float(sub_obj.get("value", 0.0)), 2)
                    impuestos_val = round(float(tax_obj.get("value", 0.0)), 2)
                    total_neto = round(float(tot_obj.get("value", subtotal_bruto)), 2)
                    ajuste_credito = round(total_neto - (subtotal_bruto + impuestos_val), 2)
                    if abs(ajuste_credito) < 0.02:
                        ajuste_credito = 0.0

                    moneda = tot_obj.get("currency") or sub_obj.get("currency") or "USD"
                    perfil_id = props.get("billingProfileId") or f"perfil_{idx}"
                    perfil_nombre = props.get("billingProfileDisplayName") or "SERVIALCO SAS"
                    status_raw = props.get("status", "Issued")

                    todas_facturas.append({
                        "cuenta_num": idx,
                        "cuenta_etiqueta": etiqueta_cuenta,
                        "perfil_id": perfil_id,
                        "perfil_facturacion": perfil_nombre,
                        "id_factura": inv.get("name", "S/N"),
                        "fecha_factura": fecha_str,
                        "mes_clave": mes_clave,
                        "mes_etiqueta": formatear_mes_es(mes_clave),
                        "dia_corte": dia_corte,
                        "fecha_vencimiento": (props.get("dueDate") or "")[:10],
                        "subtotal_usd": subtotal_bruto,
                        "ajuste_credito_usd": ajuste_credito,
                        "impuestos_usd": impuestos_val,
                        "total_usd": total_neto,
                        "moneda": moneda,
                        "estado_raw": status_raw,
                        "estado": traducir_estado_factura(status_raw),
                        "origen": "azure_billing_api",
                    })

    # Ordenar historial detallado desde la factura más reciente hasta la más antigua
    todas_facturas.sort(key=lambda x: (x["fecha_factura"], x["id_factura"]), reverse=True)

    # 1. Construir historial mes a mes (últimos 6 meses calendario)
    ultimos_6_meses = [sumar_meses(anio_act, mes_act, -i) for i in range(5, -1, -1)]
    historial_mensual = []

    for ym in ultimos_6_meses:
        facs_mes = [f for f in todas_facturas if f["mes_clave"] == ym]
        c1 = round(sum(f["total_usd"] for f in facs_mes if f["cuenta_num"] == 1), 2)
        c2 = round(sum(f["total_usd"] for f in facs_mes if f["cuenta_num"] == 2), 2)
        tot_mes = round(c1 + c2, 2)
        historial_mensual.append({
            "mes_clave": ym,
            "mes_etiqueta": formatear_mes_es(ym),
            "es_mes_actual": ym == mes_actual_clave,
            "cuenta_1_usd": c1,
            "cuenta_2_usd": c2,
            "total_cobrado_usd": tot_mes,
            "cantidad_facturas": len(facs_mes),
        })

    # Quitar meses iniciales vacíos anteriores a la primera factura registrada (conservando mínimo 2 meses)
    while len(historial_mensual) > 2 and historial_mensual[0]["cantidad_facturas"] == 0:
        historial_mensual.pop(0)

    # 2. Identificar ciclos recurrentes activos (últimos 70 días) y cortes pendientes del mes actual
    limite_activo = (ahora_col.date() - timedelta(days=70)).strftime("%Y-%m-%d")
    ultimas_por_perfil = {}
    for f in todas_facturas:
        clave_p = f"{f['cuenta_num']}::{f['perfil_id']}"
        if clave_p not in ultimas_por_perfil:
            ultimas_por_perfil[clave_p] = f

    ciclos_activos = [
        f for f in ultimas_por_perfil.values()
        if f["fecha_factura"] >= limite_activo
    ]

    # Calcular monto recurrente normal de cada ciclo
    ciclos_sin_ajuste = [c for c in ciclos_activos if abs(c["ajuste_credito_usd"]) < 0.05]
    ciclos_con_ajuste = [c for c in ciclos_activos if abs(c["ajuste_credito_usd"]) >= 0.05]
    suma_sin_ajuste = round(sum(c["total_usd"] for c in ciclos_sin_ajuste), 2)
    remanente_recurrente = max(round(costo_comprado_total - suma_sin_ajuste, 2), 0.0)

    calendario_ciclos = []
    for c in ciclos_activos:
        tuvo_ajuste = abs(c["ajuste_credito_usd"]) >= 0.05
        if not tuvo_ajuste:
            recurrente_est = c["total_usd"]
        elif len(ciclos_con_ajuste) == 1 and remanente_recurrente > 0:
            recurrente_est = remanente_recurrente
        else:
            recurrente_est = c["total_usd"]

        ya_emitido = c["mes_clave"] == mes_actual_clave
        calendario_ciclos.append({
            "cuenta_num": c["cuenta_num"],
            "cuenta_etiqueta": c["cuenta_etiqueta"],
            "perfil_facturacion": c["perfil_facturacion"],
            "dia_habitual": c["dia_corte"],
            "ultima_factura_id": c["id_factura"],
            "ultima_fecha": c["fecha_factura"],
            "ultimo_cobro_neto_usd": c["total_usd"],
            "tuvo_ajuste_reciente": tuvo_ajuste,
            "ajuste_reciente_usd": c["ajuste_credito_usd"],
            "monto_recurrente_usd": round(recurrente_est, 2),
            "ya_facturado_este_mes": ya_emitido,
            "estado_ciclo_mes": "Facturado este mes" if ya_emitido else f"Pendiente (~día {c['dia_corte']})",
        })

    calendario_ciclos.sort(key=lambda x: (x["dia_habitual"], x["cuenta_num"]))

    # 3. Métricas exactas del mes en curso (conciliadas con la consola)
    mes_actual_obj = next(
        (m for m in historial_mensual if m["mes_clave"] == mes_actual_clave),
        {
            "mes_clave": mes_actual_clave,
            "mes_etiqueta": formatear_mes_es(mes_actual_clave),
            "cuenta_1_usd": 0.0,
            "cuenta_2_usd": 0.0,
            "total_cobrado_usd": 0.0,
            "cantidad_facturas": 0,
        },
    )

    pendientes_mes = [c for c in calendario_ciclos if not c["ya_facturado_este_mes"]]
    monto_pendiente_emitir_mes = round(sum(c["monto_recurrente_usd"] for c in pendientes_mes), 2)
    cierre_estimado_mes = round(mes_actual_obj["total_cobrado_usd"] + monto_pendiente_emitir_mes, 2)

    facturas_impagas = [
        f for f in todas_facturas
        if f["estado_raw"] in ("Due", "PastDue")
    ]
    saldo_por_pagar_consola = round(sum(f["total_usd"] for f in facturas_impagas), 2)

    # 4. Proyección estimada para los próximos 4 meses
    rec_c1 = round(sum(c["monto_recurrente_usd"] for c in calendario_ciclos if c["cuenta_num"] == 1), 2)
    rec_c2 = round(sum(c["monto_recurrente_usd"] for c in calendario_ciclos if c["cuenta_num"] == 2), 2)
    suma_rec_ciclos = round(rec_c1 + rec_c2, 2)

    # Si existe alguna diferencia menor o no hay ciclos aún, alinear al total contratado en consola
    if suma_rec_ciclos == 0 and costo_comprado_total > 0:
        rec_c1 = costo_comprado_total
        rec_c2 = 0.0
    elif abs(costo_comprado_total - suma_rec_ciclos) >= 0.05 and costo_comprado_total > 0:
        diferencia_rec = round(costo_comprado_total - suma_rec_ciclos, 2)
        if rec_c2 > 0:
            rec_c2 = round(max(rec_c2 + diferencia_rec, 0.0), 2)
        else:
            rec_c1 = round(max(rec_c1 + diferencia_rec, 0.0), 2)

    proyeccion_proximos_meses = []
    for step in range(1, 5):
        ym_fut = sumar_meses(anio_act, mes_act, step)
        proyeccion_proximos_meses.append({
            "mes_clave": ym_fut,
            "mes_etiqueta": formatear_mes_es(ym_fut),
            "cuenta_1_estimado_usd": rec_c1,
            "cuenta_2_estimado_usd": rec_c2,
            "total_estimado_usd": round(rec_c1 + rec_c2, 2),
        })

    origen_final = "azure_billing_api" if todas_facturas else "fallback_config"
    resumen_compatibilidad = {
        "origen": origen_final,
        "etiqueta": f"Cobrado en {mes_actual_obj['mes_etiqueta']}",
        "monto_usd": mes_actual_obj["total_cobrado_usd"],
        "total_con_impuestos_usd": mes_actual_obj["total_cobrado_usd"],
        "cantidad_facturas": mes_actual_obj["cantidad_facturas"],
        "estado": "Sincronizado con Azure Billing" if todas_facturas else "Sin facturas leídas por API",
    }

    return {
        "factura": resumen_compatibilidad,
        "mes_actual": {
            "mes_clave": mes_actual_clave,
            "mes_etiqueta": mes_actual_obj["mes_etiqueta"],
            "cuenta_1_cobrado_usd": mes_actual_obj["cuenta_1_usd"],
            "cuenta_2_cobrado_usd": mes_actual_obj["cuenta_2_usd"],
            "total_cobrado_usd": mes_actual_obj["total_cobrado_usd"],
            "facturas_emitidas_mes": mes_actual_obj["cantidad_facturas"],
            "cortes_pendientes_mes": len(pendientes_mes),
            "pendiente_facturar_mes_usd": monto_pendiente_emitir_mes,
            "cierre_estimado_mes_usd": cierre_estimado_mes,
            "saldo_pendiente_pago_usd": saldo_por_pagar_consola,
        },
        "historial_mensual": historial_mensual,
        "calendario_ciclos": calendario_ciclos,
        "proyeccion_proximos_meses": proyeccion_proximos_meses,
        "facturas_detalle": todas_facturas,
        "avisos_api": avisos_api,
    }


def main():
    with open("config/precios_m365.json", "r", encoding="utf-8") as f:
        config = json.load(f)

    catalogo_skus = config.get("skus", {})
    graph_token = obtener_token("https://graph.microsoft.com/.default")

    # 1. Política de caducidad de contraseñas del dominio
    dominios = graph_get_all("https://graph.microsoft.com/v1.0/domains", graph_token)
    dominio_sin_expiracion = any(
        d.get("passwordValidityPeriodInDays") == 2147483647 for d in dominios
    )

    # 2. Inventario de licencias (/subscribedSkus)
    skus_raw = graph_get_all("https://graph.microsoft.com/v1.0/subscribedSkus", graph_token)

    sku_por_id = {}
    licencias_agrupadas = {}
    costo_asignado_total = 0.0
    costo_comprado_total = 0.0

    for item in skus_raw:
        if item.get("capabilityStatus") not in ("Enabled", "Warning"):
            continue

        sku_id = item.get("skuId")
        part_number = item.get("skuPartNumber", "UNKNOWN")
        compradas = int(item.get("prepaidUnits", {}).get("enabled", 0))
        asignadas = int(item.get("consumedUnits", 0))

        meta = catalogo_skus.get(part_number)
        if not meta:
            if asignadas > 0:
                print(f"[Aviso] SKU no mapeado en config/precios_m365.json: {part_number}")
            meta = {
                "nombre": part_number,
                "nombre_corto": part_number,
                "precio_usd": 0.0,
            }

        precio_unit = float(meta.get("precio_usd", 0.0))
        sku_por_id[sku_id] = {
            "sku_part_number": part_number,
            "nombre": meta["nombre"],
            "nombre_corto": meta["nombre_corto"],
            "precio_usd": precio_unit,
        }

        if compradas == 0 and asignadas == 0:
            continue
        if asignadas == 0 and compradas >= 10000:
            continue

        subtotal_asignado = round(asignadas * precio_unit, 2)
        subtotal_comprado = round(compradas * precio_unit, 2)

        costo_asignado_total += subtotal_asignado
        costo_comprado_total += subtotal_comprado

        clave_prod = meta["nombre"]
        if clave_prod not in licencias_agrupadas:
            licencias_agrupadas[clave_prod] = {
                "sku_part_number": part_number,
                "nombre": meta["nombre"],
                "nombre_corto": meta["nombre_corto"],
                "precio_unitario_usd": precio_unit,
                "compradas": compradas,
                "asignadas": asignadas,
                "disponibles": max(compradas - asignadas, 0),
                "costo_asignado_usd": subtotal_asignado,
                "costo_comprado_usd": subtotal_comprado,
            }
        else:
            existente = licencias_agrupadas[clave_prod]
            existente["compradas"] += compradas
            existente["asignadas"] += asignadas
            existente["disponibles"] = max(existente["compradas"] - existente["asignadas"], 0)
            existente["costo_asignado_usd"] = round(existente["costo_asignado_usd"] + subtotal_asignado, 2)
            existente["costo_comprado_usd"] = round(existente["costo_comprado_usd"] + subtotal_comprado, 2)

    licencias_detalle = sorted(
        licencias_agrupadas.values(), key=lambda x: x["asignadas"], reverse=True
    )
    costo_asignado_total = round(costo_asignado_total, 2)
    costo_comprado_total = round(costo_comprado_total, 2)

    # 3. Usuarios miembros en Microsoft Entra ID
    users_url = (
        "https://graph.microsoft.com/v1.0/users"
        "?$select=id,displayName,userPrincipalName,userType,accountEnabled,"
        "passwordPolicies,assignedLicenses,department,jobTitle"
        "&$top=999"
    )
    todos_usuarios = graph_get_all(users_url, graph_token)

    usuarios = [
        u for u in todos_usuarios
        if u.get("userType") == "Member" and "#EXT#" not in (u.get("userPrincipalName") or "")
    ]

    total_usuarios = len(usuarios)
    cuentas_activas = sum(1 for u in usuarios if u.get("accountEnabled") is True)
    cuentas_bloqueadas = total_usuarios - cuentas_activas
    pass_nunca_expira = 0
    bloqueados_con_costo = 0
    costo_bloqueados_usd = 0.0
    gasto_por_depto = {}
    usuarios_detalle = []

    for u in usuarios:
        activo = bool(u.get("accountEnabled"))
        sin_exp = dominio_sin_expiracion or (
            "DisablePasswordExpiration" in (u.get("passwordPolicies") or "")
        )
        if sin_exp:
            pass_nunca_expira += 1

        departamento = (u.get("department") or "").strip() or "Sin departamento asignado"
        cargo = (u.get("jobTitle") or "").strip()

        lics_usuario = []
        costo_usuario = 0.0
        for asignada in u.get("assignedLicenses", []):
            info_sku = sku_por_id.get(asignada.get("skuId"))
            if info_sku:
                lics_usuario.append({
                    "nombre": info_sku["nombre"],
                    "nombre_corto": info_sku["nombre_corto"],
                    "precio_usd": info_sku["precio_usd"],
                })
                costo_usuario += info_sku["precio_usd"]

        lics_usuario.sort(key=lambda x: x["precio_usd"], reverse=True)
        costo_usuario = round(costo_usuario, 2)

        if not activo and costo_usuario > 0:
            bloqueados_con_costo += 1
            costo_bloqueados_usd += costo_usuario

        if departamento not in gasto_por_depto:
            gasto_por_depto[departamento] = {"usuarios": 0, "costo_mensual_usd": 0.0}
        gasto_por_depto[departamento]["usuarios"] += 1
        gasto_por_depto[departamento]["costo_mensual_usd"] = round(
            gasto_por_depto[departamento]["costo_mensual_usd"] + costo_usuario, 2
        )

        usuarios_detalle.append({
            "nombre": u.get("displayName") or "Sin nombre",
            "correo": u.get("userPrincipalName") or "",
            "departamento": departamento,
            "cargo": cargo,
            "activo": activo,
            "pass_no_expira": sin_exp,
            "licencias": lics_usuario,
            "costo_mensual_usd": costo_usuario,
        })

    departamentos_lista = [
        {
            "departamento": dep,
            "usuarios": info["usuarios"],
            "costo_mensual_usd": info["costo_mensual_usd"],
        }
        for dep, info in gasto_por_depto.items()
    ]
    departamentos_lista.sort(key=lambda x: (x["costo_mensual_usd"], x["usuarios"]), reverse=True)

    # 4. Analítica mensual de facturación (historial 6 meses + proyección 4 meses)
    ahora_utc = datetime.now(timezone.utc)
    ahora_col = ahora_utc.astimezone(TZ_COLOMBIA)

    bloque_facturacion = construir_analitica_facturacion(
        config=config,
        costo_comprado_total=costo_comprado_total,
        ahora_col=ahora_col,
    )

    cobrado_mes_actual = bloque_facturacion["mes_actual"]["total_cobrado_usd"]
    diferencia_ciclos = round(costo_asignado_total - cobrado_mes_actual, 2)

    bloque_facturacion["valor_nomina_digital_usd"] = costo_asignado_total
    bloque_facturacion["valor_comprometido_licencias_usd"] = costo_comprado_total
    bloque_facturacion["diferencia_ciclos_usd"] = diferencia_ciclos

    salida = {
        "ultima_actualizacion_utc": ahora_utc.strftime("%Y-%m-%d %H:%M:%S UTC"),
        "ultima_actualizacion_col": ahora_col.strftime("%Y-%m-%d %I:%M %p (Colombia)"),
        "kpis": {
            "total_usuarios": total_usuarios,
            "cuentas_activas": cuentas_activas,
            "cuentas_bloqueadas": cuentas_bloqueadas,
            "pass_nunca_expira": pass_nunca_expira,
            "costo_real_asignado_usd": costo_asignado_total,
            "costo_licencias_compradas_usd": costo_comprado_total,
            "bloqueados_con_licencia_pago": bloqueados_con_costo,
            "costo_bloqueados_usd": round(costo_bloqueados_usd, 2),
        },
        "licencias": licencias_detalle,
        "departamentos": departamentos_lista,
        "auditoria_facturacion": bloque_facturacion,
        "usuarios": usuarios_detalle,
    }

    os.makedirs("data", exist_ok=True)
    with open("data/m365_data.json", "w", encoding="utf-8") as out:
        json.dump(salida, out, ensure_ascii=False, indent=2)

    print("Sincronización completada: historial mensual, proyección y licencias actualizados.")


if __name__ == "__main__":
    main()
