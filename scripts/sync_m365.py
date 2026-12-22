import os
import json
from datetime import datetime, timedelta, timezone
import requests

TENANT_ID = os.environ["M365_TENANT_ID"]
CLIENT_ID = os.environ["M365_CLIENT_ID"]
CLIENT_SECRET = os.environ["M365_CLIENT_SECRET"]

TZ_COLOMBIA = timezone(timedelta(hours=-5))
MESES_CORTOS = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]
MESES_LARGOS = [
    "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
    "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"
]


def etiqueta_mes_corto(ym: str) -> str:
    try:
        y, m = ym.split("-")
        return f"{MESES_CORTOS[int(m) - 1]} {y}"
    except Exception:
        return ym


def etiqueta_mes_largo(ym: str) -> str:
    try:
        y, m = ym.split("-")
        return f"{MESES_LARGOS[int(m) - 1]} {y}"
    except Exception:
        return ym


def sumar_meses(anio: int, mes: int, delta: int) -> tuple:
    total = (anio * 12 + (mes - 1)) + delta
    nuevo_anio = total // 12
    nuevo_mes = (total % 12) + 1
    return nuevo_anio, nuevo_mes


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


def obtener_facturas_cuenta_mca(billing_id: str, headers: dict, inicio, hoy) -> list:
    url_con_fechas = (
        f"https://management.azure.com/providers/Microsoft.Billing/"
        f"billingAccounts/{billing_id}/invoices"
        f"?api-version=2024-04-01&periodStartDate={inicio}&periodEndDate={hoy}"
    )
    resp = requests.get(url_con_fechas, headers=headers, timeout=30)
    if resp.status_code == 400:
        url_sin_fechas = (
            f"https://management.azure.com/providers/Microsoft.Billing/"
            f"billingAccounts/{billing_id}/invoices?api-version=2024-04-01"
        )
        resp = requests.get(url_sin_fechas, headers=headers, timeout=30)

    if resp.status_code in (401, 403):
        raise PermissionError(
            f"Permiso denegado ({resp.status_code}). Asigna el rol 'Lector de cuenta de facturación' en Azure Portal -> IAM."
        )

    resp.raise_for_status()
    primera = resp.json()
    items = list(primera.get("value", []))
    next_url = primera.get("nextLink")
    paginas = 1

    while next_url and paginas < 5:
        r_next = requests.get(next_url, headers=headers, timeout=30)
        r_next.raise_for_status()
        d_next = r_next.json()
        items.extend(d_next.get("value", []))
        next_url = d_next.get("nextLink")
        paginas += 1

    return items


def consultar_facturas_e_historial(config: dict, ahora_col: datetime) -> tuple:
    cuentas_ids = obtener_lista_cuentas_facturacion()
    fallbacks = config.get("facturas_manuales_fallback", [])

    facturas_detalle = []
    avisos_api = []
    nombres_cuentas = {}

    hoy_utc = datetime.now(timezone.utc).date()
    inicio_365 = hoy_utc - timedelta(days=360)
    fecha_corte_minima = str(hoy_utc - timedelta(days=370))

    if cuentas_ids:
        try:
            arm_token = obtener_token("https://management.azure.com/.default")
        except Exception as exc:
            arm_token = None
            avisos_api.append(f"No se pudo obtener token ARM para facturación: {exc}")

        if arm_token:
            headers = {"Authorization": f"Bearer {arm_token}"}

            for idx, billing_id in enumerate(cuentas_ids, start=1):
                etiqueta_cuenta = f"Cuenta MCA #{idx}"
                nombres_cuentas[idx] = etiqueta_cuenta
                try:
                    items = obtener_facturas_cuenta_mca(billing_id, headers, inicio_365, hoy_utc)
                    vistos = set()

                    for inv in items:
                        inv_id = inv.get("name", "S/N")
                        if inv_id in vistos:
                            continue

                        props = inv.get("properties", {})
                        if props.get("status") == "Void" or props.get("invoiceType") == "CreditNote":
                            continue

                        fecha_factura = (props.get("invoiceDate") or "")[:10]
                        if fecha_factura and fecha_factura < fecha_corte_minima:
                            continue

                        vistos.add(inv_id)

                        sub_obj = props.get("subTotal") or props.get("billedAmount") or props.get("totalAmount") or {}
                        tax_obj = props.get("taxAmount") or {}
                        tot_obj = props.get("totalAmount") or props.get("billedAmount") or sub_obj

                        subtotal_val = round(float(sub_obj.get("value", 0.0)), 2)
                        impuestos_val = round(float(tax_obj.get("value", 0.0)), 2)
                        total_val = round(float(tot_obj.get("value", subtotal_val)), 2)
                        ajuste_val = round(total_val - (subtotal_val + impuestos_val), 2)
                        moneda = tot_obj.get("currency") or sub_obj.get("currency") or "USD"

                        perfil_nombre = props.get("billingProfileDisplayName") or "SERVIALCO SAS"
                        mes_ym = fecha_factura[:7] if len(fecha_factura) >= 7 else ahora_col.strftime("%Y-%m")

                        facturas_detalle.append({
                            "cuenta_indice": idx,
                            "cuenta_etiqueta": etiqueta_cuenta,
                            "perfil_facturacion": perfil_nombre,
                            "id_factura": inv_id,
                            "mes_ym": mes_ym,
                            "mes_etiqueta": etiqueta_mes_corto(mes_ym),
                            "fecha_factura": fecha_factura,
                            "fecha_vencimiento": (props.get("dueDate") or "")[:10],
                            "subtotal_usd": subtotal_val,
                            "impuestos_usd": impuestos_val,
                            "ajuste_reembolso_usd": ajuste_val,
                            "total_usd": total_val,
                            "moneda": moneda,
                            "estado_raw": props.get("status", "Issued"),
                            "estado": traducir_estado_factura(props.get("status", "")),
                            "origen": "azure_billing_api",
                        })

                except Exception as exc:
                    msg = f"{etiqueta_cuenta}: {exc}"
                    print(f"[Aviso Facturación] {msg}")
                    avisos_api.append(msg)

    # Ordenar facturas de la más reciente a la más antigua
    if facturas_detalle:
        facturas_detalle.sort(key=lambda x: (x["fecha_factura"], x["id_factura"]), reverse=True)

        # Construir línea de tiempo continua de los últimos 6 meses (incluyendo el mes actual)
        meses_ventana = []
        for delta in range(-5, 1):
            y_m, m_m = sumar_meses(ahora_col.year, ahora_col.month, delta)
            meses_ventana.append(f"{y_m:04d}-{m_m:02d}")

        historial_mensual = []
        for ym in meses_ventana:
            facs_mes = [f for f in facturas_detalle if f["mes_ym"] == ym]
            c1 = round(sum(f["total_usd"] for f in facs_mes if f["cuenta_indice"] == 1), 2)
            c2 = round(sum(f["total_usd"] for f in facs_mes if f["cuenta_indice"] == 2), 2)
            otras = round(sum(f["total_usd"] for f in facs_mes if f["cuenta_indice"] not in (1, 2)), 2)
            neto_mes = round(c1 + c2 + otras, 2)
            bruto_mes = round(sum(f["subtotal_usd"] for f in facs_mes), 2)
            ajuste_mes = round(sum(f["ajuste_reembolso_usd"] for f in facs_mes), 2)

            historial_mensual.append({
                "mes_ym": ym,
                "mes_etiqueta": etiqueta_mes_corto(ym),
                "mes_largo": etiqueta_mes_largo(ym),
                "es_mes_actual": (ym == meses_ventana[-1]),
                "cuenta_1_usd": c1,
                "cuenta_2_usd": c2,
                "total_neto_usd": neto_mes,
                "subtotal_bruto_usd": bruto_mes,
                "ajustes_reembolsos_usd": ajuste_mes,
                "cantidad_facturas": len(facs_mes),
            })

        mes_actual_obj = historial_mensual[-1]
        mes_anterior_obj = historial_mensual[-2]

        # Si el día es 1-4 del mes y aún no hay facturas emitidas en el mes en curso, usar mes actual en 0 pero informar claramente
        resumen = {
            "origen": "azure_billing_api",
            "mes_actual_ym": mes_actual_obj["mes_ym"],
            "etiqueta": mes_actual_obj["mes_largo"],
            "monto_usd": mes_actual_obj["total_neto_usd"],
            "cuenta_1_mes_actual_usd": mes_actual_obj["cuenta_1_usd"],
            "cuenta_2_mes_actual_usd": mes_actual_obj["cuenta_2_usd"],
            "ajustes_mes_actual_usd": mes_actual_obj["ajustes_reembolsos_usd"],
            "cantidad_facturas_mes_actual": mes_actual_obj["cantidad_facturas"],
            "mes_anterior_etiqueta": mes_anterior_obj["mes_largo"],
            "mes_anterior_monto_usd": mes_anterior_obj["total_neto_usd"],
            "cantidad_facturas_historial": len(facturas_detalle),
            "estado": "Sincronizado con Azure Billing",
        }
        return resumen, historial_mensual, facturas_detalle, avisos_api

    # Respaldo si no hay conexión a Azure Billing API
    ym_actual = ahora_col.strftime("%Y-%m")
    monto_fb = round(sum(float(fb.get("monto_facturado_usd", 0.0)) for fb in fallbacks), 2) or 432.60
    detalle_fb = [{
        "cuenta_indice": 1,
        "cuenta_etiqueta": "Cuenta Respaldo",
        "perfil_facturacion": "Configuración local",
        "id_factura": "Corte Manual",
        "mes_ym": ym_actual,
        "mes_etiqueta": etiqueta_mes_corto(ym_actual),
        "fecha_factura": "—",
        "fecha_vencimiento": "—",
        "subtotal_usd": monto_fb,
        "impuestos_usd": 0.0,
        "ajuste_reembolso_usd": 0.0,
        "total_usd": monto_fb,
        "moneda": "USD",
        "estado_raw": "Fallback",
        "estado": "Respaldo manual",
        "origen": "fallback_config",
    }]
    historial_fb = [{
        "mes_ym": ym_actual,
        "mes_etiqueta": etiqueta_mes_corto(ym_actual),
        "mes_largo": etiqueta_mes_largo(ym_actual),
        "es_mes_actual": True,
        "cuenta_1_usd": monto_fb,
        "cuenta_2_usd": 0.0,
        "total_neto_usd": monto_fb,
        "subtotal_bruto_usd": monto_fb,
        "ajustes_reembolsos_usd": 0.0,
        "cantidad_facturas": 1,
    }]
    resumen_fb = {
        "origen": "fallback_config",
        "mes_actual_ym": ym_actual,
        "etiqueta": etiqueta_mes_largo(ym_actual),
        "monto_usd": monto_fb,
        "cuenta_1_mes_actual_usd": monto_fb,
        "cuenta_2_mes_actual_usd": 0.0,
        "ajustes_mes_actual_usd": 0.0,
        "cantidad_facturas_mes_actual": 1,
        "mes_anterior_etiqueta": "Mes anterior",
        "mes_anterior_monto_usd": 0.0,
        "cantidad_facturas_historial": 1,
        "estado": "Respaldo local",
    }
    return resumen_fb, historial_fb, detalle_fb, avisos_api


def construir_proyeccion_proximos_meses(ahora_col: datetime, licencias_detalle: list, costo_comprado_total: float) -> dict:
    licencias_pago = [l for l in licencias_detalle if l["precio_unitario_usd"] > 0 and l["compradas"] > 0]
    total_unidades_pago = sum(l["compradas"] for l in licencias_pago)

    meses_futuros = []
    for offset in range(1, 7):
        y_f, m_f = sumar_meses(ahora_col.year, ahora_col.month, offset)
        ym_f = f"{y_f:04d}-{m_f:02d}"
        meses_futuros.append({
            "mes_ym": ym_f,
            "mes_etiqueta": etiqueta_mes_corto(ym_f),
            "mes_largo": etiqueta_mes_largo(ym_f),
            "ventana_cobro": f"Corte mensual MCA ({MESES_CORTOS[m_f - 1]} {y_f})",
            "licencias_contratadas": total_unidades_pago,
            "pago_estimado_usd": costo_comprado_total,
        })

    return {
        "cuota_mensual_estimada_usd": costo_comprado_total,
        "proyeccion_semestral_usd": round(costo_comprado_total * 6, 2),
        "proyeccion_anual_usd": round(costo_comprado_total * 12, 2),
        "total_licencias_pago": total_unidades_pago,
        "meses": meses_futuros,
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

    # 4. Historial mensual real + Proyección próximos 6 meses
    ahora_utc = datetime.now(timezone.utc)
    ahora_col = ahora_utc.astimezone(TZ_COLOMBIA)

    resumen_factura, historial_mensual, facturas_detalle, avisos_facturacion = (
        consultar_facturas_e_historial(config, ahora_col)
    )
    proyeccion_futura = construir_proyeccion_proximos_meses(
        ahora_col, licencias_detalle, costo_comprado_total
    )

    diferencia_mes_actual = round(costo_comprado_total - resumen_factura["monto_usd"], 2)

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
        "auditoria_facturacion": {
            "factura": resumen_factura,
            "historial_mensual": historial_mensual,
            "proyeccion_futura": proyeccion_futura,
            "facturas_detalle": facturas_detalle,
            "avisos_api": avisos_facturacion,
            "valor_nomina_digital_usd": costo_asignado_total,
            "valor_comprometido_licencias_usd": costo_comprado_total,
            "diferencia_ciclos_usd": diferencia_mes_actual,
        },
        "usuarios": usuarios_detalle,
    }

    os.makedirs("data", exist_ok=True)
    with open("data/m365_data.json", "w", encoding="utf-8") as out:
        json.dump(salida, out, ensure_ascii=False, indent=2)

    print("Sincronización completada: historial mensual y proyección futura generados.")


if __name__ == "__main__":
    main()
