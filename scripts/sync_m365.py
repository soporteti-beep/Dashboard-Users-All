import os
import json
from datetime import datetime, timedelta, timezone
import requests

TENANT_ID = os.environ["M365_TENANT_ID"]
CLIENT_ID = os.environ["M365_CLIENT_ID"]
CLIENT_SECRET = os.environ["M365_CLIENT_SECRET"]

TZ_COLOMBIA = timezone(timedelta(hours=-5))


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


def consultar_facturas_mca_consolidadas(config: dict) -> tuple:
    cuentas_ids = obtener_lista_cuentas_facturacion()
    fallbacks = config.get("facturas_manuales_fallback", [])

    # Compatibilidad si existe la llave antigua factura_manual_fallback
    if not fallbacks and "factura_manual_fallback" in config:
        old = config["factura_manual_fallback"]
        fallbacks = [{
            "cuenta": "Cuenta Principal (Respaldo)",
            "etiqueta": old.get("mes_corte", "Último Corte"),
            "monto_facturado_usd": old.get("monto_facturado_usd", 0.0),
        }]

    facturas_detalle = []
    avisos_api = []

    if cuentas_ids:
        try:
            arm_token = obtener_token("https://management.azure.com/.default")
        except Exception as exc:
            arm_token = None
            avisos_api.append(f"No se pudo obtener token ARM para facturación: {exc}")

        if arm_token:
            headers = {"Authorization": f"Bearer {arm_token}"}
            hoy = datetime.now(timezone.utc).date()
            inicio = hoy - timedelta(days=100)

            for idx, billing_id in enumerate(cuentas_ids, start=1):
                etiqueta_cuenta = f"Cuenta MCA #{idx}"
                url_con_fechas = (
                    f"https://management.azure.com/providers/Microsoft.Billing/"
                    f"billingAccounts/{billing_id}/invoices"
                    f"?api-version=2024-04-01&periodStartDate={inicio}&periodEndDate={hoy}"
                )
                try:
                    resp = requests.get(url_con_fechas, headers=headers, timeout=30)
                    if resp.status_code == 400:
                        # Reintento sin filtro de fechas por compatibilidad regional de formato
                        url_sin_fechas = (
                            f"https://management.azure.com/providers/Microsoft.Billing/"
                            f"billingAccounts/{billing_id}/invoices?api-version=2024-04-01"
                        )
                        resp = requests.get(url_sin_fechas, headers=headers, timeout=30)

                    if resp.status_code in (401, 403):
                        msg = (
                            f"{etiqueta_cuenta}: Permiso denegado ({resp.status_code}). "
                            f"Asigna el rol 'Lector de cuenta de facturación' a la app en Azure Portal > IAM."
                        )
                        print(f"[Aviso Facturación] {msg}")
                        avisos_api.append(msg)
                        continue

                    resp.raise_for_status()
                    items = resp.json().get("value", [])

                    # Filtrar facturas válidas (excluir anuladas y notas crédito)
                    validas = [
                        f for f in items
                        if f.get("properties", {}).get("status") != "Void"
                        and f.get("properties", {}).get("invoiceType") != "CreditNote"
                    ]

                    if not validas:
                        msg = f"{etiqueta_cuenta}: Sin facturas emitidas en el periodo reciente."
                        print(f"[Aviso Facturación] {msg}")
                        avisos_api.append(msg)
                        continue

                    # Agrupar por perfil de facturación dentro de la cuenta y tomar la factura más reciente
                    por_perfil = {}
                    for inv in validas:
                        props = inv.get("properties", {})
                        perfil_id = props.get("billingProfileId") or f"default_{idx}"
                        fecha_inv = props.get("invoiceDate") or ""
                        actual = por_perfil.get(perfil_id)
                        if not actual or fecha_inv > (actual.get("properties", {}).get("invoiceDate") or ""):
                            por_perfil[perfil_id] = inv

                    for inv in por_perfil.values():
                        props = inv.get("properties", {})
                        sub_obj = props.get("subTotal") or props.get("billedAmount") or props.get("totalAmount") or {}
                        tax_obj = props.get("taxAmount") or {}
                        tot_obj = props.get("totalAmount") or props.get("billedAmount") or sub_obj

                        subtotal_val = round(float(sub_obj.get("value", 0.0)), 2)
                        impuestos_val = round(float(tax_obj.get("value", 0.0)), 2)
                        total_val = round(float(tot_obj.get("value", subtotal_val)), 2)
                        moneda = tot_obj.get("currency") or sub_obj.get("currency") or "USD"

                        perfil_nombre = props.get("billingProfileDisplayName") or "SERVIALCO SAS"
                        facturas_detalle.append({
                            "cuenta_etiqueta": etiqueta_cuenta,
                            "perfil_facturacion": perfil_nombre,
                            "id_factura": inv.get("name", "S/N"),
                            "fecha_factura": (props.get("invoiceDate") or "")[:10],
                            "fecha_vencimiento": (props.get("dueDate") or "")[:10],
                            "subtotal_usd": subtotal_val,
                            "impuestos_usd": impuestos_val,
                            "total_usd": total_val,
                            "moneda": moneda,
                            "estado_raw": props.get("status", "Issued"),
                            "estado": traducir_estado_factura(props.get("status", "")),
                            "origen": "azure_billing_api",
                        })

                except Exception as exc:
                    msg = f"{etiqueta_cuenta}: Error al consultar Azure Billing API ({exc})."
                    print(f"[Aviso Facturación] {msg}")
                    avisos_api.append(msg)

    # Si obtuvimos al menos una factura real por API, consolidar resultados reales
    if facturas_detalle:
        facturas_detalle.sort(key=lambda x: (x["cuenta_etiqueta"], x["fecha_factura"]))
        suma_subtotal = round(sum(f["subtotal_usd"] for f in facturas_detalle), 2)
        suma_total = round(sum(f["total_usd"] for f in facturas_detalle), 2)
        n = len(facturas_detalle)
        resumen = {
            "origen": "azure_billing_api",
            "etiqueta": f"{n} Factura{'s' if n > 1 else ''} MCA Consolidada{'s' if n > 1 else ''}",
            "monto_usd": suma_subtotal,
            "total_con_impuestos_usd": suma_total,
            "cantidad_facturas": n,
            "estado": "Sincronizado con Azure Billing",
        }
        return resumen, facturas_detalle, avisos_api

    # Respaldo si aún no se han configurado los secretos o permisos IAM
    detalle_fb = []
    for i, fb in enumerate(fallbacks, start=1):
        monto = round(float(fb.get("monto_facturado_usd", 0.0)), 2)
        if monto <= 0 and i > 1:
            continue
        detalle_fb.append({
            "cuenta_etiqueta": fb.get("cuenta", f"Cuenta #{i}"),
            "perfil_facturacion": "Configuración local",
            "id_factura": fb.get("etiqueta", "Corte Manual"),
            "fecha_factura": "—",
            "fecha_vencimiento": "—",
            "subtotal_usd": monto,
            "impuestos_usd": 0.0,
            "total_usd": monto,
            "moneda": "USD",
            "estado_raw": "Fallback",
            "estado": "Respaldo manual",
            "origen": "fallback_config",
        })

    suma_fb = round(sum(f["subtotal_usd"] for f in detalle_fb), 2)
    resumen_fb = {
        "origen": "fallback_config",
        "etiqueta": "Último Corte (Respaldo)",
        "monto_usd": suma_fb,
        "total_con_impuestos_usd": suma_fb,
        "cantidad_facturas": len(detalle_fb),
        "estado": "Pendiente permisos IAM de facturación",
    }
    return resumen_fb, detalle_fb, avisos_api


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

        # Agrupar por nombre comercial si dos SKUs representan el mismo producto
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

    # 4. Consultar y consolidar ambas cuentas de facturación MCA
    resumen_factura, facturas_detalle, avisos_facturacion = consultar_facturas_mca_consolidadas(config)
    diferencia_ciclos = round(costo_asignado_total - resumen_factura["monto_usd"], 2)

    ahora_utc = datetime.now(timezone.utc)
    ahora_col = ahora_utc.astimezone(TZ_COLOMBIA)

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
            "facturas_detalle": facturas_detalle,
            "avisos_api": avisos_facturacion,
            "valor_nomina_digital_usd": costo_asignado_total,
            "valor_comprometido_licencias_usd": costo_comprado_total,
            "diferencia_ciclos_usd": diferencia_ciclos,
        },
        "usuarios": usuarios_detalle,
    }

    os.makedirs("data", exist_ok=True)
    with open("data/m365_data.json", "w", encoding="utf-8") as out:
        json.dump(salida, out, ensure_ascii=False, indent=2)

    print("Sincronización completada: usuarios, licencias y múltiples cuentas MCA actualizadas.")


if __name__ == "__main__":
    main()
