import os
import json
from datetime import datetime, timedelta, timezone
import requests

TENANT_ID = os.environ["M365_TENANT_ID"]
CLIENT_ID = os.environ["M365_CLIENT_ID"]
CLIENT_SECRET = os.environ["M365_CLIENT_SECRET"]
BILLING_ACCOUNT_ID = os.environ.get("M365_BILLING_ACCOUNT_ID", "").strip()

TZ_COLOMBIA = timezone(timedelta(hours=-5))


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


def obtener_ultima_factura_mca(fallback: dict) -> dict:
    if not BILLING_ACCOUNT_ID:
        return {
            "origen": "fallback_config",
            "etiqueta": fallback.get("mes_corte", "Último Corte"),
            "monto_usd": round(float(fallback.get("monto_facturado_usd", 0.0)), 2),
            "estado": "Configuración base",
            "fecha_vencimiento": None,
        }

    try:
        arm_token = obtener_token("https://management.azure.com/.default")
        hoy = datetime.now(timezone.utc).date()
        inicio = hoy - timedelta(days=95)
        url = (
            f"https://management.azure.com/providers/Microsoft.Billing/"
            f"billingAccounts/{BILLING_ACCOUNT_ID}/invoices"
            f"?api-version=2024-04-01&periodStartDate={inicio}&periodEndDate={hoy}"
        )
        resp = requests.get(url, headers={"Authorization": f"Bearer {arm_token}"}, timeout=30)
        resp.raise_for_status()
        facturas = resp.json().get("value", [])
        if not facturas:
            raise ValueError("Sin facturas emitidas en los últimos 95 días.")

        facturas.sort(
            key=lambda f: f.get("properties", {}).get("invoiceDate", ""),
            reverse=True,
        )
        ultima = facturas[0].get("properties", {})
        billed = ultima.get("billedAmount") or ultima.get("totalAmount") or {}
        return {
            "origen": "azure_billing_api",
            "id_factura": facturas[0].get("name"),
            "etiqueta": f"Factura {ultima.get('invoiceDate', '')[:10]}",
            "monto_usd": round(float(billed.get("value", 0.0)), 2),
            "moneda_factura": billed.get("currency", "USD"),
            "estado": ultima.get("status", "Emitida"),
            "fecha_vencimiento": (ultima.get("dueDate") or "")[:10],
        }
    except Exception as exc:
        print(f"[Aviso] Azure Billing API no disponible ({exc}). Usando configuración fallback.")
        return {
            "origen": "fallback_config",
            "etiqueta": fallback.get("mes_corte", "Último Corte"),
            "monto_usd": round(float(fallback.get("monto_facturado_usd", 0.0)), 2),
            "estado": "Fallback",
            "fecha_vencimiento": None,
        }


def main():
    with open("config/precios_m365.json", "r", encoding="utf-8") as f:
        config = json.load(f)

    catalogo_skus = config.get("skus", {})
    graph_token = obtener_token("https://graph.microsoft.com/.default")

    # 1. Política global de caducidad de contraseñas del dominio
    dominios = graph_get_all("https://graph.microsoft.com/v1.0/domains", graph_token)
    dominio_sin_expiracion = any(
        d.get("passwordValidityPeriodInDays") == 2147483647 for d in dominios
    )

    # 2. Inventario oficial de suscripciones en el tenant (/subscribedSkus)
    skus_raw = graph_get_all("https://graph.microsoft.com/v1.0/subscribedSkus", graph_token)

    sku_por_id = {}
    licencias_detalle = []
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

        if asignadas == 0 and compradas >= 10000:
            continue

        subtotal_asignado = round(asignadas * precio_unit, 2)
        subtotal_comprado = round(compradas * precio_unit, 2)

        costo_asignado_total += subtotal_asignado
        costo_comprado_total += subtotal_comprado

        licencias_detalle.append({
            "sku_part_number": part_number,
            "nombre": meta["nombre"],
            "nombre_corto": meta["nombre_corto"],
            "precio_unitario_usd": precio_unit,
            "compradas": compradas,
            "asignadas": asignadas,
            "disponibles": max(compradas - asignadas, 0),
            "costo_asignado_usd": subtotal_asignado,
            "costo_comprado_usd": subtotal_comprado,
        })

    licencias_detalle.sort(key=lambda x: x["asignadas"], reverse=True)
    costo_asignado_total = round(costo_asignado_total, 2)
    costo_comprado_total = round(costo_comprado_total, 2)

    # 3. Directorio de usuarios miembros en Entra ID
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
            "departamento": nombre_dep,
            "usuarios": info["usuarios"],
            "costo_mensual_usd": info["costo_mensual_usd"],
        }
        for nombre_dep, info in gasto_por_depto.items()
    ]
    departamentos_lista.sort(key=lambda x: (x["costo_mensual_usd"], x["usuarios"]), reverse=True)

    # 4. Facturación y auditoría financiera
    ultima_factura = obtener_ultima_factura_mca(config.get("factura_manual_fallback", {}))
    diferencia_ciclos = round(costo_asignado_total - ultima_factura["monto_usd"], 2)
    costo_licencias_libres = round(max(costo_comprado_total - costo_asignado_total, 0.0), 2)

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
            "costo_licencias_libres_usd": costo_licencias_libres,
            "bloqueados_con_licencia_pago": bloqueados_con_costo,
            "costo_bloqueados_usd": round(costo_bloqueados_usd, 2),
        },
        "licencias": licencias_detalle,
        "departamentos": departamentos_lista,
        "auditoria_facturacion": {
            "factura": ultima_factura,
            "valor_nomina_digital_usd": costo_asignado_total,
            "valor_comprometido_licencias_usd": costo_comprado_total,
            "diferencia_ciclos_usd": diferencia_ciclos,
        },
        "usuarios": usuarios_detalle,
    }

    os.makedirs("data", exist_ok=True)
    with open("data/m365_data.json", "w", encoding="utf-8") as out:
        json.dump(salida, out, ensure_ascii=False, indent=2)

    print("Sincronización completada: data/m365_data.json actualizado desde Microsoft Graph API.")


if __name__ == "__main__":
    main()
