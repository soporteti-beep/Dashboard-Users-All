import os
import json
from datetime import datetime, timedelta, timezone
import requests

TENANT_ID = os.environ["M365_TENANT_ID"]
CLIENT_ID = os.environ["M365_CLIENT_ID"]
CLIENT_SECRET = os.environ["M365_CLIENT_SECRET"]
BILLING_ACCOUNT_ID = os.environ.get("M365_BILLING_ACCOUNT_ID", "").strip()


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
            "etiqueta": fallback.get("mes_corte", "Corte Manual"),
            "monto_usd": round(float(fallback.get("monto_facturado_usd", 0.0)), 2),
            "estado": "Registrado manualmente",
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
            raise ValueError("No se encontraron facturas en los últimos 95 días.")

        # Ordenar por fecha de factura descendente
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
            "estado": ultima.get("status", "Unknown"),
            "fecha_vencimiento": (ultima.get("dueDate") or "")[:10],
        }
    except Exception as exc:
        print(f"[Aviso] No se pudo leer Azure Billing API ({exc}). Usando fallback.")
        return {
            "origen": "fallback_config",
            "etiqueta": fallback.get("mes_corte", "Corte Manual"),
            "monto_usd": round(float(fallback.get("monto_facturado_usd", 0.0)), 2),
            "estado": "Fallback",
            "fecha_vencimiento": None,
        }


def main():
    with open("config/precios_m365.json", "r", encoding="utf-8") as f:
        config = json.load(f)

    catalogo_skus = config.get("skus", {})
    graph_token = obtener_token("https://graph.microsoft.com/.default")

    # 1. Revisar si la política del dominio deshabilita expiración globalmente
    dominios = graph_get_all("https://graph.microsoft.com/v1.0/domains", graph_token)
    dominio_sin_expiracion = any(
        d.get("passwordValidityPeriodInDays") == 2147483647 for d in dominios
    )

    # 2. Consultar todos los usuarios miembros del directorio (excluye invitados #EXT#)
    users_url = (
        "https://graph.microsoft.com/v1.0/users"
        "?$filter=userType eq 'Member'"
        "&$select=id,accountEnabled,passwordPolicies,assignedLicenses"
        "&$top=999"
    )
    usuarios = graph_get_all(users_url, graph_token)

    total_usuarios = len(usuarios)
    cuentas_activas = sum(1 for u in usuarios if u.get("accountEnabled") is True)
    cuentas_bloqueadas = total_usuarios - cuentas_activas

    if dominio_sin_expiracion:
        pass_nunca_expira = total_usuarios
    else:
        pass_nunca_expira = sum(
            1
            for u in usuarios
            if "DisablePasswordExpiration" in (u.get("passwordPolicies") or "")
        )

    # 3. Consultar inventario de licencias del tenant
    skus_raw = graph_get_all("https://graph.microsoft.com/v1.0/subscribedSkus", graph_token)

    licencias_detalle = []
    costo_asignado_total = 0.0
    costo_comprado_total = 0.0

    for item in skus_raw:
        if item.get("capabilityStatus") not in ("Enabled", "Warning"):
            continue

        part_number = item.get("skuPartNumber", "UNKNOWN")
        compradas = int(item.get("prepaidUnits", {}).get("enabled", 0))
        asignadas = int(item.get("consumedUnits", 0))

        # Omitir licencias gratuitas masivas con 0 usuarios asignados
        if asignadas == 0 and compradas >= 10000:
            continue

        meta = catalogo_skus.get(part_number)
        if not meta:
            print(f"[Aviso] SKU no mapeado en precios_m365.json: {part_number}")
            meta = {
                "nombre": part_number,
                "nombre_corto": part_number,
                "precio_usd": 0.0,
            }

        precio_unit = float(meta.get("precio_usd", 0.0))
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

    # 4. Facturación y auditoría de ciclos
    ultima_factura = obtener_ultima_factura_mca(config.get("factura_manual_fallback", {}))
    diferencia_ciclos = round(costo_asignado_total - ultima_factura["monto_usd"], 2)

    salida = {
        "ultima_actualizacion_utc": datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC"),
        "kpis": {
            "total_usuarios": total_usuarios,
            "cuentas_activas": cuentas_activas,
            "cuentas_bloqueadas": cuentas_bloqueadas,
            "pass_nunca_expira": pass_nunca_expira,
            "costo_real_asignado_usd": costo_asignado_total,
            "costo_licencias_compradas_usd": costo_comprado_total,
        },
        "licencias": licencias_detalle,
        "auditoria_facturacion": {
            "factura": ultima_factura,
            "valor_nomina_digital_usd": costo_asignado_total,
            "valor_comprometido_licencias_usd": costo_comprado_total,
            "diferencia_ciclos_usd": diferencia_ciclos,
        },
    }

    os.makedirs("data", exist_ok=True)
    with open("data/m365_data.json", "w", encoding="utf-8") as out:
        json.dump(salida, out, ensure_ascii=False, indent=2)

    print("Sincronización completada con éxito: data/m365_data.json actualizado.")


if __name__ == "__main__":
    main()
