import os
import sqlite3
from datetime import datetime, timedelta, timezone
import requests

TENANT_ID = os.environ["M365_TENANT_ID"]
CLIENT_ID = os.environ["M365_CLIENT_ID"]
CLIENT_SECRET = os.environ["M365_CLIENT_SECRET"]

DB_PATH = "data/m365.db"
TZ_COLOMBIA = timezone(timedelta(hours=-5))


def limpiar_billing_id(raw_id: str) -> str:
    limpio = raw_id.strip().rstrip("/")
    if "/billingAccounts/" in limpio:
        limpio = limpio.split("/billingAccounts/")[-1].split("/")[0]
    return limpio


def limpiar_ultimo_segmento(raw_path: str) -> str:
    return (raw_path or "").strip().rstrip("/").split("/")[-1]


def obtener_cuentas_mca() -> list:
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


def get_paginado(url_inicial: str, token: str) -> list:
    headers = {"Authorization": f"Bearer {token}"}
    elementos = []
    url = url_inicial
    while url:
        resp = requests.get(url, headers=headers, timeout=30)
        resp.raise_for_status()
        data = resp.json()
        elementos.extend(data.get("value") or [])
        url = data.get("@odata.nextLink") or data.get("nextLink")
    return elementos


def inicializar_bd(conn: sqlite3.Connection):
    conn.executescript("""
        DROP TABLE IF EXISTS meta_sync;
        DROP TABLE IF EXISTS raw_skus;
        DROP TABLE IF EXISTS raw_suscripciones_graph;
        DROP TABLE IF EXISTS raw_usuarios;
        DROP TABLE IF EXISTS raw_usuario_licencias;
        DROP TABLE IF EXISTS raw_facturas;
        DROP TABLE IF EXISTS raw_suscripciones_mca;

        CREATE TABLE meta_sync (
            clave TEXT PRIMARY KEY,
            valor TEXT
        );

        CREATE TABLE raw_skus (
            sku_id TEXT PRIMARY KEY,
            sku_part_number TEXT,
            compradas INTEGER,
            suspendidas INTEGER,
            asignadas INTEGER
        );

        CREATE TABLE raw_suscripciones_graph (
            graph_sub_id TEXT PRIMARY KEY,
            commerce_sub_id TEXT,
            sku_id TEXT,
            sku_part_number TEXT,
            total_licencias INTEGER,
            es_prueba INTEGER,
            estado TEXT,
            fecha_creacion TEXT,
            next_lifecycle_date TEXT
        );

        CREATE TABLE raw_usuarios (
            user_id TEXT PRIMARY KEY,
            nombre TEXT,
            correo TEXT,
            departamento TEXT,
            cargo TEXT,
            activo INTEGER,
            pass_no_expira INTEGER
        );

        CREATE TABLE raw_usuario_licencias (
            user_id TEXT,
            sku_id TEXT
        );

        CREATE TABLE raw_facturas (
            id_factura TEXT PRIMARY KEY,
            cuenta_num INTEGER,
            cuenta_id TEXT,
            perfil_id TEXT,
            perfil_nombre TEXT,
            fecha_factura TEXT,
            periodo_inicio TEXT,
            periodo_fin TEXT,
            fecha_vencimiento TEXT,
            fecha_pago TEXT,
            metodo_pago TEXT,
            estado_raw TEXT,
            subtotal_usd REAL,
            impuestos_usd REAL,
            reembolso_usd REAL,
            importe_total_usd REAL,
            importe_pendiente_usd REAL,
            moneda TEXT
        );

        CREATE TABLE raw_suscripciones_mca (
            sub_id TEXT PRIMARY KEY,
            cuenta_num INTEGER,
            perfil_id TEXT,
            perfil_nombre TEXT,
            producto TEXT,
            cantidad INTEGER,
            frecuencia_raw TEXT,
            fecha_inicio TEXT,
            proxima_fecha_corte TEXT,
            fecha_fin_termino TEXT,
            monto_ciclo_usd REAL,
            moneda TEXT,
            estado TEXT
        );
    """)


def extraer_graph_a_sqlite(conn: sqlite3.Connection):
    token = obtener_token("https://graph.microsoft.com/.default")

    dominios = get_paginado("https://graph.microsoft.com/v1.0/domains", token)
    dominio_sin_exp = any(
        d.get("passwordValidityPeriodInDays") == 2147483647 for d in dominios
    )

    skus = get_paginado("https://graph.microsoft.com/v1.0/subscribedSkus", token)
    for item in skus:
        if item.get("capabilityStatus") not in ("Enabled", "Warning"):
            continue
        prepaid = item.get("prepaidUnits") or {}
        compradas = int(prepaid.get("enabled", 0))
        suspendidas = int(prepaid.get("suspended", 0))
        asignadas = int(item.get("consumedUnits", 0))
        if compradas == 0 and suspendidas == 0 and asignadas == 0:
            continue
        if asignadas == 0 and compradas >= 10000:
            continue

        conn.execute(
            "INSERT OR REPLACE INTO raw_skus VALUES (?, ?, ?, ?, ?)",
            (
                item.get("skuId"),
                item.get("skuPartNumber") or "",
                compradas,
                suspendidas,
                asignadas,
            ),
        )

    # Suscripciones comerciales en Microsoft Graph (/v1.0/directory/subscriptions)
    try:
        subs_graph = get_paginado(
            "https://graph.microsoft.com/v1.0/directory/subscriptions", token
        )
        guardadas_graph = 0
        for sub in subs_graph:
            estado = str(sub.get("status") or "").strip()
            if estado not in ("Enabled", "Warning"):
                continue
            total_lic = int(sub.get("totalLicenses") or 0)
            if total_lic <= 0 or total_lic >= 10000:
                continue

            conn.execute(
                "INSERT OR REPLACE INTO raw_suscripciones_graph VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                (
                    str(sub.get("id") or f"gsub_{guardadas_graph}").strip(),
                    str(sub.get("commerceSubscriptionId") or "").strip(),
                    str(sub.get("skuId") or "").strip(),
                    str(sub.get("skuPartNumber") or "").strip(),
                    total_lic,
                    1 if sub.get("isTrial") else 0,
                    estado,
                    str(sub.get("createdDateTime") or "")[:10],
                    str(sub.get("nextLifecycleDateTime") or "")[:10],
                ),
            )
            guardadas_graph += 1
        print(f"[Info] Suscripciones extraídas de Graph (/directory/subscriptions): {guardadas_graph}")
    except Exception as exc:
        print(f"[Aviso] No se pudo consultar /v1.0/directory/subscriptions: {exc}")

    users_url = (
        "https://graph.microsoft.com/v1.0/users"
        "?$select=id,displayName,userPrincipalName,userType,accountEnabled,"
        "passwordPolicies,assignedLicenses,department,jobTitle&$top=999"
    )
    usuarios = get_paginado(users_url, token)

    for u in usuarios:
        upn = u.get("userPrincipalName") or ""
        if u.get("userType") != "Member" or "#EXT#" in upn:
            continue

        uid = u.get("id")
        activo = 1 if u.get("accountEnabled") else 0
        sin_exp = 1 if (
            dominio_sin_exp or "DisablePasswordExpiration" in (u.get("passwordPolicies") or "")
        ) else 0

        conn.execute(
            "INSERT OR REPLACE INTO raw_usuarios VALUES (?, ?, ?, ?, ?, ?, ?)",
            (
                uid,
                (u.get("displayName") or "").strip(),
                upn,
                (u.get("department") or "").strip(),
                (u.get("jobTitle") or "").strip(),
                activo,
                sin_exp,
            ),
        )

        for lic in u.get("assignedLicenses", []):
            if lic.get("skuId"):
                conn.execute(
                    "INSERT INTO raw_usuario_licencias VALUES (?, ?)",
                    (uid, lic.get("skuId")),
                )


def obtener_pago_real_api(billing_id: str, inv_name: str, props: dict, headers: dict) -> tuple:
    """Devuelve únicamente fecha y método registrados en properties.payments (sin fallbacks)."""
    payments = props.get("payments") or []

    if not payments and inv_name:
        try:
            url_det = (
                f"https://management.azure.com/providers/Microsoft.Billing/"
                f"billingAccounts/{billing_id}/invoices/{inv_name}?api-version=2024-04-01"
            )
            r_det = requests.get(url_det, headers=headers, timeout=15)
            if r_det.ok:
                payments = (r_det.json().get("properties") or {}).get("payments") or []
        except Exception:
            pass

    pagos_validos = [
        p for p in payments
        if isinstance(p, dict) and str(p.get("date") or "").strip()
    ]
    if not pagos_validos:
        return "", ""

    pagos_validos.sort(key=lambda p: str(p.get("date") or ""))
    ult = pagos_validos[-1]
    fecha_pago = str(ult.get("date") or "")[:10]
    metodo = str(ult.get("paymentMethodFamily") or ult.get("paymentType") or "").strip()
    return fecha_pago, metodo


def descargar_facturas_12_meses(billing_id: str, headers: dict, hoy_date) -> list:
    por_id = {}
    for i in range(4):
        fin = hoy_date - timedelta(days=92 * i)
        inicio = hoy_date - timedelta(days=92 * (i + 1))
        next_url = (
            f"https://management.azure.com/providers/Microsoft.Billing/"
            f"billingAccounts/{billing_id}/invoices"
            f"?api-version=2024-04-01&periodStartDate={inicio}&periodEndDate={fin}"
        )
        while next_url:
            resp = requests.get(next_url, headers=headers, timeout=30)
            if resp.status_code == 400 and i == 0 and not por_id:
                url_fb = (
                    f"https://management.azure.com/providers/Microsoft.Billing/"
                    f"billingAccounts/{billing_id}/invoices?api-version=2024-04-01"
                )
                while url_fb:
                    r_fb = requests.get(url_fb, headers=headers, timeout=30)
                    r_fb.raise_for_status()
                    d_fb = r_fb.json()
                    for it in d_fb.get("value") or []:
                        por_id[it.get("name")] = it
                    url_fb = d_fb.get("nextLink") or d_fb.get("@odata.nextLink")
                return list(por_id.values())

            if resp.status_code in (401, 403):
                raise PermissionError(
                    f"Error {resp.status_code} de permisos IAM en Cuenta {billing_id}"
                )

            resp.raise_for_status()
            data = resp.json()
            for it in data.get("value") or []:
                por_id[it.get("name")] = it
            next_url = data.get("nextLink") or data.get("@odata.nextLink")

    return list(por_id.values())


def extraer_suscripciones_mca(conn: sqlite3.Connection, idx: int, billing_id: str, headers: dict):
    """Guarda únicamente los campos reales devueltos por Azure billingSubscriptions."""
    for api_ver in ("2024-04-01", "2020-05-01"):
        next_url = (
            f"https://management.azure.com/providers/Microsoft.Billing/"
            f"billingAccounts/{billing_id}/billingSubscriptions?api-version={api_ver}"
        )
        try:
            items = []
            ok = False
            while next_url:
                resp = requests.get(next_url, headers=headers, timeout=30)
                if not resp.ok:
                    break
                ok = True
                data = resp.json()
                items.extend(data.get("value") or [])
                next_url = data.get("nextLink") or data.get("@odata.nextLink")

            if not ok:
                continue

            guardadas = 0
            for sub in items:
                props = sub.get("properties") or {}
                estado = str(props.get("status") or props.get("subscriptionStatus") or "").strip()
                if estado.lower() in ("deleted", "cancelled", "canceled", "expired", "disabled"):
                    continue

                frec_raw = str(props.get("billingFrequency") or props.get("termDuration") or "").strip()
                f_inicio = str(props.get("termStartDate") or props.get("purchaseDate") or "")[:10]
                f_fin = str(props.get("termEndDate") or "")[:10]
                prox_corte = str(props.get("nextBillingDate") or "")[:10]

                monto_raw = (
                    (props.get("nextBillingCycleDetails") or {}).get("amount")
                    or props.get("amount")
                    or props.get("lastMonthCharges")
                )
                monto_val = None
                moneda = ""
                if isinstance(monto_raw, dict) and monto_raw.get("value") is not None:
                    try:
                        monto_val = round(float(monto_raw["value"]), 2)
                        moneda = str(monto_raw.get("currency") or "").strip()
                    except (ValueError, TypeError):
                        monto_val = None
                        moneda = ""
                elif isinstance(monto_raw, (int, float)):
                    monto_val = round(float(monto_raw), 2)

                qty_raw = props.get("quantity")
                cantidad = int(qty_raw) if isinstance(qty_raw, (int, float)) else None

                perfil_id = limpiar_ultimo_segmento(props.get("billingProfileId") or "")
                perfil_nom = str(props.get("billingProfileDisplayName") or "").strip()
                producto = str(
                    props.get("displayName")
                    or props.get("skuDescription")
                    or props.get("productName")
                    or ""
                ).strip()

                conn.execute(
                    "INSERT OR REPLACE INTO raw_suscripciones_mca VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    (
                        str(sub.get("name") or f"sub_{idx}_{guardadas}").strip(),
                        idx,
                        perfil_id,
                        perfil_nom,
                        producto,
                        cantidad,
                        frec_raw,
                        f_inicio,
                        prox_corte,
                        f_fin,
                        monto_val,
                        moneda,
                        estado,
                    ),
                )
                guardadas += 1

            print(f"[Info] Suscripciones MCA extraídas en Cuenta #{idx}: {guardadas}")
            break
        except Exception as exc:
            print(f"[Aviso] No se leyeron suscripciones MCA ({api_ver}) en Cuenta #{idx}: {exc}")


def extraer_billing_a_sqlite(conn: sqlite3.Connection):
    cuentas = obtener_cuentas_mca()
    if not cuentas:
        print("[Aviso] No hay IDs de cuentas MCA configurados en variables de entorno.")
        return

    arm_token = obtener_token("https://management.azure.com/.default")
    headers = {"Authorization": f"Bearer {arm_token}"}
    hoy_utc = datetime.now(timezone.utc).date()

    for idx, billing_id in enumerate(cuentas, start=1):
        try:
            facturas = descargar_facturas_12_meses(billing_id, headers, hoy_utc)
            for inv in facturas:
                props = inv.get("properties") or {}
                status_raw = str(props.get("status") or "").strip()
                if status_raw == "Void" or props.get("invoiceType") == "CreditNote":
                    continue

                inv_id = str(inv.get("name") or "").strip()
                sub_obj = props.get("subTotal") or props.get("billedAmount") or props.get("totalAmount") or {}
                tax_obj = props.get("taxAmount") or {}
                tot_obj = props.get("totalAmount") or props.get("billedAmount") or sub_obj
                due_obj = props.get("amountDue")

                subtotal = round(float(sub_obj.get("value", 0.0)), 2)
                impuestos = round(float(tax_obj.get("value", 0.0)), 2)
                importe_total = round(float(tot_obj.get("value", subtotal)), 2)
                reembolso = round(importe_total - (subtotal + impuestos), 2)
                if abs(reembolso) < 0.02:
                    reembolso = 0.0

                if isinstance(due_obj, dict) and due_obj.get("value") is not None:
                    pendiente = round(float(due_obj["value"]), 2)
                else:
                    pendiente = 0.0 if status_raw == "Paid" else None

                moneda = str(tot_obj.get("currency") or sub_obj.get("currency") or "").strip()
                fecha_pago, metodo_pago = obtener_pago_real_api(
                    billing_id, inv_id, props, headers
                )

                perfil_id = limpiar_ultimo_segmento(props.get("billingProfileId") or "")
                perfil_nom = str(props.get("billingProfileDisplayName") or "").strip()

                conn.execute(
                    """INSERT OR REPLACE INTO raw_facturas VALUES (
                        ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
                    )""",
                    (
                        inv_id,
                        idx,
                        billing_id,
                        perfil_id,
                        perfil_nom,
                        str(props.get("invoiceDate") or "")[:10],
                        str(props.get("invoicePeriodStartDate") or "")[:10],
                        str(props.get("invoicePeriodEndDate") or "")[:10],
                        str(props.get("dueDate") or "")[:10],
                        fecha_pago,
                        metodo_pago,
                        status_raw,
                        subtotal,
                        impuestos,
                        reembolso,
                        importe_total,
                        pendiente,
                        moneda,
                    ),
                )
            print(f"[Info] Facturas extraídas en Cuenta #{idx}: {len(facturas)}")
        except Exception as exc:
            print(f"[Aviso Facturación] Cuenta #{idx}: {exc}")

        extraer_suscripciones_mca(conn, idx, billing_id, headers)


def main():
    os.makedirs("data", exist_ok=True)
    ahora_utc = datetime.now(timezone.utc)
    ahora_col = ahora_utc.astimezone(TZ_COLOMBIA)

    with sqlite3.connect(DB_PATH) as conn:
        inicializar_bd(conn)
        conn.execute(
            "INSERT INTO meta_sync VALUES ('ultima_actualizacion_col', ?)",
            (ahora_col.strftime("%d/%m/%Y %I:%M %p (Colombia)"),),
        )
        conn.execute(
            "INSERT INTO meta_sync VALUES ('mes_actual_clave', ?)",
            (ahora_col.strftime("%Y-%m"),),
        )
        extraer_graph_a_sqlite(conn)
        extraer_billing_a_sqlite(conn)
        conn.commit()

    print(f"Paso 1 completado: SQLite actualizado estrictamente desde API en {DB_PATH}")


if __name__ == "__main__":
    main()
