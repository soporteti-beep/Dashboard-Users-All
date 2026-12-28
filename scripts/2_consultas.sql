-- 1. Traducción únicamente de nombres comerciales oficiales (conserva sku_part_number real)
DROP TABLE IF EXISTS catalogo_nombres_sku;
CREATE TABLE catalogo_nombres_sku (
    sku_part_number TEXT PRIMARY KEY,
    nombre_producto TEXT,
    nombre_corto TEXT,
    es_gratuito INTEGER
);

INSERT INTO catalogo_nombres_sku VALUES
    ('O365_BUSINESS', 'Aplicaciones de Microsoft 365 para negocios', 'M365 Apps', 0),
    ('SMB_APPS', 'Aplicaciones de Microsoft 365 para negocios', 'M365 Apps', 0),
    ('OFFICESUBSCRIPTION', 'Aplicaciones de Microsoft 365 para empresas', 'M365 Apps Emp.', 0),
    ('TEAMS_ESSENTIALS', 'Microsoft Teams Essentials', 'Teams Essentials', 0),
    ('TEAMS_ESSENTIALS_AAD', 'Microsoft Teams Essentials', 'Teams Essentials', 0),
    ('VISIOONLINE_PLAN2', 'Visio Plan 2', 'Visio Plan 2', 0),
    ('VISIOCLIENT', 'Visio Plan 2', 'Visio Plan 2', 0),
    ('PROJECTPROFESSIONAL', 'Planner y Project Plan 3', 'Planner / Project', 0),
    ('FLOW_FREE', 'Microsoft Power Automate Free', 'Power Automate Free', 1),
    ('FABRIC_FREE', 'Microsoft Fabric (Gratis)', 'Fabric Gratis', 1),
    ('POWER_BI_STANDARD', 'Power BI (Gratis)', 'Power BI Gratis', 1);

-- 2. Cuentas de facturación MCA reales
DROP VIEW IF EXISTS vw_cuentas_mca;
CREATE VIEW vw_cuentas_mca AS
SELECT
    cuenta_num,
    'Cuenta MCA #' || cuenta_num AS cuenta_etiqueta,
    COALESCE(GROUP_CONCAT(DISTINCT NULLIF(perfil_nombre, '')), 'Cuenta MCA #' || cuenta_num) AS nombre_consola,
    COUNT(*) AS total_facturas_12m,
    CASE WHEN COUNT(importe_pendiente_usd) > 0 THEN ROUND(SUM(importe_pendiente_usd), 2) ELSE NULL END AS importe_pendiente_usd,
    ROUND(COALESCE(SUM(importe_total_usd), 0), 2) AS total_pagado_12m_usd,
    ROUND(SUM(CASE
        WHEN substr(fecha_factura, 1, 7) = (SELECT valor FROM meta_sync WHERE clave = 'mes_actual_clave')
        THEN importe_total_usd ELSE 0 END
    ), 2) AS cobrado_mes_actual_usd
FROM raw_facturas
GROUP BY cuenta_num
ORDER BY cuenta_num ASC;

-- 3. Historial exacto de facturas y fechas reales de pago
DROP VIEW IF EXISTS vw_historial_pagos;
CREATE VIEW vw_historial_pagos AS
SELECT
    id_factura,
    cuenta_num,
    'Cuenta MCA #' || cuenta_num AS cuenta_etiqueta,
    COALESCE(NULLIF(perfil_nombre, ''), '—') AS perfil_facturacion,
    fecha_factura AS fecha_factura_iso,
    substr(fecha_factura, 1, 7) AS mes_clave,
    CASE WHEN fecha_factura != '' THEN strftime('%d/%m/%Y', fecha_factura) ELSE '—' END AS fecha_factura_fmt,
    CASE WHEN periodo_inicio != '' THEN strftime('%d/%m/%Y', periodo_inicio) ELSE '—' END AS periodo_fmt,
    fecha_pago AS fecha_pago_iso,
    CASE WHEN fecha_pago != '' THEN strftime('%d/%m/%Y', fecha_pago) ELSE '—' END AS fecha_pago_fmt,
    metodo_pago,
    ROUND(subtotal_usd, 2) AS cargos_base_usd,
    ROUND(impuestos_usd, 2) AS impuestos_usd,
    ROUND(reembolso_usd, 2) AS reembolso_usd,
    ROUND(importe_total_usd, 2) AS importe_total_usd,
    importe_pendiente_usd,
    moneda,
    estado_raw,
    CASE
        WHEN estado_raw = 'Paid' AND fecha_pago != '' THEN 'Pagado el ' || strftime('%d/%m/%Y', fecha_pago)
        WHEN estado_raw = 'Paid' THEN 'Pagado'
        WHEN estado_raw = 'Due' AND fecha_vencimiento != '' THEN 'Pendiente · Vence ' || strftime('%d/%m/%Y', fecha_vencimiento)
        WHEN estado_raw = 'Due' THEN 'Pendiente'
        WHEN estado_raw = 'PastDue' AND fecha_vencimiento != '' THEN 'Vencida el ' || strftime('%d/%m/%Y', fecha_vencimiento)
        WHEN estado_raw = 'PastDue' THEN 'Vencida'
        ELSE estado_raw
    END AS estado_consola
FROM raw_facturas
ORDER BY fecha_factura DESC, id_factura DESC;

-- 4. Sumas mensuales exactas por cuenta
DROP VIEW IF EXISTS vw_historial_mensual;
CREATE VIEW vw_historial_mensual AS
SELECT
    substr(fecha_factura, 1, 7) AS mes_clave,
    cuenta_num,
    COUNT(*) AS cantidad_facturas,
    ROUND(SUM(importe_total_usd), 2) AS total_mes_usd
FROM raw_facturas
WHERE fecha_factura != ''
GROUP BY substr(fecha_factura, 1, 7), cuenta_num
ORDER BY mes_clave ASC, cuenta_num ASC;

-- 5. Fechas reales reportadas por Azure Billing API + Microsoft Graph (/directory/subscriptions)
DROP VIEW IF EXISTS vw_proximos_cortes;
CREATE VIEW vw_proximos_cortes AS
SELECT
    s.cuenta_num,
    'Cuenta MCA #' || s.cuenta_num AS cuenta_etiqueta,
    COALESCE(NULLIF(s.perfil_nombre, ''), '—') AS perfil_nombre,
    COALESCE(NULLIF(s.producto, ''), s.sub_id) AS producto,
    COALESCE(s.cantidad, g.total_licencias) AS cantidad,
    CASE
        WHEN UPPER(s.frecuencia_raw) LIKE '%P1Y%' OR UPPER(s.frecuencia_raw) LIKE '%ANNUAL%' THEN 'Anual'
        WHEN UPPER(s.frecuencia_raw) LIKE '%P1M%' OR UPPER(s.frecuencia_raw) LIKE '%MONTH%' THEN 'Mensual'
        ELSE COALESCE(NULLIF(s.frecuencia_raw, ''), '—')
    END AS frecuencia,
    COALESCE(NULLIF(s.proxima_fecha_corte, ''), NULLIF(g.next_lifecycle_date, ''), NULLIF(s.fecha_fin_termino, '')) AS fecha_corte_iso,
    strftime('%d/%m/%Y', COALESCE(NULLIF(s.proxima_fecha_corte, ''), NULLIF(g.next_lifecycle_date, ''), NULLIF(s.fecha_fin_termino, ''))) AS fecha_corte_fmt,
    s.monto_ciclo_usd AS monto_api_usd,
    s.moneda,
    CASE
        WHEN s.proxima_fecha_corte != '' THEN 'Próximo corte (Azure API)'
        WHEN COALESCE(g.next_lifecycle_date, '') != '' AND g.next_lifecycle_date != COALESCE(s.fecha_fin_termino, '') THEN 'Ciclo suscripción (Graph API)'
        ELSE 'Fin de término (API)'
    END AS origen_fecha
FROM raw_suscripciones_mca s
LEFT JOIN raw_suscripciones_graph g
    ON g.commerce_sub_id != '' AND LOWER(g.commerce_sub_id) = LOWER(s.sub_id)
WHERE COALESCE(NULLIF(s.proxima_fecha_corte, ''), NULLIF(g.next_lifecycle_date, ''), NULLIF(s.fecha_fin_termino, '')) IS NOT NULL

UNION ALL

SELECT
    0 AS cuenta_num,
    'Microsoft Graph' AS cuenta_etiqueta,
    CASE WHEN g.es_prueba = 1 THEN 'Suscripción de prueba (Entra ID)' ELSE 'Suscripción Tenant (Entra ID)' END AS perfil_nombre,
    COALESCE(c.nombre_producto, NULLIF(g.sku_part_number, ''), g.graph_sub_id) AS producto,
    g.total_licencias AS cantidad,
    CASE WHEN g.es_prueba = 1 THEN 'Prueba' ELSE g.estado END AS frecuencia,
    g.next_lifecycle_date AS fecha_corte_iso,
    strftime('%d/%m/%Y', g.next_lifecycle_date) AS fecha_corte_fmt,
    NULL AS monto_api_usd,
    '' AS moneda,
    'Ciclo suscripción (Graph API)' AS origen_fecha
FROM raw_suscripciones_graph g
LEFT JOIN catalogo_nombres_sku c ON g.sku_part_number = c.sku_part_number
WHERE g.next_lifecycle_date != ''
  AND COALESCE(c.es_gratuito, 0) = 0
  AND (
      g.commerce_sub_id = ''
      OR NOT EXISTS (
          SELECT 1 FROM raw_suscripciones_mca s
          WHERE LOWER(s.sub_id) = LOWER(g.commerce_sub_id)
      )
  )

UNION ALL

SELECT
    f.cuenta_num,
    'Cuenta MCA #' || f.cuenta_num AS cuenta_etiqueta,
    COALESCE(NULLIF(f.perfil_nombre, ''), '—') AS perfil_nombre,
    'Factura pendiente ' || f.id_factura AS producto,
    NULL AS cantidad,
    'Vencimiento factura' AS frecuencia,
    f.fecha_vencimiento AS fecha_corte_iso,
    strftime('%d/%m/%Y', f.fecha_vencimiento) AS fecha_corte_fmt,
    f.importe_pendiente_usd AS monto_api_usd,
    f.moneda,
    'Factura abierta (API)' AS origen_fecha
FROM raw_facturas f
WHERE f.estado_raw IN ('Due', 'PastDue') AND f.fecha_vencimiento != ''
ORDER BY fecha_corte_iso ASC;

-- 6. KPIs del directorio Microsoft Entra ID
DROP VIEW IF EXISTS vw_kpis_directorio;
CREATE VIEW vw_kpis_directorio AS
SELECT
    COUNT(*) AS total_usuarios,
    COALESCE(SUM(activo), 0) AS cuentas_activas,
    COUNT(*) - COALESCE(SUM(activo), 0) AS cuentas_bloqueadas,
    COALESCE(SUM(pass_no_expira), 0) AS pass_nunca_expira,
    (SELECT COALESCE(SUM(compradas), 0) FROM raw_skus) AS total_licencias_compradas,
    (SELECT COALESCE(SUM(asignadas), 0) FROM raw_skus) AS total_licencias_asignadas
FROM raw_usuarios;

-- 7. Licencias exactas reportadas por Microsoft Graph (/subscribedSkus)
DROP VIEW IF EXISTS vw_licencias_consola;
CREATE VIEW vw_licencias_consola AS
SELECT
    s.sku_part_number,
    COALESCE(c.nombre_producto, s.sku_part_number) AS producto,
    COALESCE(c.nombre_corto, s.sku_part_number) AS nombre_corto,
    SUM(s.compradas) AS compradas,
    SUM(s.suspendidas) AS suspendidas,
    SUM(s.asignadas) AS asignadas,
    MAX(SUM(s.compradas) - SUM(s.asignadas), 0) AS disponibles
FROM raw_skus s
LEFT JOIN catalogo_nombres_sku c ON s.sku_part_number = c.sku_part_number
GROUP BY s.sku_part_number, COALESCE(c.nombre_producto, s.sku_part_number), COALESCE(c.nombre_corto, s.sku_part_number)
ORDER BY asignadas DESC, compradas DESC;

-- 8. Departamentos exactos desde Microsoft Entra ID
DROP VIEW IF EXISTS vw_departamentos;
CREATE VIEW vw_departamentos AS
SELECT
    COALESCE(NULLIF(departamento, ''), 'Sin informar en Entra ID') AS departamento,
    COUNT(*) AS usuarios,
    COALESCE(SUM(activo), 0) AS activos
FROM raw_usuarios
GROUP BY COALESCE(NULLIF(departamento, ''), 'Sin informar en Entra ID')
ORDER BY usuarios DESC, departamento ASC;

-- 9. Directorio de usuarios
DROP VIEW IF EXISTS vw_usuarios;
CREATE VIEW vw_usuarios AS
SELECT
    COALESCE(NULLIF(u.nombre, ''), u.correo) AS nombre,
    u.correo,
    COALESCE(NULLIF(u.departamento, ''), 'Sin informar en Entra ID') AS departamento,
    u.cargo,
    u.activo,
    CASE WHEN u.activo = 1 THEN 'Activo' ELSE 'Bloqueado' END AS estado_texto,
    u.pass_no_expira,
    COUNT(ul.sku_id) AS cantidad_licencias,
    COALESCE(GROUP_CONCAT(COALESCE(c.nombre_producto, s.sku_part_number), ' | '), '') AS licencias_lista
FROM raw_usuarios u
LEFT JOIN raw_usuario_licencias ul ON u.user_id = ul.user_id
LEFT JOIN raw_skus s ON ul.sku_id = s.sku_id
LEFT JOIN catalogo_nombres_sku c ON s.sku_part_number = c.sku_part_number
GROUP BY u.user_id
ORDER BY cantidad_licencias DESC, u.nombre ASC;
