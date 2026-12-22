-- 1. Catálogo limpio de nombres oficiales (sin precios inventados)
DROP TABLE IF EXISTS catalogo_nombres_sku;
CREATE TABLE catalogo_nombres_sku (
    sku_part_number TEXT PRIMARY KEY,
    nombre_producto TEXT,
    es_pago INTEGER
);

INSERT INTO catalogo_nombres_sku VALUES
    ('O365_BUSINESS', 'Aplicaciones de Microsoft 365 para negocios', 1),
    ('SMB_APPS', 'Aplicaciones de Microsoft 365 para negocios', 1),
    ('OFFICESUBSCRIPTION', 'Aplicaciones de Microsoft 365 para empresas', 1),
    ('TEAMS_ESSENTIALS', 'Microsoft Teams Essentials', 1),
    ('TEAMS_ESSENTIALS_AAD', 'Microsoft Teams Essentials', 1),
    ('VISIOONLINE_PLAN2', 'Visio Plan 2', 1),
    ('VISIOCLIENT', 'Visio Plan 2', 1),
    ('PROJECTPROFESSIONAL', 'Planner y Project Plan 3', 1),
    ('FLOW_FREE', 'Microsoft Power Automate Free', 0),
    ('FABRIC_FREE', 'Microsoft Fabric (Gratis)', 0),
    ('POWER_BI_STANDARD', 'Power BI (Gratis)', 0);

-- 2. Vista de resumen por cada Cuenta de Facturación MCA (igual al selector de la consola)
DROP VIEW IF EXISTS vw_cuentas_mca;
CREATE VIEW vw_cuentas_mca AS
SELECT
    cuenta_num,
    'Cuenta MCA #' || cuenta_num AS cuenta_etiqueta,
    GROUP_CONCAT(DISTINCT perfil_nombre) AS nombre_consola,
    COUNT(*) AS total_facturas_12m,
    ROUND(SUM(importe_pendiente_usd), 2) AS importe_pendiente_usd,
    ROUND(SUM(importe_total_usd), 2) AS total_pagado_12m_usd,
    ROUND(SUM(CASE
        WHEN substr(fecha_factura, 1, 7) = (SELECT valor FROM meta_sync WHERE clave = 'mes_actual_clave')
        THEN importe_total_usd ELSE 0 END
    ), 2) AS cobrado_mes_actual_usd
FROM raw_facturas
GROUP BY cuenta_num
ORDER BY cuenta_num ASC;

-- 3. Vista de Historial de Facturas y Fechas Exactas de Pago (idéntica a Facturas y pagos)
DROP VIEW IF EXISTS vw_historial_pagos;
CREATE VIEW vw_historial_pagos AS
SELECT
    id_factura,
    cuenta_num,
    'Cuenta MCA #' || cuenta_num AS cuenta_etiqueta,
    perfil_nombre AS perfil_facturacion,
    fecha_factura AS fecha_factura_iso,
    substr(fecha_factura, 1, 7) AS mes_clave,
    CASE WHEN fecha_factura != '' THEN strftime('%d/%m/%Y', fecha_factura) ELSE '—' END AS fecha_factura_fmt,
    CASE WHEN periodo_inicio != '' THEN strftime('%d/%m/%Y', periodo_inicio) ELSE strftime('%d/%m/%Y', fecha_factura) END AS periodo_fmt,
    fecha_pago AS fecha_pago_iso,
    CASE WHEN fecha_pago != '' THEN strftime('%d/%m/%Y', fecha_pago) ELSE '—' END AS fecha_pago_fmt,
    ROUND(subtotal_usd, 2) AS cargos_base_usd,
    ROUND(reembolso_usd, 2) AS reembolso_usd,
    ROUND(importe_total_usd, 2) AS importe_total_usd,
    ROUND(importe_pendiente_usd, 2) AS importe_pendiente_usd,
    moneda,
    estado_raw,
    CASE
        WHEN estado_raw = 'Paid' AND fecha_pago != '' THEN 'Pagado el ' || strftime('%d/%m/%Y', fecha_pago)
        WHEN estado_raw = 'Paid' THEN 'Pagado'
        WHEN estado_raw = 'Due' AND fecha_vencimiento != '' THEN 'Pendiente · Vence ' || strftime('%d/%m/%Y', fecha_vencimiento)
        WHEN estado_raw = 'PastDue' AND fecha_vencimiento != '' THEN 'Vencida el ' || strftime('%d/%m/%Y', fecha_vencimiento)
        ELSE estado_raw
    END AS estado_consola
FROM raw_facturas
ORDER BY fecha_factura DESC, id_factura DESC;

-- 4. Vista de Pagos Agrupados por Mes Calendario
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

-- 5. Vista de Siguientes Fechas de Corte (usa suscripciones reales MCA o ciclo de facturas)
DROP VIEW IF EXISTS vw_proximos_cortes;
CREATE VIEW vw_proximos_cortes AS
WITH ultimas_por_perfil AS (
    SELECT
        f.cuenta_num,
        f.perfil_id,
        f.perfil_nombre,
        f.id_factura,
        f.fecha_factura,
        f.importe_total_usd,
        f.moneda,
        COUNT(*) OVER (PARTITION BY f.cuenta_num, f.perfil_id) AS facturas_en_12m,
        ROW_NUMBER() OVER (PARTITION BY f.cuenta_num, f.perfil_id ORDER BY f.fecha_factura DESC) AS rn
    FROM raw_facturas f
),
cortes_por_ciclo AS (
    SELECT
        u.cuenta_num,
        'Cuenta MCA #' || u.cuenta_num AS cuenta_etiqueta,
        u.perfil_nombre,
        'Renovación perfil (' || u.id_factura || ')' AS producto,
        NULL AS cantidad,
        CASE
            WHEN u.facturas_en_12m <= 2 AND u.fecha_factura < date('now', '-45 days') THEN 'Anual / Periódico'
            ELSE 'Mensual'
        END AS frecuencia,
        CASE
            WHEN u.facturas_en_12m <= 2 AND u.fecha_factura < date('now', '-45 days') THEN date(u.fecha_factura, '+1 year')
            WHEN date(u.fecha_factura, '+1 month') >= date('now') THEN date(u.fecha_factura, '+1 month')
            ELSE date(u.fecha_factura, '+2 months')
        END AS fecha_corte_iso,
        ROUND(u.importe_total_usd, 2) AS monto_estimado_usd,
        u.moneda,
        'Ciclo de facturación' AS origen_fecha
    FROM ultimas_por_perfil u
    WHERE u.rn = 1
      AND NOT EXISTS (
          SELECT 1 FROM raw_suscripciones_mca s
          WHERE s.cuenta_num = u.cuenta_num
            AND s.perfil_id = u.perfil_id
            AND s.proxima_fecha_corte != ''
      )
)
SELECT
    s.cuenta_num,
    'Cuenta MCA #' || s.cuenta_num AS cuenta_etiqueta,
    s.perfil_nombre,
    s.producto,
    s.cantidad,
    s.frecuencia,
    s.proxima_fecha_corte AS fecha_corte_iso,
    strftime('%d/%m/%Y', s.proxima_fecha_corte) AS fecha_corte_fmt,
    CASE
        WHEN s.monto_ciclo_usd > 0 THEN ROUND(s.monto_ciclo_usd, 2)
        WHEN (SELECT COUNT(*) FROM raw_suscripciones_mca s2
              WHERE s2.cuenta_num = s.cuenta_num AND s2.perfil_id = s.perfil_id) = 1
        THEN COALESCE(
            (SELECT ROUND(f2.importe_total_usd, 2) FROM raw_facturas f2
             WHERE f2.cuenta_num = s.cuenta_num AND f2.perfil_id = s.perfil_id
             ORDER BY f2.fecha_factura DESC LIMIT 1), 0.0)
        ELSE 0.0
    END AS monto_estimado_usd,
    s.moneda,
    'Suscripción activa' AS origen_fecha
FROM raw_suscripciones_mca s
WHERE s.proxima_fecha_corte != ''

UNION ALL

SELECT
    c.cuenta_num,
    c.cuenta_etiqueta,
    c.perfil_nombre,
    c.producto,
    c.cantidad,
    c.frecuencia,
    c.fecha_corte_iso,
    strftime('%d/%m/%Y', c.fecha_corte_iso) AS fecha_corte_fmt,
    c.monto_estimado_usd,
    c.moneda,
    c.origen_fecha
FROM cortes_por_ciclo c
ORDER BY fecha_corte_iso ASC;

-- 6. Vista de KPIs Técnicos del Directorio Entra ID
DROP VIEW IF EXISTS vw_kpis_directorio;
CREATE VIEW vw_kpis_directorio AS
SELECT
    COUNT(*) AS total_usuarios,
    COALESCE(SUM(activo), 0) AS cuentas_activas,
    COUNT(*) - COALESCE(SUM(activo), 0) AS cuentas_bloqueadas,
    COALESCE(SUM(pass_no_expira), 0) AS pass_nunca_expira,
    (SELECT COALESCE(SUM(s.compradas), 0)
     FROM raw_skus s LEFT JOIN catalogo_nombres_sku c ON s.sku_part_number = c.sku_part_number
     WHERE COALESCE(c.es_pago, 1) = 1) AS licencias_pago_compradas,
    (SELECT COALESCE(SUM(s.asignadas), 0)
     FROM raw_skus s LEFT JOIN catalogo_nombres_sku c ON s.sku_part_number = c.sku_part_number
     WHERE COALESCE(c.es_pago, 1) = 1) AS licencias_pago_asignadas
FROM raw_usuarios;

-- 7. Vista de Inventario de Licencias en Consola
DROP VIEW IF EXISTS vw_licencias_consola;
CREATE VIEW vw_licencias_consola AS
SELECT
    COALESCE(c.nombre_producto, s.sku_part_number) AS producto,
    COALESCE(c.es_pago, 1) AS es_pago,
    SUM(s.compradas) AS compradas,
    SUM(s.asignadas) AS asignadas,
    MAX(SUM(s.compradas) - SUM(s.asignadas), 0) AS disponibles
FROM raw_skus s
LEFT JOIN catalogo_nombres_sku c ON s.sku_part_number = c.sku_part_number
GROUP BY COALESCE(c.nombre_producto, s.sku_part_number), COALESCE(c.es_pago, 1)
ORDER BY es_pago DESC, asignadas DESC;

-- 8. Vista de Directorio de Usuarios con sus Licencias
DROP VIEW IF EXISTS vw_usuarios;
CREATE VIEW vw_usuarios AS
SELECT
    u.nombre,
    u.correo,
    u.departamento,
    u.cargo,
    u.activo,
    CASE WHEN u.activo = 1 THEN 'Activo' ELSE 'Bloqueado' END AS estado_texto,
    COUNT(ul.sku_id) AS cantidad_licencias,
    COALESCE(SUM(COALESCE(c.es_pago, 1)), 0) AS licencias_de_pago,
    COALESCE(GROUP_CONCAT(COALESCE(c.nombre_producto, s.sku_part_number), ' | '), '') AS licencias_lista
FROM raw_usuarios u
LEFT JOIN raw_usuario_licencias ul ON u.user_id = ul.user_id
LEFT JOIN raw_skus s ON ul.sku_id = s.sku_id
LEFT JOIN catalogo_nombres_sku c ON s.sku_part_number = c.sku_part_number
GROUP BY u.user_id
ORDER BY licencias_de_pago DESC, u.nombre ASC;
