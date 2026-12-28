const MESES_ES = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"];
const CHART_COLORS = ["#0078d4", "#7c3aed", "#0d9488", "#d97706", "#db2777"];

let dbData = null;
let selectedAccount = "ALL";
let userFilter = "all";

let monthlyChart = null;
let licenseChart = null;
let statusChart = null;

function fmtMoney(val, mon = "USD") {
    if (val === null || val === undefined || Number.isNaN(Number(val))) return "—";
    const n = Number(val);
    const sign = n < 0 ? "-" : "";
    const cur = mon ? ` ${mon}` : "";
    return `${sign}$${Math.abs(n).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}${cur}`;
}

function fmtMes(ym) {
    if (!ym || !ym.includes("-")) return ym || "—";
    const [y, m] = ym.split("-");
    return `${MESES_ES[parseInt(m, 10) - 1] || m} ${y}`;
}

function esc(str) {
    return String(str ?? "")
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;");
}

function renderAccountTabs() {
    const cuentas = dbData.cuentas_mca || [];
    const totalFacs = (dbData.historial_pagos || []).length;
    const box = document.getElementById("accountTabs");

    let html = `<button class="acc-tab ${selectedAccount === "ALL" ? "active" : ""}" data-acc="ALL">
        Todas las cuentas <span class="tab-count">${totalFacs}</span>
    </button>`;

    cuentas.forEach(c => {
        const active = String(selectedAccount) === String(c.cuenta_num) ? "active" : "";
        html += `<button class="acc-tab ${active}" data-acc="${c.cuenta_num}">
            ${esc(c.nombre_consola)} <span class="tab-count">${c.total_facturas_12m}</span>
        </button>`;
    });

    box.innerHTML = html;
    box.querySelectorAll(".acc-tab").forEach(btn => {
        btn.addEventListener("click", () => {
            selectedAccount = btn.dataset.acc;
            renderAccountTabs();
            populateInvoiceMonthFilter();
            renderBillingSection();
        });
    });
}

function getScopedInvoices() {
    const todos = dbData.historial_pagos || [];
    return selectedAccount === "ALL"
        ? todos
        : todos.filter(p => String(p.cuenta_num) === String(selectedAccount));
}

function populateInvoiceMonthFilter() {
    const select = document.getElementById("invoiceMonthFilter");
    const prev = select.value;
    const meses = Array.from(new Set(getScopedInvoices().map(p => p.mes_clave).filter(Boolean))).sort().reverse();

    select.innerHTML = `<option value="ALL">Todos los meses</option>` +
        meses.map(ym => `<option value="${esc(ym)}">${esc(fmtMes(ym))}</option>`).join("");

    if (prev && (prev === "ALL" || meses.includes(prev))) {
        select.value = prev;
    }
}

function renderPaymentsTable() {
    const term = document.getElementById("invoiceSearch").value.toLowerCase().trim();
    const monthSel = document.getElementById("invoiceMonthFilter").value;

    const filtrados = getScopedInvoices().filter(p => {
        if (monthSel !== "ALL" && p.mes_clave !== monthSel) return false;
        if (!term) return true;
        return `${p.id_factura} ${p.perfil_facturacion} ${p.fecha_factura_fmt} ${p.estado_consola}`.toLowerCase().includes(term);
    });

    document.getElementById("invoiceVisibleCount").textContent = `${filtrados.length} factura${filtrados.length === 1 ? "" : "s"}`;

    const tbody = document.getElementById("paymentsTableBody");
    if (!filtrados.length) {
        tbody.innerHTML = `<tr><td colspan="5">
            <div class="empty-state">
                <i class="fa-regular fa-folder-open"></i>
                No hay facturas para el filtro seleccionado.
            </div>
        </td></tr>`;
        return;
    }

    tbody.innerHTML = filtrados.map(p => {
        const stClass = p.estado_raw === "Paid"
            ? "paid-badge"
            : (p.estado_raw === "PastDue" ? "paid-badge overdue" : "paid-badge pending");
        const icon = p.estado_raw === "Paid" ? "fa-circle-check" : "fa-clock";

        const notaAjuste = Math.abs(Number(p.reembolso_usd || 0)) >= 0.02
            ? `<div><span class="adjust-note">Base ${fmtMoney(p.cargos_base_usd, p.moneda)} · Ajuste ${fmtMoney(p.reembolso_usd, p.moneda)}</span></div>`
            : "";

        return `<tr>
            <td>
                <span class="inv-code">${esc(p.id_factura)}</span>
                <div class="sub-note">Período: ${esc(p.periodo_fmt)}</div>
            </td>
            <td style="white-space:nowrap;">${esc(p.fecha_factura_fmt)}</td>
            <td>
                <div style="font-weight:600;">${esc(p.perfil_facturacion)}</div>
                <div class="sub-note">${esc(p.cuenta_etiqueta)}</div>
            </td>
            <td>
                <div class="money-strong">${fmtMoney(p.importe_total_usd, p.moneda)}</div>
                ${notaAjuste}
            </td>
            <td>
                <span class="${stClass}">
                    <i class="fa-solid ${icon}"></i> ${esc(p.estado_consola)}
                </span>
            </td>
        </tr>`;
    }).join("");
}

function renderBillingSection() {
    const mesActual = dbData.mes_actual_clave || "";
    const pagos = getScopedInvoices();
    const cortesTodos = dbData.proximos_cortes || [];
    const cortes = selectedAccount === "ALL"
        ? cortesTodos
        : cortesTodos.filter(c => String(c.cuenta_num) === String(selectedAccount));

    // KPIs de facturación (solo sumas exactas de API)
    const pendienteTotal = pagos.reduce((s, p) => s + Number(p.importe_pendiente_usd || 0), 0);
    document.getElementById("kpiTotalInvoices").textContent = pagos.length;
    document.getElementById("kpiPendingBalance").textContent =
        `Importe pendiente (API): ${fmtMoney(pendienteTotal)}`;

    if (pagos.length > 0) {
        const ult = pagos[0];
        document.getElementById("kpiLastPayment").textContent = fmtMoney(ult.importe_total_usd, ult.moneda);
        document.getElementById("kpiLastPaymentSub").textContent =
            `${ult.estado_consola} · ${ult.id_factura}`;
    } else {
        document.getElementById("kpiLastPayment").textContent = "—";
        document.getElementById("kpiLastPaymentSub").textContent = "Sin facturas en la API";
    }

    const delMes = pagos.filter(p => p.mes_clave === mesActual);
    const cobradoMes = delMes.reduce((s, p) => s + Number(p.importe_total_usd || 0), 0);
    document.getElementById("kpiMonthPaid").textContent = fmtMoney(cobradoMes);
    document.getElementById("kpiMonthPaidSub").textContent =
        `${delMes.length} factura(s) emitida(s) en ${fmtMes(mesActual)}`;

    if (cortes.length > 0) {
        const sig = cortes[0];
        document.getElementById("kpiNextCutDate").textContent = sig.fecha_corte_fmt || sig.fecha_corte_iso;
        const montoTxt = (sig.monto_api_usd !== null && sig.monto_api_usd !== undefined)
            ? fmtMoney(sig.monto_api_usd, sig.moneda)
            : "Monto no informado por API";
        document.getElementById("kpiNextCutSub").textContent =
            `${sig.perfil_nombre} · ${montoTxt}`;
    } else {
        document.getElementById("kpiNextCutDate").textContent = "Sin dato";
        document.getElementById("kpiNextCutSub").textContent =
            "La API no reporta cortes futuros abiertos";
    }

    // Tabla de facturas
    renderPaymentsTable();

    // Tabla de próximos cortes estrictamente reportados por la API
    document.getElementById("nextCutsCount").textContent = `${cortes.length} registro${cortes.length === 1 ? "" : "s"}`;
    const tbodyCortes = document.getElementById("nextCutsTableBody");

    if (!cortes.length) {
        tbodyCortes.innerHTML = `<tr><td colspan="4">
            <div class="empty-state">
                <i class="fa-regular fa-calendar-check"></i>
                Azure Billing API no informa fechas futuras de cobro ni facturas pendientes abiertas para esta cuenta.
            </div>
        </td></tr>`;
    } else {
        tbodyCortes.innerHTML = cortes.map(c => {
            const fLow = (c.frecuencia || "").toLowerCase();
            const pillClass = fLow.includes("anual") ? "freq-pill annual" : (fLow.includes("vencimiento") ? "freq-pill due" : "freq-pill");
            const cantTxt = (c.cantidad !== null && c.cantidad !== undefined) ? ` (${c.cantidad} lic.)` : "";
            const montoHtml = (c.monto_api_usd !== null && c.monto_api_usd !== undefined)
                ? `<span class="money-green">${fmtMoney(c.monto_api_usd, c.moneda)}</span>`
                : `<span class="sub-note">No informado</span>`;

            return `<tr>
                <td>
                    <div style="font-weight:700; white-space:nowrap;">${esc(c.fecha_corte_fmt)}</div>
                    <div class="sub-note">${esc(c.origen_fecha)}</div>
                </td>
                <td>
                    <div style="font-weight:600;">${esc(c.producto)}${esc(cantTxt)}</div>
                    <div class="sub-note">${esc(c.perfil_nombre)} · ${esc(c.cuenta_etiqueta)}</div>
                </td>
                <td><span class="${pillClass}">${esc(c.frecuencia)}</span></td>
                <td>${montoHtml}</td>
            </tr>`;
        }).join("");
    }

    renderMonthlyChart();
}

function renderMonthlyChart() {
    const mensualTodos = dbData.historial_mensual || [];
    const cuentas = dbData.cuentas_mca || [];
    const mesesUnicos = Array.from(new Set(mensualTodos.map(m => m.mes_clave))).sort();

    const cuentasActivas = selectedAccount === "ALL"
        ? cuentas
        : cuentas.filter(c => String(c.cuenta_num) === String(selectedAccount));

    const datasets = cuentasActivas.map((c, idx) => ({
        label: c.nombre_consola || c.cuenta_etiqueta,
        data: mesesUnicos.map(ym => {
            const found = mensualTodos.find(m => m.mes_clave === ym && m.cuenta_num === c.cuenta_num);
            return found ? Number(found.total_mes_usd) : 0;
        }),
        backgroundColor: CHART_COLORS[idx % CHART_COLORS.length],
        borderRadius: 4,
        maxBarThickness: 36
    }));

    if (monthlyChart) monthlyChart.destroy();
    monthlyChart = new Chart(document.getElementById("monthlyPaymentsChart"), {
        type: "bar",
        data: { labels: mesesUnicos.map(fmtMes), datasets },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: { position: "top", labels: { usePointStyle: true, boxWidth: 8, font: { size: 11.5 } } },
                tooltip: {
                    callbacks: {
                        label: ctx => ` ${ctx.dataset.label}: ${fmtMoney(ctx.raw)}`,
                        footer: items => {
                            const sum = items.reduce((s, it) => s + Number(it.raw || 0), 0);
                            return `Total mes: ${fmtMoney(sum)}`;
                        }
                    }
                }
            },
            scales: {
                x: { stacked: true, grid: { display: false }, ticks: { font: { size: 11 } } },
                y: { stacked: true, beginAtZero: true, grid: { color: "#e2e8f0" }, ticks: { callback: v => `$${v}` } }
            }
        }
    });
}

function renderDirectoryChartsAndTables() {
    const k = dbData.kpis_directorio || {};
    const lics = dbData.licencias || [];
    const deptos = dbData.departamentos || [];

    // KPIs directorio (solo Graph API)
    document.getElementById("kpiTotalUsers").textContent = k.total_usuarios ?? 0;
    document.getElementById("kpiActiveUsers").textContent = k.cuentas_activas ?? 0;
    document.getElementById("kpiBlockedUsers").textContent = k.cuentas_bloqueadas ?? 0;
    document.getElementById("kpiPassNoExp").textContent = k.pass_nunca_expira ?? 0;

    // Gráfica 2: Licencias asignadas (horizontal)
    const licsUso = lics.filter(l => Number(l.asignadas) > 0);
    if (licenseChart) licenseChart.destroy();
    licenseChart = new Chart(document.getElementById("licenseChart"), {
        type: "bar",
        data: {
            labels: licsUso.map(l => l.nombre_corto || l.sku_part_number),
            datasets: [{
                label: "Asignadas",
                data: licsUso.map(l => l.asignadas),
                backgroundColor: "#0078d4",
                borderRadius: 5,
                barThickness: 18
            }]
        },
        options: {
            indexAxis: "y",
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: { display: false },
                tooltip: {
                    callbacks: {
                        title: items => {
                            const item = licsUso[items[0].dataIndex];
                            return `${item.producto} (${item.sku_part_number})`;
                        },
                        label: item => {
                            const obj = licsUso[item.dataIndex];
                            return ` Asignadas: ${obj.asignadas} de ${obj.compradas}`;
                        }
                    }
                }
            },
            scales: {
                x: { beginAtZero: true, grid: { color: "#e2e8f0" }, ticks: { precision: 0 } },
                y: { grid: { display: false }, ticks: { font: { size: 11.5, weight: "600" } } }
            }
        }
    });

    // Gráfica 3: Estado de cuentas (dona)
    if (statusChart) statusChart.destroy();
    statusChart = new Chart(document.getElementById("statusChart"), {
        type: "doughnut",
        data: {
            labels: ["Activas", "Bloqueadas"],
            datasets: [{
                data: [k.cuentas_activas || 0, k.cuentas_bloqueadas || 0],
                backgroundColor: ["#10b981", "#ef4444"],
                borderWidth: 0,
                hoverOffset: 6
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            cutout: "66%",
            plugins: {
                legend: { position: "bottom", labels: { usePointStyle: true, padding: 16, font: { size: 12, weight: "600" } } }
            }
        }
    });

    // Tabla de licencias con barra de ocupación real
    document.getElementById("licensesTableBody").innerHTML = lics.map(l => {
        const comp = Number(l.compradas || 0);
        const asig = Number(l.asignadas || 0);
        const disp = Number(l.disponibles || 0);
        const pct = comp > 0 ? Math.min(Math.round((asig / comp) * 100), 100) : 0;

        return `<tr>
            <td>
                <div style="font-weight:600;">${esc(l.producto)}</div>
                <div class="sku-code">${esc(l.sku_part_number)}</div>
            </td>
            <td style="font-variant-numeric:tabular-nums;">${comp.toLocaleString("en-US")}</td>
            <td style="font-weight:700; font-variant-numeric:tabular-nums;">${asig.toLocaleString("en-US")}</td>
            <td><span class="avail-pill ${disp > 0 ? "free" : ""}">${disp.toLocaleString("en-US")}</span></td>
            <td>
                <div class="usage-bar-wrap">
                    <div class="usage-bar-bg"><div class="usage-bar-fill" style="width:${pct}%"></div></div>
                    <span class="usage-pct">${pct}%</span>
                </div>
            </td>
        </tr>`;
    }).join("");

    // Tabla de departamentos
    document.getElementById("deptTableBody").innerHTML = deptos.map(d => `
        <tr>
            <td style="font-weight:600;">${esc(d.departamento)}</td>
            <td style="font-weight:700;">${d.usuarios}</td>
            <td>${d.activos}</td>
        </tr>
    `).join("");

    renderUsersTable();
}

function renderUsersTable() {
    const term = document.getElementById("userSearch").value.toLowerCase().trim();
    const usuarios = dbData.usuarios || [];

    const filtrados = usuarios.filter(u => {
        if (userFilter === "with-lic" && Number(u.cantidad_licencias) <= 0) return false;
        if (userFilter === "without-lic" && Number(u.cantidad_licencias) > 0) return false;
        if (userFilter === "blocked" && Number(u.activo) === 1) return false;
        if (!term) return true;
        return `${u.nombre} ${u.correo} ${u.departamento} ${u.cargo || ""} ${u.licencias_lista}`.toLowerCase().includes(term);
    });

    document.getElementById("userCount").textContent = filtrados.length;
    const tbody = document.getElementById("usersTableBody");

    if (!filtrados.length) {
        tbody.innerHTML = `<tr><td colspan="5">
            <div class="empty-state">
                <i class="fa-solid fa-user-slash"></i>
                No se encontraron usuarios con ese criterio.
            </div>
        </td></tr>`;
        return;
    }

    tbody.innerHTML = filtrados.map(u => {
        const licsArr = u.licencias_lista ? u.licencias_lista.split(" | ").filter(Boolean) : [];
        const licsHtml = licsArr.length
            ? licsArr.map(l => `<span class="lic-tag">${esc(l)}</span>`).join("")
            : `<span class="lic-tag none">Sin licencia</span>`;

        const estadoHtml = Number(u.activo) === 1
            ? `<span class="paid-badge"><i class="fa-solid fa-circle" style="font-size:7px;"></i> Activo</span>`
            : `<span class="paid-badge overdue"><i class="fa-solid fa-ban"></i> Bloqueado</span>`;

        return `<tr>
            <td>
                <div style="font-weight:600;">${esc(u.nombre)}</div>
                ${u.cargo ? `<div class="sub-note">${esc(u.cargo)}</div>` : ""}
            </td>
            <td style="color:#475569;">${esc(u.correo)}</td>
            <td>${esc(u.departamento)}</td>
            <td>${licsHtml}</td>
            <td>${estadoHtml}</td>
        </tr>`;
    }).join("");
}

function descargarCsv(nombreArchivo, headers, rows) {
    const lines = [headers.join(",")];
    rows.forEach(r => lines.push(r.map(v => `"${String(v ?? "").replace(/"/g, '""')}"`).join(",")));
    const blob = new Blob(["\uFEFF" + lines.join("\n")], { type: "text/csv;charset=utf-8;" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = nombreArchivo;
    a.click();
}

document.getElementById("invoiceSearch").addEventListener("input", renderPaymentsTable);
document.getElementById("invoiceMonthFilter").addEventListener("change", renderPaymentsTable);
document.getElementById("userSearch").addEventListener("input", renderUsersTable);

document.querySelectorAll(".pill-btn").forEach(btn => {
    btn.addEventListener("click", () => {
        document.querySelectorAll(".pill-btn").forEach(b => b.classList.remove("active"));
        btn.classList.add("active");
        userFilter = btn.dataset.filter;
        renderUsersTable();
    });
});

document.getElementById("exportCsvBtn").addEventListener("click", () => {
    if (!dbData) return;
    const hoy = new Date().toISOString().slice(0, 10);
    descargarCsv(
        `Facturas_M365_SERVIALCO_${hoy}.csv`,
        ["Id_Factura", "Fecha_Factura", "Cuenta", "Perfil", "Cargos_Base", "Ajuste", "Importe_Total", "Moneda", "Estado_Pago"],
        getScopedInvoices().map(p => [
            p.id_factura, p.fecha_factura_fmt, p.cuenta_etiqueta, p.perfil_facturacion,
            p.cargos_base_usd, p.reembolso_usd, p.importe_total_usd, p.moneda, p.estado_consola
        ])
    );
});

document.getElementById("exportUsersBtn").addEventListener("click", () => {
    if (!dbData) return;
    const hoy = new Date().toISOString().slice(0, 10);
    descargarCsv(
        `Usuarios_M365_SERVIALCO_${hoy}.csv`,
        ["Nombre", "Correo_UPN", "Departamento", "Cargo", "Estado", "Cantidad_Licencias", "Licencias"],
        (dbData.usuarios || []).map(u => [
            u.nombre, u.correo, u.departamento, u.cargo || "", u.estado_texto, u.cantidad_licencias, u.licencias_lista
        ])
    );
});

async function iniciar() {
    try {
        const resp = await fetch(`./data/m365_data.json?t=${Date.now()}`, { cache: "no-store" });
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        dbData = await resp.json();

        document.getElementById("syncBadge").innerHTML =
            `<span class="live-dot"></span> SQL sincronizado: ${esc(dbData.ultima_actualizacion_col)}`;

        renderAccountTabs();
        populateInvoiceMonthFilter();
        renderBillingSection();
        renderDirectoryChartsAndTables();
    } catch (e) {
        console.error(e);
        document.getElementById("errorMessage").style.display = "block";
        document.getElementById("syncBadge").innerHTML = `<i class="fa-solid fa-triangle-exclamation"></i> Sin conexión JSON`;
    }
}

document.addEventListener("DOMContentLoaded", iniciar);
