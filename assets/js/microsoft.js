const MESES_ES = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"];

let dbData = null;
let selectedAccount = "ALL";
let userFilter = "all";
let monthlyChart = null;

function fmtUSD(val, mon = "USD") {
    const n = Number(val || 0);
    const sign = n < 0 ? "-" : "";
    return `${sign}$${Math.abs(n).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })} ${mon}`;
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
    const box = document.getElementById("accountTabs");

    let html = `<button class="acc-tab ${selectedAccount === "ALL" ? "active" : ""}" data-acc="ALL">
        Todas las Cuentas (${cuentas.length})
    </button>`;

    cuentas.forEach(c => {
        const active = String(selectedAccount) === String(c.cuenta_num) ? "active" : "";
        html += `<button class="acc-tab ${active}" data-acc="${c.cuenta_num}">
            ${esc(c.cuenta_etiqueta)} · ${esc(c.nombre_consola)}
        </button>`;
    });

    box.innerHTML = html;
    box.querySelectorAll(".acc-tab").forEach(btn => {
        btn.addEventListener("click", () => {
            selectedAccount = btn.dataset.acc;
            renderAccountTabs();
            renderBillingSection();
        });
    });
}

function renderBillingSection() {
    const mesActual = dbData.mes_actual_clave || "";
    const pagosTodos = dbData.historial_pagos || [];
    const cortesTodos = dbData.proximos_cortes || [];
    const mensualTodos = dbData.historial_mensual || [];

    const pagos = selectedAccount === "ALL"
        ? pagosTodos
        : pagosTodos.filter(p => String(p.cuenta_num) === String(selectedAccount));

    const cortes = selectedAccount === "ALL"
        ? cortesTodos
        : cortesTodos.filter(c => String(c.cuenta_num) === String(selectedAccount));

    // 1. KPIs superiores estilo consola Facturas y pagos
    const pendienteTotal = pagos.reduce((s, p) => s + Number(p.importe_pendiente_usd || 0), 0);
    document.getElementById("kpiTotalInvoices").textContent = pagos.length;
    document.getElementById("kpiPendingBalance").textContent =
        `Importe pendiente en consola: ${fmtUSD(pendienteTotal)}`;

    if (pagos.length > 0) {
        const ult = pagos[0];
        document.getElementById("kpiLastPayment").textContent = fmtUSD(ult.importe_total_usd, ult.moneda);
        document.getElementById("kpiLastPaymentSub").textContent =
            `${ult.estado_consola} · Factura ${ult.id_factura}`;
    } else {
        document.getElementById("kpiLastPayment").textContent = "$0.00 USD";
        document.getElementById("kpiLastPaymentSub").textContent = "Sin facturas en los últimos 12 meses";
    }

    const cobradoMes = pagos
        .filter(p => p.mes_clave === mesActual)
        .reduce((s, p) => s + Number(p.importe_total_usd || 0), 0);
    const cantMes = pagos.filter(p => p.mes_clave === mesActual).length;
    document.getElementById("kpiMonthPaid").textContent = fmtUSD(cobradoMes);
    document.getElementById("kpiMonthPaidSub").textContent =
        `${cantMes} factura(s) emitida(s) en ${fmtMes(mesActual)}`;

    if (cortes.length > 0) {
        const sig = cortes[0];
        document.getElementById("kpiNextCutDate").textContent = sig.fecha_corte_fmt || sig.fecha_corte_iso;
        const montoTxt = sig.monto_estimado_usd > 0 ? fmtUSD(sig.monto_estimado_usd, sig.moneda) : "Según consumo";
        document.getElementById("kpiNextCutSub").textContent =
            `${sig.perfil_nombre} · ${montoTxt} (${sig.frecuencia})`;
    } else {
        document.getElementById("kpiNextCutDate").textContent = "—";
        document.getElementById("kpiNextCutSub").textContent = "Sin próximos cortes detectados";
    }

    // 2. Tabla Izquierda: Historial de Facturas y Fechas de Pago (idéntica a la consola)
    const tbodyPagos = document.getElementById("paymentsTableBody");
    if (!pagos.length) {
        tbodyPagos.innerHTML = `<tr><td colspan="5" style="text-align:center; color:#64748b; padding:18px;">No hay facturas registradas en esta vista.</td></tr>`;
    } else {
        tbodyPagos.innerHTML = pagos.map(p => {
            const stClass = p.estado_raw === "Paid"
                ? "paid-status"
                : (p.estado_raw === "PastDue" ? "paid-status overdue" : "paid-status pending");
            const icon = p.estado_raw === "Paid" ? "fa-circle-check" : "fa-clock";

            const notaReembolso = Math.abs(Number(p.reembolso_usd || 0)) >= 0.02
                ? `<div class="sub-note">Cargo ${fmtUSD(p.cargos_base_usd)} / Ajuste ${fmtUSD(p.reembolso_usd)}</div>`
                : "";

            return `<tr>
                <td>
                    <div class="inv-code">${esc(p.id_factura)}</div>
                    <div class="sub-note">Período: ${esc(p.periodo_fmt)}</div>
                </td>
                <td>${esc(p.fecha_factura_fmt)}</td>
                <td>
                    <div style="font-weight:600;">${esc(p.perfil_facturacion)}</div>
                    <div class="sub-note">${esc(p.cuenta_etiqueta)}</div>
                </td>
                <td>
                    <div class="money-strong">${fmtUSD(p.importe_total_usd, p.moneda)}</div>
                    ${notaReembolso}
                </td>
                <td>
                    <span class="${stClass}">
                        <i class="fa-solid ${icon}"></i> ${esc(p.estado_consola)}
                    </span>
                </td>
            </tr>`;
        }).join("");
    }

    // 3. Tabla Derecha: Siguientes Fechas de Corte
    const tbodyCortes = document.getElementById("nextCutsTableBody");
    if (!cortes.length) {
        tbodyCortes.innerHTML = `<tr><td colspan="4" style="text-align:center; color:#64748b; padding:18px;">Sin cortes programados.</td></tr>`;
    } else {
        tbodyCortes.innerHTML = cortes.map(c => {
            const isAnnual = (c.frecuencia || "").toLowerCase().includes("anual");
            const cantTxt = c.cantidad ? ` (${c.cantidad} lic.)` : "";
            const montoHtml = Number(c.monto_estimado_usd) > 0
                ? `<span class="money-green">${fmtUSD(c.monto_estimado_usd, c.moneda)}</span>`
                : `<span class="sub-note">Incluido en perfil</span>`;

            return `<tr>
                <td style="font-weight:700; color:#0f172a;">${esc(c.fecha_corte_fmt)}</td>
                <td>
                    <div style="font-weight:600;">${esc(c.producto)}${esc(cantTxt)}</div>
                    <div class="sub-note">${esc(c.perfil_nombre)} (${esc(c.cuenta_etiqueta)})</div>
                </td>
                <td><span class="freq-pill ${isAnnual ? "annual" : ""}">${esc(c.frecuencia)}</span></td>
                <td>${montoHtml}</td>
            </tr>`;
        }).join("");
    }

    // 4. Gráfica mensual de pagos reales
    const mesesUnicos = Array.from(new Set(mensualTodos.map(m => m.mes_clave))).sort();
    const serieC1 = mesesUnicos.map(ym => {
        if (selectedAccount !== "ALL" && String(selectedAccount) !== "1") return 0;
        const found = mensualTodos.find(m => m.mes_clave === ym && m.cuenta_num === 1);
        return found ? found.total_mes_usd : 0;
    });
    const serieC2 = mesesUnicos.map(ym => {
        if (selectedAccount !== "ALL" && String(selectedAccount) !== "2") return 0;
        const found = mensualTodos.find(m => m.mes_clave === ym && m.cuenta_num === 2);
        return found ? found.total_mes_usd : 0;
    });

    if (monthlyChart) monthlyChart.destroy();
    monthlyChart = new Chart(document.getElementById("monthlyPaymentsChart"), {
        type: "bar",
        data: {
            labels: mesesUnicos.map(fmtMes),
            datasets: [
                { label: "Cuenta #1 (SERVIALCO SAS)", data: serieC1, backgroundColor: "#0078d4", borderRadius: 4 },
                { label: "Cuenta #2 (facturacion@servialco.com)", data: serieC2, backgroundColor: "#7c3aed", borderRadius: 4 }
            ]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: { position: "top", labels: { boxWidth: 10, font: { size: 11 } } },
                tooltip: { callbacks: { label: ctx => ` ${ctx.dataset.label}: ${fmtUSD(ctx.raw)}` } }
            },
            scales: {
                x: { stacked: true, grid: { display: false } },
                y: { stacked: true, beginAtZero: true, grid: { color: "#eef2f6" } }
            }
        }
    });
}

function renderDirectoryAndLicenses() {
    const k = dbData.kpis_directorio || {};
    document.getElementById("kpiTotalUsers").textContent = k.total_usuarios ?? 0;
    document.getElementById("kpiActiveUsers").textContent = k.cuentas_activas ?? 0;
    document.getElementById("kpiBlockedUsers").textContent = k.cuentas_bloqueadas ?? 0;
    document.getElementById("kpiTotalLicenses").textContent =
        `${k.licencias_pago_asignadas ?? 0} / ${k.licencias_pago_compradas ?? 0}`;

    const lics = dbData.licencias || [];
    document.getElementById("licensesTableBody").innerHTML = lics.map(l => `
        <tr>
            <td style="font-weight:600;">${esc(l.producto)}</td>
            <td>${l.es_pago ? '<span class="freq-pill">De pago</span>' : '<span class="sub-note">Gratuita</span>'}</td>
            <td>${l.compradas}</td>
            <td><strong>${l.asignadas}</strong></td>
            <td>${l.disponibles}</td>
        </tr>
    `).join("");

    renderUsersTable();
}

function renderUsersTable() {
    const term = document.getElementById("userSearch").value.toLowerCase().trim();
    const usuarios = dbData.usuarios || [];

    const filtrados = usuarios.filter(u => {
        if (userFilter === "paid" && Number(u.licencias_de_pago) <= 0) return false;
        if (userFilter === "free" && Number(u.licencias_de_pago) > 0) return false;
        if (userFilter === "blocked" && Number(u.activo) === 1) return false;
        if (!term) return true;
        return `${u.nombre} ${u.correo} ${u.departamento} ${u.licencias_lista}`.toLowerCase().includes(term);
    });

    document.getElementById("userCount").textContent = filtrados.length;
    document.getElementById("usersTableBody").innerHTML = filtrados.map(u => {
        const licsArr = u.licencias_lista ? u.licencias_lista.split(" | ").filter(Boolean) : [];
        const licsHtml = licsArr.length
            ? licsArr.map(l => `<span class="lic-tag">${esc(l)}</span>`).join("")
            : `<span class="lic-tag none">Sin licencia</span>`;

        const estadoHtml = Number(u.activo) === 1
            ? `<span class="paid-status"><i class="fa-solid fa-circle" style="font-size:8px;"></i> Activo</span>`
            : `<span class="paid-status overdue"><i class="fa-solid fa-ban"></i> Bloqueado</span>`;

        return `<tr>
            <td>
                <div style="font-weight:600;">${esc(u.nombre)}</div>
                ${u.cargo ? `<div class="sub-note">${esc(u.cargo)}</div>` : ""}
            </td>
            <td>${esc(u.correo)}</td>
            <td>${esc(u.departamento)}</td>
            <td>${licsHtml}</td>
            <td>${estadoHtml}</td>
        </tr>`;
    }).join("");
}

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
    const pagos = dbData.historial_pagos || [];
    const lines = ["Id_Factura,Fecha_Factura,Cuenta,Perfil,Importe_Total_USD,Estado_Pago"];
    pagos.forEach(p => {
        const row = [p.id_factura, p.fecha_factura_fmt, p.cuenta_etiqueta, p.perfil_facturacion, p.importe_total_usd, p.estado_consola]
            .map(v => `"${String(v ?? "").replace(/"/g, '""')}"`);
        lines.push(row.join(","));
    });
    const blob = new Blob(["\uFEFF" + lines.join("\n")], { type: "text/csv;charset=utf-8;" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = `Facturas_M365_SERVIALCO_${new Date().toISOString().slice(0, 10)}.csv`;
    a.click();
});

async function iniciar() {
    try {
        const resp = await fetch(`./data/m365_data.json?t=${Date.now()}`, { cache: "no-store" });
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        dbData = await resp.json();

        document.getElementById("syncBadge").innerHTML =
            `<i class="fa-solid fa-database"></i> SQL sincronizado: ${esc(dbData.ultima_actualizacion_col)}`;

        renderAccountTabs();
        renderBillingSection();
        renderDirectoryAndLicenses();
    } catch (e) {
        console.error(e);
        document.getElementById("errorMessage").style.display = "block";
    }
}

document.addEventListener("DOMContentLoaded", iniciar);
