

// =====================================================
// TABS - NAVEGACIÓN
// =====================================================
let csCharts = {};

function initTabs() {
    const tabDash = document.getElementById('tab-dashboard');
    const tabCs   = document.getElementById('tab-cientifico');
    if (!tabDash || !tabCs) return;

    tabDash.addEventListener('click', () => {
        tabDash.classList.add('tab-active');
        tabCs.classList.remove('tab-active');
        showView('dashboard');
    });

    tabCs.addEventListener('click', () => {
        tabCs.classList.add('tab-active');
        tabDash.classList.remove('tab-active');
        showView('cientifico');
        if (processedData) renderCientifico();
    });
}

function showView(view) {
    const filtersSec = document.querySelector('.filters-section');
    const kpiCont    = document.getElementById('kpi-container');
    const chartsHdr  = document.getElementById('charts-header');
    const chartsCont = document.getElementById('charts-container');
    const panels     = document.querySelectorAll('.dashboard-panel');
    const csSection  = document.getElementById('cientifico-section');

    if (view === 'dashboard') {
        if (filtersSec) filtersSec.classList.remove('hidden');
        if (kpiCont) kpiCont.classList.remove('hidden');
        if (chartsHdr) chartsHdr.classList.remove('hidden');
        if (chartsCont) chartsCont.classList.remove('hidden');
        panels.forEach(p => p.classList.remove('hidden'));
        if (csSection) csSection.classList.add('hidden');
    } else {
        if (filtersSec) filtersSec.classList.add('hidden');
        if (kpiCont) kpiCont.classList.add('hidden');
        if (chartsHdr) chartsHdr.classList.add('hidden');
        if (chartsCont) chartsCont.classList.add('hidden');
        panels.forEach(p => p.classList.add('hidden'));
        if (csSection) csSection.classList.remove('hidden');
    }
}

// =====================================================
// CIENTÍFICO DE DATOS - ENGINE
// =====================================================

function parseFechaCS(f) {
    if (!f) return null;
    const MESES = { ene:0,feb:1,mar:2,abr:3,may:4,jun:5,jul:6,ago:7,sep:8,oct:9,nov:10,dic:11 };
    const parts = String(f).trim().split('-');
    if (parts.length === 2) {
        const d = parseInt(parts[0]);
        const m = MESES[parts[1].toLowerCase()];
        if (!isNaN(d) && m !== undefined) return new Date(2026, m, d);
    }
    return parseDate(f);
}

function renderCientifico() {
    Object.values(csCharts).forEach(c => c.destroy());
    csCharts = {};

    const data = filteredData.length > 0 ? filteredData : rawData;

    let fechaRef = null;
    data.forEach(row => {
        const f = parseFechaCS(row[columnMapping.fecha]);
        if (f && (!fechaRef || f > fechaRef)) fechaRef = f;
    });
    if (!fechaRef) fechaRef = new Date();

    const enriched = data.map(row => {
        const f = parseFechaCS(row[columnMapping.fecha]);
        const dias = f ? Math.round((fechaRef - f) / 86400000) : 0;
        return {
            guia: row[columnMapping.guia] || '',
            empleado: (row[columnMapping.empleado] || '').trim() || 'Sin enrutar',
            ciudad: (row[columnMapping.ciudad] || '').trim(),
            fechaStr: row[columnMapping.fecha] || '',
            fecha: f,
            dias
        };
    });

    const byEmp = {};
    const byFechaCount = {};
    const sinEnrutarPorFecha = {};

    enriched.forEach(({ empleado, fechaStr, dias }) => {
        if (fechaStr) {
            byFechaCount[fechaStr] = (byFechaCount[fechaStr] || 0) + 1;
            if (empleado === 'Sin enrutar') {
                sinEnrutarPorFecha[fechaStr] = (sinEnrutarPorFecha[fechaStr] || 0) + 1;
            }
        }
        if (empleado === 'Sin enrutar') return;
        if (!byEmp[empleado]) byEmp[empleado] = { count: 0, dias: [] };
        byEmp[empleado].count++;
        byEmp[empleado].dias.push(dias);
    });

    const empStats = Object.entries(byEmp).map(([emp, { count, dias }]) => {
        const avg = dias.reduce((a, b) => a + b, 0) / dias.length;
        const max = Math.max(...dias);
        const riesgo = Math.round(count * avg);
        return { emp, count, avg: parseFloat(avg.toFixed(1)), max, riesgo };
    }).sort((a, b) => b.riesgo - a.riesgo);

    const fechasOrdenadas = Object.keys(byFechaCount).sort((a, b) => {
        const fa = parseFechaCS(a), fb = parseFechaCS(b);
        return fa - fb;
    });

    const rangos = { 'Hoy': 0, '1-2 dias': 0, '3-5 dias': 0, '6-10 dias': 0, '11-20 dias': 0, '+20 dias': 0 };
    enriched.forEach(({ dias }) => {
        if (dias === 0) rangos['Hoy']++;
        else if (dias <= 2) rangos['1-2 dias']++;
        else if (dias <= 5) rangos['3-5 dias']++;
        else if (dias <= 10) rangos['6-10 dias']++;
        else if (dias <= 20) rangos['11-20 dias']++;
        else rangos['+20 dias']++;
    });

    const byCiudad = {};
    enriched.forEach(({ ciudad, dias }) => {
        if (!ciudad) return;
        if (!byCiudad[ciudad]) byCiudad[ciudad] = [];
        byCiudad[ciudad].push(dias);
    });
    const ciudadStats = Object.entries(byCiudad)
        .filter(([, dias]) => dias.length >= 20)
        .map(([ciudad, dias]) => ({
            ciudad, count: dias.length,
            avg: parseFloat((dias.reduce((a, b) => a + b, 0) / dias.length).toFixed(1))
        }))
        .sort((a, b) => b.avg - a.avg)
        .slice(0, 8);

    const sinUltimas = fechasOrdenadas.slice(-3).map(f => sinEnrutarPorFecha[f] || 0);
    const sinActual = sinUltimas[sinUltimas.length - 1] || 0;
    const tasaCrecimiento = sinUltimas.length >= 2
        ? Math.round(sinUltimas[sinUltimas.length - 1] - sinUltimas[sinUltimas.length - 2]) : 0;
    const proyManana = sinActual + tasaCrecimiento;
    const totalSinEnrutar = enriched.filter(e => e.empleado === 'Sin enrutar').length;

    renderCSKPIs({ enriched, totalSinEnrutar, tasaCrecimiento, proyManana, empStats, rangos });
    renderCSAlertas({ empStats, totalSinEnrutar, tasaCrecimiento, rangos, ciudadStats, enriched, data });
    renderCSChartAntiguedad(rangos);
    renderCSChartTendencia(fechasOrdenadas, byFechaCount, sinEnrutarPorFecha);
    renderCSChartRiesgo(empStats.slice(0, 10));
    renderCSChartCiudades(ciudadStats);
    renderCSChartProyeccion(fechasOrdenadas, sinEnrutarPorFecha, tasaCrecimiento);
    renderCSTablaRendimiento(empStats);
    renderCSProyeccionInfo({ totalSinEnrutar, tasaCrecimiento, proyManana, enriched });
}

function renderCSKPIs({ enriched, totalSinEnrutar, tasaCrecimiento, proyManana, rangos }) {
    const diasProm = enriched.length > 0
        ? (enriched.reduce((a, e) => a + e.dias, 0) / enriched.length).toFixed(1) : 0;
    const criticas = (rangos['11-20 dias'] || 0) + (rangos['+20 dias'] || 0);

    const kpis = [
        { emoji: '⏱️', value: diasProm + ' dias', label: 'Tiempo promedio en sistema', color: 'blue' },
        { emoji: '🔴', value: criticas.toLocaleString(), label: 'Guias criticas (+11 dias)', color: 'red' },
        { emoji: '📉', value: (tasaCrecimiento > 0 ? '+' : '') + tasaCrecimiento + '/dia', label: 'Crecimiento Sin Enrutar diario', color: tasaCrecimiento > 500 ? 'red' : 'yellow' },
        { emoji: '🔮', value: proyManana.toLocaleString(), label: 'Proyeccion Sin Enrutar manana', color: 'purple' },
    ];

    document.getElementById('cs-kpi-container').innerHTML = kpis.map(kpi =>
        '<div class="kpi-card"><div class="kpi-icon ' + kpi.color + '"><span class="kpi-emoji">' + kpi.emoji + '</span></div><div class="kpi-info"><span class="kpi-value">' + kpi.value + '</span><span class="kpi-label">' + kpi.label + '</span></div></div>'
    ).join('');
}

function renderCSAlertas({ empStats, totalSinEnrutar, tasaCrecimiento, rangos, ciudadStats, enriched, data }) {
    const alertas = [];
    const total = data.length;
    const pctSin = total > 0 ? ((totalSinEnrutar / total) * 100).toFixed(1) : 0;

    if (totalSinEnrutar > total * 0.4) {
        alertas.push({ tipo: 'rojo', icon: '🚨',
            titulo: pctSin + '% del total SIN ENRUTAR (' + totalSinEnrutar.toLocaleString() + ' guias)',
            desc: 'Mas de la mitad de las guias no tienen mensajero asignado. Prioridad maxima de asignacion.' });
    }
    if (tasaCrecimiento > 500) {
        alertas.push({ tipo: 'rojo', icon: '📈',
            titulo: 'Crecimiento explosivo: +' + tasaCrecimiento.toLocaleString() + ' guias sin enrutar por jornada',
            desc: 'Si continua esta tendencia el volumen sera inmanejable en 48-72h. Accion inmediata requerida.' });
    }
    const criticas = (rangos['11-20 dias'] || 0) + (rangos['+20 dias'] || 0);
    if (criticas > 0) {
        alertas.push({ tipo: 'naranja', icon: '⏰',
            titulo: criticas.toLocaleString() + ' guias llevan mas de 11 dias en el sistema',
            desc: 'En riesgo de devolucion o reclamo. Gestion inmediata necesaria.' });
    }
    if (empStats.length > 0) {
        const top = empStats[0];
        alertas.push({ tipo: 'naranja', icon: '⚠️',
            titulo: 'Mensajero mas riesgoso: ' + top.emp + ' (Score: ' + top.riesgo.toLocaleString() + ')',
            desc: top.count + ' guias pendientes con ' + top.avg + ' dias promedio. Requiere seguimiento prioritario.' });
    }
    if (ciudadStats.length > 0) {
        const peor = ciudadStats[0];
        alertas.push({ tipo: 'amarillo', icon: '🗺️',
            titulo: 'Peor retencion: ' + peor.ciudad + ' (' + peor.avg + ' dias promedio)',
            desc: peor.count + ' guias acumuladas. Posibles problemas de logistica o cobertura en la zona.' });
    }
    const buenos = empStats.filter(e => e.avg <= 2 && e.count >= 5);
    if (buenos.length > 0) {
        alertas.push({ tipo: 'verde', icon: '✅',
            titulo: buenos.length + ' mensajero(s) con excelente rendimiento (≤2 dias promedio)',
            desc: buenos.slice(0, 3).map(e => e.emp).join(', ') + (buenos.length > 3 ? '...' : '') + ' — Modelo a replicar.' });
    }

    document.getElementById('cs-alertas').innerHTML = alertas.map(a =>
        '<div class="cs-alerta ' + a.tipo + '"><span class="cs-alerta-icon">' + a.icon + '</span><div class="cs-alerta-body"><div class="cs-alerta-titulo">' + a.titulo + '</div><div class="cs-alerta-desc">' + a.desc + '</div></div></div>'
    ).join('');
}

function renderCSChartAntiguedad(rangos) {
    const ctx = document.getElementById('cs-chart-antiguedad').getContext('2d');
    const labels = Object.keys(rangos);
    const values = Object.values(rangos);
    const colors = ['#22c55e','#86efac','#fde047','#fb923c','#ef4444','#b91c1c'];
    csCharts.antiguedad = new Chart(ctx, {
        type: 'bar',
        data: { labels, datasets: [{ label: 'Guias', data: values, backgroundColor: colors, borderRadius: 6 }] },
        plugins: [ChartDataLabels],
        options: { responsive: true, maintainAspectRatio: false,
            plugins: { legend: { display: false },
                datalabels: { anchor: 'end', align: 'top', color: '#1e293b', font: { weight: 'bold', size: 11 }, formatter: function(v) { return v > 0 ? v.toLocaleString() : ''; } } },
            scales: { y: { beginAtZero: true, grid: { color: '#e2e8f0' } }, x: { grid: { display: false } } } }
    });
}

function renderCSChartTendencia(fechas, byFechaCount, sinEnrutarPorFecha) {
    const ctx = document.getElementById('cs-chart-tendencia').getContext('2d');
    csCharts.tendencia = new Chart(ctx, {
        type: 'line',
        data: { labels: fechas, datasets: [
            { label: 'Total diario', data: fechas.map(function(f) { return byFechaCount[f] || 0; }),
              borderColor: '#3b82f6', backgroundColor: 'rgba(59,130,246,0.1)', fill: true, tension: 0.4, pointRadius: 4 },
            { label: 'Sin enrutar', data: fechas.map(function(f) { return sinEnrutarPorFecha[f] || 0; }),
              borderColor: '#f59e0b', backgroundColor: 'rgba(245,158,11,0.1)', fill: true, tension: 0.4, pointRadius: 4 }
        ]},
        options: { responsive: true, maintainAspectRatio: false,
            plugins: { legend: { position: 'bottom' }, datalabels: { display: false } },
            scales: { y: { beginAtZero: true, grid: { color: '#e2e8f0' } }, x: { grid: { display: false }, ticks: { maxRotation: 45 } } } }
    });
}

function renderCSChartRiesgo(empStats) {
    const ctx = document.getElementById('cs-chart-riesgo').getContext('2d');
    const labels = empStats.map(function(e) { return e.emp.length > 22 ? e.emp.substring(0,22)+'...' : e.emp; });
    const values = empStats.map(function(e) { return e.riesgo; });
    const maxVal = Math.max.apply(null, values) || 1;
    const colors = values.map(function(v) { var r=v/maxVal; return r>0.7?'#b91c1c':r>0.4?'#f97316':r>0.2?'#fbbf24':'#22c55e'; });
    csCharts.riesgo = new Chart(ctx, {
        type: 'bar',
        data: { labels: labels, datasets: [{ label: 'Indice de Riesgo', data: values, backgroundColor: colors, borderRadius: 4 }] },
        plugins: [ChartDataLabels],
        options: { indexAxis: 'y', responsive: true, maintainAspectRatio: false,
            plugins: { legend: { display: false },
                datalabels: { anchor: 'center', align: 'center', color: '#fff', font: { weight: 'bold', size: 11 }, formatter: function(v) { return v.toLocaleString(); } } },
            scales: { x: { beginAtZero: true, grid: { color: '#e2e8f0' } }, y: { grid: { display: false } } } }
    });
}

function renderCSChartCiudades(ciudadStats) {
    const ctx = document.getElementById('cs-chart-ciudades').getContext('2d');
    const labels = ciudadStats.map(function(c) { return c.ciudad.length > 22 ? c.ciudad.substring(0,22)+'...' : c.ciudad; });
    const values = ciudadStats.map(function(c) { return c.avg; });
    csCharts.ciudades = new Chart(ctx, {
        type: 'bar',
        data: { labels: labels, datasets: [{ label: 'Dias promedio', data: values,
            backgroundColor: values.map(function(v) { return v>7?'#dc2626':v>5?'#f97316':'#f59e0b'; }), borderRadius: 4 }] },
        plugins: [ChartDataLabels],
        options: { indexAxis: 'y', responsive: true, maintainAspectRatio: false,
            plugins: { legend: { display: false },
                datalabels: { anchor: 'end', align: 'right', color: '#1e293b', font: { weight: 'bold', size: 11 }, formatter: function(v) { return v + ' dias'; } } },
            scales: { x: { beginAtZero: true, grid: { color: '#e2e8f0' } }, y: { grid: { display: false } } } }
    });
}

function renderCSChartProyeccion(fechas, sinEnrutarPorFecha, tasaCrecimiento) {
    const ctx = document.getElementById('cs-chart-proyeccion').getContext('2d');
    const historico = fechas.map(function(f) { return sinEnrutarPorFecha[f] || 0; });
    const ultimo = historico[historico.length - 1] || 0;
    const labelsFull = fechas.concat(['Manana', '+2 dias', '+3 dias']);
    const nullArr = [];
    for (var i = 0; i < historico.length - 1; i++) nullArr.push(null);
    csCharts.proyeccion = new Chart(ctx, {
        type: 'line',
        data: { labels: labelsFull, datasets: [
            { label: 'Sin enrutar (historico)', data: historico.concat([null, null, null]),
              borderColor: '#f59e0b', backgroundColor: 'rgba(245,158,11,0.15)', fill: true, tension: 0.3, pointRadius: 3 },
            { label: 'Proyeccion', data: nullArr.concat([ultimo, ultimo+tasaCrecimiento, ultimo+tasaCrecimiento*2, ultimo+tasaCrecimiento*3]),
              borderColor: '#dc2626', borderDash: [6,3], backgroundColor: 'rgba(220,38,38,0.08)', fill: true, tension: 0.3, pointRadius: 4, pointBackgroundColor: '#dc2626' }
        ]},
        options: { responsive: true, maintainAspectRatio: false,
            plugins: { legend: { position: 'bottom' }, datalabels: { display: false } },
            scales: { y: { beginAtZero: true, grid: { color: '#e2e8f0' } }, x: { grid: { display: false }, ticks: { maxRotation: 45 } } } }
    });
}

function renderCSTablaRendimiento(empStats) {
    const tbody = document.getElementById('cs-tbody-rendimiento');
    const maxRiesgo = empStats.length > 0 ? empStats[0].riesgo : 1;
    tbody.innerHTML = empStats.slice(0, 50).map(function(e, i) {
        const ratio = e.riesgo / maxRiesgo;
        var bc, bt, accion;
        if (ratio > 0.6)      { bc='critico'; bt='🔴 CRITICO';  accion='Intervencion inmediata. Redistribuir carga.'; }
        else if (ratio > 0.3) { bc='alto';    bt='🟠 ALTO';     accion='Seguimiento diario. Priorizar entregas antiguas.'; }
        else if (e.avg > 5)   { bc='medio';   bt='🟡 MEDIO';    accion='Monitorear dias de antiguedad altos.'; }
        else                  { bc='bajo';    bt='🟢 BAJO';     accion='Mantener ritmo. Buen rendimiento.'; }
        return '<tr>'
            + '<td style="font-weight:700;color:var(--text-muted)">'+(i+1)+'</td>'
            + '<td style="font-weight:600">'+e.emp+'</td>'
            + '<td style="text-align:center;font-weight:700">'+e.count+'</td>'
            + '<td style="text-align:center">'+e.avg+' dias</td>'
            + '<td style="text-align:center;color:'+(e.max>10?'#dc2626':'#1e293b')+';font-weight:'+(e.max>10?'700':'400')+'">'+e.max+' dias</td>'
            + '<td style="text-align:center"><span class="cs-riesgo-score">'+e.riesgo.toLocaleString()+'</span></td>'
            + '<td style="text-align:center"><span class="cs-badge-riesgo '+bc+'">'+bt+'</span></td>'
            + '<td class="cs-accion">'+accion+'</td>'
            + '</tr>';
    }).join('');
}

function renderCSProyeccionInfo({ totalSinEnrutar, tasaCrecimiento, proyManana, enriched }) {
    const diasProm = enriched.length > 0
        ? (enriched.reduce(function(a,e){ return a+e.dias; }, 0) / enriched.length).toFixed(1) : 0;
    document.getElementById('cs-proyeccion-info').innerHTML =
        '<div class="cs-proy-grid">'
        + '<div class="cs-proy-card danger"><div class="proy-valor">'+totalSinEnrutar.toLocaleString()+'</div><div class="proy-label">Sin enrutar hoy</div></div>'
        + '<div class="cs-proy-card warning"><div class="proy-valor">+'+(tasaCrecimiento>0?tasaCrecimiento.toLocaleString():'0')+'/dia</div><div class="proy-label">Tasa de crecimiento</div></div>'
        + '<div class="cs-proy-card danger"><div class="proy-valor">~'+proyManana.toLocaleString()+'</div><div class="proy-label">Proyeccion manana</div></div>'
        + '<div class="cs-proy-card info"><div class="proy-valor">'+diasProm+'</div><div class="proy-label">Dias prom. en sistema</div></div>'
        + '</div>'
        + '<p style="font-size:0.78rem;color:var(--text-muted);text-align:center">Proyeccion basada en tasa de crecimiento de las ultimas 2 jornadas.</p>';
}
