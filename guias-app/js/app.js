// =====================================================
// Dashboard de Guias Pendientes por Mensajero
// =====================================================

// Estado global
let rawData = [];
let filteredData = [];
let processedData = null;
let charts = {};
let allPuntos = [];
let allFechas = [];
let puntosZona5 = []; // Puntos de escaneo que pertenecen a Zona 5

// Mapeo de columnas
let columnMapping = {
    guia: null,
    empleado: null,
    fecha: null,
    punto: null,
    ciudad: null
};

// Meses en espanol
const MESES = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];

// Identificar si un punto de escaneo pertenece a Zona 5
function esPuntoZona5(punto) {
    if (!punto) return false;
    const puntoTrim = punto.trim();

    // Zona 5: San Andrés, Inírida, Leticia, Puerto Carreño, Mitú
    const zona5Puntos = ['San Andrés', 'San Andres', 'Inírida', 'Inirida', 'Leticia', 'Puerto Carreño', 'Puerto Carreno', 'Mitú', 'Mitu'];

    return zona5Puntos.some(p => puntoTrim.toLowerCase().includes(p.toLowerCase()));
}

// Identificar si una ciudad pertenece a Zona 5 (para gráficos)
function esCiudadZona5(ciudad) {
    if (!ciudad) return false;
    const ciudadTrim = ciudad.trim();

    // Zona 5: San Andrés, Inírida, Leticia, Puerto Carreño, Mitú
    const zona5 = ['San Andrés', 'San Andres', 'Inírida', 'Inirida', 'Leticia', 'Puerto Carreño', 'Puerto Carreno', 'Mitú', 'Mitu'];

    return zona5.some(c => ciudadTrim.toLowerCase() === c.toLowerCase());
}

// Mapeo de ciudades a zonas (para gráficos)
function mapCiudadToZona(ciudad) {
    if (!ciudad) return '';
    const ciudadTrim = ciudad.trim();

    if (esCiudadZona5(ciudadTrim)) {
        return 'Zona 5';
    }

    return ciudadTrim;
}

// =====================================================
// INICIALIZACION
// =====================================================
document.addEventListener('DOMContentLoaded', () => {
    initUpload();
    initModal();
    initSearch();
    initNewAnalysis();
    initFilters();
    initDownload();
    initTabs();
});

function initUpload() {
    const uploadCard = document.getElementById('upload-card');
    const fileInput = document.getElementById('file-input');
    const btnAnalyze = document.getElementById('btn-analyze');

    uploadCard.addEventListener('click', () => fileInput.click());

    uploadCard.addEventListener('dragover', (e) => {
        e.preventDefault();
        uploadCard.style.borderColor = 'var(--primary)';
    });

    uploadCard.addEventListener('dragleave', () => {
        uploadCard.style.borderColor = '';
    });

    uploadCard.addEventListener('drop', (e) => {
        e.preventDefault();
        uploadCard.style.borderColor = '';
        if (e.dataTransfer.files.length) {
            fileInput.files = e.dataTransfer.files;
            handleFileSelect(e.dataTransfer.files[0]);
        }
    });

    fileInput.addEventListener('change', (e) => {
        if (e.target.files.length) {
            handleFileSelect(e.target.files[0]);
        }
    });

    btnAnalyze.addEventListener('click', processData);
}

function handleFileSelect(file) {
    const uploadCard = document.getElementById('upload-card');
    const fileStatus = document.getElementById('file-status');
    const statusIcon = uploadCard.querySelector('.status-icon');
    const btnAnalyze = document.getElementById('btn-analyze');
    const btnText = document.getElementById('btn-analyze-text');

    uploadCard.classList.add('loaded');
    statusIcon.classList.remove('pending');
    statusIcon.classList.add('loaded');
    fileStatus.textContent = file.name;
    btnAnalyze.disabled = false;
    btnText.textContent = 'Analizar Datos';

    const reader = new FileReader();
    reader.onload = (e) => {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array', cellDates: true });

            let bestSheet = null;
            let maxRows = 0;

            workbook.SheetNames.forEach(name => {
                const sheet = workbook.Sheets[name];
                const jsonData = XLSX.utils.sheet_to_json(sheet, { raw: false });
                console.log(`Hoja "${name}": ${jsonData.length} filas`);
                if (jsonData.length > maxRows) {
                    maxRows = jsonData.length;
                    bestSheet = name;
                }
            });

            console.log(`Usando hoja: "${bestSheet}" con ${maxRows} filas`);

            const selectedSheet = workbook.Sheets[bestSheet];
            rawData = XLSX.utils.sheet_to_json(selectedSheet, { raw: false, dateNF: 'yyyy-mm-dd', defval: '' });

            if (rawData.length === 0) {
                alert('El archivo no contiene datos');
                return;
            }

            detectColumns();
            extractFilterOptions();

            console.log('Datos cargados:', rawData.length, 'filas');
            console.log('Columnas detectadas:', columnMapping);
        } catch (error) {
            console.error('Error al leer archivo:', error);
            alert('Error al leer el archivo Excel');
        }
    };
    reader.readAsArrayBuffer(file);
}

function detectColumns() {
    if (rawData.length === 0) return;

    const columns = Object.keys(rawData[0]);
    console.log('Columnas encontradas:', columns);

    // Numero de Guia
    columnMapping.guia = columns.find(c =>
        /n[uú]mero\s*(de)?\s*gu[ií]a/i.test(c)
    ) || columns.find(c =>
        /guia|guía/i.test(c)
    ) || columns[0];

    // Empleado de entrega (columna AL)
    columnMapping.empleado = columns.find(c =>
        c === 'Empleado de entrega'
    ) || columns.find(c =>
        c.toLowerCase().includes('empleado de entrega')
    ) || columns.find(c =>
        /empleado\s*(de)?\s*entrega/i.test(c)
    ) || columns.find(c =>
        c.toLowerCase().includes('empleado') && c.toLowerCase().includes('entrega')
    );

    console.log('Columna empleado detectada:', columnMapping.empleado);

    // Tiempo de (columna N) - fecha para agrupar
    columnMapping.fecha = columns.find(c =>
        c === 'Tiempo de'
    ) || columns.find(c =>
        /^tiempo\s*de$/i.test(c)
    ) || columns.find(c =>
        /tiempo\s*(del)?\s*escaneo\s*m[aá]s\s*reciente/i.test(c)
    ) || columns.find(c =>
        /fecha|tiempo/i.test(c)
    );

    // Punto de escaneo mas reciente (columna DS)
    columnMapping.punto = columns.find(c =>
        c === 'Punto de escaneo más reciente'
    ) || columns.find(c =>
        /punto\s*(de)?\s*escaneo\s*m[aá]s\s*reciente/i.test(c)
    ) || columns.find(c =>
        /punto.*escaneo/i.test(c)
    );

    // Ciudad de Destino (columna L)
    columnMapping.ciudad = columns.find(c =>
        c === 'Ciudad de Destino'
    ) || columns.find(c =>
        /ciudad\s*(de)?\s*destino/i.test(c)
    ) || columns.find(c =>
        /ciudad/i.test(c)
    );

    console.log('Mapeo final:', columnMapping);
}

function extractFilterOptions() {
    const puntosSet = new Set();
    const puntosZona5Set = new Set();
    const fechasSet = new Set();

    // Identificar puntos de Zona 5 directamente por nombre del punto
    rawData.forEach(row => {
        const punto = row[columnMapping.punto];

        if (punto && punto.trim()) {
            const puntoTrim = punto.trim();

            // Si el punto pertenece a Zona 5, agregarlo a puntosZona5
            if (esPuntoZona5(puntoTrim)) {
                puntosZona5Set.add(puntoTrim);
            } else {
                // Los demás puntos van a la lista normal
                puntosSet.add(puntoTrim);
            }
        }

        const fechaStr = row[columnMapping.fecha];
        const fecha = parseDate(fechaStr);
        if (fecha) {
            fechasSet.add(fecha.getTime());
        }
    });

    // Guardar los puntos de Zona 5 globalmente
    puntosZona5 = Array.from(puntosZona5Set);
    allPuntos = Array.from(puntosSet).sort();
    allFechas = Array.from(fechasSet).map(t => new Date(t)).sort((a, b) => a - b);

    console.log('Puntos Zona 5 detectados:', puntosZona5);
    console.log('Otros puntos:', allPuntos);

    // Crear dropdown de puntos
    const selectPunto = document.getElementById('filter-punto');
    selectPunto.innerHTML = '<option value="">Todos los puntos</option>';

    // Si hay puntos de Zona 5, agregar opción "Zona 5"
    if (puntosZona5.length > 0) {
        const opt = document.createElement('option');
        opt.value = 'Zona 5';
        opt.textContent = 'Zona 5';
        selectPunto.appendChild(opt);
    }

    // Agregar el resto de puntos
    allPuntos.forEach(punto => {
        const opt = document.createElement('option');
        opt.value = punto;
        opt.textContent = punto;
        selectPunto.appendChild(opt);
    });

    if (allFechas.length > 0) {
        const minDate = allFechas[0];
        const maxDate = allFechas[allFechas.length - 1];
        document.getElementById('filter-fecha-desde').value = formatDateISO(minDate);
        document.getElementById('filter-fecha-hasta').value = formatDateISO(maxDate);
    }
}

function initFilters() {
    document.getElementById('btn-aplicar-filtros').addEventListener('click', applyFilters);
    document.getElementById('btn-limpiar-filtros').addEventListener('click', clearFilters);
}

function applyFilters() {
    const punto = document.getElementById('filter-punto').value;
    const fechaDesde = document.getElementById('filter-fecha-desde').value;
    const fechaHasta = document.getElementById('filter-fecha-hasta').value;

    filteredData = rawData.filter(row => {
        if (punto) {
            const rowPunto = row[columnMapping.punto] || '';

            // Si se seleccionó "Zona 5", filtrar por todos los puntos de Zona 5
            if (punto === 'Zona 5') {
                if (!puntosZona5.includes(rowPunto.trim())) return false;
            } else {
                // Filtro normal por punto específico
                if (rowPunto.trim() !== punto) return false;
            }
        }

        const fechaStr = row[columnMapping.fecha];
        const fecha = parseDate(fechaStr);

        if (fechaDesde && fecha) {
            const desde = new Date(fechaDesde);
            desde.setHours(0, 0, 0, 0);
            if (fecha < desde) return false;
        }

        if (fechaHasta && fecha) {
            const hasta = new Date(fechaHasta);
            hasta.setHours(23, 59, 59, 999);
            if (fecha > hasta) return false;
        }

        return true;
    });

    console.log('Datos filtrados:', filteredData.length, 'de', rawData.length);

    processedData = analyzeData(filteredData);
    renderKPIs();
    renderCharts();
    renderPivotTable();

    // Mostrar/ocultar botón de descargar gráficas según filtro de punto
    const btnDownloadCharts = document.getElementById('btn-download-charts');
    if (btnDownloadCharts) {
        if (punto) {
            btnDownloadCharts.classList.remove('hidden');
        } else {
            btnDownloadCharts.classList.add('hidden');
        }
    }
}

function clearFilters() {
    document.getElementById('filter-punto').value = '';
    if (allFechas.length > 0) {
        document.getElementById('filter-fecha-desde').value = formatDateISO(allFechas[0]);
        document.getElementById('filter-fecha-hasta').value = formatDateISO(allFechas[allFechas.length - 1]);
    }
    applyFilters();
}

// =====================================================
// PROCESAMIENTO DE DATOS
// =====================================================
function processData() {
    if (rawData.length === 0) {
        alert('No hay datos para procesar');
        return;
    }

    showProgress();

    setTimeout(() => {
        updateProgress(20, 'Analizando datos...');

        setTimeout(() => {
            filteredData = [...rawData];
            processedData = analyzeData(filteredData);
            updateProgress(50, 'Generando KPIs...');

            setTimeout(() => {
                renderKPIs();
                updateProgress(70, 'Creando graficos...');

                setTimeout(() => {
                    renderCharts();
                    updateProgress(90, 'Generando tabla...');

                    setTimeout(() => {
                        renderPivotTable();
                        updateProgress(100, 'Completado');

                        setTimeout(() => {
                            showDashboard();
                        }, 300);
                    }, 200);
                }, 200);
            }, 200);
        }, 200);
    }, 100);
}

function analyzeData(data) {
    const byEmpleadoFecha = {};
    const byEmpleado = {};
    const fechas = new Set();
    const guiasByCell = {};

    let totalPendientes = 0;
    let sinEnrutar = 0;

    // Encontrar la fecha mas reciente
    let fechaMasReciente = null;
    data.forEach(row => {
        const fechaStr = row[columnMapping.fecha];
        const fecha = parseDate(fechaStr);
        if (fecha) {
            if (!fechaMasReciente || fecha > fechaMasReciente) {
                fechaMasReciente = fecha;
            }
        }
    });

    // Fecha limite para "antiguos" (5 dias antes del mas reciente)
    let fechaLimiteAntiguos = null;
    if (fechaMasReciente) {
        fechaLimiteAntiguos = new Date(fechaMasReciente);
        fechaLimiteAntiguos.setDate(fechaLimiteAntiguos.getDate() - 5);
    }

    let antiguos = 0;

    data.forEach(row => {
        // Obtener empleado y formatear a Title Case
        let empleadoRaw = (row[columnMapping.empleado] || '').trim();
        let empleado = empleadoRaw ? toTitleCase(empleadoRaw) : 'Sin enrutar';

        const fechaStr = row[columnMapping.fecha];
        let fecha = parseDate(fechaStr);

        if (!fecha) {
            fecha = fechaMasReciente || new Date();
        }

        const fechaKey = formatDateShort(fecha);
        fechas.add(fechaKey);

        totalPendientes++;

        if (empleado === 'Sin enrutar') {
            sinEnrutar++;
        }

        if (fechaLimiteAntiguos && fecha <= fechaLimiteAntiguos) {
            antiguos++;
        }

        if (!byEmpleado[empleado]) {
            byEmpleado[empleado] = 0;
        }
        byEmpleado[empleado]++;

        const key = `${empleado}|${fechaKey}`;
        if (!byEmpleadoFecha[key]) {
            byEmpleadoFecha[key] = 0;
        }
        byEmpleadoFecha[key]++;

        if (!guiasByCell[key]) {
            guiasByCell[key] = [];
        }
        guiasByCell[key].push(row);
    });

    // Ordenar fechas cronologicamente
    const fechasOrdenadas = Array.from(fechas).sort((a, b) => {
        const dateA = parseDateShort(a);
        const dateB = parseDateShort(b);
        return dateA - dateB;
    });

    // Ordenar empleados: "Sin enrutar" primero, luego por total (descendente)
    const empleadosOrdenados = Object.entries(byEmpleado)
        .sort((a, b) => {
            // "Sin enrutar" siempre primero
            if (a[0] === 'Sin enrutar') return -1;
            if (b[0] === 'Sin enrutar') return 1;
            // Luego ordenar por total descendente
            return b[1] - a[1];
        })
        .map(e => e[0]);

    // Mensajero critico (excluyendo Sin enrutar)
    const empleadosSinBlanco = Object.entries(byEmpleado)
        .filter(([e]) => e !== 'Sin enrutar')
        .sort((a, b) => b[1] - a[1]);

    const mensajeroCritico = empleadosSinBlanco.length > 0
        ? { nombre: empleadosSinBlanco[0][0], total: empleadosSinBlanco[0][1] }
        : { nombre: 'N/A', total: 0 };

    const maxPorCelda = Math.max(...Object.values(byEmpleadoFecha));

    return {
        totalPendientes,
        antiguos,
        sinEnrutar,
        enRuta: totalPendientes - sinEnrutar,
        mensajeroCritico,
        byEmpleado,
        byEmpleadoFecha,
        fechas: fechasOrdenadas,
        empleados: empleadosOrdenados,
        guiasByCell,
        fechaMasReciente,
        maxPorCelda
    };
}

// Convertir a Title Case (Primera letra mayuscula)
function toTitleCase(str) {
    return str.toLowerCase().replace(/\b\w/g, char => char.toUpperCase());
}

function parseDate(dateStr) {
    if (!dateStr) return null;
    if (dateStr instanceof Date) return dateStr;

    // Numero de serie de Excel (ej: 46051)
    if (typeof dateStr === 'number' || /^\d{5}$/.test(String(dateStr).trim())) {
        const excelSerial = Number(dateStr);
        if (excelSerial > 40000 && excelSerial < 50000) {
            // Excel usa 1/1/1900 como dia 1, pero hay un bug del año bisiesto
            const excelEpoch = new Date(1899, 11, 30);
            const date = new Date(excelEpoch.getTime() + excelSerial * 24 * 60 * 60 * 1000);
            return date;
        }
    }

    const str = String(dateStr).trim();

    // Formato DD/MM/YYYY
    let match = str.match(/(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
    if (match) {
        return new Date(match[3], match[2] - 1, match[1]);
    }

    // Formato YYYY-MM-DD HH:MM:SS o YYYY-MM-DD
    match = str.match(/(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
    if (match) {
        return new Date(match[1], match[2] - 1, match[3]);
    }

    const parsed = new Date(str);
    if (!isNaN(parsed)) return parsed;

    return null;
}

// Formato 09-ene, 02-feb
function formatDateShort(date) {
    if (!date) return '';
    const d = String(date.getDate()).padStart(2, '0');
    const m = MESES[date.getMonth()];
    return `${d}-${m}`;
}

// Parsear fecha en formato corto
function parseDateShort(str) {
    const match = str.match(/(\d{2})-(\w{3})/);
    if (match) {
        const day = parseInt(match[1]);
        const monthIndex = MESES.indexOf(match[2].toLowerCase());
        if (monthIndex !== -1) {
            return new Date(2026, monthIndex, day);
        }
    }
    return new Date();
}

function formatDateISO(date) {
    if (!date) return '';
    const y = date.getFullYear();
    const m = String(date.getMonth() + 1).padStart(2, '0');
    const d = String(date.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
}

// =====================================================
// UI - PROGRESS
// =====================================================
function showProgress() {
    document.getElementById('upload-section').classList.add('hidden');
    document.getElementById('progress-section').classList.remove('hidden');
    document.getElementById('dashboard-section').classList.add('hidden');
}

function updateProgress(percent, text) {
    document.getElementById('progress-fill').style.width = percent + '%';
    document.getElementById('progress-text').textContent = percent + '%';
    document.getElementById('progress-title').textContent = text;
}

function showDashboard() {
    document.getElementById('upload-section').classList.add('hidden');
    document.getElementById('progress-section').classList.add('hidden');
    document.getElementById('dashboard-section').classList.remove('hidden');
}

// =====================================================
// RENDER KPIs
// =====================================================
function renderKPIs() {
    const container = document.getElementById('kpi-container');

    const kpis = [
        {
            emoji: '📦',
            value: processedData.totalPendientes.toLocaleString(),
            label: 'Total paquetes pendientes',
            color: 'blue'
        },
        {
            emoji: '⏰',
            value: processedData.antiguos.toLocaleString(),
            label: 'Paquetes antiguos (5+ días)',
            color: 'red'
        },
        {
            emoji: '🚨',
            value: processedData.mensajeroCritico.nombre.length > 18
                ? processedData.mensajeroCritico.nombre.substring(0, 18) + '...'
                : processedData.mensajeroCritico.nombre,
            label: `Mensajero más crítico (${processedData.mensajeroCritico.total})`,
            color: 'purple'
        },
        {
            emoji: '🚫',
            value: processedData.sinEnrutar.toLocaleString(),
            label: 'Sin enrutar',
            color: 'yellow'
        }
    ];

    container.innerHTML = kpis.map(kpi => `
        <div class="kpi-card">
            <div class="kpi-icon ${kpi.color}">
                <span class="kpi-emoji">${kpi.emoji}</span>
            </div>
            <div class="kpi-info">
                <span class="kpi-value">${kpi.value}</span>
                <span class="kpi-label">${kpi.label}</span>
            </div>
        </div>
    `).join('');
}

// =====================================================
// RENDER CHARTS
// =====================================================
function renderCharts() {
    Object.values(charts).forEach(chart => chart.destroy());
    charts = {};

    renderMensajerosChart();
    renderDistribucionChart();
}

function renderMensajerosChart() {
    const ctx = document.getElementById('chart-mensajeros').getContext('2d');

    const puntoFiltrado = document.getElementById('filter-punto').value;
    const titleElement = document.getElementById('chart-mensajeros-title');

    let data;

    if (puntoFiltrado) {
        // Contar ciudades del punto filtrado
        const byCiudad = {};
        filteredData.forEach(row => {
            const ciudad = mapCiudadToZona(row[columnMapping.ciudad] || '');
            if (ciudad) byCiudad[ciudad] = (byCiudad[ciudad] || 0) + 1;
        });
        const numCiudades = Object.keys(byCiudad).length;

        const esBogota = puntoFiltrado.toLowerCase().includes('bogot');

        if (numCiudades > 1 && !esBogota) {
            // Región (cund, tunja, meta): Top 10 por municipio
            titleElement.textContent = `Top 10 pendientes por municipio - ${puntoFiltrado}`;
            data = Object.entries(byCiudad)
                .sort((a, b) => b[1] - a[1])
                .slice(0, 10);
        } else if (numCiudades > 1 && esBogota) {
            // Bogotá con múltiples localidades: Top 5 por localidad
            titleElement.textContent = `Top 5 pendientes por localidad - ${puntoFiltrado}`;
            data = Object.entries(byCiudad)
                .sort((a, b) => b[1] - a[1])
                .slice(0, 5);
        } else {
            // Una sola localidad: Top 5 mensajeros críticos
            titleElement.textContent = `Top 5 mensajeros críticos - ${puntoFiltrado}`;
            data = Object.entries(processedData.byEmpleado)
                .filter(([e]) => e !== 'Sin enrutar')
                .sort((a, b) => b[1] - a[1])
                .slice(0, 5);
        }
    } else {
        // Sin filtro: Top 5 puntos críticos
        titleElement.textContent = 'Top 5 puntos críticos';
        const byPunto = {};
        filteredData.forEach(row => {
            const punto = (row[columnMapping.punto] || '').trim();
            if (punto) byPunto[punto] = (byPunto[punto] || 0) + 1;
        });
        data = Object.entries(byPunto)
            .sort((a, b) => b[1] - a[1])
            .slice(0, 5);
    }

    // Colores según cantidad de barras
    const barColors = data.length > 5
        ? ['#dc2626', '#ef4444', '#f97316', '#fb923c', '#fdba74', '#fbbf24', '#f59e0b', '#d97706', '#b45309', '#92400e']
        : ['#dc2626', '#ef4444', '#f97316', '#fb923c', '#fdba74'];

    // Title Case: primera letra mayúscula, resto minúscula
    const toTitleCase = (str) => str.toLowerCase().replace(/\b\w/g, c => c.toUpperCase());

    charts.mensajeros = new Chart(ctx, {
        type: 'bar',
        data: {
            labels: data.map(d => {
                const name = toTitleCase(d[0]);
                return name.length > 25 ? name.substring(0, 25) + '...' : name;
            }),
            datasets: [{
                label: 'Pendientes',
                data: data.map(d => d[1]),
                backgroundColor: barColors,
                borderRadius: 4
            }]
        },
        plugins: [ChartDataLabels],
        options: {
            indexAxis: 'y',
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: { display: false },
                datalabels: {
                    anchor: 'center',
                    align: 'center',
                    color: '#ffffff',
                    font: { weight: 'bold', size: 12 },
                    formatter: (value) => value
                }
            },
            scales: {
                x: {
                    beginAtZero: true,
                    grid: { color: '#e2e8f0' }
                },
                y: {
                    grid: { display: false }
                }
            }
        }
    });
}

function renderDistribucionChart() {
    const ctx = document.getElementById('chart-distribucion').getContext('2d');

    const total = processedData.enRuta + processedData.sinEnrutar;

    charts.distribucion = new Chart(ctx, {
        type: 'doughnut',
        data: {
            labels: ['En ruta (asignados)', 'Sin enrutar'],
            datasets: [{
                data: [processedData.enRuta, processedData.sinEnrutar],
                backgroundColor: ['#22c55e', '#f59e0b'],
                borderWidth: 0
            }]
        },
        plugins: [ChartDataLabels],
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: {
                    position: 'bottom'
                },
                datalabels: {
                    color: '#ffffff',
                    font: {
                        weight: 'bold',
                        size: 14
                    },
                    formatter: (value) => {
                        const porcentaje = ((value / total) * 100).toFixed(1);
                        return `${porcentaje}%`;
                    }
                }
            }
        }
    });
}

// =====================================================
// RENDER PIVOT TABLE
// =====================================================
function renderPivotTable(filterText = '') {
    const thead = document.querySelector('#pivot-table thead');
    const tbody = document.querySelector('#pivot-table tbody');

    const fechas = processedData.fechas;
    let empleados = processedData.empleados;

    if (filterText) {
        empleados = empleados.filter(e =>
            e.toLowerCase().includes(filterText.toLowerCase())
        );
    }

    // Detectar si estamos filtrando por Zona 5
    const puntoFiltrado = document.getElementById('filter-punto').value;
    const esZona5 = puntoFiltrado === 'Zona 5';

    // Si es Zona 5, agregar tabla de ciudades primero
    if (esZona5) {
        // Agrupar datos por ciudad y fecha
        const byCiudadFecha = {};
        const ciudadesSet = new Set();

        filteredData.forEach(row => {
            const ciudad = (row[columnMapping.ciudad] || '').trim();
            const fechaStr = row[columnMapping.fecha];
            const fecha = parseDate(fechaStr);

            if (ciudad && fecha) {
                ciudadesSet.add(ciudad);
                const fechaKey = formatDateShort(fecha);
                const key = `${ciudad}|${fechaKey}`;
                if (!byCiudadFecha[key]) {
                    byCiudadFecha[key] = [];
                }
                byCiudadFecha[key].push(row);
            }
        });

        const ciudades = Array.from(ciudadesSet).sort();

        // Renderizar tabla de ciudades
        thead.innerHTML = `
            <tr style="background: #dc2626; color: white;">
                <th colspan="${fechas.length + 2}" style="text-align: center; padding: 8px;">Detalle por Región - Zona 5</th>
            </tr>
            <tr>
                <th>Región</th>
                ${fechas.map(f => `<th>${f}</th>`).join('')}
                <th>Total</th>
            </tr>
        `;

        const totalFechas = fechas.length;

        tbody.innerHTML = ciudades.map(ciudad => {
            let total = 0;

            const cells = fechas.map((fecha, fechaIdx) => {
                const key = `${ciudad}|${fecha}`;
                const guias = byCiudadFecha[key] || [];
                const count = guias.length;
                total += count;

                if (count === 0) {
                    return `<td class="cell-0"></td>`;
                }

                // Color basado en antigüedad
                const diasDesdeReciente = totalFechas - 1 - fechaIdx;
                let colorClass;
                if (diasDesdeReciente <= 1) {
                    colorClass = 'cell-green';
                } else if (diasDesdeReciente <= 3) {
                    colorClass = 'cell-orange';
                } else {
                    colorClass = 'cell-red';
                }

                return `<td class="${colorClass} clickable" data-ciudad="${ciudad}" data-fecha="${fecha}" data-tipo="ciudad-fecha">${count}</td>`;
            }).join('');

            return `
                <tr>
                    <td style="font-weight: 600;">${ciudad}</td>
                    ${cells}
                    <td class="cell-neutral clickable" style="font-weight: bold;" data-ciudad="${ciudad}" data-tipo="total-ciudad">${total}</td>
                </tr>
            `;
        }).join('');

        // Fila de totales por fecha
        const totalRowCiudades = fechas.map(fecha => {
            let sum = 0;
            ciudades.forEach(ciudad => {
                const key = `${ciudad}|${fecha}`;
                sum += (byCiudadFecha[key] || []).length;
            });
            return sum;
        });

        const grandTotalCiudades = totalRowCiudades.reduce((a, b) => a + b, 0);

        tbody.innerHTML += `
            <tr style="font-weight: bold; background: #f1f5f9;">
                <td>Total general</td>
                ${totalRowCiudades.map((t, idx) => {
                    if (t > 0) {
                        return `<td class="clickable" data-fecha="${fechas[idx]}" data-tipo="total-fecha">${t}</td>`;
                    }
                    return `<td>${t || ''}</td>`;
                }).join('')}
                <td class="clickable" data-tipo="total-general">${grandTotalCiudades}</td>
            </tr>
        `;

        // Agregar separador y título para tabla de empleados
        tbody.innerHTML += `
            <tr style="background: #1e293b; color: white;">
                <th colspan="${fechas.length + 2}" style="text-align: center; padding: 8px;">Detalle por Empleado</th>
            </tr>
            <tr>
                <th>Empleado de entrega</th>
                ${fechas.map(f => `<th>${f}</th>`).join('')}
                <th>Total general</th>
            </tr>
        `;
    } else {
        // Tabla normal sin Zona 5
        thead.innerHTML = `
            <tr>
                <th>Empleado de entrega</th>
                ${fechas.map(f => `<th>${f}</th>`).join('')}
                <th>Total general</th>
            </tr>
        `;
    }

    const totalFechas = fechas.length;

    const empleadosHTML = empleados.map(empleado => {
        const isSinEnrutar = empleado === 'Sin enrutar';
        let total = 0;

        const cells = fechas.map((fecha, fechaIdx) => {
            const key = `${empleado}|${fecha}`;
            const count = processedData.byEmpleadoFecha[key] || 0;
            total += count;

            if (count === 0) {
                const emptyClass = isSinEnrutar ? 'cell-yellow' : 'cell-0';
                return `<td class="${emptyClass}"></td>`;
            }

            // Color basado en antigüedad de la fecha
            let colorClass;
            if (isSinEnrutar) {
                colorClass = 'cell-yellow';
            } else {
                const diasDesdeReciente = totalFechas - 1 - fechaIdx;
                if (diasDesdeReciente <= 1) {
                    colorClass = 'cell-green';
                } else if (diasDesdeReciente <= 3) {
                    colorClass = 'cell-orange';
                } else {
                    colorClass = 'cell-red';
                }
            }

            return `<td class="${colorClass} clickable" data-empleado="${empleado}" data-fecha="${fecha}">${count}</td>`;
        }).join('');

        // Total sin colores (o amarillo si es Sin enrutar)
        const totalClass = isSinEnrutar ? 'cell-yellow' : 'cell-neutral';

        return `
            <tr class="${isSinEnrutar ? 'row-blank' : ''}">
                <td>${empleado}</td>
                ${cells}
                <td class="${totalClass} clickable" data-empleado="${empleado}" data-tipo="total-empleado">${total}</td>
            </tr>
        `;
    }).join('');

    // Agregar empleados al tbody (concatenar si es Zona 5, reemplazar si no)
    if (esZona5) {
        tbody.innerHTML += empleadosHTML;
    } else {
        tbody.innerHTML = empleadosHTML;
    }

    // Fila de totales
    const totalRow = fechas.map(fecha => {
        let sum = 0;
        empleados.forEach(empleado => {
            const key = `${empleado}|${fecha}`;
            sum += processedData.byEmpleadoFecha[key] || 0;
        });
        return sum;
    });

    const grandTotal = totalRow.reduce((a, b) => a + b, 0);

    tbody.innerHTML += `
        <tr style="font-weight: bold; background: #f1f5f9;">
            <td>Total general</td>
            ${totalRow.map((t, idx) => {
                if (t > 0) {
                    return `<td class="clickable" data-fecha="${fechas[idx]}" data-tipo="total-fecha">${t}</td>`;
                }
                return `<td>${t || ''}</td>`;
            }).join('')}
            <td class="clickable" data-tipo="total-general">${grandTotal}</td>
        </tr>
    `;

    tbody.querySelectorAll('.clickable').forEach(cell => {
        cell.addEventListener('click', () => {
            const tipo = cell.dataset.tipo;

            if (tipo === 'total-fecha') {
                // Mostrar todas las guías de esa fecha
                const fecha = cell.dataset.fecha;
                showDetailByFecha(fecha);
            } else if (tipo === 'total-general') {
                // Mostrar todas las guías
                showDetailAll();
            } else if (tipo === 'total-empleado') {
                // Mostrar todas las guías de ese empleado
                const empleado = cell.dataset.empleado;
                showDetailByEmpleado(empleado);
            } else if (tipo === 'ciudad-fecha') {
                // Mostrar todas las guías de esa ciudad en esa fecha
                const ciudad = cell.dataset.ciudad;
                const fecha = cell.dataset.fecha;
                showDetailByCiudadFecha(ciudad, fecha);
            } else if (tipo === 'total-ciudad') {
                // Mostrar todas las guías de esa ciudad
                const ciudad = cell.dataset.ciudad;
                showDetailByCiudad(ciudad);
            } else {
                // Celda normal: empleado + fecha
                const empleado = cell.dataset.empleado;
                const fecha = cell.dataset.fecha;
                showDetail(empleado, fecha);
            }
        });
    });
}

function getRelativeColorClass(count, maxValue) {
    if (count === 0) return 'cell-0';

    const ratio = count / maxValue;

    if (ratio <= 0.1) return 'cell-1';
    if (ratio <= 0.2) return 'cell-2';
    if (ratio <= 0.3) return 'cell-3';
    if (ratio <= 0.4) return 'cell-4';
    if (ratio <= 0.5) return 'cell-5';
    if (ratio <= 0.6) return 'cell-6';
    if (ratio <= 0.7) return 'cell-7';
    if (ratio <= 0.85) return 'cell-8';
    if (ratio <= 0.95) return 'cell-9';
    return 'cell-10';
}

// =====================================================
// MODAL DETALLE
// =====================================================
function initModal() {
    const modal = document.getElementById('modal-detalle');
    const closeBtn = document.getElementById('modal-close');

    closeBtn.addEventListener('click', () => {
        modal.classList.add('hidden');
    });

    modal.addEventListener('click', (e) => {
        if (e.target === modal) {
            modal.classList.add('hidden');
        }
    });

    document.addEventListener('keydown', (e) => {
        if (e.key === 'Escape') {
            modal.classList.add('hidden');
        }
    });
}

function showDetail(empleado, fecha) {
    const key = `${empleado}|${fecha}`;
    const guias = processedData.guiasByCell[key] || [];

    if (guias.length === 0) return;

    const modal = document.getElementById('modal-detalle');
    const title = document.getElementById('modal-title');
    const info = document.getElementById('modal-info');
    const thead = document.querySelector('#modal-table thead');
    const tbody = document.querySelector('#modal-table tbody');

    title.textContent = `Detalle de guías`;

    // Lista de numeros de guia para copiar
    const guiaNumbers = guias.map(row => row[columnMapping.guia] || '').filter(g => g);

    info.innerHTML = `
        <div class="modal-info-item">
            <span class="modal-info-label">Mensajero</span>
            <span class="modal-info-value">${empleado}</span>
        </div>
        <div class="modal-info-item">
            <span class="modal-info-label">Fecha</span>
            <span class="modal-info-value">${fecha}</span>
        </div>
        <div class="modal-info-item">
            <span class="modal-info-label">Cantidad</span>
            <span class="modal-info-value">${guias.length} guías</span>
        </div>
        <div class="modal-info-item">
            <button class="btn-copy" onclick="copyGuias('${guiaNumbers.join('\\n')}')">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" width="16" height="16">
                    <rect x="9" y="9" width="13" height="13" rx="2" ry="2"></rect>
                    <path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"></path>
                </svg>
                Copiar guías
            </button>
        </div>
    `;

    // Solo mostrar Numero de Guia y Ciudad de Destino
    const colGuia = columnMapping.guia;
    const colCiudad = columnMapping.ciudad;

    thead.innerHTML = `
        <tr>
            <th>Número de guía</th>
            <th>Ciudad de destino</th>
        </tr>
    `;

    tbody.innerHTML = guias.map(row => `
        <tr>
            <td>${row[colGuia] || ''}</td>
            <td>${row[colCiudad] || ''}</td>
        </tr>
    `).join('');

    modal.classList.remove('hidden');
}

// Mostrar detalle de todas las guías de un empleado
function showDetailByEmpleado(empleado) {
    // Recopilar todas las guías de ese empleado
    const guias = [];
    processedData.fechas.forEach(fecha => {
        const key = `${empleado}|${fecha}`;
        const guiasEmpleado = processedData.guiasByCell[key] || [];
        guias.push(...guiasEmpleado);
    });

    if (guias.length === 0) return;

    const modal = document.getElementById('modal-detalle');
    const title = document.getElementById('modal-title');
    const info = document.getElementById('modal-info');
    const thead = document.querySelector('#modal-table thead');
    const tbody = document.querySelector('#modal-table tbody');

    title.textContent = `Detalle de guías`;

    const guiaNumbers = guias.map(row => row[columnMapping.guia] || '').filter(g => g);

    info.innerHTML = `
        <div class="modal-info-item">
            <span class="modal-info-label">Mensajero</span>
            <span class="modal-info-value">${empleado}</span>
        </div>
        <div class="modal-info-item">
            <span class="modal-info-label">Total</span>
            <span class="modal-info-value">${guias.length} guías</span>
        </div>
        <div class="modal-info-item">
            <button class="btn-copy" onclick="copyGuias('${guiaNumbers.join('\\n')}')">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" width="16" height="16">
                    <rect x="9" y="9" width="13" height="13" rx="2" ry="2"></rect>
                    <path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"></path>
                </svg>
                Copiar guías
            </button>
        </div>
    `;

    const colGuia = columnMapping.guia;
    const colCiudad = columnMapping.ciudad;

    thead.innerHTML = `
        <tr>
            <th>Número de guía</th>
            <th>Ciudad de destino</th>
        </tr>
    `;

    tbody.innerHTML = guias.map(row => `
        <tr>
            <td>${row[colGuia] || ''}</td>
            <td>${row[colCiudad] || ''}</td>
        </tr>
    `).join('');

    modal.classList.remove('hidden');
}

// Mostrar detalle de todas las guías de una fecha
function showDetailByFecha(fecha) {
    // Recopilar todas las guías de esa fecha
    const guias = [];
    processedData.empleados.forEach(empleado => {
        const key = `${empleado}|${fecha}`;
        const guiasEmpleado = processedData.guiasByCell[key] || [];
        guias.push(...guiasEmpleado);
    });

    if (guias.length === 0) return;

    const modal = document.getElementById('modal-detalle');
    const title = document.getElementById('modal-title');
    const info = document.getElementById('modal-info');
    const thead = document.querySelector('#modal-table thead');
    const tbody = document.querySelector('#modal-table tbody');

    title.textContent = `Detalle de guías`;

    const guiaNumbers = guias.map(row => row[columnMapping.guia] || '').filter(g => g);

    info.innerHTML = `
        <div class="modal-info-item">
            <span class="modal-info-label">Fecha</span>
            <span class="modal-info-value">${fecha}</span>
        </div>
        <div class="modal-info-item">
            <span class="modal-info-label">Total</span>
            <span class="modal-info-value">${guias.length} guías</span>
        </div>
        <div class="modal-info-item">
            <button class="btn-copy" onclick="copyGuias('${guiaNumbers.join('\\n')}')">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" width="16" height="16">
                    <rect x="9" y="9" width="13" height="13" rx="2" ry="2"></rect>
                    <path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"></path>
                </svg>
                Copiar guías
            </button>
        </div>
    `;

    const colGuia = columnMapping.guia;
    const colCiudad = columnMapping.ciudad;

    thead.innerHTML = `
        <tr>
            <th>Número de guía</th>
            <th>Ciudad de destino</th>
        </tr>
    `;

    tbody.innerHTML = guias.map(row => `
        <tr>
            <td>${row[colGuia] || ''}</td>
            <td>${row[colCiudad] || ''}</td>
        </tr>
    `).join('');

    modal.classList.remove('hidden');
}

// Mostrar detalle de todas las guías de una ciudad en una fecha específica
function showDetailByCiudadFecha(ciudad, fecha) {
    const guias = filteredData.filter(row => {
        const rowCiudad = (row[columnMapping.ciudad] || '').trim();
        const fechaStr = row[columnMapping.fecha];
        const rowFecha = parseDate(fechaStr);
        const fechaKey = rowFecha ? formatDateShort(rowFecha) : '';

        return rowCiudad === ciudad && fechaKey === fecha;
    });

    if (guias.length === 0) return;

    const modal = document.getElementById('modal-detalle');
    const title = document.getElementById('modal-title');
    const info = document.getElementById('modal-info');
    const thead = document.querySelector('#modal-table thead');
    const tbody = document.querySelector('#modal-table tbody');

    title.textContent = `Detalle de guías`;

    const guiaNumbers = guias.map(row => row[columnMapping.guia] || '').filter(g => g);

    info.innerHTML = `
        <div class="modal-info-item">
            <span class="modal-info-label">Región</span>
            <span class="modal-info-value">${ciudad}</span>
        </div>
        <div class="modal-info-item">
            <span class="modal-info-label">Fecha</span>
            <span class="modal-info-value">${fecha}</span>
        </div>
        <div class="modal-info-item">
            <span class="modal-info-label">Cantidad</span>
            <span class="modal-info-value">${guias.length} guías</span>
        </div>
        <div class="modal-info-item">
            <button class="btn-copy" onclick="copyGuias('${guiaNumbers.join('\\n')}')">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" width="16" height="16">
                    <rect x="9" y="9" width="13" height="13" rx="2" ry="2"></rect>
                    <path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"></path>
                </svg>
                Copiar guías
            </button>
        </div>
    `;

    const colGuia = columnMapping.guia;
    const colCiudad = columnMapping.ciudad;

    thead.innerHTML = `
        <tr>
            <th>Número de guía</th>
            <th>Ciudad de destino</th>
        </tr>
    `;

    tbody.innerHTML = guias.map(row => `
        <tr>
            <td>${row[colGuia] || ''}</td>
            <td>${row[colCiudad] || ''}</td>
        </tr>
    `).join('');

    modal.classList.remove('hidden');
}

// Mostrar detalle de todas las guías de una ciudad
function showDetailByCiudad(ciudad) {
    const guias = filteredData.filter(row => {
        const rowCiudad = (row[columnMapping.ciudad] || '').trim();
        return rowCiudad === ciudad;
    });

    if (guias.length === 0) return;

    const modal = document.getElementById('modal-detalle');
    const title = document.getElementById('modal-title');
    const info = document.getElementById('modal-info');
    const thead = document.querySelector('#modal-table thead');
    const tbody = document.querySelector('#modal-table tbody');

    title.textContent = `Detalle de guías`;

    const guiaNumbers = guias.map(row => row[columnMapping.guia] || '').filter(g => g);

    info.innerHTML = `
        <div class="modal-info-item">
            <span class="modal-info-label">Región</span>
            <span class="modal-info-value">${ciudad}</span>
        </div>
        <div class="modal-info-item">
            <span class="modal-info-label">Total</span>
            <span class="modal-info-value">${guias.length} guías</span>
        </div>
        <div class="modal-info-item">
            <button class="btn-copy" onclick="copyGuias('${guiaNumbers.join('\\n')}')">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" width="16" height="16">
                    <rect x="9" y="9" width="13" height="13" rx="2" ry="2"></rect>
                    <path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"></path>
                </svg>
                Copiar guías
            </button>
        </div>
    `;

    const colGuia = columnMapping.guia;
    const colCiudad = columnMapping.ciudad;

    thead.innerHTML = `
        <tr>
            <th>Número de guía</th>
            <th>Ciudad de destino</th>
        </tr>
    `;

    tbody.innerHTML = guias.map(row => `
        <tr>
            <td>${row[colGuia] || ''}</td>
            <td>${row[colCiudad] || ''}</td>
        </tr>
    `).join('');

    modal.classList.remove('hidden');
}

// Mostrar detalle de todas las guías (total general)
function showDetailAll() {
    if (filteredData.length === 0) return;

    const modal = document.getElementById('modal-detalle');
    const title = document.getElementById('modal-title');
    const info = document.getElementById('modal-info');
    const thead = document.querySelector('#modal-table thead');
    const tbody = document.querySelector('#modal-table tbody');

    title.textContent = `Detalle de guías`;

    const guiaNumbers = filteredData.map(row => row[columnMapping.guia] || '').filter(g => g);

    info.innerHTML = `
        <div class="modal-info-item">
            <span class="modal-info-label">Total general</span>
            <span class="modal-info-value">${filteredData.length} guías</span>
        </div>
        <div class="modal-info-item">
            <button class="btn-copy" onclick="copyGuias('${guiaNumbers.join('\\n')}')">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" width="16" height="16">
                    <rect x="9" y="9" width="13" height="13" rx="2" ry="2"></rect>
                    <path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"></path>
                </svg>
                Copiar guías
            </button>
        </div>
    `;

    const colGuia = columnMapping.guia;
    const colCiudad = columnMapping.ciudad;

    thead.innerHTML = `
        <tr>
            <th>Número de guía</th>
            <th>Ciudad de destino</th>
        </tr>
    `;

    // Limitar a 1000 filas para no sobrecargar
    const guiasToShow = filteredData.slice(0, 1000);

    tbody.innerHTML = guiasToShow.map(row => `
        <tr>
            <td>${row[colGuia] || ''}</td>
            <td>${row[colCiudad] || ''}</td>
        </tr>
    `).join('');

    if (filteredData.length > 1000) {
        tbody.innerHTML += `<tr><td colspan="2" style="text-align:center; color:#64748b;">Mostrando 1000 de ${filteredData.length} guías...</td></tr>`;
    }

    modal.classList.remove('hidden');
}

// Funcion global para copiar guias
function copyGuias(text) {
    const guiasText = text.replace(/\\n/g, '\n');
    navigator.clipboard.writeText(guiasText).then(() => {
        // Cambiar texto del boton temporalmente
        const btn = document.querySelector('.btn-copy');
        const originalText = btn.innerHTML;
        btn.innerHTML = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" width="16" height="16"><polyline points="20 6 9 17 4 12"></polyline></svg> Copiado!';
        btn.style.background = '#22c55e';
        setTimeout(() => {
            btn.innerHTML = originalText;
            btn.style.background = '';
        }, 2000);
    }).catch(err => {
        console.error('Error al copiar:', err);
        alert('Error al copiar. Intenta de nuevo.');
    });
}

// =====================================================
// SEARCH
// =====================================================
function initSearch() {
    const searchInput = document.getElementById('search-table');
    let timeout;

    searchInput.addEventListener('input', (e) => {
        clearTimeout(timeout);
        timeout = setTimeout(() => {
            renderPivotTable(e.target.value);
        }, 300);
    });
}

// =====================================================
// DOWNLOAD EXCEL
// =====================================================
function initDownload() {
    document.getElementById('btn-download-excel').addEventListener('click', downloadExcel);
    document.getElementById('btn-download-image').addEventListener('click', downloadImage);
    document.getElementById('btn-download-charts').addEventListener('click', downloadChartsImage);
}

async function downloadChartsImage() {
    if (!processedData || filteredData.length === 0) {
        alert('No hay datos para descargar');
        return;
    }

    const punto = document.getElementById('filter-punto').value;
    if (!punto) return;

    // Crear contenedor temporal
    const container = document.createElement('div');
    container.style.cssText = `
        position: fixed;
        left: -9999px;
        top: 0;
        background: white;
        padding: 20px;
        font-family: 'Segoe UI', system-ui, sans-serif;
        width: 900px;
    `;

    // Grid de dos gráficas
    const chartsGrid = document.createElement('div');
    chartsGrid.style.cssText = 'display: flex; gap: 20px;';

    // Determinar si es región (múltiples ciudades) o una sola localidad
    const byCiudadChart = {};
    filteredData.forEach(row => {
        const ciudad = (row[columnMapping.ciudad] || '').trim();
        if (ciudad) byCiudadChart[ciudad] = (byCiudadChart[ciudad] || 0) + 1;
    });
    const numCiudadesChart = Object.keys(byCiudadChart).length;
    const esBogotaChart = punto.toLowerCase().includes('bogot');
    const esRegionChart = numCiudadesChart > 1 && !esBogotaChart;
    const esBogotaMulti = numCiudadesChart > 1 && esBogotaChart;

    // Gráfica 1: Top mensajeros, municipios o localidades según contexto
    const chart1Div = document.createElement('div');
    chart1Div.style.cssText = 'flex: 1; background: #f8fafc; border-radius: 8px; padding: 15px;';
    const chart1Title = esRegionChart ? `Top 10 pendientes por municipio` : esBogotaMulti ? `Top 5 pendientes por localidad` : `Top 5 mensajeros críticos`;
    chart1Div.innerHTML = `<h4 style="margin: 0 0 10px; font-size: 0.85rem; color: #1e293b;">${chart1Title}</h4>`;

    const canvas1 = document.createElement('canvas');
    canvas1.width = 400;
    canvas1.height = esRegionChart ? 380 : 280;
    chart1Div.appendChild(canvas1);

    // Gráfica 2: Distribución
    const chart2Div = document.createElement('div');
    chart2Div.style.cssText = 'flex: 1; background: #f8fafc; border-radius: 8px; padding: 15px;';
    chart2Div.innerHTML = `<h4 style="margin: 0 0 10px; font-size: 0.85rem; color: #1e293b;">Distribución: En ruta vs Sin enrutar</h4>`;

    const canvas2 = document.createElement('canvas');
    canvas2.width = 400;
    canvas2.height = 280;
    chart2Div.appendChild(canvas2);

    chartsGrid.appendChild(chart1Div);
    chartsGrid.appendChild(chart2Div);
    container.appendChild(chartsGrid);

    document.body.appendChild(container);

    // Renderizar Chart 1: según contexto
    const toTitleCaseDl = (str) => str.toLowerCase().replace(/\b\w/g, c => c.toUpperCase());
    let chartData1;
    let chartColors1;
    if (esRegionChart) {
        chartData1 = Object.entries(byCiudadChart)
            .sort((a, b) => b[1] - a[1])
            .slice(0, 10);
        chartColors1 = ['#dc2626', '#ef4444', '#f97316', '#fb923c', '#fdba74', '#fbbf24', '#f59e0b', '#d97706', '#b45309', '#92400e'];
    } else if (esBogotaMulti) {
        chartData1 = Object.entries(byCiudadChart)
            .sort((a, b) => b[1] - a[1])
            .slice(0, 5);
        chartColors1 = ['#dc2626', '#ef4444', '#f97316', '#fb923c', '#fdba74'];
    } else {
        chartData1 = Object.entries(processedData.byEmpleado)
            .filter(([e]) => e !== 'Sin enrutar')
            .sort((a, b) => b[1] - a[1])
            .slice(0, 5);
        chartColors1 = ['#dc2626', '#ef4444', '#f97316', '#fb923c', '#fdba74'];
    }

    const tempChart1 = new Chart(canvas1, {
        type: 'bar',
        data: {
            labels: chartData1.map(d => {
                const name = toTitleCaseDl(d[0]);
                return name.length > 25 ? name.substring(0, 25) + '...' : name;
            }),
            datasets: [{
                label: 'Pendientes',
                data: chartData1.map(d => d[1]),
                backgroundColor: chartColors1,
                borderRadius: 4
            }]
        },
        plugins: [ChartDataLabels],
        options: {
            indexAxis: 'y',
            responsive: false,
            animation: false,
            plugins: {
                legend: { display: false },
                datalabels: {
                    anchor: 'center',
                    align: 'center',
                    color: '#ffffff',
                    font: { weight: 'bold', size: 12 },
                    formatter: (value) => value
                }
            },
            scales: {
                x: { beginAtZero: true, grid: { color: '#e2e8f0' } },
                y: { grid: { display: false } }
            }
        }
    });

    // Renderizar Chart 2: Distribución
    const totalDist = processedData.enRuta + processedData.sinEnrutar;
    const tempChart2 = new Chart(canvas2, {
        type: 'doughnut',
        data: {
            labels: ['En ruta (asignados)', 'Sin enrutar'],
            datasets: [{
                data: [processedData.enRuta, processedData.sinEnrutar],
                backgroundColor: ['#22c55e', '#f59e0b'],
                borderWidth: 0
            }]
        },
        plugins: [ChartDataLabels],
        options: {
            responsive: false,
            animation: false,
            plugins: {
                legend: { position: 'bottom' },
                datalabels: {
                    color: '#ffffff',
                    font: { weight: 'bold', size: 14 },
                    formatter: (value) => {
                        const pct = ((value / totalDist) * 100).toFixed(1);
                        return `${pct}%`;
                    }
                }
            }
        }
    });

    // Esperar a que los charts se rendericen
    await new Promise(resolve => setTimeout(resolve, 500));

    try {
        const capturedCanvas = await html2canvas(container, {
            scale: 2,
            backgroundColor: '#ffffff',
            logging: false
        });

        const link = document.createElement('a');
        const fechaHoy = new Date();
        const fechaStr = `${fechaHoy.getFullYear()}${String(fechaHoy.getMonth()+1).padStart(2,'0')}${String(fechaHoy.getDate()).padStart(2,'0')}`;
        link.download = `Graficas_${punto.replace(/[^a-zA-Z0-9]/g, '_')}_${fechaStr}.png`;
        link.href = capturedCanvas.toDataURL('image/png');
        link.click();
    } catch (error) {
        console.error('Error al generar imagen:', error);
        alert('Error al generar la imagen. Intenta de nuevo.');
    } finally {
        tempChart1.destroy();
        tempChart2.destroy();
        document.body.removeChild(container);
    }
}

async function downloadImage() {
    if (!processedData || filteredData.length === 0) {
        alert('No hay datos para descargar');
        return;
    }

    const punto = document.getElementById('filter-punto').value;
    const fechaDesde = document.getElementById('filter-fecha-desde').value;
    const fechaHasta = document.getElementById('filter-fecha-hasta').value;

    // Crear contenedor temporal para la captura
    const container = document.createElement('div');
    container.id = 'capture-container';
    container.style.cssText = `
        position: fixed;
        left: -9999px;
        top: 0;
        background: white;
        padding: 20px;
        font-family: 'Segoe UI', system-ui, sans-serif;
        min-width: 800px;
    `;

    // Header con título
    const header = document.createElement('div');
    header.style.cssText = `
        margin-bottom: 15px;
        padding-bottom: 15px;
        border-bottom: 3px solid #dc2626;
    `;
    const esZona5Download = punto === 'Zona 5';
    header.innerHTML = `
        <h2 style="margin: 0; color: #1e293b; font-size: 1.3rem;">${esZona5Download ? 'Guías pendientes por región - Zona 5' : 'Guías pendientes por mensajero'}</h2>
        <p style="margin: 0; color: #64748b; font-size: 0.85rem;">
            ${punto ? `Punto: ${punto}` : 'Todos los puntos'}
            ${fechaDesde || fechaHasta ? ` | Período: ${fechaDesde || '...'} a ${fechaHasta || '...'}` : ''}
        </p>
    `;
    container.appendChild(header);

    // KPIs resumidos
    const kpisDiv = document.createElement('div');
    kpisDiv.style.cssText = `
        display: flex;
        gap: 15px;
        margin-bottom: 15px;
    `;
    kpisDiv.innerHTML = `
        <div style="background: #dbeafe; padding: 10px 15px; border-radius: 8px; flex: 1; text-align: center;">
            <div style="font-size: 1.5rem; font-weight: bold; color: #1e40af;">${processedData.totalPendientes.toLocaleString()}</div>
            <div style="font-size: 0.75rem; color: #1e40af;">Total pendientes</div>
        </div>
        <div style="background: #fecaca; padding: 10px 15px; border-radius: 8px; flex: 1; text-align: center;">
            <div style="font-size: 1.5rem; font-weight: bold; color: #991b1b;">${processedData.antiguos.toLocaleString()}</div>
            <div style="font-size: 0.75rem; color: #991b1b;">Antiguos (5+ días)</div>
        </div>
        <div style="background: #fef3c7; padding: 10px 15px; border-radius: 8px; flex: 1; text-align: center;">
            <div style="font-size: 1.5rem; font-weight: bold; color: #92400e;">${processedData.sinEnrutar.toLocaleString()}</div>
            <div style="font-size: 0.75rem; color: #92400e;">Sin enrutar</div>
        </div>
    `;
    container.appendChild(kpisDiv);

    // Check if punto filtered with multiple cities -> two-table layout
    const ciudadesCount = {};
    if (punto) {
        filteredData.forEach(row => {
            const ciudad = (row[columnMapping.ciudad] || '').trim();
            if (ciudad) ciudadesCount[ciudad] = (ciudadesCount[ciudad] || 0) + 1;
        });
    }
    const ciudadesArr = Object.entries(ciudadesCount).sort((a, b) => b[1] - a[1]);
    const showTwoTables = punto && ciudadesArr.length > 1 && !esZona5Download;

    console.log('downloadImage - esZona5Download:', esZona5Download);
    console.log('downloadImage - showTwoTables:', showTwoTables);
    console.log('downloadImage - punto:', punto);

    // Si es Zona 5, mostrar solo tabla de regiones
    if (esZona5Download) {
        console.log('Generando tabla de regiones para Zona 5');

        // Las 5 regiones FIJAS de Zona 5 (siempre deben aparecer)
        const regionesZona5 = ['Inírida', 'Leticia', 'Mitú', 'Puerto Carreño', 'San Andrés'];

        const totalFechasCount = processedData.fechas.length;

        // Helper: color por antigüedad de fecha
        const getAgeColor = (fechaIdx) => {
            const diasDesdeReciente = totalFechasCount - 1 - fechaIdx;
            if (diasDesdeReciente <= 1) return { bg: '#dcfce7', color: '#166534' };
            if (diasDesdeReciente <= 3) return { bg: '#fed7aa', color: '#c2410c' };
            return { bg: '#fecaca', color: '#991b1b' };
        };

        // Agrupar por ciudad y fecha
        const byCiudadFecha = {};
        filteredData.forEach(row => {
            const ciudad = (row[columnMapping.ciudad] || '').trim();
            const fechaStr = row[columnMapping.fecha];
            const fecha = parseDate(fechaStr);
            if (ciudad && fecha) {
                const fechaKey = formatDateShort(fecha);
                const key = `${ciudad}|${fechaKey}`;
                if (!byCiudadFecha[key]) {
                    byCiudadFecha[key] = 0;
                }
                byCiudadFecha[key]++;
            }
        });

        console.log('Ciudades con datos:', Object.keys(byCiudadFecha));

        // Crear tabla con diseño mejorado similar al dashboard
        const tableContainer = document.createElement('div');
        tableContainer.style.cssText = 'overflow: visible; margin-top: 20px;';

        const table = document.createElement('table');
        table.style.cssText = `
            width: 100%;
            border-collapse: collapse;
            font-size: 0.85rem;
            box-shadow: 0 1px 3px 0 rgba(0, 0, 0, 0.1);
        `;

        // Header de la tabla
        const thead = document.createElement('thead');
        thead.innerHTML = `
            <tr style="background: #dc2626; color: white;">
                <th style="padding: 12px 16px; text-align: left; border: 1px solid #b91c1c; font-weight: 700; font-size: 0.9rem;">Región</th>
                ${processedData.fechas.map(f => `<th style="padding: 12px 8px; text-align: center; border: 1px solid #b91c1c; font-weight: 700;">${f}</th>`).join('')}
                <th style="padding: 12px 16px; text-align: center; border: 1px solid #b91c1c; background: #991b1b; font-weight: 700; font-size: 0.9rem;">Total</th>
            </tr>
        `;
        table.appendChild(thead);

        // Body de la tabla
        const tbody = document.createElement('tbody');

        regionesZona5.forEach((ciudad, idx) => {
            let total = 0;

            const cells = processedData.fechas.map((fecha, fechaIdx) => {
                const key = `${ciudad}|${fecha}`;
                const count = byCiudadFecha[key] || 0;
                total += count;

                let bgColor = 'white';
                let textColor = '#1e293b';

                if (count > 0) {
                    const c = getAgeColor(fechaIdx);
                    bgColor = c.bg;
                    textColor = c.color;
                }

                return `<td style="padding: 10px 8px; text-align: center; border: 1px solid #e2e8f0; background: ${bgColor}; color: ${textColor}; font-weight: ${count > 0 ? '700' : 'normal'}; font-size: ${count > 0 ? '0.95rem' : '0.85rem'};">${count || ''}</td>`;
            }).join('');

            const rowBg = idx % 2 === 0 ? '#ffffff' : '#f8fafc';

            tbody.innerHTML += `
                <tr style="background: ${rowBg};">
                    <td style="padding: 10px 16px; border: 1px solid #e2e8f0; font-weight: 700; color: #1e293b; font-size: 0.9rem;">${ciudad}</td>
                    ${cells}
                    <td style="padding: 10px 16px; text-align: center; border: 1px solid #e2e8f0; font-weight: 800; background: #f1f5f9; color: #1e293b; font-size: 0.95rem;">${total}</td>
                </tr>
            `;
        });

        // Fila de totales
        const totalRowCiudades = processedData.fechas.map(fecha => {
            let sum = 0;
            regionesZona5.forEach(ciudad => {
                const key = `${ciudad}|${fecha}`;
                sum += byCiudadFecha[key] || 0;
            });
            return sum;
        });
        const grandTotalCiudades = totalRowCiudades.reduce((a, b) => a + b, 0);

        tbody.innerHTML += `
            <tr style="background: #1e293b; color: white; font-weight: 800;">
                <td style="padding: 12px 16px; border: 1px solid #0f172a; font-size: 0.9rem;">Total general</td>
                ${totalRowCiudades.map(t => `<td style="padding: 10px 8px; text-align: center; border: 1px solid #0f172a; font-size: 0.95rem;">${t || ''}</td>`).join('')}
                <td style="padding: 12px 16px; text-align: center; border: 1px solid #0f172a; background: #dc2626; font-size: 1rem;">${grandTotalCiudades}</td>
            </tr>
        `;

        table.appendChild(tbody);
        tableContainer.appendChild(table);
        container.appendChild(tableContainer);
    } else if (showTwoTables) {
        const twoTablesDiv = document.createElement('div');
        twoTablesDiv.style.cssText = 'overflow: visible;';

        const totalFechasCount = processedData.fechas.length;

        // Helper: color por antigüedad de fecha (mismo semáforo del pivot original)
        const getAgeColor = (fechaIdx) => {
            const diasDesdeReciente = totalFechasCount - 1 - fechaIdx;
            if (diasDesdeReciente <= 1) return { bg: '#dcfce7', color: '#166534' };
            if (diasDesdeReciente <= 3) return { bg: '#fed7aa', color: '#c2410c' };
            return { bg: '#fecaca', color: '#991b1b' };
        };

        // ---- TABLE 1: Mensajeros × Fechas (pivot con semáforo) ----
        let table1HTML = `
            <div style="margin-bottom: 15px;">
                <div style="font-size: 0.85rem; font-weight: 700; color: #1e293b; margin-bottom: 6px;">
                    Pendientes por mensajero
                </div>
                <table style="width: 100%; border-collapse: collapse; font-size: 0.75rem;">
                    <thead>
                        <tr style="background: #1e293b; color: white;">
                            <th style="padding: 4px 8px; text-align: left; border: 1px solid #334155;">Empleado de entrega</th>
                            ${processedData.fechas.map(f => `<th style="padding: 4px 5px; text-align: center; border: 1px solid #334155;">${f}</th>`).join('')}
                            <th style="padding: 4px 8px; text-align: center; border: 1px solid #334155; background: #0f172a;">Total</th>
                        </tr>
                    </thead>
                    <tbody>
        `;

        processedData.empleados.forEach((empleado, idx) => {
            let total = 0;
            const isSinEnrutar = empleado === 'Sin enrutar';

            const cells = processedData.fechas.map((fecha, fechaIdx) => {
                const key = `${empleado}|${fecha}`;
                const count = processedData.byEmpleadoFecha[key] || 0;
                total += count;

                let bgColor = isSinEnrutar ? '#fef9c3' : 'white';
                let textColor = isSinEnrutar ? '#92400e' : '#1e293b';

                if (count > 0 && !isSinEnrutar) {
                    const c = getAgeColor(fechaIdx);
                    bgColor = c.bg;
                    textColor = c.color;
                }

                return `<td style="padding: 3px 5px; text-align: center; border: 1px solid #e2e8f0; background: ${bgColor}; color: ${textColor}; font-weight: ${count > 0 ? '600' : 'normal'};">${count || ''}</td>`;
            }).join('');

            const totalBg = isSinEnrutar ? '#fef9c3' : 'white';
            const rowBg = isSinEnrutar ? '#fef9c3' : (idx % 2 === 0 ? 'white' : '#f8fafc');

            table1HTML += `
                <tr style="background: ${rowBg};">
                    <td style="padding: 3px 8px; border: 1px solid #e2e8f0; background: ${isSinEnrutar ? '#fef9c3' : 'transparent'}; font-weight: ${isSinEnrutar ? 'normal' : '500'}; ${isSinEnrutar ? 'font-style: italic; color: #92400e;' : ''}">${empleado}</td>
                    ${cells}
                    <td style="padding: 3px 8px; text-align: center; border: 1px solid #e2e8f0; font-weight: bold; background: ${totalBg};">${total}</td>
                </tr>
            `;
        });

        // Fila de totales mensajeros
        const totalRowMsg = processedData.fechas.map(fecha => {
            let sum = 0;
            processedData.empleados.forEach(empleado => {
                const key = `${empleado}|${fecha}`;
                sum += processedData.byEmpleadoFecha[key] || 0;
            });
            return sum;
        });
        const grandTotalMsg = totalRowMsg.reduce((a, b) => a + b, 0);

        table1HTML += `
            <tr style="background: #1e293b; color: white; font-weight: bold;">
                <td style="padding: 4px 8px; border: 1px solid #334155;">Total general</td>
                ${totalRowMsg.map(t => `<td style="padding: 3px 5px; text-align: center; border: 1px solid #334155;">${t || ''}</td>`).join('')}
                <td style="padding: 4px 8px; text-align: center; border: 1px solid #334155; background: #dc2626;">${grandTotalMsg}</td>
            </tr>
        `;
        table1HTML += `</tbody></table></div>`;

        twoTablesDiv.innerHTML = table1HTML;
        container.appendChild(twoTablesDiv);
    } else {
    // Crear tabla (pivot original)
    const tableContainer = document.createElement('div');
    tableContainer.style.cssText = 'overflow: visible;';

    const table = document.createElement('table');
    table.style.cssText = `
        width: 100%;
        border-collapse: collapse;
        font-size: 0.75rem;
    `;

    // Header de la tabla
    const thead = document.createElement('thead');
    thead.innerHTML = `
        <tr style="background: #1e293b; color: white;">
            <th style="padding: 4px 8px; text-align: left; border: 1px solid #334155;">Empleado de entrega</th>
            ${processedData.fechas.map(f => `<th style="padding: 4px 5px; text-align: center; border: 1px solid #334155;">${f}</th>`).join('')}
            <th style="padding: 4px 8px; text-align: center; border: 1px solid #334155; background: #0f172a;">Total</th>
        </tr>
    `;
    table.appendChild(thead);

    // Body de la tabla
    const tbody = document.createElement('tbody');
    const maxValue = processedData.maxPorCelda || 1;
    const maxTotalEmpleado = Math.max(...Object.values(processedData.byEmpleado));

    const totalFechas = processedData.fechas.length;

    processedData.empleados.forEach((empleado, idx) => {
        let total = 0;
        const isSinEnrutar = empleado === 'Sin enrutar';

        const cells = processedData.fechas.map((fecha, fechaIdx) => {
            const key = `${empleado}|${fecha}`;
            const count = processedData.byEmpleadoFecha[key] || 0;
            total += count;

            // Fondo amarillo claro para fila "Sin enrutar", sino según antigüedad
            let bgColor = isSinEnrutar ? '#fef9c3' : 'white';
            let textColor = isSinEnrutar ? '#92400e' : '#1e293b';

            if (count > 0 && !isSinEnrutar) {
                // Color basado en antigüedad de la fecha (solo para filas normales)
                const diasDesdeReciente = totalFechas - 1 - fechaIdx;

                if (diasDesdeReciente <= 1) {
                    // 2 días más recientes = VERDE
                    bgColor = '#dcfce7';
                    textColor = '#166534';
                } else if (diasDesdeReciente <= 3) {
                    // 3er y 4to día = NARANJA
                    bgColor = '#fed7aa';
                    textColor = '#c2410c';
                } else {
                    // 5to día hacia atrás = ROJO
                    bgColor = '#fecaca';
                    textColor = '#991b1b';
                }
            }

            return `<td style="padding: 3px 5px; text-align: center; border: 1px solid #e2e8f0; background: ${bgColor}; color: ${textColor}; font-weight: ${count > 0 ? '600' : 'normal'};">${count || ''}</td>`;
        }).join('');

        // Total sin colores (fondo amarillo si es Sin enrutar, sino blanco)
        const totalBg = isSinEnrutar ? '#fef9c3' : 'white';
        const totalColor = '#1e293b';

        const rowBg = isSinEnrutar ? '#fef9c3' : (idx % 2 === 0 ? 'white' : '#f8fafc');
        tbody.innerHTML += `
            <tr style="background: ${rowBg};">
                <td style="padding: 3px 8px; border: 1px solid #e2e8f0; background: ${isSinEnrutar ? '#fef9c3' : 'transparent'}; font-weight: ${isSinEnrutar ? 'normal' : '500'}; ${isSinEnrutar ? 'font-style: italic; color: #92400e;' : ''}">${empleado}</td>
                ${cells}
                <td style="padding: 3px 8px; text-align: center; border: 1px solid #e2e8f0; font-weight: bold; background: ${totalBg}; color: ${totalColor};">${total}</td>
            </tr>
        `;
    });

    // Fila de totales
    const totalRow = processedData.fechas.map(fecha => {
        let sum = 0;
        processedData.empleados.forEach(empleado => {
            const key = `${empleado}|${fecha}`;
            sum += processedData.byEmpleadoFecha[key] || 0;
        });
        return sum;
    });
    const grandTotal = totalRow.reduce((a, b) => a + b, 0);

    tbody.innerHTML += `
        <tr style="background: #1e293b; color: white; font-weight: bold;">
            <td style="padding: 4px 8px; border: 1px solid #334155;">Total general</td>
            ${totalRow.map(t => `<td style="padding: 3px 5px; text-align: center; border: 1px solid #334155;">${t || ''}</td>`).join('')}
            <td style="padding: 4px 8px; text-align: center; border: 1px solid #334155; background: #dc2626;">${grandTotal}</td>
        </tr>
    `;

    table.appendChild(tbody);
    tableContainer.appendChild(table);
    container.appendChild(tableContainer);
    } // end else pivot table

    // Footer
    const footer = document.createElement('div');
    footer.style.cssText = `
        margin-top: 15px;
        padding-top: 10px;
        border-top: 1px solid #e2e8f0;
        display: flex;
        justify-content: space-between;
        font-size: 0.7rem;
        color: #94a3b8;
    `;
    const now = new Date();
    footer.innerHTML = `
        <span>Generado: ${now.toLocaleDateString('es-CO')} ${now.toLocaleTimeString('es-CO', {hour: '2-digit', minute: '2-digit'})}</span>
        <span>🟢 Últimos 2 días | 🟠 Día 3-4 | 🔴 5+ días atrás</span>
    `;
    container.appendChild(footer);

    document.body.appendChild(container);

    try {
        // Capturar como imagen
        const canvas = await html2canvas(container, {
            scale: 2,
            backgroundColor: '#ffffff',
            logging: false
        });

        // Descargar imagen
        const link = document.createElement('a');
        const fechaHoy = new Date();
        const fechaStr = `${fechaHoy.getFullYear()}${String(fechaHoy.getMonth()+1).padStart(2,'0')}${String(fechaHoy.getDate()).padStart(2,'0')}`;
        const nombreArchivo = punto
            ? `Guias_${punto.replace(/[^a-zA-Z0-9]/g, '_')}_${fechaStr}.png`
            : `Guias_Pendientes_${fechaStr}.png`;

        link.download = nombreArchivo;
        link.href = canvas.toDataURL('image/png');
        link.click();

    } catch (error) {
        console.error('Error al generar imagen:', error);
        alert('Error al generar la imagen. Intenta de nuevo.');
    } finally {
        document.body.removeChild(container);
    }
}

function downloadExcel() {
    if (!processedData || filteredData.length === 0) {
        alert('No hay datos para descargar');
        return;
    }

    // Crear workbook
    const wb = XLSX.utils.book_new();

    // Estilo para header (rojo intermedio)
    const headerStyle = {
        font: { bold: true, color: { rgb: "FFFFFF" } },
        fill: { fgColor: { rgb: "E74C3C" } },
        alignment: { horizontal: "center", vertical: "center" },
        border: {
            top: { style: "thin", color: { rgb: "000000" } },
            bottom: { style: "thin", color: { rgb: "000000" } },
            left: { style: "thin", color: { rgb: "000000" } },
            right: { style: "thin", color: { rgb: "000000" } }
        }
    };

    // ========== HOJA: Detalle ==========
    const detalleRows = [];

    // Header de Detalle
    detalleRows.push([
        'Número de guía',
        'Punto de escaneo más reciente',
        'Empleado de entrega',
        'Fecha',
        'Ciudad de Destino'
    ]);

    // Datos ordenados por empleado y fecha
    const datosOrdenados = [...filteredData].sort((a, b) => {
        const empA = (a[columnMapping.empleado] || '').trim().toLowerCase();
        const empB = (b[columnMapping.empleado] || '').trim().toLowerCase();
        if (empA !== empB) return empA.localeCompare(empB);

        const fechaA = parseDate(a[columnMapping.fecha]);
        const fechaB = parseDate(b[columnMapping.fecha]);
        return (fechaA || 0) - (fechaB || 0);
    });

    // Debug: mostrar todas las keys de la primera fila
    if (datosOrdenados.length > 0) {
        const primeraFila = datosOrdenados[0];
        console.log('Total de keys en primera fila:', Object.keys(primeraFila).length);
        console.log('Todas las keys:', Object.keys(primeraFila));

        const keysEmpleado = Object.keys(primeraFila).filter(k =>
            k.toLowerCase().includes('empleado')
        );
        console.log('Keys con "empleado":', keysEmpleado);
        keysEmpleado.forEach(k => {
            console.log(`  "${k}": "${primeraFila[k]}"`);
        });

        // Verificar si existe exactamente "Empleado de entrega"
        console.log('Existe "Empleado de entrega"?:', 'Empleado de entrega' in primeraFila);
        console.log('Valor de primeraFila["Empleado de entrega"]:', primeraFila['Empleado de entrega']);
    }

    datosOrdenados.forEach(row => {
        const fechaVal = row[columnMapping.fecha];
        const fechaParsed = parseDate(fechaVal);
        const fechaFormateada = fechaParsed ? formatDateShort(fechaParsed) : '';

        // Obtener empleado usando columnMapping (igual que en analyzeData)
        let empleadoRaw = (row[columnMapping.empleado] || '').trim();
        let empleadoValor = empleadoRaw ? toTitleCase(empleadoRaw) : 'Sin enrutar';

        detalleRows.push([
            row[columnMapping.guia] || '',
            row[columnMapping.punto] || '',
            empleadoValor,
            fechaFormateada,
            row[columnMapping.ciudad] || ''
        ]);
    });

    const wsDetalle = XLSX.utils.aoa_to_sheet(detalleRows);

    // Estilo para header de Detalle
    for (let c = 0; c < 5; c++) {
        const cellRef = XLSX.utils.encode_cell({ r: 0, c: c });
        if (wsDetalle[cellRef]) {
            wsDetalle[cellRef].s = headerStyle;
        }
    }

    wsDetalle['!cols'] = [
        { wch: 22 },
        { wch: 35 },
        { wch: 28 },
        { wch: 12 },
        { wch: 22 }
    ];

    XLSX.utils.book_append_sheet(wb, wsDetalle, 'Detalle');

    // Generar nombre de archivo
    const punto = document.getElementById('filter-punto').value;
    const fechaHoy = new Date();
    const fechaStr = `${fechaHoy.getFullYear()}${String(fechaHoy.getMonth()+1).padStart(2,'0')}${String(fechaHoy.getDate()).padStart(2,'0')}`;
    const nombreArchivo = punto
        ? `Guias_${punto.replace(/[^a-zA-Z0-9]/g, '_')}_${fechaStr}.xlsx`
        : `Guias_Pendientes_${fechaStr}.xlsx`;

    // Descargar
    XLSX.writeFile(wb, nombreArchivo);
}

// =====================================================
// NEW ANALYSIS
// =====================================================
function initNewAnalysis() {
    document.getElementById('btn-new-analysis').addEventListener('click', () => {
        rawData = [];
        filteredData = [];
        processedData = null;
        allPuntos = [];
        allFechas = [];
        puntosZona5 = [];

        const uploadCard = document.getElementById('upload-card');
        const fileStatus = document.getElementById('file-status');
        const statusIcon = uploadCard.querySelector('.status-icon');
        const btnAnalyze = document.getElementById('btn-analyze');
        const btnText = document.getElementById('btn-analyze-text');
        const fileInput = document.getElementById('file-input');

        uploadCard.classList.remove('loaded');
        statusIcon.classList.add('pending');
        statusIcon.classList.remove('loaded');
        fileStatus.textContent = 'Sin archivo';
        btnAnalyze.disabled = true;
        btnText.textContent = 'Selecciona un archivo';
        fileInput.value = '';

        document.getElementById('search-table').value = '';
        document.getElementById('filter-punto').innerHTML = '<option value="">Todos los puntos</option>';
        document.getElementById('filter-fecha-desde').value = '';
        document.getElementById('filter-fecha-hasta').value = '';

        document.getElementById('upload-section').classList.remove('hidden');
        document.getElementById('progress-section').classList.add('hidden');
        document.getElementById('dashboard-section').classList.add('hidden');
    });
}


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
