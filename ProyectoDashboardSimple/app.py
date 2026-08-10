import os
import pandas as pd
from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.responses import HTMLResponse
import sqlite3
import uvicorn

app = FastAPI(title="Control de Operaciones - Velbus")

DB_FILE = "operaciones_velbus.db"

def init_db():
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    cursor.execute("DROP TABLE IF EXISTS registros")
    cursor.execute("DROP TABLE IF EXISTS gastos")
    
    cursor.execute("""
        CREATE TABLE registros (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            operacion TEXT,
            unidad TEXT,
            operador TEXT,
            km_gps REAL,
            km_telemetria REAL,
            km_advan REAL,
            litros_motriz REAL,
            litros_telemetria REAL,
            litros_advan REAL,
            rendimiento_real REAL,
            total_bitacoras INTEGER,
            bitacoras_liquidadas INTEGER,
            bitacoras_pendientes_liquidar INTEGER,
            evidencias_pendientes INTEGER
        )
    """)
    cursor.execute("""
        CREATE TABLE gastos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            operacion TEXT,
            unidad TEXT,
            operador TEXT,
            concepto TEXT,
            importe REAL,
            bitacora TEXT,
            beneficiario TEXT,
            estatus TEXT,
            pagado TEXT
        )
    """)
    conn.commit()
    conn.close()

init_db()

HTML_CONTENT = """
<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="UTF-8">
    <title>DASHBOARD DE CONTROL OPERATIVO VELBUS DEL ORIENTE</title>
    <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
    <script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
    <link href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.0.0/css/all.min.css" rel="stylesheet">
    <style>
        :root {
            --bg-body: #121212;
            --bg-card: #1E1E1E;
            --bg-container: #181818;
            --border-color: #2D2D2D;
            --text-main: #E0E0E0;
            --text-muted: #9E9E9E;
            --accent-red: #EF4444;
            --accent-blue: #3B82F6;
            --white: #FFFFFF;
        }

        body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background-color: var(--bg-body); color: var(--text-main); margin: 0; padding: 15px; }
        .container { max-width: 1280px; margin: auto; background: var(--bg-container); padding: 20px; border-radius: 12px; border: 1px solid var(--border-color); box-shadow: 0 10px 30px rgba(0, 0, 0, 0.6); }
        
        .header-container { display: flex; justify-content: space-between; align-items: center; margin-bottom: 15px; border-bottom: 1px solid var(--border-color); padding-bottom: 12px; flex-wrap: wrap; gap: 15px; }
        .header-title-area { flex: 1; }
        h1 { color: var(--white); margin: 0 0 2px 0; font-size: 1.1rem; letter-spacing: 0.5px; }
        .author-tag { display: inline-block; background: #2A2A2A; color: var(--text-muted); font-weight: 700; font-size: 10px; padding: 2px 8px; border-radius: 20px; margin-bottom: 4px; text-transform: uppercase; letter-spacing: 1px; border: 1px solid var(--border-color); }
        p.sub { color: var(--text-muted); margin: 0; font-size: 0.75rem; }

        .export-actions { display: flex; gap: 6px; }
        .btn-export { background-color: #2A2A2A; color: var(--text-main); border: 1px solid var(--border-color); padding: 6px 10px; font-size: 11px; font-weight: 600; border-radius: 6px; cursor: pointer; transition: all 0.2s; display: flex; align-items: center; gap: 5px; }
        .btn-export:hover { background-color: #333333; color: var(--white); border-color: #555; }

        .upload-box { border: 1px dashed #404040; padding: 12px 15px; text-align: center; border-radius: 8px; margin-bottom: 20px; background: var(--bg-card); transition: all 0.3s ease; }
        .upload-box:hover { border-color: var(--accent-red); }
        input[type="file"] { font-size: 12px; color: var(--text-muted); }
        
        button.primary-btn { background-color: var(--accent-red); color: white; border: none; padding: 6px 16px; font-size: 12px; font-weight: 600; border-radius: 6px; cursor: pointer; transition: background-color 0.2s; box-shadow: 0 2px 5px rgba(239, 68, 68, 0.4); }
        button.primary-btn:hover { background-color: #F87171; }
        
        .dashboard-section { display: none; margin-top: 15px; }
        
        .cards-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap: 12px; margin-bottom: 20px; }
        .card { background: var(--bg-card); border: 1px solid var(--border-color); border-top: 4px solid #555555; padding: 12px; border-radius: 8px; box-shadow: 0 2px 4px rgba(0,0,0,0.2); transition: transform 0.2s; }
        .card:hover { transform: translateY(-2px); border-color: #666; }
        .card h4 { margin: 0 0 6px 0; color: var(--text-muted); font-size: 11px; text-transform: uppercase; letter-spacing: 0.5px; line-height: 1.2; }
        .card .value { font-size: 15px; font-weight: 700; color: var(--white); margin: 0; }
        .card .sub-value { font-size: 11px; color: var(--text-muted); margin-top: 4px; display: block; }

        /* FILTERS STYLES */
        .filters-container { display: grid; grid-template-columns: 2fr 2fr 2fr; gap: 15px; margin-bottom: 20px; background: var(--bg-card); border: 1px solid var(--border-color); padding: 15px; border-radius: 8px; align-items: flex-end; }
        .filter-group h4 { margin: 0 0 8px 0; color: var(--white); font-size: 12px; text-transform: uppercase; letter-spacing: 0.5px; display: flex; align-items: center; gap: 8px; }
        
        .custom-dropdown { position: relative; width: 100%; }
        .dropdown-select-box { background: #151515; border: 1px solid var(--border-color); color: var(--text-main); padding: 8px 10px; border-radius: 6px; font-size: 12px; cursor: pointer; display: flex; justify-content: space-between; align-items: center; }
        .dropdown-select-box:hover { border-color: var(--accent-red); }
        .dropdown-list { position: absolute; top: 100%; left: 0; right: 0; background: #181818; border: 1px solid var(--border-color); border-radius: 6px; margin-top: 4px; max-height: 220px; overflow-y: auto; z-index: 1000; display: none; box-shadow: 0 8px 16px rgba(0,0,0,0.5); padding: 5px; }
        .dropdown-list.active { display: block; }
        .dropdown-search { width: 100%; background: #121212; border: 1px solid var(--border-color); color: var(--text-main); padding: 6px 8px; border-radius: 4px; font-size: 11px; margin-bottom: 6px; outline: none; box-sizing: border-box; }
        .dropdown-option { padding: 6px 8px; font-size: 12px; color: var(--text-main); cursor: pointer; display: flex; align-items: center; gap: 8px; border-radius: 4px; }
        .dropdown-option:hover { background: #2A2A2A; color: var(--white); }
        .dropdown-option input { cursor: pointer; }
        .dropdown-actions { display: flex; justify-content: space-between; padding: 6px 4px; border-top: 1px solid var(--border-color); margin-top: 4px; font-size: 11px; }
        .dropdown-actions span { color: var(--accent-blue); cursor: pointer; font-weight: 600; }
        .dropdown-actions span:hover { text-decoration: underline; }

        .section-title { color: var(--white); font-size: 14px; border-left: 4px solid var(--accent-red); padding-left: 8px; margin: 20px 0 12px 0; text-transform: uppercase; letter-spacing: 0.5px; }

        .charts-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 15px; margin-bottom: 20px; }
        .chart-card { background: var(--bg-card); border: 1px solid var(--border-color); padding: 15px; border-radius: 8px; box-shadow: 0 2px 4px rgba(0,0,0,0.2); }
        .chart-card.full-width { grid-column: span 2; }
        .chart-card h3 { margin-top: 0; margin-bottom: 12px; color: var(--white); font-size: 13px; text-transform: uppercase; letter-spacing: 0.5px; text-align: center; }

        .top-gastos-table { width: 100%; border-collapse: collapse; font-size: 12px; margin-top: 5px; }
        .top-gastos-table th, .top-gastos-table td { padding: 6px 8px; text-align: left; border-bottom: 1px solid var(--border-color); }
        .top-gastos-table th { color: var(--text-muted); font-weight: 600; text-transform: uppercase; font-size: 10px; }
        .top-gastos-table td { color: var(--white); }
    </style>
</head>
<body>
    <div class="container">
        <div class="header-container">
            <div class="header-title-area">
                <span class="author-tag">by JARIAS</span>
                <h1>DASHBOARD DE CONTROL OPERATIVO VELBUS DEL ORIENTE</h1>
                <p class="sub">Sistema de Monitoreo, Kilometrajes, Combustibles, Rendimientos y Gastos (Persistente)</p>
            </div>
            <div class="export-actions" id="exportActions" style="display: none;">
                <button class="btn-export" onclick="exportToExcel()"><i class="fa fa-file-excel text-success"></i> Excel</button>
                <button class="btn-export" onclick="exportToPDF()"><i class="fa fa-file-pdf text-danger"></i> PDF</button>
            </div>
        </div>
        
        <div class="upload-box">
            <div class="d-flex align-items-center justify-content-center flex-wrap gap-2">
                <input type="file" id="fileInput" accept=".xlsx, .xls">
                <button class="primary-btn" onclick="uploadFile()">Actualizar / Procesar Archivo Excel</button>
            </div>
        </div>

        <div id="dashboardSection" class="dashboard-section">
            <div class="filters-container">
                <div class="filter-group">
                    <h4>Filtrar por Operación (Multiselección):</h4>
                    <div class="custom-dropdown" id="opDropdownContainer">
                        <div class="dropdown-select-box" onclick="toggleDropdown('opList')">
                            <span id="opSelectText">Todas las operaciones</span>
                            <i class="fa fa-chevron-down" style="font-size: 10px;"></i>
                        </div>
                        <div class="dropdown-list" id="opList">
                            <input type="text" class="dropdown-search" placeholder="Buscar operación..." oninput="filterDropdownOptions(this, 'opOptionsContainer')">
                            <div class="dropdown-actions">
                                <span onclick="selectAll('opOptionsContainer', true)">Seleccionar todas</span>
                                <span onclick="selectAll('opOptionsContainer', false)">Limpiar</span>
                            </div>
                            <div id="opOptionsContainer" style="max-height: 140px; overflow-y: auto;"></div>
                        </div>
                    </div>
                </div>

                <div class="filter-group">
                    <h4>
                        <label style="cursor: pointer; display: flex; align-items: center; gap: 6px;">
                            <input type="checkbox" id="enableUnitFilter" onchange="toggleUnitFilterState()"> Activar Filtro por Unidad:
                        </label>
                    </h4>
                    <div class="custom-dropdown" id="unitDropdownContainer" style="opacity: 0.5; pointer-events: none;">
                        <div class="dropdown-select-box" onclick="toggleDropdown('unitList')">
                            <span id="unitSelectText">Filtro inactivo</span>
                            <i class="fa fa-chevron-down" style="font-size: 10px;"></i>
                        </div>
                        <div class="dropdown-list" id="unitList">
                            <input type="text" class="dropdown-search" placeholder="Buscar unidad..." oninput="filterDropdownOptions(this, 'unitOptionsContainer')">
                            <div class="dropdown-actions">
                                <span onclick="selectAll('unitOptionsContainer', true)">Seleccionar todas</span>
                                <span onclick="selectAll('unitOptionsContainer', false)">Limpiar</span>
                            </div>
                            <div id="unitOptionsContainer" style="max-height: 140px; overflow-y: auto;"></div>
                        </div>
                    </div>
                </div>

                <div class="filter-group">
                    <h4>
                        <label style="cursor: pointer; display: flex; align-items: center; gap: 6px;">
                            <input type="checkbox" id="enableOperadorFilter" onchange="toggleOperadorFilterState()"> Activar Filtro por Operador (Máx. 10):
                        </label>
                    </h4>
                    <div class="custom-dropdown" id="operadorDropdownContainer" style="opacity: 0.5; pointer-events: none;">
                        <div class="dropdown-select-box" onclick="toggleDropdown('operadorList')">
                            <span id="operadorSelectText">Filtro inactivo</span>
                            <i class="fa fa-chevron-down" style="font-size: 10px;"></i>
                        </div>
                        <div class="dropdown-list" id="operadorList">
                            <input type="text" class="dropdown-search" placeholder="Escribe para buscar operador..." oninput="filterDropdownOptions(this, 'operadorOptionsContainer')">
                            <div class="dropdown-actions">
                                <span onclick="selectMaxOperators(true)">Seleccionar primeros 10</span>
                                <span onclick="selectAll('operadorOptionsContainer', false)">Limpiar</span>
                            </div>
                            <div id="operadorOptionsContainer" style="max-height: 140px; overflow-y: auto;"></div>
                        </div>
                    </div>
                </div>
            </div>

            <div class="section-title">Indicadores Operativos y de Rendimiento</div>
            <div class="cards-grid">
                <div class="card" style="border-top-color: #3B82F6;">
                    <h4>Total Bitácoras</h4>
                    <p class="value" id="cardBitacoras">0</p>
                </div>
                <div class="card" style="border-top-color: #10B981;">
                    <h4>Bitácoras Liquidadas</h4>
                    <p class="value" id="cardBitacorasLiquidadas" style="color: #34D399;">0</p>
                </div>
                <div class="card" style="border-top-color: #F59E0B;">
                    <h4>Bitácoras Pendientes Liquidar</h4>
                    <p class="value" id="cardBitacorasPendientes" style="color: #FBBF24;">0</p>
                </div>
                <div class="card" style="border-top-color: #EF4444;">
                    <h4>Evidencias Pendientes</h4>
                    <p class="value" id="cardEvidencias" style="color: #F87171;">0</p>
                </div>
                <div class="card" style="border-top-color: #06B6D4;">
                    <h4>Kilometrajes (GPS / Telem / Advan)</h4>
                    <p class="value" id="cardKmsUnificados" style="font-size: 13px;">GPS: 0<br>Telem: 0<br>Advan: 0</p>
                </div>
                <div class="card" style="border-top-color: #EC4899;">
                    <h4>Combustible (Motriz / Telem / Advan)</h4>
                    <p class="value" id="cardLitrosUnificados" style="font-size: 13px;">Motriz: 0 L<br>Telem: 0 L<br>Advan: 0 L</p>
                </div>
                <div class="card" style="border-top-color: #8B5CF6;">
                    <h4>Rendimiento Global</h4>
                    <p class="value" id="cardRendGlobal" style="font-size: 16px;">0.00 km/L</p>
                    <span class="sub-value">Kms GPS / L. Motriz</span>
                </div>
                <div class="card" style="border-top-color: #10B981;">
                    <h4>Rendimiento Telemetría</h4>
                    <p class="value" id="cardRendTelem" style="font-size: 16px; color: #34D399;">0.00 km/L</p>
                    <span class="sub-value">Kms Telem / L. Telem</span>
                </div>
                <div class="card" style="border-top-color: #F59E0B;">
                    <h4>Rendimiento Advan</h4>
                    <p class="value" id="cardRendAdvan" style="font-size: 16px; color: #FBBF24;">0.00 km/L</p>
                    <span class="sub-value">Kms Advan / L. Advan</span>
                </div>
            </div>

            <div class="charts-grid">
                <div class="chart-card">
                    <h3 id="titleChartBitacorasStatus">Bitácoras Liquidadas vs Pendientes</h3>
                    <div style="position: relative; height: 260px;">
                        <canvas id="chartBitacorasStatus"></canvas>
                    </div>
                </div>
                <div class="chart-card">
                    <h3 id="titleChartEvidenciasPie">Total Bitácoras vs Evidencias Pendientes</h3>
                    <div style="position: relative; height: 260px;">
                        <canvas id="chartEvidenciasPie"></canvas>
                    </div>
                </div>
            </div>

            <div class="charts-grid">
                <div class="chart-card">
                    <h3 id="titleChartKm">Comparativa de Kilómetros por Operación</h3>
                    <div style="position: relative; height: 260px;">
                        <canvas id="chartKm"></canvas>
                    </div>
                </div>
                <div class="chart-card">
                    <h3 id="titleChartComb">Comparativa de Litros Combustible por Operación</h3>
                    <div style="position: relative; height: 260px;">
                        <canvas id="chartCombustible"></canvas>
                    </div>
                </div>
            </div>

            <div class="section-title">Control Financiero de Gastos y Detalle</div>
            <div class="cards-grid">
                <div class="card" style="border-top-color: #10B981;">
                    <h4>Gasto Total Filtrado</h4>
                    <p class="value" id="cardGastoTotal">$0.00</p>
                </div>
                <div class="card" style="border-top-color: #34D399;">
                    <h4>Gastos Pagados</h4>
                    <p class="value" id="cardGastoPagado" style="color: #34D399;">$0.00</p>
                </div>
                <div class="card" style="border-top-color: #FBBF24;">
                    <h4>Gastos Pendientes</h4>
                    <p class="value" id="cardGastoPendiente" style="color: #FBBF24;">$0.00</p>
                </div>
                <div class="card" style="border-top-color: #3B82F6;">
                    <h4>Total Registros de Gasto</h4>
                    <p class="value" id="cardGastoCount">0</p>
                </div>
                <div class="card" style="border-top-color: #8B5CF6;">
                    <h4>Promedio por Gasto</h4>
                    <p class="value" id="cardGastoPromedio">$0.00</p>
                </div>
                <div class="card" style="border-top-color: #EF4444;">
                    <h4>Gasto Máximo</h4>
                    <p class="value" id="cardGastoMax" style="color: #F87171;">$0.00</p>
                </div>
                <div class="card" style="border-top-color: #06B6D4;">
                    <h4>Gasto Mínimo</h4>
                    <p class="value" id="cardGastoMin" style="color: #67E8F9;">$0.00</p>
                </div>
                <div class="card full-width" style="border-top-color: #3B82F6; grid-column: span 4;">
                    <h4>Top Gastos Registrados</h4>
                    <div id="topGastosContainer">
                        <table class="top-gastos-table">
                            <thead>
                                <tr><th>Bitácora</th><th>Concepto / Descripción</th><th>Operador / Unidad</th><th>Importe</th></tr>
                            </thead>
                            <tbody id="topGastosTableBody">
                                <tr><td colspan="4">Sin datos cargados</td></tr>
                            </tbody>
                        </table>
                    </div>
                </div>
            </div>

            <div class="charts-grid">
                <div class="chart-card">
                    <h3>Gastos por Concepto</h3>
                    <div style="position: relative; height: 280px;">
                        <canvas id="chartGastosConcepto"></canvas>
                    </div>
                </div>
                <div class="chart-card">
                    <h3>Gastos por Operación</h3>
                    <div style="position: relative; height: 280px;">
                        <canvas id="chartGastosOperacion"></canvas>
                    </div>
                </div>
            </div>
        </div>
    </div>

    <script>
        let globalData = [];
        let globalGastos = [];
        let filteredCurrentData = [];
        let filteredCurrentGastos = [];
        
        let chartKmInstance = null;
        let chartCombustibleInstance = null;
        let chartBitacorasStatusInstance = null;
        let chartEvidenciasPieInstance = null;
        let chartGastosConceptoInstance = null;
        let chartGastosOperacionInstance = null;

        window.addEventListener('DOMContentLoaded', async () => {
            try {
                const response = await fetch('/data/');
                const result = await response.json();
                if (result.success && result.data.length > 0) {
                    globalData = result.data;
                    globalGastos = result.gastos || [];
                    initFilters();
                    applyFilters();
                    document.getElementById('dashboardSection').style.display = 'block';
                    document.getElementById('exportActions').style.display = 'flex';
                }
            } catch (err) {
                console.error('No se pudieron cargar datos previos.', err);
            }
        });

        window.addEventListener('click', function(e) {
            if (!e.target.closest('.custom-dropdown')) {
                document.querySelectorAll('.dropdown-list').forEach(el => el.classList.remove('active'));
            }
        });

        function toggleDropdown(id) {
            const list = document.getElementById(id);
            const isActive = list.classList.contains('active');
            document.querySelectorAll('.dropdown-list').forEach(el => el.classList.remove('active'));
            if (!isActive) list.classList.add('active');
        }

        function filterDropdownOptions(input, containerId) {
            const filter = input.value.toLowerCase();
            const container = document.getElementById(containerId);
            const labels = container.getElementsByTagName('label');
            for (let label of labels) {
                const text = label.textContent || label.innerText;
                label.style.display = text.toLowerCase().indexOf(filter) > -1 ? "" : "none";
            }
        }

        function selectAll(containerId, select) {
            const container = document.getElementById(containerId);
            const checkboxes = container.querySelectorAll('input[type="checkbox"]');
            
            if (containerId === 'operadorOptionsContainer' && select) {
                alert('Para evitar saturar las gráficas, el filtro por operador permite seleccionar un máximo de 10 operadores.');
                selectMaxOperators(true);
                return;
            }

            checkboxes.forEach(cb => {
                if (cb.parentElement.style.display !== 'none') {
                    cb.checked = select;
                }
            });
            if (containerId.includes('op')) updateUnitCheckboxes();
            applyFilters();
        }

        function selectMaxOperators(select) {
            const container = document.getElementById('operadorOptionsContainer');
            const checkboxes = container.querySelectorAll('input[type="checkbox"]');
            checkboxes.forEach((cb, index) => {
                if (cb.parentElement.style.display !== 'none') {
                    cb.checked = select && index < 10;
                }
            });
            applyFilters();
        }

        async function uploadFile() {
            const fileInput = document.getElementById('fileInput');
            if (fileInput.files.length === 0) {
                alert('Selecciona un archivo Excel primero.');
                return;
            }

            const formData = new FormData();
            formData.append('file', fileInput.files[0]);

            try {
                const response = await fetch('/upload/', { method: 'POST', body: formData });
                const result = await response.json();
                if (result.success) {
                    globalData = result.data;
                    globalGastos = result.gastos || [];
                    initFilters();
                    applyFilters();
                    document.getElementById('dashboardSection').style.display = 'block';
                    document.getElementById('exportActions').style.display = 'flex';
                    alert('Archivo procesado y guardado exitosamente.');
                } else {
                    alert('Error: ' + result.detail);
                }
            } catch (err) {
                alert('Error al conectar con el servidor.');
            }
        }

        function initFilters() {
            const ops = [...new Set([...globalData.map(item => item.operacion), ...globalGastos.map(g => g.operacion)])].filter(Boolean).sort();
            const opContainer = document.getElementById('opOptionsContainer');
            opContainer.innerHTML = '';
            ops.forEach((op) => {
                opContainer.innerHTML += `
                    <label class="dropdown-option">
                        <input type="checkbox" value="${op}" checked onchange="onOpCheckboxChange()"> ${op}
                    </label>
                `;
            });
            updateUnitCheckboxes();
            updateOperadorCheckboxes();
        }

        function updateUnitCheckboxes() {
            const opContainer = document.getElementById('opOptionsContainer');
            const checkedOps = Array.from(opContainer.querySelectorAll('input[type="checkbox"]:checked')).map(cb => cb.value);

            const matchingItems = checkedOps.length === 0 
                ? globalData 
                : globalData.filter(item => checkedOps.includes(item.operacion));

            const unitMap = new Map();
            matchingItems.forEach(item => { if (item.unidad) unitMap.set(item.unidad, item.operacion); });
            
            const matchingGastos = checkedOps.length === 0 
                ? globalGastos 
                : globalGastos.filter(g => checkedOps.includes(g.operacion));
            matchingGastos.forEach(g => { if (g.unidad && g.unidad !== 'N/D') unitMap.set(g.unidad, g.operacion); });

            const availableUnits = Array.from(unitMap.keys()).sort();
            const unitContainer = document.getElementById('unitOptionsContainer');
            unitContainer.innerHTML = '';
            
            availableUnits.forEach((u, index) => {
                const opName = unitMap.get(u) || '';
                const isChecked = index < 15 ? 'checked' : '';
                unitContainer.innerHTML += `
                    <label class="dropdown-option">
                        <input type="checkbox" value="${u}" ${isChecked} onchange="applyFilters()"> ${u} ${opName ? '('+opName+')' : ''}
                    </label>
                `;
            });
        }

        function updateOperadorCheckboxes() {
            const operadores = [...new Set([...globalData.map(item => item.operador), ...globalGastos.map(g => g.operador)])].filter(op => op && op !== 'N/D').sort();
            const operadorContainer = document.getElementById('operadorOptionsContainer');
            operadorContainer.innerHTML = '';
            
            operadores.forEach((op, index) => {
                const isChecked = index < 10 ? 'checked' : '';
                operadorContainer.innerHTML += `
                    <label class="dropdown-option">
                        <input type="checkbox" value="${op}" ${isChecked} onchange="validateOperatorLimit(this)"> ${op}
                    </label>
                `;
            });
        }

        function validateOperatorLimit(checkbox) {
            const container = document.getElementById('operadorOptionsContainer');
            const checkedCount = container.querySelectorAll('input[type="checkbox"]:checked').length;
            if (checkedCount > 10) {
                alert('Solo se permite seleccionar un máximo de 10 operadores simultáneamente para evitar saturar las gráficas.');
                checkbox.checked = false;
                return;
            }
            applyFilters();
        }

        function toggleUnitFilterState() {
            const isChecked = document.getElementById('enableUnitFilter').checked;
            const container = document.getElementById('unitDropdownContainer');
            if (isChecked) {
                container.style.opacity = '1';
                container.style.pointerEvents = 'auto';
            } else {
                container.style.opacity = '0.5';
                container.style.pointerEvents = 'none';
            }
            applyFilters();
        }

        function toggleOperadorFilterState() {
            const isChecked = document.getElementById('enableOperadorFilter').checked;
            const container = document.getElementById('operadorDropdownContainer');
            if (isChecked) {
                container.style.opacity = '1';
                container.style.pointerEvents = 'auto';
            } else {
                container.style.opacity = '0.5';
                container.style.pointerEvents = 'none';
            }
            applyFilters();
        }

        function onOpCheckboxChange() {
            updateUnitCheckboxes();
            applyFilters();
        }

        function getSelectedValues(containerId) {
            const container = document.getElementById(containerId);
            return Array.from(container.querySelectorAll('input[type="checkbox"]:checked')).map(cb => cb.value);
        }

        function applyFilters() {
            const selectedOps = getSelectedValues('opOptionsContainer');
            
            const isUnitFilterActive = document.getElementById('enableUnitFilter').checked;
            const selectedUnits = isUnitFilterActive ? getSelectedValues('unitOptionsContainer') : [];
            
            const isOperadorFilterActive = document.getElementById('enableOperadorFilter').checked;
            const selectedOperadores = isOperadorFilterActive ? getSelectedValues('operadorOptionsContainer') : [];

            const totalOpsCount = document.querySelectorAll('#opOptionsContainer input[type="checkbox"]').length;
            const totalUnitsCount = document.querySelectorAll('#unitOptionsContainer input[type="checkbox"]').length;

            const opText = document.getElementById('opSelectText');
            opText.innerText = (selectedOps.length === 0 || selectedOps.length === totalOpsCount) ? "Todas las operaciones" : selectedOps.length + " sel.";

            const unitText = document.getElementById('unitSelectText');
            if (!isUnitFilterActive) {
                unitText.innerText = "Filtro inactivo";
            } else {
                unitText.innerText = (selectedUnits.length === 0 || selectedUnits.length === totalUnitsCount) ? "Todas las unidades" : selectedUnits.length + " sel.";
            }

            const operadorText = document.getElementById('operadorSelectText');
            if (!isOperadorFilterActive) {
                operadorText.innerText = "Filtro inactivo";
            } else {
                operadorText.innerText = selectedOperadores.length === 0 ? "Ningún operador seleccionado" : selectedOperadores.length + " sel. (Máx. 10)";
            }

            filteredCurrentData = globalData.filter(item => {
                const matchOp = (selectedOps.length === 0 || selectedOps.includes(item.operacion));
                const matchUnit = !isUnitFilterActive || (selectedUnits.includes(item.unidad));
                const matchOperador = !isOperadorFilterActive || (selectedOperadores.includes(item.operador));
                return matchOp && matchUnit && matchOperador;
            });

            filteredCurrentGastos = globalGastos.filter(g => {
                const matchOp = (selectedOps.length === 0 || selectedOps.includes(g.operacion));
                const matchUnit = !isUnitFilterActive || (!g.unidad || g.unidad === 'N/D' || selectedUnits.includes(g.unidad));
                const matchOperador = !isOperadorFilterActive || (selectedOperadores.includes(g.operador));
                return matchOp && matchUnit && matchOperador;
            });

            updateCards(filteredCurrentData);
            updateGastosCards(filteredCurrentGastos);
            
            const isAllOps = (selectedOps.length === 0 || selectedOps.length === totalOpsCount);

            if (isAllOps && !isUnitFilterActive && !isOperadorFilterActive) {
                updateChartsGroupedByOp(globalData);
            } else if (selectedOps.length > 1 && !isUnitFilterActive && !isOperadorFilterActive) {
                updateChartsGroupedByOp(filteredCurrentData);
            } else {
                updateChartsGroupedByUnit(filteredCurrentData);
            }

            updateBitacorasAndEvidenciasCharts(filteredCurrentData, isAllOps, isUnitFilterActive, isOperadorFilterActive);
            updateGastosCharts(filteredCurrentGastos);
        }

        function updateCards(data) {
            const totalBitacoras = data.reduce((sum, item) => sum + (Number(item.total_bitacoras) || 0), 0);
            const bitacorasLiquidadas = data.reduce((sum, item) => sum + (Number(item.bitacoras_liquidadas) || 0), 0);
            const bitacorasPendientes = data.reduce((sum, item) => sum + (Number(item.bitacoras_pendientes_liquidar) || 0), 0);
            const totalEvidencias = data.reduce((sum, item) => sum + (Number(item.evidencias_pendientes) || 0), 0);
            
            const totalKmGps = data.reduce((sum, item) => sum + (Number(item.km_gps) || 0), 0);
            const totalKmTelem = data.reduce((sum, item) => sum + (Number(item.km_telemetria) || 0), 0);
            const totalKmAdvan = data.reduce((sum, item) => sum + (Number(item.km_advan) || 0), 0);

            const totalLitMotriz = data.reduce((sum, item) => sum + (Number(item.litros_motriz) || 0), 0);
            const totalLitTelem = data.reduce((sum, item) => sum + (Number(item.litros_telemetria) || 0), 0);
            const totalLitAdvan = data.reduce((sum, item) => sum + (Number(item.litros_advan) || 0), 0);

            const rendimientoGlobal = totalLitMotriz > 0 ? (totalKmGps / totalLitMotriz) : 0;
            const rendimientoTelem = totalLitTelem > 0 ? (totalKmTelem / totalLitTelem) : 0;
            const rendimientoAdvan = totalLitAdvan > 0 ? (totalKmAdvan / totalLitAdvan) : 0;

            document.getElementById('cardBitacoras').innerText = totalBitacoras;
            document.getElementById('cardBitacorasLiquidadas').innerText = bitacorasLiquidadas;
            document.getElementById('cardBitacorasPendientes').innerText = bitacorasPendientes;
            document.getElementById('cardEvidencias').innerText = totalEvidencias;

            document.getElementById('cardKmsUnificados').innerHTML = `GPS: ${totalKmGps.toLocaleString('en-US', {maximumFractionDigits: 1})} km<br>Telem: ${totalKmTelem.toLocaleString('en-US', {maximumFractionDigits: 1})} km<br>Advan: ${totalKmAdvan.toLocaleString('en-US', {maximumFractionDigits: 1})} km`;
            document.getElementById('cardLitrosUnificados').innerHTML = `Motriz: ${totalLitMotriz.toLocaleString('en-US', {maximumFractionDigits: 1})} L<br>Telem: ${totalLitTelem.toLocaleString('en-US', {maximumFractionDigits: 1})} L<br>Advan: ${totalLitAdvan.toLocaleString('en-US', {maximumFractionDigits: 1})} L`;

            document.getElementById('cardRendGlobal').innerText = rendimientoGlobal.toFixed(2) + ' km/L';
            document.getElementById('cardRendTelem').innerText = rendimientoTelem.toFixed(2) + ' km/L';
            document.getElementById('cardRendAdvan').innerText = rendimientoAdvan.toFixed(2) + ' km/L';
        }

        function updateGastosCards(gastos) {
            const totalGasto = gastos.reduce((sum, g) => sum + (Number(g.importe) || 0), 0);
            const gastoPagado = gastos.filter(g => g.pagado === 'pagado').reduce((sum, g) => sum + (Number(g.importe) || 0), 0);
            const gastoPendiente = gastos.filter(g => g.pagado === 'pendiente').reduce((sum, g) => sum + (Number(g.importe) || 0), 0);
            
            const countGastos = gastos.length;
            const promedioGasto = countGastos > 0 ? totalGasto / countGastos : 0;
            const importes = gastos.map(g => Number(g.importe) || 0);
            const gastoMax = importes.length > 0 ? Math.max(...importes) : 0;
            const gastoMin = importes.length > 0 ? Math.min(...importes) : 0;

            document.getElementById('cardGastoTotal').innerText = '$' + totalGasto.toLocaleString('en-US', {minimumFractionDigits: 2, maximumFractionDigits: 2});
            document.getElementById('cardGastoPagado').innerText = '$' + gastoPagado.toLocaleString('en-US', {minimumFractionDigits: 2, maximumFractionDigits: 2});
            document.getElementById('cardGastoPendiente').innerText = '$' + gastoPendiente.toLocaleString('en-US', {minimumFractionDigits: 2, maximumFractionDigits: 2});
            
            document.getElementById('cardGastoCount').innerText = countGastos;
            document.getElementById('cardGastoPromedio').innerText = '$' + promedioGasto.toLocaleString('en-US', {minimumFractionDigits: 2, maximumFractionDigits: 2});
            document.getElementById('cardGastoMax').innerText = '$' + gastoMax.toLocaleString('en-US', {minimumFractionDigits: 2, maximumFractionDigits: 2});
            document.getElementById('cardGastoMin').innerText = '$' + gastoMin.toLocaleString('en-US', {minimumFractionDigits: 2, maximumFractionDigits: 2});

            const sortedGastos = [...gastos].sort((a, b) => b.importe - a.importe).slice(0, 10);
            const tbody = document.getElementById('topGastosTableBody');
            tbody.innerHTML = '';
            if (sortedGastos.length === 0) {
                tbody.innerHTML = '<tr><td colspan="4">No hay registros de gastos para este filtro</td></tr>';
            } else {
                sortedGastos.forEach(g => {
                    let cleanBitacora = g.bitacora ? String(g.bitacora).split('.')[0] : 'S/N';
                    tbody.innerHTML += `<tr><td><strong>#${cleanBitacora}</strong></td><td>${g.concepto}</td><td>${g.operador} (${g.unidad})</td><td>$${Number(g.importe).toLocaleString('en-US', {minimumFractionDigits: 2, maximumFractionDigits: 2})}</td></tr>`;
                });
            }
        }

        function updateChartsGroupedByOp(data) {
            document.getElementById('titleChartKm').innerText = "Comparativa de Kilómetros por Operación (Agrupado)";
            document.getElementById('titleChartComb').innerText = "Comparativa de Litros Combustible por Operación (Agrupado)";

            const opMap = {};
            data.forEach(item => {
                const op = item.operacion || 'SIN OPERACIÓN';
                if (!opMap[op]) {
                    opMap[op] = { km_gps: 0, km_telem: 0, km_advan: 0, lit_motriz: 0, lit_telem: 0, lit_advan: 0 };
                }
                opMap[op].km_gps += item.km_gps;
                opMap[op].km_telem += item.km_telemetria;
                opMap[op].km_advan += item.km_advan;
                opMap[op].lit_motriz += item.litros_motriz;
                opMap[op].lit_telem += item.litros_telemetria;
                opMap[op].lit_advan += item.litros_advan;
            });

            const labels = Object.keys(opMap).sort();
            const kmGps = labels.map(op => opMap[op].km_gps);
            const kmTelem = labels.map(op => opMap[op].km_telem);
            const kmAdvan = labels.map(op => opMap[op].km_advan);

            const litMotriz = labels.map(op => opMap[op].lit_motriz);
            const litTelem = labels.map(op => opMap[op].lit_telem);
            const litAdvan = labels.map(op => opMap[op].lit_advan);

            renderBarCharts(labels, kmGps, kmTelem, kmAdvan, litMotriz, litTelem, litAdvan);
        }

        function updateChartsGroupedByUnit(data) {
            const isOpActive = document.getElementById('enableOperadorFilter').checked;
            
            if (isOpActive) {
                document.getElementById('titleChartKm').innerText = "Comparativa de Kilómetros por Unidad + Operador (Filtrado)";
                document.getElementById('titleChartComb').innerText = "Comparativa de Litros Combustible por Unidad + Operador (Filtrado)";
            } else {
                document.getElementById('titleChartKm').innerText = "Comparativa de Kilómetros por Unidad (Filtrado)";
                document.getElementById('titleChartComb').innerText = "Comparativa de Litros Combustible por Unidad (Filtrado)";
            }

            const labels = data.map(item => isOpActive ? `${item.unidad} - ${item.operador || 'S/O'}` : `${item.unidad}`);
            
            const kmGps = data.map(item => item.km_gps);
            const kmTelem = data.map(item => item.km_telemetria);
            const kmAdvan = data.map(item => item.km_advan);

            const litMotriz = data.map(item => item.litros_motriz);
            const litTelem = data.map(item => item.litros_telemetria);
            const litAdvan = data.map(item => item.litros_advan);

            renderBarCharts(labels, kmGps, kmTelem, kmAdvan, litMotriz, litTelem, litAdvan);
        }

        function renderBarCharts(labels, kmGps, kmTelem, kmAdvan, litMotriz, litTelem, litAdvan) {
            if (chartKmInstance) chartKmInstance.destroy();
            if (chartCombustibleInstance) chartCombustibleInstance.destroy();

            const commonOptions = {
                responsive: true,
                maintainAspectRatio: false,
                scales: { 
                    y: { beginAtZero: true, grid: { color: '#2A2A2A' }, ticks: { color: '#9E9E9E' } },
                    x: { grid: { display: false }, ticks: { color: '#9E9E9E', font: { size: 10 } } }
                },
                plugins: { legend: { labels: { color: '#E0E0E0' } } }
            };

            const ctxKm = document.getElementById('chartKm').getContext('2d');
            chartKmInstance = new Chart(ctxKm, {
                type: 'bar',
                data: {
                    labels: labels,
                    datasets: [
                        { label: 'Kms GPS', data: kmGps, backgroundColor: '#3B82F6' },
                        { label: 'Kms Telem.', data: kmTelem, backgroundColor: '#10B981' },
                        { label: 'Kms Advan', data: kmAdvan, backgroundColor: '#F59E0B' }
                    ]
                },
                options: commonOptions
            });

            const ctxComb = document.getElementById('chartCombustible').getContext('2d');
            chartCombustibleInstance = new Chart(ctxComb, {
                type: 'bar',
                data: {
                    labels: labels,
                    datasets: [
                        { label: 'Litros Motriz', data: litMotriz, backgroundColor: '#EF4444' },
                        { label: 'Litros Telem.', data: litTelem, backgroundColor: '#8B5CF6' },
                        { label: 'Litros Advan', data: litAdvan, backgroundColor: '#06B6D4' }
                    ]
                },
                options: commonOptions
            });
        }

        function updateBitacorasAndEvidenciasCharts(data, isAllOps, isUnitFilterActive, isOpActive) {
            if (chartBitacorasStatusInstance) chartBitacorasStatusInstance.destroy();
            if (chartEvidenciasPieInstance) chartEvidenciasPieInstance.destroy();

            let labels = [];
            let liquidadasData = [];
            let pendientesData = [];

            const selectedOps = getSelectedValues('opOptionsContainer');
            const totalOpsCount = document.querySelectorAll('#opOptionsContainer input[type="checkbox"]').length;
            const isMultiOp = selectedOps.length > 1 || selectedOps.length === 0 || selectedOps.length === totalOpsCount;

            if (isMultiOp && !isUnitFilterActive && !isOpActive) {
                document.getElementById('titleChartBitacorasStatus').innerText = "Bitácoras Liquidadas vs Pendientes por Operación";
                const opMap = {};
                data.forEach(item => {
                    const op = item.operacion || 'SIN OPERACIÓN';
                    if (!opMap[op]) opMap[op] = { liq: 0, pend: 0 };
                    opMap[op].liq += item.bitacoras_liquidadas;
                    opMap[op].pend += item.bitacoras_pendientes_liquidar;
                });
                labels = Object.keys(opMap).sort();
                liquidadasData = labels.map(op => opMap[op].liq);
                pendientesData = labels.map(op => opMap[op].pend);
            } else {
                document.getElementById('titleChartBitacorasStatus').innerText = isOpActive ? "Bitácoras Liquidadas vs Pendientes por Unidad + Operador" : "Bitácoras Liquidadas vs Pendientes por Unidad";
                labels = data.map(item => isOpActive ? `${item.unidad} - ${item.operador || 'S/O'}` : `${item.unidad}`);
                liquidadasData = data.map(item => item.bitacoras_liquidadas);
                pendientesData = data.map(item => item.bitacoras_pendientes_liquidar);
            }

            const ctxBit = document.getElementById('chartBitacorasStatus').getContext('2d');
            chartBitacorasStatusInstance = new Chart(ctxBit, {
                type: 'bar',
                data: {
                    labels: labels,
                    datasets: [
                        { label: 'Liquidadas', data: liquidadasData, backgroundColor: '#10B981' },
                        { label: 'Pendientes de Liquidar', data: pendientesData, backgroundColor: '#F59E0B' }
                    ]
                },
                options: {
                    responsive: true,
                    maintainAspectRatio: false,
                    scales: { 
                        y: { beginAtZero: true, grid: { color: '#2A2A2A' }, ticks: { color: '#9E9E9E' } },
                        x: { grid: { display: false }, ticks: { color: '#9E9E9E', font: { size: 10 } } }
                    },
                    plugins: { legend: { labels: { color: '#E0E0E0' } } }
                }
            });

            const totalBitacorasSum = data.reduce((sum, item) => sum + (Number(item.total_bitacoras) || 0), 0);
            const totalEvidenciasSum = data.reduce((sum, item) => sum + (Number(item.evidencias_pendientes) || 0), 0);

            document.getElementById('titleChartEvidenciasPie').innerText = "Total Bitácoras vs Evidencias Pendientes";

            const ctxPie = document.getElementById('chartEvidenciasPie').getContext('2d');
            chartEvidenciasPieInstance = new Chart(ctxPie, {
                type: 'doughnut',
                data: {
                    labels: ['Total Bitácoras', 'Evidencias Pendientes'],
                    datasets: [{
                        data: [totalBitacorasSum, totalEvidenciasSum],
                        backgroundColor: ['#3B82F6', '#EF4444'],
                        borderWidth: 1,
                        borderColor: '#1E1E1E'
                    }]
                },
                options: {
                    responsive: true,
                    maintainAspectRatio: false,
                    plugins: { 
                        legend: { position: 'bottom', labels: { color: '#E0E0E0', font: { size: 11 } } }
                    }
                }
            });
        }

        function updateGastosCharts(gastos) {
            const conceptoMap = {};
            gastos.forEach(g => { conceptoMap[g.concepto] = (conceptoMap[g.concepto] || 0) + g.importe; });
            const sortedConceptos = Object.entries(conceptoMap).sort((a,b) => b[1] - a[1]).slice(0, 8);

            const operacionMap = {};
            gastos.forEach(g => { operacionMap[g.operacion] = (operacionMap[g.operacion] || 0) + g.importe; });
            const sortedOp = Object.entries(operacionMap).sort((a,b) => b[1] - a[1]);

            if (chartGastosConceptoInstance) chartGastosConceptoInstance.destroy();
            if (chartGastosOperacionInstance) chartGastosOperacionInstance.destroy();

            const ctxConcepto = document.getElementById('chartGastosConcepto').getContext('2d');
            chartGastosConceptoInstance = new Chart(ctxConcepto, {
                type: 'bar',
                data: {
                    labels: sortedConceptos.map(i => i[0]),
                    datasets: [{ data: sortedConceptos.map(i => i[1]), backgroundColor: '#10B981' }]
                },
                options: { responsive: true, maintainAspectRatio: false, indexAxis: 'y', plugins: { legend: { display: false } }, scales: { x: { grid: { color: '#2A2A2A' }, ticks: { color: '#9E9E9E' } }, y: { grid: { display: false }, ticks: { color: '#E0E0E0', font: { size: 10 } } } } }
            });

            const ctxOpG = document.getElementById('chartGastosOperacion').getContext('2d');
            chartGastosOperacionInstance = new Chart(ctxOpG, {
                type: 'bar',
                data: {
                    labels: sortedOp.map(i => i[0]),
                    datasets: [{ data: sortedOp.map(i => i[1]), backgroundColor: '#3B82F6' }]
                },
                options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { display: false } }, scales: { y: { grid: { color: '#2A2A2A' }, ticks: { color: '#9E9E9E' } }, x: { grid: { display: false }, ticks: { color: '#E0E0E0', font: { size: 10 } } } } }
            });
        }

        function exportToExcel() {
            if (filteredCurrentData.length === 0 && filteredCurrentGastos.length === 0) { alert('No hay datos.'); return; }
            const wb = XLSX.utils.book_new();
            if (filteredCurrentData.length > 0) {
                XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(filteredCurrentData), "Reporte Operativo");
            }
            if (filteredCurrentGastos.length > 0) {
                XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(filteredCurrentGastos), "Reporte Gastos");
            }
            XLSX.writeFile(wb, "Reporte_Operativo_Velbus.xlsx");
        }

        function exportToPDF() { window.print(); }
    </script>
</body>
</html>
"""

@app.get("/", response_class=HTMLResponse)
def home():
    return HTML_CONTENT

@app.get("/data/")
def get_stored_data():
    try:
        conn = sqlite3.connect(DB_FILE)
        conn.row_factory = sqlite3.Row
        cursor = conn.cursor()
        cursor.execute("SELECT * FROM registros")
        rows_reg = cursor.fetchall()
        cursor.execute("SELECT * FROM gastos")
        rows_gastos = cursor.fetchall()
        conn.close()
        return {"success": True, "data": [dict(r) for r in rows_reg], "gastos": [dict(g) for g in rows_gastos]}
    except:
        return {"success": False, "data": [], "gastos": []}

@app.post("/upload/")
async def upload_file(file: UploadFile = File(...)):
    os.makedirs("uploads", exist_ok=True)
    file_path = os.path.join("uploads", file.filename)
    with open(file_path, "wb") as buffer:
        buffer.write(await file.read())
    
    try:
        xls = pd.ExcelFile(file_path)
        
        df_advan = pd.read_excel(file_path, sheet_name='ADVAN') if 'ADVAN' in xls.sheet_names else pd.DataFrame()
        unidad_to_operador = {}
        if not df_advan.empty and 'Unidad' in df_advan.columns and 'Operador' in df_advan.columns:
            for _, r in df_advan.dropna(subset=['Unidad', 'Operador']).iterrows():
                unidad_to_operador[str(r['Unidad']).strip()] = str(r['Operador']).strip()

        target_sheet = next((s for s in xls.sheet_names if 'resumen' in s.lower()), xls.sheet_names[0])
        df_resumen = pd.read_excel(file_path, sheet_name=target_sheet)
        
        def clean_val(val, decimals=2):
            if pd.isnull(val): return 0
            try:
                return round(float(str(val).replace('$', '').replace(',', '').strip()), decimals)
            except:
                return 0

        records = []
        for _, row in df_resumen.iterrows():
            op_val = row.iloc[0] if len(row) > 0 else None
            if pd.isnull(op_val) or str(op_val).strip().lower() in ['operacion', 'operación', 'nan', '']: continue

            unidad_val = str(row.iloc[2] if len(row) > 2 else "N/D").strip()
            operador_val = str(row.iloc[24]).strip() if len(row) > 24 and not pd.isnull(row.iloc[24]) else unidad_to_operador.get(unidad_val, "N/D")

            records.append({
                "operacion": str(op_val).strip(),
                "unidad": unidad_val,
                "operador": operador_val,
                "km_gps": clean_val(row.iloc[6] if len(row) > 6 else 0),
                "km_telemetria": clean_val(row.iloc[9] if len(row) > 9 else 0),
                "km_advan": clean_val(row.iloc[12] if len(row) > 12 else 0),
                "litros_motriz": clean_val(row.iloc[7] if len(row) > 7 else 0),
                "litros_telemetria": clean_val(row.iloc[10] if len(row) > 10 else 0),
                "litros_advan": clean_val(row.iloc[13] if len(row) > 13 else 0),
                "rendimiento_real": clean_val(row.iloc[8] if len(row) > 8 else 0),
                "total_bitacoras": int(clean_val(row.iloc[15] if len(row) > 15 else 0, 0)),
                "bitacoras_liquidadas": int(clean_val(row.iloc[22] if len(row) > 22 else 0, 0)),
                "bitacoras_pendientes_liquidar": int(clean_val(row.iloc[23] if len(row) > 23 else 0, 0)),
                "evidencias_pendientes": int(clean_val(row.iloc[17] if len(row) > 17 else 0, 0))
            })

        gastos_records = []
        gastos_sheet = next((s for s in xls.sheet_names if s.strip().lower() == 'gastos'), None)
        
        if gastos_sheet:
            df_gastos = pd.read_excel(file_path, sheet_name=gastos_sheet)
            for _, row in df_gastos.iterrows():
                concepto_val = row.iloc[0] if len(row) > 0 else 'GENERAL'
                if pd.isnull(concepto_val) or str(concepto_val).strip() == '' or str(concepto_val).strip().lower() in ['concepto', 'nan']:
                    continue

                importe_val = clean_val(row.iloc[7] if len(row) > 7 else 0)
                operacion_val = str(row.iloc[50] if len(row) > 50 and not pd.isnull(row.iloc[50]) else 'GENERAL').strip()
                unidad_val = str(row.iloc[39] if len(row) > 39 and not pd.isnull(row.iloc[39]) else 'N/D').strip()
                operador_gasto = str(row.iloc[32]).strip() if len(row) > 32 and not pd.isnull(row.iloc[32]) else unidad_to_operador.get(unidad_val, "N/D")
                
                bitacora_raw = row.iloc[2] if len(row) > 2 and not pd.isnull(row.iloc[2]) else ''
                bitacora_val = str(bitacora_raw).strip()
                if '.' in bitacora_val:
                    bitacora_val = bitacora_val.split('.')[0]

                beneficiario_val = str(row.iloc[30] if len(row) > 30 and not pd.isnull(row.iloc[30]) else '').strip()
                
                pagado_raw = row.iloc[29] if len(row) > 29 else 1
                pagado_estatus = "pagado" if str(pagado_raw).strip() in ['1', 'pagado', 'TRUE', 'True'] else "pendiente"
                
                gastos_records.append({
                    "operacion": operacion_val,
                    "unidad": unidad_val,
                    "operador": operador_gasto,
                    "concepto": str(concepto_val).strip(),
                    "importe": importe_val,
                    "bitacora": bitacora_val,
                    "beneficiario": beneficiario_val,
                    "estatus": str(pagado_raw),
                    "pagado": pagado_estatus
                })

        conn = sqlite3.connect(DB_FILE)
        cursor = conn.cursor()
        for r in records:
            cursor.execute("""
                INSERT INTO registros (operacion, unidad, operador, km_gps, km_telemetria, km_advan, litros_motriz, litros_telemetria, litros_advan, rendimiento_real, total_bitacoras, bitacoras_liquidadas, bitacoras_pendientes_liquidar, evidencias_pendientes)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (r["operacion"], r["unidad"], r["operador"], r["km_gps"], r["km_telemetria"], r["km_advan"], r["litros_motriz"], r["litros_telemetria"], r["litros_advan"], r["rendimiento_real"], r["total_bitacoras"], r["bitacoras_liquidadas"], r["bitacoras_pendientes_liquidar"], r["evidencias_pendientes"]))

        for g in gastos_records:
            cursor.execute("""
                INSERT INTO gastos (operacion, unidad, operador, concepto, importe, bitacora, beneficiario, estatus, pagado)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (g["operacion"], g["unidad"], g["operador"], g["concepto"], g["importe"], g["bitacora"], g["beneficiario"], g["estatus"], g["pagado"]))

        conn.commit()
        conn.close()
        return {"success": True, "data": records, "gastos": gastos_records}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

if __name__ == "__main__":
    uvicorn.run("app:app", host="0.0.0.0", port=8000, reload=False)