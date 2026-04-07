const { shell } = require('electron');
const sqlite3 = require('sqlite3').verbose();
const path = require('path');
const ExcelJS = require('exceljs');
const os = require('os');
const electron = require('electron');

// --- 1. CONEXIÓN A LA BASE DE DATOS (RESTAURADA Y SEGURA) ---
const appDataPath = process.env.APPDATA || (process.platform === 'darwin' ? process.env.HOME + '/Library/Preferences' : process.env.HOME + "/.local/share");
// Importante: El nombre de la carpeta debe coincidir con el app.name del main.js
const dbPath = path.join(appDataPath, 'apptransporte', 'transporte_estudio.db');

const db = new sqlite3.Database(dbPath, (err) => {
    if (err) {
        console.error("Error al abrir la DB:", err.message);
    } else {
        console.log("Conectado con éxito a la base de datos en:", dbPath);
    }
});

let kmPorViajeGlobal = 0; 
let pasajerosGlobal = []; 

// Elementos del DOM
const gridDias = document.getElementById('calendario');
const totalKmSpan = document.getElementById('total-km');
const totalDineroSpan = document.getElementById('total-dinero');
const valorKmInput = document.getElementById('valor-km');
const selectPasajero = document.getElementById('select-pasajero');
const busquedaInput = document.getElementById('busqueda-pasajero');
const tablaBody = document.getElementById('tabla-body-pasajeros');
const listaPrediccion = document.getElementById('lista-prediccion');

// Helper para limpiar números (comas por puntos)
function limpiarNumero(valor) {
    if (!valor) return 0;
    return parseFloat(valor.toString().replace(',', '.')) || 0;
}

// --- NAVEGACIÓN ---
window.cambiarVentana = function(vista) {
    const vPlanilla = document.getElementById('vista-planilla');
    const vGestion = document.getElementById('vista-gestion');
    const vEstadisticas = document.getElementById('vista-estadisticas');
    const tabs = document.querySelectorAll('.btn-tab');

    if(vPlanilla) vPlanilla.style.display = 'none'; 
    if(vGestion) vGestion.style.display = 'none';
    if(vEstadisticas) vEstadisticas.style.display = 'none';
    tabs.forEach(t => t.classList.remove('active'));

    if (vista === 'planilla') {
        if(vPlanilla) vPlanilla.style.display = 'flex'; 
        if(tabs[0]) tabs[0].classList.add('active'); 
    } else if (vista === 'gestion') {
        if(vGestion) vGestion.style.display = 'block';
        if(tabs[1]) tabs[1].classList.add('active');
        listarPasajerosGestion();
        cargarSelectoresMaestros(); 
    } else if (vista === 'estadisticas') {
        if(vEstadisticas) vEstadisticas.style.display = 'block';
        if(tabs[2]) tabs[2].classList.add('active');
        cargarEstadisticas(); 
    }
}

// --- FUNCIÓN CAJA MENSUAL (SUMA REAL DE TODOS LOS CHICOS) ---
function cargarEstadisticas() {
    const tableBody = document.getElementById('tabla-estadisticas-body');
    if (!tableBody) return;
    tableBody.innerHTML = '<tr><td colspan="4">Calculando totales...</td></tr>';

    const sql = `
        SELECT mes, anio, 
               COUNT(id_pasajero) as cant_chicos, 
               SUM(km_totales) as km_sum, 
               SUM(monto_total) as plata_sum
        FROM facturacion
        GROUP BY anio, mes
        ORDER BY anio DESC, mes DESC`;

    db.all(sql, [], (err, rows) => {
        if (err) {
            console.error("Error SQL:", err.message);
            return;
        }
        
        tableBody.innerHTML = '';
        if (!rows || rows.length === 0) {
            tableBody.innerHTML = '<tr><td colspan="4">No hay planillas registradas.</td></tr>';
            return;
        }

        rows.forEach(r => {
            const tr = document.createElement('tr');
            const kmFinal = r.km_sum || 0;
            const plataFinal = r.plata_sum || 0;

            tr.innerHTML = `
                <td>${r.mes.toUpperCase()} ${r.anio}</td>
                <td>${r.cant_chicos} ${r.cant_chicos === 1 ? 'planilla' : 'planillas'}</td>
                <td>${parseFloat(kmFinal).toFixed(1)} km</td>
                <td style="font-weight: bold; color: #27ae60;">$ ${plataFinal.toLocaleString('es-AR', {minimumFractionDigits: 2})}</td>
            `;
            tableBody.appendChild(tr);
        });
    });
}

// --- FUNCIONES DE CARGA ---
function cargarSelectoresMaestros() {
    db.all("SELECT * FROM centros ORDER BY nombre", [], (err, rows) => {
        const s = document.getElementById('nuevo-id-centro');
        if(s && rows) {
            s.innerHTML = '<option value="">-- Centro --</option>';
            rows.forEach(r => s.innerHTML += `<option value="${r.id_centro}">${r.nombre}</option>`);
        }
    });
    db.all("SELECT * FROM jornadas ORDER BY nombre", [], (err, rows) => {
        const s = document.getElementById('nuevo-id-jornada');
        if(s && rows) {
            s.innerHTML = '<option value="">-- Jornada --</option>';
            rows.forEach(r => s.innerHTML += `<option value="${r.id_jornada}">${r.nombre}</option>`);
        }
    });
    db.all("SELECT * FROM mutuales ORDER BY nombre", [], (err, rows) => {
        const s = document.getElementById('nuevo-id-mutual');
        if(s && rows) {
            s.innerHTML = '';
            rows.forEach(r => s.innerHTML += `<option value="${r.id_mutual}">${r.nombre}</option>`);
        }
    });
}

function cargarPasajerosSelect() {
    db.all("SELECT id_pasajero, nombre_completo FROM pasajeros ORDER BY nombre_completo ASC", [], (err, rows) => {
        if (!err && rows) { 
            pasajerosGlobal = rows; 
            renderizarSelectYPredictor(rows); 
        }
    });
}

function renderizarSelectYPredictor(lista) {
    if (selectPasajero) selectPasajero.innerHTML = '<option value="">-- Seleccionar --</option>';
    if (listaPrediccion) listaPrediccion.innerHTML = ''; 
    lista.forEach(r => {
        if (selectPasajero) {
            const opSel = document.createElement('option');
            opSel.value = r.id_pasajero; opSel.textContent = r.nombre_completo;
            selectPasajero.appendChild(opSel);
        }
        if (listaPrediccion) {
            const opPre = document.createElement('option');
            opPre.value = r.nombre_completo;
            listaPrediccion.appendChild(opPre);
        }
    });
}

// --- EVENTOS DE INTERFAZ ---
if (busquedaInput) {
    busquedaInput.addEventListener('input', (e) => {
        const nombreIngresado = e.target.value;
        const encontrado = pasajerosGlobal.find(p => p.nombre_completo === nombreIngresado);
        if (encontrado && selectPasajero) {
            selectPasajero.value = encontrado.id_pasajero;
            selectPasajero.dispatchEvent(new Event('change'));
        }
    });
}

if (gridDias) {
    gridDias.innerHTML = '';
    for (let i = 1; i <= 31; i++) {
        const d = document.createElement('div'); d.classList.add('dia'); d.innerText = i;
        d.addEventListener('click', () => { d.classList.toggle('seleccionado'); actualizarCalculos(); });
        gridDias.appendChild(d);
    }
}

function actualizarCalculos() {
    const sel = document.querySelectorAll('.dia.seleccionado').length;
    const vKm = limpiarNumero(valorKmInput.value);
    const kmT = (sel * kmPorViajeGlobal).toFixed(1);
    if (totalKmSpan) totalKmSpan.innerText = kmT;
    if (totalDineroSpan) totalDineroSpan.innerText = (kmT * vKm).toLocaleString('es-AR', { minimumFractionDigits: 2 });
}

if (selectPasajero) {
    selectPasajero.addEventListener('change', (e) => {
        const id = e.target.value; if (!id) return;
        db.get(`SELECT p.km_ida_vuelta, m.valor_km FROM pasajeros p LEFT JOIN mutuales m ON p.id_mutual = m.id_mutual WHERE p.id_pasajero = ?`, [id], (err, row) => {
            if (row) { 
                valorKmInput.value = (row.valor_km || 0).toString().replace(',', '.'); 
                kmPorViajeGlobal = limpiarNumero(row.km_ida_vuelta); 
                actualizarCalculos(); 
            }
        });
    });
}

// --- GENERADOR DE PLANILLA Y GUARDADO EN CAJA ---
const btnGenerar = document.getElementById('btn-generar');
if (btnGenerar) {
    btnGenerar.addEventListener('click', async () => {
        const idFinal = selectPasajero.value; 
        if (!idFinal) return alert("Seleccioná un pasajero");
        
        const mesElegido = document.getElementById('select-mes').value;
        const anioElegido = document.getElementById('select-anio').value;

        db.get(`SELECT p.*, m.nombre as m_n, c.nombre as c_n, j.nombre as j_n 
                FROM pasajeros p 
                LEFT JOIN mutuales m ON p.id_mutual = m.id_mutual 
                LEFT JOIN centros c ON p.id_centro = c.id_centro 
                LEFT JOIN jornadas j ON p.id_jornada = j.id_jornada 
                WHERE p.id_pasajero = ?`, [idFinal], async (err, p) => {
            
            if (err || !p) return alert("Error al buscar pasajero");

            const fileName = `Planilla_${p.nombre_completo.replace(/ /g, '_')}.xlsx`;
            const filePath = path.join(os.homedir(), 'Documents', fileName);
            const workbook = new ExcelJS.Workbook();
            
            try { await workbook.xlsx.readFile(filePath); } catch (e) {}
            
            const nombreHoja = `${mesElegido}_${anioElegido}`;
            const exist = workbook.getWorksheet(nombreHoja);
            if (exist) workbook.removeWorksheet(exist.id);
            
            const ws = workbook.addWorksheet(nombreHoja);

            // Cálculos de KM
            const mNom = p.m_n ? p.m_n.toUpperCase() : "";
            const esEspecial = mNom.includes("INCLUIR") || mNom.includes("PAMI");
            const kmDeLaBase = parseFloat(p.km_ida_vuelta) || 0; 
            const valorColumnaD = (esEspecial && kmDeLaBase < 12) ? 12 : kmDeLaBase;
            const diasSeleccionados = document.querySelectorAll('.dia.seleccionado');
            
            // --- LÓGICA DE EXCEL ---
            ws.columns = [{width:10},{width:10},{width:10},{width:12},{width:25},{width:25},{width:8}];
            ws.getCell('A1').value = p.m_n || 'SIN MUTUAL';
            
            let fAct = 9;
            const desgloseIV = (kmDeLaBase / 2).toFixed(1);
            diasSeleccionados.forEach(dia => {
                ws.getRow(fAct).values = [`${dia.innerText}-${mesElegido.substring(0,3)}`, parseFloat(desgloseIV), parseFloat(desgloseIV), parseFloat(valorColumnaD), '', 'Quiroga Marcelo', ''];
                fAct++;
            });

            // --- CALCULOS PARA LA CAJA ---
            const cantD = diasSeleccionados.length;
            const kmFinalMesNum = (cantD * valorColumnaD);
            const vKmInputNum = limpiarNumero(valorKmInput.value);
            const totalPlataFinal = kmFinalMesNum * vKmInputNum;

            // --- GUARDADO SEGURO ---
            const sqlBorrar = `DELETE FROM facturacion WHERE id_pasajero = ? AND mes = ? AND anio = ?`;
            db.run(sqlBorrar, [idFinal, mesElegido, anioElegido], (err) => {
                if (!err) {
                    const sqlInsert = `INSERT INTO facturacion (id_pasajero, mes, anio, km_totales, monto_total) VALUES (?, ?, ?, ?, ?)`;
                    db.run(sqlInsert, [idFinal, mesElegido, anioElegido, kmFinalMesNum, totalPlataFinal], (err) => {
                        if(err) console.error("Error al guardar en Caja:", err.message);
                    });
                }
            });

            await workbook.xlsx.writeFile(filePath);
            alert("¡Planilla generada y guardada en Caja!");
            shell.openPath(filePath);
        });
    });
}

// --- GESTIÓN DE PASAJEROS ---
const btnG = document.getElementById('btn-guardar-pasajero');
if (btnG) {
    btnG.addEventListener('click', () => {
        const n = document.getElementById('nuevo-nombre').value;
        const k = limpiarNumero(document.getElementById('nuevo-km').value);
        if (!n || !k) return alert("Nombre y KM obligatorios");
        db.run(`INSERT INTO pasajeros (nombre_completo, dni, nro_afiliado, km_ida_vuelta, id_mutual, id_centro, id_jornada) VALUES (?, ?, ?, ?, ?, ?, ?)`, 
        [n, document.getElementById('nuevo-dni').value, document.getElementById('nuevo-afiliado').value, k, document.getElementById('nuevo-id-mutual').value, document.getElementById('nuevo-id-centro').value || null, document.getElementById('nuevo-id-jornada').value || null], (err) => {
            if (err) return alert("Error: " + err.message);
            alert("¡Pasajero Guardado!");
            cargarPasajerosSelect(); listarPasajerosGestion();
        });
    });
}

function listarPasajerosGestion() {
    if (!tablaBody) return;
    tablaBody.innerHTML = '';
    db.all(`SELECT p.*, m.nombre as m_n FROM pasajeros p LEFT JOIN mutuales m ON p.id_mutual = m.id_mutual ORDER BY p.nombre_completo ASC`, [], (err, rows) => {
        if (rows) rows.forEach(p => {
            const tr = document.createElement('tr');
            tr.innerHTML = `<td>${p.nombre_completo}</td><td>${p.dni}</td><td>${p.km_ida_vuelta}</td><td>${p.tipo_prestacion || '-'}</td><td>${p.m_n || 'S/D'}</td><td><button class="btn-delete" onclick="eliminarPasajero(${p.id_pasajero})">Eliminar</button></td>`;
            tablaBody.appendChild(tr);
        });
    });
}

window.eliminarPasajero = (id) => { if (confirm("¿Borrar?")) db.run("DELETE FROM pasajeros WHERE id_pasajero = ?", [id], () => { listarPasajerosGestion(); cargarPasajerosSelect(); }); };

// INICIALIZACIÓN
cargarPasajerosSelect();

document.getElementById('btn-limpiar').addEventListener('click', () => {
    document.querySelectorAll('.dia.seleccionado').forEach(d => d.classList.remove('seleccionado'));
    actualizarCalculos();
});
document.getElementById('btn-vaciar-caja').addEventListener('click', () => {
    if (confirm("¿Borrar estadísticas?")) {
        db.run("DELETE FROM facturacion", [], () => { cargarEstadisticas(); });
    }
});