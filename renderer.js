const { shell } = require('electron');
const sqlite3 = require('sqlite3').verbose();
const path = require('path');
const ExcelJS = require('exceljs');
const os = require('os');
const electron = require('electron');
const fs = require('fs');

// --- CONEXIÓN A LA BASE DE DATOS ---
const appDataPath = process.env.APPDATA || (process.platform === 'darwin' ? process.env.HOME + '/Library/Preferences' : process.env.HOME + "/.local/share");
const folderPath = path.join(appDataPath, 'apptransporte');
const dbPath = path.join(folderPath, 'transporte_estudio.db');

if (!fs.existsSync(folderPath)) {
    fs.mkdirSync(folderPath, { recursive: true });
}

const db = new sqlite3.Database(dbPath, (err) => {
    if (err) {
        console.error("Error al abrir la DB:", err.message);
    } else {
        console.log("Conectado con éxito");
    }
});

let kmPorViajeGlobal = 0;
let pasajerosGlobal = [];
let idPasajeroEdicion = null;
let mutualActual = "";

const gridDias = document.getElementById('calendario');
const totalKmSpan = document.getElementById('total-km');
const totalDineroSpan = document.getElementById('total-dinero');
const valorKmInput = document.getElementById('valor-km');
const selectPasajero = document.getElementById('select-pasajero');
const busquedaInput = document.getElementById('busqueda-pasajero');
const tablaBody = document.getElementById('tabla-body-pasajeros');
const listaPrediccion = document.getElementById('lista-prediccion');

function limpiarNumero(valor) {
    if (!valor) return 0;
    return parseFloat(valor.toString().replace(',', '.')) || 0;
}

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
        vPlanilla.style.display = 'flex';
        tabs[0].classList.add('active');
        generarCalendarioReal();
    } else if (vista === 'gestion') {
        vGestion.style.display = 'block';
        tabs[1].classList.add('active');
        listarPasajerosGestion();
        cargarSelectoresMaestros();
    } else if (vista === 'estadisticas') {
        vEstadisticas.style.display = 'block';
        tabs[2].classList.add('active');
        cargarEstadisticas();
    }
}

function cargarEstadisticas() {
    const tableBody = document.getElementById('tabla-estadisticas-body');
    const filtroMutual = document.getElementById('filtro-mutual-caja').value;
    if (!tableBody) return;

    tableBody.innerHTML = '<tr><td colspan="4">Calculando totales...</td></tr>';

    const selectM = document.getElementById('filtro-mutual-caja');
    if (selectM && selectM.options.length <= 1) {
        db.all("SELECT * FROM mutuales ORDER BY nombre", [], (err, rows) => {
            if (rows) {
                rows.forEach(m => {
                    const opt = document.createElement('option');
                    opt.value = m.id_mutual;
                    opt.textContent = m.nombre;
                    selectM.appendChild(opt);
                });
            }
        });
    }

    let sql = `
        SELECT f.mes, f.anio, COUNT(f.id_pasajero) as cant, SUM(f.km_totales) as kms, SUM(f.monto_total) as plata_total 
        FROM facturacion f
        JOIN pasajeros p ON f.id_pasajero = p.id_pasajero
        WHERE 1=1 `;

    if (filtroMutual) sql += ` AND p.id_mutual = ${filtroMutual} `;
    sql += ` GROUP BY f.anio, f.mes ORDER BY f.anio DESC, f.mes DESC`;

    db.all(sql, [], (err, rows) => {
        if (err) {
            tableBody.innerHTML = '<tr><td colspan="4">Error al cargar datos</td></tr>';
            return;
        }
        tableBody.innerHTML = '';
        if (!rows || rows.length === 0) {
            tableBody.innerHTML = '<tr><td colspan="4">No hay planillas registradas.</td></tr>';
            return;
        }
        rows.forEach(r => {
            const tr = document.createElement('tr');
            const gananciaFormateada = r.plata_total ? r.plata_total.toLocaleString('es-AR', {minimumFractionDigits: 2}) : "0,00";
            const kmsFormateados = r.kms ? parseFloat(r.kms).toFixed(1) : "0.0";
            tr.innerHTML = `
                <td>${r.mes.toUpperCase()} ${r.anio}</td>
                <td>${r.cant} ${r.cant === 1 ? 'planilla' : 'planillas'}</td>
                <td>${kmsFormateados} km</td>
                <td style="font-weight: bold; color: #27ae60;">$ ${gananciaFormateada}</td>
            `;
            tableBody.appendChild(tr);
        });
    });
}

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
        const opSel = document.createElement('option');
        opSel.value = r.id_pasajero; opSel.textContent = r.nombre_completo;
        selectPasajero.appendChild(opSel);
        const opPre = document.createElement('option');
        opPre.value = r.nombre_completo;
        listaPrediccion.appendChild(opPre);
    });
}

function generarCalendarioReal() {
    if (!gridDias) return;
    gridDias.innerHTML = '';

    const meses = {
        "Enero": 0, "Febrero": 1, "Marzo": 2, "Abril": 3, "Mayo": 4, "Junio": 5,
        "Julio": 6, "Agosto": 7, "Septiembre": 8, "Octubre": 9, "Noviembre": 10, "Diciembre": 11
    };

    const mesNombre = document.getElementById('select-mes').value;
    const anio = parseInt(document.getElementById('select-anio').value);
    const mesNumero = meses[mesNombre];

    const diasNombres = ['Dom', 'Lun', 'Mar', 'Mie', 'Jue', 'Vie', 'Sab'];
    diasNombres.forEach(nombre => {
        const divNombre = document.createElement('div');
        divNombre.classList.add('dia-semana');
        divNombre.innerText = nombre;
        gridDias.appendChild(divNombre);
    });

    const primerDia = new Date(anio, mesNumero, 1).getDay();
    const ultimoDia = new Date(anio, mesNumero + 1, 0).getDate();

    for (let i = 0; i < primerDia; i++) {
        const divVacio = document.createElement('div');
        divVacio.classList.add('dia-vacio');
        gridDias.appendChild(divVacio);
    }

    for (let i = 1; i <= ultimoDia; i++) {
        const d = document.createElement('div');
        d.classList.add('dia');
        d.innerText = i;
        d.addEventListener('click', () => { d.classList.toggle('seleccionado'); actualizarCalculos(); });
        gridDias.appendChild(d);
    }
}

function actualizarCalculos() {
    const sel = document.querySelectorAll('.dia.seleccionado').length;
    const vKm = limpiarNumero(valorKmInput.value);

    const esEspecial = mutualActual.toUpperCase().includes("INCLUIR") || mutualActual.toUpperCase().includes("PAMI");
    let kmAplicable = kmPorViajeGlobal;
    if (esEspecial && kmPorViajeGlobal < 12 && kmPorViajeGlobal > 0) {
        kmAplicable = 12;
    }

    const kmTotalNum = sel * kmAplicable;

    if (totalKmSpan) totalKmSpan.innerText = kmTotalNum.toFixed(1);
    if (totalDineroSpan) {
        totalDineroSpan.innerText = (kmTotalNum * vKm).toLocaleString('es-AR', {
            minimumFractionDigits: 2,
            maximumFractionDigits: 2
        });
    }
}

// --- GENERADOR DE PLANILLA (SIN NINGÚN mergeCells) ---
const btnGenerar = document.getElementById('btn-generar');
if (btnGenerar) {
    btnGenerar.addEventListener('click', async () => {
    const idFinal = selectPasajero ? selectPasajero.value : null;
    if (!idFinal) return alert("Seleccioná un pasajero primero.");

    const mesElegido = document.getElementById('select-mes').value;
    const anioElegido = document.getElementById('select-anio').value;
    const diasSel = Array.from(document.querySelectorAll('.dia.seleccionado'))
                         .map(d => parseInt(d.innerText))
                         .sort((a, b) => a - b); // Días ordenados

    if (diasSel.length === 0) return alert("Seleccioná al menos un día en el calendario.");

    const nombreArchivo = `Planilla_${mesElegido}_${anioElegido}_${idFinal}.xlsx`;
    const filePath = path.join(os.homedir(), 'Documents', nombreArchivo);

    db.get(`
        SELECT p.*, m.nombre as m_n, c.nombre as c_n, j.nombre as j_n 
        FROM pasajeros p 
        LEFT JOIN mutuales m ON p.id_mutual = m.id_mutual 
        LEFT JOIN centros c ON p.id_centro = c.id_centro
        LEFT JOIN jornadas j ON p.id_jornada = j.id_jornada
        WHERE p.id_pasajero = ?`, [idFinal], async (err, p) => {

        if (err || !p) return alert("Error al obtener datos del pasajero.");

        const workbook = new ExcelJS.Workbook();
        const ws = workbook.addWorksheet('Planilla', {
            pageSetup: {
                paperSize: 9, // A4
                margins: { left: 0.3, right: 0.3, top: 0.3, bottom: 0.3 }
            }
        });

        // --- 1. CONFIGURACIÓN DE COLUMNAS (Crucial para el ancho A4) ---
        // Ajustado para que sumen el ancho exacto de la hoja objetivo
        ws.columns = [
            { width: 11 }, // A - Fecha
            { width: 9  }, // B - Km.ida
            { width: 9  }, // C - Km.vuelta
            { width: 10 }, // D - Total km.
            { width: 33 }, // E - Firma Centro (Más ancha)
            { width: 33 }, // F - Firma transportista
            { width: 9  }  // G - Obs.
        ];

        // --- 2. ENCABEZADO Y DATOS (Fila 1 a 6) ---
        
        // Fila 1: Mutual (Amarillo, Borde Grueso contorno)
        ws.mergeCells('A1:G1');
        ws.getRow(1).height = 25;
        const cellMutual = ws.getCell('A1');
        cellMutual.value = `Mutual:             ${(p.m_n || 'INCLUIR').toUpperCase()}`;
        cellMutual.font = { bold: true, size: 12, name: 'Arial' };
        cellMutual.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } }; // Amarillo
        cellMutual.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };
        cellMutual.border = {
            top: { style: 'medium' }, left: { style: 'medium' }, right: { style: 'medium' }, bottom: { style: 'thin' }
        };

        // Filas 2 a 6: Datos del afiliado (Bordes finos internos, gruesos lados)
        const crearFilaDato = (numFila, label, valor, esUltima = false) => {
            ws.mergeCells(`A${numFila}:G${numFila}`);
            ws.getRow(numFila).height = 18;
            const row = ws.getCell(`A${numFila}`);
            row.value = `${label} ${valor || ''}`;
            row.font = { size: 10, name: 'Arial' };
            row.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };
            row.border = {
                left: { style: 'medium' }, 
                right: { style: 'medium' }, 
                bottom: esUltima ? { style: 'medium' } : { style: 'thin' }
            };
        };

        crearFilaDato(2, 'Afiliado/a:', p.nombre_completo.toUpperCase());
        crearFilaDato(3, 'Número afiliado/a:', p.nro_afiliado);
        // Formatear DNI con puntos para que quede igual
        const dniFormateado = p.dni ? parseInt(p.dni).toLocaleString('es-AR') : '';
        crearFilaDato(4, 'D.N.I. :', dniFormateado);
        crearFilaDato(5, 'Tipo de prestación:', 'Transporte por Km.');
        crearFilaDato(6, 'Mes de Prestación :', `${mesElegido.toUpperCase()} ${anioElegido}`, true);

        // Fila 7: Espacio en blanco
        ws.getRow(7).height = 8;

        // --- 3. CABECERA DE LA TABLA (Fila 8) ---
        const headerRow = ws.getRow(8);
        headerRow.height = 35;
        headerRow.values = ['Fecha', 'Km.ida', 'Km.vuelta', 'Total km.', 'Firma y Aclaracion responsable del Centro de día', 'Firma y Aclaración transportista', 'Obs.'];
        
        headerRow.eachCell((cell, i) => {
            cell.font = { bold: true, size: 9, name: 'Arial' };
            cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
            // Bordes gruesos exteriores y en la división de datos/firmas
            cell.border = {
                top: { style: 'medium' }, bottom: { style: 'medium' },
                left: i === 1 ? { style: 'medium' } : { style: 'thin' },
                right: i === 7 ? { style: 'medium' } : { style: 'thin' }
            };
        });

        // --- 4. CUERPO DE LA TABLA (Días) ---
        let filaActual = 9;
        const kmIdaVueltaNum = parseFloat(p.km_ida_vuelta) || 0;
        // Formatear kilómetros con coma (ej: 10,3)
        const kmPorTramoStr = (kmIdaVueltaNum / 2).toFixed(1).replace('.', ',');
        const kmTotalDiaStr = kmIdaVueltaNum.toFixed(1).replace('.', ',');

        // Generar las 25 filas de la tabla vacía con formato
        for (let i = 0; i < 25; i++) {
            const row = ws.getRow(filaActual + i);
            row.height = 22; // Altura de fila similar a la imagen
            const dia = diasSel[i];
            
            if (dia) {
                // Si hay día seleccionado, llenar datos
                row.values = [
                    `${dia}-${mesElegido.substring(0, 3).toLowerCase()}`,
                    kmPorTramoStr,
                    kmPorTramoStr,
                    kmTotalDiaStr,
                    'Adjunto planilla del centro',
                    'Quiroga Marcelo',
                    ''
                ];
            }

            // Aplicar estilos a todas las celdas de la fila (estén vacías o no)
            row.eachCell({ includeEmpty: true }, (cell, col) => {
                cell.font = { size: 9, name: 'Arial' };
                cell.alignment = { horizontal: 'center', vertical: 'middle' };
                
                // Estilo especial para la firma del transportista
                if (col === 6 && dia) {
                    cell.font = { size: 7, italic: true, name: 'Arial' };
                    cell.alignment = { horizontal: 'right', vertical: 'bottom' };
                }

                // Bordes: Gruesos a los lados de la tabla, finos adentro
                cell.border = {
                    left: col === 1 ? { style: 'medium' } : { style: 'thin' },
                    right: col === 7 ? { style: 'medium' } : { style: 'thin' },
                    bottom: (i === 24) ? { style: 'medium' } : { style: 'thin' } // Borde inferior grueso en la última fila
                };
            });
        }

        // --- 5. TOTALES (Abajo a la izquierda, Fila 35-37) ---
        const filaTotalStart = filaActual + 25 + 1;
        
        // Cálculos
        const kmTotalMesNum = diasSel.length * kmIdaVueltaNum;
        const valKm = parseFloat(valorKmInput.value) || 0;
        const totalDinero = kmTotalMesNum * valKm;

        // Estilo de los Totales
        const configTotales = [
            { label: 'Total km. Mensuales :', val: kmTotalMesNum.toFixed(1).replace('.', ',') },
            { label: 'Valor Km.:', val: valKm.toFixed(2).replace('.', ',') },
            { label: 'Total mensual:', val: totalDinero.toFixed(2).replace('.', ',') }
        ];

        configTotales.forEach((t, i) => {
            const f = filaTotalStart + i;
            ws.getRow(f).height = 18;
            
            // Etiqueta (A-C fusionadas, Borde Medio izquierdo, fino arriba/abajo/derecha)
            ws.mergeCells(`A${f}:C${f}`);
            const cellLabel = ws.getCell(`A${f}`);
            cellLabel.value = t.label;
            cellLabel.font = { bold: true, size: 10, name: 'Arial' };
            cellLabel.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };
            cellLabel.border = {
                left: { style: 'medium' }, top: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' }
            };

            // Valor (D, Borde fino contorno)
            const cellVal = ws.getCell(`D${f}`);
            cellVal.value = t.val;
            cellVal.font = { bold: true, size: 10, name: 'Arial' };
            cellVal.alignment = { horizontal: 'center', vertical: 'middle' };
            cellVal.border = { top: { style: 'thin' }, bottom: { style: 'thin' }, left: { style: 'thin' }, right: { style: 'thin' } };
        });

        // Cerrar el recuadro exterior derecho para las filas de totales (E-G vacías con borde derecho medio)
        for(let i=0; i<3; i++){
            ws.getCell(`G${filaTotalStart + i}`).border = { right: { style: 'medium' } };
        }

        // --- 6. FIRMA TUTOR (Abajo a la derecha, Fila 40) ---
        const filaFirma = filaTotalStart + 5;
        ws.getRow(filaFirma).height = 30;
        ws.mergeCells(`E${filaFirma}:G${filaFirma}`);
        const cellFirma = ws.getCell(`E${filaFirma}`);
        // Línea de puntos y texto exactamente igual
        cellFirma.value = '.........................................................\nFirma padre,madre o tutor';
        cellFirma.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        cellFirma.font = { size: 10, name: 'Arial' };

        // --- 7. GUARDAR Y ABRIR ---
        try {
            await workbook.xlsx.writeFile(filePath);
            alert('Planilla generada en Documentos:\n' + nombreArchivo);
            shell.openPath(filePath);
        } catch (e) {
            alert("Error al guardar el archivo: Asegurate de no tener el Excel abierto.\n" + e.message);
        }
    });
  });

};



// --- GESTION DE PASAJEROS ---
function listarPasajerosGestion() {
    if (typeof tablaBody === 'undefined' || !tablaBody) return;
    tablaBody.innerHTML = '';
    const sql = `
        SELECT p.*, m.nombre as m_n, c.nombre as c_n, j.nombre as j_n 
        FROM pasajeros p 
        LEFT JOIN mutuales m ON p.id_mutual = m.id_mutual 
        LEFT JOIN centros c ON p.id_centro = c.id_centro
        LEFT JOIN jornadas j ON p.id_jornada = j.id_jornada
        ORDER BY p.nombre_completo ASC`;

    db.all(sql, [], (err, rows) => {
        if (err) return console.error(err);
        if (rows) rows.forEach(p => {
            const tr = document.createElement('tr');
            const prestacionTexto = (p.c_n && p.j_n) ? (p.c_n + ' - ' + p.j_n) : (p.c_n || p.j_n || '-');
            tr.innerHTML = `
                <td>${p.nombre_completo}</td>
                <td>${p.dni}</td>
                <td>${p.km_ida_vuelta}</td>
                <td>${prestacionTexto}</td>
                <td>${p.m_n || 'S/D'}</td>
                <td>
                    <button class="btn-primary" style="padding: 4px 8px; margin-right: 5px;" onclick="prepararEdicion(${p.id_pasajero})">Editar</button>
                    <button class="btn-delete" style="padding: 4px 8px;" onclick="eliminarPasajero(${p.id_pasajero})">Eliminar</button>
                </td>`;
            tablaBody.appendChild(tr);
        });
    });
}

window.prepararEdicion = (id) => {
    db.get("SELECT * FROM pasajeros WHERE id_pasajero = ?", [id], (err, p) => {
        if (p) {
            idPasajeroEdicion = p.id_pasajero;
            document.getElementById('nuevo-nombre').value = p.nombre_completo;
            document.getElementById('nuevo-dni').value = p.dni;
            document.getElementById('nuevo-afiliado').value = p.nro_afiliado;
            document.getElementById('nuevo-km').value = p.km_ida_vuelta;
            document.getElementById('nuevo-id-centro').value = p.id_centro || "";
            document.getElementById('nuevo-id-jornada').value = p.id_jornada || "";
            document.getElementById('nuevo-id-mutual').value = p.id_mutual;
            const btn = document.getElementById('btn-guardar-pasajero');
            btn.innerText = "Actualizar Datos";
            btn.style.backgroundColor = "#e67e22";
            document.querySelectorAll('input, select').forEach(el => { el.disabled = false; el.readOnly = false; });
            window.scrollTo(0, 0);
        }
    });
};

const btnG = document.getElementById('btn-guardar-pasajero');
if (btnG) {
    btnG.addEventListener('click', () => {
        const n = document.getElementById('nuevo-nombre').value;
        const k = limpiarNumero(document.getElementById('nuevo-km').value);
        if (!n || !k) return alert("Nombre y KM obligatorios");
        const dni = document.getElementById('nuevo-dni').value;
        const afi = document.getElementById('nuevo-afiliado').value;
        const mut = document.getElementById('nuevo-id-mutual').value;
        const cen = document.getElementById('nuevo-id-centro').value || null;
        const jor = document.getElementById('nuevo-id-jornada').value || null;
        if (idPasajeroEdicion) {
            db.run('UPDATE pasajeros SET nombre_completo=?, dni=?, nro_afiliado=?, km_ida_vuelta=?, id_mutual=?, id_centro=?, id_jornada=? WHERE id_pasajero=?',
            [n, dni, afi, k, mut, cen, jor, idPasajeroEdicion], (err) => {
                if (err) return alert("Error: " + err.message);
                alert("Datos actualizados con exito!");
                finalizarEdicion();
            });
        } else {
            db.run('INSERT INTO pasajeros (nombre_completo, dni, nro_afiliado, km_ida_vuelta, id_mutual, id_centro, id_jornada) VALUES (?, ?, ?, ?, ?, ?, ?)',
            [n, dni, afi, k, mut, cen, jor], (err) => {
                if (err) return alert("Error: " + err.message);
                alert("Pasajero Guardado!");
                finalizarEdicion();
            });
        }
    });
}

function finalizarEdicion() {
    idPasajeroEdicion = null;
    const btn = document.getElementById('btn-guardar-pasajero');
    if (btn) { btn.innerText = "Guardar"; btn.style.backgroundColor = ""; }
    document.querySelectorAll('input, select').forEach(el => { el.disabled = false; el.readOnly = false; });
    limpiarFormularioPasajeros();
    cargarPasajerosSelect();
    listarPasajerosGestion();
}

function limpiarFormularioPasajeros() {
    ['nuevo-nombre','nuevo-dni','nuevo-afiliado','nuevo-km','nuevo-id-centro','nuevo-id-jornada'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.value = '';
    });
    setTimeout(() => { const nom = document.getElementById('nuevo-nombre'); if (nom) nom.focus(); }, 150);
}

window.eliminarPasajero = (id) => {
    if (confirm("Borrar?")) db.run("DELETE FROM pasajeros WHERE id_pasajero = ?", [id], () => {
        listarPasajerosGestion(); cargarPasajerosSelect();
    });
};

function toggleDarkMode() {
    document.body.classList.toggle('dark-mode');
    const btn = document.querySelector('.btn-dark-toggle');
    if (btn) btn.innerText = document.body.classList.contains('dark-mode') ? 'Sol' : 'Luna';
}

async function hacerBackup() {
    const fecha = new Date().toISOString().split('T')[0];
    const backupName = 'backup_transporte_' + fecha + '.db';
    const destPath = path.join(os.homedir(), 'Documents', backupName);
    try {
        db.close(async (err) => {
            if (err) return console.error(err);
            fs.copyFileSync(dbPath, destPath);
            location.reload();
            alert('Copia de seguridad creada en Documentos: ' + backupName);
        });
    } catch (error) { alert("Error: " + error.message); }
}

cargarPasajerosSelect();

if (typeof busquedaInput !== 'undefined' && busquedaInput) {
    busquedaInput.addEventListener('input', (e) => {
        const encontrado = pasajerosGlobal.find(p => p.nombre_completo === e.target.value);
        if (encontrado && selectPasajero) {
            selectPasajero.value = encontrado.id_pasajero;
            selectPasajero.dispatchEvent(new Event('change'));
        }
    });
}

if (typeof selectPasajero !== 'undefined' && selectPasajero) {
    selectPasajero.addEventListener('change', (e) => {
        db.get(`SELECT p.km_ida_vuelta, m.valor_km, m.nombre as nombre_mutual 
            FROM pasajeros p LEFT JOIN mutuales m ON p.id_mutual = m.id_mutual 
            WHERE p.id_pasajero = ?`, [e.target.value], (err, row) => {
            if (row) {
                valorKmInput.value = (row.valor_km || 0).toString().replace(',', '.');
                kmPorViajeGlobal = limpiarNumero(row.km_ida_vuelta);
                mutualActual = row.nombre_mutual || "";
                actualizarCalculos();
            }
        });
    });
}

const inputPrecio = document.getElementById('valor-km');
if (inputPrecio) {
    inputPrecio.addEventListener('change', () => {
        const nuevoPrecio = inputPrecio.value;
        const idPasajeroActual = document.getElementById('select-pasajero').value;
        if (idPasajeroActual) {
            db.get("SELECT id_mutual FROM pasajeros WHERE id_pasajero = ?", [idPasajeroActual], (err, p) => {
                if (p && p.id_mutual !== null) {
                    db.run("UPDATE mutuales SET valor_km = ? WHERE id_mutual = ?", [nuevoPrecio, p.id_mutual], (err) => {
                        if (!err) actualizarCalculos();
                    });
                }
            });
        }
    });
}

const btnLimpiar = document.getElementById('btn-limpiar');
if (btnLimpiar) {
    btnLimpiar.addEventListener('click', () => {
        document.querySelectorAll('.dia.seleccionado').forEach(d => d.classList.remove('seleccionado'));
        actualizarCalculos();
    });
}

const selMes = document.getElementById('select-mes');
const selAnio = document.getElementById('select-anio');
if (selMes) selMes.addEventListener('change', generarCalendarioReal);
if (selAnio) selAnio.addEventListener('change', generarCalendarioReal);

if (typeof generarCalendarioReal === 'function') generarCalendarioReal();

window.vaciarCajaMensual = function() {
    if (confirm("Estas seguro?")) {
        db.run("DELETE FROM facturacion", [], (err) => {
            if (!err) {
                alert("Caja vaciada.");
                if (typeof cargarEstadisticas === 'function') cargarEstadisticas();
            }
        });
    }
};