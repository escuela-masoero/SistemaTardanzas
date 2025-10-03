let alumnosDB = [];
let tardanzasHistorial = [];
let archivoNombre = '';

window.addEventListener('DOMContentLoaded', function() {
    cargarDesdeLocalStorage();
    if (alumnosDB.length > 0) {
        mostrarPantallaPrincipal();
    }
    actualizarFecha();
    
    const uploadZone = document.getElementById('uploadZone');
    const fileInput = document.getElementById('fileInputWelcome');
    
    uploadZone.addEventListener('click', function() {
        fileInput.click();
    });
    
    fileInput.addEventListener('change', function(e) {
        if (e.target.files && e.target.files[0]) {
            uploadZone.classList.add('loaded');
            cargarArchivoExcel(e.target.files[0], 'welcomeMessage');
        }
    });
});

document.getElementById('dni').addEventListener('keypress', function(e) {
    if (e.key === 'Enter') registrarTardanza();
});

function cargarArchivoExcel(file, messageId) {
    if (!file) return;

    archivoNombre = file.name;
    const reader = new FileReader();

    reader.onload = function(e) {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, {type: 'array', defval: ''});
            const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
            const jsonDataRaw = XLSX.utils.sheet_to_json(firstSheet, {
                header: 1,
                defval: '',
                blankrows: false
            });

            alumnosDB = [];
            for (let i = 1; i < jsonDataRaw.length; i++) {
                const fila = jsonDataRaw[i];
                let dniCompleto = String(fila[1] || '').trim();
                let documento = dniCompleto.toUpperCase().startsWith('DNI ') 
                    ? dniCompleto.substring(4).trim() 
                    : dniCompleto.replace(/\D/g, '');

                if (documento && fila[4]) {
                    alumnosDB.push({
                        cuil: String(fila[0] || '').trim(),
                        documento: documento,
                        fechaNacimiento: String(fila[2] || '').trim(),
                        genero: String(fila[3] || '').trim(),
                        alumno: String(fila[4] || '').trim(),
                        curso: String(fila[5] || '').trim(),
                        direccion: String(fila[6] || '').trim(),
                        localidad: String(fila[7] || '').trim(),
                        tutor: String(fila[8] || '').trim(),
                        telefono: String(fila[9] || '').trim(),
                        emailFamiliares: String(fila[10] || '').trim(),
                        emailContacto: String(fila[11] || '').trim()
                    });
                }
            }

            if (alumnosDB.length === 0) {
                showMessage('Error: No se encontraron alumnos en el archivo', 'error', messageId);
                return;
            }

            guardarEnLocalStorage();
            showMessage(`Base de datos cargada: ${alumnosDB.length} alumnos`, 'success', messageId);
            
            setTimeout(() => {
                mostrarPantallaPrincipal();
            }, 1000);

        } catch (error) {
            showMessage('Error al leer el archivo Excel', 'error', messageId);
            console.error(error);
        }
    };

    reader.readAsArrayBuffer(file);
}

function mostrarPantallaPrincipal() {
    document.getElementById('welcomeScreen').style.display = 'none';
    document.getElementById('mainContainer').classList.add('active');
    document.getElementById('dbFileName').textContent = archivoNombre || 'Base de datos cargada';
    actualizarUI();
    setTimeout(() => {
        document.getElementById('dni').focus();
    }, 100);
}

function registrarTardanza() {
    let dni = document.getElementById('dni').value.trim().replace(/\D/g, '');
    
    if (!dni) {
        showMessage('Por favor ingrese un DNI', 'error', 'message');
        return;
    }

    const alumno = alumnosDB.find(a => a.documento === dni);
    if (!alumno) {
        showMessage('DNI no encontrado en la base de datos', 'error', 'message');
        return;
    }

    const hoy = new Date().toLocaleDateString('es-AR');
    const yaRegistrado = tardanzasHistorial.find(t => 
        t.documento === dni && t.fecha === hoy
    );

    if (yaRegistrado) {
        showMessage('Este alumno ya tiene tardanza registrada hoy', 'info', 'message');
        return;
    }

    const ahora = new Date();
    const tardanza = {
        ...alumno,
        fecha: hoy,
        hora: ahora.toLocaleTimeString('es-AR', { hour: '2-digit', minute: '2-digit', hour12: false }),
        timestamp: ahora.getTime()
    };

    tardanzasHistorial.push(tardanza);
    guardarEnLocalStorage();
    actualizarUI();
    
    document.getElementById('dni').value = '';
    showMessage(`Tardanza registrada: ${alumno.alumno}`, 'success', 'message');
    document.getElementById('dni').focus();
}

function actualizarUI() {
    document.getElementById('totalAlumnos').textContent = alumnosDB.length;
    
    const hoy = new Date().toLocaleDateString('es-AR');
    const tardanzasHoy = tardanzasHistorial.filter(t => t.fecha === hoy);
    
    document.getElementById('totalTardanzas').textContent = tardanzasHoy.length;
    
    renderizarListaHoy(tardanzasHoy);
    renderizarHistorial(tardanzasHistorial);
}

function renderizarListaHoy(tardanzas) {
    const container = document.getElementById('listHoy');
    
    if (tardanzas.length === 0) {
        container.innerHTML = `
            <div class="empty-state">
                <div class="empty-state-icon">📄</div>
                <p>No hay tardanzas registradas hoy</p>
            </div>
        `;
        return;
    }

    const ordenadas = [...tardanzas].sort((a, b) => b.timestamp - a.timestamp);
    container.innerHTML = ordenadas.map(t => crearItemHTML(t, true)).join('');
}

function renderizarHistorial(tardanzas) {
    const container = document.getElementById('listHistorial');
    
    if (tardanzas.length === 0) {
        container.innerHTML = `
            <div class="no-data-card">
                <h3>Historial Vacío</h3>
                <p>Las tardanzas registradas aparecerán aquí</p>
            </div>
        `;
        return;
    }

    const ordenadas = [...tardanzas].sort((a, b) => b.timestamp - a.timestamp);
    container.innerHTML = ordenadas.map(t => crearItemHTML(t, false)).join('');
}

function crearItemHTML(tardanza, mostrarEmail) {
    const emails = [tardanza.emailFamiliares, tardanza.emailContacto].filter(e => e).join('; ');
    
    let html = `
        <div class="list-item">
            <div class="student-header">
                <div>
                    <div class="student-name">${tardanza.alumno}</div>
                    <div class="student-details">DNI: ${tardanza.documento} • ${tardanza.curso}</div>
                    <div class="student-details">Tutor: ${tardanza.tutor}</div>
                    <div class="student-details">Tel: ${tardanza.telefono}</div>
                </div>
                <div class="time-badge">${tardanza.hora} • ${tardanza.fecha}</div>
            </div>
    `;

    if (mostrarEmail && emails) {
        html += `
            <div class="email-section">
                <div class="email-to">Para: ${emails}</div>
                <div class="email-actions">
                    <button class="email-btn" onclick="enviarEmail('${emails}', '${tardanza.alumno}', '${tardanza.fecha}', '${tardanza.hora}')">
                        Enviar Email
                    </button>
                    <button class="email-btn copy" onclick="copiarEmail('${emails}')">
                        Copiar
                    </button>
                    <button class="email-btn delete" onclick="eliminarTardanza('${tardanza.documento}', '${tardanza.fecha}')">
                    </button>
                </div>
            </div>
        `;
    }

    html += `</div>`;
    return html;
}

function enviarEmail(emails, alumno, fecha, hora) {
    const subject = encodeURIComponent(`Notificación de Tardanza - ${alumno}`);
    const body = encodeURIComponent(`Estimada familia,\n\nLe informamos que el alumno/a ${alumno} llegó tarde a la escuela el día ${fecha} a las ${hora}.\n\nEquipo Directivo\nEscuela N° 4184\nCarlos A. Masoero`);
    const gmailUrl = `https://mail.google.com/mail/?view=cm&fs=1&to=${emails}&su=${subject}&body=${body}&authuser=dge4184@mendoza.edu.ar`;
    window.open(gmailUrl, '_blank');
}

function copiarEmail(emails) {
    navigator.clipboard.writeText(emails).then(() => {
        alert('Emails copiados al portapapeles');
    });
}

function eliminarTardanza(documento, fecha) {
    if (!confirm('¿Eliminar esta tardanza?')) return;
    
    tardanzasHistorial = tardanzasHistorial.filter(t => 
        !(t.documento === documento && t.fecha === fecha)
    );
    guardarEnLocalStorage();
    actualizarUI();
}

function cambiarTab(tab) {
    document.querySelectorAll('.tab').forEach(t => t.classList.remove('active'));
    document.querySelectorAll('.tab-content').forEach(c => c.classList.remove('active'));
    
    event.target.classList.add('active');
    document.getElementById(`tab-${tab}`).classList.add('active');
}

function filtrarHistorial() {
    const searchDNI = document.getElementById('searchDNI').value.toLowerCase();
    const searchDate = document.getElementById('searchDate').value;
    
    let filtradas = tardanzasHistorial;
    
    if (searchDNI) {
        filtradas = filtradas.filter(t => 
            t.documento.includes(searchDNI) || 
            t.alumno.toLowerCase().includes(searchDNI)
        );
    }
    
    if (searchDate) {
        const fechaBuscar = new Date(searchDate + 'T00:00:00').toLocaleDateString('es-AR');
        filtradas = filtradas.filter(t => t.fecha === fechaBuscar);
    }
    
    renderizarHistorial(filtradas);
}

function limpiarFiltros() {
    document.getElementById('searchDNI').value = '';
    document.getElementById('searchDate').value = '';
    renderizarHistorial(tardanzasHistorial);
}

function limpiarTardanzas() {
    if (!confirm('¿Eliminar todas las tardanzas de hoy?')) return;
    
    const hoy = new Date().toLocaleDateString('es-AR');
    tardanzasHistorial = tardanzasHistorial.filter(t => t.fecha !== hoy);
    guardarEnLocalStorage();
    actualizarUI();
}

function eliminarBaseDatos() {
    if (!confirm('¿Está seguro de eliminar la base de datos? Esta acción no se puede deshacer.')) return;
    
    localStorage.clear();
    alumnosDB = [];
    tardanzasHistorial = [];
    archivoNombre = '';
    
    document.getElementById('mainContainer').classList.remove('active');
    document.getElementById('welcomeScreen').style.display = 'block';
    document.getElementById('uploadZone').classList.remove('loaded');
}

function exportarDatos() {
    const datos = {
        alumnos: alumnosDB,
        tardanzas: tardanzasHistorial,
        fecha: new Date().toISOString()
    };
    
    const blob = new Blob([JSON.stringify(datos, null, 2)], {type: 'application/json'});
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `tardanzas_${new Date().toISOString().split('T')[0]}.json`;
    a.click();
    URL.revokeObjectURL(url);
}

function importarDatos(event) {
    const file = event.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = function(e) {
        try {
            const datos = JSON.parse(e.target.result);
            
            if (datos.alumnos) alumnosDB = datos.alumnos;
            if (datos.tardanzas) tardanzasHistorial = datos.tardanzas;
            
            guardarEnLocalStorage();
            actualizarUI();
            alert('Datos importados correctamente');
        } catch (error) {
            alert('Error al importar datos');
            console.error(error);
        }
    };
    reader.readAsText(file);
}

function descargarListaHoy() {
    const hoy = new Date().toLocaleDateString('es-AR');
    const tardanzasHoy = tardanzasHistorial.filter(t => t.fecha === hoy);
    
    if (tardanzasHoy.length === 0) {
        alert('No hay tardanzas registradas hoy');
        return;
    }

    const datos = [
        ['Fecha', 'Hora', 'Alumno', 'DNI', 'Curso']
    ];
    
    tardanzasHoy.forEach(t => {
        datos.push([
            t.fecha,
            t.hora,
            t.alumno,
            t.documento,
            t.curso
        ]);
    });

    const ws = XLSX.utils.aoa_to_sheet(datos);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Tardanzas');
    XLSX.writeFile(wb, `tardanzas_${hoy.replace(/\//g, '-')}.xlsx`);
}

function actualizarFecha() {
    const hoy = new Date().toLocaleDateString('es-AR', { 
        weekday: 'long', 
        year: 'numeric', 
        month: 'long', 
        day: 'numeric' 
    });
    document.getElementById('fechaBadge').textContent = hoy;
}

function showMessage(texto, tipo, elementId) {
    const messageEl = document.getElementById(elementId);
    messageEl.textContent = texto;
    messageEl.className = `message ${tipo}`;
    messageEl.style.display = 'block';
    
    setTimeout(() => {
        messageEl.style.display = 'none';
    }, 4000);
}

function guardarEnLocalStorage() {
    try {
        localStorage.setItem('alumnosDB', JSON.stringify(alumnosDB));
        localStorage.setItem('tardanzasHistorial', JSON.stringify(tardanzasHistorial));
        localStorage.setItem('archivoNombre', archivoNombre);
    } catch (e) {
        console.error('Error al guardar en localStorage:', e);
    }
}

function cargarDesdeLocalStorage() {
    try {
        const alumnos = localStorage.getItem('alumnosDB');
        const tardanzas = localStorage.getItem('tardanzasHistorial');
        const archivo = localStorage.getItem('archivoNombre');
        
        if (alumnos) alumnosDB = JSON.parse(alumnos);
        if (tardanzas) tardanzasHistorial = JSON.parse(tardanzas);
        if (archivo) archivoNombre = archivo;
    } catch (e) {
        console.error('Error al cargar desde localStorage:', e);
    }
}