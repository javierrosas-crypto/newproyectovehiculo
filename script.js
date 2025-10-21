let vehicles = [];
let selectedVehicleId = null;
let vehicleToUpdateId = null;
let updateTimer = null;
let syncTimer = null;

const SCRIPT_URL = "https://script.google.com/macros/s/AKfycbydD4OhgkQLqj11eZNux5jVztf6QP8s-Y0vaonlzEJXCUCiMvq2Fs3KW8FsfbUs_EVz/exec";
const statuses = { 
    parqueadero: 'Parqueadero', 
    planta: 'Planta', 
    espera: 'Espera de Datos', 
    calentamiento: 'Calentamiento', 
    descargando: 'Descargando', 
    rechazado: 'Rechazado', 
    finalizado: 'Finalizado' 
};
const operationalStatuses = ['parqueadero', 'planta', 'espera', 'calentamiento', 'descargando'];

function exportToExcel() {
    const filteredVehicles = getFilteredVehicles(false);
    if (filteredVehicles.length === 0) {
        alert('No hay datos para exportar. Aplica filtros o agrega vehículos.');
        return;
    }

    const headers = [
        'Placa', 'Producto', 'Estado', 'Proveedor', 'Orden de Compra', 'Tiquete',
        'H. Parqueadero', 'H. Planta', 'H. Espera', 'H. Calent.', 'H. Descarga', 'H. Final/Rechazo',
        'Tanque', 'Cant. Anunciada', 'Cant. Recibida', 'Turno', '% Humedad', '% Impurezas', '# Consecutivo', 'T. Total',
        'Comentarios'
    ];

    const data = filteredVehicles.map(v => {
        const ts = v.timestamps;
        const formatTime = (date) => {
            if (!date) return '-';
            const d = new Date(date);
            return d.toLocaleString('es-CO', { 
                timeZone: 'America/Bogota',
                day: '2-digit',
                month: '2-digit',
                year: 'numeric',
                hour: '2-digit',
                minute: '2-digit'
            });
        };
        const finalStateTimestamp = ts.finalizado || ts.rechazado;
        const tTotalDur = finalStateTimestamp && v.arrivalTime ? formatDuration(new Date(finalStateTimestamp) - new Date(v.arrivalTime)) : '-';
        const comments = v.comments && v.comments.length > 0 
            ? v.comments.map(c => `[${new Date(c.timestamp).toLocaleString('es-CO', { timeZone: 'America/Bogota' })}] ${c.text}`).join('; ')
            : '-';

        return [
            sanitizeInput(v.plate || '-'),
            sanitizeInput(v.product || '-'),
            sanitizeInput(statuses[v.status] || '-'),
            sanitizeInput(v.supplier || '-'),
            sanitizeInput(v.purchaseOrder || '-'),
            sanitizeInput(v.ticketNumber || '-'),
            formatTime(ts.parqueadero),
            formatTime(ts.planta),
            formatTime(ts.espera),
            formatTime(ts.calentamiento),
            formatTime(ts.descargando),
            formatTime(finalStateTimestamp),
            sanitizeInput(v.tanque || '-'),
            sanitizeInput(v.cantidadAnunciada || '-'),
            sanitizeInput(v.cantidadRecibida || '-'),
            sanitizeInput(v.turno || '-'),
            sanitizeInput(v.humedad || '-'),
            sanitizeInput(v.impurezas || '-'),
            sanitizeInput(v.consecutivo || '-'),
            tTotalDur,
            comments
        ];
    });

    const ws = XLSX.utils.json_to_sheet([headers, ...data]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Registro_Historico');

    const today = new Date().toISOString().split('T')[0]; // YYYY-MM-DD
    const fileName = `Registro_Historico_${today}.xlsx`;
    XLSX.writeFile(wb, fileName);

    console.log(`Archivo Excel exportado: ${fileName} (${data.length} filas)`);
    alert(`Registro Histórico exportado exitosamente como ${fileName}`);
}

function sanitizeInput(input) {
    if (!input) return '';
    const div = document.createElement('div');
    div.textContent = input;
    return div.innerHTML;
}

function debounce(func, wait) {
    let timeout;
    return function executedFunction(...args) {
        const later = () => {
            clearTimeout(timeout);
            func(...args);
        };
        clearTimeout(timeout);
        timeout = setTimeout(later, wait);
    };
}

function createUTC5Date() {
    const now = new Date();
    const utc5String = now.toLocaleString('en-US', { timeZone: 'America/Bogota' });
    console.log(`createUTC5Date: Generada fecha UTC-5: ${utc5String}`);
    return new Date(utc5String);
}

function formatDurationLive(ms) {
    if (ms < 0 || isNaN(ms)) return '0h 0m';
    const hours = Math.floor(ms / 3600000);
    const minutes = Math.floor((ms % 3600000) / 60000);
    return `${hours}h ${minutes}m`;
}

function formatDuration(ms) {
    if (ms < 0 || isNaN(ms)) return '-';
    const hours = Math.floor(ms / 3600000);
    const minutes = Math.floor((ms % 3600000) / 60000);
    return `${hours}h ${minutes}m`;
}

async function syncWithGoogleSheet() {
    console.log('syncWithGoogleSheet: Iniciando sincronización con Google Sheets');
    const codes = vehicles.map(v => v.codigo).filter(Boolean);
    if (codes.length === 0) {
        console.log('syncWithGoogleSheet: No hay códigos de ingreso para sincronizar');
        return;
    }

    try {
        const response = await fetch(`${SCRIPT_URL}?action=sync&codes=${encodeURIComponent(codes.join(','))}`);
        if (!response.ok) throw new Error(`Error de red: ${response.status}`);
        const result = await response.json();
        if (result.success && Array.isArray(result.data)) {
            console.log(`syncWithGoogleSheet: Datos recibidos: ${JSON.stringify(result.data)}`);
            result.data.forEach(sheetVehicle => {
                const vehicle = vehicles.find(v => v.codigo && v.codigo.toUpperCase() === sheetVehicle.codigo?.toUpperCase());
                if (vehicle && sheetVehicle.estado) {
                    const normalizedStatus = Object.keys(statuses).find(key => 
                        statuses[key].toLowerCase() === sheetVehicle.estado.toLowerCase()
                    );
                    if (normalizedStatus && vehicle.status !== normalizedStatus) {
                        console.log(`syncWithGoogleSheet: Actualizando estado de ${vehicle.plate} (${vehicle.codigo}) de ${vehicle.status} a ${normalizedStatus}`);
                        updateVehicleData(
                            vehicle.id,
                            normalizedStatus,
                            true,
                            normalizedStatus === 'descargando' ? {
                                tanque: sanitizeInput(sheetVehicle.tanque || ''),
                                cantidadAnunciada: sanitizeInput(sheetVehicle.cant_anunciada || ''),
                                cantidadRecibida: sanitizeInput(sheetVehicle.cant_recibida || ''),
                                turno: sanitizeInput(sheetVehicle.turno || ''),
                                humedad: sanitizeInput(sheetVehicle.humedad || ''),
                                impurezas: sanitizeInput(sheetVehicle.impurezas || ''),
                                consecutivo: sanitizeInput(sheetVehicle.consecutivo || '')
                            } : null
                        );
                    }
                }
            });
            render();
        } else {
            console.warn(`syncWithGoogleSheet: Respuesta inválida: ${JSON.stringify(result)}`);
        }
    } catch (error) {
        console.error('syncWithGoogleSheet: Error al sincronizar:', error);
    }
}

function render() {
    const spinner = document.getElementById('renderSpinner');
    spinner.style.display = 'block';
    requestAnimationFrame(() => {
        renderBoard();
        renderLogSheet();
        spinner.style.display = 'none';
    });
}

function renderBoard() {
    const board = document.querySelector('#live-view .board');
    board.innerHTML = '';
    const filteredVehicles = getFilteredVehicles(true);
    const vehicleCounts = {};
    [...operationalStatuses, 'rechazado'].forEach(status => vehicleCounts[status] = 0);
    filteredVehicles.forEach(vehicle => {
        if (vehicleCounts.hasOwnProperty(vehicle.status)) vehicleCounts[vehicle.status]++;
    });

    operationalStatuses.forEach(statusKey => {
        const column = document.createElement('div');
        column.id = statusKey;
        column.className = `status-column planta`;
        const count = vehicleCounts[statusKey];
        column.innerHTML = `<h2>${statuses[statusKey]} (${count})</h2><div class="cards-container"></div>`;
        board.appendChild(column);
    });

    if (vehicleCounts.rechazado > 0) {
        const column = document.createElement('div');
        column.id = 'rechazado';
        column.className = `status-column rechazado`;
        column.innerHTML = `<h2>${statuses['rechazado']} (${vehicleCounts.rechazado})</h2><div class="cards-container"></div>`;
        board.appendChild(column);
    }

    filteredVehicles.forEach(vehicle => {
        if (!document.getElementById(vehicle.status)) return;
        const column = document.getElementById(vehicle.status).querySelector('.cards-container');
        const card = document.createElement('div');
        card.id = `vehicle-${vehicle.id}`;
        card.className = `vehicle-card ${vehicle.id === selectedVehicleId ? 'selected' : ''} ${vehicle.comments && vehicle.comments.length > 0 ? 'has-comments' : ''}`;
        card.setAttribute('aria-label', `Vehículo ${vehicle.plate}, estado ${statuses[vehicle.status]}`);
        card.setAttribute('tabindex', '0');

        card.onclick = (e) => {
            if (!e.target.classList.contains('comment-toggle')) {
                selectVehicle(vehicle.id);
            }
        };
        card.ondblclick = () => {
            if (vehicle.status === 'descargando') {
                openUnloadingModal(vehicle.id);
            } else {
                openModal(vehicle.id);
            }
        };
        card.onkeydown = (e) => {
            if (e.key === 'Enter' || e.key === ' ') {
                e.preventDefault();
                selectVehicle(vehicle.id);
            }
        };

        let actionsHTML = '';
        if (operationalStatuses.includes(vehicle.status)) {
            const currentIndex = operationalStatuses.indexOf(vehicle.status);
            actionsHTML = '<div class="card-actions">';
            if (currentIndex > 0) {
                actionsHTML += `<button class="action-btn" onclick="event.stopPropagation(); moveVehicle(${Number(vehicle.id)}, '${operationalStatuses[currentIndex - 1]}')" aria-label="Mover a ${statuses[operationalStatuses[currentIndex - 1]]}">←</button>`;
            } else {
                actionsHTML += `<div></div>`;
            }
            if (vehicle.status === 'espera') {
                actionsHTML += `<button class="action-btn btn-reject" onclick="event.stopPropagation(); moveVehicle(${Number(vehicle.id)}, 'rechazado')" aria-label="Rechazar vehículo">Rechazar</button><button class="action-btn" onclick="event.stopPropagation(); moveVehicle(${Number(vehicle.id)}, 'calentamiento')" aria-label="Mover a Calentamiento">→</button>`;
            } else if (currentIndex < operationalStatuses.length - 1) {
                actionsHTML += `<button class="action-btn" onclick="event.stopPropagation(); moveVehicle(${Number(vehicle.id)}, '${operationalStatuses[currentIndex + 1]}')" aria-label="Mover a ${statuses[operationalStatuses[currentIndex + 1]]}">→</button>`;
            } else {
                actionsHTML += `<button class="action-btn btn-finalize" onclick="event.stopPropagation(); moveVehicle(${Number(vehicle.id)}, 'finalizado')" aria-label="Finalizar vehículo">Finalizar</button>`;
            }
            actionsHTML += `</div>`;
        } else if (vehicle.status === 'rechazado') {
            actionsHTML = `<div class="card-actions"><button class="action-btn btn-return" onclick="event.stopPropagation(); moveVehicle(${Number(vehicle.id)}, 'espera')" aria-label="Retornar vehículo a espera">Retornar</button><button class="action-btn btn-archive" onclick="event.stopPropagation(); moveVehicle(${Number(vehicle.id)}, 'finalizado')" aria-label="Archivar vehículo">Archivar</button></div>`;
        }

        const unloadingInfo = vehicle.status === 'descargando' ? `
            <div class="context-info ${!vehicle.tanque ? 'missing' : ''}">Tanque: ${sanitizeInput(vehicle.tanque || 'N/A')}</div>
            <div class="card-detail">Humedad: ${sanitizeInput(vehicle.humedad || 'N/A')}%</div>
            <div class="card-detail">Impurezas: ${sanitizeInput(vehicle.impurezas || 'N/A')}%</div>
        ` : '';

        const timeInStatus = vehicle.timestamps[vehicle.status] ? formatDurationLive(new Date() - new Date(vehicle.timestamps[vehicle.status])) : '0h 0m';

        card.innerHTML = `
            <div class="comment-toggle" onclick="event.stopPropagation(); openCommentsModal(${Number(vehicle.id)})" aria-label="Ver o agregar comentarios"></div>
            <div class="card-time">${timeInStatus}</div>
            <div>
                <div class="card-plate">${sanitizeInput(vehicle.plate)}</div>
                <div class="card-detail"><strong>Producto:</strong> ${sanitizeInput(vehicle.product || 'N/A')}</div>
                <div class="card-detail"><strong>Proveedor:</strong> ${sanitizeInput(vehicle.supplier || 'N/A')}</div>
                <div class="card-detail ${!vehicle.purchaseOrder ? 'missing' : ''}"><strong>OC:</strong> ${sanitizeInput(vehicle.purchaseOrder || 'N/A')}</div>
                <div class="card-detail ${!vehicle.ticketNumber ? 'missing' : ''}"><strong>Tiquete:</strong> ${sanitizeInput(vehicle.ticketNumber || 'N/A')}</div>
                ${unloadingInfo}
            </div>
            ${actionsHTML}`;
        column.appendChild(card);
    });
}

function renderLogSheet() {
    const logContainer = document.getElementById('log-table-container');
    const filteredVehicles = getFilteredVehicles(false);
    const trashIconSVG = `<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" fill="currentColor" viewBox="0 0 16 16"><path d="M5.5 5.5A.5.5 0 0 1 6 6v6a.5.5 0 0 1-1 0V6a.5.5 0 0 1 .5-.5zm2.5 0a.5.5 0 0 1 .5.5v6a.5.5 0 0 1-1 0V6a.5.5 0 0 1 .5-.5zm3 .5a.5.5 0 0 0-1 0v6a.5.5 0 0 0 1 0V6z"/><path fill-rule="evenodd" d="M14.5 3a1 1 0 0 1-1 1H13v9a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V4h-.5a1 1 0 0 1-1-1V2a1 1 0 0 1 1-1H6a1 1 0 0 1 1-1h2a1 1 0 0 1 1 1h3.5a1 1 0 0 1 1 1v1zM4.118 4 4 4.059V13a1 1 0 0 0 1 1h6a1 1 0 0 0 1-1V4.059L11.882 4H4.118zM2.5 3V2h11v1h-11z"/></svg>`;
    let tableHTML = `
        <table>
            <thead>
                <tr>
                    <th>Placa</th><th>Producto</th><th>Estado</th><th>Proveedor</th><th>Orden de Compra</th><th>Tiquete</th>
                    <th>H. Parqueadero</th><th>H. Planta</th><th>H. Espera</th><th>H. Calent.</th><th>H. Descarga</th><th>H. Final/Rechazo</th>
                    <th>Tanque</th><th>Cant. Anunciada</th><th>Cant. Recibida</th><th>Turno</th><th>% Humedad</th><th>% Impurezas</th><th># Consecutivo</th><th>T. Total</th><th>Comentarios</th><th>Acción</th>
                </tr>
            </thead>
            <tbody>`;

    filteredVehicles.forEach(v => {
        const ts = v.timestamps;
        const formatTime = (date) => {
            if (!date) return '-';
            const d = new Date(date);
            const utc5String = d.toLocaleString('es-CO', { 
                timeZone: 'America/Bogota',
                day: '2-digit',
                month: '2-digit',
                year: 'numeric',
                hour: '2-digit',
                minute: '2-digit',
                second: '2-digit',
                hour12: false
            });
            const [datePart, timePart] = utc5String.split(', ');
            return `${datePart} ${timePart}`;
        };
        const finalStateTimestamp = ts.finalizado || ts.rechazado;
        const tTotalDur = finalStateTimestamp && v.arrivalTime ? formatDuration(new Date(finalStateTimestamp) - new Date(v.arrivalTime)) : '-';
        const comments = v.comments && v.comments.length > 0 
            ? v.comments.map(c => `[${new Date(c.timestamp).toLocaleString('es-CO', { timeZone: 'America/Bogota' })}] ${c.text}`).join('; ')
            : '-';

        tableHTML += `
            <tr>
                <td>${sanitizeInput(v.plate)}</td>
                <td>${sanitizeInput(v.product)}</td>
                <td>${sanitizeInput(statuses[v.status])}</td>
                <td>${sanitizeInput(v.supplier || '-')}</td>
                <td class="${!v.purchaseOrder ? 'missing' : ''}">${sanitizeInput(v.purchaseOrder || '-')}</td>
                <td class="${!v.ticketNumber ? 'missing' : ''}">${sanitizeInput(v.ticketNumber || '-')}</td>
                <td>${formatTime(ts.parqueadero)}</td>
                <td>${formatTime(ts.planta)}</td>
                <td>${formatTime(ts.espera)}</td>
                <td>${formatTime(ts.calentamiento)}</td>
                <td>${formatTime(ts.descargando)}</td>
                <td>${formatTime(finalStateTimestamp)}</td>
                <td>${sanitizeInput(v.tanque || '-')}</td>
                <td>${sanitizeInput(v.cantidadAnunciada || '-')}</td>
                <td>${sanitizeInput(v.cantidadRecibida || '-')}</td>
                <td>${sanitizeInput(v.turno || '-')}</td>
                <td>${sanitizeInput(v.humedad || '-')}</td>
                <td>${sanitizeInput(v.impurezas || '-')}</td>
                <td>${sanitizeInput(v.consecutivo || '-')}</td>
                <td>${tTotalDur}</td>
                <td>${comments}</td>
                <td><button class="delete-btn-table" onclick="deleteVehicle(${Number(v.id)})" aria-label="Eliminar vehículo ${v.plate}">${trashIconSVG}</button></td>
            </tr>`;
    });
    tableHTML += `</tbody></table>`;
    if (logContainer) logContainer.innerHTML = tableHTML;
}

function moveVehicle(vehicleId, newStatus) {
    console.log(`moveVehicle: vehicleId=${vehicleId}, newStatus=${newStatus}`);
    const vehicle = vehicles.find(v => v.id === Number(vehicleId));
    if (!vehicle) {
        console.error(`Vehículo con ID ${vehicleId} no encontrado.`);
        alert('Error: Vehículo no encontrado. Por favor, limpia el almacenamiento local y recarga la página.');
        return;
    }
    console.log(`Moviendo vehículo ${vehicle.plate} (ID: ${vehicle.id}) de ${vehicle.status} a ${newStatus}`);
    if (vehicle.status === 'descargando' && newStatus === 'finalizado') {
        // Validar datos de descargue
        if (!vehicle.tanque || 
            (vehicle.cantidadAnunciada && (isNaN(parseFloat(vehicle.cantidadAnunciada)) || parseFloat(vehicle.cantidadAnunciada) < 0)) ||
            (vehicle.cantidadRecibida && (isNaN(parseFloat(vehicle.cantidadRecibida)) || parseFloat(vehicle.cantidadRecibida) < 0)) ||
            (vehicle.humedad && (isNaN(parseFloat(vehicle.humedad)) || parseFloat(vehicle.humedad) < 0)) ||
            (vehicle.impurezas && (isNaN(parseFloat(vehicle.impurezas)) || parseFloat(vehicle.impurezas) < 0))) {
            console.log(`Datos de descargue incompletos o inválidos para vehículo ${vehicle.plate}`);
            alert('Por favor, completa todos los datos de descargue antes de finalizar.');
            openUnloadingModal(Number(vehicleId));
            return;
        }
        updateVehicleData(Number(vehicleId), 'finalizado', true);
        alert('Vehículo finalizado correctamente.');
    } else {
        updateVehicleData(Number(vehicleId), newStatus, true);
    }
}

function getFilteredVehicles(isKanban = false) {
    let filtered = vehicles;
    if (!isKanban) {
        const filters = {
            placa: sanitizeInput(document.getElementById('filterPlaca').value.toLowerCase()),
            proveedor: sanitizeInput(document.getElementById('filterProveedor').value.toLowerCase()),
            oc: sanitizeInput(document.getElementById('filterOC').value.toLowerCase()),
            tiquete: sanitizeInput(document.getElementById('filterTiquete').value.toLowerCase()),
            estado: document.getElementById('filterEstado').value
        };
        filtered = vehicles.filter(v => 
            (v.plate.toLowerCase().includes(filters.placa)) &&
            ((v.supplier || '').toLowerCase().includes(filters.proveedor)) &&
            ((v.purchaseOrder || '').toLowerCase().includes(filters.oc)) &&
            ((v.ticketNumber || '').toLowerCase().includes(filters.tiquete)) &&
            (filters.estado === '' || v.status === filters.estado)
        );
    } else {
        filtered = vehicles.filter(v => operationalStatuses.includes(v.status) || v.status === 'rechazado');
    }
    return filtered;
}

function showView(viewId) {
    document.querySelectorAll('.view-container').forEach(v => v.classList.remove('active'));
    document.querySelectorAll('.view-btn').forEach(b => b.classList.remove('active'));
    const viewEl = document.getElementById(viewId);
    if (viewEl) viewEl.classList.add('active');

    const btn = document.querySelector(`.view-btn[onclick*="'${viewId}'"]`);
    if (btn) btn.classList.add('active');
    
    render();
    if (viewId === 'live-view') {
        if (!updateTimer) {
            updateTimer = setInterval(() => {
                if (document.getElementById('live-view').classList.contains('active')) {
                    renderBoard();
                }
            }, 30000);
        }
        if (!syncTimer) {
            syncTimer = setInterval(() => {
                if (document.getElementById('live-view').classList.contains('active')) {
                    syncWithGoogleSheet();
                }
            }, 30000);
        }
    } else {
        if (updateTimer) {
            clearInterval(updateTimer);
            updateTimer = null;
        }
        if (syncTimer) {
            clearInterval(syncTimer);
            syncTimer = null;
        }
    }
}

function selectVehicle(id) {
    const currentSelectedCard = document.querySelector('.vehicle-card.selected');
    if (currentSelectedCard) currentSelectedCard.classList.remove('selected');
    selectedVehicleId = (selectedVehicleId === id) ? null : id;
    if (selectedVehicleId) {
        const newSelectedCard = document.getElementById(`vehicle-${selectedVehicleId}`);
        if (newSelectedCard) newSelectedCard.classList.add('selected');
    }
}

function populateSelects(formId) {
    const select = document.getElementById(formId);
    if (!select) return;
    let optionsHTML = '';
    // Excluir 'finalizado' del modal de cambio rápido de estado
    Object.entries(statuses).forEach(([key, value]) => {
        if (key !== 'finalizado') {
            optionsHTML += `<option value="${key}">${sanitizeInput(value)}</option>`;
        }
    });
    select.innerHTML = (select.id === 'filterEstado' ? '<option value="">Todos los Estados</option>' : '') + optionsHTML;
}

function openModal(id = null) {
    selectVehicle(null);
    const form = document.getElementById('vehicleForm');
    const modalTitle = document.getElementById('modalTitle');
    
    form.innerHTML = `
        <input type="hidden" id="vehicleId"><input type="hidden" id="fetchedArrivalTime">
        <div class="form-group" id="codigo-group">
            <label for="codigo">Código de Ingreso (Presiona Enter)</label>
            <div style="display:flex; gap:10px;"><input type="text" id="codigo" required style="text-transform: uppercase;" aria-label="Código de ingreso"><button type="button" class="modal-btn btn-save" onclick="fetchVehicleData()" aria-label="Buscar vehículo por código">Buscar</button></div>
            <div id="spinner" role="status" aria-live="polite">Buscando...</div>
        </div>
        <div class="form-group"><label for="plate">Placa</label><input type="text" id="plate" required aria-label="Placa del vehículo"></div>
        <div class="form-group"><label for="product">Materia Prima</label><input type="text" id="product" required aria-label="Materia prima"></div>
        <div class="form-group"><label for="supplier">Proveedor</label><input type="text" id="supplier" aria-label="Proveedor"></div>
        <div class="form-group"><label for="purchaseOrder">Orden de Compra</label><input type="text" id="purchaseOrder" aria-label="Orden de compra"></div>
        <div class="form-group"><label for="ticketNumber">Número de Tiquete</label><input type="text" id="ticketNumber" aria-label="Número de tiquete"></div>
        <div class="modal-actions">
            <button type="button" id="deleteBtn" class="modal-btn btn-delete" aria-label="Eliminar vehículo">Eliminar</button>
            <button type="button" class="modal-btn btn-cancel" onclick="closeModal('vehicleModal')" aria-label="Cancelar">Cancelar (Esc)</button>
            <button type="submit" class="modal-btn btn-save" aria-label="Guardar vehículo">Guardar (Ctrl+Enter)</button>
        </div>
    `;
    
    if (id) {
        const vehicle = vehicles.find(v => v.id === Number(id));
        modalTitle.textContent = 'Editar Vehículo';
        document.getElementById('codigo-group').style.display = 'none';
        document.getElementById('vehicleId').value = vehicle.id;
        document.getElementById('plate').value = vehicle.plate;
        document.getElementById('product').value = vehicle.product;
        document.getElementById('supplier').value = vehicle.supplier;
        document.getElementById('purchaseOrder').value = vehicle.purchaseOrder || '';
        document.getElementById('ticketNumber').value = vehicle.ticketNumber || '';
        document.getElementById('deleteBtn').style.display = 'block';
        document.getElementById('deleteBtn').onclick = () => deleteVehicle(Number(id));
    } else {
        modalTitle.textContent = 'Agregar por Código';
        document.getElementById('deleteBtn').style.display = 'none';
        const codigoInput = document.getElementById('codigo');
        codigoInput.addEventListener('keydown', function(event) {
            if (event.key === 'Enter') {
                event.preventDefault();
                fetchVehicleData();
            }
        });
    }
    document.getElementById('vehicleModal').style.display = 'flex';
    document.addEventListener('keydown', modalKeydownHandler);
    requestAnimationFrame(() => document.getElementById(id ? 'plate' : 'codigo').focus());
}

function openCommentsModal(vehicleId) {
    vehicleToUpdateId = Number(vehicleId);
    const vehicle = vehicles.find(v => v.id === Number(vehicleId));
    if (!vehicle) {
        console.error(`Vehículo con ID ${vehicleId} no encontrado para abrir modal de comentarios.`);
        alert('Error: Vehículo no encontrado.');
        return;
    }
    console.log(`Abriendo modal de comentarios para vehículo ${vehicle.plate} (ID: ${vehicleId})`);
    const form = document.getElementById('commentsForm');
    let commentsHTML = '<div class="comment-list">';
    if (vehicle.comments && vehicle.comments.length > 0) {
        vehicle.comments.forEach(comment => {
            const timestamp = new Date(comment.timestamp).toLocaleString('es-CO', { 
                timeZone: 'America/Bogota',
                day: '2-digit',
                month: '2-digit',
                year: 'numeric',
                hour: '2-digit',
                minute: '2-digit'
            });
            commentsHTML += `
                <div class="comment-item">
                    <div class="comment-timestamp">${sanitizeInput(timestamp)}</div>
                    <div>${sanitizeInput(comment.text)}</div>
                </div>`;
        });
    } else {
        commentsHTML += '<div class="comment-item">No hay comentarios.</div>';
    }
    commentsHTML += '</div>';
    form.innerHTML = `
        ${commentsHTML}
        <div class="form-group">
            <label for="newComment">Agregar Comentario</label>
            <textarea id="newComment" aria-label="Nuevo comentario"></textarea>
        </div>
        <div class="modal-actions">
            <button type="button" class="modal-btn btn-cancel" onclick="closeModal('commentsModal')" aria-label="Cerrar">Cerrar (Esc)</button>
            <button type="submit" class="modal-btn btn-save" aria-label="Agregar comentario">Agregar (Ctrl+Enter)</button>
        </div>`;
    document.getElementById('commentsModalTitle').textContent = `Comentarios para ${sanitizeInput(vehicle.plate)}`;
    document.getElementById('commentsModal').style.display = 'flex';
    document.addEventListener('keydown', modalKeydownHandler);
    requestAnimationFrame(() => document.getElementById('newComment').focus());
}

async function fetchVehicleData() {
    const codigo = sanitizeInput(document.getElementById('codigo').value.trim());
    if (!codigo) {
        alert('Por favor, ingrese un código.');
        return;
    }
    const existingVehicle = vehicles.find(v => v.codigo && v.codigo.toUpperCase() === codigo.toUpperCase());
    if (existingVehicle) {
        alert(`Error: El vehículo con código ${codigo} ya fue registrado (Placa: ${existingVehicle.plate}).`);
        return;
    }
    const spinner = document.getElementById('spinner');
    spinner.style.display = 'block';
    try {
        const response = await fetch(`${SCRIPT_URL}?codigo=${encodeURIComponent(codigo)}`);
        if (!response.ok) throw new Error(`Error de red: ${response.status}`);
        const result = await response.json();
        if (result.success) {
            const data = result.data;
            console.log(`fetchVehicleData: Datos recibidos: ${JSON.stringify(data)}`);
            document.getElementById('plate').value = sanitizeInput(data.placa || '');
            document.getElementById('product').value = sanitizeInput(data.producto || '');
            document.getElementById('supplier').value = sanitizeInput(data.proveedor || '');
            document.getElementById('purchaseOrder').value = sanitizeInput(data.ordenDeCompra || '');
            document.getElementById('ticketNumber').value = sanitizeInput(data.tiquete || '');
            if (data.fechaRegistro) {
                const parsedDate = parseCustomDate(data.fechaRegistro);
                console.log(`fetchVehicleData: Fecha recibida: ${data.fechaRegistro}, parseada: ${parsedDate}`);
                document.getElementById('fetchedArrivalTime').value = parsedDate.toISOString();
            } else {
                console.log(`fetchVehicleData: No se proporcionó fechaRegistro, usando hora actual`);
                document.getElementById('fetchedArrivalTime').value = '';
            }
            const estado = data.estado ? Object.keys(statuses).find(key => 
                statuses[key].toLowerCase() === data.estado.toLowerCase()
            ) || 'parqueadero' : 'parqueadero';
            document.getElementById('vehicleForm').dataset.estado = estado;
            document.getElementById('vehicleForm').dataset.unloadingData = JSON.stringify({
                tanque: sanitizeInput(data.tanque || ''),
                cantidadAnunciada: sanitizeInput(data.cant_anunciada || ''),
                cantidadRecibida: sanitizeInput(data.cant_recibida || ''),
                turno: sanitizeInput(data.turno || ''),
                humedad: sanitizeInput(data.humedad || ''),
                impurezas: sanitizeInput(data.impurezas || ''),
                consecutivo: sanitizeInput(data.consecutivo || '')
            });

            // Validar y enviar automáticamente si los campos obligatorios están completos
            const plate = sanitizeInput(document.getElementById('plate').value.trim().toUpperCase());
            const product = sanitizeInput(document.getElementById('product').value.trim().toUpperCase());
            if (plate && product && !vehicles.some(v => v.plate.toUpperCase() === plate)) {
                console.log(`fetchVehicleData: Campos obligatorios completos, enviando formulario automáticamente para placa: ${plate}`);
                const submitEvent = new Event('submit', { cancelable: true });
                document.getElementById('vehicleForm').dispatchEvent(submitEvent);
            } else {
                if (!plate || !product) {
                    alert('Por favor, asegúrate de que los campos Placa y Materia Prima estén completos.');
                    console.error('Faltan campos obligatorios después de fetch:', { plate, product });
                } else {
                    alert(`Error: La placa ${plate} ya está registrada.`);
                    console.error(`Placa duplicada detectada después de fetch: ${plate}`);
                }
            }
        } else {
            alert(`Error: ${sanitizeInput(result.error || 'No se encontraron datos para el código proporcionado.')}`);
        }
    } catch (error) {
        alert('Error de conexión. Verifique la URL del script, su conexión a internet o el formato de la fecha en la hoja de cálculo.');
        console.error('Error fetching vehicle data:', error);
    } finally {
        spinner.style.display = 'none';
    }
}

function openStatusModal() {
    if (!selectedVehicleId) {
        alert('Por favor, seleccione un vehículo primero haciendo clic en su tarjeta.');
        return;
    }
    const vehicle = vehicles.find(v => v.id === Number(selectedVehicleId));
    const form = document.getElementById('statusForm');
    form.innerHTML = `
        <div class="form-group">
            <label for="quickStatus">Nuevo Estado para <span style="font-weight:bold;">${sanitizeInput(vehicle.plate)}</span></label>
            <select id="quickStatus" required aria-label="Seleccionar nuevo estado"></select>
        </div>
        <div class="modal-actions">
            <button type="button" class="modal-btn btn-cancel" onclick="closeModal('statusModal')" aria-label="Cancelar">Cancelar (Esc)</button>
            <button type="submit" class="modal-btn btn-save" aria-label="Actualizar estado">Actualizar (Ctrl+Enter)</button>
        </div>`;
    populateSelects('quickStatus');
    document.getElementById('quickStatus').value = vehicle.status;
    document.getElementById('statusModal').style.display = 'flex';
    document.addEventListener('keydown', modalKeydownHandler);
    requestAnimationFrame(() => document.getElementById('quickStatus').focus());
}

function openUnloadingModal(vehicleId) {
    vehicleToUpdateId = Number(vehicleId);
    const vehicle = vehicles.find(v => v.id === Number(vehicleId));
    if (!vehicle) {
        console.error(`Vehículo con ID ${vehicleId} no encontrado para abrir modal de descargue.`);
        alert('Error: Vehículo no encontrado.');
        return;
    }
    console.log(`Abriendo modal de descargue para vehículo ${vehicle.plate} (ID: ${vehicleId})`);
    const form = document.getElementById('unloadingForm');
    form.innerHTML = `
        <div class="form-group"><label for="tanque">Referencia del Tanque</label><input type="text" id="tanque" value="${sanitizeInput(vehicle.tanque || '')}" required aria-label="Referencia del tanque"></div>
        <div class="form-group"><label for="cantidadAnunciada">Cantidad Anunciada</label><input type="number" id="cantidadAnunciada" value="${sanitizeInput(vehicle.cantidadAnunciada || '')}" aria-label="Cantidad anunciada"></div>
        <div class="form-group"><label for="cantidadRecibida">Cantidad Recibida</label><input type="number" id="cantidadRecibida" value="${sanitizeInput(vehicle.cantidadRecibida || '')}" aria-label="Cantidad recibida"></div>
        <div class="form-group"><label for="turno"># de Turno</label><input type="text" id="turno" value="${sanitizeInput(vehicle.turno || '')}" aria-label="Número de turno"></div>
        <div class="form-group"><label for="humedad">% Humedad</label><input type="number" step="0.01" id="humedad" value="${sanitizeInput(vehicle.humedad || '')}" aria-label="Porcentaje de humedad"></div>
        <div class="form-group"><label for="impurezas">% Impurezas</label><input type="number" step="0.01" id="impurezas" value="${sanitizeInput(vehicle.impurezas || '')}" aria-label="Porcentaje de impurezas"></div>
        <div class="form-group"><label for="consecutivo"># Consecutivo</label><input type="text" id="consecutivo" value="${sanitizeInput(vehicle.consecutivo || '')}" aria-label="Número consecutivo"></div>
        <div class="modal-actions">
            <button type="button" class="modal-btn btn-cancel" onclick="closeModal('unloadingModal')" aria-label="Cancelar">Cancelar (Esc)</button>
            <button type="submit" class="modal-btn btn-save" aria-label="Guardar datos de descargue">Guardar (Ctrl+Enter)</button>
        </div>
    `;
    document.getElementById('unloadingModal').style.display = 'flex';
    document.addEventListener('keydown', modalKeydownHandler);
    requestAnimationFrame(() => document.getElementById('tanque').focus());
}

function closeModal(modalId) {
    document.getElementById(modalId).style.display = 'none';
    document.removeEventListener('keydown', modalKeydownHandler);
}

function modalKeydownHandler(event) {
    if (event.key === 'Escape') {
        const activeModal = document.querySelector('.modal-overlay[style*="display: flex"]');
        if (activeModal) closeModal(activeModal.id);
        event.preventDefault();
    }
    if (event.ctrlKey && event.key === 'Enter') {
        event.preventDefault();
        const activeModal = document.querySelector('.modal-overlay[style*="display: flex"]');
        if (activeModal) {
            const form = document.querySelector(`#${activeModal.id} form`);
            if (form) {
                console.log(`Ctrl+Enter detectado en modal ${activeModal.id}, disparando submit`);
                const submitEvent = new Event('submit', { cancelable: true });
                form.dispatchEvent(submitEvent);
            } else {
                console.error(`No se encontró formulario en modal ${activeModal.id}`);
            }
        }
    }
}

function handleFormSubmit(event) {
    event.preventDefault();
    console.log('handleFormSubmit ejecutado');
    const vehicleId = document.getElementById('vehicleId').value;
    const plate = sanitizeInput(document.getElementById('plate').value.trim().toUpperCase());
    const product = sanitizeInput(document.getElementById('product').value.trim().toUpperCase());
    const supplier = sanitizeInput(document.getElementById('supplier').value.trim().toUpperCase());
    const purchaseOrder = sanitizeInput(document.getElementById('purchaseOrder').value.trim().toUpperCase());
    const ticketNumber = sanitizeInput(document.getElementById('ticketNumber').value.trim().toUpperCase());
    const statusToUse = vehicleId ? vehicles.find(v => v.id === Number(vehicleId))?.status : 
        document.getElementById('vehicleForm').dataset.estado || 'parqueadero';
    const unloadingData = document.getElementById('vehicleForm').dataset.unloadingData ? 
        JSON.parse(document.getElementById('vehicleForm').dataset.unloadingData) : null;

    if (!plate || !product) {
        alert('Por favor, completa los campos obligatorios: Placa y Materia Prima.');
        console.error('Faltan campos obligatorios:', { plate, product });
        return;
    }

    if (!vehicleId && vehicles.some(v => v.plate.toUpperCase() === plate)) {
        alert(`Error: La placa ${plate} ya está registrada.`);
        console.error(`Placa duplicada detectada: ${plate}`);
        return;
    }

    console.log(`Guardando vehículo: ID=${vehicleId || 'nuevo'}, Placa=${plate}, Estado=${statusToUse}`);
    updateVehicleData(vehicleId || null, statusToUse, false, unloadingData, {
        plate,
        product,
        supplier,
        purchaseOrder,
        ticketNumber
    });

    if (vehicleId) {
        console.log('Cerrando modal después de editar vehículo');
        closeModal('vehicleModal');
    } else {
        console.log('Limpiando formulario después de agregar vehículo');
        const form = document.getElementById('vehicleForm');
        form.reset();
        delete form.dataset.estado;
        delete form.dataset.unloadingData;
        document.getElementById('codigo').focus();
        alert(`Vehículo con placa ${plate} registrado exitosamente.`);
    }
}

function handleUnloadingSubmit(event) {
    event.preventDefault();
    console.log(`handleUnloadingSubmit ejecutado con vehicleToUpdateId: ${vehicleToUpdateId}`);
    const tanque = document.getElementById('tanque').value.trim();
    const cantidadAnunciada = document.getElementById('cantidadAnunciada').value.trim();
    const cantidadRecibida = document.getElementById('cantidadRecibida').value.trim();
    const humedad = document.getElementById('humedad').value.trim();
    const impurezas = document.getElementById('impurezas').value.trim();

    if (!tanque) {
        alert('Por favor, completa el campo obligatorio: Referencia del Tanque.');
        console.error('Falta campo obligatorio en descargue:', { tanque });
        return;
    }

    // Validar que los campos numéricos, si están presentes, sean válidos
    if (cantidadAnunciada && (isNaN(parseFloat(cantidadAnunciada)) || parseFloat(cantidadAnunciada) < 0)) {
        alert('La Cantidad Anunciada debe ser un número válido y no negativo.');
        console.error('Cantidad Anunciada inválida:', { cantidadAnunciada });
        return;
    }
    if (cantidadRecibida && (isNaN(parseFloat(cantidadRecibida)) || parseFloat(cantidadRecibida) < 0)) {
        alert('La Cantidad Recibida debe ser un número válido y no negativo.');
        console.error('Cantidad Recibida inválida:', { cantidadRecibida });
        return;
    }
    if (humedad && (isNaN(parseFloat(humedad)) || parseFloat(humedad) < 0)) {
        alert('El % de Humedad debe ser un número válido y no negativo.');
        console.error('Humedad inválida:', { humedad });
        return;
    }
    if (impurezas && (isNaN(parseFloat(impurezas)) || parseFloat(impurezas) < 0)) {
        alert('El % de Impurezas debe ser un número válido y no negativo.');
        console.error('Impurezas inválida:', { impurezas });
        return;
    }

    const unloadingData = {
        tanque: sanitizeInput(tanque.toUpperCase()),
        cantidadAnunciada: sanitizeInput(cantidadAnunciada),
        cantidadRecibida: sanitizeInput(cantidadRecibida),
        turno: sanitizeInput(document.getElementById('turno').value.toUpperCase()),
        humedad: sanitizeInput(humedad),
        impurezas: sanitizeInput(impurezas),
        consecutivo: sanitizeInput(document.getElementById('consecutivo').value.toUpperCase())
    };
    console.log('Datos de descargue:', unloadingData);
    if (!vehicleToUpdateId || isNaN(vehicleToUpdateId)) {
        console.error(`vehicleToUpdateId inválido: ${vehicleToUpdateId}`);
        alert('Error: No se pudo identificar el vehículo. Intenta de nuevo.');
        return;
    }
    const vehicle = vehicles.find(v => v.id === Number(vehicleToUpdateId));
    if (!vehicle) {
        console.error(`Vehículo con ID ${vehicleToUpdateId} no encontrado.`);
        alert('Error: Vehículo no encontrado. Por favor, limpia el almacenamiento local y recarga la página.');
        return;
    }
    updateVehicleData(Number(vehicleToUpdateId), 'descargando', true, unloadingData);
    alert('Datos de descargue guardados correctamente.');
    closeModal('unloadingModal');
}

function handleStatusUpdate(event) {
    event.preventDefault();
    console.log('handleStatusUpdate ejecutado');
    const newStatus = document.getElementById('quickStatus').value;
    // Evitar cambio a 'finalizado' desde el modal de cambio rápido
    if (newStatus === 'finalizado') {
        alert('No se puede cambiar al estado "Finalizado" desde este modal. Usa el botón "Finalizar" en la tarjeta.');
        return;
    }
    updateVehicleData(Number(selectedVehicleId), newStatus, true);
    closeModal('statusModal');
}

function handleCommentsSubmit(event) {
    event.preventDefault();
    console.log(`handleCommentsSubmit ejecutado con vehicleToUpdateId: ${vehicleToUpdateId}`);
    const newComment = sanitizeInput(document.getElementById('newComment').value.trim());
    if (!newComment) {
        alert('Por favor, ingrese un comentario.');
        console.error('Falta comentario:', { newComment });
        return;
    }
    const vehicle = vehicles.find(v => v.id === Number(vehicleToUpdateId));
    if (!vehicle) {
        console.error(`Vehículo con ID ${vehicleToUpdateId} no encontrado.`);
        alert('Error: Vehículo no encontrado.');
        return;
    }
    if (!vehicle.comments) vehicle.comments = [];
    vehicle.comments.push({
        text: newComment,
        timestamp: createUTC5Date()
    });
    console.log(`Comentario añadido para vehículo ${vehicle.plate}: ${newComment}`);
    saveData();
    closeModal('commentsModal');
    render();
}

function parseCustomDate(dateString) {
    if (!dateString || typeof dateString !== 'string') {
        console.warn(`parseCustomDate: Fecha inválida, usando hora actual en UTC-5: ${dateString}`);
        return createUTC5Date();
    }
    console.log(`parseCustomDate: Procesando fecha: ${dateString}`);
    const isoParts = dateString.match(/(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})/);
    if (isoParts) {
        const utcDate = new Date(Date.UTC(isoParts[1], isoParts[2] - 1, isoParts[3], isoParts[4], isoParts[5], isoParts[6]));
        const utc5String = utcDate.toLocaleString('en-US', { timeZone: 'America/Bogota' });
        console.log(`parseCustomDate: ISO parseado, UTC-5: ${utc5String}`);
        return new Date(utc5String);
    }
    const parsedDate = new Date(dateString);
    if (!isNaN(parsedDate)) {
        const utc5String = parsedDate.toLocaleString('en-US', { timeZone: 'America/Bogota' });
        console.log(`parseCustomDate: Fecha genérica parseada, UTC-5: ${utc5String}`);
        return new Date(utc5String);
    }
    console.warn(`parseCustomDate: No se pudo parsear la fecha, usando hora actual en UTC-5: ${dateString}`);
    return createUTC5Date();
}

function updateVehicleData(id, newStatus, isQuickUpdate, unloadingData = null, formData = null) {
    let vehicle;
    if (id) {
        vehicle = vehicles.find(v => v.id === Number(id));
    } else {
        const fetchedTime = document.getElementById('fetchedArrivalTime').value;
        const arrival = fetchedTime ? parseCustomDate(fetchedTime) : createUTC5Date();
        console.log(`updateVehicleData: Nueva llegada: ${arrival}`);
        vehicle = { 
            id: Date.now(), 
            arrivalTime: arrival, 
            timestamps: {}, 
            tanque: '', 
            cantidadAnunciada: '', 
            cantidadRecibida: '', 
            turno: '', 
            humedad: '', 
            impurezas: '', 
            consecutivo: '',
            comments: []
        };
        vehicles.push(vehicle);
    }

    const currentStatus = vehicle.status;

    if (!isQuickUpdate && formData) {
        if (!id) { vehicle.codigo = sanitizeInput(document.getElementById('codigo').value.toUpperCase()); }
        vehicle.plate = formData.plate;
        vehicle.product = formData.product;
        vehicle.supplier = formData.supplier;
        vehicle.purchaseOrder = formData.purchaseOrder;
        vehicle.ticketNumber = formData.ticketNumber;
    }

    if (unloadingData) {
        Object.assign(vehicle, unloadingData);
    }

    if (currentStatus !== newStatus || !id) {
        vehicle.status = newStatus;
        vehicle.lastUpdateTime = createUTC5Date();
        if (!vehicle.timestamps[newStatus]) {
            vehicle.timestamps[newStatus] = createUTC5Date();
            console.log(`updateVehicleData: Actualizado timestamp para ${newStatus}: ${vehicle.timestamps[newStatus]}`);
        }
        if (newStatus === 'parqueadero' && !id) { 
            vehicle.timestamps.parqueadero = vehicle.arrivalTime; 
            console.log(`updateVehicleData: Timestamp parqueadero asignado: ${vehicle.timestamps.parqueadero}`);
        }
        if (newStatus !== 'descargando' && currentStatus === 'descargando' && !unloadingData) {
            vehicle.tanque = '';
            vehicle.cantidadAnunciada = '';
            vehicle.cantidadRecibida = '';
            vehicle.turno = '';
            vehicle.humedad = '';
            vehicle.impurezas = '';
            vehicle.consecutivo = '';
        }
    }
    saveData();
    render();
}

function deleteVehicle(id) {
    if (confirm('¿Estás seguro de eliminar este vehículo?')) {
        vehicles = vehicles.filter(v => v.id !== Number(id));
        closeModal(document.querySelector('.modal-overlay[style*="display: flex"]').id);
        saveData();
        render();
    }
}

function saveData() {
    try {
        localStorage.setItem('logisticsDataV17_8_19', JSON.stringify(vehicles));
        console.log('Datos guardados en localStorage');
    } catch (e) {
        alert('Error al guardar datos: el almacenamiento local está lleno o deshabilitado.');
        console.error('Error saving to localStorage:', e);
    }
}

function loadData() {
    try {
        const savedData = localStorage.getItem('logisticsDataV17_8_19');
        if (savedData) {
            vehicles = JSON.parse(savedData);
            vehicles.forEach(v => {
                if (v.arrivalTime) {
                    v.arrivalTime = new Date(v.arrivalTime);
                }
                if (v.lastUpdateTime) {
                    v.lastUpdateTime = new Date(v.lastUpdateTime);
                }
                Object.keys(v.timestamps).forEach(key => {
                    if (v.timestamps[key]) {
                        v.timestamps[key] = new Date(v.timestamps[key]);
                    }
                });
                if (v.comments) {
                    v.comments.forEach(c => {
                        if (c.timestamp) {
                            c.timestamp = new Date(c.timestamp);
                        }
                    });
                }
            });
            console.log('Datos cargados desde localStorage:', vehicles.length, 'vehículos');
        }
    } catch (e) {
        console.error('Error cargando datos desde localStorage:', e);
    }
}

document.addEventListener('DOMContentLoaded', () => {
    loadData();
    render();
    populateSelects('filterEstado');
});