// Estado global da aplicação
let casesData = [];
let filteredData = [];
let charts = {};

const KNOWN_BRANDS = ['fiat', 'jeep', 'ram', 'peugeot', 'pegeout', 'citroen'];

// Inicialização
document.addEventListener('DOMContentLoaded', () => {
    lucide.createIcons();
    initUploaders();
    loadData();
});

// Persistência de Dados
async function saveData() {
    try {
        localStorage.setItem('caseAnalyzerData', JSON.stringify(casesData));
    } catch (e) {
        console.error('Erro ao salvar no localStorage: ', e);
    }
    
    // Tenta salvar via API (físico) se o executável abriu com o servidor local
    try {
        if (window.location.protocol === 'http:') {
            await fetch('/api/data', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify(casesData)
            });
        }
    } catch (e) {
        console.error('API backend offline', e);
    }
}

async function loadData() {
    let dataLoaded = false;
    try {
        if (window.location.protocol === 'http:') {
            const res = await fetch('/api/data');
            if (res.ok) {
                const parsed = await res.json();
                if (parsed && parsed.length > 0) {
                    processLoadedData(parsed);
                    dataLoaded = true;
                }
            }
        }
    } catch (e) {
        console.error('Backend offline, caindo para localStorage');
    }

    if (!dataLoaded) {
        const saved = localStorage.getItem('caseAnalyzerData');
        if (saved) {
            try {
                const parsed = JSON.parse(saved);
                processLoadedData(parsed);
            } catch (e) {
                console.error('Erro ao carregar localStorage: ', e);
            }
        }
    }
}

function processLoadedData(parsed) {
    casesData = parsed.map(c => {
        if (c.status && c.status.toLowerCase() === 'pré-fechado') c.status = 'Fechado';
        if (c.brand && c.brand.toLowerCase() === 'ram') c.brand = 'Jeep';
        if (c.openDate) c.openDate = new Date(c.openDate);
        if (c.closeDate) c.closeDate = new Date(c.closeDate);
        return c;
    });
    filteredData = [...casesData];
    applyFilters();
}

// Navegação entre abas
function switchTab(tabId) {
    // Atualizar links do menu
    document.querySelectorAll('.sidebar nav a').forEach(a => {
        a.classList.remove('active');
    });
    event.currentTarget.classList.add('active');

    // Atualizar views
    document.querySelectorAll('.view').forEach(view => {
        view.classList.remove('active');
    });
    document.getElementById(`view-${tabId}`).classList.add('active');

    // Atualizar título
    const titles = {
        'dashboard': 'Dashboard',
        'upload': 'Importar Dados',
        'table': 'Tabela de Casos'
    };
    document.getElementById('page-title').innerText = titles[tabId];

    if (tabId === 'dashboard') {
        updateDashboard();
    } else if (tabId === 'table') {
        updateCategoryFilterOptions();
        renderTable();
    }
}

function updateCategoryFilterOptions() {
    const msCat = document.querySelector('#ms-category .ms-options');
    if (msCat) {
        const checkedCats = getMSValues('ms-category');
        const cats = new Set(casesData.map(c => c.category));
        let html = '';
        Array.from(cats).sort().forEach(cat => {
            if (cat) {
                const isChecked = checkedCats.includes(cat) ? 'checked' : '';
                html += `<label><input type="checkbox" value="${cat}" onchange="onTableFilter()" ${isChecked}> ${cat}</label>`;
            }
        });
        msCat.innerHTML = html;
        updateMSHeader('ms-category');
    }

    const msClient = document.querySelector('#ms-client .ms-options');
    if (msClient) {
        const checkedClients = getMSValues('ms-client');
        const clients = new Set(casesData.map(c => c.client));
        let html = '';
        Array.from(clients).sort().forEach(cli => {
            if (cli) {
                const isChecked = checkedClients.includes(cli) ? 'checked' : '';
                html += `<label><input type="checkbox" value="${cli}" onchange="onTableFilter()" ${isChecked}> ${cli}</label>`;
            }
        });
        msClient.innerHTML = html;
        updateMSHeader('ms-client');
    }
}

// Lógica de Multi-Select
function toggleMS(id) {
    document.querySelectorAll('.ms-options').forEach(el => {
        if (el.parentElement.id !== id) el.classList.remove('open');
    });
    const options = document.querySelector(`#${id} .ms-options`);
    if (options) options.classList.toggle('open');
}

document.addEventListener('click', (e) => {
    if (!e.target.closest('.multi-select')) {
        document.querySelectorAll('.ms-options').forEach(el => el.classList.remove('open'));
    }
});

function getMSValues(id) {
    const checkboxes = document.querySelectorAll(`#${id} .ms-options input:checked`);
    return Array.from(checkboxes).map(cb => cb.value);
}

function updateMSHeader(id) {
    const vals = getMSValues(id);
    const header = document.querySelector(`#${id} .ms-header`);
    if (!header) return;
    
    if (vals.length === 0) {
        header.innerText = 'Todas ▼';
    } else if (vals.length === 1) {
        header.innerText = vals[0] + ' ▼';
    } else {
        header.innerText = vals.length + ' selec. ▼';
    }
}

// Configuração do Upload de Arquivos
function initUploaders() {
    const fileInput = document.getElementById('file-input');
    
    fileInput.addEventListener('change', (e) => {
        const file = e.target.files[0];
        if (!file) return;

        const reader = new FileReader();
        reader.onload = (evt) => {
            const data = evt.target.result;
            // Usando SheetJS para ler o Excel ou CSV
            const workbook = XLSX.read(data, { type: 'binary' });
            const firstSheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[firstSheetName];
            const json = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
            
            parseExcelData(json);
        };
        reader.readAsBinaryString(file);
    });
}

function detectStore(clientStr) {
    if (!clientStr) return "Outra";
    const lower = clientStr.toLowerCase();
    if (lower.includes('americana')) return 'Americana';
    if (lower.includes('sumare') || lower.includes('sumaré')) return 'Sumare';
    if (lower.includes('valinhos')) return 'Valinhos';
    return "Outra";
}

function detectBrand(brandStr) {
    if (!brandStr) return "Outra";
    const lower = brandStr.toLowerCase();
    if (lower.includes('fiat')) return 'Fiat';
    if (lower.includes('jeep') || lower.includes('ram')) return 'Jeep';
    if (lower.includes('peugeot') || lower.includes('pegeout')) return 'Peugeot';
    if (lower.includes('citroen')) return 'Citroen';
    return "Outra";
}

// Extração Inteligente de Linha (Horizontal)
function extractCaseFromRow(row, forcedStore) {
    if (!row || row.length < 3) return null;
    
    let brandStr, storeStr, idStr, statusStr, openDateStr, closeDateStr, categoryStr, clientStr;
    
    // Verifica se a linha está no formato novo (ID na coluna 3) ou antigo
    const isNewFormat = /^\d{6,}/.test(String(row[2]).trim()) && !/^\d{6,}/.test(String(row[1]).trim());
    
    if (isNewFormat) {
        brandStr = row[0];
        storeStr = row[1];
        idStr = row[2];
        statusStr = row[3];
        openDateStr = row[4];
        closeDateStr = row[5];
        categoryStr = row[6];
        clientStr = row[7];
    } else {
        brandStr = row[0];
        idStr = String(row[1] || row[0]);
        statusStr = row[2];
        openDateStr = row[3];
        closeDateStr = row[4] && String(row[4]).includes('/') ? row[4] : null;
        let offset = closeDateStr ? 5 : 4;
        categoryStr = row[offset];
        clientStr = row[row.length - 2] || row[row.length - 1]; 
        storeStr = clientStr;
    }
    
    idStr = String(idStr).trim();
    if (!idStr || idStr === 'undefined' || !/^\d{5,}/.test(idStr)) return null;

    let st = statusStr ? String(statusStr).trim() : 'Aberto';
    if (st.toLowerCase() === 'pré-fechado') st = 'Fechado';

    return {
        id: idStr,
        brand: detectBrand(brandStr),
        store: forcedStore === 'auto' ? detectStore(storeStr) : forcedStore,
        status: st,
        openDate: parseDateString(openDateStr),
        closeDate: closeDateStr && String(closeDateStr).trim() !== '' ? parseDateString(closeDateStr) : null,
        category: categoryStr || 'Sem Categoria',
        client: clientStr || 'Não Informado'
    };
}

// Processar Dados do Excel
function parseExcelData(rows) {
    if (rows.length < 2) return; // Precisa ter pelo menos cabeçalho e 1 linha
    
    const parsedBatch = [];
    const forcedStore = document.getElementById('upload-store-select') ? document.getElementById('upload-store-select').value : 'auto';

    // Pula o cabeçalho
    for (let i = 1; i < rows.length; i++) {
        const parsed = extractCaseFromRow(rows[i], forcedStore);
        if (parsed) parsedBatch.push(parsed);
    }

    mergeNewData(parsedBatch);
}

// Processar Texto Bruto
function parseRawText() {
    const text = document.getElementById('raw-text-input').value;
    const lines = text.split('\n').map(l => l.trim()).filter(l => l);
    
    const parsedBatch = [];
    let currentCase = [];
    const forcedStore = document.getElementById('upload-store-select') ? document.getElementById('upload-store-select').value : 'auto';
    
    for (let i = 0; i < lines.length; i++) {
        // Se a linha tiver tabulação, significa que foi copiada direto de uma tabela (ex: Excel) horizontal
        if (lines[i].includes('\t')) {
            const row = lines[i].split('\t');
            const parsed = extractCaseFromRow(row, forcedStore);
            if (parsed) parsedBatch.push(parsed);
            continue;
        }

        const isBrandLine = KNOWN_BRANDS.some(b => lines[i].toLowerCase() === b);
        
        if (isBrandLine && currentCase.length > 0) {
            const parsed = processCaseRecord(currentCase, forcedStore);
            if (parsed && parsed.id && parsed.id !== 'N/A') parsedBatch.push(parsed);
            currentCase = [];
        }
        currentCase.push(lines[i]);
    }
    if (currentCase.length > 0 && !currentCase[0].includes('\t')) {
        const parsed = processCaseRecord(currentCase, forcedStore);
        if (parsed && parsed.id && parsed.id !== 'N/A') parsedBatch.push(parsed);
    }

    document.getElementById('raw-text-input').value = '';
    mergeNewData(parsedBatch);
}

function mergeNewData(parsedBatch) {
    const newCases = [];
    const duplicateCases = [];

    parsedBatch.forEach(item => {
        // Evita duplicatas idênticas no mesmo arquivo
        if (newCases.some(c => c.id === item.id) || duplicateCases.some(c => c.id === item.id)) {
            return;
        }

        const existsInDB = casesData.some(c => c.id === item.id);
        if (existsInDB) {
            duplicateCases.push(item);
        } else {
            newCases.push(item);
        }
    });

    if (duplicateCases.length > 0) {
        const msg = `Foram encontrados ${duplicateCases.length} protocolos repetidos nos seus dados.\n\nDeseja excluir (ignorar) esses casos repetidos?\n\n- Pressione [OK] para ignorá-los.\n- Pressione [Cancelar] para usar os novos dados para ATUALIZAR os casos antigos no sistema.`;
        
        if (!confirm(msg)) {
            // Cancelar = Atualizar antigos
            duplicateCases.forEach(dup => {
                casesData = casesData.filter(c => c.id !== dup.id);
                newCases.push(dup);
            });
        }
    }

    if (newCases.length === 0) {
        alert("Nenhum caso válido para importação ou atualização.");
        return;
    }

    casesData = [...casesData, ...newCases];
    filteredData = [...casesData];
    
    saveData();
    alert(`${newCases.length} casos inseridos/atualizados com sucesso!`);
    switchTab('dashboard');
}

function processCaseRecord(record, forcedStore = 'auto') {
    let st = record[2] ? String(record[2]).trim() : 'Desconhecido';
    if (st.toLowerCase() === 'pré-fechado') st = 'Fechado';
    
    const c = {
        id: record[1] || 'N/A',
        brand: detectBrand(record[0]),
        store: 'Outra',
        status: st,
        openDate: null,
        closeDate: null,
        category: 'Desconhecido',
        client: 'Desconhecido'
    };

    if (record[3]) c.openDate = parseDateString(record[3]);

    const dateRegex = /^\d{2}\/\d{2}\/\d{4}/;
    let offset = 4;
    
    if (record[4] && dateRegex.test(record[4])) {
        c.closeDate = parseDateString(record[4]);
        offset = 5;
    }

    if (record[offset]) c.category = record[offset];
    
    // Cliente geralmente é o penúltimo ou no final, pode ter o nome da loja nele
    if (record.length > offset + 2) {
        c.client = record[record.length - 2];
    } else {
        c.client = record[record.length - 1] || 'Desconhecido';
    }

    // Procura loja pelo array inteiro caso esteja misturada (ex: no nome do cliente)
    if (forcedStore === 'auto') {
        const fullText = record.join(' ').toLowerCase();
        if (fullText.includes('americana')) c.store = 'Americana';
        else if (fullText.includes('sumare') || fullText.includes('sumaré')) c.store = 'Sumare';
        else if (fullText.includes('valinhos')) c.store = 'Valinhos';
    } else {
        c.store = forcedStore;
    }

    return c;
}

// Formato brasileiro DD/MM/YYYY HH:MM
function parseDateString(dateStr) {
    if (!dateStr) return null;
    const parts = String(dateStr).split(' ');
    const dateParts = parts[0].split('/');
    if (dateParts.length !== 3) return null;
    
    const day = parseInt(dateParts[0]);
    const month = parseInt(dateParts[1]) - 1;
    const year = parseInt(dateParts[2]);
    
    let hours = 0, mins = 0;
    if (parts[1]) {
        const timeParts = parts[1].split(':');
        hours = parseInt(timeParts[0]);
        mins = parseInt(timeParts[1]);
    }
    
    return new Date(year, month, day, hours, mins);
}

// Filtros
function applyFilters() {
    const status = document.getElementById('filter-status').value;
    const dateStart = document.getElementById('filter-date-start').value;
    const dateEnd = document.getElementById('filter-date-end').value;
    const brand = document.getElementById('filter-brand').value;
    const store = document.getElementById('filter-store').value;

    filteredData = casesData.filter(c => {
        let matchStatus = true;
        if (status === 'Aberto') matchStatus = c.status === 'Aberto';
        else if (status === 'Fechado') matchStatus = c.status === 'Fechado';
        else if (status === 'Cancelado') matchStatus = c.status === 'Cancelado';

        let matchBrand = brand === 'all' || c.brand === brand;
        let matchStore = store === 'all' || c.store === store;
        
        let matchDate = true;
        if (dateStart && c.openDate) {
            const start = new Date(dateStart);
            if (c.openDate < start) matchDate = false;
        }
        if (dateEnd && c.openDate) {
            const end = new Date(dateEnd);
            end.setHours(23, 59, 59);
            if (c.openDate > end) matchDate = false;
        }

        return matchStatus && matchBrand && matchStore && matchDate;
    });

    updateDashboard();
    renderTable();
}

// Atualizar Dashboard
function updateDashboard() {
    // Métricas
    const total = filteredData.length;
    const closedCases = filteredData.filter(c => c.status === 'Fechado');
    const openCases = filteredData.filter(c => c.status === 'Aberto');

    let sumDiff = 0;
    let closedCountWithDates = 0;

    closedCases.forEach(c => {
        if (c.openDate && c.closeDate) {
            const diffMs = c.closeDate - c.openDate;
            sumDiff += diffMs;
            closedCountWithDates++;
        }
    });

    let avgTimeStr = "0 dias";
    if (closedCountWithDates > 0) {
        const avgMs = sumDiff / closedCountWithDates;
        const avgDays = avgMs / (1000 * 60 * 60 * 24);
        avgTimeStr = avgDays.toFixed(1) + " dias";
    }

    document.getElementById('metric-total').innerText = total;
    document.getElementById('metric-avg-time').innerText = avgTimeStr;
    document.getElementById('metric-closed').innerText = closedCases.length;
    document.getElementById('metric-open').innerText = openCases.length;

    // Gráficos
    renderCharts();
}

function renderCharts() {
    // Preparar dados Status e Marca/Loja
    const statusCounts = {};
    const brandStoreCounts = {};

    filteredData.forEach(c => {
        statusCounts[c.status] = (statusCounts[c.status] || 0) + 1;
        const bsLabel = `${c.brand} - ${c.store}`;
        brandStoreCounts[bsLabel] = (brandStoreCounts[bsLabel] || 0) + 1;
    });

    const ctxCategory = document.getElementById('categoryChart').getContext('2d');
    const ctxStatus = document.getElementById('statusChart').getContext('2d');

    Chart.defaults.color = '#94a3b8';
    Chart.defaults.font.family = "'Inter', sans-serif";

    if (charts.category) charts.category.destroy();
    if (charts.status) charts.status.destroy();

    const totalCasesForCharts = filteredData.length;
    const tooltipCallback = {
        label: function(context) {
            let label = context.label || '';
            let value = context.parsed.y !== undefined ? context.parsed.y : context.parsed;
            let percentage = totalCasesForCharts > 0 ? ((value / totalCasesForCharts) * 100).toFixed(1) : 0;
            return `${label}: ${value} casos (${percentage}%)`;
        }
    };

    charts.category = new Chart(ctxCategory, {
        type: 'bar',
        data: {
            labels: Object.keys(brandStoreCounts),
            datasets: [{
                label: 'Casos',
                data: Object.values(brandStoreCounts),
                backgroundColor: 'rgba(139, 92, 246, 0.7)',
                borderColor: '#8b5cf6',
                borderWidth: 1,
                borderRadius: 4
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: { 
                legend: { display: false },
                tooltip: { callbacks: tooltipCallback }
            }
        }
    });

    charts.status = new Chart(ctxStatus, {
        type: 'doughnut',
        data: {
            labels: Object.keys(statusCounts),
            datasets: [{
                data: Object.values(statusCounts),
                backgroundColor: [
                    '#f59e0b', // Aberto
                    '#10b981', // Fechado
                    '#3b82f6', // Pré-Fechado
                    '#ef4444'  // Cancelado
                ],
                borderWidth: 0
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            cutout: '70%',
            plugins: {
                legend: { position: 'bottom' },
                tooltip: { callbacks: tooltipCallback }
            }
        }
    });
}

let tableSearchQuery = '';

function onTableFilter(event) {
    if (event && event.target && event.target.id === 'table-search') {
        tableSearchQuery = event.target.value;
    }
    
    // Atualizar headers visuais
    updateMSHeader('ms-brand');
    updateMSHeader('ms-store');
    updateMSHeader('ms-status');
    updateMSHeader('ms-category');
    updateMSHeader('ms-client');

    renderTable();
}

function renderTable() {
    const tbody = document.querySelector('#cases-table tbody');
    tbody.innerHTML = '';

    const query = tableSearchQuery.toLowerCase();
    const dateStartStr = document.getElementById('table-date-start') ? document.getElementById('table-date-start').value : '';
    const dateEndStr = document.getElementById('table-date-end') ? document.getElementById('table-date-end').value : '';
    
    const brands = getMSValues('ms-brand');
    const stores = getMSValues('ms-store');
    const statuses = getMSValues('ms-status');
    const categories = getMSValues('ms-category');
    const clients = getMSValues('ms-client');

    const dataToRender = filteredData.filter(c => {
        if (brands.length > 0 && !brands.includes(c.brand)) return false;
        if (stores.length > 0 && !stores.includes(c.store)) return false;
        if (statuses.length > 0 && !statuses.includes(c.status)) return false;
        if (categories.length > 0 && !categories.includes(c.category)) return false;
        if (clients.length > 0 && !clients.includes(c.client)) return false;

        let matchDate = true;
        if (dateStartStr && c.openDate) {
            const start = new Date(dateStartStr);
            if (c.openDate < start) matchDate = false;
        }
        if (dateEndStr && c.openDate) {
            const end = new Date(dateEndStr);
            end.setHours(23, 59, 59);
            if (c.openDate > end) matchDate = false;
        }

        if (!matchDate) return false;

        if (!query) return true;
        const searchStr = `${c.id} ${c.status} ${c.brand} ${c.store} ${c.category} ${c.client}`.toLowerCase();
        return searchStr.includes(query);
    });

    dataToRender.forEach(c => {
        const tr = document.createElement('tr');
        
        const openStr = c.openDate ? c.openDate.toLocaleDateString('pt-BR') : '-';
        const closeStr = c.closeDate ? c.closeDate.toLocaleDateString('pt-BR') : '-';
        
        tr.innerHTML = `
            <td><span class="status-badge" style="background: rgba(139,92,246,0.2); color:#8b5cf6">${c.brand}</span></td>
            <td><span class="status-badge" style="background: rgba(59,130,246,0.2); color:#3b82f6">${c.store}</span></td>
            <td>${c.id}</td>
            <td><span class="status-badge status-${c.status.replace(/\s+/g, '-')}">${c.status}</span></td>
            <td>${openStr}</td>
            <td>${closeStr}</td>
            <td>${c.category}</td>
            <td>${c.client}</td>
            <td>
                <div style="display: flex; gap: 0.5rem;">
                    <button class="btn btn-outline" style="padding: 0.25rem; color: var(--accent-blue); border-color: transparent;" onclick="toggleStatus('${c.id}')" title="Mudar Status (Aberto/Fechado)">
                        <i data-lucide="refresh-cw" style="width: 16px; height: 16px;"></i>
                    </button>
                    <button class="btn btn-outline" style="padding: 0.25rem; color: var(--accent-red); border-color: transparent;" onclick="deleteCase('${c.id}')" title="Excluir">
                        <i data-lucide="trash-2" style="width: 16px; height: 16px;"></i>
                    </button>
                </div>
            </td>
        `;
        tbody.appendChild(tr);
    });
    
    // Recriar ícones nas novas linhas
    lucide.createIcons();
}

function deleteCase(id) {
    if (confirm("Tem certeza que deseja excluir o caso " + id + "?")) {
        casesData = casesData.filter(c => String(c.id) !== String(id));
        saveData();
        applyFilters();
    }
}

function toggleStatus(id) {
    const c = casesData.find(x => String(x.id) === String(id));
    if (!c) {
        alert("Erro: Caso não encontrado.");
        return;
    }
    
    if (c.status === 'Aberto') {
        c.status = 'Fechado';
        if (!c.closeDate) c.closeDate = new Date();
    } else {
        c.status = 'Aberto';
        c.closeDate = null;
    }
    
    saveData();
    applyFilters();
}

function downloadChart(canvasId, fileName) {
    const canvas = document.getElementById(canvasId);
    if (!canvas) return;
    
    // Fundo branco para gráficos (o Chart.js as vezes é transparente)
    const newCanvas = document.createElement('canvas');
    newCanvas.width = canvas.width;
    newCanvas.height = canvas.height;
    const ctx = newCanvas.getContext('2d');
    ctx.fillStyle = '#1e293b'; // Cor de fundo do card
    ctx.fillRect(0, 0, newCanvas.width, newCanvas.height);
    ctx.drawImage(canvas, 0, 0);

    const dataUrl = newCanvas.toDataURL('image/png');
    const a = document.createElement('a');
    a.href = dataUrl;
    a.download = fileName + '.png';
    a.click();
}

function exportTableToExcel() {
    const query = tableSearchQuery.toLowerCase();
    const dateStartStr = document.getElementById('table-date-start') ? document.getElementById('table-date-start').value : '';
    const dateEndStr = document.getElementById('table-date-end') ? document.getElementById('table-date-end').value : '';

    const brands = getMSValues('ms-brand');
    const stores = getMSValues('ms-store');
    const statuses = getMSValues('ms-status');
    const categories = getMSValues('ms-category');
    const clients = getMSValues('ms-client');

    const dataToExport = filteredData.filter(c => {
        if (brands.length > 0 && !brands.includes(c.brand)) return false;
        if (stores.length > 0 && !stores.includes(c.store)) return false;
        if (statuses.length > 0 && !statuses.includes(c.status)) return false;
        if (categories.length > 0 && !categories.includes(c.category)) return false;
        if (clients.length > 0 && !clients.includes(c.client)) return false;

        let matchDate = true;
        if (dateStartStr && c.openDate) {
            const start = new Date(dateStartStr);
            if (c.openDate < start) matchDate = false;
        }
        if (dateEndStr && c.openDate) {
            const end = new Date(dateEndStr);
            end.setHours(23, 59, 59);
            if (c.openDate > end) matchDate = false;
        }
        if (!matchDate) return false;
        if (!query) return true;
        const searchStr = `${c.id} ${c.status} ${c.brand} ${c.store} ${c.category} ${c.client}`.toLowerCase();
        return searchStr.includes(query);
    }).map(c => ({
        'Marca': c.brand,
        'Loja': c.store,
        'ID': c.id,
        'Status': c.status,
        'Abertura': c.openDate ? c.openDate.toLocaleString('pt-BR') : '',
        'Fechamento': c.closeDate ? c.closeDate.toLocaleString('pt-BR') : '',
        'Categoria': c.category,
        'Cliente': c.client
    }));

    if (dataToExport.length === 0) {
        alert("Nenhum dado para exportar com os filtros atuais.");
        return;
    }

    const ws = XLSX.utils.json_to_sheet(dataToExport);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Casos");
    XLSX.writeFile(wb, "casos_exportados.xlsx");
}

// Limpar todos os dados
function clearData() {
    if (confirm("Tem certeza que deseja limpar todos os dados do relatório para começar do zero?")) {
        casesData = [];
        filteredData = [];
        saveData();
        document.getElementById('raw-text-input').value = '';
        document.getElementById('file-input').value = '';
        updateDashboard();
        renderTable();
        alert("Dados limpos com sucesso!");
    }
}

// Ordenação da tabela
let sortDirection = 1;
let lastSortCol = '';

function sortTable(col) {
    if (lastSortCol === col) {
        sortDirection *= -1;
    } else {
        sortDirection = 1;
        lastSortCol = col;
    }

    filteredData.sort((a, b) => {
        let valA = a[col];
        let valB = b[col];

        if (valA === null || valA === undefined) valA = '';
        if (valB === null || valB === undefined) valB = '';

        if (valA < valB) return -1 * sortDirection;
        if (valA > valB) return 1 * sortDirection;
        return 0;
    });

    renderTable();
}
