// --- CONFIGURAÇÃO DE PADRÕES ---
const PADRAO_1 = {
    CHAVE_DETECCAO: "3 Segmentos",
    motorista: "Responsável pela entrega",
    status: "Marca de assinatura",
    cidade: "Cidade Destino",
    motivo: "Motivos dos pacotes problemáticos",
    pedido_jms: "Número de pedido JMS",
    destinatario: "Destinatário"
};
const PADRAO_2 = {
    CHAVE_DETECCAO: "Centro financeiro de entrega",
    motorista: "Responsável pela entrega",
    status: "Marca de assinatura",
    cidade: "Cidade Destino",
    motivo: "Motivos dos pacotes problemáticos",
    pedido_jms: "Número de pedido JMS",
    destinatario: "Destinatário"
};
const TODOS_PADROES = [PADRAO_1, PADRAO_2];
const STATUS_ENTREGUE = "Recebimento com assinatura normal";
const STATUS_PROBLEMA = "Não entregue";
// --- FIM DA CONFIGURAÇÃO ---


// Variável global para armazenar todos os dados da planilha
let fullData = [];
// Variável global para armazenar o mapeamento de colunas detectado
let columnMapping = {}; 
// Variável global para ordenação
let sortConfig = {
    column: 'EmAberto', 
    direction: 'desc'
};
// Flag para garantir que os listeners sejam adicionados apenas uma vez
let tableSortListenersAdded = false;


// Elementos do DOM
const uploadArea = document.getElementById('uploadArea');
const fileInput = document.getElementById('fileInput');
const loading = document.getElementById('loading');
const uploadStatus = document.getElementById('uploadStatus');
const filtersSection = document.getElementById('filtersSection');
const metricsSection = document.getElementById('metricsSection');
const tablesSection = document.getElementById('tablesSection');
const copyTableBtn = document.getElementById('copyTableButton');


// --- Event Listeners para Upload ---
fileInput.addEventListener('change', handleFileSelect);
uploadArea.addEventListener('dragover', (e) => {
    e.preventDefault();
    uploadArea.classList.add('dragover');
});
uploadArea.addEventListener('dragleave', () => {
    uploadArea.classList.remove('dragover');
});
uploadArea.addEventListener('drop', (e) => {
    e.preventDefault();
    uploadArea.classList.remove('dragover');
    const files = e.dataTransfer.files;
    if (files.length > 0) {
        fileInput.files = files;
        handleFileSelect({ target: fileInput });
    }
});
// Listener para o Botão de Copiar
if (copyTableBtn) {
    // A função agora é 'async'
    copyTableBtn.addEventListener('click', copyTableToClipboard_AsImage);
}


// --- Funções Principais ---

// 1. Lida com o arquivo selecionado
function handleFileSelect(event) {
    const file = event.target.files[0];
    if (file) {
        showLoading(true);
        uploadStatus.textContent = `Carregando: ${file.name}`;
        
        const reader = new FileReader();
        reader.onload = function (e) {
            const data = e.target.result;
            try {
                const workbook = XLSX.read(data, { type: 'binary' });
                const firstSheetName = workbook.SheetNames[0];
                const worksheet = workbook.Sheets[firstSheetName];
                const jsonData = XLSX.utils.sheet_to_json(worksheet);

                if (jsonData.length === 0) {
                    throw new Error("Planilha está vazia ou não pôde ser lida.");
                }

                const headers = Object.keys(jsonData[0]);
                columnMapping = detectColumnPattern(headers); 
                
                if (!columnMapping) {
                    throw new Error("Padrão de colunas não reconhecido. Verifique o arquivo.");
                }
                
                processData(jsonData);
                uploadStatus.textContent = `Arquivo "${file.name}" processado! (Padrão: "${columnMapping.CHAVE_DETECCAO}")`;
                uploadStatus.style.color = "green";

                if (!tableSortListenersAdded) {
                    addTableSortListeners();
                    tableSortListenersAdded = true;
                }

            } catch (error) {
                console.error("Erro ao processar o arquivo:", error);
                uploadStatus.textContent = String(error); 
                uploadStatus.style.color = "red";
                showLoading(false);
            }
        };
        reader.readAsBinaryString(file);
    }
}

// 2. Detecta o padrão
function detectColumnPattern(headers) {
    for (const padrao of TODOS_PADROES) {
        if (headers.includes(padrao.CHAVE_DETECCAO)) {
            return padrao; 
        }
    }
    return null; 
}


// 3. Processa os dados
function processData(data) {
    fullData = data; 
    populateFilters(data);
    aplicarFiltro();
    
    showLoading(false);
    filtersSection.style.display = 'block';
    metricsSection.style.display = 'block';
    tablesSection.style.display = 'block';
}

// 4. Popula os menus de filtro
function populateFilters(data) {
    const entregadorFilter = document.getElementById('entregadorFilter');
    const cidadeFilter = document.getElementById('cidadeFilter');
    
    const motoristas = [...new Set(data.map(item => item[columnMapping.motorista]).filter(Boolean))].sort();
    const cidades = [...new Set(data.map(item => item[columnMapping.cidade]).filter(Boolean))].sort();

    entregadorFilter.innerHTML = '<option value="">Todos os Entregadores</option>';
    cidadeFilter.innerHTML = '<option value="">Todas as Cidades</option>';

    motoristas.forEach(motorista => {
        const option = document.createElement('option');
        option.value = motorista;
        option.textContent = motorista;
        entregadorFilter.appendChild(option);
    });

    cidades.forEach(cidade => {
        const option = document.createElement('option');
        option.value = cidade;
        option.textContent = cidade;
        cidadeFilter.appendChild(option);
    });
}


// 5. Função de filtro principal (DROPDOWNS)
function aplicarFiltro() {
    const motoristaFiltro = document.getElementById('entregadorFilter').value;
    const cidadeFiltro = document.getElementById('cidadeFilter').value;
    const statusFiltro = document.getElementById('statusFilter').value;
    
    let filteredData = fullData;

    // Filtros
    if (motoristaFiltro) {
        filteredData = filteredData.filter(item => item[columnMapping.motorista] === motoristaFiltro);
    }
    if (cidadeFiltro) {
        filteredData = filteredData.filter(item => item[columnMapping.cidade] === cidadeFiltro);
    }
    if (statusFiltro === 'entregues') {
        filteredData = filteredData.filter(item => item[columnMapping.status] === STATUS_ENTREGUE);
    } else if (statusFiltro === 'com_motivo') {
        filteredData = filteredData.filter(item => {
            const motivo = item[columnMapping.motivo];
            return item[columnMapping.status] === STATUS_PROBLEMA && (motivo && String(motivo).trim() !== '');
        });
    } else if (statusFiltro === 'aberto') {
        filteredData = filteredData.filter(item => {
            const motivo = item[columnMapping.motivo];
            return item[columnMapping.status] === STATUS_PROBLEMA && (!motivo || String(motivo).trim() === '');
        });
    }
    
    updateMetrics(filteredData);
    updateMetricsTable(filteredData);
    updateDetailsTable(filteredData);
}


// 6. Atualiza os Cards de Métricas
function updateMetrics(data) {
    const totalPacotes = data.length;
    let pacotesEntregues = 0;
    let pacotesProblematicos = 0; // Com motivo
    let pacotesEmAberto = 0; // Sem motivo

    data.forEach(item => {
        if (item[columnMapping.status] === STATUS_ENTREGUE) {
            pacotesEntregues++;
        } else if (item[columnMapping.status] === STATUS_PROBLEMA) {
            const motivo = item[columnMapping.motivo]; 
            if (motivo && String(motivo).trim() !== '') {
                pacotesProblematicos++;
            } else {
                pacotesEmAberto++;
            }
        }
    });

    const taxaEntrega = (totalPacotes > 0) ? (pacotesEntregues / totalPacotes) * 100 : 0;

    document.getElementById('totalPacotes').textContent = totalPacotes;
    document.getElementById('pacotesEntregues').textContent = pacotesEntregues;
    document.getElementById('pacotesProblematicos').textContent = pacotesProblematicos;
    document.getElementById('pacotesEmAberto').textContent = pacotesEmAberto;
    document.getElementById('taxaEntrega').textContent = `${taxaEntrega.toFixed(2)}%`;
}

// 7. Atualiza a Tabela de Métricas por Entregador
function updateMetricsTable(data) {
    const ignoreLowPackages = document.getElementById('ignoreLowPackagesToggle').checked;
    const minPackages = 20;
    const metricsTableBody = document.getElementById('metricsTableBody');
    metricsTableBody.innerHTML = ''; 

    // 1. Calcular os dados agrupados
    const groupedData = {};
    data.forEach(item => {
        const motorista = item[columnMapping.motorista];
        if (!motorista) return; 

        if (!groupedData[motorista]) {
            groupedData[motorista] = { total: 0, entregues: 0, problematicos: 0, emAberto: 0 };
        }
        
        groupedData[motorista].total++;
        
        if (item[columnMapping.status] === STATUS_ENTREGUE) {
            groupedData[motorista].entregues++;
        } else if (item[columnMapping.status] === STATUS_PROBLEMA) {
            const motivo = item[columnMapping.motivo];
            if (motivo && String(motivo).trim() !== '') {
                groupedData[motorista].problematicos++;
            } else {
                groupedData[motorista].emAberto++;
            }
        }
    });

    // 2. Converter o objeto em um Array de dados da tabela
    let tableData = [];
    Object.keys(groupedData).forEach(motorista => {
        const stats = groupedData[motorista];
        const taxa = (stats.total > 0) ? (stats.entregues / stats.total) * 100 : 0;
        
        tableData.push({
            Entregador: motorista,
            Total: stats.total,
            Entregues: stats.entregues,
            Problematicos: stats.problematicos,
            EmAberto: stats.emAberto,
            Taxa: parseFloat(taxa.toFixed(2)) // Converte para número para ordenar
        });
    });

    // 3. Aplicar o filtro de < 20 pacotes (antes de ordenar)
    if (ignoreLowPackages) {
        tableData = tableData.filter(item => item.Total >= minPackages);
    }

    // 4. Aplicar a Ordenação (baseado no sortConfig global)
    const { column, direction } = sortConfig;
    const multiplier = (direction === 'asc') ? 1 : -1;
    
    tableData.sort((a, b) => {
        const valA = a[column];
        const valB = b[column];
        
        if (typeof valA === 'string') {
            return valA.localeCompare(valB) * multiplier;
        } else {
            return (valA - valB) * multiplier;
        }
    });

    // 5. Atualizar os indicadores visuais (setas) nos cabeçalhos
    updateSortIndicators();

    // 6. Renderizar as linhas da tabela no DOM
    for (const rowData of tableData) {
        const row = document.createElement('tr');
        row.innerHTML = `
            <td>${rowData.Entregador}</td>
            <td>${rowData.Total}</td>
            <td>${rowData.Entregues}</td>
            <td>${rowData.Problematicos}</td>
            <td>${rowData.EmAberto}</td> 
            <td>${rowData.Taxa.toFixed(2)}%</td>
        `;
        metricsTableBody.appendChild(row);
    }
}

// 8. Atualiza a Tabela de Detalhes Problemáticos
function updateDetailsTable(data) {
    const detailsTableBody = document.getElementById('detailsTableBody');
    detailsTableBody.innerHTML = ''; 

    const problemData = data.filter(item => item[columnMapping.status] === STATUS_PROBLEMA);

    problemData.forEach(item => {
        const row = document.createElement('tr');
        
        const motivoValue = item[columnMapping.motivo];
        const motivo = (motivoValue && String(motivoValue).trim() !== '') 
                       ? motivoValue 
                       : '<b>EM ABERTO</b>';

        row.innerHTML = `
            <td>${item[columnMapping.pedido_jms] || 'N/A'}</td>
            <td>${item[columnMapping.motorista] || 'N/A'}</td>
            <td>${item[columnMapping.destinatario] || 'N/A'}</td>
            <td>${motivo}</td>
        `;
        
        detailsTableBody.appendChild(row);
    });
}

// --- Funções Utilitárias ---

// Controla a exibição da tela de loading
function showLoading(isLoading) {
    loading.style.display = isLoading ? 'flex' : 'none';
}

// Funções de Ordenação
function addTableSortListeners() {
    document.querySelectorAll('#metricsTable thead th[data-sort-key]').forEach(headerCell => {
        headerCell.addEventListener('click', () => {
            const sortKey = headerCell.dataset.sortKey;
            
            if (sortKey === sortConfig.column) {
                sortConfig.direction = (sortConfig.direction === 'asc') ? 'desc' : 'asc';
            } else {
                sortConfig.column = sortKey;
                sortConfig.direction = (sortKey === 'Entregador') ? 'asc' : 'desc';
            }
            aplicarFiltro();
        });
    });
}

function updateSortIndicators() {
    document.querySelectorAll('#metricsTable thead th[data-sort-key]').forEach(th => {
        th.classList.remove('sort-asc', 'sort-desc');
        if (th.dataset.sortKey === sortConfig.column) {
            th.classList.add(sortConfig.direction === 'asc' ? 'sort-asc' : 'sort-desc');
        }
    });
}

// ##### FUNÇÃO DE COPIAR E TOAST ATUALIZADAS #####

/**
 * Exibe uma notificação toast temporária.
 * @param {string} message A mensagem para exibir.
 */
function showToast(message) {
    const toast = document.getElementById('copyToast');
    if (!toast) return;

    toast.textContent = message;
    toast.classList.add('show');
    
    // Esconde o toast após 3 segundos
    setTimeout(() => {
        toast.classList.remove('show');
    }, 3000);
}

/**
 * Tira um screenshot da tabela e o copia para a área de transferência como uma IMAGEM.
 */
async function copyTableToClipboard_AsImage() {
    const table = document.getElementById('metricsTable');
    if (!table) {
        showToast('Erro: Tabela não encontrada.');
        return;
    }

    // 1. Verifica se a API de Clipboard e o html2canvas existem
    if (!navigator.clipboard || !navigator.clipboard.write) {
        showToast('Erro: API de cópia não suportada. Use o site online (HTTPS).');
        return;
    }
    if (typeof html2canvas === 'undefined') {
        showToast('Erro: Biblioteca html2canvas não foi carregada.');
        return;
    }

    showToast('Gerando imagem da tabela...'); // Avisa o usuário

    try {
        // 2. "Fotografa" a tabela. 
        // Aumentamos a escala para uma imagem de melhor qualidade.
        const canvas = await html2canvas(table, {
            scale: 2, 
            useCORS: true,
            logging: false
        });

        // 3. Converte o canvas (a foto) em um "blob" (arquivo de imagem)
        const blob = await new Promise(resolve => canvas.toBlob(resolve, 'image/png'));

        // 4. Cria o item de imagem para a área de transferência
        const item = new ClipboardItem({
            'image/png': blob
        });

        // 5. Escreve a imagem na área de transferência
        await navigator.clipboard.write([item]);

        showToast('Imagem da tabela copiada! Cole no WhatsApp.');

    } catch (err) {
        showToast('Falha ao gerar ou copiar a imagem.');
        console.error('Erro no html2canvas ou clipboard.write: ', err);
    }
}