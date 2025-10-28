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

// Elementos do DOM
const uploadArea = document.getElementById('uploadArea');
const fileInput = document.getElementById('fileInput');
const loading = document.getElementById('loading');
const uploadStatus = document.getElementById('uploadStatus');
const filtersSection = document.getElementById('filtersSection');
const metricsSection = document.getElementById('metricsSection');
const tablesSection = document.getElementById('tablesSection');

// --- Event Listeners para Upload ---

// Clique no botão
fileInput.addEventListener('change', handleFileSelect);

// Arrastar e Soltar (Drag and Drop)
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
    fullData = data; // Armazena os dados globalmente

    populateFilters(data);

    // Exibe os dados iniciais (sem filtro)
    aplicarFiltro();
    
    // Exibe as seções ocultas
    showLoading(false);
    filtersSection.style.display = 'block';
    metricsSection.style.display = 'block';
    tablesSection.style.display = 'block';
}

// 4. Popula os menus de filtro
function populateFilters(data) {
    const entregadorFilter = document.getElementById('entregadorFilter');
    const cidadeFilter = document.getElementById('cidadeFilter');

    // O filtro de status é estático, não precisamos populá-lo
    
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


// 5. Função de filtro principal (DROPDOWNS) (ATUALIZADA)
function aplicarFiltro() {
    const motoristaFiltro = document.getElementById('entregadorFilter').value;
    const cidadeFiltro = document.getElementById('cidadeFilter').value;
    const statusFiltro = document.getElementById('statusFilter').value; // <-- NOVO VALOR
    
    let filteredData = fullData;

    // 1. Filtro de Motorista
    if (motoristaFiltro) {
        filteredData = filteredData.filter(item => item[columnMapping.motorista] === motoristaFiltro);
    }
    // 2. Filtro de Cidade
    if (cidadeFiltro) {
        filteredData = filteredData.filter(item => item[columnMapping.cidade] === cidadeFiltro);
    }
    
    // 3. NOVO FILTRO DE STATUS
    if (statusFiltro === 'entregues') {
        filteredData = filteredData.filter(item => item[columnMapping.status] === STATUS_ENTREGUE);
    
    } else if (statusFiltro === 'com_motivo') {
        // Apenas status "Não entregue" E que TENHA motivo
        filteredData = filteredData.filter(item => {
            const motivo = item[columnMapping.motivo];
            return item[columnMapping.status] === STATUS_PROBLEMA && (motivo && String(motivo).trim() !== '');
        });

    } else if (statusFiltro === 'aberto') {
        // Apenas status "Não entregue" E que NÃO TENHA motivo
        filteredData = filteredData.filter(item => {
            const motivo = item[columnMapping.motivo];
            return item[columnMapping.status] === STATUS_PROBLEMA && (!motivo || String(motivo).trim() === '');
        });
    }
    // Se statusFiltro === "" (Todos os Status), nenhum filtro de status é aplicado.
    

    // Atualiza todos os componentes do dashboard com os dados filtrados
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

    // Esta lógica agora roda sobre os dados JÁ FILTRADOS pelos dropdowns
    // Se o usuário filtrou por "Apenas em Aberto", os outros cards (entregues, problematicos) 
    // devem logicamente zerar, e o card "Em Aberto" mostrará o total.
    
    // Para evitar confusão, os cards de cima SEMPRE mostrarão os totais
    // baseados nos filtros de Motorista e Cidade, e o filtro de STATUS
    // só afetará as tabelas. 
    
    // --- RE-DECISÃO DE LÓGICA ---
    // O usuário espera que os cards de cima reflitam o filtro que ele aplicou.
    // Se ele filtrar por "Apenas em Aberto", o card "Total" deve ser igual ao "Em Aberto".
    // A lógica atual está CORRETA. Os cards vão se auto-atualizar para refletir o filtro.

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

    // A taxa de entrega deve ser calculada com base no TOTAL ANTES do filtro de status?
    // Não, a taxa deve refletir os dados mostrados. 
    // Se o usuário filtrou por "Motorista X", a taxa é do "Motorista X".
    // Se filtrou por "Apenas Entregues", a taxa será 100%. Isso está correto.
    const taxaEntrega = (totalPacotes > 0) ? (pacotesEntregues / totalPacotes) * 100 : 0;

    document.getElementById('totalPacotes').textContent = totalPacotes;
    document.getElementById('pacotesEntregues').textContent = pacotesEntregues;
    document.getElementById('pacotesProblematicos').textContent = pacotesProblematicos;
    document.getElementById('pacotesEmAberto').textContent = pacotesEmAberto;
    document.getElementById('taxaEntrega').textContent = `${taxaEntrega.toFixed(2)}%`;
}

// 7. Atualiza a Tabela de Métricas por Entregador
function updateMetricsTable(data) {
    const metricsTableBody = document.getElementById('metricsTableBody');
    metricsTableBody.innerHTML = ''; 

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

    const sortedMotoristas = Object.keys(groupedData).sort();

    for (const motorista of sortedMotoristas) {
        const stats = groupedData[motorista];
        const taxa = (stats.total > 0) ? (stats.entregues / stats.total) * 100 : 0;

        const row = document.createElement('tr');
        row.innerHTML = `
            <td>${motorista}</td>
            <td>${stats.total}</td>
            <td>${stats.entregues}</td>
            <td>${stats.problematicos}</td>
            <td>${stats.emAberto}</td> 
            <td>${taxa.toFixed(2)}%</td>
        `;
        metricsTableBody.appendChild(row);
    }
}

// 8. Atualiza a Tabela de Detalhes Problemáticos
function updateDetailsTable(data) {
    const detailsTableBody = document.getElementById('detailsTableBody');
    detailsTableBody.innerHTML = ''; 

    // Esta tabela só deve mostrar pacotes com status "Não entregue"
    // (Se o usuário filtrar por "Apenas Entregues", esta tabela ficará vazia)
    const problemData = data.filter(item => item[columnMapping.status] === STATUS_PROBLEMA);

    problemData.forEach(item => {
        const row = document.createElement('tr');
        
        const motivoValue = item[columnMapping.motivo];
        const motivo = (motivoValue && String(motivoValue).trim() !== '') 
                       ? motivoValue 
                       : '<b>EM ABERTO (Sem Motivo)</b>';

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