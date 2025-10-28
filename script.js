// --- CONFIGURAÇÃO DE PADRÕES (LÓGICA ATUALIZADA) ---

// PADRÃO 1 (Arquivo Original: "Exportar carta de porte...")
const PADRAO_1 = {
    // Coluna "chave" para detectar este padrão
    CHAVE_DETECCAO: "3 Segmentos", // <-- Chave ÚNICA deste padrão
    
    // Mapeamento
    motorista: "Responsável pela entrega",
    status: "Marca de assinatura",
    cidade: "Cidade Destino",
    motivo: "Motivos dos pacotes problemáticos",
    pedido_jms: "Número de pedido JMS",
    destinatario: "Destinatário"
};

// PADRÃO 2 (Arquivo Novo: "PADRAO NOVO.xlsx")
const PADRAO_2 = {
    // Coluna "chave" para detectar este padrão
    CHAVE_DETECCAO: "Centro financeiro de entrega", // <-- Chave ÚNICA deste padrão
    
    // Mapeamento (Agora 100% correto, baseado no seu último arquivo)
    motorista: "Responsável pela entrega",
    status: "Marca de assinatura",
    cidade: "Cidade Destino", // <-- CORRETO!
    motivo: "Motivos dos pacotes problemáticos", // <-- CORRETO!
    pedido_jms: "Número de pedido JMS",
    destinatario: "Destinatário" // <-- CORRETO!
};

// Lista de todos os padrões que o script vai tentar detectar
const TODOS_PADROES = [PADRAO_1, PADRAO_2];

// Constantes de Status (Assumindo que os valores são os mesmos nos dois arquivos)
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

                // *** ETAPA DE DETECÇÃO ATUALIZADA ***
                const headers = Object.keys(jsonData[0]);
                columnMapping = detectColumnPattern(headers); // Salva o mapeamento globalmente
                
                if (!columnMapping) {
                    // Se não encontrar, joga um erro claro para o usuário
                    throw new Error("Padrão de colunas não reconhecido. Verifique o arquivo.");
                }
                
                processData(jsonData);
                // Informa qual padrão foi detectado (ótimo para debug)
                uploadStatus.textContent = `Arquivo "${file.name}" processado! (Padrão detectado: "${columnMapping.CHAVE_DETECCAO}")`;
                uploadStatus.style.color = "green";

            } catch (error) {
                console.error("Erro ao processar o arquivo:", error);
                // Exibe o erro exato na tela
                uploadStatus.textContent = String(error); 
                uploadStatus.style.color = "red";
                showLoading(false);
            }
        };
        reader.readAsBinaryString(file);
    }
}

// *** FUNÇÃO DE DETECÇÃO ATUALIZADA ***
function detectColumnPattern(headers) {
    // Faz um loop em todos os padrões definidos lá em cima
    for (const padrao of TODOS_PADROES) {
        // Verifica se a "coluna chave" do padrão existe na planilha
        if (headers.includes(padrao.CHAVE_DETECCAO)) {
            return padrao; // Retorna o objeto de mapeamento inteiro
        }
    }
    return null; // Nenhum padrão encontrado
}


// 2. Processa os dados lidos da planilha
function processData(data) {
    fullData = data; // Armazena os dados globalmente

    // Popula os filtros
    populateFilters(data);

    // Exibe os dados iniciais (sem filtro)
    aplicarFiltro();
    
    // Exibe as seções ocultas
    showLoading(false);
    filtersSection.style.display = 'block';
    metricsSection.style.display = 'block';
    tablesSection.style.display = 'block';
}

// 3. Popula os menus de filtro
function populateFilters(data) {
    const entregadorFilter = document.getElementById('entregadorFilter');
    const cidadeFilter = document.getElementById('cidadeFilter');

    // Usa o mapeamento global 'columnMapping' para saber qual coluna ler
    const motoristas = [...new Set(data.map(item => item[columnMapping.motorista]).filter(Boolean))].sort();
    const cidades = [...new Set(data.map(item => item[columnMapping.cidade]).filter(Boolean))].sort();

    // Limpa filtros antigos (exceto a opção "Todos")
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

// 4. Função global para aplicar filtros (chamada pelo botão)
function aplicarFiltro() {
    const motoristaFiltro = document.getElementById('entregadorFilter').value;
    const cidadeFiltro = document.getElementById('cidadeFilter').value;

    let filteredData = fullData;

    // Usa o mapeamento global
    if (motoristaFiltro) {
        filteredData = filteredData.filter(item => item[columnMapping.motorista] === motoristaFiltro);
    }
    if (cidadeFiltro) {
        filteredData = filteredData.filter(item => item[columnMapping.cidade] === cidadeFiltro);
    }

    // Atualiza todos os componentes do dashboard
    updateMetrics(filteredData);
    updateMetricsTable(filteredData);
    updateDetailsTable(filteredData);
}

// 5. Atualiza os Cards de Métricas
function updateMetrics(data) {
    const totalPacotes = data.length;
    let pacotesEntregues = 0;
    let pacotesProblematicos = 0; // Com motivo
    let pacotesEmAberto = 0; // Sem motivo

    data.forEach(item => {
        // Usa o mapeamento global
        if (item[columnMapping.status] === STATUS_ENTREGUE) {
            pacotesEntregues++;
        } else if (item[columnMapping.status] === STATUS_PROBLEMA) {
            // Usa o mapeamento global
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

// 6. Atualiza a Tabela de Métricas por Entregador
function updateMetricsTable(data) {
    const metricsTableBody = document.getElementById('metricsTableBody');
    metricsTableBody.innerHTML = ''; // Limpa a tabela

    const groupedData = {};
    data.forEach(item => {
        // Usa o mapeamento global
        const motorista = item[columnMapping.motorista];
        if (!motorista) return; // Ignora linhas sem motorista

        if (!groupedData[motorista]) {
            groupedData[motorista] = { total: 0, entregues: 0, problematicos: 0, emAberto: 0 };
        }
        
        groupedData[motorista].total++;
        
        // Usa o mapeamento global
        if (item[columnMapping.status] === STATUS_ENTREGUE) {
            groupedData[motorista].entregues++;
        } else if (item[columnMapping.status] === STATUS_PROBLEMA) {
             // Usa o mapeamento global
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

// 7. Atualiza a Tabela de Detalhes Problemáticos
function updateDetailsTable(data) {
    const detailsTableBody = document.getElementById('detailsTableBody');
    detailsTableBody.innerHTML = ''; // Limpa a tabela

    // Usa o mapeamento global
    const problemData = data.filter(item => item[columnMapping.status] === STATUS_PROBLEMA);

    problemData.forEach(item => {
        const row = document.createElement('tr');
        
        // Usa o mapeamento global
        const motivoValue = item[columnMapping.motivo];
        const motivo = (motivoValue && String(motivoValue).trim() !== '') 
                       ? motivoValue 
                       : '<b>EM ABERTO (Sem Motivo)</b>';

        // Puxa os dados das colunas corretas usando o mapeamento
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