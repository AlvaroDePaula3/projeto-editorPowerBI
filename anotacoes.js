/* =========================================================
   Anotações Power BI
   Uma única lista COLUNAS governa cabeçalho, células,
   coleta e exportação. Sem desalinhamento.
   ========================================================= */

const corpoTabela       = document.getElementById('corpoTabela');
const cabecalhoTabela   = document.getElementById('cabecalhoTabela');
const inputArquivo      = document.getElementById('botaoPowerBI');
const statusImportacao  = document.getElementById('statusImportacao');
const divisorio         = document.getElementById('divisorioTabela');
const barraFixa         = document.getElementById('barraRolagemFixa');
const barraFixaConteudo = document.getElementById('barraRolagemFixaConteudo');
const modalAlarme       = document.getElementById('modalAlarme');
const modalCorpo        = document.getElementById('modalCorpo');
const modalFechar       = document.getElementById('modalFechar');
const botaoExportar     = document.getElementById('botaoExportar');

/* ---------------------------------------------------------
   1) Definição das colunas

   tipo: 'texto'  -> somente leitura, vem do arquivo
         'input'  -> editável (texto livre)
         'checks' -> 3 checkboxes
         'dataBR' -> data, somente leitura, exibida em dd/mm/aaaa
         'modal'  -> botão que abre o texto completo
   visivel: true  -> aparece na tela
   visivel: false -> fica só no arquivo exportado
   --------------------------------------------------------- */
const COLUNAS = [
    { chave: 'Sequencia',            tipo: 'texto',  visivel: true  },
    { chave: 'SequenciaRaiz',        tipo: 'texto',  visivel: true  },
    { chave: 'RAIZ',                 tipo: 'texto',  visivel: true  },
    { chave: 'Prioridade',           tipo: 'texto',  visivel: true  },
    { chave: 'Aging',                tipo: 'texto',  visivel: false },
    { chave: 'Categoria',            tipo: 'texto',  visivel: true  },
    { chave: 'Classificação',        tipo: 'texto',  visivel: true  },
    { chave: 'Grupo Responsável',    tipo: 'texto',  visivel: true  },
    { chave: 'GRUPO_PLANTA_INTERNA', tipo: 'texto',  visivel: true  },
    { chave: 'Localidade',           tipo: 'texto',  visivel: true  },
    { chave: 'AfetFTTX',             tipo: 'texto',  visivel: true  },
    { chave: 'Gestor Atual',         tipo: 'texto',  visivel: true  },
    { chave: 'UF',                   tipo: 'texto',  visivel: true  },
    { chave: 'SiglaLocalidade',      tipo: 'texto',  visivel: false },
    { chave: 'Sigla Site',           tipo: 'texto',  visivel: false },
    { chave: 'AfetIPTV',             tipo: 'texto',  visivel: false },
    { chave: 'AfetVoz',              tipo: 'texto',  visivel: false },

    { chave: 'STATUS (10:00)',               tipo: 'input',  campo: 'status',   placeholder: 'Digite o status',   visivel: true },
    { chave: 'Previsão (10:00)',             tipo: 'input',  campo: 'previsao', placeholder: 'Digite a previsão', visivel: true },
    { chave: 'Área_Responsável (10:00)',     tipo: 'checks', campo: 'area',                                        visivel: true },

    { chave: 'STATUS (14:30)',               tipo: 'input',  campo: 'status',   placeholder: 'Digite o status',   visivel: true },
    { chave: 'Previsão (14:30)',             tipo: 'input',  campo: 'previsao', placeholder: 'Digite a previsão', visivel: true },
    { chave: 'Área_Responsável (14:30)',     tipo: 'checks', campo: 'area',                                        visivel: true },

    { chave: 'STATUS (17:30)',               tipo: 'input',  campo: 'status',   placeholder: 'Digite o status',   visivel: true },
    { chave: 'Previsão (17:30)',             tipo: 'input',  campo: 'previsao', placeholder: 'Digite a previsão', visivel: true },
    { chave: 'Área_Responsável (17:30)',     tipo: 'checks', campo: 'area',                                        visivel: true },

    { chave: 'DataCriacao',          tipo: 'dataBR', campo: 'dataCriacao',                                visivel: true },
    { chave: 'DataApresentacao',     tipo: 'texto',  visivel: false },
    { chave: 'TipoRede',             tipo: 'texto',  visivel: false },
    { chave: 'TpRedeRAIZ',           tipo: 'texto',  visivel: false },
    { chave: 'TipoPlanta',           tipo: 'texto',  visivel: false },
    { chave: 'TipoFalha',            tipo: 'texto',  visivel: false },
    { chave: 'TipoAlarme',           tipo: 'texto',  visivel: false },
    { chave: 'TipodeBilhete',        tipo: 'texto',  visivel: false },
    { chave: 'TipoAfetacao',         tipo: 'texto',  visivel: false },
    { chave: 'LocalidadeRAIZ',       tipo: 'texto',  visivel: false },
    { chave: 'CodLocalidadeRAIZ',    tipo: 'texto',  visivel: false },
    { chave: 'SEGS_DURACAO',         tipo: 'texto',  visivel: false },
    { chave: 'QTD_DIAS',             tipo: 'texto',  visivel: false },
    { chave: 'REGIONAL',             tipo: 'texto',  visivel: false },
    { chave: 'Faixa_dias',           tipo: 'texto',  visivel: false },
    { chave: 'Alarme',               tipo: 'modal',  visivel: true },
    { chave: 'B2B',                  tipo: 'texto',  visivel: false }
];

/* Atalho: só as que vão para a tela */
const COLUNAS_VISIVEIS = COLUNAS.filter(c => c.visivel);

/* Linhas originais do arquivo, na ordem. */
let dadosOriginais = [];

let edicoesSalvas = {};

function chaveEdicao(indiceLinha, chaveColuna)
{
    return indiceLinha + '::' + chaveColuna;
}

//Compara falha interna com falha interna
function chaveCheck(texto)
{
    return normalizar(texto).replace(/_/g, '');
}

/* Cabeçalhos completos do arquivo (inclui colunas não exibidas). */
let cabecalhosArquivo = [];

/* ---------------------------------------------------------
   2) Normalização de nomes de coluna
   --------------------------------------------------------- */
function normalizar(texto) {
    return String(texto ?? '')
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .replace(/\s+/g, '')
        .toLowerCase();
}

function pegarValor(linha, colunaEsperada) {
    if (!linha) return '';
    const alvo = normalizar(colunaEsperada);
    const chaveReal = Object.keys(linha).find(k => normalizar(k) === alvo);
    return chaveReal !== undefined ? (linha[chaveReal] ?? '') : '';
}

function escapar(texto) {
    return String(texto ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
}

/* ---------------------------------------------------------
   3) Datas -> yyyy-mm-dd (formato interno)
   --------------------------------------------------------- */
function serialParaISO(valor) {
    if (valor === '' || valor === null || valor === undefined) return '';

    if (valor instanceof Date && !isNaN(valor)) {
        const y = valor.getFullYear();
        const m = String(valor.getMonth() + 1).padStart(2, '0');
        const d = String(valor.getDate()).padStart(2, '0');
        return `${y}-${m}-${d}`;
    }

    if (typeof valor === 'number') {
        const d = XLSX.SSF.parse_date_code(valor);
        if (!d) return '';
        return `${d.y}-${String(d.m).padStart(2, '0')}-${String(d.d).padStart(2, '0')}`;
    }

    const texto = String(valor).trim();

    let m = texto.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
    if (m) return `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;

    m = texto.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (m) return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;

    return '';
}

function isoParaBR(iso) {
    if (!iso) return '';
    const [y, m, d] = iso.split('-');
    return `${d}/${m}/${y}`;
}

/* ---------------------------------------------------------
   4) Cabeçalho
   --------------------------------------------------------- */
function montarCabecalho() {
    cabecalhoTabela.innerHTML = '';
    const tr = document.createElement('tr');

    COLUNAS_VISIVEIS.forEach(coluna => {
        const th = document.createElement('th');
        th.textContent = coluna.chave;
        if (coluna.tipo !== 'texto') th.classList.add('col-edicao');
        tr.appendChild(th);
    });

    cabecalhoTabela.appendChild(tr);
}

/* ---------------------------------------------------------
   5) Células
   --------------------------------------------------------- */
function criarCelula(coluna, dados, indiceLinha) {
    const td = document.createElement('td');

    switch (coluna.tipo) {

        case 'input': {
            const input = document.createElement('input');
            input.type = 'text';
            input.className = 'campo-texto';
            input.dataset.coluna = coluna.chave;
            input.dataset.linha = indiceLinha;
            input.placeholder = coluna.placeholder || '';

            const salvo = edicoesSalvas[chaveEdicao(indiceLinha, coluna.chave)];
            input.value = salvo !== undefined ? salvo : (pegarValor(dados, coluna.chave) ?? '');
            
            td.appendChild(input);
            break;
        }

        // case 'dataBR': {
        //     const input = document.createElement('input');
        //     input.type = 'text';
        //     input.className = 'campo-texto';
        //     input.dataset.campo = coluna.campo;
        //     input.dataset.linha = indiceLinha;
        //     input.value = isoParaBR(serialParaISO(pegarValor(dados, coluna.chave)));
        //     input.placeholder = 'dd/mm/aaaa';
        //     input.readOnly = true;
        //     input.tabIndex = -1;
        //     td.appendChild(input);
        //     break;
        // }

        case 'checks': {
            const div = document.createElement('div');
            div.className = 'grupo-checkbox';

            const salvo = edicoesSalvas[chaveEdicao(indiceLinha, coluna.chave)];
            const marcados = Array.isArray(salvo)
                ? salvo
                : String(pegarValor(dados, coluna.chave) ?? '').split(',');

            [
                ['falha_interna', 'Falha interna'],
                ['falha_externa', 'Falha externa'],
                ['outros',        'Outros']
            ].forEach(([valor, rotulo]) => {
                const label = document.createElement('label');

                const cb = document.createElement('input');
                cb.type = 'checkbox';
                cb.dataset.coluna = coluna.chave;
                cb.dataset.linha = indiceLinha;
                cb.value = valor;
                cb.checked = marcados.some(m => chaveCheck(m) === chaveCheck(valor));

                label.append(cb, document.createTextNode(' ' + rotulo));
                div.appendChild(label);
            });

            td.appendChild(div);
            break;
        }

        case 'modal': {
            const valor = String(pegarValor(dados, coluna.chave) ?? '').trim();

            if (!valor) {
                td.textContent = '-';
                td.classList.add('celula-vazia');
                break;
            }

            const botao = document.createElement('button');
            botao.type = 'button';
            botao.className = 'botao-modal';
            botao.textContent = valor.length > 22 ? valor.slice(0, 22) + '...' : valor;
            botao.title = 'Clique para ver o alarme completo';
            botao.addEventListener('click', () => abrirModalAlarme(valor, dados));
            td.appendChild(botao);
            break;
        }

        default: {
            const valor = pegarValor(dados, coluna.chave);
            td.textContent = (valor === 0 || valor) ? String(valor) : '';
            td.title = td.textContent;
        }
    }

    return td;
}

function criarLinha(dados, indiceLinha) {
    const tr = document.createElement('tr');
    tr.dataset.linha = String(indiceLinha);

    COLUNAS_VISIVEIS.forEach(coluna => tr.appendChild(criarCelula(coluna, dados, indiceLinha)));

    return tr;
}

function renderizarTabela(linhas) {
    corpoTabela.innerHTML = '';

    const fragmento = document.createDocumentFragment();
    linhas.forEach((linha, i) => fragmento.appendChild(criarLinha(linha, i)));
    corpoTabela.appendChild(fragmento);

    sincronizarLargura();
    botaoExportar.disabled = linhas.length === 0;
}

/* ---------------------------------------------------------
   6) Modal do alarme
   --------------------------------------------------------- */
function abrirModalAlarme(texto, dados) {
    const seq  = pegarValor(dados, 'Sequencia');
    const raiz = pegarValor(dados, 'RAIZ');
    const loc  = pegarValor(dados, 'Localidade');

    modalCorpo.innerHTML = `
        <dl class="modal-meta">
            <div><dt>Sequência</dt><dd>${escapar(seq)}</dd></div>
            <div><dt>RAIZ</dt><dd>${escapar(raiz)}</dd></div>
            <div><dt>Localidade</dt><dd>${escapar(loc)}</dd></div>
        </dl>
        <pre class="modal-texto">${escapar(texto)}</pre>
    `;

    modalAlarme.hidden = false;
    document.body.style.overflow = 'hidden';
    modalFechar.focus();
}

function fecharModalAlarme() {
    modalAlarme.hidden = true;
    document.body.style.overflow = '';
}

modalFechar.addEventListener('click', fecharModalAlarme);

modalAlarme.addEventListener('click', (evento) => {
    if (evento.target === modalAlarme) fecharModalAlarme();
});

document.addEventListener('keydown', (evento) => {
    if (evento.key === 'Escape' && !modalAlarme.hidden) fecharModalAlarme();
});

/* ---------------------------------------------------------
   7) Barra de rolagem fixa
   --------------------------------------------------------- */
let sincronizandoScroll = false;

function sincronizarScroll(origem, destino) {
    if (sincronizandoScroll) return;
    sincronizandoScroll = true;
    destino.scrollLeft = origem.scrollLeft;
    requestAnimationFrame(() => { sincronizandoScroll = false; });
}

function sincronizarLargura() {
    const tabela = divisorio.querySelector('.tabelaExportada');
    if (!tabela) return;
    barraFixaConteudo.style.width = tabela.scrollWidth + 'px';
}

barraFixa.addEventListener('scroll', () => sincronizarScroll(barraFixa, divisorio));
divisorio.addEventListener('scroll', () => sincronizarScroll(divisorio, barraFixa));
window.addEventListener('resize', sincronizarLargura);

/* ---------------------------------------------------------
   8) Leitura do arquivo
   --------------------------------------------------------- */
inputArquivo.addEventListener('change', async (evento) => {
    const arquivo = evento.target.files[0];
    if (!arquivo) return;

    const extensao = arquivo.name.split('.').pop().toLowerCase();

    if (extensao === 'pbix') {
        statusImportacao.textContent =
            'Arquivo .pbix não é uma planilha. Exporte os dados pelo Power BI Desktop (Exportar → Dados) como .xlsx ou .csv.';
        statusImportacao.className = 'status-importacao erro';
        inputArquivo.value = '';
        return;
    }

    try {
        statusImportacao.textContent = 'Lendo arquivo...';
        statusImportacao.className = 'status-importacao';

        const buffer = await arquivo.arrayBuffer();
        const workbook = XLSX.read(buffer, { type: 'array', cellDates: true });

        if (!workbook.SheetNames.length) throw new Error('O arquivo não tem nenhuma aba.');

        const nomeAba = workbook.SheetNames[0];
        const planilha = workbook.Sheets[nomeAba];

        const matriz = XLSX.utils.sheet_to_json(planilha, { header: 1, defval: '', blankrows: false });
        if (matriz.length < 2) {
            statusImportacao.textContent = `A aba "${nomeAba}" está vazia.`;
            statusImportacao.className = 'status-importacao erro';
            return;
        }

        cabecalhosArquivo = matriz[0].map(h => String(h).trim()).filter(h => h !== '');

        dadosOriginais = XLSX.utils.sheet_to_json(planilha, { defval: '', blankrows: false });

        if (dadosOriginais.length === 0) {
            statusImportacao.textContent = `A aba "${nomeAba}" está vazia.`;
            statusImportacao.className = 'status-importacao erro';
            return;
        }

        renderizarTabela(dadosOriginais);

        nomeArquivoAtual = arquivo.name;
        salvarAgora();

        const esperadas = COLUNAS.map(c => normalizar(c.chave));
        const naoMapeadas = cabecalhosArquivo.filter(k => !esperadas.includes(normalizar(k)));

        statusImportacao.textContent =
            `${dadosOriginais.length} linha(s) da aba "${nomeAba}" — ${cabecalhosArquivo.length} colunas no arquivo.`;
        statusImportacao.className = 'status-importacao ok';

        if (naoMapeadas.length > 0) {
            console.info('Colunas do arquivo não exibidas na tabela (serão exportadas mesmo assim):', naoMapeadas);
        }

    } catch (erro) {
        console.error('Falha ao ler o arquivo:', erro);
        statusImportacao.textContent = `Não foi possível ler o arquivo: ${erro.message}`;
        statusImportacao.className = 'status-importacao erro';
    } finally {
        inputArquivo.value = '';
    }
});

/* ---------------------------------------------------------
   9) Coleta do que o usuário editou
   Retorna um Map indiceLinha -> { status, previsao, area }
   --------------------------------------------------------- */
function coletarEdicoes() {
    const edicoes = {};

    corpoTabela.querySelectorAll('tr').forEach(tr => {
        const indice = Number(tr.dataset.linha);

        //const registro = { status: '', previsao: '', area: [] };
        tr.querySelectorAll('input[data-coluna]').forEach(input => {
            if(input.type === 'checkbox')
            {
                return;
            }
            edicoes[chaveEdicao(indice, input.dataset.coluna)] = input.value;
        });

        const porColuna = {};
        tr.querySelectorAll('input[type="checkbox"][data-coluna]').forEach(cb => {
            const col = cb.dataset.coluna;
            porColuna[col] = porColuna[col] || [];
            if(cb.checked)
            {
                porColuna[col].push(cb.value);
            }
        });

        Object.entries(porColuna).forEach(([col, valores]) => {
            edicoes[chaveEdicao(indice, col)] = valores;
        });
    });

    return edicoes;
}

/* ---------------------------------------------------------
   10) Exportação: planilha idêntica à do site
   Parte das linhas originais e sobrescreve as 3 colunas.
   --------------------------------------------------------- */
function baixarTabela() {
    if (!dadosOriginais.length) {
        statusImportacao.textContent = 'Nada para exportar — carregue um arquivo primeiro.';
        statusImportacao.className = 'status-importacao erro';
        return;
    }

    const edicoes = coletarEdicoes();

    const rotulos = {
        falha_interna: 'Falha interna',
        falha_externa: 'Falha externa',
        outros: 'Outros'
    };

    const colunasEditaveis = COLUNAS.filter(c => c.tipo === 'input' || c.tipo === 'checks');

    const linhasExport = dadosOriginais.map((original, i) => {
        //const edicao = edicoes.get(i) || { status: '', previsao: '', area: [] };

        const linha = {};
        cabecalhosArquivo.forEach(h => { linha[h] = original[h] ?? ''; });

        colunasEditaveis.forEach(col => {
            const valor = edicoes[chaveEdicao(i, col.chave)];
            linha[col.chave] = col.tipo === 'checks'
                ? (Array.isArray(valor) ? valor : []).map(v => rotulos[v] || v).join(', ')
                : (valor ?? '');
        });
        
        /* DataCriacao volta como data legível, não como serial */
        const chaveData = cabecalhosArquivo.find(h => normalizar(h) === normalizar('DataCriacao'));
        if (chaveData) 
        {
            const iso = serialParaISO(original[chaveData]);
            linha[chaveData] = iso ? isoParaBR(iso) : (original[chaveData] ?? '');
        }

        return linha;
    });

    const planilha = XLSX.utils.json_to_sheet(linhasExport, {
        header: cabecalhosArquivo.concat(colunasEditaveis.map(c => c.chave))
            .filter((v, i, a) => a.indexOf(v) === i),
        skipHeader: false
    });

    /* Larguras de coluna para o arquivo não sair espremido */
    planilha['!cols'] = planilha['!ref']
        ? Array.from({ length: XLSX.utils.decode_range(planilha['!ref']).e.c + 1 }, () => ({ wch: 18 }))
        : [];

    const pasta = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(pasta, planilha, 'Acompanhamento');

    const agora = new Date();
    const carimbo =
        `${agora.getFullYear()}${String(agora.getMonth() + 1).padStart(2, '0')}${String(agora.getDate()).padStart(2, '0')}` +
        `_${String(agora.getHours()).padStart(2, '0')}${String(agora.getMinutes()).padStart(2, '0')}`;

    XLSX.writeFile(pasta, `acompanhamento_${carimbo}.xlsx`);
}

botaoExportar.addEventListener('click', baixarTabela);

function limparLinhas(linhas) {
    return linhas.filter(linha => {
        // descarta linha totalmente vazia
        const temAlgo = Object.values(linha).some(
            v => v !== '' && v !== null && v !== undefined
        );
        if (!temAlgo) return false;

        // descarta linha sem Sequencia (rodapé, total, etc.)
        const seq = pegarValor(linha, 'Sequencia');
        if (seq === '' || seq === null || seq === undefined) return false;

        return true;
    });
}


/* ---------------------------------------------------------
   11) Inicialização
   --------------------------------------------------------- */
document.addEventListener('DOMContentLoaded', async () => {
    montarCabecalho();
    sincronizarLargura();
    await restaurarEstado();
});

//Persistência do estado

const nomeDoBanco = 'anotacoesPowerBI';
const versaoDoBanco = 1;
const nomeDaLoja = 'estado';
const chaveDoEstado = 'atual';

let promiseDoBanco = null;

function abrirBanco()
{
    if(promiseDoBanco)
        return promiseDoBanco;

    promiseDoBanco = new Promise((resolve, reject) => {
        if(!('indexedDB' in window))
        {
            reject(new Error('Este navegador não expõe indexdDB.'));
            return;
        }
        const requisicao = indexedDB.open(nomeDoBanco, versaoDoBanco);

        requisicao.onupgradeneeded = () => 
        {
            const db = requisicao.result;
            if(!db.objectStoreNames.contains(nomeDaLoja))
            {
                db.createObjectStore(nomeDaLoja);
            }
        };
        requisicao.onsuccess = () => resolve(requisicao.result);
        requisicao.onerror = () => reject(requisicao.error);
        requisicao.onblocked = () => reject(new Error('Banco bloqueado por outra aba.'));
    });
    promiseDoBanco.catch(() => { promiseDoBanco = null; });
    return promiseDoBanco;
}

async function salvarEstado(estado) 
{
    const db = await abrirBanco();
    return new Promise((resolve, reject) => {
        const tx = db.transaction(nomeDaLoja, 'readwrite');
        tx.objectStore(nomeDaLoja).put(estado, chaveDoEstado);
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
        tx.onabort = () => reject(tx.error);
    });  
}

async function carregarEstado()
{
    const db = await abrirBanco();
    return new Promise((resolve, reject) => {
        const tx = db.transaction(nomeDaLoja, 'readonly');
        const req = tx.objectStore(nomeDaLoja).get(chaveDoEstado);
        req.onsuccess = () => resolve(req.result ?? null);
        req.onerror = () => reject(req.error);
    });
}

async function apagarEstado()
{
    const db = await abrirBanco();
    return new Promise((resolve, reject) => {
        const tx = db.transaction(nomeDaLoja, 'readwrite');
        tx.objectStore(nomeDaLoja).delete(chaveDoEstado);
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
    });
}

let nomeArquivoAtual = '';
let timerSalvamento = null;

function agendarSalvamento()
{
    clearTimeout(timerSalvamento);
    timerSalvamento = setTimeout(salvarAgora, 400);
}

async function salvarAgora() 
{
    clearTimeout(timerSalvamento);
    if(!dadosOriginais.length)
        {
            return;
        }    
    try
    {
        await salvarEstado({
            nomeArquivo: nomeArquivoAtual,
            cabecalhosArquivo,
            dadosOriginais,
            edicoes: coletarEdicoes(),
            salvoEm: new Date()
        });
    } catch(erro){
        console.warn('Não foi possível salvar o estado:', erro);
    }
}

//as próximas duas linhas gravam a cada tecla
corpoTabela.addEventListener('input', agendarSalvamento);
corpoTabela.addEventListener('change', agendarSalvamento);

//garante a gravação quando a aba é escondida ou fechada
document.addEventListener('visibilitychange', () => {
    if(document.visibilityState === 'hidden')
    {
        salvarAgora();
    }
});

//abaixo vai restaurar quando abrir a página
const rotulosArea =
{
    falha_interna:'Falha interna',
    falha_externa:'Falha externa',
    outros       :'Outros'
};

function definirValor(linha, colunaEsperada, valor){
    const alvo = normalizar(colunaEsperada);
    const chaveReal = Object.keys(linha).find(k => normalizar(k) === alvo);
    linha[chaveReal ?? colunaEsperada] = valor;
}

function aplicarEdicoes(edicoes)
{
    Object.entries(edicoes).forEach(([indice, edicao]) => {
        const linha = dadosOriginais[Number(indice)];
        if(!linha)
        {
            return;
        }

        definirValor(linha, 'STATUS', edicao.status ?? '');
        definirValor(linha, 'Previsão', edicao.previsao ?? '');
        definirValor(linha, 'Área_Responsável',
            (edicao.area ?? []).map(edicaoArea => rotulosArea[edicaoArea] ?? edicaoArea).join(', '));
    });
}

async function restaurarEstado() 
{
    let estado;
    try
    {
        estado = await carregarEstado();
    }  catch (erro) {
        console.warn('Não foi possível ler o estado salvo:', erro);
        return;
    }

    if(!estado || !Array.isArray(estado.dadosOriginais) || estado.dadosOriginais.length === 0)
    {
        return;
    }

    cabecalhosArquivo = estado.cabecalhosArquivo ?? [];
    dadosOriginais    = estado.dadosOriginais;
    nomeArquivoAtual  = estado.nomeArquivo ?? '';
    edicoesSalvas     = estado.edicoes ?? {};

    //aplicarEdicoes(estado.edicoes ?? {});
    renderizarTabela(dadosOriginais);

    const quando = estado.salvoEm ? new Date(estado.salvoEm).toLocaleString('pt-BR') : '';
    statusImportacao.textContent =
        `Sessão restaurada: ${dadosOriginais.length} linha(s)` +
        (nomeArquivoAtual ? ` de "${nomeArquivoAtual}"` : '') +
        (quando ? ` — salvo em ${quando}` : '') + '.';
    statusImportacao.className = 'status-importacao ok';
}

//a função abaixo é só para apagar os arquivos caso o usuário deseje
const botaoLimpar = document.getElementById('botaoLimpar');

botaoLimpar.addEventListener('click', async () => {
    if(!confirm('Apagar os dados salvos neste navegador ? A planilha carregada será removida.')) 
        {
            return;
        }
    
    await apagarEstado();
    dadosOriginais =[];
    cabecalhosArquivo = [];
    nomeArquivoAtual = '';
    cabecalhoTabela.innerHTML = '';
    botaoExportar.disabled = true;
    montarCabecalho();
    statusImportacao.textContent = 'Dados salvos apagados.';
    statusImportacao.className = 'status-importacao';
});