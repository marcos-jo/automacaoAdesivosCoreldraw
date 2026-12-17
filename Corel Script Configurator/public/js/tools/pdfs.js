import { EncryptedPDFError } from "/vendor/pdf-lib/pdf-lib.js";
import { PDFDocumentSessions } from "./pdf-document-sessions.js";
import { mostrarMensagemPDF } from "./pdf-feedback.js";
import { abrirRecorte } from "./pdf-crop.js";
import { JanelaMontagem } from "./pdf-imposition-ui.js";
import { imageNames, imageDestination, exportImages } from "./pdf-image-export.js";
import { renderPDFInterface } from "./pdf-interface.js";
import { PDFPreview } from "./pdf-preview.js";

import { PDFMiniaturas } from "./pdf-thumbnails.js";
import { PDFProtecao } from "./pdf-protection.js";
import { PDFDocumentoVisual } from "./pdf-visual-document.js";
import { PDFInformacoesDocumento } from "./pdf-document-info.js";
import { PDFRedimensionarUI } from "./pdf-resize-ui.js";
import { PDFRedimensionarSessao } from "./pdf-resize-session.js";
import { PDFImpressaoSessao } from "./pdf-print-session.js";
import { PDFImpressaoUI } from "./pdf-print-ui.js";
import { PDFControlesVisualizacao } from "./pdf-view-controls.js";
import { ordemMoverPaginas } from "./pdf-page-selection.js";
import { PDFAcoesPaginas } from "./pdf-page-actions.js";
import { PDFPaineis } from "./pdf-panel-layout.js";
import { JanelaExportacao } from "../app/export-dialog.js";
import { agruparDimensoes } from "./pdf-dimension-groups.js";
import { salvarArquivoPDF } from "../app/save-file.js";
import { informarDocumento, instalarImportacaoDesktop } from "../app/desktop-client.js";

import { salvarPaginasSelecionadas } from "./pdf-editor.js";

import { renderUnirPDFs } from "./pdf-merge.js";

import { PDFWorkspace } from "./pdf-workspace.js";

export function renderPDFs(app = document.getElementById("app"), { exportacao = null, imprimirMontagem = null, areaImprimivel = null } = {}) {

    const raiz = renderPDFInterface(app, () => {
        if (!ocupado && documento && ferramentaAtiva()) {
            if (sessaoResize?.ativa) sessaoResize.reexibir().catch(erro => { mostrarMensagemPDF(status, erro); });
            else mostrarPagina(paginaDesejada);
        }
    });
    const removerImportacaoDesktop = instalarImportacaoDesktop(raiz, { iniciar: () => iniciarOperacao(), finalizar: () => definirOcupado(false),
        conferencia:{iniciar:(files,cancel)=>uniao.iniciarImportacao(files,cancel),etapa:(index,state)=>uniao.etapaImportacao(index,state),
            arquivo:(index,file)=>uniao.receberArquivo(index,file),concluir:()=>uniao.concluirImportacao(),
            falhar:index=>uniao.falharImportacao(index),cancelar:()=>uniao.cancelarImportacao()} });

    // Cada instância guarda seus elementos, inclusive durante tarefas assíncronas.
    const elementos = new Map(
        [...app.querySelectorAll("[id]")].map(elemento => ["#" + elemento.id, elemento])
    );
    const buscar = seletor => elementos.get(seletor);

    const arquivoInput = buscar("#pdf-arquivo");

    const status = buscar("#pdf-status");
    const resumo = new PDFInformacoesDocumento(buscar);
    const visualizacao = buscar("#pdf-visualizacao");
    const informacoes = buscar("#pdf-informacoes");
    const detalhes = buscar("#pdf-detalhes");
    const janelaExportacao = exportacao || new JanelaExportacao(raiz);

    //---------------------------------
    // Controle dos botões de páginas
    //---------------------------------

    // A raiz é própria desta instância; #app permanece na página.
    raiz.addEventListener("click", (evento) => {

        const botao = evento.target.closest("button");

        if (!botao) return;

        if (botao.id?.startsWith("pdf-ferramenta-") && botao.id !== "pdf-ferramenta-redimensionar" && sessaoResize?.ativa) {
            interfaceResize.invalidar();
        }

        if (
            botao.id !== "pdf-extrair" &&
            botao.id !== "pdf-excluir"
        ) {
            return;
        }

        evento.preventDefault();

        console.log("Botão PDF clicado:", botao.id);

        if (!documento) {

            status.textContent =
                "Abra um PDF antes de utilizar esta ferramenta.";

            return;

        }

        const operacao = botao.id === "pdf-extrair"
            ? "extrair"
            : "excluir";

        processarPaginas(operacao);

    });

    let documento = null;
    let paginaDesejada = 1;
    let rotacoes = new Map();
    let encerrada = false;
    let suspensa = false;

    //---------------------------------
    // Documento de trabalho
    //---------------------------------

    let protecao;
    let workspace = new PDFWorkspace(() => protecao?.atualizar());
    const sessoes = new PDFDocumentSessions();
    let sessaoDocumento = sessoes.create(workspace);
    protecao = new PDFProtecao(raiz, workspace, window, () => sessoes.pending().length > 0);
    let ocupado = false;
    let fimOperacao = Promise.resolve();
    let concluirOperacao;
    let sessaoResize, interfaceResize, sessaoImpressao, interfaceImpressao;
    const previa = new PDFPreview(visualizacao);
    const controlesVisualizacao = new PDFControlesVisualizacao(buscar, previa,
        () => sessaoResize?.ativa ? sessaoResize.reexibir() : mostrarPagina(paginaDesejada),
        () => !ocupado && !!documento && !sessaoImpressao?.ativa && ferramentaAtiva());
    const paineis = new PDFPaineis(buscar);
    const modalPrevia = new PDFPreview(buscar("#pdf-impressao-previa"));
    const miniaturas = new PDFMiniaturas(buscar("#pdf-miniaturas"), numero => {
        if (!ocupado && ferramentaAtiva()) mostrarPagina(numero);
    }, (origem, destino, grupo) => moverPagina(origem, destino, null, grupo));
    miniaturas.selecao = sessaoDocumento.selection;
    const acoesPaginas = new PDFAcoesPaginas(raiz, miniaturas, {
        duplicar: duplicarSelecionadas,
        excluir: () => processarPaginas("excluir", miniaturas.selecao.numeros())
    });

    const uniao = renderUnirPDFs(app, adicionarAoDocumento, () => !!workspace.pdf);
    sessaoResize = new PDFRedimensionarSessao({
        get workspace() { return workspace; }, previa, ativa: ferramentaAtiva,
        documento: () => documento, mostrarOriginal: () => mostrarPagina(sessaoDocumento.page, { propagarErro: true }),
        rotulo: texto => { buscar("#pdf-pagina-atual").textContent = texto; },
        iniciar: () => iniciarOperacao(true), liberar: () => definirOcupado(false),
        atualizar: () => definirOcupado(ocupado),
        aplicar: async (preparacao, candidato) => {
            const anterior = workspace.capturarEstado();
            try {
                if (!workspace.aplicarRedimensionamento(preparacao)) return;
                await atualizarVisualizacaoWorkspace({ preservarPaginas: true, candidatoPreparado: candidato,
                    invalidarIds: new Set(preparacao.alteradas) });
                status.textContent = "Páginas redimensionadas. Alterações ainda não exportadas.";
            } catch (erro) { workspace.restaurarEstado(anterior); throw erro; }
        }
    });
    interfaceResize = new PDFRedimensionarUI(buscar, {
        contexto: () => ({ total: documento?.numPages || 0, atual: sessaoDocumento.page, revisao: workspace.revisao, dimensoes: documento?.obterDimensoes?.() || [] }),
        interpretar: interpretarPaginas,
        prever: config => sessaoResize.prever(config),
        cancelar: () => sessaoResize.cancelar(), aplicar: () => sessaoResize.aplicar(),
        exportarImagem: () => abrirExportacao('png')
    });
    sessaoImpressao = new PDFImpressaoSessao({
        get workspace() { return workspace; }, previa, modalPrevia, ativa: ferramentaAtiva,
        podeAbrir: () => !ocupado && !!documento && !sessaoResize.ativa && !sessaoImpressao.ativa,
        iniciar: () => iniciarOperacao(true), liberar: () => definirOcupado(false), atualizar: () => definirOcupado(ocupado),
        progresso: texto => { interfaceImpressao?.mensagem(texto); status.textContent = texto; },
        aplicar: async (preparacao, candidato) => {
            const anterior = workspace.capturarEstado();
            try {
                workspace.aplicarCopiaImpressao(preparacao);
                if (!await atualizarVisualizacaoWorkspace({ candidatoPreparado: candidato, reiniciarSelecao: true })) throw new Error("Não foi possível adotar a visualização da cópia.");
                status.textContent = "Cópia proposta para impressão aplicada. Confira no leitor/RIP e use Salvar cópia (_IMPRESSAO). Validade da assinatura não preservada.";
            } catch (erro) {
                workspace.restaurarEstado(anterior);
                try { await atualizarVisualizacaoWorkspace(); }
                catch { previa.limparCanvas(); }
                throw erro;
            }
        }
    });
    interfaceImpressao = new PDFImpressaoUI(buscar, sessaoImpressao, interpretarPaginas);

    buscar('#pdf-recortar').addEventListener('click', async () => {
        if (!documento || !iniciarOperacao()) return;
        try {
            await abrirRecorte({workspace, previa, numero:sessaoDocumento.page, raiz, aplicar:async (preparacao,opcoes) => {
                const anterior=workspace.capturarEstado();
                try {
                    workspace.aplicarRecorte(preparacao,opcoes);
                    if (!await atualizarVisualizacaoWorkspace({preservarPaginas:true,invalidarIds:new Set([workspace.obterPaginas()[sessaoDocumento.page-1].id])})) throw Error('Não foi possível atualizar a prévia.');
                    status.textContent='Página recortada. Alterações ainda não exportadas.';
                } catch(erro) { workspace.restaurarEstado(anterior); await atualizarVisualizacaoWorkspace(); throw erro; }
            }});
        } catch(erro) { mostrarMensagemPDF(status, erro); }
        finally { definirOcupado(false); }
    });

    function ferramentaAtiva() {
        return !encerrada && !suspensa && app.querySelector("#pdf-ferramenta") === raiz;
    }

    function definirOcupado(valor) {
        ocupado = valor;
        const bloqueado = valor || !!sessaoResize?.ativa || !!sessaoImpressao?.ativa;
        arquivoInput.disabled = bloqueado;

        arquivoInput.closest('label').hidden = false;
        informacoes.disabled = bloqueado || !documento;

        for (const id of ["pdf-girar-esquerda", "pdf-girar-direita", "pdf-extrair", "pdf-excluir"]) {
            buscar("#" + id).disabled = bloqueado || !documento;
        }

        buscar("#pdf-anterior").disabled = bloqueado || !documento || sessaoDocumento.page <= 1;
        buscar("#pdf-proxima").disabled = bloqueado || !documento || sessaoDocumento.page >= documento.numPages;
        uniao.definirOcupado(bloqueado);
        miniaturas.definirOcupado(bloqueado);
        buscar("#pdf-paginas-acoes").disabled = bloqueado || !documento;
        if (bloqueado) acoesPaginas.fechar(false);
        interfaceResize?.atualizarEstado({ ocupado: valor || !!sessaoImpressao?.ativa, ativa: !!sessaoResize?.ativa, aplicando: !!sessaoResize?.aplicando });
        buscar("#pdf-assinaturas-resolver").disabled = bloqueado || !documento;
        interfaceImpressao?.atualizar();
        atualizarControlesOrdem();
        atualizarBotaoSalvar();
        informarDocumento({ pending: sessoes.pending().length > 0, busy: valor });
        if (!valor) {
            const concluir = concluirOperacao;
            concluirOperacao = null;
            concluir?.();
        }
    }

    function iniciarOperacao(permitirPrevia = false) {
        if (ocupado || !permitirPrevia && (sessaoResize?.ativa || sessaoImpressao?.ativa) || protecao.confirmacao || !ferramentaAtiva()) return false;
        fimOperacao = new Promise(resolve => { concluirOperacao = resolve; });
        // Uma navegação pendente não deve trocar a página durante a edição.
        previa.invalidar();
        definirOcupado(true);
        return true;
    }

    function atualizarControlesOrdem() {
        const bloqueado = ocupado || !!sessaoResize?.ativa || !!sessaoImpressao?.ativa;
        const selecionadas = miniaturas.selecao.numeros(), inicio = selecionadas.length > 1 ? selecionadas[0] : sessaoDocumento.page;
        const maximo = Math.max(1, (documento?.numPages || 1) - Math.max(0, selecionadas.length - 1));
        buscar("#pdf-mover-cima").disabled = bloqueado || !documento || inicio <= 1;
        buscar("#pdf-mover-baixo").disabled = bloqueado || !documento || inicio >= maximo;
        buscar("#pdf-mover-destino").disabled = bloqueado || !documento || documento.numPages < 2;
        buscar("#pdf-mover-aplicar").disabled = bloqueado || !documento || documento.numPages < 2;
        buscar("#pdf-mover-destino").max = maximo;
    }

    function moverParaPosicao() {
        if (ocupado || !documento || !ferramentaAtiva()) return;
        const entrada = buscar("#pdf-mover-destino");
        const texto = entrada.value.trim();
        const destino = Number(texto);
        if (!texto || !Number.isSafeInteger(destino) || destino < 1 || destino > documento.numPages) {
            status.textContent = `Informe uma posição inteira entre 1 e ${documento.numPages}.`;
            entrada.setAttribute("aria-invalid", "true");
            entrada.focus();
            return;
        }
        entrada.setAttribute("aria-invalid", "false");
        moverPagina(sessaoDocumento.page, destino, buscar("#pdf-mover-aplicar"));
    }

    buscar("#pdf-mover-aplicar").addEventListener("click", moverParaPosicao);
    buscar("#pdf-mover-destino").addEventListener("keydown", evento => {
        if (evento.key === "Enter") { evento.preventDefault(); moverParaPosicao(); }
    });

    async function moverPagina(origem, destino, controle = null, grupo = null) {
        if (!documento || !iniciarOperacao()) return;
        const anterior = workspace.capturarEstado();
        const paginaAnterior = sessaoDocumento.page;
        try {
            const escolhidas = grupo?.paginas || miniaturas.selecao.numeros();
            const numeros = escolhidas.length > 1 || escolhidas.includes(origem) ? escolhidas : [origem];
            const ordem = ordemMoverPaginas(workspace.getTotalPaginas(), numeros, destino, grupo?.divisoria);
            const resultado = { alterada: await workspace.reordenarPaginas(ordem), ordem };
            if (!resultado.alterada) return;
            // A permutação conserva a identidade da página exibida, inclusive se
            // outra página tiver sido arrastada para antes/depois dela.
            sessaoDocumento.page = resultado.ordem.indexOf(paginaAnterior) + 1;
            if (await atualizarVisualizacaoWorkspace({ reutilizar: true })) {
                buscar("#pdf-selecao-paginas").value = "";
                status.textContent = numeros.length > 1 ? `${numeros.length} páginas movidas em grupo. Alterações ainda não exportadas.` : `Página ${origem} movida para ${destino}. Alterações ainda não exportadas.`;
            }
        } catch (erro) {
            workspace.restaurarEstado(anterior);
            sessaoDocumento.page = paginaAnterior;
            console.error(erro);
            status.textContent = "Não foi possível mover a página: " + erro.message;
        } finally {
            definirOcupado(false);
            if (controle && ferramentaAtiva()) {
                if (!controle.disabled) controle.focus();
                else miniaturas.focarSelecionada();
            }
        }
    }

    buscar("#pdf-mover-cima").addEventListener("click", () => {
        const selecionadas = miniaturas.selecao.numeros();
        moverPagina(sessaoDocumento.page, (selecionadas.length > 1 ? selecionadas[0] : sessaoDocumento.page) - 1, buscar("#pdf-mover-cima"));
    });
    buscar("#pdf-mover-baixo").addEventListener("click", () => {
        const selecionadas = miniaturas.selecao.numeros();
        moverPagina(sessaoDocumento.page, (selecionadas.length > 1 ? selecionadas[0] : sessaoDocumento.page) + 1, buscar("#pdf-mover-baixo"));
    });

    async function adicionarAoDocumento(arquivos, nomeArquivo, { novo = false, ajuste = "original", fontes = null } = {}) {
        if (!iniciarOperacao()) {
            throw new Error("Aguarde a operação atual terminar.");
        }

        const anterior = workspace.capturarEstado();
        const paginaAnterior = sessaoDocumento.page;
        let publicada = null;
        const vigente = () => {
            const versao = publicada || anterior;
            return workspace.pdf === versao.pdf && workspace.revisao === versao.revisao;
        };

        status.textContent = "Adicionando PDFs ao documento...";

        try {
            if (novo && (!await protecao.confirmarDescarte() || !ferramentaAtiva())) return false;
            if (!vigente()) return false;
            const adicionadas = await workspace.adicionarArquivos(arquivos, nomeArquivo, { substituir: novo, fontes, ajuste });
            publicada = workspace.capturarVersao();
            if (novo) sessaoDocumento.page = 1;
            if (ajuste !== "original") {
                if (!["ajustar", "preencher"].includes(ajuste)) throw new Error("Ajuste de combinação inválido.");
                // O motor já validado transforma páginas vetorialmente. A orientação
                // visual define A4 retrato/paisagem e inclui o documento anterior.
                const grupos = { retrato: [], paisagem: [] };
                workspace.pdf.getPages().forEach((page, index) => {
                    const box = page.getCropBox(), girada = Math.abs(page.getRotation().angle % 180) === 90;
                    const largura = girada ? box.height : box.width, altura = girada ? box.width : box.height;
                    grupos[largura > altura ? "paisagem" : "retrato"].push(index + 1);
                });
                for (const [orientacao, paginas] of Object.entries(grupos)) {
                    if (!paginas.length) continue;
                    const paisagem = orientacao === "paisagem";
                    const preparacao = await workspace.prepararRedimensionamento({ paginas, modo: ajuste, largura: paisagem ? 297 : 210, altura: paisagem ? 210 : 297 });
                    if (!vigente()) return false;
                    workspace.aplicarRedimensionamento(preparacao);
                    publicada = workspace.capturarVersao();
                }
            }
            const atualizada = await atualizarVisualizacaoWorkspace({ reiniciarSelecao: novo });
            if (!vigente()) return false;
            if (atualizada) {
                status.textContent = `${adicionadas} página(s) adicionada(s). Alterações ainda não exportadas.`;
            }
            return adicionadas;
        } catch (erro) {
            if (erro.codigo === "PDF_UNIAO_OBSOLETA" || !vigente()) return false;
            workspace.restaurarEstado(anterior);
            sessaoDocumento.page = paginaAnterior;
            status.textContent = "Não foi possível adicionar os PDFs: " + erro.message;
            throw erro;
        } finally {
            definirOcupado(false);
        }
    }

    arquivoInput.addEventListener("change", event => {
        const arquivos = event.detail?.files || Array.from(arquivoInput.files || []);
        arquivoInput.value = "";
        if(arquivos.some(file=>/\.docx?$/i.test(file.name))) {
            status.textContent="Para converter Word localmente, use o aplicativo Desktop. Nenhum arquivo da seleção foi importado.";
            return;
        }
        // Word já convertido acompanha o lote como PDF, com relatório para conferência.
        if (arquivos.length > 1 || arquivos.some(file=>file.wordReport) || arquivos.length === 1 && !/\.pdf$/i.test(arquivos[0].name)) void uniao.abrir(arquivos);
        else abrirArquivo(arquivos[0], { leituraProtegida: !!event.detail?.files }).catch(()=>{});
    });
    let geracaoAberturaInterface = 0;
    async function abrirArquivo(arquivo, { leituraProtegida = false } = {}) {
        if (!arquivo || !iniciarOperacao()) return false;

        const tentativa = ++geracaoAberturaInterface;
        const anterior = workspace.capturarEstado();
        const paginaAnterior = sessaoDocumento.page;
        let geracao = workspace.geracaoAbertura, versao = workspace.capturarVersao();
        const vigente = () => tentativa === geracaoAberturaInterface && geracao === workspace.geracaoAbertura
            && versao.pdf === workspace.pdf && versao.revisao === workspace.revisao;

        try {
            if (!await protecao.confirmarDescarte() || !ferramentaAtiva()) return false;
            if (!vigente()) return false;
            status.textContent = "Analisando PDF...";
            const abertura = workspace.abrir(arquivo);
            geracao = workspace.geracaoAbertura;
            const publicada = await abertura;
            if (tentativa !== geracaoAberturaInterface || geracao !== workspace.geracaoAbertura) return false;
            versao = publicada;
            if (!vigente()) return false;
            sessaoDocumento.page = 1;

            if (await atualizarVisualizacaoWorkspace({ reiniciarSelecao: true, vigente }) && vigente()) {
                detalhes.hidden = true;
                informacoes.setAttribute("aria-expanded", "false");
                status.textContent = "PDF carregado.";
                try { workspace.exigirEdicaoPermitida("editar ou exportar"); }
                catch (erro) { if (erro.codigo === "PDF_XREF_INCOMPATIVEL") mostrarMensagemPDF(status, erro, { operacao: 'Abrir PDF' }); }
            }
            return vigente();
        } catch (erro) {
            if (erro.codigo === "PDF_ABERTURA_OBSOLETA" || !vigente()) return false;
            workspace.restaurarEstado(anterior);
            sessaoDocumento.page = paginaAnterior;
            if (leituraProtegida && (erro instanceof EncryptedPDFError || erro.message === new EncryptedPDFError().message)) {
                status.textContent = "PDF protegido. Confira as opções de leitura.";
                definirOcupado(false);
                await uniao.abrir([arquivo]);
                return false;
            }
            console.error(erro);
            mostrarMensagemPDF(status, erro, { operacao: 'Abrir PDF' });
            throw erro;
        } finally {
            if (tentativa === geracaoAberturaInterface) definirOcupado(false);
        }
    }

    async function mostrarPagina(numero, { propagarErro = false, vigente = () => true } = {}) {
        if (!documento || !ferramentaAtiva()) return;
        const visualAtual = sessoes.visualGuard();
        const origemVigente = vigente;
        vigente = () => visualAtual() && origemVigente();
        paginaDesejada = numero;
        const pdf = documento;
        const versaoRolagem = miniaturas.versaoRolagem;
        try {
            const exibida = await previa.mostrar(numero, rotacoes.get(numero) || 0, { vigente });
            if (!exibida || !ferramentaAtiva() || pdf !== documento || !vigente()) return;
            controlesVisualizacao.paginaExibida(pdf.obterChaveMiniatura?.(numero) ?? numero, pdf.fonte || pdf);
            sessaoDocumento.page = numero;
            atualizarControlesOrdem();
            buscar("#pdf-pagina-atual").textContent = numero + " / " + pdf.numPages;
            buscar("#pdf-anterior").disabled = ocupado || !!sessaoImpressao?.ativa || numero === 1;
            buscar("#pdf-proxima").disabled = ocupado || !!sessaoImpressao?.ativa || numero === pdf.numPages;
            miniaturas.selecionar(numero, { versaoRolagem });
        } catch (erro) {
            if (!ferramentaAtiva() || !vigente()) return;
            if (propagarErro) throw erro;
            console.error(erro);
            status.textContent = "Erro ao visualizar a página.";
        }
    }

    //---------------------------------
    // Atualizar PDF após alterações
    //---------------------------------

    async function atualizarVisualizacaoWorkspace({ reutilizar = false, preservarPaginas = reutilizar, candidatoPreparado = null, invalidarIds = new Set(), reiniciarSelecao = false, vigente = () => true } = {}) {

        const anterior = documento;
        if (reutilizar && anterior instanceof PDFDocumentoVisual) {
            try {
                const novo = anterior.atualizar(workspace);
                if (!await previa.atualizarDocumento(novo) || !ferramentaAtiva()) return false;
                documento = novo;
                rotacoes.clear();
                await mostrarPagina(sessaoDocumento.page, { propagarErro: true });
                await miniaturas.atualizarDocumento(novo, sessaoDocumento.page);
                resumo.atualizar(novo.obterDimensoes(), workspace.nomeArquivo, workspace.obterResumoAssinaturas());
                atualizarBotaoSalvar();
                return true;
            } catch {
                // Fonte incompatível ou falha de render: mantém o caminho completo
                // como alternativa, sem publicar índices antigos sobre bytes novos.
                documento = anterior;
                await previa.atualizarDocumento(anterior);
            }
        }

        if (!ferramentaAtiva()) return false;
        const candidato = candidatoPreparado || await previa.preparar(await workspace.obterBytesVisualizacao());
        if (!candidato) return false;
        let adotada = false;
        try {
            if (!vigente()) return false;
            const novoDocumento = await PDFDocumentoVisual.criar(candidato.documento, workspace,
                preservarPaginas ? anterior : null, invalidarIds);
            candidato.documento = novoDocumento;

            if (!ferramentaAtiva() || !vigente()) return false;

            const selecionada = Math.min(sessaoDocumento.page, novoDocumento.numPages);
            // Só destrói a fonte antiga depois de validar a renderização nova.
            if (!await previa.previsualizar(novoDocumento, selecionada, { vigente }) || !ferramentaAtiva() || !vigente()) return false;
            await miniaturas.limpar({ preservarCache: preservarPaginas });
            if (!vigente()) return false;
            miniaturas.invalidarIdentidades(invalidarIds);
            if (!ferramentaAtiva() || !await previa.adotar(candidato, { preservarCanvas: true, vigente }) || !vigente()) return false;
            documento = novoDocumento;
            adotada = true;
            if (reiniciarSelecao) miniaturas.selecao.limpar();

            // As rotações já estão no workspace; não aplicá-las novamente.
            rotacoes.clear();

            resumo.atualizar(novoDocumento.obterDimensoes(), workspace.nomeArquivo, workspace.obterResumoAssinaturas());

            //---------------------------------
            // Atualiza a página selecionada
            //---------------------------------

            sessaoDocumento.page = Math.min(
                sessaoDocumento.page,
                documento.numPages
            );

            raiz.classList.toggle("pdf-com-documento", true);
            buscar("#pdf-painel-miniaturas").hidden = false;
            if (preservarPaginas) await miniaturas.atualizarDocumento(documento, sessaoDocumento.page);
            else miniaturas.definirDocumento(documento, selecionada, previa.container.querySelector("canvas"));
            await mostrarPagina(sessaoDocumento.page, { propagarErro: true, vigente });

            if (!vigente()) return false;
            atualizarBotaoSalvar();

            return true;

        } finally {
            if (!adotada) await previa.descartar(candidato);
        }

    }

    buscar("#pdf-anterior").addEventListener("click", () => {
        if (!ocupado && documento && sessaoDocumento.page > 1) {
            miniaturas.selecao.clicar(sessaoDocumento.page - 1);
            mostrarPagina(sessaoDocumento.page - 1);
        }
    });

    buscar("#pdf-proxima").addEventListener("click", () => {
        if (!ocupado && documento && sessaoDocumento.page < documento.numPages) {
            miniaturas.selecao.clicar(sessaoDocumento.page + 1);
            mostrarPagina(sessaoDocumento.page + 1);
        }
    });

    informacoes.addEventListener("click", () => {
        detalhes.hidden = !detalhes.hidden;
        informacoes.setAttribute("aria-expanded", String(!detalhes.hidden));
    });

    //---------------------------------
    // Atualiza botão Salvar cópia
    //---------------------------------

    function atualizarBotaoSalvar() {

        buscar("#pdf-salvar-copia").disabled =
            ocupado || !!sessaoResize?.ativa || !!sessaoImpressao?.ativa || !workspace.pdf;

    }


    //---------------------------------
    // Girar página no workspace
    //---------------------------------

    async function girarPagina(graus) {

        if (!documento || !iniciarOperacao()) return;
        const anterior = workspace.capturarEstado();
        let aplicada = false;

        try {

            //---------------------------------
            // Aplica no documento de trabalho
            //---------------------------------

            workspace.girarPagina(
                sessaoDocumento.page,
                graus
            );
            aplicada = true;

            status.textContent =
                "Atualizando rotação...";

            //---------------------------------
            // Atualiza a pré-visualização
            //---------------------------------

            await atualizarVisualizacaoWorkspace({ reutilizar: true });

            status.textContent =
                "Página girada. Alterações ainda não exportadas.";

        } catch (erro) {

            if (aplicada) {
                workspace.girarPagina(sessaoDocumento.page, -graus);
                workspace.restaurarEstado(anterior);
            }
            console.error(erro);

            mostrarMensagemPDF(status, erro, { operacao: 'Girar página' });

        } finally {

            definirOcupado(false);

        }

    }

    //---------------------------------
    // Botões de rotação
    //---------------------------------

    buscar("#pdf-girar-esquerda")
        .addEventListener("click", () => {

            girarPagina(-90);

        });


    buscar("#pdf-girar-direita")
        .addEventListener("click", () => {

            girarPagina(90);

        });


    //---------------------------------
    // Exportar PDF modificado
    //---------------------------------

    buscar("#pdf-salvar-copia").addEventListener("click", () => abrirExportacao());
    function abrirExportacao(formatoInicial = 'pdf') {
        if (!documento || buscar("#pdf-salvar-copia").disabled || !ferramentaAtiva()) return;
        try { workspace.exigirEdicaoPermitida("exportar documento"); }
        catch (erro) { mostrarMensagemPDF(status, erro); return; }
        const assinaturas = workspace.obterResumoAssinaturas(), preparo = workspace.preparoImpressao;
        const fmt = n => n.toLocaleString("pt-BR", { maximumFractionDigits:2 });
        const diagnostico = agruparDimensoes(documento.obterDimensoes()), grupos = diagnostico.grupos;
        const dimensoes = grupos.slice(0,4).map(g => `${fmt(g.largura)} × ${fmt(g.altura)} mm (${g.paginas.length} páginas)`).join("; ") + (grupos.length > 4 ? `; e mais ${grupos.length - 4} grupos. Consulte Informações.` : "");
        const avisos = [...diagnostico.avisos];
        if (diagnostico.orientacoesDiferentes) avisos.push(diagnostico.detalhesOrientacoes);
        avisos.push("Cores, sangrias e resolução efetiva das imagens não verificadas.");
        if (preparo) avisos.push("Nas páginas rasterizadas do preparo, texto e vetores tornaram-se imagem RGB sobre branco, sem texto pesquisável; cores/transparências podem diferir no RIP. A cópia não preserva a validade da assinatura. Confira com o original em leitor confiável e no RIP.");
        else if (assinaturas.fontes.length) avisos.push("As origens possuem campos/estruturas de assinatura. Reescrever ou editar o PDF pode invalidar assinaturas; validade criptográfica não verificada.");
        janelaExportacao.abrir({ nome:workspace.obterNomeExportacao(), impressao:assinaturas.preparada,
            modalidade: assinaturas.preparada ? "Cópia preparada para impressão" : "Documento de trabalho",
            resumo:`${documento.numPages} página(s)`, dimensoes,
            formatoInicial, imagens:{total:documento.numPages,atual:sessaoDocumento.page,selecionadas:miniaturas.selecao.numeros(),exportar:exportarImagens},
            estado:workspace.alterado ? "Alterações ainda não exportadas" : "Sem alterações pendentes", avisos:avisos.join("\n")
        }, exportarDocumento, raiz);
    }

    async function exportarImagens(config,{signal,progress}) {
        if(!workspace.pdf||!iniciarOperacao())throw Error('Conclua a operação atual antes de exportar imagens.');
        let destination;
        try {
            const names=imageNames(config.base,config.pages,config.format);
            destination=await imageDestination({base:config.base,format:config.format,names});
            if(signal.aborted)throw new DOMException('Exportação cancelada','AbortError');
            const bytes=await workspace.obterBytes();
            const result=await exportImages(bytes,config,{signal,progress,destination});
            status.textContent=`${result.count} imagem(ns) exportada(s) em ${result.location}. PDF preservado.`;
            return result;
        } catch(error) {
            await destination?.cancel().catch(()=>{});
            status.textContent=signal.aborted||error.name==='AbortError'?'Exportação de imagens cancelada. PDF preservado.':'Não foi possível exportar imagens: '+error.message;
            throw error;
        }
        finally{definirOcupado(false);}
    }
    async function exportarDocumento(nomeExportado, { signal }) {
        if (!workspace.pdf || !iniciarOperacao()) throw new Error("Conclua a operação atual antes de exportar.");

        const pdfAtual = documento;
        const visualAtual = sessoes.visualGuard();

        status.textContent =
            "Gerando cópia PDF...";

        try {

            //---------------------------------
            // Obtém o PDF atualizado
            //---------------------------------

            await sessoes.save(async bytes => {
                if (signal.aborted || encerrada) throw new DOMException("Exportação cancelada", "AbortError");
                await salvarArquivoPDF(bytes, nomeExportado, { signal });
            });

            if (visualAtual() && pdfAtual === documento) {

                status.textContent =
                    "PDF exportado com sucesso.";

            }

        } catch (erro) {

            if (visualAtual() && pdfAtual === documento) {

                if (erro.name === "AbortError") status.textContent = "Exportação cancelada. Documento preservado.";
                else mostrarMensagemPDF(status, erro, { operacao: 'Exportar PDF' });

            }
            throw erro;

        } finally {

            definirOcupado(false);

        }

    }

    //---------------------------------
    // Interpretar seleção de páginas
    //---------------------------------

    function interpretarPaginas(texto, total) {

        if (!texto.trim()) {
            throw new Error(
                "Informe as páginas desejadas."
            );
        }

        const selecionadas = new Set();

        const partes = texto.split(",");

        for (const parte of partes) {

            const trecho = parte.trim();

            const correspondencia = trecho.match(
                /^(\d+)(?:\s*-\s*(\d+))?$/
            );

            if (!correspondencia) {
                throw new Error(
                    `Seleção inválida: ${trecho}`
                );
            }

            const inicio = Number(correspondencia[1]);

            const fim = correspondencia[2]
                ? Number(correspondencia[2])
                : inicio;

            if (
                !Number.isSafeInteger(inicio) ||
                !Number.isSafeInteger(fim) ||
                inicio < 1 ||
                fim < inicio ||
                fim > total
            ) {
                throw new Error(
                    `Intervalo inválido: ${trecho}. ` +
                    `Este PDF possui ${total} páginas.`
                );
            }

            for (let numero = inicio; numero <= fim; numero++) {
                selecionadas.add(numero);
            }
        }

        return [...selecionadas].sort((a, b) => a - b);

    }


    //---------------------------------
    // Processar extração e exclusão
    //---------------------------------

    async function duplicarSelecionadas() {
        if (!documento || !iniciarOperacao()) return;
        const anterior = workspace.capturarEstado(), selecionadas = new Set(miniaturas.selecao.ids), paginaAnterior = sessaoDocumento.page;
        try {
            const novas = await workspace.duplicarPaginas(miniaturas.selecao.numeros());
            sessaoDocumento.page = novas[0];
            miniaturas.selecao.ids = new Set(novas.map(n => workspace.obterPaginas()[n - 1].id));
            if (!await atualizarVisualizacaoWorkspace({ preservarPaginas: true })) throw new Error("Não foi possível atualizar a prévia.");
            status.textContent = `${novas.length} página(s) duplicada(s). Alterações ainda não exportadas.`;
        } catch (erro) {
            workspace.restaurarEstado(anterior); sessaoDocumento.page = paginaAnterior; miniaturas.selecao.ids = selecionadas;
            try {
                documento = documento.atualizar(workspace);
                await previa.atualizarDocumento(documento);
                await mostrarPagina(sessaoDocumento.page, { propagarErro: true });
                await miniaturas.atualizarDocumento(documento, sessaoDocumento.page);
            } catch { previa.limparCanvas(); }
            mostrarMensagemPDF(status, erro);
        } finally { definirOcupado(false); if (ferramentaAtiva()) miniaturas.focarSelecionada(); }
    }

    async function processarPaginas(operacao, selecao = null) {

        if (!documento || ocupado || !ferramentaAtiva()) {
            return;
        }

        let paginas;

        try {

            paginas = selecao || interpretarPaginas(
                buscar("#pdf-selecao-paginas").value,
                documento.numPages
            );

            if (
                operacao === "excluir" &&
                paginas.length === documento.numPages
            ) {
                throw new Error(
                    "Não é possível excluir todas as páginas."
                );
            }
            if (selecao && (!paginas.length || !globalThis.confirm(`Excluir ${paginas.length} página(s) selecionada(s) do documento de trabalho?`))) return;

        } catch (erro) {

            mostrarMensagemPDF(status, erro);
            return;

        }

        //---------------------------------
        // Preparar exportação
        //---------------------------------

        const pdfAtual = documento;

        const nomeArquivo =
            buscar("#pdf-nome").textContent;

        const rotacoesAtuais = new Map(rotacoes);

        if (!iniciarOperacao()) return;

        status.textContent = "Gerando novo PDF...";

        try {

            //---------------------------------
            // EXCLUIR: altera o workspace
            //---------------------------------

            if (operacao === "excluir") {
                const identidadeAtual = selecao ? workspace.obterPaginas()[sessaoDocumento.page - 1]?.id : null;
                workspace.excluirPaginas(paginas);
                if (!selecao) miniaturas.selecao.limpar();
                if (selecao) {
                    const novaPosicao = workspace.obterPaginas().findIndex(p => p.id === identidadeAtual);
                    sessaoDocumento.page = novaPosicao < 0 ? Math.min(sessaoDocumento.page, workspace.getTotalPaginas()) : novaPosicao + 1;
                }

                status.textContent =
                    "Atualizando visualização...";

                await atualizarVisualizacaoWorkspace({ preservarPaginas: true });

                buscar("#pdf-selecao-paginas").value = "";

                status.textContent =
                    `${paginas.length} página(s) excluída(s). ` +
                    "Alterações ainda não exportadas.";

            }

            //---------------------------------
            // EXTRAIR: mantém comportamento atual
            //---------------------------------

            else {

                await salvarPaginasSelecionadas(
                    pdfAtual,
                    paginas,
                    operacao,
                    rotacoesAtuais,
                    nomeArquivo
                );

                if (pdfAtual === documento) {

                    status.textContent =
                        `${paginas.length} página(s) extraída(s) com sucesso.`;

                }

            }

        } catch (erro) {

            console.error(erro);

            if (operacao === "excluir" && documento instanceof PDFDocumentoVisual) {
                // A exclusão já foi aplicada. Se o novo PDF.js falhar, manter os
                // índices sincronizados e ocultar o canvas antigo, sem desfazer bytes.
                documento = documento.atualizar(workspace);
                sessaoDocumento.page = Math.min(sessaoDocumento.page, documento.numPages);
                await previa.atualizarDocumento(documento);
                previa.limparCanvas();
                await miniaturas.atualizarDocumento(documento, sessaoDocumento.page);
                resumo.atualizar(documento.obterDimensoes(), workspace.nomeArquivo, workspace.obterResumoAssinaturas());
                buscar("#pdf-pagina-atual").textContent = `${sessaoDocumento.page} / ${documento.numPages}`;
            }
            status.textContent =
                "Erro ao gerar PDF: " + erro.message;

        } finally {

            definirOcupado(false);
            if (selecao && ferramentaAtiva()) miniaturas.focarSelecionada();

        }

    }

    // O gerenciador de abas aguarda este encerramento apenas ao fechar o módulo.
    let encerramento;
    let janelaMontagem;
    let janelaLivreto;
    async function capturarMontagem() {
        if (!iniciarOperacao()) throw Error("Conclua a operação atual.");
        try { return await workspace.obterBytes(); } finally { definirOcupado(false); }
    }
    async function abrirLivreto() {
        if (!workspace.pdf || ocupado) return;
        await janelaMontagem?.close();
        const { JanelaLivreto } = await import("./pdf-booklet-ui.js");
        janelaLivreto ??= new JanelaLivreto(raiz, {snapshot: capturarMontagem});
        await janelaLivreto.open();
    }
    async function abrirMontagem() {
        if (!workspace.pdf || ocupado) return;
        janelaMontagem ??= new JanelaMontagem(raiz, { imprimir: imprimirMontagem, livreto: abrirLivreto, areaImprimivel: areaImprimivel||(()=>null), snapshot: capturarMontagem });
        await janelaMontagem.open();
    }
    function destruir() {
        sessoes.close(sessaoDocumento.id);
        janelaMontagem?.destroy();
        janelaLivreto?.destroy();
        if (!encerramento) {
            encerrada = true;
            removerImportacaoDesktop();

            informarDocumento({ pending: false, busy: false });
            controlesVisualizacao.destruir();
            acoesPaginas.destruir();
            paineis.destruir();
            interfaceResize.destruir();
            interfaceImpressao.destruir();
            protecao.destruir();
            janelaExportacao.fecharDono(raiz);
            if (!exportacao) janelaExportacao.destruir();
            uniao.destruir();
            previa.invalidar();
            encerramento = (async () => {
                await sessaoResize.cancelar();
                await sessaoImpressao.cancelar();
                await modalPrevia.destruir();
                await miniaturas.destruir();
                await previa.destruir();
                documento = null;
            })();
        }
        return encerramento;
    }

    destruir.confirmarSaida = async () => {
        // Uma união/importação em andamento pode criar pendências ao terminar.
        while (ocupado) await fimOperacao;
        if (!ferramentaAtiva()) return false;
        return protecao.confirmarDescarte(sessoes.pending());
    };
    destruir.podeAlternar = () => ![...raiz.querySelectorAll("dialog")].some(dialogo => dialogo.open) && !(janelaExportacao.aberta && janelaExportacao.dono === raiz);
    destruir.estadoTrabalho = () => ({ pending: sessoes.pending().length > 0, busy: ocupado || !destruir.podeAlternar() });
    destruir.temDocumento = () => !!workspace.pdf;
    destruir.prepararPreviaImpressao = async () => {
        if(!workspace.pdf||!ferramentaAtiva()||!iniciarOperacao())throw new Error('Conclua a operação atual antes de preparar a prévia.');
        try{return {bytes:await workspace.obterBytes(),page:sessaoDocumento.page};}
        finally{definirOcupado(false);}
    };
    destruir.fonteImpressao = () => {
        if(!workspace.pdf)return null;
        const dimensoes=documento?.obterDimensoes?.()||[];
        const atual=dimensoes[sessaoDocumento.page-1];
        return atual?{width:atual.largura,height:atual.altura,page:sessaoDocumento.page,pages:workspace.getTotalPaginas(),name:workspace.obterNomeExportacao()}:null;
    };
    destruir.imprimirDocumento = async (state,scale=100) => {
        const bridge=globalThis.window?.desktop4PrintShops;
        if(!bridge?.imprimirDocumento||!workspace.pdf||!ferramentaAtiva()||!iniciarOperacao())throw new Error('Abra um PDF e conclua a operação atual antes de imprimir.');
        try {
            const bytes=await workspace.obterBytes();
            const name=workspace.obterNomeExportacao().replace(/[\x00-\x1f]/g,' ').slice(0,180)||'Documento 4PrintShops';
            return await bridge.imprimirDocumento({session:state.session,revision:state.revision,scale,name,operation:crypto.randomUUID().replaceAll('-','')},bytes);
        } finally {definirOcupado(false);}
    };
    // Um painel, uma fonte visual ativa. Os diálogos e edições em curso retêm seu dono.
    destruir.documentoAtivo = () => sessaoDocumento.id;
    destruir.abrirEmSessao = arquivo => trocarDocumento(null, arquivo);
    destruir.ativarDocumento = id => trocarDocumento(id);

    const arquivoAba = buscar("#pdf-arquivo-aba");
    arquivoAba.addEventListener("change", async () => {
        const arquivo = arquivoAba.files[0];
        arquivoAba.value = "";
        if (!arquivo) return;
        try {
            if (workspace.pdf) await trocarDocumento(null, arquivo);
            else await abrirArquivo(arquivo);
        } catch (erro) { mostrarMensagemPDF(status, erro, { operacao: "Abrir em nova aba" }); }
    });

    function atualizarOutrosDocumentos() {
        const lista = buscar("#pdf-outros-documentos");
        lista.replaceChildren();
        for (const sessao of sessoes.inactive()) {
            const botao = document.createElement("button");
            botao.type = "button";
            botao.textContent = "Fechar " + sessao.workspace.nomeArquivo;
            botao.addEventListener("click", () => fecharInativo(sessao.id));
            const ativar = document.createElement("button");
            ativar.type = "button";
            ativar.textContent = sessao.workspace.nomeArquivo;
            ativar.addEventListener("click", () => trocarDocumento(sessao.id).catch(erro =>
                mostrarMensagemPDF(status, erro, { operacao: "Alternar documento" })));
            lista.append(ativar, botao);
        }
        lista.hidden = !lista.childElementCount;
    }

    async function fecharInativo(id) {
        const alvo = sessoes.get(id);
        if (!alvo || alvo === sessaoDocumento || !destruir.podeAlternar() || !iniciarOperacao()) return;
        try {
            const versao = alvo.workspace.capturarVersao();
            if (alvo.workspace.alterado) {
                const escolha = await protecao.confirmarDescarte([alvo], !!window.desktop4PrintShops?.salvarPDF);
                if (!escolha) return;
                if (escolha === "salvar") {
                    try {
                        await sessoes.save(bytes => salvarArquivoPDF(bytes, alvo.workspace.obterNomeExportacao()), id);
                    } catch (erro) {
                        if (erro.name !== "AbortError") mostrarMensagemPDF(status, erro, { operacao: "Salvar cópia" });
                        return;
                    }
                }
            }
            if (encerrada || sessoes.get(id) !== alvo || alvo.workspace.pdf !== versao.pdf ||
                alvo.workspace.revisao !== versao.revisao) return;
            sessoes.close(id);
            protecao.atualizar();
            atualizarOutrosDocumentos();
        } finally {
            if (!encerrada) definirOcupado(false);
        }
    }

    async function trocarDocumento(id, arquivo) {
        if (id === sessaoDocumento.id) return id;
        if (!destruir.podeAlternar() || !iniciarOperacao()) return false;
        const anterior = sessaoDocumento;
        let destino;
        function vincular(sessao) {
            sessoes.activate(sessao.id);
            sessaoDocumento = sessao;
            workspace = sessao.workspace;
            protecao.workspace = workspace;
            protecao.atualizar();
            controlesVisualizacao.pausar();
            miniaturas.selecao = sessao.selection;
            paginaDesejada = sessao.page;
            documento = null;
            previa.limparCanvas();
            status.textContent = "";
            detalhes.hidden = true;
            informacoes.setAttribute("aria-expanded", "false");
        }
        try {
            if (arquivo) {
                const novo = new PDFWorkspace(() => protecao.atualizar());
                await novo.abrir(arquivo);
                if (encerrada) return false;
                destino = sessoes.create(novo);
            } else {
                destino = sessoes.get(id);
                if (!destino) return false;
            }
            vincular(destino);
            await miniaturas.limpar();
            if (!await atualizarVisualizacaoWorkspace({ vigente: sessoes.visualGuard() }))
                throw new Error("Prévia indisponível.");
            atualizarOutrosDocumentos();
            return destino.id;
        } catch (erro) {
            if (destino && !encerrada) {
                vincular(anterior);
                if (arquivo) sessoes.close(destino.id);
                await miniaturas.limpar();
                if (workspace.pdf) await atualizarVisualizacaoWorkspace({ vigente: sessoes.visualGuard() });
            }
            throw erro;
        } finally {
            if (!encerrada) definirOcupado(false);
        }
    }

    destruir.abrirArquivo = abrirArquivo;
    destruir.adicionarArquivos = adicionarAoDocumento;
    destruir.abrirLeitorExterno = async () => {
        const bridge=globalThis.window?.desktop4PrintShops;
        if(!bridge?.abrirCopiaExterna||!workspace.pdf||!ferramentaAtiva()||!iniciarOperacao())throw new Error('Conclua a operação atual antes de abrir a cópia externa.');
        try {
            const bytes=await workspace.obterBytes();
            const result=await bridge.abrirCopiaExterna(bytes,workspace.obterNomeExportacao());
            status.textContent=result.opened?'Cópia aberta no leitor externo. Documento de trabalho preservado.':'Abertura externa cancelada.';
            return result;
        } catch(erro) {
            mostrarMensagemPDF(status, erro);
            throw erro;
        } finally {
            definirOcupado(false);
        }
    };
    destruir.enviarTesteRetido = async (state,scale=100) => {
        const bridge=globalThis.window?.desktop4PrintShops;
        if(!bridge?.ensaioRetido||!workspace.pdf||!ferramentaAtiva()||!iniciarOperacao())throw new Error('Abra o PDF sintético e conclua a operação atual.');
        try {
            const bytes=await workspace.obterBytes();
            return await bridge.ensaioRetido({kind:'prepare',session:state.session,revision:state.revision,scale},bytes);
        } finally {definirOcupado(false);}
    };
    destruir.menus = () => {
        const comando = (id, titulo, alvo, organizar = false) => {
            const elemento = () => buscar("#" + alvo) || app.querySelector("#" + alvo);
            const exigeDocumento = !["pdf-arquivo", "pdf-uniao-abrir", "pdf-painel-alternar"].includes(alvo);
            return { id, titulo,
                podeExecutar: () => ferramentaAtiva() && (!exigeDocumento || !!documento) && !!elemento() && !elemento().disabled && (!organizar || !buscar("#pdf-paginas-acoes").disabled),
                executar: () => elemento().click() };
        };
        return [
            { id:"arquivo", titulo:"Arquivo", itens:[
                comando("pdf-importar","Importar — Ctrl+O","pdf-arquivo"),

                comando("pdf-adicionar","Combinar arquivos","pdf-uniao-abrir"),
                comando("pdf-salvar-pdf","Salvar como PDF — Ctrl+S","pdf-salvar-copia"),
                comando("pdf-exportar","Exportar — Ctrl+E","pdf-salvar-copia"),
                comando("pdf-informacoes","Informações do documento","pdf-informacoes")
            ] },
            { id:"editar", titulo:"Editar", itens:[
                {id:"pdf-montagem", titulo:"Montagem / Imposição", podeExecutar:()=>!!workspace.pdf&&!ocupado&&ferramentaAtiva(), executar:abrirMontagem},
                {id:"pdf-livreto", titulo:"Livreto grampeado", podeExecutar:()=>!!workspace.pdf&&!ocupado&&ferramentaAtiva(), executar:abrirLivreto},
                comando("pdf-organizar","Organizar páginas","pdf-ferramenta-organizar"),
                comando("pdf-duplicar","Duplicar páginas selecionadas","pdf-duplicar",true),
                comando("pdf-excluir","Excluir páginas selecionadas","pdf-excluir-selecao",true),
                comando("pdf-girar-esquerda","Girar esquerda","pdf-girar-esquerda"),
                comando("pdf-girar-direita","Girar direita","pdf-girar-direita"),
                comando("pdf-mover-cima","Mover seleção para cima","pdf-mover-cima"),
                comando("pdf-mover-baixo","Mover seleção para baixo","pdf-mover-baixo")
            ] },
            { id:"exibir", titulo:"Exibir", itens:[
                comando("pdf-ajustar-pagina","Ajustar página","pdf-zoom-pagina"),
                comando("pdf-ajustar-largura","Ajustar largura","pdf-zoom-largura"),
                comando("pdf-zoom-real","Zoom 100%","pdf-zoom-real"),
                comando("pdf-painel",() => buscar("#pdf-painel-ferramentas").hidden ? "Mostrar ferramentas" : "Ocultar ferramentas","pdf-painel-alternar")
            ] }
        ];
    };
    let posicaoAba;
    destruir.suspender = async () => {
        while (ocupado) await fimOperacao;
        posicaoAba = { x: visualizacao.scrollLeft, y: visualizacao.scrollTop, miniaturas: miniaturas.container.scrollTop };
        suspensa = true; acoesPaginas.fechar(false); controlesVisualizacao.pausar(); paineis.suspensa = true;
        await previa.cancelarRender(); await miniaturas.pausar();
    };
    destruir.retomar = async () => {
        if (encerrada) return;
        suspensa = false; paineis.suspensa = false; paineis.aplicar();
        if (documento) {
            if (sessaoResize.ativa) await sessaoResize.reexibir();
            else await mostrarPagina(paginaDesejada, { propagarErro: true });
        }
        if (posicaoAba) {
            visualizacao.scrollLeft = posicaoAba.x; visualizacao.scrollTop = posicaoAba.y;
            miniaturas.container.scrollTop = posicaoAba.miniaturas;
        }
        miniaturas.retomar();
    };
    return destruir;

}
