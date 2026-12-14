// Executado em Chrome isolado pelo smoke das abas.
export async function verificarPainelSessoes() {
    const { renderPDFs } = await import("/js/tools/pdfs.js");
    const { PDFDocumentoVisual } = await import("/js/tools/pdf-visual-document.js");
    const { PDFDocument, rgb } = await import("/vendor/pdf-lib/pdf-lib.js");
    const root = document.createElement("section");
    document.body.append(root);
    const control = renderPDFs(root);
    const find = selector => root.querySelector(selector);
    const original = PDFDocumentoVisual.prototype.getPage;
    let release;
    async function file(name, count, color) {
        const pdf = await PDFDocument.create();
        for (let i = 0; i < count; i++) pdf.addPage([160, 220]).drawRectangle({width:160,height:220,color});
        return new File([await pdf.save()], name, {type:"application/pdf"});
    }
    function check(label, page, selected, red, thumbs) {
        const canvas = find("#pdf-visualizacao canvas");
        const pixel = canvas?.getContext("2d").getImageData(15,15,1,1).data;
        const selection = [...root.querySelectorAll("[data-pagina][aria-pressed=true]")].map(b => b.dataset.pagina).join(",");
        if (!pixel || pixel[red ? 0 : 2] < 245 || pixel[red ? 2 : 0] > 10 ||
            find("#pdf-pagina-atual").textContent.trim() !== page || selection !== selected ||
            root.querySelectorAll("#pdf-miniaturas button[data-pagina]").length !== thumbs)
            throw Error(label + ": " + [String(pixel),find("#pdf-pagina-atual").textContent,selection,thumbs]);
    }
    try {
        await control.abrirArquivo(await file("A.pdf",3,rgb(1,0,0)));
        const a = control.documentoAtivo();
        check("A inicial","1 / 3","1",true,3);
        const entrada = find("#pdf-arquivo-aba");
        const selecao = new DataTransfer();
        selecao.items.add(await file("B.pdf",2,rgb(0,0,1)));
        entrada.files = selecao.files;
        entrada.dispatchEvent(new Event("change",{bubbles:true}));
        for(let i=0;i<200 && control.estadoTrabalho().busy;i++) await new Promise(r=>setTimeout(r,10));
        const b = control.documentoAtivo();
        if (b === a) throw Error("Seleção não abriu B");

        check("B inicial","1 / 2","1",false,2);
        find("#pdf-proxima").click();
        for(let i=0;i<200 && find("#pdf-pagina-atual").textContent.trim()!=="2 / 2";i++)
            await new Promise(r=>setTimeout(r,10));
        check("B navegada","2 / 2","2",false,2);
        const chord = () => new KeyboardEvent("keydown", {key:"a", ctrlKey:true, bubbles:true, cancelable:true});
        if (!find("#pdf-nome").dispatchEvent(chord())) throw Error("Ctrl+A capturado fora da grade");
        if (find("#pdf-miniaturas").dispatchEvent(chord())) throw Error("Atalho ausente na grade");
        check("Todas de B","2 / 2","1,2",false,2);
        find("#pdf-outros-documentos button").click();
        for(let i=0;i<200 && control.estadoTrabalho().busy;i++) await new Promise(r=>setTimeout(r,10));
        check("A restaurada","1 / 3","1",true,3);
        async function segurarPagina(total, numero) {
            const gate = Promise.withResolvers(), entered = Promise.withResolvers(), returned = Promise.withResolvers();
            release = gate.resolve;
            PDFDocumentoVisual.prototype.getPage = async function(n) {
                if(n===numero && this.numPages===total) {
                    PDFDocumentoVisual.prototype.getPage = original;
                    const page = await original.call(this,n);
                    entered.resolve();
                    await gate.promise;
                    returned.resolve();
                    return page;
                }
                return original.call(this,n);
            };
            find(numero===1 ? "#pdf-anterior" : "#pdf-proxima").click();
            await Promise.race([entered.promise,new Promise((_, reject)=>setTimeout(()=>reject(Error("Render não entrou")),3000))]);
            return async () => { release(); await returned.promise; await new Promise(requestAnimationFrame); };
        }
        const acabar = await segurarPagina(3,2);
        await control.ativarDocumento(b);
        check("B antes da resposta","2 / 2","1,2",false,2);
        await acabar();
        check("B após resposta","2 / 2","1,2",false,2);
        await control.ativarDocumento(a);
        find("#pdf-girar-direita").click();
        for (let i=0;i<200 && control.estadoTrabalho().busy;i++) await new Promise(r=>setTimeout(r,10));
        await control.ativarDocumento(b);
        if (!control.estadoTrabalho().pending || !find("#pdf-alteracoes-pendentes").hidden)
            throw Error("Pendência de A atribuída incorretamente a B");
        const sair = control.confirmarSaida();
        if (!find("#pdf-confirmar-descarte").open || !find("#pdf-confirmar-mensagem").textContent.includes("A.pdf"))
            throw Error("Fechamento sem identificar A");
        find("#pdf-continuar-editando").click();
        if (await sair || !control.estadoTrabalho().pending) throw Error("Cancelamento perdeu A");
        function fecharA() {
            const button = find("#pdf-outros-documentos button:last-child");
            if (button?.textContent !== "Fechar A.pdf") throw Error("Controle de fechamento de A ausente");
            button.click();
            if (!find("#pdf-confirmar-descarte").open || !find("#pdf-confirmar-mensagem").textContent.includes("A.pdf"))
                throw Error("Destino incorreto no fechamento individual");
        }
        fecharA();
        find("#pdf-continuar-editando").click();
        await new Promise(requestAnimationFrame);
        check("B após cancelar fechamento de A","2 / 2","1,2",false,2);
        if (!control.estadoTrabalho().pending || control.documentoAtivo() !== b) throw Error("Cancelamento alterou sessões");
        if (await control.ativarDocumento(a) !== a || find("#pdf-alteracoes-pendentes").hidden)
            throw Error("Edição de A perdida ao cancelar");
        await control.ativarDocumento(b);
        fecharA();
        find("#pdf-descartar-sair").click();
        await new Promise(requestAnimationFrame);
        if (await control.ativarDocumento(a) || control.estadoTrabalho().pending || control.documentoAtivo() !== b)
            throw Error("Descarte não isolado");
        check("B após descartar A","2 / 2","1,2",false,2);
        const c = await control.abrirEmSessao(await file("C.pdf",3,rgb(1,0,0)));
        find("#pdf-girar-direita").click();
        async function settled() {
            for (let i=0;i<300 && control.estadoTrabalho().busy;i++) await new Promise(r=>setTimeout(r,10));
            if (control.estadoTrabalho().busy) throw Error("Operação não terminou");
        }
        await settled();
        await control.ativarDocumento(b);
        let gravado;
        const bridgeOriginal = window.desktop4PrintShops;
        try {
            let aceitar = false;
            window.desktop4PrintShops = {estadoDocumento() {}, salvarPDF: async bytes => {
                if (aceitar) gravado = bytes.slice();
                return {saved: aceitar};
            }};
            for (const salvar of [false,true]) {
                aceitar = salvar;
                find("#pdf-outros-documentos button:last-child").click();
                if (find("#pdf-salvar-fechar").hidden) throw Error("Salvar ausente");
                find("#pdf-salvar-fechar").click();
                await settled();
                if (control.estadoTrabalho().pending === salvar) throw Error("Fechamento incorreto");
                check("B após salvar/cancelar destino de C","2 / 2","1,2",false,2);
            }
        } finally {
            if (bridgeOriginal) window.desktop4PrintShops = bridgeOriginal;
            else delete window.desktop4PrintShops;
        }
        const copia = await PDFDocument.load(gravado);
        if (copia.getPageCount() !== 3 || copia.getPage(0).getRotation().angle !== 90 ||
            await control.ativarDocumento(c)) throw Error("Cópia não corresponde à aba editada");
        const finalizar = await segurarPagina(2,1);
        await control();
        await finalizar();
        if (find("#pdf-visualizacao canvas")) throw Error("Resposta após fechar painel");
    } finally {
        release?.();
        PDFDocumentoVisual.prototype.getPage = original;
        await control();
        root.remove();
    }
    return true;
}
