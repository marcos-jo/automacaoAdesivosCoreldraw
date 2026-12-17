import { PDFNumber, PDFRawStream, PDFArray, PDFDict, PDFName, PDFObjectCopier, PDFPage, PDFRef, PDFString, PDFHexString } from "../../vendor/pdf-lib/pdf-lib.js";

const nome = PDFName.of;
export const chaveCamadas = nome("OCProperties");

export function recusarCamadas() {
    throw Object.assign(new Error("A configuração de camadas deste lote não pode ser preservada na união."), { codigo: "PDF_CAMADAS_INCOMPATIVEIS" });
}

function dicionario(objeto, chaves) {
    if (!(objeto instanceof PDFDict) || objeto.keys().some(k => !chaves.includes(k.decodeText()))) recusarCamadas();
    return objeto;
}

function lista(objeto) {
    if (!(objeto instanceof PDFArray)) recusarCamadas();
    return objeto.asArray();
}

const navegacao = ["Names", "Outlines", "Extensions"];

function texto(valor) {
    if (!(valor instanceof PDFHexString || valor instanceof PDFString)) recusarCamadas();
    return valor.toString();
}

function validarNavegacao(pdf, ids) {
    const catalogo = pdf.catalog;
    const extensoes = dicionario(catalogo.lookup(nome("Extensions")), ["ADBE"]);
    const adobe = dicionario(extensoes.lookup(nome("ADBE")), ["BaseVersion", "ExtensionLevel"]);
    if (adobe.get(nome("BaseVersion")) !== nome("1.7") || String(adobe.get(nome("ExtensionLevel"))) !== "3") recusarCamadas();

    const nomes = dicionario(catalogo.lookup(nome("Names")), ["Dests"]);
    const destinos = dicionario(nomes.lookup(nome("Dests")), ["Kids"]);
    const filhos = lista(destinos.lookup(nome("Kids")));
    if (filhos.length !== 1) recusarCamadas();
    const folha = dicionario(pdf.context.lookup(filhos[0]), ["Limits", "Names"]);
    const limites = lista(folha.lookup(nome("Limits")));
    const pares = lista(folha.lookup(nome("Names")));
    if (pares.length !== 4 || limites.length !== 2 || texto(pares[0]) >= texto(pares[2])) recusarCamadas();

    const raiz = catalogo.get(nome("Outlines"));
    const arvore = dicionario(pdf.context.lookup(raiz), ["Count", "First", "Last"]);
    const refs = [arvore.get(nome("First")), arvore.get(nome("Last"))];
    if (!(raiz instanceof PDFRef) || String(arvore.get(nome("Count"))) !== "2" || refs[0] === refs[1]) recusarCamadas();
    const paginas = new Map(pdf.getPages().map(p => [p.ref, p]));
    const alvos = new Set();
    for (const [i, ref] of refs.entries()) {
        const elo = i ? "Prev" : "Next";
        const item = dicionario(pdf.context.lookup(ref), ["Title", "Dest", "Parent", elo]);
        if (!(ref instanceof PDFRef) || item.get(nome("Parent")) !== raiz || item.get(nome(elo)) !== refs[1-i]) recusarCamadas();
        texto(item.lookup(nome("Title")));
        const chave = texto(pares[2*i]);
        if (texto(limites[i]) !== chave || texto(item.lookup(nome("Dest"))) !== chave) recusarCamadas();
        const destino = dicionario(pdf.context.lookup(pares[2*i+1]), ["D"]);
        const xyz = lista(destino.lookup(nome("D")));
        if (xyz.length !== 5 || xyz[1] !== nome("XYZ") || xyz.slice(2).some(v => !(v instanceof PDFNumber))) recusarCamadas();
        const pagina = paginas.get(xyz[0]);
        if (!pagina || alvos.has(pagina)) recusarCamadas();
        alvos.add(pagina);
    }
    const usados = new Set();
    for (const pagina of paginas.values()) {
        const recursos = pagina.node.Resources();
        if (!alvos.has(pagina)) {
            if (recursos?.has(nome("Properties"))) recusarCamadas();
            continue;
        }
        dicionario(pagina.node, ["Type","Parent","MediaBox","TrimBox","CropBox","Resources","Contents"]);
        dicionario(recursos, ["ProcSet","XObject","ExtGState","ColorSpace","Properties"]);
        const propriedades = recursos.lookup(nome("Properties"));
        if (!(propriedades instanceof PDFDict) || propriedades.keys().length !== 1) recusarCamadas();
        const grupo = propriedades.values()[0];
        if (!ids.has(grupo)) recusarCamadas();
        usados.add(grupo);
        const imagens = recursos.lookup(nome("XObject"));
        if (imagens && !(imagens instanceof PDFDict)) recusarCamadas();
        for (const valor of imagens?.values() ?? []) {
            const imagem = pdf.context.lookup(valor);
            if (!(imagem instanceof PDFRawStream) || imagem.dict.get(nome("Subtype")) !== nome("Image") || imagem.dict.has(nome("OC"))) recusarCamadas();
        }
    }
    if (usados.size !== 2) recusarCamadas();
}

function validarPerfilCorel(pdf) {
    dicionario(pdf.catalog, ["Type", "Pages", "OCProperties", ...navegacao]);
    const props = dicionario(pdf.catalog.lookup(chaveCamadas), ["OCGs", "D"]);
    const grupos = lista(props.lookup(nome("OCGs")));
    if (grupos.length !== 2 || grupos[0] === grupos[1]) recusarCamadas();
    for (const ref of grupos) {
        const grupo = dicionario(pdf.context.lookup(ref), ["Type", "Name"]);
        if (!(ref instanceof PDFRef) || grupo.get(nome("Type")) !== nome("OCG")) recusarCamadas();
        texto(grupo.lookup(nome("Name")));
    }
    const config = dicionario(props.lookup(nome("D")), ["Order", "ON", "OFF", "RBGroups"]);
    for (const chave of ["Order", "ON", "OFF", "RBGroups"]) {
        const valores = lista(config.lookup(nome(chave)));
        const esperados = ["ON", "Order"].includes(chave) ? grupos : [];
        if (valores.length !== esperados.length || valores.some((v,i) => v !== esperados[i])) recusarCamadas();
    }
    validarNavegacao(pdf, new Set(grupos));
    return true;
}

// Uma configuração padrão, com grupos diretos usados pelo conteúdo das páginas.
export function validarCamadas(pdf) {
    if (!pdf.catalog.has(chaveCamadas)) return false;
    if (pdf.catalog.has(nome("Names"))) return validarPerfilCorel(pdf);
    dicionario(pdf.catalog, ["Type", "Pages", "OCProperties"]);
    const props = dicionario(pdf.catalog.lookup(chaveCamadas), ["OCGs", "D"]);
    const grupos = lista(props.lookup(nome("OCGs")));
    const ids = new Set(grupos);
    if (!ids.size || ids.size !== grupos.length) recusarCamadas();
    for (const ref of ids) {
        if (!(ref instanceof PDFRef)) recusarCamadas();
        const grupo = dicionario(pdf.context.lookup(ref), ["Type", "Name", "Usage"]);
        const titulo = grupo.lookup(nome("Name"));
        if (grupo.get(nome("Type")) !== nome("OCG") || !(titulo instanceof PDFString || titulo instanceof PDFHexString)) recusarCamadas();
        const uso = dicionario(grupo.lookup(nome("Usage")), ["View", "Print"]);
        for (const evento of ["View", "Print"]) {
            const campo = evento + "State";
            const estado = dicionario(uso.lookup(nome(evento)), [campo]).get(nome(campo));
            if (estado !== nome("ON") && estado !== nome("OFF")) recusarCamadas();
        }
    }
    const padrao = dicionario(props.lookup(nome("D")), ["BaseState", "OFF", "Order", "AS"]);
    if (padrao.get(nome("BaseState")) !== nome("ON")) recusarCamadas();
    const conferir = arr => { if (lista(arr).some(ref => !ids.has(ref))) recusarCamadas(); };
    for (const chave of ["OFF", "Order"]) conferir(padrao.lookup(nome(chave)));
    for (const item of lista(padrao.lookup(nome("AS")))) {
        const regra = dicionario(pdf.context.lookup(item), ["Event", "Category", "OCGs"]);
        const evento = regra.get(nome("Event"));
        const categorias = lista(regra.lookup(nome("Category")));
        if (![nome("View"), nome("Print")].includes(evento) || categorias.length !== 1 || categorias[0] !== evento) recusarCamadas();
        conferir(regra.lookup(nome("OCGs")));
    }
    for (const pagina of pdf.getPages()) {
        dicionario(pagina.node, ["Type", "Parent", "MediaBox", "CropBox", "TrimBox", "BleedBox", "ArtBox", "Rotate", "Resources", "Contents"]);
        const recursos = dicionario(pagina.node.Resources(), ["Font", "Properties", "ProcSet"]);
        const propsPagina = recursos.lookup(nome("Properties"));
        if (!propsPagina) continue;
        if (!(propsPagina instanceof PDFDict) || propsPagina.values().some(ref => !ids.has(ref))) recusarCamadas();
    }
    return true;
}

export function conferirCatalogos(documentos) {
    const corel = documentos.find(pdf => pdf.catalog.has(chaveCamadas) && pdf.catalog.has(nome("Names")));
    if (!corel) return;
    for (const pdf of documentos) {
        if (pdf === corel) continue;
        dicionario(pdf.catalog, ["Type", "Pages"]);
        for (const pagina of pdf.getPages()) {
            if (pagina.node.has(nome("Annots")) || pagina.node.Resources()?.has(nome("Properties"))) recusarCamadas();
        }
    }
}

export async function copiarPaginasComCamadas(origem, destino, indices) {
    await origem.flush();
    // O mesmo copiador mantém a identidade dos OCGs no catálogo e nos recursos.
    const copia = PDFObjectCopier.for(origem.context, destino.context);
    destino.catalog.set(chaveCamadas, copia.copy(origem.catalog.get(chaveCamadas)));
    if (origem.catalog.has(nome("Names"))) {
        if (indices.length !== origem.getPageCount() || new Set(indices).size !== indices.length) recusarCamadas();
        // Copiar a referência da página pelo mesmo mapa usado pelos destinos /XYZ.
        const paginas = indices.map(indice => {
            const ref = copia.copy(origem.getPage(indice).ref);
            return PDFPage.of(destino.context.lookup(ref), ref, destino);
        });
        for (const chave of navegacao.map(nome)) {
            if (destino.catalog.has(chave)) recusarCamadas();
            destino.catalog.set(chave, copia.copy(origem.catalog.get(chave)));
        }
        return paginas;
    }
    return indices.map(indice => {
        const folha = copia.copy(origem.getPage(indice).node);
        return PDFPage.of(folha, destino.context.register(folha), destino);
    });
}
