import {
    PDFArray, PDFDict, PDFHexString, PDFName, PDFNumber, PDFRef, PDFObjectCopier, PDFRawStream, PDFString
} from "../../vendor/pdf-lib/pdf-lib.js";

const name = PDFName.of;
const intents = name("OutputIntents");
const textKeys = ["OutputConditionIdentifier", "OutputCondition", "RegistryName", "Info"];
// Perfis de referência conferidos: sRGB da amostra (LittleCMS), sRGB do Windows e CGATS001 do PDF.js.
const cgats001 = "73e1ba37d2bad5bab2a964f40a9eed96209666efc067c3322626214bbef234a0";
const profiles = new Map([
    ["c4c1153168e817be61a676e403c370ce2c485a6bd54fbb59c3850845cfefad00", 3],
    ["2b3aa1645779a9e634744faf9b01e9102b0c9b88fd6deced7934df86b949af7e", 3],
    [cgats001, 4]
]);

function recusar(motivo) {
    throw Object.assign(new Error("União com perfil ICC bloqueada. " + motivo), { codigo: "PDF_PERFIL_UNIAO" });
}

function somente(dict, campos) {
    for (const key of dict.keys()) {
        if (!campos.includes(key.decodeText())) recusar("Estrutura sem preservação validada: " + key);
    }
}

// ECI PSO Coated v3, íntegro. Sem distribuir o perfil.
const psoV3 = "c30ad2c01e8f93135ec7682c535e0a81bc2d177c301e196376c5f5838b5c8e86";
export const perfilUniao = pdf => validarPerfil(pdf, false);
export const perfilMontagem = pdf => validarPerfil(pdf, true);

async function validarPerfil(pdf, montagem) {
    if (!pdf.catalog.has(intents)) return null;
    const array = pdf.catalog.lookup(intents);
    if (!(array instanceof PDFArray) || array.size() !== 1) recusar("É necessária uma única intenção incorporada.");
    if (pdf.catalog.has(name("StructTreeRoot"))) {
        recusar("A união ainda não remapeia a árvore de acessibilidade e seus vínculos com o conteúdo marcado.");
    }
    lerMarcadores(pdf);
    somente(pdf.catalog, ["Type", "Pages", "OutputIntents", "Outlines"]);
    for (const page of pdf.getPages()) {
        somente(page.node, ["Type", "Parent", "Contents", "Resources", "MediaBox", "CropBox", "TrimBox",
            "BleedBox", "ArtBox", "Rotate", "UserUnit", "Group", "Annots"]);
        if (page.node.has(name("Annots"))) {
            const annotations = page.node.lookup(name("Annots"));
            if (!(annotations instanceof PDFArray) || annotations.size()) recusar("Página com anotações.");
        }
    }
    const intent = array.lookup(0);
    if (!(intent instanceof PDFDict)) recusar("Declaração de saída inválida.");
    somente(intent, ["Type", "S", "DestOutputProfile", ...textKeys]);
    const classe = intent.lookup(name("S"));
    if (intent.lookup(name("Type")) !== name("OutputIntent") ||
        (classe !== name("GTS_PDFA1") && classe !== name("GTS_PDFX"))) {
        recusar("Classe de intenção sem suporte.");
    }
    const declaration = textKeys.map(key => {
        if (!intent.has(name(key)) && key !== "OutputConditionIdentifier") return null;
        const value = intent.lookup(name(key));
        if (!(value instanceof PDFString || value instanceof PDFHexString) || !value.asBytes().length) {
            recusar("Campo de intenção inválido: " + key);
        }
        return Array.from(value.asBytes());
    });
    const stream = intent.lookup(name("DestOutputProfile"));
    if (!(stream instanceof PDFRawStream)) recusar("Perfil incorporado inválido.");
    somente(stream.dict, ["Length", "N"]);
    const bytes = stream.getContents();
    const declared = stream.dict.lookup(name("Length"));
    if (!(declared instanceof PDFNumber) || declared.asNumber() !== bytes.length || (bytes.length > 16384 && !(classe === name("GTS_PDFX") && bytes.length === 2195228))) {
        recusar("Comprimento do perfil inválido ou sem suporte.");
    }
    const digest = new Uint8Array(await crypto.subtle.digest("SHA-256", bytes));
    const hash = Array.from(digest, x => x.toString(16).padStart(2, "0")).join("");
    const channels = stream.dict.lookup(name("N"));
    if (montagem || classe === name("GTS_PDFX")) {
        const id = intent.lookup(name("OutputConditionIdentifier")).decodeText();
        if (classe !== name("GTS_PDFX") || pdf.catalog.has(name("Outlines")) ||
            !(channels instanceof PDFNumber) || channels.asNumber() !== 4 ||
            !((hash === cgats001 && id === "CGATS001") || (hash === psoV3 && id === "FOGRA51"))) {
            recusar("Perfil ou declaração sem validação para esta operação.");
        }
        return JSON.stringify([classe.decodeText(), hash, declaration]);
    }
    if (!profiles.has(hash) || !(channels instanceof PDFNumber) || profiles.get(hash) !== channels.asNumber()) {
        recusar("Perfil ICC ou número de canais sem validação.");
    }
    return JSON.stringify([classe.decodeText(), hash, declaration]);
}

export function exigirPerfisIguais(perfis, ajuste = "original") {
    if (ajuste !== "original" && perfis.some(Boolean)) recusar("Mantenha o tamanho original das páginas.");
    if (new Set(perfis).size > 1) recusar("As origens têm perfis ou declarações diferentes, ou alguma origem não declara perfil.");
}

export function copiarPerfil(origem, destino) {
    if (!origem.catalog.has(intents) || destino.catalog.has(intents)) return;
    const copier = PDFObjectCopier.for(origem.context, destino.context);
    destino.catalog.set(intents, copier.copy(origem.catalog.get(intents)));
}

// Marcadores com destinos explícitos /Fit. Os índices pertencem a uma única origem.
export function lerMarcadores(pdf) {
    if (!pdf.catalog.has(intents) || !pdf.catalog.has(name("Outlines"))) return [];
    const rootRef = pdf.catalog.get(name("Outlines"));
    const root = pdf.context.lookup(rootRef);
    const fail = () => recusar("Árvore de marcadores ou destino de página sem suporte.");
    if (!(rootRef instanceof PDFRef) || !(root instanceof PDFDict) || root.lookup(name("Type")) !== name("Outlines")) fail();
    somente(root, ["Type", "First", "Last", "Count"]);
    const indices = new Map(pdf.getPages().map((page, index) => [page.ref, index]));
    const seen = new Set();
    function children(parent, parentRef, depth) {
        if (depth > 48) fail();
        const list = [];
        let previous, ref = parent.get(name("First"));
        while (ref) {
            if (!(ref instanceof PDFRef) || seen.has(ref) || seen.size >= 10000) fail();
            seen.add(ref);
            const item = pdf.context.lookup(ref);
            if (!(item instanceof PDFDict)) fail();
            somente(item, ["Title", "Parent", "Dest", "Prev", "Next", "First", "Last", "Count"]);
            if (item.get(name("Parent")) !== parentRef || item.get(name("Prev")) !== previous) fail();
            const title = item.lookup(name("Title")), dest = item.lookup(name("Dest"));
            if (!(title instanceof PDFString || title instanceof PDFHexString) || !(dest instanceof PDFArray) ||
                dest.size() !== 2 || dest.get(1) !== name("Fit") || !indices.has(dest.get(0))) fail();
            const nested = children(item, ref, depth + 1);
            const raw = item.lookup(name("Count"));
            const count = raw instanceof PDFNumber ? raw.asNumber() : undefined;
            if (item.has(name("Count")) && count === undefined) fail();
            if (Math.abs(count ?? 0) !== nested.visible || (nested.list.length && !count)) fail();
            list.push({title, index: indices.get(dest.get(0)), count, children: nested.list});
            previous = ref;
            ref = item.get(name("Next"));
        }
        if (previous !== parent.get(name("Last"))) fail();
        return {list, visible: list.reduce((n, item) => n + 1 + Math.max(0, item.count ?? 0), 0)};
    }
    const {list, visible} = children(root, rootRef, 0);
    if (!list.length || root.lookup(name("Count"))?.asNumber?.() !== visible) fail();
    return list;
}

// Mantém uma árvore existente no destino e acrescenta apenas os novos ramos.
export function anexarMarcadores(origem, destino, paginas) {
    const list = lerMarcadores(origem);
    if (!list.length) return;
    const ctx = destino.context, key = name("Outlines");
    let rootRef = destino.catalog.get(key);
    if (!rootRef) {
        rootRef = ctx.register(ctx.obj({Type:"Outlines", Count:0}));
        destino.catalog.set(key, rootRef);
    }
    function append(items, parentRef) {
        const parent = ctx.lookup(parentRef);
        let prev = parent.get(name("Last"));
        for (const item of items) {
            const page = paginas.get(item.index);
            if (!page) recusar("Uma página de destino de marcador foi removida da seleção.");
            const node = ctx.obj({Title:item.title.clone(ctx), Parent:parentRef, Dest:[page.ref, "Fit"]});
            const ref = ctx.register(node);
            if (prev) {
                ctx.lookup(prev).set(name("Next"), ref);
                node.set(name("Prev"), prev);
            } else parent.set(name("First"), ref);
            parent.set(name("Last"), ref);
            if (item.count !== undefined) node.set(name("Count"), PDFNumber.of(item.count));
            append(item.children, ref);
            prev = ref;
        }
    }
    const root = ctx.lookup(rootRef);
    const count = root.lookup(name("Count")).asNumber();
    append(list, rootRef);
    root.set(name("Count"), PDFNumber.of(count + list.reduce((n, m) => n + 1 + Math.max(0,m.count ?? 0), 0)));
}
