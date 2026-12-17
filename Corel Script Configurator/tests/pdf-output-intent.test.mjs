import { gerarMontagem } from "./helpers/pdf-imposition-modules.mjs";
import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import test from "node:test";
import { PDFDocument, PDFName, PDFString } from "../public/vendor/pdf-lib/pdf-lib.js";
import { PDFCombinacao } from "./helpers/pdf-combine-modules.mjs";
import { PDFWorkspace } from "./helpers/pdf-resize-modules.mjs";

const profile = await readFile(new URL("../node_modules/pdfjs-dist/iccs/CGATS001Compat-v2-micro.icc", import.meta.url));
const name = PDFName.of;

async function fixture(width, variant = "ok", iccBytes = profile, identifier = "CGATS001") {
    const doc = await PDFDocument.create();
    doc.addPage([width, 180]).drawRectangle({ x: 10, y: 12, width: 20, height: 30 });
    if (variant !== "absent") {
        const bytes = Uint8Array.from(iccBytes);
        if (variant === "damaged") bytes[200] ^= 1;
        const icc = doc.context.register(doc.context.stream(bytes, { N: variant === "channels" ? 3 : 4 }));
        const intent = doc.context.register(doc.context.obj({
            Type: "OutputIntent", S: variant === "class" ? "GTS_PDFX" : "GTS_PDFA1", DestOutputProfile: icc,
            OutputConditionIdentifier: PDFString.of(variant === "different" ? "Outra" : identifier)
        }));
        doc.catalog.set(name("OutputIntents"), doc.context.obj(variant === "multiple" ? [intent, intent] : [intent]));
        if (variant === "tags") doc.catalog.set(name("StructTreeRoot"), doc.context.obj({ Type: "StructTreeRoot" }));
    }
    return new File([await doc.save()], "fixture.pdf");
}

function check(doc, widths) {
    assert.deepEqual(doc.getPages().map(page => page.getWidth()), widths);
    assert.ok(doc.getPages().every(page => page.node.Contents() && page.node.Resources()));
    const intents = doc.catalog.lookup(name("OutputIntents"));
    assert.equal(intents.size(), 1);
    const intent = intents.lookup(0);
    assert.equal(intent.lookup(name("OutputConditionIdentifier")).decodeText(), "CGATS001");
    assert.deepEqual(Buffer.from(intent.lookup(name("DestOutputProfile")).getContents()), profile);
}

test("união preserva declaração, ICC, ordem e conteúdo até o workspace e a exportação", async () => {
    const a = await fixture(110), b = await fixture(120);
    for (const files of [[a,b], [b,a]]) {
        const draft = new PDFCombinacao();
        await draft.add(files);
        const widths = files[0] === a ? [110,120] : [120,110];
        const combined = await draft.build();
        check(await PDFDocument.load(combined), widths);
        const ws = new PDFWorkspace();
        await ws.adicionarArquivos([new File([combined], "uniao.pdf")], "uniao.pdf", {substituir:true});
        check(await PDFDocument.load(await ws.obterBytes()), widths);
        await ws.adicionarArquivos([a]);
        check(await PDFDocument.load(await ws.obterBytes()), [...widths,110]);
        const before = ws.capturarEstado();
        await assert.rejects(ws.adicionarArquivos([await fixture(140,"absent")]), {codigo:"PDF_PERFIL_UNIAO"});
        assert.deepEqual(ws.capturarEstado(), before);
    }
});

test("GTS_PDFX CGATS001 idêntico mantém classe e ICC apenas em tamanho original", async () => {
    const draft = new PDFCombinacao();
    await draft.add([await fixture(110,"class"), await fixture(120,"class")]);
    const file = new File([await draft.build()], "dupla.pdf");
    const ws = new PDFWorkspace();
    await assert.rejects(ws.adicionarArquivos([file], "dupla.pdf", {substituir:true, ajuste:"ajustar"}), {codigo:"PDF_PERFIL_UNIAO"});
    await ws.adicionarArquivos([file], "dupla.pdf", {substituir:true});
    const doc = await PDFDocument.load(await ws.obterBytes());
    check(doc,[110,120]);
    assert.equal(doc.catalog.lookup(name("OutputIntents")).lookup(0).lookup(name("S")), name("GTS_PDFX"));
});

test("perfil misto, ICC inválido e estruturas não preservadas recusam o lote inteiro", async () => {
    const good = await fixture(110);
    for (const kind of ["absent","different","damaged","channels","class","multiple","tags"]) {
        const other = await fixture(120,kind);
        for (const files of [[good,other], [other,good]]) {
            const draft = new PDFCombinacao();
            await assert.rejects(draft.add(files), {codigo:"PDF_PERFIL_UNIAO"});
            assert.equal(draft.pages.length,0);
            assert.equal(draft.sources.length,0);
        }
    }
});

async function comMarcadores(width, variant) {
    const pdf = await PDFDocument.load(await (await fixture(width)).arrayBuffer());
    const ctx = pdf.context, p = pdf.getPage(0), q = pdf.addPage([width + 1,180]);
    const root = ctx.obj({Type:"Outlines", Count:2}), rootRef = ctx.register(root);
    const head = ctx.obj({Title:PDFString.of("Principal"), Parent:rootRef, Count:1, Dest:[q.ref,"Fit"]});
    const headRef = ctx.register(head);
    const leaf = ctx.obj({Title:PDFString.of("Filho"), Parent:headRef, Dest:[p.ref,"Fit"]});
    const leafRef = ctx.register(leaf);
    head.set(name("First"),leafRef); head.set(name("Last"),leafRef);
    root.set(name("First"),headRef); root.set(name("Last"),headRef);
    pdf.catalog.set(name("Outlines"),rootRef);
    if (variant === "cycle") leaf.set(name("Next"),leafRef);
    if (variant === "badDest") leaf.set(name("Dest"),ctx.obj([rootRef,"Fit"]));
    if (variant === "action") leaf.set(name("A"),ctx.obj({S:"Named"}));
    return new File([await pdf.save()],"marcadores.pdf");
}

function destinos(pdf) {
    const root = pdf.catalog.lookup(name("Outlines"));
    const pages = pdf.getPages().map(p => p.ref);
    const result = [];
    for (let item = root.lookup(name("First")); item; item = item.lookup(name("Next"))) {
        const child = item.lookup(name("First"));
        assert.equal(child.lookup(name("Parent")), item);
        assert.equal(item.lookup(name("Parent")), root);
        assert.equal(child.lookup(name("Title")).decodeText(),"Filho");
        result.push([item,child].map(n => pages.indexOf(n.lookup(name("Dest")).get(0))));
    }
    assert.equal(root.lookup(name("Count")).asNumber(),result.length * 2);
    return result;
}

test("marcadores aninhados /Fit acompanham a página após mover, exportar e acrescentar", async () => {
    const a = await comMarcadores(110), b = await comMarcadores(120);
    const draft = new PDFCombinacao();
    await draft.add([a,b]); draft.move(3,0);
    const merged = new File([await draft.build()],"uniao.pdf");
    const ws = new PDFWorkspace();
    await ws.adicionarArquivos([merged],"uniao.pdf",{substituir:true});
    assert.deepEqual(destinos(await PDFDocument.load(await ws.obterBytes())),[[2,1],[0,3]]);
    await ws.adicionarArquivos([a]);
    assert.deepEqual(destinos(await PDFDocument.load(await ws.obterBytes())),[[2,1],[0,3],[5,4]]);
    draft.remove(draft.pages[0].id);
    await assert.rejects(draft.build(),{codigo:"PDF_PERFIL_UNIAO"});
});

test("marcador cíclico, destino fora da árvore ou ação adicional recusam todo o lote",async () => {
    for (const variant of ["cycle","badDest","action"]) {
        const d = new PDFCombinacao();
        await assert.rejects(d.add([await comMarcadores(110), await comMarcadores(120,variant)]),{codigo:"PDF_PERFIL_UNIAO"});
        assert.equal(d.pages.length,0);
    }
});

test("montagem CGATS001 preserva o ICC e recusa declaração divergente ou múltipla", async () => {
    const input = await (await fixture(110, "class")).arrayBuffer();
    const doc = await PDFDocument.load(input);
    const intents = doc.catalog.lookup(name("OutputIntents"));
    const item = intents.lookup(0);
    item.set(name("OutputConditionIdentifier"), PDFString.of("FOGRA51"));
    const rotuloFalso = await doc.save();
    item.set(name("OutputConditionIdentifier"), PDFString.of("CGATS001"));
    intents.push(intents.get(0));
    const duplicado = await doc.save();
    for (const modo of ["repeat","nup","livreto"]) {
        const config = {modo, largura: 297, altura: 420, paginas: [1], quantidade: 2,
            colunas: 2, linhas: 1, marcas: false, automatico: false};
        const resultado = await gerarMontagem(input, config);
        const out = await PDFDocument.load(resultado.bytes);
        const lista = out.catalog.lookup(name("OutputIntents"));
        assert.equal(lista.size(), 1);
        assert.equal(lista.lookup(0).lookup(name("S")), name("GTS_PDFX"));
        assert.deepEqual(Buffer.from(lista.lookup(0).lookup(name("DestOutputProfile")).getContents()), profile);
        for (const invalido of [rotuloFalso, duplicado]) {
            await assert.rejects(gerarMontagem(invalido, config),
                e => e.diagnostico?.bloqueios.some(b => b.codigo === "OutputIntents"));
        }
    }
});

// O arquivo da ECI fica fora do repositório e da distribuição.
test("união de PSO Coated v3 idêntico mantém FOGRA51 e recusa misturas", {
    skip: !process.env.TEST_PSO_V3_ICC
}, async () => {
    const icc = await readFile(process.env.TEST_PSO_V3_ICC);
    const a = await fixture(110, "class", icc, "FOGRA51");
    const b = await fixture(120, "class", icc, "FOGRA51");
    const draft = new PDFCombinacao();
    await draft.add([a,b]);
    const output = await PDFDocument.load(await draft.build());
    const intents = output.catalog.lookup(name("OutputIntents"));
    assert.equal(intents.size(), 1);
    assert.equal(intents.lookup(0).lookup(name("OutputConditionIdentifier")).decodeText(), "FOGRA51");
    assert.deepEqual(Buffer.from(intents.lookup(0).lookup(name("DestOutputProfile")).getContents()), icc);
    const invalid = Buffer.from(icc);
    invalid[200] ^= 1;
    for (const other of [await fixture(120,"class"), await fixture(120,"absent"),
        await fixture(120,"class",icc,"CGATS001"), await fixture(120,"class",invalid,"FOGRA51")]) {
        const mixed = new PDFCombinacao();
        await assert.rejects(mixed.add([a,other]), {codigo:"PDF_PERFIL_UNIAO"});
        assert.equal(mixed.pages.length,0);
    }
});
