import test from "node:test";
import assert from "node:assert/strict";
import { PDFDocument } from "../public/vendor/pdf-lib/pdf-lib.js";
import { PDFWorkspace } from "./helpers/pdf-resize-modules.mjs";
import { PDFDocumentSessions } from "../public/js/tools/pdf-document-sessions.js";

test("salvamento mantém a revisão de A e a navegação de B", async () => {
    const sessions = new PDFDocumentSessions();
    async function create(width) {
        const source = await PDFDocument.create();
        source.addPage([width, 300]);
        source.addPage([width, 400]);
        const bytes = await source.save();
        const session = sessions.create(new PDFWorkspace());
        await session.workspace.adicionarArquivos([{ name: "igual.pdf", arrayBuffer: async () => bytes }]);
        return session;
    }
    const a = await create(200), b = await create(250);
    assert.notEqual(a.id, b.id);
    b.page = 2;
    b.selection.atualizar(["b1", "b2"], 2);
    a.workspace.girarPagina(1, 90);
    const revision = a.workspace.revisao;
    const started = Promise.withResolvers(), finish = Promise.withResolvers();
    let output;
    const saving = sessions.save(async bytes => {
        started.resolve();
        await finish.promise;
        output = bytes;
    });
    await started.promise;
    const prior = sessions.visualGuard();
    sessions.activate(b.id);
    a.workspace.girarPagina(1, 90);
    finish.resolve();
    await saving;
    const reopened = await PDFDocument.load(output);
    assert.equal(reopened.getPage(0).getWidth(), 200);
    assert.equal(reopened.getPage(0).getRotation().angle, 90);
    assert.equal(a.workspace.pdf.getPage(0).getRotation().angle, 180);
    assert.equal(a.workspace.revisao, revision + 1);
    assert.equal(a.workspace.alterado, true);
    assert.equal(b.page, 2);
    assert.deepEqual(b.selection.numeros(), [2]);
    assert.equal(prior(), false);
    sessions.activate(a.id);
    assert.equal(prior(), false);
    const current = sessions.visualGuard();
    sessions.close(a.id);
    assert.equal(current(), false);
});
