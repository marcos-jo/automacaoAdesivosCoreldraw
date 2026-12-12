import assert from 'node:assert/strict';
import { mkdtempSync, writeFileSync } from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import * as electron from 'electron';
import { startDesktop } from '../desktop/app.mjs';
import { criarPDFGeracoes } from './helpers/pdf-xref-fixture.mjs';

async function testar() {
    const temp = mkdtempSync(path.join(os.tmpdir(), '4ps-import-xref-'));
    const arquivo = path.join(temp, 'geracoes.pdf');
    writeFileSync(arquivo, criarPDFGeracoes());
    class Oculta extends electron.BrowserWindow { show() {} focus() {} }
    const { window } = await startDesktop({
        ...electron, BrowserWindow: Oculta,
        dialog: { ...electron.dialog, showOpenDialog: async () => ({ canceled: false, filePaths: [arquivo] }) }
    }, { profile: path.join(temp, 'perfil') });
    const executar = expr => window.webContents.executeJavaScript(expr, true);
    async function aguardar(expr) {
        const prazo = Date.now() + 60000;
        while (Date.now() < prazo) {
            if (await executar(expr)) return;
            await new Promise(resolve => setTimeout(resolve, 100));
        }
        throw Error('Tempo excedido: ' + expr);
    }
    await aguardar("!!document.querySelector('[data-tool=pdfs]')");
    await executar("document.querySelector('[data-tool=pdfs]').click()");
    await aguardar("!!document.querySelector('#pdf-arquivo')");
    await executar("document.querySelector('#pdf-arquivo').click()");
    await aguardar(`!!document.querySelector('.pdf-import-item[data-falha=true] [aria-label="Miniatura somente leitura"] img')?.naturalWidth`);
    assert.ok(await executar("document.querySelector('#pdf-uniao-gerar').disabled && document.querySelector('#pdf-salvar-copia').disabled && !document.querySelector('canvas.pdf-pagina-canvas')"));
}
testar().then(() => { console.log('PASS XRef: miniatura somente leitura'); electron.app.exit(0); })
    .catch(error => { console.error(error.message); electron.app.exit(1); });
