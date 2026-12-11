import test from 'node:test';
import assert from 'node:assert/strict';
import { randomUUID } from 'node:crypto';
import { autorizarSelecao } from '../public/js/tools/pdf-owner-queue.js';

test('seleção mista exige duas autorizações distintas e confirmação integral', async () => {
    const itens = [{indice: 0}, {indice: 1, erro: 'PDF_SENHA'}, {indice: 2, erro: 'PDF_RESTRITO'}];
    const senhas = [null, randomUUID(), randomUUID()];
    for (const modo of ['sucesso','cancelamento','erro']) {
        const pedidos = [];
        let confirmacoes = 0, descartes = 0;
        const motor = {async iniciar(indices) {
            assert.deepEqual(indices, [0,1,2]);
            return {validar: (i,s) => s === senhas[i], confirmar() { confirmacoes++; return true; },
                descartar() { descartes++; }};
        }};
        const resultado = await autorizarSelecao(itens, motor, ({indice}) => {
            pedidos.push(indice);
            if (indice === 2 && modo !== 'sucesso') return modo === 'erro' ? senhas[1] : null;
            return senhas[indice];
        }, new AbortController().signal);
        assert.deepEqual(pedidos,[1,2]);
        assert.equal(resultado, {sucesso:'validado',erro:'recusado',cancelamento:'cancelado'}[modo]);
        assert.equal(confirmacoes, Number(modo === 'sucesso'));
        assert.equal(descartes, Number(modo !== 'sucesso'));
    }
});
