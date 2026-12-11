import assert from 'node:assert/strict';
import test from 'node:test';
import { criarCopiaAutorizada } from '../desktop/pdf-owner-copy.mjs';
import { randomUUID } from 'node:crypto';

test('contrato exige proprietário, inspeção e reabertura da cópia antes de entregar bytes', async () => {
    const original = Uint8Array.of(1), proprietario = randomUUID(), abertura = randomUUID();
    const exame = { criptografado: true, assinado: false, estruturasSuportadas: true };
    const laudo = { criptografado: false, preservado: true };
    let copias = 0, fechadas = 0;
    const motor = { autenticar(bytes, senha) {
        bytes.fill(0);
        return { papel: senha === proprietario ? 'proprietario' : senha === abertura ? 'abertura' : null,
            inspecionar: () => exame, copiarSemProtecao() { copias++; return Uint8Array.of(2); },
            reabrirEComparar(bytes) { assert.deepEqual(bytes, Uint8Array.of(2)); return laudo; },
            fechar() { fechadas++; }
        };
    }};
    await assert.rejects(criarCopiaAutorizada(original, proprietario), /indisponível/);
    for (const senha of ['', abertura, randomUUID()]) await assert.rejects(criarCopiaAutorizada(original, senha, motor));
    exame.assinado = true;
    await assert.rejects(criarCopiaAutorizada(original, proprietario, motor));
    exame.assinado = false;
    exame.estruturasSuportadas = undefined;
    await assert.rejects(criarCopiaAutorizada(original, proprietario, motor));
    assert.equal(copias, 0);
    exame.estruturasSuportadas = true;
    laudo.preservado = false;
    await assert.rejects(criarCopiaAutorizada(original, proprietario, motor));
    laudo.preservado = true;
    assert.deepEqual(await criarCopiaAutorizada(original, proprietario, motor), Uint8Array.of(2));
    assert.deepEqual(original, Uint8Array.of(1));
    assert.equal(fechadas, 6);
});
