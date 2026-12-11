// O motor é escolhido pelo processo principal. O renderer nunca fornece laudos ou papel.
// Todos os resultados se referem à mesma sessão autenticada e aos bytes desta operação.
export async function criarCopiaAutorizada(original, senha, motor) {
    if (!(original instanceof Uint8Array) || !original.length) throw Error('PDF inválido.');
    if (typeof senha !== 'string' || !senha.length) throw Error('Informe a senha de proprietário.');
    if (!motor) throw Error('Motor de autorização indisponível.');
    let sessao;
    try {
        sessao = await motor.autenticar(Uint8Array.from(original), senha);
        if (sessao?.papel !== 'proprietario') throw Error();
        const exame = await sessao.inspecionar();
        if (exame?.criptografado !== true || exame.assinado !== false || exame.estruturasSuportadas !== true) throw Error();
        const bytes = await sessao.copiarSemProtecao();
        if (!(bytes instanceof Uint8Array) || !bytes.length) throw Error();
        const copia = Uint8Array.from(bytes);
        // Reabrir sem credencial e comparar páginas, dimensões, conteúdo e estruturas com a sessão.
        const laudo = await sessao.reabrirEComparar(copia);
        if (laudo?.criptografado !== false || laudo.preservado !== true) throw Error();
        return copia;
    } catch {
        throw Error('Cópia sem proteção não autorizada ou não validada.');
    } finally {
        try { await sessao?.fechar(); }
        catch { throw Error('Falha ao encerrar a operação protegida.'); }
    }
}
