const protegidos = new Set(['PDF_SENHA', 'PDF_RESTRITO']);

// O adaptador vincula índices à seleção ativa. Cópias e credenciais não retornam pela ponte.
export async function autorizarSelecao(itens, adaptador, pedir, signal) {
    if (!adaptador) return 'indisponivel';
    if (itens.some(i => i.erro && !protegidos.has(i.erro))) return 'incompativel';
    const transacao = await adaptador.iniciar(itens.map(i => i.indice));
    let concluida = false;
    try {
        for (const item of itens.filter(i => protegidos.has(i.erro))) {
            signal.throwIfAborted();
            let senha = await pedir(item);
            try {
                if (!senha) return 'cancelado';
                signal.throwIfAborted();
                if (await transacao.validar(item.indice, senha) !== true) return 'recusado';
            } finally { senha = ''; }
        }
        signal.throwIfAborted();
        concluida = await transacao.confirmar(signal) === true;
        return concluida ? 'validado' : 'recusado';
    } finally {
        if (!concluida) await transacao.descartar();
    }
}

function pedirSenha(item, signal) {
    if (signal.aborted) return Promise.resolve(null);
    const dialog = document.createElement('dialog');
    dialog.setAttribute('aria-label', 'Remover senha');
    dialog.innerHTML = '<form><label><span></span><input type="password" autocomplete="off" required></label><button>Confirmar</button><button type="button">Cancelar</button></form>';
    dialog.querySelector('span').textContent = 'Senha de proprietário de ' + item.nome;
    const campo = dialog.querySelector('input');
    return new Promise(resolve => {
        function encerrar(confirmado) {
            const resposta = confirmado ? campo.value : null;
            campo.value = '';
            signal.removeEventListener('abort', cancelar);
            dialog.remove();
            resolve(resposta);
        }
        function cancelar() { encerrar(false); }
        dialog.oncancel = evento => { evento.preventDefault(); cancelar(); };
        dialog.querySelector('[type=button]').onclick = cancelar;
        dialog.querySelector('form').onsubmit = evento => { evento.preventDefault(); encerrar(true); };
        signal.addEventListener('abort', cancelar, { once: true });
        document.body.append(dialog);
        dialog.showModal();
        campo.focus();
    });
}

export function oferecerRemocao(batch, adaptador) {
    const itens = batch.items.map((item, indice) => ({
        indice, nome: item.nome, erro: item.error?.codigo, item
    })).filter(i => !i.item.excluded);
    const primeiro = itens.find(i => protegidos.has(i.erro));
    if (!primeiro) return;
    const botao = document.createElement('button');
    botao.type = 'button';
    botao.textContent = 'Remover senha';
    const aviso = document.createElement('span');
    aviso.setAttribute('role', 'status');
    primeiro.item.state.after(botao, aviso);
    const ponte = globalThis.desktop4PrintShops;
    const token = primeiro.item.ownerToken;
    if (!adaptador && (batch.items.length === 1 || (batch.entregar && itens.length === batch.items.length && itens.every(i => i.item.ownerToken === token && (!i.erro || protegidos.has(i.erro)))) ) && token && ponte?.motorProprietario) {
        botao.disabled = true;
        aviso.textContent = 'Verificando motor de PDF…';
        ponte.motorProprietario(token).then(ok => {
            botao.disabled = !ok;
            aviso.textContent = ok ? '' : 'Motor de PDF indisponível.';
        }).catch(() => { aviso.textContent = 'Motor de PDF indisponível.'; });
        botao.onclick = async () => {
            botao.disabled = true;
            try {
                if (batch.items.length > 1) {
                    const senhas = Array(itens.length).fill(null);
                    try {
                        for (const item of itens.filter(i => protegidos.has(i.erro))) {
                            const senha = await pedirSenha(item,batch.abort.signal);
                            if (!senha) { aviso.textContent = 'Operação cancelada.'; return; }
                            senhas[item.indice] = senha;
                        }
                        const saidas = await ponte.autorizarLotePdf(token,senhas);
                        if (!saidas || batch.abort.signal.aborted || itens.some(i=>i.item.excluded)) {
                            aviso.textContent = 'Lote recusado. Nenhum arquivo importado.'; return;
                        }
                        await batch.entregar(saidas);
                    } finally { senhas.fill(null); }
                    return;
                }
                const senha = await pedirSenha(primeiro,batch.abort.signal);
                const resultado = senha ? await ponte.salvarCopiaAutorizada(token,senha) : 'cancelado';
                aviso.textContent = resultado === 'salvo' ? 'Cópia sem senha salva.' :
                    resultado === 'cancelado' ? 'Operação cancelada.' : 'Cópia recusada. Confira a senha de proprietário, a estrutura e se o destino é novo.';
            } catch { aviso.textContent = 'Falha ao salvar a cópia.'; }
            finally { botao.disabled = false; }
        };
        return;
    }
    if (!adaptador) {
        botao.disabled = true;
        aviso.textContent = 'Remoção indisponível nesta versão. Falta o motor de validação da senha de proprietário.';
        return;
    }
    botao.onclick = async () => {
        botao.disabled = true;
        try {
            const resultado = await autorizarSelecao(itens.filter(i => !i.item.excluded), adaptador,
                item => pedirSenha(item, batch.abort.signal), batch.abort.signal);
            aviso.textContent = { validado: 'Seleção validada.', recusado: 'Autorização recusada.',
                cancelado: 'Operação cancelada.', incompativel: 'A seleção contém um arquivo incompatível.' }[resultado];
        } catch { aviso.textContent = 'Falha ao validar a seleção.'; }
        finally { botao.disabled = false; }
    };
}
