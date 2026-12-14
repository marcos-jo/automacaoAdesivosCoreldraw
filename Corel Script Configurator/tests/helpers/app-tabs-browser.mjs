import assert from "node:assert/strict";

export async function testarAbasBrowser({ avaliar, clicar, esperarTela, pronto, imagem, baixar, cdp, contarUnload, navegarECancelar }) {
    const ativar = async id => {
        await clicar(`[data-tool="${id}"]`);
        await esperarTela(`document.querySelector('#app-shell').dataset.activeTool==='${id}'`, 'Aba '+id);
    };
    const semLegadoCarregado = async () => {
        const pedidos = await avaliar(`performance.getEntriesByType('resource').map(r=>new URL(r.name).pathname).filter(p=>/^\\/js\\/(app\\/adhesives|toolbar|renderer|state|events|sidebar)\\.js$/.test(p)||p.startsWith('/api/scripts'))`);
        assert.deepEqual(pedidos, [], 'Aplicação principal não carrega configurador nem solicita a API CorelDRAW');
    };
    const comandoAntigo = async () => {
        const ativa = await avaliar(`document.querySelector('#app-shell').dataset.activeTool`);
        await avaliar(`(()=>{window.raizAntesLegado=document.querySelector('#pdf-ferramenta');window.canvasAntesLegado=document.querySelector('#pdf-visualizacao canvas');window.dispatchEvent(new CustomEvent('abrir-script',{detail:'Adesivo 33x48_Modelo.js'}));const b=document.createElement('button');b.dataset.tool='adesivos';b.hidden=true;document.querySelector('#app-shell').append(b);b.click();b.remove();})()`);
        await esperarTela(`document.querySelector('#app-mensagem').textContent==='Ferramenta não disponível.'`, 'Comando antigo recusado');
        assert.equal(await avaliar(`document.querySelector('#app-shell').dataset.activeTool`), ativa);
        assert.equal(await avaliar(`raizAntesLegado===document.querySelector('#pdf-ferramenta')&&canvasAntesLegado===document.querySelector('#pdf-visualizacao canvas')`),true);
        assert.equal(await avaliar(`document.querySelector('#workspace-adesivos')===null&&document.querySelector('[data-tool="adesivos"]')===null`),true);
        await semLegadoCarregado();
    };
    await avaliar(`(async()=>{const {PDFPreview}=await import('/js/tools/pdf-preview.js'),{PDFMiniaturas}=await import('/js/tools/pdf-thumbnails.js');window.medidasAbas={cargas:0,principais:0,filas:0};window.downloadsAbas=0;const clique=HTMLAnchorElement.prototype.click;HTMLAnchorElement.prototype.click=function(){if(this.download)downloadsAbas++;return clique.call(this);};
        for(const [alvo,nome,chave] of [[PDFPreview.prototype,'preparar','cargas'],[PDFPreview.prototype,'mostrar','principais'],[PDFMiniaturas.prototype,'processarFila','filas']]){const f=alvo[nome];alvo[nome]=function(...a){medidasAbas[chave]++;return f.apply(this,a);};}})()`);
    assert.equal(await avaliar(`document.querySelector('#sidebar')===null`),true);
    assert.equal(await avaliar(`document.querySelector('[data-close-tool="inicio"]')===null`),true);
    assert.deepEqual(await avaliar(`[...document.querySelectorAll('#workspace-inicio .app-cartao')].map(b=>b.dataset.tool)`),['pdfs','qrcodes']);
    await semLegadoCarregado();
    await comandoAntigo();
    await clicar('#app-menu-arquivo');
    await ativar('inicio'); await imagem('00-inicio-abas'); await ativar('pdfs');
    assert.equal(await avaliar(`document.querySelector('[data-command="pdf-exportar"]').disabled`),true, await avaliar(`JSON.stringify({fonte:document.querySelector('#pdf-salvar-copia').disabled,menu:document.querySelector('[data-command="pdf-exportar"]').outerHTML})`));
    await clicar('#app-menu-arquivo'); await clicar('#app-menu-exibir');
    await esperarTela(`document.querySelectorAll('#app-menus details[open]').length===1`,'Um menu aberto por vez');
    await avaliar(`document.querySelector('#app-menu-exibir').dispatchEvent(new KeyboardEvent('keydown',{bubbles:true,key:'ArrowUp'}))`);
    assert.equal(await avaliar(`document.activeElement.dataset.command`),'inicio');
    await avaliar(`document.activeElement.dispatchEvent(new KeyboardEvent('keydown',{bubbles:true,key:'Escape'}))`);
    for (const total of [100,350]) {
        await avaliar(`(async()=>{const {PDFDocument}=await import('/vendor/pdf-lib/pdf-lib.js');const p=await PDFDocument.create();for(let i=0;i<${total};i++)p.addPage([600,900]);const d=new DataTransfer();d.items.add(new File([await p.save()],'abas-${total}.pdf'));const e=document.querySelector('#pdf-arquivo');e.files=d.files;e.dispatchEvent(new Event('change',{bubbles:true}));})()`);
        await pronto();
        if (total === 100) {
            await avaliar(`(async()=>{const {PDFDocument}=await import('/vendor/pdf-lib/pdf-lib.js');
                const p=await PDFDocument.create();p.addPage([211,311]);const d=new DataTransfer();
                d.items.add(new File([await p.save()],'segunda.pdf'));const e=document.querySelector('#pdf-arquivo-aba');
                e.files=d.files;e.dispatchEvent(new Event('change',{bubbles:true}));})()`);
            await esperarTela("document.querySelector('#pdf-nome').textContent==='segunda.pdf' && !document.querySelector('#pdf-salvar-copia').disabled","Segunda aba");
            for (const [key,name,count,width] of [['s','atalho-segunda',1,211],['e','atalho-primeira',100,600]]) {
                await avaliar("document.querySelector('#pdf-miniaturas').focus()");
                await cdp('Input.dispatchKeyEvent',{type:'rawKeyDown',modifiers:2,key,code:'Key'+key.toUpperCase(),windowsVirtualKeyCode:key.toUpperCase().charCodeAt(0)});
                await cdp('Input.dispatchKeyEvent',{type:'keyUp',key,code:'Key'+key.toUpperCase()});
                await esperarTela("document.querySelector('#app-exportacao-dialogo').open","Exportação da aba ativa");
                await avaliar("document.querySelector('#app-exportacao-nome').value="+JSON.stringify(name));
                await clicar('#app-exportacao-confirmar');
                const pdf = await baixar(name+'.pdf',count);
                assert.equal(pdf.getPage(0).getWidth(),width);
                await pronto();
                if (key==='s') {
                    await clicar('#pdf-outros-documentos button');
                    await esperarTela("document.querySelector('#pdf-nome').textContent==='abas-100.pdf' && !document.querySelector('#pdf-salvar-copia').disabled","Retorno ao primeiro PDF");
                }
            }
            await clicar('#pdf-outros-documentos button:last-child');
            async function arrastarTexto(id) {
                const box = await avaliar(`(() => {
                    const el = document.getElementById('${id}');
                    el.scrollIntoView({block:'center'});
                    const range = document.createRange();
                    range.selectNodeContents(el);
                    const r = range.getBoundingClientRect();
                    const hit = document.elementFromPoint(r.x+2,r.y+r.height/2);
                    if (!el.contains(hit)) throw Error(id+' fora da área atingível: '+hit?.outerHTML.slice(0,120));
                    getSelection().removeAllRanges();
                    return [r.x + 1, r.right - 1, r.y + r.height / 2];
                })()`);
                const [x, end, y] = box;
                await cdp('Input.dispatchMouseEvent',{type:'mousePressed',button:'left',clickCount:1,x,y});
                await cdp('Input.dispatchMouseEvent',{type:'mouseMoved',button:'left',buttons:1,x:end,y});
                await cdp('Input.dispatchMouseEvent',{type:'mouseReleased',button:'left',x:end,y});
                return avaliar('getSelection().toString()');
            }
            assert.equal(await arrastarTexto('pdf-pagina-atual'), '', 'Arrastar rótulo');
            assert.match(await arrastarTexto('pdf-nome'), /abas-100/, 'Copiar nome');
            await avaliar("getSelection().removeAllRanges(); document.querySelector('#pdf-miniaturas').focus()");
            await cdp('Input.dispatchKeyEvent',{type:'rawKeyDown',modifiers:2,key:'a',code:'KeyA',windowsVirtualKeyCode:65});
            await cdp('Input.dispatchKeyEvent',{type:'keyUp',key:'a',code:'KeyA',windowsVirtualKeyCode:65});
            assert.equal(await avaliar("document.querySelectorAll('#pdf-miniaturas button[aria-pressed=false]').length"),0);
            await clicar('#pdf-miniaturas button[data-pagina="1"]');
        }
        assert.equal(await avaliar(`document.querySelector('#pdf-salvar-copia').disabled`),false,'PDF sem edições também pode ser exportado');
        const antes = await avaliar('downloadsAbas');
        await avaliar(`document.querySelector('#pdf-salvar-copia').click()`);
        await esperarTela(`document.querySelector('#app-exportacao-dialogo').open`,'Exportação centralizada');
        assert.equal(await avaliar('downloadsAbas'),antes,'Abrir janela não baixa');
        await clicar('#app-exportacao-cancelar'); assert.equal(await avaliar('downloadsAbas'),antes);
        assert.equal(await avaliar(`document.querySelector('#pdf-alteracoes-pendentes').hidden`),true);
        await avaliar(`document.querySelector('#pdf-salvar-copia').click()`);
        await esperarTela(`document.querySelector('#app-exportacao-dialogo').open`,'Exportação normal');
        await avaliar(`document.querySelector('#app-exportacao-nome').value='abas-normal-${total}'`);
        if (total === 100) {
            await avaliar("document.querySelector('#app-exportacao-nome').focus()");
            await cdp('Input.dispatchKeyEvent',{type:'rawKeyDown',modifiers:2,key:'a',code:'KeyA',windowsVirtualKeyCode:65});
            await cdp('Input.dispatchKeyEvent',{type:'keyUp',key:'a',code:'KeyA',windowsVirtualKeyCode:65});
            assert.equal(await avaliar("document.activeElement.selectionEnd-document.activeElement.selectionStart===document.activeElement.value.length"),true);
        }
        await imagem('00-exportacao-normal'); await clicar('#app-exportacao-confirmar'); await pronto();
        await baixar(`abas-normal-${total}.pdf`,total);
        await clicar('#pdf-miniaturas button[data-pagina="2"]'); await esperarTela(`document.querySelector('#pdf-pagina-atual').textContent==='2 / ${total}'`,'Página 2');
        await avaliar(`document.querySelector('#pdf-miniaturas button[data-pagina="4"]').dispatchEvent(new MouseEvent('click',{bubbles:true,ctrlKey:true}))`);
        await esperarTela(`document.querySelector('#pdf-pagina-atual').textContent==='4 / ${total}'`,'Seleção múltipla');
        await clicar('#app-menu-editar'); await clicar('[data-command="pdf-girar-direita"]'); await pronto(); await clicar('#pdf-zoom-real');
        await esperarTela(`document.querySelector('#pdf-zoom-valor').textContent==='100%'`,'Zoom da aba');
        await esperarTela(`document.querySelector('#pdf-visualizacao canvas').width===900`,'Renderização do zoom concluída');
        await clicar('#pdf-ferramenta-organizar');
        await clicar('#app-menu-arquivo'); await clicar('[data-command="pdf-informacoes"]');
        await esperarTela(`!document.querySelector('#pdf-detalhes').hidden`,'Menu Informações real');
        await clicar('#pdf-informacoes');
        await clicar('#app-menu-exibir'); await clicar('[data-command="pdf-zoom-real"]');
        await esperarTela(`document.querySelector('#pdf-visualizacao canvas').width===900`,'Menu de zoom real');
        await clicar('#app-menu-arquivo'); await clicar('[data-command="pdf-adicionar"]');
        await esperarTela(`document.querySelector('#pdf-uniao-janela').open`,'Menu abre união existente'); await clicar('#pdf-uniao-fechar');
        await clicar('#pdf-zoom-mais'); await clicar('#pdf-zoom-mais');
        await esperarTela(`document.querySelector('#pdf-visualizacao canvas').width===1296`,'Zoom manual preservável');
        await avaliar(`window.raizPreservada=document.querySelector('#pdf-ferramenta');window.canvasPreservado=document.querySelector('#pdf-visualizacao canvas');document.querySelector('#pdf-visualizacao').scrollTop=80;document.querySelector('#pdf-visualizacao').scrollLeft=120;
            window.estadoAba={pagina:document.querySelector('#pdf-pagina-atual').textContent,zoom:document.querySelector('#pdf-zoom-valor').textContent,y:document.querySelector('#pdf-visualizacao').scrollTop,cargas:medidasAbas.cargas};`);
        await comandoAntigo();
        assert.equal(await contarUnload(),1,'Comando antigo conserva as alterações pendentes');
        for (let i=0;i<3;i++) {
            await ativar('inicio');
            assert.equal(await avaliar(`document.querySelector('#workspace-pdfs').hidden`),true);
            assert.equal(await contarUnload(),1,'Proteção do navegador continua ativa na aba oculta');
            if (i === 0) { await navegarECancelar(); assert.equal(await avaliar(`document.querySelector('#app-shell').dataset.activeTool`),'inicio'); }
            const contagens = await avaliar('JSON.stringify(medidasAbas)');
            await avaliar(`new Promise(r=>setTimeout(r,160))`);
            assert.equal(await avaliar('JSON.stringify(medidasAbas)'),contagens,'Aba oculta não continua renderizando');
            await ativar('qrcodes'); assert.match(await avaliar(`document.querySelector('#workspace-qrcodes').textContent`), /QR Codes/);
            await ativar('inicio');
            await clicar('#workspace-inicio [data-tool="pdfs"]');
            await esperarTela(`document.querySelector('#app-shell').dataset.activeTool==='pdfs'`,'Reabrir ferramenta existente');
            assert.equal(await avaliar(`document.querySelectorAll('#pdf-ferramenta').length`),1);
        }
        assert.equal(await avaliar(`raizPreservada===document.querySelector('#pdf-ferramenta')&&canvasPreservado===document.querySelector('#pdf-visualizacao canvas')`),true);
        assert.equal(await avaliar(`medidasAbas.cargas===estadoAba.cargas`),true);
        assert.equal(await avaliar(`document.querySelector('#pdf-pagina-atual').textContent===estadoAba.pagina&&document.querySelector('#pdf-zoom-valor').textContent===estadoAba.zoom&&document.querySelector('#pdf-visualizacao').scrollTop===estadoAba.y`),true);
        assert.equal(await avaliar(`document.querySelector('#pdf-opcoes-organizar').hidden`),false);
        assert.equal(await avaliar(`document.querySelectorAll('#pdf-miniaturas button[aria-pressed="true"]').length`),2);
        await imagem('00-abas-'+total);
        await clicar('#pdf-ferramenta-redimensionar');
        await avaliar(`document.querySelector('#pdf-redim-formato').value='A5';document.querySelector('#pdf-redim-formato').dispatchEvent(new Event('change',{bubbles:true}))`);
        await clicar('#pdf-redim-prever'); await esperarTela(`!document.querySelector('#pdf-redim-aplicar').disabled`,'Prévia em andamento na aba');
        await avaliar(`window.previaAba=document.querySelector('#pdf-visualizacao canvas');window.cargasPrevia=medidasAbas.cargas;window.textoPrevia=document.querySelector('#pdf-redim-resultado').textContent`);
        await ativar('inicio'); await ativar('pdfs');
        await esperarTela(`document.querySelector('#pdf-visualizacao canvas')===previaAba`,'Prévia preservada ao retornar');
        assert.equal(await avaliar(`!document.querySelector('#pdf-redim-aplicar').disabled&&document.querySelector('#pdf-redim-formato').value==='A5'&&document.querySelector('#pdf-redim-resultado').textContent===textoPrevia&&medidasAbas.cargas===cargasPrevia`),true);
        await clicar('#pdf-redim-cancelar'); await pronto();
        await avaliar(`document.querySelector('#pdf-salvar-copia').click()`); await esperarTela(`document.querySelector('#app-exportacao-dialogo').open`,'Cancelar cópia alterada');
        await clicar('#app-exportacao-cancelar'); assert.equal(await avaliar(`document.querySelector('#pdf-alteracoes-pendentes').hidden`),false);
        await clicar('#app-menu-arquivo'); await clicar('[data-command="pdf-exportar"]'); await esperarTela(`document.querySelector('#app-exportacao-dialogo').open`,'Exportar pelo menu');
        await avaliar(`document.querySelector('#app-exportacao-nome').value='abas-editadas-${total}'`); await clicar('#app-exportacao-confirmar'); await pronto();
        const exportado = await baixar(`abas-editadas-${total}.pdf`,total); assert.equal(exportado.getPage(3).getRotation().angle,90);
        assert.equal(await avaliar(`document.querySelector('#pdf-alteracoes-pendentes').hidden`),true);
        await clicar('#pdf-girar-esquerda'); await pronto();
        await avaliar(`window.urlOriginalAbas=URL.createObjectURL;URL.createObjectURL=()=>{throw new Error('Falha controlada de exportação')};document.querySelector('#pdf-salvar-copia').click()`);
        await esperarTela(`document.querySelector('#app-exportacao-dialogo').open`,'Falha de exportação'); await clicar('#app-exportacao-confirmar'); await pronto();
        await esperarTela(`document.querySelector('#app-exportacao-status').textContent.includes('Falha controlada')`,'Erro fica na janela');
        assert.equal(await avaliar(`document.querySelector('#pdf-alteracoes-pendentes').hidden`),false); await avaliar(`URL.createObjectURL=urlOriginalAbas`); await clicar('#app-exportacao-cancelar');
        await clicar('#pdf-zoom-pagina');
        await cdp('Emulation.setDeviceMetricsOverride',{width:1024,height:600,deviceScaleFactor:1,mobile:false});
        await esperarTela(`(()=>{const a=document.querySelector('#pdf-visualizacao'),c=a.querySelector('canvas');return c&&c.width<=a.clientWidth-30&&c.height<=a.clientHeight-30})()`,'Encaixe em janela pequena');
        assert.equal(await avaliar(`document.documentElement.scrollHeight<=innerHeight+1`),true); await imagem('00-abas-janela-pequena');
        await cdp('Emulation.setDeviceMetricsOverride',{width:1440,height:1000,deviceScaleFactor:1,mobile:false});
        await clicar('[data-close-tool="pdfs"]'); await esperarTela(`document.querySelector('#pdf-confirmar-descarte').open`,'Fechar aba alterada');
        await clicar('#pdf-continuar-editando'); await esperarTela(`!document.querySelector('#pdf-confirmar-descarte').open`,'Cancelar fechamento');
        assert.equal(await avaliar(`raizPreservada===document.querySelector('#pdf-ferramenta')`),true);
        await clicar('[data-close-tool="pdfs"]'); await esperarTela(`document.querySelector('#pdf-confirmar-descarte').open`,'Confirmar fechamento');
        await clicar('#pdf-descartar-sair'); await esperarTela(`!document.querySelector('#pdf-ferramenta')`,'PDF encerrado');
        assert.equal(await contarUnload(),0);
        await ativar('pdfs'); assert.equal(await avaliar(`document.querySelector('#pdf-conteudo').hidden`),true);
    }
    await ativar('inicio'); await ativar('qrcodes');
    assert.match(await avaliar(`document.querySelector('#workspace-qrcodes').textContent`),/QR Codes/);
    assert.equal(await avaliar(`document.querySelector('#app-menu-editar')===null&&document.querySelector('[data-command="pdf-exportar"]')===null`),true);
    await clicar('[data-close-tool="qrcodes"]'); await esperarTela(`!document.querySelector('#workspace-qrcodes')`,'Fechar QR');
    await ativar('qrcodes'); assert.equal(await avaliar(`document.querySelectorAll('#workspace-qrcodes').length`),1);
    await clicar('#app-menu-arquivo'); await clicar('[data-command="fechar-aba"]');
    await esperarTela(`!document.querySelector('#workspace-qrcodes')`,'Fechar QR pelo menu compartilhado');
    await ativar('pdfs');
    await semLegadoCarregado();
    // Compatibilidade de leitura explicitamente testada fora da UI: rotas legadas
    // continuam disponíveis, sem serem solicitadas pela aplicação principal.
    const resposta = await fetch('http://localhost:3000/api/scripts'); assert.equal(resposta.status,200);
    const { scripts } = await resposta.json(); assert.ok(scripts.includes('Adesivo 33x48_Modelo.js'));
    const modelo = await fetch('http://localhost:3000/api/scripts/'+encodeURIComponent(scripts[0]));
    assert.equal(modelo.status,200); assert.ok(Array.isArray((await modelo.json()).sections));
    const ausente = await fetch('http://localhost:3000/api/scripts/arquivo-inexistente.js'); assert.equal(ausente.status,404);
    console.log('PASSOU: somente PDFs/QR na aplicação; comandos antigos recusados sem carregar Adesivos; API legada preservada; abas PDF 100/350, exportação, proteção e fechamento/reabertura de QR.');
}
