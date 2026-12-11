import {existsSync,readFileSync} from 'node:fs';
import assert from 'node:assert/strict';
import {spawnSync} from 'node:child_process';
import {readFile} from 'node:fs/promises';
import {createHash} from 'node:crypto';
import path from 'node:path';



const temp=process.env.OWNER_UI_TEST_DIR;
const python=path.resolve('build/libreoffice/runtime/program/python.exe');
const wheels=path.resolve('build/pdf-owner');
const pins=readFileSync('desktop/pdf-owner-wheels.json','utf8');
const setup=`
import base64,hashlib,io,json,secrets,sys,zipfile
from pathlib import Path
for name,h in json.loads(sys.argv[2]).items():
 data=(Path(sys.argv[1])/name).read_bytes()
 assert hashlib.sha256(data).hexdigest()==h
 zipfile.ZipFile(io.BytesIO(data)).extractall(Path.cwd())
sys.path.insert(0,str(Path.cwd()))
from pypdf import PdfWriter,PdfReader
from pypdf.generic import NameObject,DecodedStreamObject
`;
function control(code,input){
 const proc=spawnSync(python,['-I','-B','-c',setup+code,wheels,pins],{cwd:temp,windowsHide:true,input,encoding:'utf8'});
 assert.equal(proc.status,0,'Controle local falhou');
 return proc.stdout;
}
async function testar(){
 const nomes=['Livre.pdf','Abertura.pdf','Montagem.pdf'];
 const arquivos=nomes.map(n=>path.join(temp,n));
 const destino=path.join(temp,'grupo.pdf');
 const senhas=JSON.parse(control(`
owners=[None,secrets.token_hex(24),secrets.token_hex(24)]
for i,name in enumerate(['Livre.pdf','Abertura.pdf','Montagem.pdf']):
 w=PdfWriter()
 p=w.add_blank_page(200+i*30,300+i*40)
 s=DecodedStreamObject()
 s.set_data(f'{int(i==0)} {int(i==1)} {int(i==2)} rg 10 20 {30+5*i} 40 re f'.encode())
 p[NameObject('/Contents')]=w._add_object(s)
 if i: w.encrypt(secrets.token_hex(16) if i==1 else '',owners[i],permissions_flag=0,algorithm='AES-256')
 w.write(name)
print(json.dumps(owners))
`));
 const hashes=()=>arquivos.map(f=>createHash('sha256').update(readFileSync(f)).digest('hex'));
 const originais=hashes();
 class Hidden extends electron.BrowserWindow {show(){} focus(){}}
 let gravacoes=0;
 const app=await startDesktop({...electron,BrowserWindow:Hidden,dialog:{...electron.dialog,
  showOpenDialog:async()=>({canceled:false,filePaths:arquivos}),
  showSaveDialog:async()=>{gravacoes++;return {canceled:false,filePath:destino}}}},
  {profile:path.join(temp,'perfil')});
 const run=x=>app.window.webContents.executeJavaScript(x,true);
 async function wait(x,label){for(let i=0;i<900;i++){if(await run('Boolean('+x+')'))return;await new Promise(r=>setTimeout(r,100))}throw Error(label)}
 const btn="Array.from(document.querySelectorAll('button')).find(b=>b.textContent==='Remover senha')";
 const dlg="document.querySelector('dialog[open][aria-label=\"Remover senha\"]')";
 const clicar=id=>run('document.querySelector('+JSON.stringify(id)+').click()');
 await wait("document.querySelector('[data-tool=pdfs]')",'início');
 await clicar('[data-tool=pdfs]'); await clicar('#pdf-arquivo');
 await wait(btn+' && !('+btn+').disabled','motor de lote');
 for(const modo of ['cancelar','errar','confirmar']){
  await run('('+btn+').click()');
  for(const i of [1,2]){
   await wait(dlg+' && '+dlg+'.querySelector("span").textContent.includes('+JSON.stringify(nomes[i])+')','pedido por arquivo');
   if(i===2 && modo==='cancelar'){await run(dlg+'.querySelector("[type=button]").click()');break;}
   await run(dlg+'.querySelector("input").value='+JSON.stringify(i===2 && modo==='errar'?senhas[1]:senhas[i]));
   await run(dlg+'.querySelector("form").requestSubmit()');
  }
  if(modo==='confirmar')break;
  const estado=modo==='cancelar'?'cancelada':'recusado';
  await wait('!('+btn+').disabled && ('+btn+').nextElementSibling.textContent.includes('+JSON.stringify(estado)+')','recusa integral');
  assert.ok(await run("document.querySelector('#pdf-uniao-gerar').disabled && document.querySelector('#pdf-uniao-lista').children.length===0 && document.querySelector('#pdf-salvar-copia').disabled"));
  assert.equal(gravacoes,0);
  assert.deepEqual(hashes(),originais);
 }
 await wait("!document.querySelector('#pdf-uniao-gerar').disabled && document.querySelector('#pdf-uniao-lista').children.length===3",'três páginas prontas');
 await clicar('#pdf-uniao-gerar');
 await wait("!document.querySelector('#pdf-uniao-janela').open && !document.querySelector('#pdf-salvar-copia').disabled",'editor');
 await clicar('#pdf-salvar-copia'); await clicar('#app-exportacao-confirmar');
 await wait("!document.querySelector('#pdf-arquivo').disabled",'salvamento');
 for(let i=0;i<200&&!existsSync(destino);i++) await new Promise(r=>setTimeout(r,50));
 control(`
r=PdfReader('grupo.pdf',strict=True)
assert not r.is_encrypted and len(r.pages)==3
for i,p in enumerate(r.pages):
 assert tuple(p.mediabox)==(0,0,200+i*30,300+i*40)
 assert f'{int(i==0)} {int(i==1)} {int(i==2)} rg 10 20 {30+5*i} 40 re f'.encode() in p.get_contents().get_data()
`);
 assert.equal(gravacoes,1);assert.deepEqual(hashes(),originais);
 console.log('PASS lote UI: cancelamento, erro final, união reaberta, três vetores e dimensões em ordem, hashes intactos');
}

import * as electron from 'electron';
import {startDesktop} from '../desktop/app.mjs';
import { app as shell } from 'electron';
testar().then(()=>shell.exit(0)).catch(err=>{console.error('Falha no ensaio:',String(err.message).replace(/[0-9a-f]{16,}/gi,'[oculto]').slice(0,180));shell.exit(1)});
