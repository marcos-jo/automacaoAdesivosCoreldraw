import {writeFileSync,readFileSync} from 'node:fs';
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
 const fixture=JSON.parse(control(`
w=PdfWriter()
p=w.add_blank_page(240,320)
s=DecodedStreamObject()
s.set_data(b'0 0 1 rg 10 20 30 40 re f')
p[NameObject('/Contents')]=w._add_object(s)
a,b=secrets.token_hex(16),secrets.token_hex(24)
w.encrypt(a,b,permissions_flag=0,algorithm="AES-256")
out=io.BytesIO()
w.write(out)
normal=base64.b64encode(out.getvalue()).decode()
w.add_metadata({'/Title':'Controle estrutural'})
extra=io.BytesIO()
w.write(extra)
print(json.dumps([normal,a,b,base64.b64encode(extra.getvalue()).decode()]))
`));
 const original=Buffer.from(fixture[0],'base64');
 const digest=b=>createHash('sha256').update(b).digest('hex');
 const antes=digest(original);
const file=path.join(temp,'original.pdf'),dest=path.join(temp,'copia.pdf');
 writeFileSync(file,original);
 assert.equal(control(`
r=PdfReader('original.pdf',strict=True)
assert r.is_encrypted and r.decrypt(sys.stdin.read()).name=='USER_PASSWORD' and len(r.pages)==1
print('ok')
`,fixture[1]).trim(),'ok');


 class Hidden extends electron.BrowserWindow {show(){} focus(){}}
 let saves=0;
 const app=await startDesktop({...electron,BrowserWindow:Hidden,dialog:{...electron.dialog,
  showOpenDialog:async()=>({canceled:false,filePaths:[file]}),
  showSaveDialog:async()=>({canceled:false,filePath:++saves===1?file:dest})}},
  {profile:path.join(temp,'profile')});
 let marco='inicializa��o';
 const run=async x=>{try{return await app.window.webContents.executeJavaScript(x,true)}catch{throw Error(marco)}};
 async function wait(expr,label){for(let i=0;i<1200;i++){if(await run('Boolean('+expr+')'))return;await new Promise(r=>setTimeout(r,100))}throw Error(label)}
 const button="Array.from(document.querySelectorAll('button')).find(b=>b.textContent==='Remover senha')";
 await wait("document.querySelector('[data-tool=pdfs]')",'ferramenta');
 await run("document.querySelector('[data-tool=pdfs]').click()");
 await wait("document.querySelector('#pdf-arquivo')",'Importar');
 await run("document.querySelector('#pdf-arquivo').click()");
 await wait(button+" && !("+button+").disabled",'motor verificado');
 async function tentativa(senha,resultado){
  await run("("+button+").click()");
  await run("document.querySelector('dialog[open] input[type=password]').value="+JSON.stringify(senha));
  await run("document.querySelector('dialog[open] form').requestSubmit()");
  await wait("!("+button+").disabled && ("+button+").nextElementSibling.textContent.includes("+JSON.stringify(resultado)+")",'resultado da autorização');
 }
 marco='token';
 if(await run("desktop4PrintShops.motorProprietario('C:/arbitrario.pdf')"))throw Error('Escopo IPC');
 marco='abrir di�logo de cancelamento';
 await run('('+button+').click()');
 marco='bot�o de cancelamento';
 await run("document.querySelector('dialog[open][aria-label=\"Remover senha\"] button[type=button]').click()");
 await wait('('+button+').nextElementSibling.textContent.includes('+JSON.stringify('cancelada')+')','cancelamento');
 assert.equal(saves,0);
 marco='senha de abertura';
 await tentativa(fixture[1],'recusada');
 assert.equal(saves,0);
 marco='destino original';
 await tentativa(fixture[2],'recusada');
 assert.equal(digest(await readFile(file)),antes);
 marco='c�pia nova';
 await tentativa(fixture[2],'salva');
 assert.equal(saves,2);
 control(`
r=PdfReader('copia.pdf',strict=True)
assert not r.is_encrypted and len(r.pages)==1 and tuple(r.pages[0].mediabox)==(0,0,240,320)
assert r.pages[0].get_contents().get_data()==b'0 0 1 rg 10 20 30 40 re f'
`);
 assert.equal(digest(await readFile(file)),antes);
 console.log('PASS Importar, motor verificado, senha de abertura recusada, original como destino recusado, nova copia reaberta e hash original');
}
import * as electron from 'electron';
import {startDesktop} from '../desktop/app.mjs';
import { app as shell } from 'electron';
testar().then(()=>shell.exit(0)).catch(err=>{console.error('Falha no ensaio:',String(err.message).replace(/[0-9a-f]{16,}/gi,'[oculto]').slice(0,180));shell.exit(1)});
