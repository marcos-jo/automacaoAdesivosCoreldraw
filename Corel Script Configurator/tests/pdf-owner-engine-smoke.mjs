import assert from 'node:assert/strict';
import {spawnSync} from 'node:child_process';
import {mkdtemp,rm,readFile,writeFile} from 'node:fs/promises';
import {createHash} from 'node:crypto';
import path from 'node:path';
import os from 'node:os';
import {copiarPdfComProprietario} from '../desktop/pdf-owner-engine.mjs';

const temp=await mkdtemp(path.join(os.tmpdir(),'4ps-owner-control-'));
const python=path.resolve('build/libreoffice/runtime/program/python.exe');
const wheels=path.resolve('build/pdf-owner');
const pins=await readFile('desktop/pdf-owner-wheels.json','utf8');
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
try {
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
 await assert.rejects(copiarPdfComProprietario(original,fixture[1]));
 await assert.rejects(copiarPdfComProprietario(Buffer.from(fixture[3],'base64'),fixture[2]));
 const copia=await copiarPdfComProprietario(original,fixture[2]);
 const destino=path.join(temp,'copia.pdf');
 await writeFile(destino,copia);
 control(`
r=PdfReader('copia.pdf',strict=True)
assert not r.is_encrypted and len(r.pages)==1
assert tuple(r.pages[0].mediabox)==(0,0,240,320)
assert r.pages[0].get_contents().get_data()==b'0 0 1 rg 10 20 30 40 re f'
`);
 assert.equal(digest(original),antes);
 console.log('PASS adaptador real: abertura recusada, proprietário autorizado, cópia salva e reaberta, vetor, dimensões e hash original');
} finally {await rm(temp,{recursive:true,force:true,maxRetries:3});}
