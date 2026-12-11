import path from 'node:path';
import {createHash} from 'node:crypto';
import os from 'node:os';
import { readFile, mkdtemp, rm } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { spawn } from 'node:child_process';
import { verifyOfficeRuntime, privateOfficeEnvironment } from './libreoffice-runtime.mjs';
import { criarCopiaAutorizada } from './pdf-owner-copy.mjs';

const root = fileURLToPath(new URL('../',import.meta.url));
const maxBytes = 8 * 1024 * 1024;
export async function verificarMotorProprietario(packaged) {
    const office = packaged ? path.resolve(process.resourcesPath,'../lo') : path.join(root,'build/libreoffice/runtime');
    const wheels = packaged ? path.join(process.resourcesPath,'pdf-owner') : path.join(root,'build/pdf-owner');
    await verifyOfficeRuntime(office,path.join(root,'build/libreoffice/trust.json'));
    const pins = JSON.parse(await readFile(new URL('./pdf-owner-wheels.json',import.meta.url),'utf8'));
    for (const [nome, hash] of Object.entries(pins)) {
        if (createHash('sha256').update(await readFile(path.join(wheels,nome))).digest('hex') !== hash)
            throw Error('Dependência de PDF alterada.');
    }
    return true;
}
export async function copiarPdfComProprietario(original, senha, {packaged = false} = {}) {
    if (!(original instanceof Uint8Array) || !original.length || original.length > maxBytes ||
        typeof senha !== 'string' || !senha || senha.length > 1024) throw Error('Entrada inválida.');
    const office = packaged ? path.resolve(process.resourcesPath,'../lo') : path.join(root,'build/libreoffice/runtime');
    const wheels = packaged ? path.join(process.resourcesPath,'pdf-owner') : path.join(root,'build/pdf-owner');
    await verifyOfficeRuntime(office,path.join(root,'build/libreoffice/trust.json'));
    const pins = await readFile(new URL('./pdf-owner-wheels.json',import.meta.url),'utf8');
    const script = await readFile(new URL('./pdf-owner-worker.py',import.meta.url),'utf8');
    const temp = await mkdtemp(path.join(os.tmpdir(),'4ps-owner-'));
    try {
        const motor = { async autenticar(bytes, credencial) {
            // O worker só entrega bytes após autenticar, inspecionar e reabrir a própria saída.
            const saida = await new Promise((resolve,reject) => {
                const child = spawn(path.join(office,'program/python.exe'),['-I','-B','-c',script,pins,wheels],
                    {cwd:temp,env:privateOfficeEnvironment(office),windowsHide:true,stdio:['pipe','pipe','ignore']});
                const partes = [];
                let total = 0;
                const timer = setTimeout(() => child.kill(),60000);
                child.stdout.on('data', parte => {
                    total += parte.length;
                    if (total <= maxBytes) partes.push(parte); else child.kill();
                });
                child.once('error',reject);
                child.once('close',code => {
                    clearTimeout(timer);
                    if (code === 0 && total > 0 && total <= maxBytes) resolve(Buffer.concat(partes));
                    else reject(Error('Operação recusada.'));
                });
                child.stdin.on('error',() => {});
                child.stdin.end(JSON.stringify({pdf:Buffer.from(bytes).toString('base64'),senha:credencial}));
            });
            return {papel:'proprietario',inspecionar:()=>({criptografado:true,assinado:false,estruturasSuportadas:true}),
                copiarSemProtecao:()=>saida,reabrirEComparar:copia=>({criptografado:false,preservado:saida.equals(copia)}),fechar(){}};
        }};
        return await criarCopiaAutorizada(original,senha,motor);
    } finally { await rm(temp,{recursive:true,force:true,maxRetries:3}); }
}
