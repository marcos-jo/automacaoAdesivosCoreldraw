import { mkdir, readFile, writeFile, rename, rm } from 'node:fs/promises';
import { createHash, randomUUID } from 'node:crypto';
import { fileURLToPath } from 'node:url';
import path from 'node:path';

const root = fileURLToPath(new URL('../build/pdf-owner/', import.meta.url));
const pins = JSON.parse(await readFile(new URL('../desktop/pdf-owner-wheels.json', import.meta.url)));
const digest = bytes => createHash('sha256').update(bytes).digest('hex');
export async function preparePdfOwner() {
    await mkdir(root, {recursive:true});
    for (const [name, hash] of Object.entries(pins)) {
        const dest = path.join(root, name);
        try {
            if (digest(await readFile(dest)) !== hash) throw Error('Wheel de PDF alterado.');
            continue;
        } catch (error) { if (error.code !== 'ENOENT') throw error; }
        const [pkg, version] = name.split('-');
        const metadata = await fetch(`https://pypi.org/pypi/${pkg}/${version}/json`, {redirect:'error'});
        if (!metadata.ok) throw Error('Registro de dependência indisponível.');
        const file = (await metadata.json()).urls.find(x => x.filename === name && x.digests.sha256 === hash);
        if (!file || new URL(file.url).origin !== 'https://files.pythonhosted.org') throw Error('Origem do wheel inválida.');
        const response = await fetch(file.url, {redirect:'error'});
        if (!response.ok) throw Error('Dependência indisponível.');
        const bytes = Buffer.from(await response.arrayBuffer());
        if (digest(bytes) !== hash) throw Error('SHA-256 divergente.');
        const tmp = dest + '.' + randomUUID();
        try { await writeFile(tmp, bytes, {flag:'wx'}); await rename(tmp,dest); }
        finally { await rm(tmp,{force:true}); }
    }
}
