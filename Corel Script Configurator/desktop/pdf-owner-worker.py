"""Executor privado. Código e pins vêm do ASAR; recebe PDF e credencial apenas por stdin."""
import base64
import hashlib
import io
import json
import logging
from pathlib import Path
import sys
import zipfile

def exigir(condicao):
    if not condicao:
        raise ValueError()

def retrato(pdf):
    # Primeiro recorte: árvore plana e páginas vetoriais sem recursos externos.
    root = pdf.trailer["/Root"]
    exigir(set(root) == {"/Type", "/Pages"} and root["/Type"] == "/Catalog")
    tree = root["/Pages"]
    exigir(set(tree) == {"/Type", "/Count", "/Kids"} and tree["/Type"] == "/Pages")
    exigir(len(tree["/Kids"]) == tree["/Count"] and 0 < tree["/Count"] <= 100)
    exigir(not pdf.xref_objStm and "/Prev" not in pdf.trailer)
    exigir(set(pdf.trailer) <= {"/Size","/Root","/Info","/ID","/Encrypt"})
    info = pdf.trailer.get("/Info")
    metadata = info.get_object() if info else {}
    exigir(set(metadata) <= {"/Producer"} and isinstance(metadata.get("/Producer",""),str))
    referencias = {root.indirect_reference.idnum,tree.indirect_reference.idnum}
    for chave in ("/Info","/Encrypt"):
        if chave in pdf.trailer:
            referencias.add(pdf.trailer.raw_get(chave).idnum)
    paginas = []
    for ref in tree["/Kids"]:
        pg = ref.get_object()
        exigir(set(pg) == {"/Type","/Parent","/MediaBox","/Resources","/Contents"})
        exigir(pg["/Type"] == "/Page" and pg.raw_get("/Parent") == tree.indirect_reference)
        exigir(not pg["/Resources"] and len(pg["/MediaBox"]) == 4)
        stream = pg["/Contents"]
        exigir(not set(stream) and len(stream.get_data()) <= 1048576)
        referencias.update((ref.idnum,pg.raw_get("/Contents").idnum))
        paginas.append((tuple(pg["/MediaBox"]),stream.get_data()))
    exigir(set(pdf.xref) <= {0,65535} and set(pdf.xref.get(0,{})) == referencias)
    return str(metadata.get("/Producer","")), paginas

def executar():
    pins = json.loads(sys.argv[1])
    destino = Path.cwd()
    for nome, esperado in pins.items():
        dados = (Path(sys.argv[2]) / nome).read_bytes()
        exigir(hashlib.sha256(dados).hexdigest() == esperado)
        with zipfile.ZipFile(io.BytesIO(dados)) as pacote:
            pacote.extractall(destino)
    sys.path.insert(0,str(destino))
    from pypdf import PdfReader, PdfWriter, PasswordType
    entrada = json.load(sys.stdin)
    senha = entrada.pop("senha")
    exigir(isinstance(senha,str) and senha)
    dados = base64.b64decode(entrada["pdf"],validate=True)
    exigir(dados.count(b"%%EOF") == 1 and b"/ByteRange" not in dados)
    leitor = PdfReader(io.BytesIO(dados),strict=True)
    exigir(leitor.is_encrypted and leitor.decrypt(senha) == PasswordType.OWNER_PASSWORD)
    del senha
    original = retrato(leitor)
    saida = io.BytesIO()
    PdfWriter(clone_from=leitor).write(saida)
    copia = PdfReader(io.BytesIO(saida.getvalue()),strict=True)
    exigir(not copia.is_encrypted and retrato(copia) == original)
    sys.stdout.buffer.write(saida.getvalue())

logging.disable(logging.CRITICAL)
try:
    executar()
except Exception:
    sys.exit(1)
