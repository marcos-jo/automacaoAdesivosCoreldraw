"""Ensaio local. Os caminhos de módulos apontam somente para staging conferido."""
import hashlib
import io
import logging
import secrets
import sys

sys.path[:0] = sys.argv[1:]
from pypdf import PasswordType, PdfReader, PdfWriter
from pypdf.generic import DecodedStreamObject, NameObject

logging.disable(logging.CRITICAL)


def fixture(abertura, dono, largura):
    writer = PdfWriter()
    pagina = writer.add_blank_page(largura, 320)
    stream = DecodedStreamObject()
    stream.set_data(f"0 0 1 rg 10 20 {largura // 2} 40 re f".encode())
    pagina[NameObject("/Contents")] = writer._add_object(stream)
    writer.encrypt(abertura, dono, permissions_flag=0, algorithm="AES-256")
    out = io.BytesIO()
    writer.write(out)
    return out.getvalue()


def conteudo(reader):
    return [(tuple(p.mediabox), p.get_contents().get_data()) for p in reader.pages]


def copia_fixture(original, senha):
    reader = PdfReader(io.BytesIO(original), strict=True)
    if not senha or reader.decrypt(senha) != PasswordType.OWNER_PASSWORD:
        return None
    out = io.BytesIO()
    PdfWriter(clone_from=reader).write(out)
    copia = PdfReader(io.BytesIO(out.getvalue()), strict=True)
    assert not copia.is_encrypted and conteudo(copia) == conteudo(reader)
    return out.getvalue()


for largura, abertura in [(240, secrets.token_hex(16)), (280, "")]:
    dono = secrets.token_hex(24)
    original = fixture(abertura, dono, largura)
    antes = hashlib.sha256(original).digest()
    leitor = PdfReader(io.BytesIO(original), strict=True)
    assert leitor.is_encrypted and leitor.trailer["/Encrypt"]["/V"] == 5
    if abertura:
        assert leitor.decrypt(abertura) == PasswordType.USER_PASSWORD
    assert conteudo(leitor)[0][0] == (0, 0, largura, 320)
    for tentativa in ("", abertura, secrets.token_hex(16)):
        assert copia_fixture(original, tentativa) is None
    copia = copia_fixture(original, dono)
    reaberta = PdfReader(io.BytesIO(copia), strict=True)
    assert len(reaberta.pages) == 1
    assert conteudo(reaberta)[0][1] == f"0 0 1 rg 10 20 {largura // 2} 40 re f".encode()
    assert hashlib.sha256(original).digest() == antes

print("PASS 2 PDFs AES-256; leitura, recusas, proprietario, vetor, dimensoes e original")
