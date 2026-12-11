# Ensaio de desenvolvimento. Execute a partir do checkout em PowerShell 7.
$ErrorActionPreference = 'Stop'
$raiz = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$python = Join-Path $raiz 'build/libreoffice/runtime/program/python.exe'
$temporario = [IO.Path]::GetTempPath().TrimEnd('\')
$stage = Join-Path $temporario ('4ps-owner-aes-' + [guid]::NewGuid())
$pacotes = @(
    @('pypdf','7.3.1','pypdf-7.3.1-py3-none-any.whl','2068a8b29c28e498eb1c1fe531c53ef8f9be323252cb42fb9b3d1d3190ea91c3'),
    @('pycryptodome','4.7.0','pycryptodome-4.7.0-cp39-abi3-win_amd64.whl','6e724e75e16c2cfbeec19bd065d0d9bdc8d7f25b14ed016b9e1abc988ed96d58')
)
function Confirmar-Hash($arquivo, $esperado) {
    if ((Get-FileHash -LiteralPath $arquivo -Algorithm SHA256).Hash -ne $esperado) {
        throw 'SHA-256 divergente'
    }
}
New-Item -ItemType Directory -Path $stage | Out-Null
try {
    foreach ($pacote in $pacotes) {
        $nome,$versao,$wheel,$hash = $pacote
        $registro = Invoke-RestMethod "https://pypi.org/pypi/$nome/$versao/json"
        $item = $registro.urls | Where-Object filename -eq $wheel
        if ($item.digests.sha256 -ne $hash -or ([uri]$item.url).Host -ne 'files.pythonhosted.org') {
            throw 'Registro do wheel divergente'
        }
        $arquivo = Join-Path $stage $wheel
        Invoke-WebRequest $item.url -OutFile $arquivo
        Confirmar-Hash $arquivo $hash
        [IO.Compression.ZipFile]::ExtractToDirectory($arquivo,(Join-Path $stage $nome))
    }
    # Controle negativo no arquivo de staging, após extrair a cópia conferida.
    [IO.File]::AppendAllText($arquivo,'x')
    $recusado = $false
    try { Confirmar-Hash $arquivo $hash }
    catch { if ($_.Exception.Message -ne 'SHA-256 divergente') { throw }; $recusado = $true }
    if (!$recusado) { throw 'O controle de integridade aceitou um wheel alterado' }
    & $python -I -B (Join-Path $raiz 'tests/pdf-owner-staging.py') (Join-Path $stage 'pypdf') (Join-Path $stage 'pycryptodome')
    if ($LASTEXITCODE) { throw 'Falha no teste de staging' }
    Write-Output 'PASS controle negativo de integridade'
} finally {
    if ([IO.Path]::GetDirectoryName([IO.Path]::GetFullPath($stage)) -eq $temporario) {
        Remove-Item -LiteralPath $stage -Recurse -Force
    }
}
