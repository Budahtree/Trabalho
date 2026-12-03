# Extrai um zip corrigindo nomes que o Windows recusa:
# pontos e virgulas no nome, espacos no fim, caracteres invalidos, nomes reservados e caminhos compridos.
# Uso: colar no PowerShell, ou: powershell -ExecutionPolicy Bypass -File extrair_zip.ps1

$nomeZip = "Projeto_exec_arquitetos_2022_2026-07-19_1942"
$dest    = "C:\Projeto_exec"          # pasta curta para evitar caminhos compridos
$maxNome = 60                         # maximo de caracteres por pasta/ficheiro

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$locais = @("$env:USERPROFILE\Desktop", "$env:USERPROFILE\OneDrive\Desktop",
            "$env:USERPROFILE\OneDrive\Ambiente de Trabalho", "$env:USERPROFILE\Ambiente de Trabalho")
$zip = Get-ChildItem -Path $locais -Filter "$nomeZip*.zip" -ErrorAction SilentlyContinue | Select-Object -First 1
if (-not $zip) { Write-Host "Zip nao encontrado no Ambiente de Trabalho." -ForegroundColor Red; return }
Write-Host "Zip: $($zip.FullName)"

$invalidos  = [IO.Path]::GetInvalidFileNameChars()
$reservados = @('CON','PRN','AUX','NUL') + (1..9 | ForEach-Object { "COM$_"; "LPT$_" })

function Limpar([string]$s, [bool]$ficheiro) {
    foreach ($c in $invalidos) { $s = $s.Replace([string]$c, '_') }
    # pontos e virgulas no meio do nome -> "_" (mantem so o ponto da extensao nos ficheiros)
    $ext0 = ''
    if ($ficheiro) {
        $i = $s.LastIndexOf('.')
        if ($i -gt 0 -and ($s.Length - $i) -le 6 -and $s.Substring($i + 1) -match '^[A-Za-z0-9]+$') {
            $ext0 = $s.Substring($i); $s = $s.Substring(0, $i)
        }
    }
    $s = ($s -replace '[.,;]+', '_').Trim('_', ' ') + $ext0
    $s = $s.Trim().TrimEnd('.', ' ')
    if ($s -eq '') { $s = '_' }
    if ($reservados -contains $s.Split('.')[0].ToUpper()) { $s = "_$s" }
    if ($s.Length -gt $maxNome) {
        $ext = [IO.Path]::GetExtension($s)
        if ($ext.Length -gt 10) { $ext = '' }
        $s = $s.Substring(0, $maxNome - $ext.Length).TrimEnd('.', ' ') + $ext
    }
    return $s
}

New-Item -ItemType Directory -Force -Path $dest | Out-Null
$fs  = [IO.File]::OpenRead($zip.FullName)
# 850 = codificacao usada pelo Windows em portugues quando o zip nao marca UTF-8 (corrige acentos)
$arc = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Read, $false, [Text.Encoding]::GetEncoding(850))

$usados = @{}; $ok = 0; $falhas = @(); $alterados = @()
foreach ($e in $arc.Entries) {
    if ($e.FullName.EndsWith('/') -or $e.FullName.EndsWith('\')) { continue }
    $partes = @($e.FullName -split '[\\/]' | Where-Object { $_ -ne '' })
    $limpo  = @()
    for ($k = 0; $k -lt $partes.Count; $k++) { $limpo += Limpar $partes[$k] ($k -eq $partes.Count - 1) }
    $rel = $limpo -join '\'
    $base = $rel; $n = 1
    while ($usados.ContainsKey($rel.ToLower())) {
        $dir = [IO.Path]::GetDirectoryName($base)
        $f = [IO.Path]::GetFileNameWithoutExtension($base) + "~$n" + [IO.Path]::GetExtension($base)
        $rel = if ($dir) { "$dir\$f" } else { $f }
        $n++
    }
    $usados[$rel.ToLower()] = 1
    if ($rel -ne ($partes -join '\')) { $alterados += "$($e.FullName)  ->  $rel" }

    $alvo = Join-Path $dest $rel
    try {
        [IO.Directory]::CreateDirectory("\\?\" + [IO.Path]::GetDirectoryName($alvo)) | Out-Null
        [IO.Compression.ZipFileExtensions]::ExtractToFile($e, "\\?\$alvo", $true)
        $ok++
    } catch { $falhas += "$($e.FullName)  :  $($_.Exception.Message)" }
}
$arc.Dispose(); $fs.Dispose()

$log = Join-Path $dest "_relatorio_extracao.txt"
@("Extraidos: $ok", "Falhas: $($falhas.Count)", "", "NOMES ALTERADOS:") + $alterados + @("", "FALHAS:") + $falhas |
    Set-Content -Path $log -Encoding UTF8
Write-Host "Extraidos: $ok | Nomes alterados: $($alterados.Count) | Falhas: $($falhas.Count)" -ForegroundColor Green
Write-Host "Pasta: $dest   Relatorio: $log"
Start-Process explorer.exe $dest
