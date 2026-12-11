<#
.SYNOPSIS
    Instala o código de src/vba numa cópia de teste do .xlsm, roda RunAllTests
    e grava o resultado em tests/results/ultimo-<host>.log.

.DESCRIPTION
    Passos, na ordem:
      1. git pull --rebase na branch de testes (pule com -SemGit);
      2. abre a cópia de teste no Excel, com os eventos desligados (o
         Workbook_Open não roda);
      3. reinstala os .bas/.cls de src/vba que já existem no arquivo, importa os
         de tools/vba_modulos.txt que faltam e troca o código dos UserForms;
      4. gera as bases sintéticas de tests/fixtures (gen_*.py), se houver Python;
      5. salva o arquivo e roda RunAllTests, que grava o log e recebe a pasta
         tests/fixtures;
      6. fecha o Excel e faz commit e push só do log (pule com -SemEnviar) e,
         na primeira vez que aparecem, dos congelamentos gerados pelos testes
         (tests/fixtures/paridade_2026.csv, spec-015); um congelamento já
         versionado nunca é enviado de novo por aqui.

    Dois demonstrativos (spec-015): o arquivo de teste de 2026 e o de 2027 são
    arquivos diferentes. O host sai do nome do arquivo: com "2027" no nome, é
    DEMONSTRATIVO27 (log em tests/results/ultimo-demonstrativo27.log).

    Pré-requisito (uma vez, no Excel da máquina de teste):
      Arquivo > Opções > Central de Confiabilidade > Configurações da Central
      de Confiabilidade > Configurações de Macro > "Confiar no acesso ao modelo
      de objeto do projeto do VBA".

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File tools\run_vba_tests.ps1 -Arquivo "C:\Testes\Demonstrativo de Precificacao.xlsm"
    Primeira vez: o caminho fica guardado em tools\run_vba_tests.local.json.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File tools\run_vba_tests.ps1
    Próximas vezes (usa o último arquivo do host DEMONSTRATIVO).

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File tools\run_vba_tests.ps1 -Hospedeiro ENGINE
#>
[CmdletBinding()]
param(
    [string]$Arquivo,
    [ValidateSet('', 'DEMONSTRATIVO', 'DEMONSTRATIVO27', 'ENGINE', 'AMBOS')]
    [string]$Hospedeiro = '',
    [string]$Branch = 'testes',
    [switch]$SemGit,        # não faz pull nem commit/push
    [switch]$SemEnviar,     # faz pull, mas não faz commit/push do log
    [switch]$SemImportar,   # só roda os testes, sem reinstalar o código
    [switch]$NaoSalvar,     # não salva a cópia de teste depois de instalar
    [switch]$ManterAberto   # deixa o Excel aberto no fim (para os testes manuais)
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$Raiz        = Split-Path -Parent $PSScriptRoot
$ArqLocal    = Join-Path $PSScriptRoot 'run_vba_tests.local.json'
$ArqManifest = Join-Path $PSScriptRoot 'vba_modulos.txt'
$PastaLogs   = Join-Path $Raiz 'tests\results'
$Ansi        = [System.Text.Encoding]::GetEncoding(1252)
$Utf8SemBom  = New-Object System.Text.UTF8Encoding $false

$relatorio = New-Object System.Collections.Generic.List[string]
function Anotar([string]$texto) { $relatorio.Add($texto); Write-Host $texto }
function Parar([string]$texto) { Write-Host ''; Write-Host "ERRO: $texto" -ForegroundColor Red; exit 2 }

# Roda git na raiz do repositório. Com $ErrorActionPreference = 'Stop', o
# PowerShell 5.1 trata qualquer linha em stderr como erro; por isso o git roda
# com 'Continue' e o resultado é decidido pelo código de saída.
function RodarGit {
    $eap = $ErrorActionPreference; $ErrorActionPreference = 'Continue'
    $codificacao = [Console]::OutputEncoding
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8   # git escreve em UTF-8
    try { $saida = & git.exe -C $Raiz @args 2>&1; $codigo = $LASTEXITCODE }
    finally { $ErrorActionPreference = $eap; [Console]::OutputEncoding = $codificacao }
    $script:GitCodigo = $codigo
    return ($saida | ForEach-Object { "$_" })
}
function GitOuParar {
    $saida = RodarGit @args
    if ($script:GitCodigo -ne 0) { Parar ("git $($args -join ' ') terminou com código $($script:GitCodigo):`n" + ($saida -join "`n")) }
    return $saida
}

function HostDoNome([string]$nome) {
    $n = $nome.ToLowerInvariant()
    if ($n.Contains('coreengine')) { return 'ENGINE' }
    # o demonstrativo de 2027 (spec-015) tem "2027" no nome do arquivo
    if ($n.Contains('demonstrativo') -and $n.Contains('2027')) { return 'DEMONSTRATIVO27' }
    if ($n.Contains('demonstrativo')) { return 'DEMONSTRATIVO' }
    return 'AMBOS'
}

# Um item de vba_modulos.txt vale para o host atual? Os itens DEMONSTRATIVO valem para os
# dois demonstrativos; DEMONSTRATIVO26 só para o de 2026 e DEMONSTRATIVO27 só para o de 2027.
function ItemDoHost([string]$itemHost, [string]$hostAtual) {
    if ($hostAtual -eq 'AMBOS' -or $itemHost -eq 'AMBOS' -or $itemHost -eq $hostAtual) { return $true }
    if ($itemHost -eq 'DEMONSTRATIVO' -and $hostAtual -eq 'DEMONSTRATIVO27') { return $true }
    if ($itemHost -eq 'DEMONSTRATIVO26' -and $hostAtual -eq 'DEMONSTRATIVO') { return $true }
    return $false
}

# ------------------------------------------------------------------------------
# 1. Arquivo de teste e host
# ------------------------------------------------------------------------------
$local = @{}
if (Test-Path $ArqLocal) {
    $json = Get-Content -Raw -Encoding UTF8 $ArqLocal | ConvertFrom-Json
    foreach ($p in $json.PSObject.Properties) { $local[$p.Name] = $p.Value }
}

if ($Arquivo) {
    $Arquivo = (Resolve-Path -LiteralPath $Arquivo).Path
    if (-not $Hospedeiro) { $Hospedeiro = HostDoNome (Split-Path -Leaf $Arquivo) }
} else {
    if (-not $Hospedeiro) { $Hospedeiro = 'DEMONSTRATIVO' }
    if ($local.ContainsKey("arquivo_$Hospedeiro")) { $Arquivo = $local["arquivo_$Hospedeiro"] }
    if (-not $Arquivo) {
        Parar ("Informe a cópia de teste na primeira vez, por exemplo:`n" +
               "  powershell -ExecutionPolicy Bypass -File tools\run_vba_tests.ps1 -Arquivo `"C:\Testes\Demonstrativo de Precificacao.xlsm`"")
    }
}
if (-not (Test-Path -LiteralPath $Arquivo)) { Parar "Arquivo não encontrado: $Arquivo" }
if ($Arquivo -like "$Raiz*") {
    Parar "A cópia de teste não pode ficar dentro do repositório ($Raiz). Use outra pasta."
}
$local["arquivo_$Hospedeiro"] = $Arquivo

try {
    $fs = [System.IO.File]::Open($Arquivo, 'Open', 'ReadWrite', 'None'); $fs.Close()
} catch {
    Parar "O arquivo está aberto (no Excel ou em outro programa). Feche-o e rode de novo: $Arquivo"
}

$nomeHost = $Hospedeiro.ToLowerInvariant()
$ArqLog   = Join-Path $PastaLogs "ultimo-$nomeHost.log"
$LogVba   = Join-Path $env:TEMP "nc_run_vba_tests_$nomeHost.log"

Anotar ('#' * 58)
Anotar "run_vba_tests.ps1 | host: $Hospedeiro | $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
Anotar "Arquivo: $(Split-Path -Leaf $Arquivo)"

# ------------------------------------------------------------------------------
# 2. Git: atualizar a branch
# ------------------------------------------------------------------------------
if (-not $SemGit) {
    $atual = (GitOuParar rev-parse --abbrev-ref HEAD | Select-Object -First 1).Trim()
    if ($atual -ne $Branch) { Parar "O repositório está na branch '$atual'. Rode 'git checkout $Branch' antes (ou use -SemGit)." }
    # --rebase: um log de execução anterior que não chegou a ser enviado é
    # reaplicado por cima do que veio do remoto (só ele mexe em tests/results).
    Write-Host "git pull --rebase ($Branch)..."
    $null = GitOuParar pull --rebase --quiet
}
$commit = (GitOuParar log -1 --format='%h %s' | Select-Object -First 1).Trim()
Anotar "Commit: $commit"
Anotar ('#' * 58)

# ------------------------------------------------------------------------------
# 3. Fontes: nome do componente de cada arquivo
# ------------------------------------------------------------------------------
function NomeDoComponente([System.IO.FileInfo]$f) {
    $linhas = [System.IO.File]::ReadAllLines($f.FullName, $Ansi) | Select-Object -First 15
    if ($f.Extension -eq '.vb') {
        foreach ($l in $linhas) { if ($l -match "^'\s*UserForm:\s*(\w+)") { return $Matches[1] } }
        return $null
    }
    foreach ($l in $linhas) { if ($l -match '^Attribute VB_Name = "([^"]+)"') { return $Matches[1] } }
    return $null
}

$fontes = @{}   # nome -> FileInfo
$manuais = New-Object System.Collections.Generic.List[string]
foreach ($f in Get-ChildItem -LiteralPath (Join-Path $Raiz 'src\vba') -Recurse -File -Include *.bas, *.cls, *.vb) {
    $rel = $f.FullName.Substring($Raiz.Length + 1).Replace('\', '/')
    if ($f.Extension -eq '.vb' -and $f.Name -notlike 'frm_*') { $manuais.Add($rel); continue }
    $nome = NomeDoComponente $f
    if (-not $nome) { Anotar "[AVISO] sem nome de componente no cabeçalho: $rel"; continue }
    if ($fontes.ContainsKey($nome)) { Parar "Dois arquivos com o mesmo componente '$nome': $rel e $($fontes[$nome].FullName)" }
    if ($nome.Length -gt 31) { Parar "O nome '$nome' tem $($nome.Length) caracteres; o VBA aceita no máximo 31 ($rel)." }
    $fontes[$nome] = $f
}

$obrigatorios = @{}   # nome -> caminho relativo
foreach ($l in [System.IO.File]::ReadAllLines($ArqManifest, $Ansi)) {
    $l = $l.Trim()
    if (-not $l -or $l.StartsWith('#')) { continue }
    $partes = $l.Split('|')
    $h = $partes[0].Trim().ToUpperInvariant(); $rel = $partes[1].Trim()
    if (-not (ItemDoHost $h $Hospedeiro)) { continue }
    $caminho = Join-Path $Raiz ($rel.Replace('/', '\'))
    if (-not (Test-Path -LiteralPath $caminho)) { Anotar "[AVISO] vba_modulos.txt cita um arquivo que não existe: $rel"; continue }
    $nome = NomeDoComponente (Get-Item -LiteralPath $caminho)
    if ($nome) { $obrigatorios[$nome] = $rel }
}

# ------------------------------------------------------------------------------
# 3b. Bases sintéticas (tests/fixtures/gen_*.py). Os .xlsx não vão para o git.
# ------------------------------------------------------------------------------
$PastaFixtures = Join-Path $Raiz 'tests\fixtures'
$python = $null
foreach ($nomePy in @('py', 'python', 'python3')) {
    $cmd = Get-Command $nomePy -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    # o python.exe de WindowsApps é só um atalho para a Microsoft Store
    if ($cmd -and $cmd.Source -notlike '*\WindowsApps\*') { $python = $cmd.Source; break }
}
Anotar ''
if ($python) {
    foreach ($g in Get-ChildItem -LiteralPath $PastaFixtures -Filter 'gen_*.py' -File) {
        $eap = $ErrorActionPreference; $ErrorActionPreference = 'Continue'
        try { $null = & $python $g.FullName 2>&1; $codigoPy = $LASTEXITCODE }
        finally { $ErrorActionPreference = $eap }
        if ($codigoPy -eq 0) { Anotar "  fixture: $($g.Name) ok" }
        else { Anotar "[AVISO] fixture: $($g.Name) terminou com código $codigoPy" }
    }
} else {
    Anotar '[AVISO] Python não encontrado: as bases de tests\fixtures não foram geradas; os testes que dependem delas aparecem como [SKIP].'
}

# ------------------------------------------------------------------------------
# 4. Excel
# ------------------------------------------------------------------------------
$xl = $null; $wb = $null
$erroRun = $null; $localCompilacao = $null
try {
    Write-Host 'Abrindo o Excel...'
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $true
    $xl.DisplayAlerts = $false
    $xl.EnableEvents = $false
    $wb = $xl.Workbooks.Open($Arquivo)
    $xl.EnableEvents = $true

    try {
        $proj = $wb.VBProject
        $null = $proj.VBComponents.Count
    } catch {
        Parar ("O Excel não deixou o script acessar o projeto VBA. Ative, no Excel desta máquina:`n" +
               "  Arquivo > Opções > Central de Confiabilidade > Configurações da Central de Confiabilidade >`n" +
               "  Configurações de Macro > 'Confiar no acesso ao modelo de objeto do projeto do VBA'.`n" +
               "Se o projeto VBA tiver senha, desbloqueie-o antes.")
    }

    # --------------------------------------------------------------------------
    # 4a. Instalação
    # --------------------------------------------------------------------------
    if (-not $SemImportar) {
        Anotar ''
        Anotar 'INSTALAÇÃO'
        $existentes = @{}
        foreach ($c in $proj.VBComponents) { $existentes[$c.Name] = $c }
        $nReinst = 0; $nNovos = 0; $k = 0

        # No arquivo de 2027 não pode haver o motor de 2026: a porta pública tem os mesmos
        # nomes (Pricing_RecalcularTabela etc.) e o VBA acusaria nome ambíguo.
        if ($Hospedeiro -eq 'DEMONSTRATIVO27') {
            foreach ($nomeAntigo in @('mod_Multidirectional_Engine', 'tst_Pricing2026_ParityTests')) {
                if ($existentes.ContainsKey($nomeAntigo)) {
                    $proj.VBComponents.Remove($existentes[$nomeAntigo])
                    $existentes.Remove($nomeAntigo)
                    Anotar "  removido do arquivo de 2027: $nomeAntigo (motor de 2026)"
                }
            }
        }

        foreach ($nome in ($fontes.Keys | Sort-Object)) {
            $f = $fontes[$nome]
            $rel = $f.FullName.Substring($Raiz.Length + 1).Replace('\', '/')
            $existe = $existentes.ContainsKey($nome)
            if (-not $existe -and -not $obrigatorios.ContainsKey($nome)) { continue }

            if ($f.Extension -eq '.vb') {
                if ($existe) {
                    $comp = $existentes[$nome]
                    if ($comp.Type -ne 3) { Anotar "[AVISO] '$nome' existe mas não é UserForm; não mexi: $rel"; continue }
                } else {
                    $comp = $proj.VBComponents.Add(3)
                    $comp.Name = $nome
                }
                $cm = $comp.CodeModule
                if ($cm.CountOfLines -gt 0) { $cm.DeleteLines(1, $cm.CountOfLines) }
                $cm.AddFromString([System.IO.File]::ReadAllText($f.FullName, $Ansi))
            } else {
                if ($existe) {
                    $comp = $existentes[$nome]
                    if ($comp.Type -ne 1 -and $comp.Type -ne 2) { Anotar "[AVISO] '$nome' existe com outro tipo ($($comp.Type)); não mexi: $rel"; continue }
                    $k++; $comp.Name = "zzAntigo_$k"     # libera o nome mesmo que a remoção atrase
                    $proj.VBComponents.Remove($comp)
                }
                $novo = $proj.VBComponents.Import($f.FullName)
                if ($novo.Name -ne $nome) { Anotar "[AVISO] importado como '$($novo.Name)' em vez de '$nome': $rel" }
            }
            if ($existe) { $nReinst++ } else { $nNovos++; Anotar "  novo: $nome ($rel)" }
        }
        Anotar "  $nReinst reinstalado(s), $nNovos novo(s)."

        # Módulos com nome padrão (Módulo1, Module1...) que são cópias de um
        # arquivo de src: sobram quando a importação não conseguiu dar o nome
        # (por exemplo, nome com mais de 31 caracteres). Duplicam as rotinas
        # públicas e impedem a compilação, então são removidos.
        # (copia a coleção antes: @() não enumera a coleção COM, e remover
        # durante a enumeração pula itens)
        $componentes = New-Object System.Collections.Generic.List[object]
        foreach ($c in $proj.VBComponents) { $componentes.Add($c) }
        foreach ($c in $componentes) {
            if ($c.Type -ne 1 -or $c.Name -notmatch '^(M.dulo|Module)\d+$') { continue }
            $cm = $c.CodeModule
            $n = [Math]::Min(5, $cm.CountOfLines)
            if ($n -lt 1) { continue }
            $topo = $cm.Lines(1, $n)
            if ($topo -match "(?m)^'\s*M.dulo[^:\r\n]*:\s*(\w+)") {
                $origem = $Matches[1]
                if ($fontes.ContainsKey($origem) -or $origem.Length -gt 31) {
                    $nomeVelho = $c.Name
                    $proj.VBComponents.Remove($c)
                    Anotar "[AVISO] removido '$nomeVelho', cópia antiga de '$origem'."
                    continue
                }
            }
            Anotar "[AVISO] '$($c.Name)' tem nome padrão e não foi reconhecido como cópia de src; confira no Editor VBA (rotinas com o mesmo nome impedem a macro de rodar)."
        }

        # cópias velhas como mod_X1, que o Editor VBA cria em importações manuais
        foreach ($c in $proj.VBComponents) {
            if ($c.Name -match '^(.+?)\d+$' -and $fontes.ContainsKey($Matches[1]) -and -not $fontes.ContainsKey($c.Name)) {
                Anotar "[AVISO] '$($c.Name)' parece cópia antiga de '$($Matches[1])'. Remova-a no Editor VBA."
            }
        }

        # sheet_*.vb e workbook_*.vb: instalação manual
        $ultimo = $null
        if ($local.ContainsKey("commit_$Hospedeiro")) { $ultimo = $local["commit_$Hospedeiro"] }
        foreach ($rel in $manuais) {
            $situacao = 'confira se está instalado'
            if ($ultimo) {
                $dif = RodarGit diff --name-only $ultimo HEAD -- $rel
                if ($script:GitCodigo -eq 0) {
                    if ($dif) { $situacao = 'MUDOU desde a última execução: cole à mão' } else { $situacao = 'sem mudança' }
                }
            }
            Anotar "  manual: $rel ($situacao)"
        }

        if (-not $NaoSalvar) { $wb.Save() }
    }

    # --------------------------------------------------------------------------
    # 4b. Testes
    # --------------------------------------------------------------------------
    if (Test-Path -LiteralPath $LogVba) { Remove-Item -LiteralPath $LogVba -Force }
    Anotar ''
    Write-Host 'Rodando RunAllTests (se aparecer uma janela de erro de compilação, clique OK)...'
    $macro = "'" + $wb.Name.Replace("'", "''") + "'!RunAllTests"
    try {
        $null = $xl.Run($macro, $Hospedeiro, $LogVba, $PastaFixtures)
    } catch {
        $e = $_.Exception
        while ($e.InnerException) { $e = $e.InnerException }
        $erroRun = $e.Message
        try {
            $pane = $proj.VBE.ActiveCodePane
            if ($pane) {
                $l1 = 0; $c1 = 0; $l2 = 0; $c2 = 0
                $pane.GetSelection([ref]$l1, [ref]$c1, [ref]$l2, [ref]$c2)
                $localCompilacao = "$($pane.CodeModule.Parent.Name), linha $l1`: $($pane.CodeModule.Lines($l1, 1).Trim())"
            }
        } catch { }
    }
} finally {
    if ($wb) {
        if ($ManterAberto) { $xl.EnableEvents = $true; $xl.UserControl = $true } else { try { $wb.Close($false) } catch { } }
    }
    if ($xl -and -not $ManterAberto) { try { $xl.Quit() } catch { } }
    foreach ($o in @($wb, $xl)) {
        if ($o) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($o) }
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

# ------------------------------------------------------------------------------
# 5. Log final (UTF-8): relatório do script + saída do RunAllTests
# ------------------------------------------------------------------------------
$saidaVba = ''
if (Test-Path -LiteralPath $LogVba) { $saidaVba = [System.IO.File]::ReadAllText($LogVba, $Ansi) }
$completo = $saidaVba.Contains('RESUMO RunAllTests')

$fim = New-Object System.Collections.Generic.List[string]
if ($erroRun) {
    if ($completo) {
        $fim.Add("RunAllTests terminou com erro (esperado quando há falha ou ausência): $erroRun")
    } else {
        $fim.Add("RunAllTests NÃO terminou: $erroRun")
        if ($localCompilacao) { $fim.Add("Cursor do Editor VBA (provável ponto do erro de compilação): $localCompilacao") }
    }
} elseif (-not $completo) {
    $fim.Add('RunAllTests não gravou o resumo. O tst_RunAll instalado é anterior ao log em arquivo?')
}

$texto = ($relatorio -join "`r`n") + "`r`n" + $saidaVba
if ($fim.Count) { $texto += "`r`n" + ($fim -join "`r`n") + "`r`n" }
if (-not (Test-Path $PastaLogs)) { $null = New-Item -ItemType Directory -Path $PastaLogs }
[System.IO.File]::WriteAllText($ArqLog, $texto, $Utf8SemBom)

$resumo = ([regex]::Match($saidaVba, 'OK: \d+ \| Falhas: \d+ \| Ausentes: \d+')).Value
Write-Host ''
foreach ($l in ($saidaVba -split "`r?`n")) {
    if ($l -match '\[FAIL\]|\[PERF\]|^ (FALHA|AUSENTE) ') { Write-Host $l -ForegroundColor Yellow }
}
foreach ($l in $fim) { Write-Host $l -ForegroundColor Red }
if ($resumo) { Write-Host "Resumo: $resumo" -ForegroundColor Cyan }
Write-Host "Log: $ArqLog"

$local["commit_$Hospedeiro"] = (GitOuParar rev-parse HEAD | Select-Object -First 1).Trim()
[System.IO.File]::WriteAllText($ArqLocal, ($local | ConvertTo-Json), $Utf8SemBom)

# ------------------------------------------------------------------------------
# 6. Git: enviar o log e, só na primeira vez, os congelamentos novos
# ------------------------------------------------------------------------------
if (-not $SemGit -and -not $SemEnviar) {
    $relLog = "tests/results/ultimo-$nomeHost.log"
    # Congelamentos gravados pelos testes (spec-015, Critério 14). Entram no
    # commit só enquanto ainda não estão no git; depois disso, o teste compara
    # com eles e nunca os reescreve.
    $novos = @()
    foreach ($rel in @('tests/fixtures/paridade_2026.csv')) {
        if (Test-Path -LiteralPath (Join-Path $Raiz $rel)) {
            $null = RodarGit ls-files --error-unmatch -- $rel
            if ($script:GitCodigo -ne 0) { $novos += $rel; Anotar "Congelamento novo para versionar: $rel" }
        }
    }
    $caminhos = @($relLog) + $novos
    $null = GitOuParar add -- @caminhos
    $null = RodarGit diff --cached --quiet -- @caminhos
    if ($script:GitCodigo -ne 0) {
        if (-not $resumo) { $resumo = 'sem resumo' }
        $mensagem = "Resultado dos testes ($Hospedeiro): $resumo"
        if ($novos.Count -gt 0) { $mensagem += ' + congelamento ' + ($novos -join ', ') }
        $null = GitOuParar commit --quiet -m $mensagem -- @caminhos
        Write-Host "git push ($Branch)..."
        $null = GitOuParar pull --rebase --quiet    # caso o remoto tenha andado durante os testes
        $null = GitOuParar push --quiet
        Write-Host 'Log enviado.' -ForegroundColor Green
    } else {
        Write-Host 'Log igual ao anterior; nada a enviar.'
    }
}

if ($completo -and -not $erroRun) { exit 0 } else { exit 1 }
