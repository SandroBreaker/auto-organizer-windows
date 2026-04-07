[CmdletBinding()]
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string]$TargetRoot
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$ProjectRoot  = Split-Path -Parent $MyInvocation.MyCommand.Path
$EnginePath   = Join-Path $ProjectRoot 'engine.ps1'
$RunRoot      = Join-Path $ProjectRoot '_shared\runs'
$RulesPath    = Join-Path $ProjectRoot 'rules.json'
$MapperPath   = Join-Path $ProjectRoot 'project-mapper.ps1'

# ─── sanitize TargetRoot ──────────────────────────────────────────────────────
# Normaliza o valor recebido antes de qualquer chamada a GetFullPath.
# Necessário porque o Explorer pode entregar o caminho com aspas, caracteres de
# controle invisíveis ou sem barra final (ex.: "D:" em vez de "D:\").

function Invoke-SanitizeTargetRoot {
    param([Parameter(Mandatory = $true)][string]$RawValue)

    $original  = $RawValue
    $sanitized = $RawValue

    # 1. remover caracteres de controle invisíveis (0x00-0x1F, 0x7F, U+200B, U+FEFF)
    $sanitized = [System.Text.RegularExpressions.Regex]::Replace(
        $sanitized,
        '[\x00-\x1F\x7F\u200B\uFEFF]',
        ''
    )

    # 2. Trim de espaços residuais
    $sanitized = $sanitized.Trim()

    # 3. remover aspas (simples ou duplas) de qualquer extremidade, independente
    #    de serem simetricas — o Explorer pode entregar "D:\ ou D:\" sem o par
    $prev = ''
    while ($prev -ne $sanitized) {
        $prev      = $sanitized
        $sanitized = $sanitized.Trim('"', "'")
        $sanitized = $sanitized.Trim()
    }

    # 4. converter "X:" (sem barra) para "X:\" para evitar comportamento de
    #    diretório atual da unidade em GetFullPath
    if ($sanitized -match '^[A-Za-z]:$') {
        $sanitized = $sanitized + '\'
    }

    # 5. falha explícita se ficou vazio após sanitização
    if ([string]::IsNullOrWhiteSpace($sanitized)) {
        throw "[ERRO] TargetRoot ficou vazio apos sanitizacao. Valor original: '$original'"
    }

    Write-Host ("[DEBUG] TargetRoot bruto='{0}' -> sanitizado='{1}'" -f $original, $sanitized) -ForegroundColor DarkGray

    return $sanitized
}

$TargetRoot = Invoke-SanitizeTargetRoot -RawValue $TargetRoot

# ─── validate ─────────────────────────────────────────────────────────────────

if (-not (Test-Path -LiteralPath $ProjectRoot -PathType Container)) {
    Write-Host "[ERRO] ProjectRoot nao encontrado: $ProjectRoot" -ForegroundColor Red
    Read-Host 'Pressione Enter para fechar'
    exit 1
}

if (-not (Test-Path -LiteralPath $EnginePath -PathType Leaf)) {
    Write-Host "[ERRO] engine.ps1 nao encontrado: $EnginePath" -ForegroundColor Red
    Read-Host 'Pressione Enter para fechar'
    exit 1
}

if ([string]::IsNullOrWhiteSpace($TargetRoot)) {
    Write-Host '[ERRO] TargetRoot nao informado.' -ForegroundColor Red
    Read-Host 'Pressione Enter para fechar'
    exit 1
}

$ResolvedTarget = [System.IO.Path]::GetFullPath($TargetRoot)
if (-not (Test-Path -LiteralPath $ResolvedTarget -PathType Container)) {
    Write-Host "[ERRO] Pasta alvo nao encontrada: $ResolvedTarget" -ForegroundColor Red
    Read-Host 'Pressione Enter para fechar'
    exit 1
}

# ─── header ───────────────────────────────────────────────────────────────────

$sep = ('=' * 56)
Clear-Host
Write-Host $sep -ForegroundColor DarkCyan
Write-Host '  AUTO ORGANIZER WINDOWS' -ForegroundColor White
Write-Host $sep -ForegroundColor DarkCyan
Write-Host ('  Pasta alvo: {0}' -f $ResolvedTarget) -ForegroundColor Cyan
Write-Host ''

# ─── menu ─────────────────────────────────────────────────────────────────────

Write-Host '  Selecione o modo de operacao:' -ForegroundColor Gray
Write-Host ''
Write-Host '    [1]  Preview          -- lista o que sera movido (nao move)' -ForegroundColor Cyan
Write-Host '    [2]  Execute          -- executa a organizacao' -ForegroundColor Green
Write-Host '    [3]  RollbackPlan     -- gera plano de desfazer a ultima execucao' -ForegroundColor Yellow
Write-Host '    [4]  RollbackExecute  -- executa o rollback' -ForegroundColor Yellow
Write-Host '    [5]  Mapear pasta     -- gera _STRUCTURE_.md antes de organizar' -ForegroundColor Magenta
Write-Host '    [0]  Cancelar' -ForegroundColor DarkGray
Write-Host ''

$choice = ''
while ($choice -notin @('0','1','2','3','4','5')) {
    $choice = (Read-Host '  Opcao').Trim()
}

if ($choice -eq '0') {
    Write-Host ''
    Write-Host '  Operacao cancelada.' -ForegroundColor DarkGray
    Start-Sleep -Seconds 1
    exit 0
}

# ─── [5] mapper ───────────────────────────────────────────────────────────────

if ($choice -eq '5') {
    Write-Host ''
    Write-Host $sep -ForegroundColor DarkCyan
    Write-Host '  Iniciando: Project Mapper' -ForegroundColor Magenta
    Write-Host $sep -ForegroundColor DarkCyan
    Write-Host ''

    if (-not (Test-Path -LiteralPath $MapperPath -PathType Leaf)) {
        Write-Host "  [ERRO] project-mapper.ps1 nao encontrado em: $MapperPath" -ForegroundColor Red
    }
    else {
        & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $MapperPath -Path $ResolvedTarget
    }

    Write-Host ''
    Read-Host 'Pressione Enter para fechar'
    exit 0
}

$modeMap = @{
    '1' = 'Preview'
    '2' = 'Execute'
    '3' = 'RollbackPlan'
    '4' = 'RollbackExecute'
}
$selectedMode = $modeMap[$choice]

# ─── confirm rollback ────────────────────────────────────────────────────────

if ($selectedMode -eq 'RollbackExecute') {
    Write-Host ''
    Write-Host '  ATENCAO: RollbackExecute vai restaurar arquivos para a posicao anterior.' -ForegroundColor Yellow
    $confirm = (Read-Host '  Confirmar? [s/N]').Trim().ToLowerInvariant()
    if ($confirm -ne 's') {
        Write-Host ''
        Write-Host '  Operacao cancelada.' -ForegroundColor DarkGray
        Start-Sleep -Seconds 1
        exit 0
    }
}

# ─── dashboard helper ─────────────────────────────────────────────────────────

function Invoke-OpenDashboard {
    $dashboardPs1  = Join-Path $ProjectRoot 'dashboard.ps1'
    $dashboardHtml = Join-Path $ProjectRoot '_shared\dashboard.html'

    Write-Host ''
    Write-Host $sep -ForegroundColor DarkCyan
    Write-Host '  Abrir relatorio no browser agora? [s/N]' -ForegroundColor White
    $ans = (Read-Host '  Opcao').Trim().ToLowerInvariant()

    if ($ans -eq 's') {
        if (Test-Path -LiteralPath $dashboardPs1) {
            Write-Host '  Gerando dashboard...' -ForegroundColor DarkGray
            & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $dashboardPs1 -RunRoot $RunRoot
        }
        elseif (Test-Path -LiteralPath $dashboardHtml) {
            Start-Process $dashboardHtml
        }
        else {
            Write-Host '  dashboard.ps1 nao encontrado. Gere o relatorio manualmente via dashboard.cmd.' -ForegroundColor Yellow
        }
    }
}

# ─── run engine ───────────────────────────────────────────────────────────────

Write-Host ''
Write-Host $sep -ForegroundColor DarkCyan
Write-Host ("  Iniciando: {0}" -f $selectedMode) -ForegroundColor White
Write-Host $sep -ForegroundColor DarkCyan
Write-Host '  Aguarde...' -ForegroundColor DarkGray
Write-Host ''

$engineArgs = @(
    '-NoProfile',
    '-ExecutionPolicy', 'Bypass',
    '-File', $EnginePath,
    '-Mode', $selectedMode,
    '-TargetRoot', $ResolvedTarget,
    '-RulesPath', $RulesPath,
    '-RunRoot', $RunRoot
)

& powershell.exe @engineArgs
$engineExitCode = $LASTEXITCODE

# ─── post-execute: offer dashboard ───────────────────────────────────────────

if ($selectedMode -in @('Execute','RollbackExecute') -and $engineExitCode -eq 0) {
    Invoke-OpenDashboard
}

# ─── post-preview: open execute dashboard ─────────────────────────────────────

if ($selectedMode -eq 'Preview' -and $engineExitCode -eq 0) {
    Write-Host ''
    Write-Host $sep -ForegroundColor DarkCyan
    Write-Host '  Preview concluido.' -ForegroundColor Cyan
    Write-Host '  Abrindo dashboard de confirmação do Execute...' -ForegroundColor White
    Write-Host ''

    $executeArgs = @(
        '-NoProfile',
        '-ExecutionPolicy', 'Bypass',
        '-File', $EnginePath,
        '-Mode', 'Execute',
        '-TargetRoot', $ResolvedTarget,
        '-RulesPath', $RulesPath,
        '-RunRoot', $RunRoot
    )

    & powershell.exe @executeArgs
    $executeExitCode = $LASTEXITCODE

    if ($executeExitCode -eq 0) {
        Invoke-OpenDashboard
    }
    else {
        Write-Host ''
        Write-Host '  Execute abortado ou cancelado no dashboard.' -ForegroundColor DarkGray
    }
}

Write-Host ''
Read-Host 'Pressione Enter para fechar'