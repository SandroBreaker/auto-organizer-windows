# =================================================================
# PROJECT MAPPER - ULTIMATE EDITION (HIGH-PERFORMANCE & SAFE)
# =================================================================

<#
.SYNOPSIS
    Mapeia a estrutura de um projeto com modo interativo: selecione o modo
    de mapeamento e as pastas a ignorar via menu no terminal.
#>
[CmdletBinding()]
param(
    [string]$Path = "",
    [string[]]$Exclude = @(),
    [int]$MaxDepth = 15
)

# ── Encoding ──────────────────────────────────────────────────────
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

# ── Resolve caminho ───────────────────────────────────────────────
$Path = $Path.Trim("`"'")
if ([string]::IsNullOrWhiteSpace($Path) -or $Path -eq ".") {
    $Path = (Get-Location).Path
}
$ResolvedPath = (Resolve-Path -LiteralPath $Path -ErrorAction Stop).ProviderPath
Set-Location $ResolvedPath

$ProjectName = Split-Path -Path $ResolvedPath -Leaf
if ([string]::IsNullOrWhiteSpace($ProjectName)) { $ProjectName = "Root_Drive" }
$SafeProjectName = $ProjectName -replace '[\\/:\*\?"<>\|]', '_'

# ── Helpers de UI ─────────────────────────────────────────────────
function Write-Header {
    param([string]$Title)
    Clear-Host
    Write-Host "==================================================" -ForegroundColor Cyan
    Write-Host "   PROJECT MAPPER — $Title" -ForegroundColor Cyan
    Write-Host "==================================================" -ForegroundColor Cyan
    Write-Host ""
}

function Write-Divider { Write-Host "--------------------------------------------------" -ForegroundColor DarkGray }

# ── MENU 1: Modo de mapeamento ────────────────────────────────────
Write-Header "MODO DE MAPEAMENTO"
Write-Host "  Projeto : $ProjectName" -ForegroundColor Yellow
Write-Host "  Pasta   : $ResolvedPath" -ForegroundColor DarkGray
Write-Host ""
Write-Host "  Selecione o modo:" -ForegroundColor White
Write-Host ""
Write-Host "  [1]  Só pastas           — estrutura de diretórios" -ForegroundColor Cyan
Write-Host "  [2]  Pastas + arquivos   — árvore completa" -ForegroundColor Cyan
Write-Host "  [3]  Só arquivos         — lista plana de todos os arquivos" -ForegroundColor Cyan
Write-Host "  [4]  Completo + metadados — árvore com tamanho e data" -ForegroundColor Cyan
Write-Host ""

$ModeChoice = ""
while ($ModeChoice -notin @("1","2","3","4")) {
    Write-Host "  > " -NoNewline -ForegroundColor Yellow
    $ModeChoice = (Read-Host).Trim()
    if ($ModeChoice -notin @("1","2","3","4")) {
        Write-Host "  Opção inválida. Digite 1, 2, 3 ou 4." -ForegroundColor Red
    }
}

$ModeLabel = switch ($ModeChoice) {
    "1" { "Só Pastas" }
    "2" { "Pastas + Arquivos" }
    "3" { "Só Arquivos (Flat)" }
    "4" { "Completo + Metadados" }
}

# ── MENU 2: Checklist de exclusão ─────────────────────────────────
$DefaultIgnores = @("node_modules",".git","dist","build",".next",".cache",
                    "venv",".venv",".idea",".vs","coverage","__pycache__")

# Descobre pastas de primeiro nível para o checklist
$TopLevelDirs = Get-ChildItem -LiteralPath $ResolvedPath -Directory -Force -ErrorAction SilentlyContinue |
                Sort-Object Name

Write-Header "PASTAS A IGNORAR"
Write-Host "  Modo selecionado : $ModeLabel" -ForegroundColor Yellow
Write-Host ""
Write-Host "  Pastas padrão sempre ignoradas:" -ForegroundColor DarkGray
Write-Host "  $($DefaultIgnores -join ', ')" -ForegroundColor DarkGray
Write-Host ""

if ($TopLevelDirs.Count -eq 0) {
    Write-Host "  (Nenhuma subpasta encontrada na raiz do projeto)" -ForegroundColor DarkGray
    $ExtraIgnored = @()
} else {
    # Estado inicial: pré-marca as que já estão nos defaults
    $Checked = @{}
    foreach ($d in $TopLevelDirs) {
        $Checked[$d.Name] = $DefaultIgnores -contains $d.Name
    }

    $Selected  = 0
    $DirNames  = @($TopLevelDirs.Name)
    $ColWidth  = ($DirNames | Measure-Object -Property Length -Maximum).Maximum + 8
    if ($ColWidth -lt 36) { $ColWidth = 36 }

    # ── Legenda de teclas ────────────────────────────────────────
    $Legend = "  ↑↓ Navegar   ESPAÇO Marcar/Desmarcar   A Todos   N Nenhum   ENTER Confirmar"

    function Render-Checklist {
        param([string[]]$Names, [hashtable]$State, [int]$Cursor, [int]$StartRow, [int]$Width)

        [Console]::SetCursorPosition(0, $StartRow)

        # Linha do cabeçalho da caixa
        $border = "  +" + ("─" * ($Width - 4)) + "+"
        Write-Host $border -ForegroundColor DarkCyan

        for ($i = 0; $i -lt $Names.Count; $i++) {
            $name  = $Names[$i]
            $isOn  = $State[$name]
            $isCur = ($i -eq $Cursor)

            $mark     = if ($isOn)  { " ✔ " } else { "   " }
            $arrow    = if ($isCur) { "►" }   else { " " }
            $label    = "$arrow $mark $name"
            $padded   = $label.PadRight($Width - 6)

            if ($isCur -and $isOn) {
                Write-Host "  │" -NoNewline -ForegroundColor DarkCyan
                Write-Host " $padded " -NoNewline -ForegroundColor Black -BackgroundColor Cyan
                Write-Host "│" -ForegroundColor DarkCyan
            } elseif ($isCur) {
                Write-Host "  │" -NoNewline -ForegroundColor DarkCyan
                Write-Host " $padded " -NoNewline -ForegroundColor Yellow
                Write-Host "│" -ForegroundColor DarkCyan
            } elseif ($isOn) {
                Write-Host "  │" -NoNewline -ForegroundColor DarkCyan
                Write-Host " $padded " -NoNewline -ForegroundColor Cyan
                Write-Host "│" -ForegroundColor DarkCyan
            } else {
                Write-Host "  │" -NoNewline -ForegroundColor DarkCyan
                Write-Host " $padded " -NoNewline -ForegroundColor DarkGray
                Write-Host "│" -ForegroundColor DarkCyan
            }
        }

        # Linha de rodapé da caixa + contagem
        $markedCount = ($Names | Where-Object { $State[$_] }).Count
        $footer = " $markedCount de $($Names.Count) marcadas "
        $footerPad = $footer.PadLeft($Width - 4).PadRight($Width - 4)
        Write-Host "  +" -NoNewline -ForegroundColor DarkCyan
        Write-Host $footerPad -NoNewline -ForegroundColor DarkGray
        Write-Host "+" -ForegroundColor DarkCyan
    }

    # Reserva as linhas da caixa (header + items + footer) + legenda + 1 blank
    $BoxHeight = $DirNames.Count + 2  # +2 = borda top + borda bottom
    for ($r = 0; $r -lt ($BoxHeight + 2); $r++) { Write-Host "" }
    $StartLine = [Console]::CursorTop - $BoxHeight - 2

    # Render inicial
    [Console]::CursorVisible = $false
    Render-Checklist -Names $DirNames -State $Checked -Cursor $Selected -StartRow $StartLine -Width $ColWidth

    # Linha da legenda (abaixo da caixa)
    [Console]::SetCursorPosition(0, $StartLine + $BoxHeight)
    Write-Host ""
    Write-Host $Legend -ForegroundColor DarkGray

    $Done = $false
    while (-not $Done) {
        $key = [Console]::ReadKey($true)
        switch ($key.Key) {
            "UpArrow"   { if ($Selected -gt 0) { $Selected-- } }
            "DownArrow" { if ($Selected -lt ($DirNames.Count - 1)) { $Selected++ } }
            "Spacebar"  { $Checked[$DirNames[$Selected]] = -not $Checked[$DirNames[$Selected]] }
            "Enter"     { $Done = $true }
            "A"         { foreach ($n in $DirNames) { $Checked[$n] = $true } }
            "N"         { foreach ($n in $DirNames) { $Checked[$n] = $false } }
        }
        if (-not $Done) {
            Render-Checklist -Names $DirNames -State $Checked -Cursor $Selected -StartRow $StartLine -Width $ColWidth
        }
    }

    [Console]::CursorVisible = $true
    # Posiciona cursor após a caixa + legenda
    [Console]::SetCursorPosition(0, $StartLine + $BoxHeight + 2)
    Write-Host ""

    $ExtraIgnored = $DirNames | Where-Object { $Checked[$_] }
}

# ── Monta HashSet final de exclusões ──────────────────────────────
$IgnoredDirs = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$DefaultIgnores + $Exclude + $ExtraIgnored | ForEach-Object { [void]$IgnoredDirs.Add($_) }

# ── Resumo antes de rodar ─────────────────────────────────────────
Write-Host ""
Write-Divider
Write-Host "  Modo     : $ModeLabel" -ForegroundColor Green
$ignoredList = ($IgnoredDirs | Sort-Object) -join ", "
Write-Host "  Ignorando: $ignoredList" -ForegroundColor DarkGray
Write-Divider
Write-Host ""
Write-Host "  [+] Gerando mapa..." -ForegroundColor DarkGray

# ── Engine de mapeamento ──────────────────────────────────────────
$script:TreeOutput = [System.Collections.Generic.List[string]]::new()
$script:FileCount  = 0
$script:DirCount   = 0

function Format-Size {
    param([long]$Bytes)
    if     ($Bytes -ge 1GB) { "{0:N1} GB" -f ($Bytes / 1GB) }
    elseif ($Bytes -ge 1MB) { "{0:N1} MB" -f ($Bytes / 1MB) }
    elseif ($Bytes -ge 1KB) { "{0:N1} KB" -f ($Bytes / 1KB) }
    else                    { "$Bytes B"  }
}

# Modo 3: lista plana de arquivos
function Build-FlatFileList {
    param([string]$CurrentPath, [int]$CurrentDepth = 0)
    if ($CurrentDepth -ge $MaxDepth) { return }

    try {
        $Items = Get-ChildItem -LiteralPath $CurrentPath -Force -ErrorAction SilentlyContinue |
            Where-Object {
                $isSystem = ($_.Attributes -band [System.IO.FileAttributes]::System) -eq [System.IO.FileAttributes]::System
                if ($isSystem) { return $false }
                if ($_.PSIsContainer -and $IgnoredDirs.Contains($_.Name)) { return $false }
                if (-not $_.PSIsContainer -and $_.Name -match "^_STRUCTURE__") { return $false }
                return $true
            }

        foreach ($Item in $Items) {
            if ($Item.PSIsContainer) {
                $script:DirCount++
                Build-FlatFileList -CurrentPath $Item.FullName -CurrentDepth ($CurrentDepth + 1)
            } else {
                $RelPath = $Item.FullName.Substring($ResolvedPath.Length).TrimStart('\','/')
                $script:TreeOutput.Add($RelPath)
                $script:FileCount++
            }
        }
    } catch {}
}

# Modos 1, 2, 4: árvore
function Build-Tree {
    param(
        [string]$CurrentPath,
        [string]$Prefix       = "",
        [int]$CurrentDepth    = 0
    )
    if ($CurrentDepth -ge $MaxDepth) { return }

    try {
        $AllItems = Get-ChildItem -LiteralPath $CurrentPath -Force -ErrorAction SilentlyContinue |
            Where-Object {
                $isSystem = ($_.Attributes -band [System.IO.FileAttributes]::System) -eq [System.IO.FileAttributes]::System
                if ($isSystem) { return $false }
                if ($_.PSIsContainer -and $IgnoredDirs.Contains($_.Name)) { return $false }
                if (-not $_.PSIsContainer -and $_.Name -match "^_STRUCTURE__") { return $false }
                return $true
            }

        # Filtra por modo
        $Items = switch ($ModeChoice) {
            "1" { $AllItems | Where-Object { $_.PSIsContainer } }
            default { $AllItems }
        }

        $Items = $Items | Sort-Object @{Expression={$_.PSIsContainer}; Descending=$true}, Name
        $Total = $Items.Count

        for ($i = 0; $i -lt $Total; $i++) {
            $Item      = $Items[$i]
            $IsLast    = ($i -eq ($Total - 1))
            $Connector = if ($IsLast) { "└── " } else { "├── " }
            $NewPrefix = if ($IsLast) { $Prefix + "    " } else { $Prefix + "│   " }

            if ($Item.PSIsContainer) {
                $script:TreeOutput.Add($Prefix + $Connector + $Item.Name + "/")
                $script:DirCount++
                Build-Tree -CurrentPath $Item.FullName -Prefix $NewPrefix -CurrentDepth ($CurrentDepth + 1)
            } else {
                $meta = ""
                if ($ModeChoice -eq "4") {
                    $size = Format-Size -Bytes $Item.Length
                    $date = $Item.LastWriteTime.ToString("yyyy-MM-dd")
                    $meta = "  [$size | $date]"
                }
                $script:TreeOutput.Add($Prefix + $Connector + $Item.Name + $meta)
                $script:FileCount++
            }
        }
    } catch {}
}

# ── Executa o modo escolhido ──────────────────────────────────────
$script:TreeOutput.Add("$ProjectName/")

if ($ModeChoice -eq "3") {
    Build-FlatFileList -CurrentPath $ResolvedPath
} else {
    Build-Tree -CurrentPath $ResolvedPath
}

# ── Monta conteúdo final ──────────────────────────────────────────
$ModeHeader = switch ($ModeChoice) {
    "1" { "ESTRUTURA DE PASTAS" }
    "2" { "ESTRUTURA COMPLETA" }
    "3" { "LISTA DE ARQUIVOS" }
    "4" { "ESTRUTURA COMPLETA COM METADADOS" }
}

$FinalContent  = "# $ModeHeader — $ProjectName`n`n"
$FinalContent += "- **Modo**     : $ModeLabel`n"
$FinalContent += "- **Gerado em**: $(Get-Date -Format 'yyyy-MM-dd HH:mm')`n"
$FinalContent += "- **Ignorados**: $ignoredList`n`n"
$FinalContent += '```text' + "`n"
$FinalContent += ($script:TreeOutput -join "`n") + "`n"
$FinalContent += '```' + "`n"

# ── Salva arquivo ─────────────────────────────────────────────────
$OutputFile     = "_STRUCTURE__${SafeProjectName}.md"
$OutputFullPath = Join-Path $ResolvedPath $OutputFile
$Utf8NoBom      = New-Object System.Text.UTF8Encoding $false
[System.IO.File]::WriteAllText($OutputFullPath, $FinalContent, $Utf8NoBom)

# ── Copia para clipboard ──────────────────────────────────────────
try   { $FinalContent | Set-Clipboard; $Copied = $true  }
catch { $Copied = $false }

# ── Resultado final ───────────────────────────────────────────────
Write-Host ""
Write-Host "==================================================" -ForegroundColor Green
Write-Host "  [✓] MAPA GERADO COM SUCESSO" -ForegroundColor Green
Write-Host "==================================================" -ForegroundColor Green
Write-Host "  📄 Arquivo   : $OutputFile"
Write-Host "  📁 Pastas    : $($script:DirCount)"
Write-Host "  📦 Arquivos  : $($script:FileCount)"
Write-Host "  ⚙️  Modo      : $ModeLabel"
Write-Host "  🚫 Ignorados : $ignoredList"
if ($Copied) {
    Write-Host "  📋 Clipboard : Copiado!" -ForegroundColor Cyan
}
Write-Host "==================================================`n" -ForegroundColor Green
Pause