#Requires -Version 5.1
<#
.SYNOPSIS
    Inventário de hardware e software da máquina local, gerado em HTML (e JSON opcional).

.DESCRIPTION
    Versão modernizada do inventory.vbs (autor original: Ruben Menezes).
    Usa CIM em vez de WMI/VBScript, grava o arquivo em UTF-8 e gera um relatório
    responsivo, com tema claro/escuro, busca na lista de programas e barras de uso de disco.

.PARAMETER OutputPath
    Pasta de saída. Padrão: diretório atual. É criada se não existir.

.PARAMETER Json
    Gera também um arquivo .json com os mesmos dados.

.PARAMETER Open
    Abre o relatório no navegador ao terminar.

.EXAMPLE
    .\inventory.ps1
    .\inventory.ps1 -OutputPath \\servidor\inventario -Json
    .\inventory.ps1 C:\Temp -Open
#>
[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [string]$OutputPath = (Get-Location).Path,
    [switch]$Json,
    [switch]$Open
)

$ErrorActionPreference = 'Stop'
$culture = [System.Globalization.CultureInfo]::GetCultureInfo('pt-BR')

# ============================================================
#  FUNÇÕES AUXILIARES
# ============================================================

# Consulta CIM sem derrubar o script se uma classe falhar
function Get-CimSafe {
    param(
        [Parameter(Mandatory, Position = 0)][string]$ClassName,
        [Parameter(Position = 1)][string]$Filter
    )
    try {
        if ($Filter) { Get-CimInstance -ClassName $ClassName -Filter $Filter -ErrorAction Stop }
        else         { Get-CimInstance -ClassName $ClassName -ErrorAction Stop }
    }
    catch {
        Write-Warning "Falha ao consultar ${ClassName}: $($_.Exception.Message)"
    }
}

# Escapa HTML; valores vazios viram N/A
function Enc {
    param($Value)
    if ($null -eq $Value -or "$Value".Trim() -eq '') { return 'N/A' }
    [System.Net.WebUtility]::HtmlEncode([string]$Value)
}

function Format-Gb {
    param($Bytes)
    if ($null -eq $Bytes) { 'N/A' } else { [math]::Round($Bytes / 1GB, 2) }
}

function Format-Mb {
    param($Bytes)
    if ($null -eq $Bytes) { 'N/A' } else { [math]::Round($Bytes / 1MB, 0) }
}

function Format-Cell {
    param([string]$Column, $Value)

    if ($Column -eq 'Uso (%)') {
        if ($null -eq $Value) { return 'N/A' }
        $cls = if ($Value -ge 90) { 'bad' } elseif ($Value -ge 75) { 'warn' } else { 'ok' }
        return "<div class='bar'><span class='fill $cls' style='width:$Value%'></span></div><small>$Value%</small>"
    }
    if ($Value -is [array]) {
        if ($Value.Count -eq 0) { return 'N/A' }
        return (($Value | ForEach-Object { Enc $_ }) -join '<br>')
    }
    Enc $Value
}

# Converte uma lista de objetos em uma seção (card) com tabela
function ConvertTo-HtmlSection {
    param(
        [Parameter(Mandatory)][string]$Id,
        [Parameter(Mandatory)][string]$Title,
        [object[]]$Data,
        [switch]$Searchable
    )
    $Data = @($Data | Where-Object { $null -ne $_ })
    if ($Data.Count -eq 0) { return '' }

    $cols = @($Data[0].PSObject.Properties.Name)
    $sb = New-Object System.Text.StringBuilder

    [void]$sb.AppendLine("<section class='card' id='$Id'>")
    [void]$sb.AppendLine("<header><h2>$(Enc $Title) <span class='count'>$($Data.Count)</span></h2>")
    if ($Searchable) {
        [void]$sb.AppendLine("<input type='search' class='filter' data-target='tbl-$Id' placeholder='Filtrar...' aria-label='Filtrar $(Enc $Title)'>")
    }
    [void]$sb.AppendLine('</header>')
    [void]$sb.AppendLine("<div class='table-wrap'><table id='tbl-$Id'><thead><tr>")
    foreach ($c in $cols) { [void]$sb.AppendLine("<th>$(Enc $c)</th>") }
    [void]$sb.AppendLine('</tr></thead><tbody>')

    foreach ($row in $Data) {
        [void]$sb.Append('<tr>')
        foreach ($c in $cols) {
            $v = $row.PSObject.Properties[$c].Value
            [void]$sb.Append("<td>$(Format-Cell $c $v)</td>")
        }
        [void]$sb.AppendLine('</tr>')
    }
    [void]$sb.AppendLine('</tbody></table></div></section>')
    $sb.ToString()
}

# ============================================================
#  COLETA DE DADOS
# ============================================================
$computer = $env:COMPUTERNAME
Write-Host "Coletando inventário de $computer..." -ForegroundColor Cyan

$os    = Get-CimSafe Win32_OperatingSystem     | Select-Object -First 1
$bios  = Get-CimSafe Win32_BIOS                | Select-Object -First 1
$board = Get-CimSafe Win32_BaseBoard           | Select-Object -First 1
$cs    = Get-CimSafe Win32_ComputerSystem      | Select-Object -First 1

# --- Informações gerais ---
$uptime = 'N/A'
if ($os -and $os.LastBootUpTime) {
    $up = (Get-Date) - $os.LastBootUpTime
    $uptime = '{0}d {1}h {2}min' -f $up.Days, $up.Hours, $up.Minutes
}

$osName = if ($os) {
    $n = $os.Caption
    if ($os.ServicePackMajorVersion -gt 0) { $n += " SP$($os.ServicePackMajorVersion)" }
    $n
}

$general = [ordered]@{
    'Hostname'              = $computer
    'Usuário'               = $env:USERNAME
    'Domínio'               = $env:USERDOMAIN
    'Sistema operacional'   = $osName
    'Versão / Build'        = $(if ($os) { "$($os.Version) (build $($os.BuildNumber))" })
    'Arquitetura'           = $(if ($os) { $os.OSArchitecture })
    'Uptime'                = $uptime
    'Fabricante / Modelo'   = $(if ($cs) { "$($cs.Manufacturer) $($cs.Model)".Trim() })
    'Tipo de sistema'       = $(if ($cs) { $cs.SystemType })
    'Placa-mãe'             = $(if ($board) { "$($board.Manufacturer) $($board.Product)".Trim() })
    'Serial / Service Tag'  = $(if ($bios) { $bios.SerialNumber })
    'BIOS'                  = $(if ($bios) { "$($bios.Manufacturer) v$($bios.SMBIOSBIOSVersion)" })
    'Memória instalada'     = $(if ($cs) { "$(Format-Gb $cs.TotalPhysicalMemory) GB" })
}

# --- Rede ---
$network = Get-CimSafe Win32_NetworkAdapterConfiguration 'IPEnabled = True' | ForEach-Object {
    [pscustomobject][ordered]@{
        'Adaptador' = $_.Description
        'IP'        = $_.IPAddress
        'Máscara'   = $_.IPSubnet
        'Gateway'   = $_.DefaultIPGateway
        'DNS'       = $_.DNSServerSearchOrder
        'MAC'       = $_.MACAddress
        'DHCP'      = $(if ($_.DHCPEnabled) { 'Sim' } else { 'Não' })
    }
}

# --- Memória ---
$memory = Get-CimSafe Win32_PhysicalMemory | ForEach-Object {
    [pscustomobject][ordered]@{
        'Slot'             = $_.DeviceLocator
        'Fabricante'       = $_.Manufacturer
        'Part Number'      = ("$($_.PartNumber)").Trim()
        'Velocidade (MHz)' = $_.Speed
        'Capacidade (GB)'  = Format-Gb $_.Capacity
    }
}

# --- Processador ---
$processor = Get-CimSafe Win32_Processor | ForEach-Object {
    [pscustomobject][ordered]@{
        'Nome'          = ("$($_.Name)").Trim()
        'Clock (MHz)'   = $_.MaxClockSpeed
        'Núcleos'       = $_.NumberOfCores
        'Threads'       = $_.NumberOfLogicalProcessors
        'Cache L2 (KB)' = $_.L2CacheSize
        'Cache L3 (KB)' = $_.L3CacheSize
    }
}

# --- Vídeo ---
$video = Get-CimSafe Win32_VideoController | ForEach-Object {
    [pscustomobject][ordered]@{
        'Nome'       = $_.Name
        'Driver'     = $_.DriverVersion
        'VRAM (MB)'  = Format-Mb $_.AdapterRAM
        'Resolução'  = $(if ($_.CurrentHorizontalResolution) { "$($_.CurrentHorizontalResolution)x$($_.CurrentVerticalResolution)" })
    }
}

# --- Discos ---
$disks = Get-CimSafe Win32_DiskDrive | ForEach-Object {
    [pscustomobject][ordered]@{
        'Modelo'          = $_.Model
        'Interface'       = $_.InterfaceType
        'Capacidade (GB)' = Format-Gb $_.Size
        'Partições'       = $_.Partitions
        'Serial'          = ("$($_.SerialNumber)").Trim()
    }
}

$volumes = Get-CimSafe Win32_LogicalDisk 'DriveType = 3' | ForEach-Object {
    $used = if ($_.Size) { [math]::Round((($_.Size - $_.FreeSpace) / $_.Size) * 100, 0) } else { $null }
    [pscustomobject][ordered]@{
        'Unidade'             = $_.Name
        'Rótulo'              = $_.VolumeName
        'Tamanho (GB)'        = Format-Gb $_.Size
        'Livre (GB)'          = Format-Gb $_.FreeSpace
        'Uso (%)'             = $used
        'Sistema de arquivos' = $_.FileSystem
    }
}

# --- Impressoras ---
$printers = Get-CimSafe Win32_Printer | ForEach-Object {
    [pscustomobject][ordered]@{
        'Nome'   = $_.Name
        'Driver' = $_.DriverName
        'Porta'  = $_.PortName
        'Padrão' = $(if ($_.Default) { 'Sim' } else { 'Não' })
    }
}

# --- Bateria (notebooks) ---
$battery = Get-CimSafe Win32_Battery | ForEach-Object {
    [pscustomobject][ordered]@{
        'Nome'      = $_.Name
        'Carga (%)' = $_.EstimatedChargeRemaining
        'Status'    = $_.Status
    }
}

# --- Dispositivos PnP por classe (uma única consulta) ---
$deviceClasses = @(
    @{ Label = 'Rede';              Guids = @('{4d36e972-e325-11ce-bfc1-08002be10318}'); SkipMs = $true  }
    @{ Label = 'Vídeo';             Guids = @('{4d36e968-e325-11ce-bfc1-08002be10318}'); SkipMs = $true  }
    @{ Label = 'Som / Multimídia';  Guids = @('{4d36e96c-e325-11ce-bfc1-08002be10318}'); SkipMs = $true  }
    @{ Label = 'Controladora IDE';  Guids = @('{4d36e96a-e325-11ce-bfc1-08002be10318}'); SkipMs = $true  }
    @{ Label = 'SCSI / RAID';       Guids = @('{4d36e97b-e325-11ce-bfc1-08002be10318}'); SkipMs = $true  }
    @{ Label = 'Controladora USB';  Guids = @('{36fc9e60-c465-11cf-8056-444553540000}'); SkipMs = $true  }
    @{ Label = 'Monitor';           Guids = @('{4d36e96e-e325-11ce-bfc1-08002be10318}'); SkipMs = $true  }
    @{ Label = 'Mouse / Teclado';   Guids = @('{4d36e96f-e325-11ce-bfc1-08002be10318}', '{4d36e96b-e325-11ce-bfc1-08002be10318}'); SkipMs = $false }
    @{ Label = 'Portas COM / LPT';  Guids = @('{4d36e978-e325-11ce-bfc1-08002be10318}'); SkipMs = $true  }
    @{ Label = 'Processador';       Guids = @('{50127dc3-0f36-415e-a6cc-4cb3be910b65}'); SkipMs = $false }
    @{ Label = 'Disco';             Guids = @('{4d36e967-e325-11ce-bfc1-08002be10318}'); SkipMs = $true  }
    @{ Label = 'DVD / CD-ROM';      Guids = @('{4d36e965-e325-11ce-bfc1-08002be10318}'); SkipMs = $true  }
    @{ Label = 'Volumes';           Guids = @('{71a27cdd-812a-11d0-bec7-08002be2092f}'); SkipMs = $false }
)

$pnp = @(Get-CimSafe Win32_PnPEntity | Where-Object { $_.ClassGuid })
$devices = foreach ($class in $deviceClasses) {
    $pnp |
        Where-Object {
            ($class.Guids -contains $_.ClassGuid.ToLower()) -and
            (-not $class.SkipMs -or $_.Manufacturer -ne 'Microsoft')
        } |
        ForEach-Object {
            [pscustomobject][ordered]@{
                'Tipo'       = $class.Label
                'Nome'       = $_.Name
                'Fabricante' = $_.Manufacturer
                'Descrição'  = $_.Description
            }
        }
}

# --- Programas instalados (64 bits, 32 bits e usuário atual) ---
$uninstallPaths = @(
    'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*'
    'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*'
    'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*'
)
$programs = Get-ItemProperty -Path $uninstallPaths -ErrorAction SilentlyContinue |
    Where-Object { $_.DisplayName -and $_.DisplayName.Trim() } |
    Sort-Object -Property DisplayName -Unique |
    ForEach-Object {
        [pscustomobject][ordered]@{
            'Nome'       = $_.DisplayName
            'Versão'     = $_.DisplayVersion
            'Tamanho'    = $(if ($_.EstimatedSize) { '{0} MB' -f [math]::Round($_.EstimatedSize / 1024, 2) })
            'Fabricante' = $_.Publisher
        }
    }

# ============================================================
#  MONTAGEM DO HTML
# ============================================================
$sections = @(
    @{ Id = 'rede';       Title = 'Rede';                  Data = $network }
    @{ Id = 'memoria';    Title = 'Memória RAM';           Data = $memory }
    @{ Id = 'cpu';        Title = 'Processador';           Data = $processor }
    @{ Id = 'video';      Title = 'Vídeo';                 Data = $video }
    @{ Id = 'discos';     Title = 'Discos físicos';        Data = $disks }
    @{ Id = 'volumes';    Title = 'Volumes lógicos';       Data = $volumes }
    @{ Id = 'impressoras';Title = 'Impressoras';           Data = $printers }
    @{ Id = 'bateria';    Title = 'Bateria';               Data = $battery }
    @{ Id = 'dispositivos';Title = 'Dispositivos (PnP)';   Data = $devices;  Search = $true }
    @{ Id = 'programas';  Title = 'Programas instalados';  Data = $programs; Search = $true }
)

$body = New-Object System.Text.StringBuilder
$nav  = New-Object System.Text.StringBuilder
[void]$nav.Append("<a href='#geral'>Geral</a>")

# Card "Geral" em formato de lista de definição
[void]$body.AppendLine("<section class='card' id='geral'><header><h2>Informações gerais</h2></header><dl class='grid'>")
foreach ($key in $general.Keys) {
    [void]$body.AppendLine("<div><dt>$(Enc $key)</dt><dd>$(Enc $general[$key])</dd></div>")
}
[void]$body.AppendLine('</dl></section>')

foreach ($s in $sections) {
    $html = ConvertTo-HtmlSection -Id $s.Id -Title $s.Title -Data $s.Data -Searchable:([bool]$s.Search)
    if ($html) {
        [void]$body.AppendLine($html)
        [void]$nav.Append("<a href='#$($s.Id)'>$(Enc $s.Title)</a>")
    }
}

$generatedAt = (Get-Date).ToString("dd/MM/yyyy 'às' HH:mm:ss", $culture)

$css = @'
:root{--bg:#f3f6fb;--card:#fff;--text:#1f2a37;--muted:#6b7a90;--accent:#2563eb;--border:#e3e8f0;--head:#f0f4fa;--ok:#16a34a;--warn:#d97706;--bad:#dc2626}
@media (prefers-color-scheme:dark){:root{--bg:#0f172a;--card:#1e293b;--text:#e5e9f0;--muted:#94a3b8;--accent:#60a5fa;--border:#334155;--head:#273449}}
*{box-sizing:border-box}
html{scroll-behavior:smooth;scroll-padding-top:64px}
body{margin:0;background:var(--bg);color:var(--text);font:15px/1.5 'Segoe UI',system-ui,-apple-system,Roboto,Arial,sans-serif}
.top{background:linear-gradient(135deg,#1e3a8a,#2563eb);color:#fff;padding:28px 20px 22px;text-align:center}
.top h1{margin:0 0 4px;font-size:1.6rem}
.top p{margin:0;opacity:.85;font-size:.9rem}
nav{position:sticky;top:0;z-index:5;display:flex;gap:6px;flex-wrap:wrap;justify-content:center;padding:10px;background:var(--card);border-bottom:1px solid var(--border)}
nav a{color:var(--accent);text-decoration:none;font-size:.85rem;padding:4px 10px;border-radius:999px}
nav a:hover{background:var(--head)}
main{max-width:1100px;margin:20px auto;padding:0 16px;display:grid;gap:18px}
.card{background:var(--card);border:1px solid var(--border);border-radius:12px;box-shadow:0 1px 3px rgba(0,0,0,.06);overflow:hidden}
.card>header{display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap;padding:14px 18px;border-bottom:1px solid var(--border)}
.card h2{margin:0;font-size:1.05rem}
.count{background:var(--head);color:var(--muted);border-radius:999px;padding:1px 9px;font-size:.75rem;margin-left:6px;font-weight:600}
.filter{padding:6px 12px;border:1px solid var(--border);border-radius:8px;background:var(--bg);color:var(--text);min-width:220px}
.table-wrap{overflow-x:auto;max-height:640px}
table{border-collapse:collapse;width:100%}
th,td{padding:9px 14px;text-align:left;border-bottom:1px solid var(--border);vertical-align:top}
thead th{position:sticky;top:0;background:var(--head);font-size:.78rem;text-transform:uppercase;letter-spacing:.03em;color:var(--muted)}
tbody tr:hover{background:var(--head)}
.grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(260px,1fr));gap:1px;margin:0;background:var(--border)}
.grid>div{background:var(--card);padding:12px 18px}
dt{font-size:.75rem;text-transform:uppercase;letter-spacing:.03em;color:var(--muted)}
dd{margin:2px 0 0;font-weight:600;word-break:break-word}
.bar{height:8px;min-width:90px;background:var(--border);border-radius:99px;overflow:hidden}
.fill{display:block;height:100%}
.fill.ok{background:var(--ok)}.fill.warn{background:var(--warn)}.fill.bad{background:var(--bad)}
small{color:var(--muted)}
footer{text-align:center;color:var(--muted);font-size:.8rem;padding:10px 0 30px}
@media print{nav,.filter{display:none}.top{background:none;color:#000}.card{box-shadow:none;break-inside:avoid}.table-wrap{max-height:none}}
'@

$js = @'
document.querySelectorAll('.filter').forEach(function(input){
  input.addEventListener('input', function(){
    var q = input.value.toLowerCase();
    document.querySelectorAll('#' + input.dataset.target + ' tbody tr').forEach(function(tr){
      tr.style.display = tr.textContent.toLowerCase().indexOf(q) === -1 ? 'none' : '';
    });
  });
});
'@

$page = @"
<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Inventário - $(Enc $computer)</title>
<style>
$css
</style>
</head>
<body>
<div class="top">
<h1>Inventário da máquina $(Enc $computer)</h1>
<p>Gerado em $generatedAt</p>
</div>
<nav>$($nav.ToString())</nav>
<main>
$($body.ToString())
</main>
<footer>Baseado no inventory.vbs de Ruben Menezes</footer>
<script>
$js
</script>
</body>
</html>
"@

# ============================================================
#  GRAVAÇÃO (UTF-8)
# ============================================================
try {
    if (-not (Test-Path -LiteralPath $OutputPath)) {
        New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null
    }
    $resolved = (Resolve-Path -LiteralPath $OutputPath).ProviderPath
    $baseName = Join-Path $resolved $computer.ToLower()
    $utf8Bom  = New-Object System.Text.UTF8Encoding($true)

    $htmlPath = "$baseName.html"
    [System.IO.File]::WriteAllText($htmlPath, $page, $utf8Bom)

    if ($Json) {
        $data = [ordered]@{
            GeradoEm      = (Get-Date).ToString('o')
            Geral         = $general
            Rede          = @($network)
            Memoria       = @($memory)
            Processador   = @($processor)
            Video         = @($video)
            DiscosFisicos = @($disks)
            Volumes       = @($volumes)
            Impressoras   = @($printers)
            Bateria       = @($battery)
            Dispositivos  = @($devices)
            Programas     = @($programs)
        }
        $jsonPath = "$baseName.json"
        [System.IO.File]::WriteAllText($jsonPath, ($data | ConvertTo-Json -Depth 5), $utf8Bom)
        Write-Host "JSON salvo em: $jsonPath" -ForegroundColor Green
    }
}
catch {
    Write-Error "Erro ao gravar o inventário em '$OutputPath': $($_.Exception.Message)"
    exit 1
}

Write-Host "Inventário salvo em: $htmlPath" -ForegroundColor Green
if ($Open) { Start-Process $htmlPath }
exit 0
