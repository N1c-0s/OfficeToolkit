#Requires -Version 5.1
<#
    Runner.ps1 - point d'entrée appelé par Office Toolkit.exe.
    Exécute une action du moteur sur ce poste, ou sur un poste du domaine par PowerShell à distance (WinRM).
#>
param(
    [string]$Computer,
    [Parameter(Mandatory = $true)][string]$Action,
    [string]$Sid,
    [string]$InputsB64,
    [string]$ArgsB64,
    [switch]$AllowDelete
)
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = 'Continue'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path

function ConvertFrom-B64Json([string]$Text) {
    if (-not $Text) { return $null }
    $json = [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($Text))
    return ConvertFrom-Json -InputObject $json
}
function ConvertTo-Hashtable($Obj) {
    $h = @{}
    if ($Obj) { foreach ($p in $Obj.PSObject.Properties) { $h[$p.Name] = $p.Value } }
    return $h
}

$inputs = @()
$in = ConvertFrom-B64Json $InputsB64
if ($in) { $inputs = @($in | ForEach-Object { [string]$_ }) }
$arguments = ConvertTo-Hashtable (ConvertFrom-B64Json $ArgsB64)
$allow = [bool]$AllowDelete.IsPresent
$isLocal = (-not $Computer) -or $Computer -eq '.' -or $Computer -ieq $env:COMPUTERNAME -or $Computer -ieq 'localhost'
$corePath = Join-Path $here 'OfficeToolkit.Core.ps1'
$removePath = Join-Path $here 'Remove-OfficeComplete.ps1'

try {
    if ($isLocal) {
        if ($Action -eq 'Remove-OfficeComplete') {
            $Global:OTK_APP = $true
            if ($arguments['Simulation']) { & $removePath -Simulation } else { & $removePath -Force }
        } else {
            . $corePath
            Invoke-EngineAction -Action $Action -Sid $Sid -Inputs $inputs -Arguments $arguments -AllowDelete $allow
        }
    } else {
        Write-Host "OTK|INFO|Connexion à $Computer (PowerShell à distance)..."
        $session = New-PSSession -ComputerName $Computer -ErrorAction Stop
        try {
            if ($Action -eq 'Remove-OfficeComplete') {
                $code = [System.IO.File]::ReadAllText($removePath, [System.Text.Encoding]::UTF8)
                Invoke-Command -Session $session -ScriptBlock {
                    param($code, $sim)
                    $Global:OTK_APP = $true
                    $sb = [scriptblock]::Create($code)
                    if ($sim) { & $sb -Simulation } else { & $sb -Force }
                } -ArgumentList $code, [bool]$arguments['Simulation']
            } else {
                if ($Action -eq 'Install-OfficeOdt') {
                    $remoteDir = 'C:\OfficeToolkit\Deploy'
                    Invoke-Command -Session $session -ScriptBlock { param($d) New-Item -ItemType Directory -Force -Path $d | Out-Null } -ArgumentList $remoteDir
                    Copy-Item -ToSession $session -LiteralPath $arguments['SetupPath'] -Destination (Join-Path $remoteDir 'setup.exe') -Force
                    Copy-Item -ToSession $session -LiteralPath $arguments['ConfigPath'] -Destination (Join-Path $remoteDir 'config.xml') -Force
                    Write-Host "OTK|OK|setup.exe et config.xml copiés dans $remoteDir sur $Computer."
                    $arguments = @{ SetupPath = (Join-Path $remoteDir 'setup.exe'); ConfigPath = (Join-Path $remoteDir 'config.xml') }
                }
                $core = [System.IO.File]::ReadAllText($corePath, [System.Text.Encoding]::UTF8)
                Invoke-Command -Session $session -ScriptBlock {
                    param($core, $action, $sid, $inputs, $arguments, $allowDelete)
                    . ([scriptblock]::Create($core))
                    Invoke-EngineAction -Action $action -Sid $sid -Inputs $inputs -Arguments $arguments -AllowDelete $allowDelete
                } -ArgumentList $core, $Action, $Sid, $inputs, $arguments, $AllowDelete.IsPresent
            }
        } finally {
            Remove-PSSession $session -ErrorAction SilentlyContinue
        }
    }
} catch {
    Write-Host ("OTK|ERREUR|{0}" -f $_.Exception.Message)
}
Write-Host 'OTK|END|'
