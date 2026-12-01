<#
================================================================================
PROYECTO: Exportación de usuarios para proceso de desvinculación
AUTOR: UAESP
VERSION: 1.0

OBJETIVO
--------------------------------------------------------------------------------
Generar un archivo CSV llamado:

UsuariosDesvinculacion.csv

que contenga únicamente una columna:

UserPrincipalName

incluyendo únicamente los usuarios que:

1. Tengan licencia Microsoft 365 E1 o E3 asignada.
2. Tengan bloqueado el inicio de sesión.

REQUISITOS
--------------------------------------------------------------------------------
- PowerShell 7
- Módulo Microsoft.Graph
- Permisos para consultar usuarios y licencias
- Rol:
    Global Administrator
    User Administrator
    Directory Reader

MODO DE EJECUCIÓN
--------------------------------------------------------------------------------

SIMULACIÓN

.\Exportar-UsuariosDesvinculacion.ps1 -Modo Simulacion

PRODUCTIVO

.\Exportar-UsuariosDesvinculacion.ps1 -Modo Productivo

SALIDA

.\Output\UsuariosDesvinculacion.csv

================================================================================
#>

[CmdletBinding()]
param(
    [ValidateSet("Simulacion","Productivo")]
    [string]$Modo = "Simulacion"
)

# Agregar ruta de módulos de PowerShell
$env:PSModulePath += ";C:\Users\wilson.rojas\Documents\PowerShell\Modules"

#------------------------------------------------------------------------------
# VARIABLES GLOBALES
#------------------------------------------------------------------------------

$RootPath = Split-Path $PSScriptRoot -Parent

$OutputFolder = Join-Path $RootPath "Output"
$LogFolder    = Join-Path $RootPath "Logs"

$CsvFile      = Join-Path $OutputFolder "UsuariosDesvinculacion.csv"

#------------------------------------------------------------------------------
# FUNCION: Write-Log
#------------------------------------------------------------------------------
<#
DESCRIPCIÓN
    Registra eventos en pantalla y archivo log.

ENTRADA
    Mensaje
    Nivel

SALIDA
    Ninguna
#>

function Write-Log {

    param(
        [string]$Message,
        [string]$Level = "INFO"
    )

    $TimeStamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"

    $Line = "$TimeStamp [$Level] $Message"

    Write-Host $Line

    Add-Content `
        -Path (Join-Path $LogFolder "Proceso.log") `
        -Value $Line
}

#------------------------------------------------------------------------------
# FUNCION: Test-Prerequisites
#------------------------------------------------------------------------------
<#
DESCRIPCIÓN
    Verifica prerrequisitos locales.

ENTRADA
    Ninguna

SALIDA
    True / False
#>

function Test-Prerequisites {

    try {

        Write-Log "Validando PowerShell..."

        if ($PSVersionTable.PSVersion.Major -lt 7) {
            throw "PowerShell 7 es requerido."
        }

        Write-Log "PowerShell OK"

        Write-Log "Validando conectividad..."

        $null = Test-NetConnection `
            -ComputerName graph.microsoft.com `
            -Port 443 `
            -WarningAction SilentlyContinue

        Write-Log "Conectividad OK"
        #-------
        Write-Log "Validando módulo Microsoft Graph..."

        $Module = Get-Module `
            Microsoft.Graph.Authentication `
            -ListAvailable

        if (-not $Module) {
            throw "Microsoft.Graph.Authentication no instalado."
        }

        Write-Log "Microsoft Graph OK"
        #------
        return $true
    }

    catch {

        Write-Log $_.Exception.Message "ERROR"
        return $false
    }
}

#------------------------------------------------------------------------------
# FUNCION: Connect-M365
#------------------------------------------------------------------------------
<#
DESCRIPCIÓN
    Conecta al tenant Microsoft 365.

ENTRADA
    Ninguna

SALIDA
    Sesión autenticada.
#>

function Connect-M365 {

    try {

        Write-Log "Conectando a Microsoft Graph..."

        Connect-MgGraph `
            -Scopes `
            "User.Read.All",
            "Directory.Read.All"

        $Context = Get-MgContext

        if (-not $Context) {
            throw "No fue posible crear la sesión."
        }

        Write-Log "Conexión exitosa."

        return $true
    }

    catch {

        Write-Log $_.Exception.Message "ERROR"
        return $false
    }
}

#------------------------------------------------------------------------------
# FUNCION: Get-LicensedBlockedUsers
#------------------------------------------------------------------------------
<#
DESCRIPCIÓN
    Obtiene usuarios con:
        - Licencia E1 o E3
        - Inicio de sesión bloqueado

ENTRADA
    Ninguna

SALIDA
    Colección de objetos con UserPrincipalName
#>

function Get-LicensedBlockedUsers {

    try {

        Write-Log "Consultando usuarios..."

        $Users = Get-MgUser `
            -All `
            -Property Id,
                      DisplayName,
                      UserPrincipalName,
                      AssignedLicenses,
                      AccountEnabled,
                      UserType

        Write-Log "Usuarios obtenidos: $($Users.Count)"

        $Results = foreach ($User in $Users) {

            if ($User.UserType -ne "Member") {
                continue
            }

            if ($User.AccountEnabled -eq $true) {
                continue
            }

            $Licenses = $User.AssignedLicenses

            if (-not $Licenses) {
                continue
            }

            $SkuIds = $Licenses.SkuId

            $SubscribedSkus = Get-MgSubscribedSku

            $HasE1 = $SubscribedSkus |
            Where-Object {
                $_.SkuPartNumber -eq "STANDARDPACK" -and
                $_.SkuId -in $SkuIds
            }

            $HasE3 = $SubscribedSkus |
            Where-Object {
                $_.SkuPartNumber -eq "ENTERPRISEPACK" -and
                $_.SkuId -in $SkuIds
            }

            if ($HasE1 -or $HasE3) {

                [PSCustomObject]@{
                    UserPrincipalName = $User.UserPrincipalName
                }
            }
        }

        return $Results
    }

    catch {

        Write-Log $_.Exception.Message "ERROR"
        throw
    }
}

#------------------------------------------------------------------------------
# FUNCION: Export-Results
#------------------------------------------------------------------------------
<#
DESCRIPCIÓN
    Exporta la información a CSV.

ENTRADA
    Colección de usuarios

SALIDA
    Archivo CSV
#>

function Export-Results {

    param(
        [Parameter(Mandatory)]
        $Users
    )

    try {

        if ($Modo -eq "Simulacion") {

            Write-Log "MODO SIMULACIÓN"

            Write-Host ""
            Write-Host "Usuarios encontrados:" -ForegroundColor Yellow
            Write-Host ""

            $Users |
            Format-Table

            Write-Log "Cantidad encontrada: $($Users.Count)"

            return
        }

        Write-Log "Exportando CSV..."

        $Users |
        Export-Csv `
            -Path $CsvFile `
            -NoTypeInformation `
            -Encoding UTF8

        Write-Log "Archivo generado: $CsvFile"
    }

    catch {

        Write-Log $_.Exception.Message "ERROR"
        throw
    }
}

#------------------------------------------------------------------------------
# PROCESO PRINCIPAL
#------------------------------------------------------------------------------

try {

    New-Item `
        -ItemType Directory `
        -Path $OutputFolder `
        -Force | Out-Null

    New-Item `
        -ItemType Directory `
        -Path $LogFolder `
        -Force | Out-Null

    Write-Log "====================================="
    Write-Log "INICIO DEL PROCESO"
    Write-Log "Modo: $Modo"
    Write-Log "====================================="

    if (-not (Test-Prerequisites)) {
        throw "Falló la validación de prerrequisitos."
    }

    if (-not (Connect-M365)) {
        throw "No fue posible conectar a Microsoft 365."
    }

    $Users = Get-LicensedBlockedUsers

    Export-Results -Users $Users

    Write-Log "Proceso finalizado correctamente."
}

catch {

    Write-Log $_.Exception.Message "ERROR"
    Write-Log "Proceso terminado con errores." "ERROR"
}

finally {

    Disconnect-MgGraph -ErrorAction SilentlyContinue
}