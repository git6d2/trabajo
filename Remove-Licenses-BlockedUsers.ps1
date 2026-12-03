<#
.SYNOPSIS
Remueve todas las licencias de usuarios bloqueados en Microsoft 365.

.DESCRIPTION
Lee un archivo CSV con una lista de usuarios y realiza las siguientes acciones:

1. Busca el usuario en Microsoft 365.
2. Consulta el estado de inicio de sesión (AccountEnabled).
3. Si está activo, no realiza ninguna acción.
4. Si está bloqueado, consulta las licencias asignadas.
5. En modo Productivo elimina las licencias.
6. En modo Simulación NO realiza cambios.
7. Muestra información detallada de todo el proceso.

.REQUIREMENTS
Install-Module Microsoft.Graph -Scope CurrentUser

.PERMISSIONS
User.Read.All
Directory.Read.All
User.ReadWrite.All


.Ejemplo de uso:

Modo Simulación (cualquiera de las dos formas):
.\Remove-Licenses-BlockedUsers.ps1
.\Remove-Licenses-BlockedUsers.ps1 -Modo Simulacion

Modo Productivo:
.\Remove-Licenses-BlockedUsers.ps1 -Modo Productivo

#>

param(
    [ValidateSet("Simulacion","Productivo")]
    [string]$Modo = "Simulacion",

    [string]$CsvPath = "C:\Users\wilson.rojas\Scripts\UsuariosDesvinculacion.csv"
)

$EsSimulacion = $Modo -eq "Simulacion"

#----------------------------------------------------------------------------------
# AGREGAR RUTA DE MÓDULOS DEL USUARIO
#----------------------------------------------------------------------------------

$UserModulePath = Join-Path $HOME "Documents\PowerShell\Modules"

if (($env:PSModulePath -split ';') -notcontains $UserModulePath)
{
    $env:PSModulePath = "$UserModulePath;$env:PSModulePath"
}

#----------------------------------------------------------------------------------
# CARGAR MICROSOFT GRAPH
#----------------------------------------------------------------------------------

try
{
    Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
}
catch
{
    Write-Host ""
    Write-Host "ERROR: No fue posible cargar Microsoft Graph." -ForegroundColor Red
    Write-Host "Ejecute:" -ForegroundColor Yellow
    Write-Host "Install-Module Microsoft.Graph -Scope CurrentUser -Force" -ForegroundColor Yellow
    exit
}

#----------------------------------------------------------------------------------
# ENCABEZADO
#----------------------------------------------------------------------------------

Clear-Host

Write-Host ""
Write-Host "=====================================================" -ForegroundColor Cyan
Write-Host " PROCESO DE VALIDACIÓN Y REMOCIÓN DE LICENCIAS M365 " -ForegroundColor Cyan
Write-Host "=====================================================" -ForegroundColor Cyan
Write-Host ""

Write-Host "Archivo CSV: $CsvPath" -ForegroundColor Gray

if ($EsSimulacion)
{
    Write-Host ""
    Write-Host "MODO SIMULACIÓN" -ForegroundColor Yellow
    Write-Host "NO se realizarán cambios en Microsoft 365." -ForegroundColor Yellow
}
else
{
    Write-Host ""
    Write-Host "MODO PRODUCTIVO" -ForegroundColor Red
    Write-Host "SE REALIZARÁN CAMBIOS REALES." -ForegroundColor Red
}

Write-Host ""

#----------------------------------------------------------------------------------
# VALIDAR CSV
#----------------------------------------------------------------------------------

try
{
    if (-not (Test-Path $CsvPath))
    {
        throw "No existe el archivo CSV: $CsvPath"
    }

    $Users = Import-Csv $CsvPath

    if ($Users.Count -eq 0)
    {
        throw "El archivo CSV está vacío."
    }

    Write-Host "CSV cargado correctamente." -ForegroundColor Green
    Write-Host "Usuarios encontrados: $($Users.Count)" -ForegroundColor Green
}
catch
{
    Write-Host ""
    Write-Host "ERROR al leer el CSV." -ForegroundColor Red
    Write-Host $_.Exception.Message -ForegroundColor Red
    exit
}

#----------------------------------------------------------------------------------
# CONEXIÓN A GRAPH
#----------------------------------------------------------------------------------

try
{
    Write-Host ""
    Write-Host "Conectando a Microsoft Graph..." -ForegroundColor Cyan

    Connect-MgGraph `
        -Scopes "User.Read.All","Directory.Read.All","User.ReadWrite.All" `
        -NoWelcome `
        -ErrorAction Stop

    Write-Host "Conexión exitosa." -ForegroundColor Green
}
catch
{
    Write-Host ""
    Write-Host "ERROR al conectar a Microsoft Graph." -ForegroundColor Red
    Write-Host $_.Exception.Message -ForegroundColor Red
    exit
}

#----------------------------------------------------------------------------------
# CONTADORES
#----------------------------------------------------------------------------------

$TotalProcesados = 0
$TotalActivos = 0
$TotalBloqueados = 0
$TotalLicenciasRemovidas = 0
$TotalErrores = 0

#----------------------------------------------------------------------------------
# PROCESAMIENTO
#----------------------------------------------------------------------------------

foreach ($Item in $Users)
{
    $TotalProcesados++

    try
    {
        $UPN = $Item.UserPrincipalName

        Write-Host ""
        Write-Host "=====================================================" -ForegroundColor DarkGray
        Write-Host "Procesando: $UPN" -ForegroundColor Yellow
        Write-Host "=====================================================" -ForegroundColor DarkGray

        $User = Get-MgUser `
            -UserId $UPN `
            -Property Id,DisplayName,UserPrincipalName,AccountEnabled

        if (-not $User)
        {
            Write-Host "Usuario no encontrado." -ForegroundColor Red
            continue
        }

        Write-Host "Nombre : $($User.DisplayName)"
        Write-Host "UPN    : $($User.UserPrincipalName)"

        if ($User.AccountEnabled)
        {
            $TotalActivos++

            Write-Host "Estado : ACTIVO" -ForegroundColor Green
            Write-Host "Acción : Ninguna" -ForegroundColor Green

            continue
        }

        $TotalBloqueados++

        Write-Host "Estado : BLOQUEADO" -ForegroundColor Red

        $Licenses = Get-MgUserLicenseDetail -UserId $User.Id

        if (-not $Licenses)
        {
            Write-Host "No posee licencias." -ForegroundColor Yellow
            continue
        }

        $SkuIds = @()

        Write-Host ""
        Write-Host "Licencias encontradas:" -ForegroundColor Cyan

        foreach ($License in $Licenses)
        {
            Write-Host " - $($License.SkuPartNumber)"
            $SkuIds += $License.SkuId
        }

        if ($EsSimulacion)
        {
            Write-Host ""
            Write-Host "[SIMULACIÓN] Se removerían $($SkuIds.Count) licencias." -ForegroundColor Yellow

            $TotalLicenciasRemovidas += $SkuIds.Count
        }
        else
        {
            Set-MgUserLicense `
                -UserId $User.Id `
                -AddLicenses @() `
                -RemoveLicenses $SkuIds `
                -ErrorAction Stop

            $TotalLicenciasRemovidas += $SkuIds.Count

            Write-Host "Licencias removidas correctamente." -ForegroundColor Green
        }
    }
    catch
    {
        $TotalErrores++

        Write-Host ""
        Write-Host "ERROR procesando usuario: $UPN" -ForegroundColor Red
        Write-Host $_.Exception.Message -ForegroundColor Red
    }
}

#----------------------------------------------------------------------------------
# RESUMEN
#----------------------------------------------------------------------------------

Write-Host ""
Write-Host "=====================================================" -ForegroundColor Cyan
Write-Host "RESUMEN FINAL"
Write-Host "=====================================================" -ForegroundColor Cyan

Write-Host "Usuarios procesados     : $TotalProcesados"
Write-Host "Usuarios activos        : $TotalActivos"
Write-Host "Usuarios bloqueados     : $TotalBloqueados"
Write-Host "Licencias afectadas     : $TotalLicenciasRemovidas"
Write-Host "Errores                 : $TotalErrores"

if ($EsSimulacion)
{
    Write-Host ""
    Write-Host "SIMULACIÓN FINALIZADA. NO se realizaron cambios." -ForegroundColor Yellow
}
else
{
    Write-Host ""
    Write-Host "PROCESO PRODUCTIVO FINALIZADO." -ForegroundColor Green
}

#----------------------------------------------------------------------------------
# DESCONECTAR
#----------------------------------------------------------------------------------

try
{
    Disconnect-MgGraph | Out-Null
}
catch
{
}

Write-Host ""