<#
.SYNOPSIS
    Aplica la política de retención de Exchange Online y fuerza el movimiento
    de correos al Archive del buzón especificado.

.DESCRIPTION
    El script realiza las siguientes acciones:

    1. Conecta a Exchange Online.
    2. Valida que el buzón exista.
    3. Consulta el estado actual del buzón.
    4. Consulta el estado del Archive.
    5. Aplica la política de retención.
    6. Ejecuta Start-ManagedFolderAssistant.
    7. Verifica si el Archive empezó a recibir elementos.
    8. Muestra resultados en pantalla.

.PARAMETER Mailbox
    Cuenta de correo a procesar.

.EXAMPLE
    .\Invoke-ArchiveProcessing.ps1 -Mailbox sandra.ruiz@uaesp.gov.co

.NOTES
    Requisitos:
     - Exchange Online Management Module
     - Permisos de Exchange Administrator
     - Archive habilitado en el buzón

    Instalación del módulo:
        Install-Module ExchangeOnlineManagement

#>
param(
    [Parameter(Mandatory)]
    [string]$Mailbox
)

# ============================================
# CONFIGURACIÓN
# ============================================

$RetentionPolicy = "Archivo 6 meses"

# 10 ciclos de monitoreo
$Cycles = 5

# 300 segundos = 5 minutos
$WaitSeconds = 200

# ============================================
# FUNCIÓN PARA CONVERTIR TAMAÑOS A MB
# ============================================

function Convert-ExchangeSizeToMB {
    param(
        [string]$SizeString
    )

    if ([string]::IsNullOrWhiteSpace($SizeString)) {
        return 0
    }

    if ($SizeString -match '\(([\d,]+)\sbytes\)') {
        $Bytes = ($matches[1] -replace ',', '')
        return [math]::Round(($Bytes / 1MB), 2)
    }

    return 0
}

try {

    Write-Host ""
    Write-Host "==========================================" -ForegroundColor Cyan
    Write-Host " CONECTANDO A EXCHANGE ONLINE" -ForegroundColor Cyan
    Write-Host "==========================================" -ForegroundColor Cyan

    Connect-ExchangeOnline -ShowBanner:$false

    # ============================================
    # VALIDAR BUZÓN
    # ============================================

    Write-Host ""
    Write-Host "Validando buzón $Mailbox ..." -ForegroundColor Yellow

    $MailboxObject = Get-Mailbox -Identity $Mailbox -ErrorAction Stop

    # ============================================
    # VALIDAR ARCHIVE
    # ============================================

    $ArchiveInfo = Get-Mailbox $Mailbox |
        Select-Object DisplayName, ArchiveStatus, ArchiveName

    if ($ArchiveInfo.ArchiveStatus -ne "Active") {

        throw "El Archive no está habilitado para este buzón."
    }

    Write-Host ""
    Write-Host "Archive habilitado correctamente." -ForegroundColor Green

    # ============================================
    # ESTADÍSTICAS INICIALES DEL BUZÓN
    # ============================================

    Write-Host ""
    Write-Host "Obteniendo estadísticas iniciales..." -ForegroundColor Yellow

    $MailboxStatsBefore = Get-MailboxStatistics $Mailbox

    $ArchiveStatsBefore = Get-MailboxStatistics $Mailbox -Archive

    $MailboxInitialItems = [int]$MailboxStatsBefore.ItemCount
    $ArchiveInitialItems = [int]$ArchiveStatsBefore.ItemCount

    $MailboxInitialMB =
        Convert-ExchangeSizeToMB $MailboxStatsBefore.TotalItemSize.ToString()

    $ArchiveInitialMB =
        Convert-ExchangeSizeToMB $ArchiveStatsBefore.TotalItemSize.ToString()

    Write-Host ""
    Write-Host "BUZÓN PRINCIPAL" -ForegroundColor Cyan
    Write-Host "-------------------------"

    Write-Host "Items       : $MailboxInitialItems"
    Write-Host ("Tamaño      : {0:N2} MB" -f $MailboxInitialMB)

    Write-Host ""
    Write-Host "ARCHIVE" -ForegroundColor Cyan
    Write-Host "-------------------------"

    Write-Host "Items       : $ArchiveInitialItems"
    Write-Host ("Tamaño      : {0:N2} MB" -f $ArchiveInitialMB)

    # ============================================
    # APLICAR POLÍTICA
    # ============================================

    Write-Host ""
    Write-Host "Aplicando política '$RetentionPolicy'..." -ForegroundColor Yellow

    Set-Mailbox `
        -Identity $Mailbox `
        -RetentionPolicy $RetentionPolicy `
        -ErrorAction Stop

    # ============================================
    # EJECUTAR MFA
    # ============================================

    Write-Host ""
    Write-Host "Ejecutando Managed Folder Assistant..." -ForegroundColor Yellow

    Start-ManagedFolderAssistant `
        -Identity $Mailbox `
        -ErrorAction Stop

    Write-Host ""
    Write-Host "Procesamiento iniciado correctamente." -ForegroundColor Green

    # ============================================
    # MONITOREO
    # ============================================

    Write-Host ""
    Write-Host "==========================================" -ForegroundColor Cyan
    Write-Host " MONITOREO DEL ARCHIVADO" -ForegroundColor Cyan
    Write-Host "==========================================" -ForegroundColor Cyan

    for ($i = 1; $i -le $Cycles; $i++) {

        Write-Host ""
        Write-Host "Ciclo $i de $Cycles" -ForegroundColor Yellow
        Write-Host "Esperando $WaitSeconds segundos..." -ForegroundColor DarkYellow

        Start-Sleep -Seconds $WaitSeconds

        try {

            $MailboxCurrent = Get-MailboxStatistics $Mailbox
            $ArchiveCurrent = Get-MailboxStatistics $Mailbox -Archive

            $MailboxCurrentItems = [int]$MailboxCurrent.ItemCount
            $ArchiveCurrentItems = [int]$ArchiveCurrent.ItemCount

            $MailboxCurrentMB =
                Convert-ExchangeSizeToMB $MailboxCurrent.TotalItemSize.ToString()

            $ArchiveCurrentMB =
                Convert-ExchangeSizeToMB $ArchiveCurrent.TotalItemSize.ToString()

            $ArchivedItems =
                $ArchiveCurrentItems - $ArchiveInitialItems

            $MailboxFreedMB =
                $MailboxInitialMB - $MailboxCurrentMB

            $ArchiveGrowthMB =
                $ArchiveCurrentMB - $ArchiveInitialMB

            Write-Host ""
            Write-Host "RESULTADOS PARCIALES" -ForegroundColor Green
            Write-Host "--------------------------------"

            Write-Host ("Items buzón principal : {0}" -f $MailboxCurrentItems)
            Write-Host ("Items archive         : {0}" -f $ArchiveCurrentItems)

            Write-Host ""

            Write-Host ("Tamaño buzón principal: {0:N2} MB" -f $MailboxCurrentMB)
            Write-Host ("Tamaño archive        : {0:N2} MB" -f $ArchiveCurrentMB)

            Write-Host ""

            Write-Host (
                "Elementos archivados acumulados: {0}" -f $ArchivedItems
            ) -ForegroundColor Cyan

            if ($MailboxFreedMB -gt 0) {
                Write-Host (
                    "Espacio liberado del buzón: {0:N2} MB" -f $MailboxFreedMB
                ) -ForegroundColor Green
            }
            else {
                Write-Host (
                    "Espacio liberado del buzón: 0 MB"
                ) -ForegroundColor Yellow
            }

            if ($ArchiveGrowthMB -gt 0) {
                Write-Host (
                    "Crecimiento del Archive: {0:N2} MB" -f $ArchiveGrowthMB
                ) -ForegroundColor Green
            }
            else {
                Write-Host (
                    "Crecimiento del Archive: 0 MB"
                ) -ForegroundColor Yellow
            }
        }
        catch {

            Write-Warning "No fue posible obtener estadísticas durante este ciclo."
        }
    }

    # ============================================
    # RESUMEN FINAL
    # ============================================

    $MailboxFinal = Get-MailboxStatistics $Mailbox
    $ArchiveFinal = Get-MailboxStatistics $Mailbox -Archive

    $MailboxFinalMB =
        Convert-ExchangeSizeToMB $MailboxFinal.TotalItemSize.ToString()

    $ArchiveFinalMB =
        Convert-ExchangeSizeToMB $ArchiveFinal.TotalItemSize.ToString()

    $MailboxFreedTotal =
        $MailboxInitialMB - $MailboxFinalMB

    $ArchiveGrowthTotal =
        $ArchiveFinalMB - $ArchiveInitialMB

    $ArchivedItemsTotal =
        ([int]$ArchiveFinal.ItemCount) - $ArchiveInitialItems

    Write-Host ""
    Write-Host "==========================================" -ForegroundColor Cyan
    Write-Host " RESUMEN FINAL" -ForegroundColor Cyan
    Write-Host "==========================================" -ForegroundColor Cyan

    Write-Host (
        "Elementos archivados : {0}" -f $ArchivedItemsTotal
    ) -ForegroundColor Green

    Write-Host (
        "Espacio liberado     : {0:N2} MB" -f $MailboxFreedTotal
    ) -ForegroundColor Green

    Write-Host (
        "Crecimiento Archive  : {0:N2} MB" -f $ArchiveGrowthTotal
    ) -ForegroundColor Green
}
catch {

    Write-Error $_.Exception.Message
}
finally {

    Disconnect-ExchangeOnline `
        -Confirm:$false `
        -ErrorAction SilentlyContinue
}