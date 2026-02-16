param(
    [Parameter(Mandatory = $true)]
    [string]$vCenterServer
)

# Configuracion inicial
$fechaActual = Get-Date -Format "ddMMyyyy"
$horaActual = Get-Date -Format "HHmm"

# Crear carpeta RVTOOLS si no existe
$carpetaRVTools = "C:\VERIFICACION VCENTER"
try {
    if (-not (Test-Path -Path $carpetaRVTools)) {
        New-Item -ItemType Directory -Path $carpetaRVTools -Force | Out-Null
        Write-Host "Carpeta $carpetaRVTools creada exitosamente."
    }
}
catch {
    # Si no se puede crear en C:\, usar la carpeta del usuario
    $carpetaRVTools = "$env:USERPROFILE\RVTOOLS"
    if (-not (Test-Path -Path $carpetaRVTools)) {
        New-Item -ItemType Directory -Path $carpetaRVTools -Force | Out-Null
        Write-Host "Carpeta $carpetaRVTools creada exitosamente."
    }
}

$rutaReporte = "$carpetaRVTools\TodasVMs_TodosSO_$($vCenterServer)_$($fechaActual)_$($horaActual).csv"

function Escribir-Log {
    param ([string]$Mensaje)
    Write-Host "[$(Get-Date -Format 'dd/MM/yyyy - HH:mm')] $Mensaje"
}

function Test-Conectividad {
    param([string]$Servidor)
    
    Escribir-Log "Verificando conectividad a $Servidor..."
    
    try {
        $ping = Test-NetConnection -ComputerName $Servidor -Port 443 -WarningAction SilentlyContinue
        if ($ping.TcpTestSucceeded) {
            Escribir-Log "Conectividad OK - Puerto 443 accesible"
            return $true
        } else {
            Escribir-Log "ERROR: No se puede alcanzar el puerto 443 en $Servidor"
            return $false
        }
    }
    catch {
        Escribir-Log "ERROR verificando conectividad: $($_.Exception.Message)"
        return $false
    }
}

# Verificar PowerCLI
try {
    if (-not (Get-Module -Name VMware.PowerCLI -ListAvailable)) {
        Escribir-Log "ADVERTENCIA: Modulo VMware.PowerCLI no encontrado"
        Escribir-Log "Por favor instale PowerCLI: Install-Module -Name VMware.PowerCLI"
        exit 1
    }
    
    # Configurar PowerCLI
    Set-PowerCLIConfiguration -InvalidCertificateAction Ignore -ParticipateInCEIP $false -Confirm:$false -Scope Session | Out-Null
}
catch {
    Escribir-Log "ERROR configurando PowerCLI: $($_.Exception.Message)"
    exit 1
}

# Verificar conectividad antes de intentar conexion
if (-not (Test-Conectividad -Servidor $vCenterServer)) {
    Escribir-Log "No se puede establecer conectividad con $vCenterServer"
    exit 1
}

# Preguntar por el metodo de autenticacion
Write-Host ""
Write-Host "===== METODO DE AUTENTICACION =====" -ForegroundColor Cyan
Write-Host "1. Usar credenciales del usuario actual (Pass-Through Authentication)"
Write-Host "2. Ingresar credenciales manualmente"
Write-Host ""

do {
    $opcion = Read-Host "Seleccione una opcion (1 o 2)"
} while ($opcion -notin @("1", "2"))

$credenciales = $null

if ($opcion -eq "2") {
    Write-Host ""
    Write-Host "Ingrese las credenciales para conectarse a vCenter:" -ForegroundColor Yellow
    $credenciales = Get-Credential -Message "Credenciales para vCenter $vCenterServer"
    
    if (-not $credenciales) {
        Escribir-Log "ERROR: No se proporcionaron credenciales."
        exit 1
    }
}
else {
    Escribir-Log "Usando credenciales del usuario actual: $env:USERNAME"
}

# Conexion a vCenter
try {
    Escribir-Log "Conectando al vCenter $vCenterServer..."
    
    if ($credenciales) {
        $conexionVC = Connect-VIServer -Server $vCenterServer -Credential $credenciales -ErrorAction Stop
    }
    else {
        $conexionVC = Connect-VIServer -Server $vCenterServer -ErrorAction Stop
    }
    
    # Obtener mapeo de clusters
    Escribir-Log "Obteniendo informacion de clusters..."
    $mapeoClusters = @{}
    Get-VMHost -Server $conexionVC | ForEach-Object {
        $mapeoClusters[$_.Name] = $_.Parent.Name
    }
    
    # Buscar TODAS las VMs (solo encendidas - filtro original sin restriccion de SO)
    Escribir-Log "Obteniendo todas las VMs encendidas..."
    $todasVMs = Get-VM -Server $conexionVC | Where-Object {
        ($_.PowerState -eq "PoweredOn")
    }
    
    Escribir-Log "Encontradas $($todasVMs.Count) VMs encendidas (todos los SO)"
    Escribir-Log "Procesando informacion de VMware Tools..."
    
    $reporteVMs = $todasVMs | ForEach-Object {
        $vm = $_
        
        # Obtener informacion de discos
        try {
            $discos = Get-HardDisk -VM $vm
            $tamanoTotalGB = ($discos | Measure-Object -Property CapacityGB -Sum).Sum
            $tieneDiscosFisicos = $discos | Where-Object { $_.DiskType -in @("RawPhysical", "RawDeviceMapped") }
        }
        catch {
            Escribir-Log "Warning: No se pudieron obtener discos para VM '$($vm.Name)'"
            $tamanoTotalGB = 0
            $tieneDiscosFisicos = @()
        }
        
        # Determinar si las herramientasestan actualizadas
        $toolsStatus = $vm.ExtensionData.Guest.ToolsStatus
        $toolsVersionStatus = $vm.ExtensionData.Guest.ToolsVersionStatus
        
        $estaActualizada = if (
            ($toolsStatus -eq "toolsOk") -and 
            ($toolsVersionStatus -ne "guestToolsNeedUpgrade")
        ) {
            "Si"
        } else {
            "No"
        }
        
        # Determinar el estado descriptivo
        $estadoDescriptivo = switch ($toolsStatus) {
            "toolsOk" { 
                if ($toolsVersionStatus -eq "guestToolsNeedUpgrade") {
                    "Funcionando - Actualizacion disponible"
                } else {
                    "Actualizada"
                }
            }
            "toolsOld" { "Desactualizada" }
            "toolsNotInstalled" { "No instalada" }
            "toolsNotRunning" { "Instalada pero no ejecutandose" }
            "toolsNotSupported" { "No compatible" }
            default { $toolsStatus }
        }
        
        # Determinar el tipo de SO para control especial
        $tipoSO = "Otro"
        $requiereControl = "No"
        
        if ($vm.Guest.OSFullName) {
            switch -Regex ($vm.Guest.OSFullName) {
                "Windows.*2003|Windows.*2008|Windows.*2008 R2" {
                    $tipoSO = "Windows Legacy"
                    $requiereControl = "Si"
                }
                "Windows" {
                    $tipoSO = "Windows"
                }
                "Linux|Ubuntu|CentOS|Red Hat|SUSE|Debian" {
                    $tipoSO = "Linux"
                }
                "VMware" {
                    $tipoSO = "VMware Appliance"
                }
                default {
                    $tipoSO = "Otro/Desconocido"
                }
            }
        }
        
        # Crear objeto con informacion completa
        $vmInfo = [PSCustomObject]@{
            Nombre_VM            = $vm.Name
            Host_ESXi            = $vm.VMHost.Name
            Cluster              = $mapeoClusters[$vm.VMHost.Name]
            Sistema_Operativo    = if ($vm.Guest.OSFullName) { $vm.Guest.OSFullName } else { "SO no detectado" }
            Tipo_SO              = $tipoSO
            Actualizada          = $estaActualizada
            Estado_Detallado     = $estadoDescriptivo
            Estado_Herramientas  = $toolsStatus
            Version_Herramientas = $vm.ExtensionData.Guest.ToolsVersion
            Tamanio_TotalGB      = [math]::Round($tamanoTotalGB, 2)
            RequiereControl      = $requiereControl
            Comentarios          = @(
                if ($tamanoTotalGB -gt 2048) { "Mas de 2TB" }
                if ($tieneDiscosFisicos.Count -gt 0) { "Discos fisicos" }
                if ($toolsStatus -eq "toolsNotInstalled") { "Sin VMware Tools" }
                if ($toolsStatus -eq "toolsNotRunning") { "Tools no ejecutandose" }
                if (-not $vm.Guest.OSFullName) { "SO no detectado" }
            ) -join " | "
        }
        
        $vmInfo
    }
    
    # Generar estadisticas
    $vmsActualizadas = ($reporteVMs | Where-Object { $_.Actualizada -eq "Si" }).Count
    $vmsPendientes = ($reporteVMs | Where-Object { $_.Actualizada -eq "No" }).Count
    
    # Mostrar resumen
    Escribir-Log ""
    Escribir-Log "=== RESUMEN ==="
    Escribir-Log "Total VMs analizadas (todos los SO): $($reporteVMs.Count)"
    Escribir-Log "VMs con herramientas actualizadas: $vmsActualizadas"
    Escribir-Log "VMs con herramientas pendientes: $vmsPendientes"
    Escribir-Log ""
    
    # Estadisticas por tipo de SO
    Escribir-Log "=== DISTRIBUCION POR TIPO DE SO ==="
    $reporteVMs | Group-Object -Property Tipo_SO | Sort-Object Count -Descending | ForEach-Object {
        Escribir-Log "$($_.Name): $($_.Count) VMs"
    }
    Escribir-Log ""
    
    # Mostrar tabla en consola (primeras 20 VMs para no saturar)
    if ($reporteVMs.Count -gt 0) {
        Escribir-Log "Vista previa (primeras 20 VMs):"
        $reporteVMs | Select-Object -First 20 | Format-Table -AutoSize -Property Nombre_VM, Cluster, Tipo_SO, Actualizada, Estado_Detallado, Tamanio_TotalGB, RequiereControl, Comentarios
        
        # Exportar reporte completo con manejo de errores
        try {
            $reporteVMs | Export-Csv -Path $rutaReporte -NoTypeInformation -Encoding UTF8 -Delimiter ";"
            Escribir-Log "Reporte completo generado: $rutaReporte"
        }
        catch {
            # Si falla, intentar guardar en la carpeta temporal del usuario
            $rutaAlternativa = "$env:TEMP\TodasVMs_TodosSO_$($vCenterServer)_$($fechaActual)_$($horaActual).csv"
            try {
                $reporteVMs | Export-Csv -Path $rutaAlternativa -NoTypeInformation -Encoding UTF8 -Delimiter ";"
                Escribir-Log "Reporte guardado en ubicacion alternativa: $rutaAlternativa"
            }
            catch {
                Escribir-Log "ERROR: No se pudo guardar el archivo CSV. Error: $($_.Exception.Message)"
            }
        }
        
        # Mostrar estadisticas por estado
        Escribir-Log ""
        Escribir-Log "=== ESTADISTICAS POR ESTADO ==="
        $reporteVMs | Group-Object -Property Estado_Detallado | Sort-Object Count -Descending | ForEach-Object {
            Escribir-Log "$($_.Name): $($_.Count) VMs"
        }
        
        # Mostrar VMs que requieren control especial
        $vmsControlEspecial = $reporteVMs | Where-Object { $_.RequiereControl -eq "Si" }
        if ($vmsControlEspecial.Count -gt 0) {
            Escribir-Log ""
            Escribir-Log "WARNING: VMs que requieren control especial (Windows 2003/2008): $($vmsControlEspecial.Count)"
        }
        
        # Mostrar VMs con discos grandes o fisicos
        $vmsEspeciales = $reporteVMs | Where-Object { $_.Comentarios -ne "" }
        if ($vmsEspeciales.Count -gt 0) {
            Escribir-Log ""
            Escribir-Log "INFO: VMs con consideraciones especiales: $($vmsEspeciales.Count)"
            $vmsEspeciales | Select-Object Nombre_VM, Tipo_SO, Comentarios | Format-Table -AutoSize
        }
    }
    else {
        Escribir-Log "No se encontraron VMs encendidas."
    }
}
catch {
    Escribir-Log "ERROR: $($_.Exception.Message)"
    Escribir-Log "Detalles: $($_.ScriptStackTrace)"
}
finally {
    # Desconexion
    if ($conexionVC) {
        Disconnect-VIServer -Server $conexionVC -Confirm:$false -ErrorAction SilentlyContinue
        Escribir-Log "Desconectado del vCenter."
    }
    Escribir-Log "Proceso completado."
}

Write-Host "Ejecucion finalizada correctamente." -ForegroundColor Green
Read-Host -Prompt "Presiona ENTER para cerrar esta ventana"