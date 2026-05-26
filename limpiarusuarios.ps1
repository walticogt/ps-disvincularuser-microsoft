<#
.SYNOPSIS
    Elimina rastros de cuentas Microsoft, Workplace Join, WAM, perfiles Edge,
    fotos de usuario, credenciales y caches de identidad del equipo.

.DESCRIPTION
    Limpieza profunda para deshacer vinculos heredados de cuentas previas:
      - Workplace Join (Azure AD / Microsoft 365 corporativo)
      - WAM default account (cuentas Microsoft personales cacheadas)
      - IdentityCRL (HKCU + HKU\.DEFAULT + HKLM)
      - IdentityStore LogonCache / Providers
      - Avatar / user tile del usuario en pantalla de login
      - Credenciales del Credential Manager (MicrosoftAccount, WindowsLive)
      - Caches: TokenBroker, OneAuth, ConnectedDevicesPlatform, AAD broker
      - Perfil completo de Microsoft Edge
      - Certificados MS-Organization-Access (Workplace Join)
      - Rastros por terminos (email/usuario) en registro y archivos
    Opcionalmente desactiva los servicios wlidsvc y TokenBroker para impedir
    que el sistema regenere los caches al re-arrancar.

.PARAMETER Terminos
    Lista de cadenas a buscar y eliminar del registro y archivos.
    Usa identificadores especificos (emails completos, usernames unicos) - NO
    uses dominios genericos como "yahoo" o "gmail" porque borrarian
    configuraciones built-in de Office (AutoDiscover de Outlook para IMAP).
    Default: walticogt@yahoo.com, walticogt, ohuanca@contraloria.gob.pe, ohuanca, oscar.?huanca

.PARAMETER UsuarioLocal
    Nombre del usuario local cuyas trazas se limpian. Default: Administrador

.PARAMETER DesactivarServicios
    Si se especifica, deja wlidsvc y TokenBroker en estado Disabled (impide
    regeneracion permanente). Sin este flag, los deja en Manual.
    Aviso: con Disabled, Microsoft Store / sync Edge / Outlook MSA no funcionan.

.PARAMETER Reiniciar
    Si se especifica, reinicia el equipo al terminar.

.EXAMPLE
    .\limpiarusuarios.ps1
    Limpia con los terminos por defecto, deja servicios en Manual.

.EXAMPLE
    .\limpiarusuarios.ps1 -DesactivarServicios -Reiniciar
    Limpieza maxima: deshabilita servicios y reinicia.

.EXAMPLE
    .\limpiarusuarios.ps1 -Terminos "juan.perez@empresa\.com","juan\.perez"
    Limpia rastros de otro email/usuario. NOTA: usa identificadores especificos,
    no dominios genericos (ej. "empresa.com" puede afectar otras configuraciones).

.PARAMETER ExcluirRutas
    Rutas del registro a saltar en la busqueda exhaustiva (paso 9).
    Default protege: Office ClickToRun, AutoDiscover Outlook, WindowsSearch.

.NOTES
    Debe ejecutarse como Administrador.
    No requiere conexion a internet.
    Idempotente: puede ejecutarse multiples veces sin error.
#>
[CmdletBinding()]
param(
    [string[]]$Terminos = @("walticogt@yahoo\.com","walticogt","ohuanca@contraloria\.gob\.pe","ohuanca","oscar.?huanca"),
    [string[]]$ExcluirRutas = @(
        "\\Office\\ClickToRun\\REGISTRY",
        "\\Outlook\\AutoDiscover",
        "\\WindowsSearch\\",
        "\\AppCompatFlags\\"
    ),
    [string]$UsuarioLocal = "Administrador",
    [switch]$DesactivarServicios,
    [switch]$Reiniciar
)

# ============================================================
#  Helpers
# ============================================================
$script:errores = 0
function Write-Step($msg) { Write-Host "`n=== $msg ===" -ForegroundColor Cyan }
function Write-Ok($msg)   { Write-Host "[OK] $msg" -ForegroundColor Green }
function Write-Warn2($msg){ Write-Host "[!]  $msg" -ForegroundColor Yellow }
function Write-Err($msg)  { Write-Host "[X]  $msg" -ForegroundColor Red; $script:errores++ }
function Test-Admin {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    $p  = New-Object Security.Principal.WindowsPrincipal($id)
    return $p.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}
function Remove-RegSafe($path) {
    if (Test-Path $path) {
        try { Remove-Item -Path $path -Recurse -Force -ErrorAction Stop; Write-Ok "Borrado: $path" }
        catch { Write-Warn2 "No se pudo borrar $path : $($_.Exception.Message)" }
    }
}
function Remove-PathSafe($path) {
    if (Test-Path $path) {
        try { Remove-Item -Path $path -Recurse -Force -ErrorAction Stop; Write-Ok "Borrado: $path" }
        catch { Write-Warn2 "Parcial: $path ($($_.Exception.Message))" }
    }
}

# ============================================================
#  Pre-requisitos
# ============================================================
if (-not (Test-Admin)) {
    Write-Err "Este script requiere PowerShell como Administrador."
    exit 1
}

$user = Get-LocalUser -Name $UsuarioLocal -ErrorAction SilentlyContinue
if (-not $user) {
    Write-Err "Usuario local '$UsuarioLocal' no existe."
    exit 1
}
$mySID = $user.SID.Value
$regex = ($Terminos -join "|")
$regexExcluir = ($ExcluirRutas -join "|")

Write-Host "`n========================================" -ForegroundColor Magenta
Write-Host "  LIMPIADOR DE RASTROS DE CUENTAS" -ForegroundColor Magenta
Write-Host "========================================" -ForegroundColor Magenta
Write-Host "Usuario      : $UsuarioLocal ($mySID)"
Write-Host "Terminos     : $($Terminos -join ', ')"
Write-Host "Servicios    : $(if ($DesactivarServicios) {'Disabled'} else {'Manual'})"
Write-Host "Reinicio     : $(if ($Reiniciar) {'SI'} else {'NO'})"

# ============================================================
#  1. Cerrar procesos que mantienen handles
# ============================================================
Write-Step "1. Cerrando procesos que mantienen caches"
$procs = @("msedge","OneDrive","Teams","WINWORD","EXCEL","OUTLOOK","POWERPNT","olk",
           "RuntimeBroker","SearchApp","StartMenuExperienceHost","SystemSettings",
           "taskhostw","dllhost")
Get-Process -Name $procs -ErrorAction SilentlyContinue | ForEach-Object {
    try { $_ | Stop-Process -Force -ErrorAction Stop; Write-Ok "Cerrado: $($_.ProcessName)" } catch {}
}

# ============================================================
#  2. Salir de Workplace Join
# ============================================================
Write-Step "2. Salir de Workplace Join / AAD"
& dsregcmd /leave 2>&1 | Out-Null
Write-Ok "dsregcmd /leave ejecutado"

# ============================================================
#  3. Detener servicios de identidad
# ============================================================
Write-Step "3. Deteniendo servicios wlidsvc + TokenBroker"
Stop-Service -Name "wlidsvc" -Force -ErrorAction SilentlyContinue
Stop-Service -Name "TokenBroker" -Force -ErrorAction SilentlyContinue
Stop-Service -Name "OneSyncSvc*" -Force -ErrorAction SilentlyContinue
Write-Ok "Servicios detenidos"

# ============================================================
#  4. Borrar credenciales Microsoft del Credential Manager
# ============================================================
Write-Step "4. Borrando credenciales Microsoft"
$count = 0
cmdkey /list | Select-String "Destino:" | ForEach-Object {
    $target = ($_ -replace ".*Destino:\s*","").Trim()
    if ($target -match "Microsoft|WindowsLive|virtualapp|SSO_POP|AAD|$regex") {
        cmdkey /delete:$target 2>&1 | Out-Null
        Write-Ok "Cred borrada: $target"
        $count++
    }
}
if ($count -eq 0) { Write-Ok "Sin credenciales que borrar" }

# ============================================================
#  5. Borrar certificados de Workplace Join
# ============================================================
Write-Step "5. Borrando certificados MS-Organization-Access"
@("Cert:\CurrentUser\My","Cert:\LocalMachine\My") | ForEach-Object {
    Get-ChildItem $_ -ErrorAction SilentlyContinue |
        Where-Object { $_.Issuer -match "MS-Organization-Access|Workplace" } |
        ForEach-Object {
            try {
                Remove-Item -Path "$($_.PSParentPath)\$($_.Thumbprint)" -Force -DeleteKey -ErrorAction Stop
                Write-Ok "Cert borrado: $($_.Thumbprint)"
            } catch { Write-Warn2 "No se pudo borrar cert $($_.Thumbprint)" }
        }
}

# ============================================================
#  6. Borrar IdentityCRL + IdentityStore (HKCU/HKU/HKLM)
# ============================================================
Write-Step "6. Borrando IdentityCRL e IdentityStore"
$msaProvider = "{D7F9888F-E3FC-49b0-9EA6-A85B5F392A4F}"  # GUID provider MicrosoftAccount
Remove-RegSafe "Registry::HKEY_USERS\$mySID\SOFTWARE\Microsoft\IdentityCRL"
Remove-RegSafe "Registry::HKEY_USERS\.DEFAULT\SOFTWARE\Microsoft\IdentityCRL"
Remove-RegSafe "HKLM:\SOFTWARE\Microsoft\IdentityCRL"
Remove-RegSafe "HKLM:\SOFTWARE\Microsoft\IdentityStore\LogonCache\$($msaProvider.Trim('{}'))"
Remove-RegSafe "HKLM:\SOFTWARE\Microsoft\IdentityStore\Cache"
Remove-RegSafe "HKLM:\SOFTWARE\Microsoft\IdentityStore\Providers\$msaProvider"
Remove-RegSafe "Registry::HKEY_USERS\$mySID\SOFTWARE\Microsoft\Windows\CurrentVersion\UnifiedConsent"

# Workplace Join keys
Remove-RegSafe "HKCU:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Workplace Join"
Remove-RegSafe "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Workplace Join"
Remove-RegSafe "HKLM:\SYSTEM\CurrentControlSet\Control\CloudDomainJoin\JoinInfo"

# ============================================================
#  7. Borrar avatar / user tile
# ============================================================
Write-Step "7. Borrando avatar del usuario"
Remove-RegSafe "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\AccountPicture\Users\$mySID"
Remove-PathSafe "C:\Users\Public\AccountPictures\$mySID"

# Limpiar .dat residuales (incluyendo cualquier nombre que matchee terminos)
Get-ChildItem "C:\ProgramData\Microsoft\User Account Pictures" -Filter "*.dat" -Force -ErrorAction SilentlyContinue |
    Where-Object { $_.BaseName -eq $UsuarioLocal -or $_.BaseName -match $regex -or $_.BaseName -eq "defaultuser0" -or $_.BaseName -eq "user" } |
    ForEach-Object {
        Remove-Item $_.FullName -Force -ErrorAction SilentlyContinue
        Write-Ok "Borrado .dat: $($_.Name)"
    }

# ============================================================
#  8. Limpiar caches de archivos
# ============================================================
Write-Step "8. Limpiando caches en perfil del usuario"
$cacheRoots = @(
    "$env:LOCALAPPDATA\Packages\Microsoft.AAD.BrokerPlugin_cw5n1h2txyewy",
    "$env:LOCALAPPDATA\Microsoft\TokenBroker",
    "$env:LOCALAPPDATA\Microsoft\IdentityCache",
    "$env:LOCALAPPDATA\Microsoft\OneAuth",
    "$env:LOCALAPPDATA\Microsoft\Edge\User Data",
    "$env:LOCALAPPDATA\Microsoft\Windows\WebCache",
    "$env:LOCALAPPDATA\Microsoft\Office\16.0\Licensing",
    "$env:LOCALAPPDATA\Microsoft\OneDrive\settings\Personal",
    "$env:LOCALAPPDATA\Microsoft\OneDrive\settings\Business1",
    "C:\Windows\System32\config\systemprofile\AppData\Local\Microsoft\IdentityCRL",
    "C:\Windows\System32\config\systemprofile\AppData\Local\Microsoft\TokenBroker"
)
foreach ($p in $cacheRoots) { Remove-PathSafe $p }

# ConnectedDevicesPlatform: preservar L.* (local) y CDPGlobalSettings, borrar el resto
$cdp = "$env:LOCALAPPDATA\ConnectedDevicesPlatform"
if (Test-Path $cdp) {
    Get-ChildItem $cdp -Force | Where-Object {
        $_.Name -notmatch "^L\.|^CDPGlobalSettings|^Connected Devices"
    } | ForEach-Object {
        Remove-Item $_.FullName -Force -Recurse -ErrorAction SilentlyContinue
        Write-Ok "CDP borrado: $($_.Name)"
    }
}

# ============================================================
#  9. Busqueda exhaustiva por terminos
# ============================================================
Write-Step "9. Buscando y borrando rastros por terminos: $regex"
$basesRegistro = @(
    "Registry::HKEY_USERS\$mySID\SOFTWARE\Microsoft",
    "Registry::HKEY_USERS\.DEFAULT\SOFTWARE\Microsoft",
    "HKLM:\SOFTWARE\Microsoft\Office",
    "HKLM:\SOFTWARE\Microsoft\Account",
    "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Authentication"
)
$borrados = 0
foreach ($base in $basesRegistro) {
    if (-not (Test-Path $base)) { continue }
    Get-ChildItem -Path $base -Recurse -ErrorAction SilentlyContinue | ForEach-Object {
        $key = $_
        # Saltar rutas excluidas (config built-in de Office, AutoDiscover, etc.)
        if ($key.Name -match $regexExcluir) { return }
        try {
            if ($key.Name -match $regex) {
                Remove-Item -Path $key.PSPath -Recurse -Force -ErrorAction Stop
                Write-Ok "KEY borrada: $($key.Name)"
                $script:borrados++
                return
            }
            $props = Get-ItemProperty -Path $key.PSPath -ErrorAction SilentlyContinue
            if ($props) {
                $props.PSObject.Properties |
                    Where-Object { $_.Name -notmatch "^PS" -and ($_.Value | Out-String) -match $regex } |
                    ForEach-Object {
                        Remove-ItemProperty -Path $key.PSPath -Name $_.Name -Force -ErrorAction SilentlyContinue
                        Write-Ok "VALUE borrado: $($key.Name)\$($_.Name)"
                        $script:borrados++
                    }
            }
        } catch {}
    }
}
Write-Host "Total entradas borradas: $borrados"

# Archivos por nombre
Write-Step "9b. Buscando archivos por terminos en perfil"
$ext = @("*.json","*.xml","*.dat","*.cdp","*.tbres","*.txt","*.config")
Get-ChildItem -Path "$env:LOCALAPPDATA","$env:APPDATA" -Include $ext -Recurse -File -ErrorAction SilentlyContinue |
    Where-Object { $_.Name -match $regex } | ForEach-Object {
        try { Remove-Item -Path $_.FullName -Force -ErrorAction Stop; Write-Ok "Archivo: $($_.FullName)" } catch {}
    }

# ============================================================
#  10. Cache LogonUI (ultimo usuario en login screen)
# ============================================================
Write-Step "10. Limpiando cache LogonUI"
$logonUI = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Authentication\LogonUI"
if (Test-Path $logonUI) {
    Set-ItemProperty -Path $logonUI -Name "LastLoggedOnDisplayName" -Value "" -ErrorAction SilentlyContinue
    Set-ItemProperty -Path $logonUI -Name "LastLoggedOnUser" -Value ".\$UsuarioLocal" -ErrorAction SilentlyContinue
    Set-ItemProperty -Path $logonUI -Name "LastLoggedOnSAMUser" -Value ".\$UsuarioLocal" -ErrorAction SilentlyContinue
    Write-Ok "LogonUI normalizado"
}

# ============================================================
#  11. Estado de servicios final
# ============================================================
Write-Step "11. Configurando estado final de servicios"
if ($DesactivarServicios) {
    sc.exe config wlidsvc start= disabled | Out-Null
    sc.exe config TokenBroker start= disabled | Out-Null
    sc.exe triggerinfo wlidsvc delete 2>&1 | Out-Null
    sc.exe triggerinfo TokenBroker delete 2>&1 | Out-Null
    Write-Ok "wlidsvc y TokenBroker -> Disabled (sin triggers)"
    Write-Warn2 "Microsoft Store, sync Edge y Outlook con MSA NO funcionaran."
    Write-Warn2 "Reactivar con: sc.exe config wlidsvc start= demand"
} else {
    sc.exe config wlidsvc start= demand | Out-Null
    sc.exe config TokenBroker start= demand | Out-Null
    Write-Ok "wlidsvc y TokenBroker -> Manual (demand-start)"
}

# ============================================================
#  12. Verificacion final
# ============================================================
Write-Step "12. Verificacion"
Get-Service wlidsvc,TokenBroker | Format-Table Name,Status,StartType
& dsregcmd /status | Select-String "AzureAdJoined|WorkplaceJoined|WamDefault|IsDeviceJoined"

$creds = cmdkey /list | Select-String "Microsoft|Live|$regex"
if ($creds) {
    Write-Warn2 "Credenciales restantes:"
    $creds | ForEach-Object { Write-Host "  $_" }
} else { Write-Ok "Credential Manager limpio de cuentas MSA" }

$restos = @()
@("Registry::HKEY_USERS\$mySID\SOFTWARE\Microsoft\IdentityCRL",
  "HKLM:\SOFTWARE\Microsoft\IdentityCRL",
  "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\AccountPicture\Users\$mySID") | ForEach-Object {
    if (Test-Path $_) { $restos += $_ }
}
if ($restos.Count -eq 0) {
    Write-Ok "CERO rastros - limpieza confirmada"
} else {
    Write-Warn2 "Rastros que reaparecieron (probablemente al detener servicios):"
    $restos | ForEach-Object { Write-Host "  $_" }
}

Write-Host "`n========================================" -ForegroundColor Magenta
Write-Host "  Errores no fatales: $script:errores" -ForegroundColor Magenta
Write-Host "  REINICIA el equipo para que el cambio sea visible en pantalla de login." -ForegroundColor Yellow
Write-Host "========================================" -ForegroundColor Magenta

if ($Reiniciar) {
    Write-Host "`nReiniciando en 10 segundos... (Ctrl+C para cancelar)" -ForegroundColor Yellow
    Start-Sleep -Seconds 10
    Restart-Computer -Force
}
