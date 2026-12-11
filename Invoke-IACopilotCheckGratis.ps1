<#
.SYNOPSIS
    Comprobación gratuita IA y Copilot en Microsoft 365: qué podría mostrar la IA a quien no debe y qué apps de IA
    están conectadas a los datos de la empresa.

.DESCRIPTION
    Script de SOLO LECTURA de Baluarte IT. No modifica ninguna configuración del tenant. Se conecta a Microsoft
    Graph con permisos de lectura y revisa 5 puntos clave antes de usar Copilot u otras herramientas de IA:
      IA-01  Nivel de compartición externa de SharePoint y OneDrive
      IA-06  Equipos de Teams y grupos de Microsoft 365 públicos
      IA-08  Invitados sin actividad
      IA-11  Apps de IA y de grabación de reuniones conectadas ("IA en la sombra")
      IA-12  Autorización de apps reservada a los administradores
    Genera un informe HTML, un resumen CSV, los detalles y un inventario de apps de terceros, y compara con la
    ejecución anterior.

    El kit completo "IA y Copilot sin sustos" revisa 23 puntos (enlaces abiertos en el registro de auditoría,
    uso de Copilot, etiquetas, DLP, retención...) e incluye informe para la dirección, política de uso de IA,
    formación para la plantilla y guía paso a paso: https://baluarteit.github.io/ia-copilot/

.PARAMETER OutputPath
    Carpeta donde se guardan los informes. Usa siempre la misma para que el script compare con el anterior.

.PARAMETER UserPrincipalName
    Cuenta con la que iniciar sesión (por ejemplo, lector@empresa.es).

.PARAMETER DiasInactividad
    Días sin inicio de sesión a partir de los cuales un invitado se considera inactivo. Por defecto, 90.

.PARAMETER InformeAnterior
    Carpeta de un informe anterior (o su Resumen.csv) con la que comparar.

.PARAMETER SinComparar
    No comparar con ningún informe anterior.

.EXAMPLE
    ./Invoke-IACopilotCheckGratis.ps1 -UserPrincipalName lector@empresa.es -OutputPath C:\IA\Informes

.NOTES
    Requisitos: PowerShell 7.2 o superior y los módulos Microsoft.Graph.Authentication, Microsoft.Graph.Users y
    Microsoft.Graph.Identity.DirectoryManagement. Rol recomendado: Lector global (Global Reader). La primera vez,
    un administrador global debe aceptar los permisos de lectura.
    Versión: 1.0.0. Autor: Baluarte IT. Licencia MIT.
#>

[CmdletBinding()]
param(
    [string]$OutputPath = (Get-Location).Path,
    [string]$UserPrincipalName,
    [ValidateRange(1, 3650)]
    [int]$DiasInactividad = 90,
    [string]$InformeAnterior,
    [switch]$SinComparar
)

$ErrorActionPreference = 'Stop'

# Versión gratuita: solo Microsoft Graph.
$SinExchange = $true
$SinSharePoint = $true
$SharePointAdminUrl = $null
$DiasHistorial = 180
$MaxRegistrosAuditoria = 20000

$Version = '1.0.0'
$PrefijoInforme = 'Informe-IA-Gratis-'
$TenantsMicrosoft = @('f8cdef31-a31e-4b4a-93e4-5f571e91255a', '72f988bf-86f1-41af-91ab-2d7cd011db47')

# Permisos de Microsoft Graph: todos de solo lectura.
$GraphScopesBasicos = @(
    'User.Read.All',
    'Directory.Read.All',
    'Policy.Read.All',
    'AuditLog.Read.All',
    'Reports.Read.All',
    'Organization.Read.All'
)
$GraphScopesKit = $GraphScopesBasicos + @(
    'Application.Read.All',
    'Group.Read.All',
    'SharePointTenantSettings.Read.All'
)
# Opcional: solo funciona con licencia de Microsoft Agent 365.
$GraphScopesOpcionales = @()
$GraphScopes = $GraphScopesKit + $GraphScopesOpcionales

$Resultados = [System.Collections.Generic.List[object]]::new()
$script:DetallesInforme = [ordered]@{}
$script:Evidencias = [ordered]@{}
$script:ErroresTecnicos = [System.Collections.Generic.List[string]]::new()
$script:Cifras = [ordered]@{}           # Cifras clave para el informe ejecutivo
$script:Inventario = @()                # Aplicaciones de terceros con acceso a datos (Inventario-IA.csv)
$script:Spo = $null                     # Configuración leída con el módulo de SharePoint Online
$MaxEnInforme = 10

# Aplicaciones de IA y de grabación de reuniones conocidas (se buscan en el nombre y el editor).
# Revisar y ampliar en cada versión.
$AppsIAConocidas = [ordered]@{
    'ChatGPT|OpenAI'                                                                          = 'Asistente de IA'
    'Claude|Anthropic'                                                                        = 'Asistente de IA'
    'Gemini'                                                                                  = 'Asistente de IA'
    'Perplexity'                                                                              = 'Asistente de IA'
    'Mistral|Le Chat'                                                                         = 'Asistente de IA'
    'DeepSeek'                                                                                = 'Asistente de IA'
    '\bPoe\b|\bGrok\b|\bxAI\b'                                                                = 'Asistente de IA'
    'Otter|Fireflies|Read\.?\s?ai|\btl;?dv\b|Fathom|Notta|\bGrain\b|Avoma|Sembly|MeetGeek'    = 'Grabación y transcripción de reuniones'
    'Bluedot|Tactiq|Supernormal|Krisp|\bJamie\b|Plaud|Granola|Circleback|Leexi|Noota|Fellow' = 'Grabación y transcripción de reuniones'
    'Grammarly|Jasper|Copy\.ai|Writesonic|Notion|DeepL|Superhuman|Shortwave|Gamma|\bTome\b'   = 'Escritura y productividad con IA'
    'Glean|Reclaim|Clockwise|Beautiful\.ai|Wordtune|QuillBot|Merlin|Monica|Sider|HyperWrite' = 'Escritura y productividad con IA'
}

# Permisos delegados que dan acceso al contenido (correo, archivos, calendario, chats, reuniones).
$PatronPermisoSensible = '^(Mail\.|Files\.|Sites\.|AllSites\.|MyFiles\.|Calendars\.|Notes\.|Chat\.|ChatMessage\.|ChannelMessage\.|OnlineMeeting|OnlineMeetingTranscript|OnlineMeetingRecording|OnlineMeetingArtifact|CallRecordings|Contacts\.|Tasks\.|EWS\.|EAS\.|IMAP\.|POP\.|SMTP\.|full_access_as_user)'

# ---------------------------------------------------------------------------
# Utilidades (comunes con el kit ENS)
# ---------------------------------------------------------------------------

function Add-Detalle {
    param([Parameter(Mandatory)][string]$Id, [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Elementos)
    if ($Elementos.Count -gt 0) { $script:DetallesInforme[$Id] = $Elementos }
}

function Format-Lista {
    param([string[]]$Elementos, [string]$Id)
    if (-not $Elementos -or $Elementos.Count -eq 0) { return '' }
    $texto = ($Elementos | Select-Object -First $MaxEnInforme) -join ', '
    if ($Elementos.Count -gt $MaxEnInforme) { $texto += " y $($Elementos.Count - $MaxEnInforme) más (lista completa en detalle-$Id.csv)" }
    return $texto + '.'
}

function Format-Fecha {
    param($Fecha)
    if ($Fecha -is [datetime]) { return $Fecha.ToString('yyyy-MM-dd') }
    if ($Fecha) { try { return ([datetime]$Fecha).ToString('yyyy-MM-dd') } catch { } }
    return $Fecha
}

function Format-Num {
    param([int]$N, [string]$Singular, [string]$Plural)
    if ($N -eq 1) { return "1 $Singular" }
    return "$N $Plural"
}

function Get-UltimoInicio {
    param($Usuario)
    $ultimo = $null
    if ($Usuario.PSObject.Properties['SignInActivity'] -and $Usuario.SignInActivity) {
        $ultimo = $Usuario.SignInActivity.LastSignInDateTime
        $noInt = $Usuario.SignInActivity.LastNonInteractiveSignInDateTime
        if ($noInt -and (-not $ultimo -or $noInt -gt $ultimo)) { $ultimo = $noInt }
    }
    return $ultimo
}

function Add-Resultado {
    param(
        [Parameter(Mandatory)][string]$Id,
        [Parameter(Mandatory)][string]$Medida,
        [Parameter(Mandatory)][string]$Control,
        [Parameter(Mandatory)]
        [ValidateSet('Cumple', 'Parcial', 'No cumple', 'Revisión manual', 'Informativo', 'No disponible', 'No evaluado', 'Error')]
        [string]$Estado,
        [Parameter(Mandatory)][string]$Evidencia,
        [string]$Recomendacion = ''
    )
    $Resultados.Add([pscustomobject]@{
        Id            = $Id
        Area          = $Areas[$Id]
        Medida        = $Medida
        Control       = $Control
        Estado        = $Estado
        Evidencia     = $Evidencia
        Recomendacion = $Recomendacion
    })
}

function Get-MensajeError {
    param($ErrorRecord)
    $msg = $ErrorRecord.Exception.Message
    $donde = $ErrorRecord.InvocationInfo
    $pila = @(Get-PSCallStack)
    $llamante = if ($pila.Count -gt 2 -and $pila[1].FunctionName -eq 'Add-NoDisponible') { $pila[2].FunctionName } elseif ($pila.Count -gt 1) { $pila[1].FunctionName } else { 'script' }
    $detalle = if ($ErrorRecord.ErrorDetails -and $ErrorRecord.ErrorDetails.Message) { ' | ' + (($ErrorRecord.ErrorDetails.Message -replace '\s+', ' ').Trim()) } else { '' }
    if ($detalle.Length -gt 600) { $detalle = $detalle.Substring(0, 600) + '...' }
    $script:ErroresTecnicos.Add(('{0}  {1} (línea {2}): {3}{4}' -f (Get-Date -Format 'HH:mm:ss'), $llamante, $donde.ScriptLineNumber, $msg, $detalle))
    if ($msg -match 'Premium|P1|P2|license|licen') {
        return 'La licencia del tenant no incluye esta información.'
    }
    if ($msg -match 'Authorization_RequestDenied|Forbidden|403|Insufficient privileges|not have the required|UnauthorizedAccess|is not recognized as a name of a cmdlet') {
        return 'Permisos insuficientes. Ejecuta el script con el rol Lector global (y Lectores de auditoría para el registro de auditoría) y acepta los permisos de lectura.'
    }
    return "Error al consultar: $msg"
}

function Add-NoDisponible {
    param($Id, $Medida, $Control, $ErrorRecord, [string]$Sugerencia = '')
    $msg = Get-MensajeError $ErrorRecord
    $estado = if ($msg -like 'La licencia*' -or $msg -like 'Permisos*') { 'No disponible' } else { 'Error' }
    Add-Resultado $Id $Medida $Control $estado $msg $Sugerencia
}

function Save-Evidencia {
    param([string]$Nombre, $Objeto)
    if ($null -ne $Objeto) { $script:Evidencias[$Nombre] = $Objeto }
}

function Invoke-GraphGet {
    # GET a Microsoft Graph con paginación. Devuelve los elementos de "value" o el objeto si no es una colección.
    param([Parameter(Mandatory)][string]$Uri, [hashtable]$Headers)
    $siguiente = $Uri
    $hayValue = $false
    while ($siguiente) {
        $p = @{ Method = 'GET'; Uri = $siguiente; OutputType = 'PSObject' }
        if ($Headers) { $p.Headers = $Headers }
        $r = Invoke-MgGraphRequest @p
        if ($r.PSObject.Properties['value']) {
            $hayValue = $true
            foreach ($x in @($r.value)) { $x }
            $siguiente = if ($r.PSObject.Properties['@odata.nextLink']) { $r.'@odata.nextLink' } else { $null }
        }
        else {
            if (-not $hayValue) { $r }
            $siguiente = $null
        }
    }
}

function Get-Prop {
    param($Objeto, [string]$Nombre)
    if ($null -eq $Objeto) { return $null }
    $p = $Objeto.PSObject.Properties[$Nombre]
    if ($p) { return $p.Value }
    return $null
}

function Test-Modulos {
    $necesarios = @('Microsoft.Graph.Authentication', 'Microsoft.Graph.Users', 'Microsoft.Graph.Identity.DirectoryManagement')
    if (-not $SinExchange) { $necesarios += 'ExchangeOnlineManagement' }
    $faltan = @($necesarios | Where-Object { -not (Get-Module -ListAvailable -Name $_) })
    if ($faltan.Count -gt 0) {
        Write-Host ''
        Write-Host 'Faltan estos módulos de PowerShell:' -ForegroundColor Yellow
        $faltan | ForEach-Object { Write-Host "  - $_" }
        Write-Host ''
        Write-Host 'Instálalos con:' -ForegroundColor Yellow
        Write-Host "  Install-Module $($faltan -join ', ') -Scope CurrentUser"
        throw 'Módulos no instalados.'
    }
}

# Área de cada comprobación (para el informe y el resumen por áreas).
$Areas = @{
    'IA-01' = 'Documentos compartidos'; 'IA-02' = 'Documentos compartidos'; 'IA-03' = 'Documentos compartidos'
    'IA-04' = 'Documentos compartidos'; 'IA-05' = 'Documentos compartidos'; 'IA-06' = 'Documentos compartidos'
    'IA-07' = 'Documentos compartidos'; 'IA-08' = 'Invitados'; 'IA-09' = 'Invitados'
    'IA-10' = 'IA en la sombra'; 'IA-11' = 'IA en la sombra'; 'IA-12' = 'IA en la sombra'; 'IA-13' = 'IA en la sombra'
    'IA-14' = 'IA en la sombra'; 'IA-15' = 'IA en la sombra'
    'IA-16' = 'Copilot'; 'IA-17' = 'Copilot'; 'IA-18' = 'Copilot'; 'IA-19' = 'Copilot'
    'IA-20' = 'Protección de la información'; 'IA-21' = 'Protección de la información'
    'IA-22' = 'Protección de la información'; 'IA-23' = 'Protección de la información'
}

# ---------------------------------------------------------------------------
# Documentos compartidos (IA-01 a IA-07)
# ---------------------------------------------------------------------------

$script:SpSettings = $null
function Get-ConfigSharePoint {
    if ($null -eq $script:SpSettings) {
        $script:SpSettings = Invoke-GraphGet 'https://graph.microsoft.com/v1.0/admin/sharepoint/settings'
        Save-Evidencia 'sharepoint-configuracion' $script:SpSettings
    }
    return $script:SpSettings
}

function Test-IA01-ComparticionExterna {
    $id = 'IA-01'; $medida = 'RGPD art. 32'; $control = 'Nivel de compartición externa de SharePoint y OneDrive'
    try {
        $s = Get-ConfigSharePoint
        $nivel = Get-Prop $s 'sharingCapability'
        $txt = switch ($nivel) {
            'externalUserAndGuestSharing' { 'cualquiera con el vínculo (enlaces anónimos)' } 'externalUserSharingOnly' { 'invitados nuevos y existentes, con inicio de sesión' }
            'existingExternalUserSharingOnly' { 'solo invitados que ya existen en el directorio' } 'disabled' { 'solo personas de la organización' } default { $nivel }
        }
        $evidencia = "Compartición externa a nivel de organización: $txt."
        if ($nivel -eq 'externalUserAndGuestSharing') { Add-Resultado $id $medida $control 'No cumple' $evidencia 'Con enlaces "Cualquiera" un documento puede acabar fuera sin saber quién lo ve. Bájalo a "Invitados nuevos y existentes" en el centro de administración de SharePoint > Directivas > Uso compartido, o permite enlaces anónimos solo en sitios concretos y con caducidad.' }
        elseif ($nivel -eq 'externalUserSharingOnly') { Add-Resultado $id $medida $control 'Cumple' $evidencia 'Es el nivel recomendado: los externos tienen que identificarse. En los sitios con información confidencial, limita además la compartición a "solo organización".' }
        else { Add-Resultado $id $medida $control 'Cumple' $evidencia }
    }
    catch { Add-NoDisponible $id $medida $control $_ 'Revísalo a mano en el centro de administración de SharePoint > Directivas > Uso compartido.' }
}

$script:Auditoria = $null

$script:Grupos = $null
function Get-GruposM365 {
    if ($null -ne $script:Grupos) { return $script:Grupos }
    $sel = 'id,displayName,visibility,resourceProvisioningOptions,createdDateTime,mail'
    try {
        $script:Grupos = @(Invoke-GraphGet "https://graph.microsoft.com/v1.0/groups?`$filter=groupTypes/any(c:c eq 'Unified')&`$select=$sel&`$expand=owners(`$select=id)&`$top=999")
    }
    catch {
        if ($_.Exception.Message -match 'Forbidden|403|Authorization|Insufficient') { throw }
        $script:Grupos = @(Invoke-GraphGet "https://graph.microsoft.com/v1.0/groups?`$filter=groupTypes/any(c:c eq 'Unified')&`$select=$sel&`$top=999")
        foreach ($g in $script:Grupos) {
            $own = @(Invoke-GraphGet "https://graph.microsoft.com/v1.0/groups/$($g.id)/owners?`$select=id")
            $g | Add-Member -NotePropertyName owners -NotePropertyValue $own -Force
        }
    }
    return $script:Grupos
}

function Test-EsVivaEngageTodos {
    # Comunidades "All Company" de Viva Engage: son de toda la empresa por diseño.
    param([string]$Texto)
    return ($Texto -match '^(Deprecated - )?All Company$' -or $Texto -match '/sites/AllCompany\.' -or $Texto -match '^allcompany')
}

function Test-IA06-GruposPublicos {
    $id = 'IA-06'; $medida = 'RGPD art. 25'; $control = 'Equipos de Teams y grupos de Microsoft 365 públicos'
    try {
        $grupos = Get-GruposM365
        $pubTodos = @($grupos | Where-Object { $_.visibility -eq 'Public' })
        $engage = @($pubTodos | Where-Object { (Test-EsVivaEngageTodos $_.displayName) -or (Test-EsVivaEngageTodos "$($_.mail)") })
        $pub = @($pubTodos | Where-Object { $engage -notcontains $_ })
        $filas = @($pubTodos | ForEach-Object {
                [pscustomobject]@{ Nombre = $_.displayName; Tipo = $(if ($engage -contains $_) { 'Comunidad de Viva Engage para toda la empresa' } elseif (@($_.resourceProvisioningOptions) -contains 'Team') { 'Equipo de Teams' } else { 'Grupo de Microsoft 365' }); Correo = $_.mail; Creado = Format-Fecha $_.createdDateTime }
            } | Sort-Object Tipo, Nombre)
        $script:Cifras['GruposPublicos'] = $pub.Count
        Add-Detalle $id $filas
        $evidencia = "$(Format-Num $grupos.Count 'grupo o equipo' 'grupos o equipos'), de los que $(Format-Num $pub.Count 'es público' 'son públicos')."
        if ($pub.Count) { $evidencia += ' ' + (Format-Lista @($pub.displayName | Sort-Object) $id) }
        if ($engage.Count) { $evidencia += " No se cuentan las comunidades ""All Company"" de Viva Engage ($($engage.Count)), que son de toda la empresa por diseño: no publiques en ellas archivos internos." }
        if ($pub.Count -eq 0) { Add-Resultado $id $medida $control 'Cumple' $evidencia }
        else { Add-Resultado $id $medida $control 'Parcial' $evidencia 'Los archivos de un equipo público los puede abrir cualquier empleado, y Copilot los usa para responder a cualquiera. Haz privados los que tengan información interna (contratos, nóminas, clientes) y deja públicos solo los de información general.' }
    }
    catch { Add-NoDisponible $id $medida $control $_ }
}

# ---------------------------------------------------------------------------
# Invitados (IA-08 e IA-09)
# ---------------------------------------------------------------------------

function Test-IA08-InvitadosInactivos {
    $id = 'IA-08'; $medida = 'RGPD art. 32'; $control = "Invitados sin actividad en $DiasInactividad días"
    try {
        $props = 'id,userPrincipalName,mail,createdDateTime,accountEnabled'
        $sinActividad = $false
        try { $invitados = @(Get-MgUser -All -Filter "userType eq 'Guest'" -Property "$props,signInActivity" -ConsistencyLevel eventual -CountVariable total) }
        catch { $sinActividad = $true; $invitados = @(Get-MgUser -All -Filter "userType eq 'Guest'" -Property $props -ConsistencyLevel eventual -CountVariable total) }
        if ($invitados.Count -eq 0) { Add-Resultado $id $medida $control 'Cumple' 'No hay usuarios invitados en el tenant.'; return }
        $limite = (Get-Date).ToUniversalTime().AddDays(-$DiasInactividad)
        $filas = @(foreach ($g in $invitados) {
                $ultimo = if ($sinActividad) { $null } else { Get-UltimoInicio $g }
                [pscustomobject]@{
                    Correo       = if ($g.Mail) { $g.Mail } else { $g.UserPrincipalName }
                    Creado       = Format-Fecha $g.CreatedDateTime
                    UltimoInicio = if ($sinActividad) { 'No disponible' } elseif ($ultimo) { Format-Fecha $ultimo } else { 'Nunca' }
                    Inactivo     = (-not $sinActividad) -and ((-not $ultimo -and $g.CreatedDateTime -lt $limite) -or ($ultimo -and $ultimo -lt $limite))
                }
            })
        $inactivos = @($filas | Where-Object { $_.Inactivo })
        Add-Detalle $id @($filas | Sort-Object Inactivo, Creado -Descending)
        if ($sinActividad) { $evidencia = "$($filas.Count) invitados. Sin licencia Entra ID P1 no se puede saber cuáles siguen usando su acceso." }
        else {
            $evidencia = "$(Format-Num $filas.Count 'invitado' 'invitados'); $(Format-Num $inactivos.Count 'no ha iniciado' 'no han iniciado') sesión en $DiasInactividad días."
            if ($inactivos.Count -gt 0) { $evidencia += ' ' + (Format-Lista @($inactivos.Correo) $id) }
        }
        $estado = if ($inactivos.Count -eq 0 -and -not $sinActividad) { 'Cumple' } else { 'Parcial' }
        Add-Resultado $id $medida $control $estado $evidencia 'Un invitado con Copilot o con acceso a un equipo puede ver lo mismo que un empleado de ese equipo. Elimina los que ya no colaboran y revisa la lista cada trimestre.'
    }
    catch { Add-NoDisponible $id $medida $control $_ }
}

$script:AuthzPolicy = $null
function Get-DirectivaAutorizacion {
    if ($null -eq $script:AuthzPolicy) {
        $script:AuthzPolicy = @(Invoke-GraphGet 'https://graph.microsoft.com/v1.0/policies/authorizationPolicy') | Select-Object -First 1
        Save-Evidencia 'directiva-autorizacion' $script:AuthzPolicy
    }
    return $script:AuthzPolicy
}

# ---------------------------------------------------------------------------
# IA en la sombra
# ---------------------------------------------------------------------------

$script:CacheSp = @{}
function Get-ServicePrincipal {
    param([string]$Id)
    if (-not $script:CacheSp.ContainsKey($Id)) {
        $script:CacheSp[$Id] = Invoke-GraphGet "https://graph.microsoft.com/v1.0/servicePrincipals/$Id`?`$select=id,appId,displayName,appOwnerOrganizationId,publisherName,verifiedPublisher,homepage,servicePrincipalType"
    }
    return $script:CacheSp[$Id]
}

function Get-CategoriaIA {
    param([string]$Texto)
    foreach ($k in $AppsIAConocidas.Keys) { if ($Texto -match $k) { return $AppsIAConocidas[$k] } }
    return ''
}

function Test-EsMicrosoftOPropia {
    param($Sp)
    $owner = "$(Get-Prop $Sp 'appOwnerOrganizationId')"
    return ($owner -in $TenantsMicrosoft) -or ($owner -and $owner -eq $script:TenantId)
}

$script:AppsTerceros = $null
function Get-AppsTerceros {
    # Aplicaciones de terceros con permisos delegados concedidos (por usuarios o por un administrador para todos).
    if ($null -ne $script:AppsTerceros) { return $script:AppsTerceros }
    $grants = @(Invoke-GraphGet 'https://graph.microsoft.com/v1.0/oauth2PermissionGrants?$top=999')
    $porApp = @{}
    foreach ($g in $grants) {
        $sp = Get-ServicePrincipal $g.clientId
        if (-not $sp -or (Test-EsMicrosoftOPropia $sp)) { continue }
        if (-not $porApp.ContainsKey($g.clientId)) {
            $porApp[$g.clientId] = [pscustomobject]@{ Sp = $sp; Permisos = [System.Collections.Generic.HashSet[string]]::new(); Admin = $false; Usuarios = [System.Collections.Generic.HashSet[string]]::new() }
        }
        $e = $porApp[$g.clientId]
        foreach ($s in @("$($g.scope)".Split(' ', [System.StringSplitOptions]::RemoveEmptyEntries))) { [void]$e.Permisos.Add($s) }
        if ($g.consentType -eq 'AllPrincipals') { $e.Admin = $true } elseif ($g.principalId) { [void]$e.Usuarios.Add($g.principalId) }
    }
    $script:AppsTerceros = @(foreach ($e in $porApp.Values) {
            $sp = $e.Sp
            $vp = Get-Prop $sp 'verifiedPublisher'
            $editor = if ($vp -and (Get-Prop $vp 'displayName')) { Get-Prop $vp 'displayName' } elseif (Get-Prop $sp 'publisherName') { Get-Prop $sp 'publisherName' } else { '' }
            $sensibles = @($e.Permisos | Where-Object { $_ -match $PatronPermisoSensible } | Sort-Object)
            [pscustomobject]@{
                Aplicacion        = $sp.displayName
                Editor            = $editor
                EditorVerificado  = if ($vp -and (Get-Prop $vp 'displayName')) { 'Sí' } else { 'No' }
                Categoria         = $($c = Get-CategoriaIA "$($sp.displayName) $editor"; if ($c) { $c } else { 'Otra' })
                AccesoAContenido  = if ($sensibles.Count) { 'Sí' } else { 'No' }
                PermisosSensibles = $sensibles -join ' '
                Consentimiento    = if ($e.Admin) { 'Administrador (para todos)' } else { 'Usuarios' }
                Usuarios          = if ($e.Admin) { 'Todos' } else { "$($e.Usuarios.Count)" }
                TodosLosPermisos  = (@($e.Permisos) | Sort-Object) -join ' '
                AppId             = $sp.appId
                Web               = Get-Prop $sp 'homepage'
            }
        })
    Save-Evidencia 'apps-terceros-permisos-delegados' $script:AppsTerceros
    return $script:AppsTerceros
}

function Test-IA11-AppsIA {
    $id = 'IA-11'; $medida = 'AEPD decálogo IA'; $control = 'Apps de IA y de grabación de reuniones conectadas'
    try {
        $apps = @(Get-AppsTerceros | Where-Object Categoria -ne 'Otra')
        $graves = @($apps | Where-Object { $_.AccesoAContenido -eq 'Sí' -and $_.Consentimiento -eq 'Usuarios' })
        $script:Cifras['AppsIA'] = $apps.Count
        Add-Detalle $id @($apps | Sort-Object Categoria, Aplicacion)
        $grupos = @($apps | Group-Object Categoria | ForEach-Object { "$($_.Name): $($_.Count)" })
        $evidencia = if ($apps.Count) { "$(Format-Num $apps.Count 'app de IA conectada' 'apps de IA conectadas') ($($grupos -join '; ')). " + (Format-Lista @($apps | ForEach-Object { "$($_.Aplicacion) ($(if ($_.Usuarios -eq 'Todos') { 'todos los usuarios' } else { Format-Num ([int]$_.Usuarios) 'usuario' 'usuarios' }))" }) $id) } else { 'No se ha detectado ninguna app de IA o de grabación de reuniones conocida con permisos en el tenant.' }
        if ($graves.Count) { Add-Resultado $id $medida $control 'No cumple' $evidencia 'Hay empleados que han conectado apps de IA a su correo o sus archivos sin autorización (lo que la AEPD desaconseja). Decide cuáles se aprueban, retira el resto y recoge la decisión en la política de uso de IA. Si hay grabadoras de reuniones, informa a los asistentes externos.' }
        elseif ($apps.Count) { Add-Resultado $id $medida $control 'Parcial' $evidencia 'Las apps de IA aprobadas deben figurar en el inventario de herramientas de IA, con el responsable y los datos que tratan.' }
        else { Add-Resultado $id $medida $control 'Cumple' $evidencia 'La lista de apps conocidas no es exhaustiva: revisa también en Entra > Aplicaciones empresariales qué apps tienen permisos sobre los datos (el kit completo genera ese inventario).' }
    }
    catch { Add-NoDisponible $id $medida $control $_ }
}

function Test-IA12-ConsentimientoUsuarios {
    $id = 'IA-12'; $medida = 'AEPD decálogo IA'; $control = 'Autorización de apps reservada a los administradores'
    try {
        $a = Get-DirectivaAutorizacion
        $todas = @((Get-Prop (Get-Prop $a 'defaultUserRolePermissions') 'permissionGrantPoliciesAssigned') | Where-Object { $_ })
        $grants = @($todas | Where-Object { $_ -like 'ManagePermissionGrantsForSelf.*' })
        $evidencia = 'Directivas de consentimiento asignadas a los usuarios: ' + $(if ($grants.Count) { $grants -join ', ' } else { 'ninguna (los usuarios no pueden autorizar aplicaciones)' }) + '.'
        if ($grants.Count -eq 0) { Add-Resultado $id $medida $control 'Cumple' $evidencia }
        elseif (@($grants | Where-Object { $_ -like '*legacy*' }).Count -gt 0) { Add-Resultado $id $medida $control 'No cumple' $evidencia 'Cualquier usuario puede dar a una app de IA acceso permanente a su correo y sus archivos. Cámbialo en Entra > Aplicaciones empresariales > Consentimiento y permisos a "No permitir el consentimiento del usuario" y activa el flujo de solicitud de aprobación (Configuración de consentimiento del administrador).' }
        else { Add-Resultado $id $medida $control 'Parcial' $evidencia 'Los usuarios pueden autorizar permisos de bajo riesgo de editores verificados. Para controlar la IA en la sombra, lo más seguro es que solo autorice un administrador.' }
    }
    catch { Add-NoDisponible $id $medida $control $_ }
}

# ---------------------------------------------------------------------------
# Licencias
# ---------------------------------------------------------------------------

$script:CopilotSkus = @()
function Get-Licencias {
    $r = [pscustomobject]@{ Texto = 'No se pudieron leer'; Copilot = 0 }
    try {
        $skus = @(Get-MgSubscribedSku -All | Where-Object { $_.CapabilityStatus -eq 'Enabled' -and $_.PrepaidUnits.Enabled -gt 0 })
        Save-Evidencia 'licencias' ($skus | Select-Object SkuPartNumber, ConsumedUnits, @{ n = 'Compradas'; e = { $_.PrepaidUnits.Enabled } })
        $script:CopilotSkus = @($skus | Where-Object { $_.SkuPartNumber -match 'Copilot' -and $_.SkuPartNumber -notmatch 'Studio|CHAT' } | ForEach-Object { [pscustomobject]@{ Sku = $_.SkuPartNumber; Compradas = $_.PrepaidUnits.Enabled; Asignadas = $_.ConsumedUnits } })
        $r.Copilot = ($script:CopilotSkus | Measure-Object -Property Asignadas -Sum).Sum
        $principales = @($skus | Select-Object -First 6 | ForEach-Object { "$($_.SkuPartNumber) ($($_.ConsumedUnits))" })
        $r.Texto = ($principales -join ', ') + $(if ($skus.Count -gt 6) { " y $($skus.Count - 6) más" } else { '' }) + ". Licencias de Copilot asignadas: $([int]$r.Copilot)."
    }
    catch { }
    return $r
}

# ---------------------------------------------------------------------------
# Comparación, evidencias e informes
# ---------------------------------------------------------------------------

$RangoEstado = @{ 'Cumple' = 3; 'Parcial' = 2; 'No cumple' = 1 }

function Find-ResumenAnterior {
    param([string]$Indicado, [string]$Carpeta)
    if ($Indicado) {
        if (Test-Path -LiteralPath $Indicado -PathType Leaf) { return (Resolve-Path -LiteralPath $Indicado).Path }
        $csv = Join-Path $Indicado 'Resumen.csv'
        if (Test-Path -LiteralPath $csv -PathType Leaf) { return (Resolve-Path -LiteralPath $csv).Path }
        Write-Host "  Aviso: no encuentro Resumen.csv en $Indicado. Se genera el informe sin comparación." -ForegroundColor Yellow
        return $null
    }
    $previo = Get-ChildItem -LiteralPath $Carpeta -Directory -Filter "$PrefijoInforme*" -ErrorAction SilentlyContinue |
        Where-Object { Test-Path -LiteralPath (Join-Path $_.FullName 'Resumen.csv') } |
        Sort-Object Name -Descending | Select-Object -First 1
    if ($previo) { return (Join-Path $previo.FullName 'Resumen.csv') }
    return $null
}

function Add-Comparacion {
    param($Datos, [string]$RutaCsv)
    $previos = @{}
    foreach ($p in @(Import-Csv -LiteralPath $RutaCsv -Delimiter ';' -Encoding utf8)) { if ($p.Id) { $previos[$p.Id] = $p.Estado } }
    foreach ($r in $Datos) {
        $antes = if ($previos.ContainsKey($r.Id)) { $previos[$r.Id] } else { '' }
        $cambio = if (-not $antes) { 'Nueva' }
        elseif ($RangoEstado.ContainsKey($antes) -and $RangoEstado.ContainsKey($r.Estado)) {
            $d = $RangoEstado[$r.Estado] - $RangoEstado[$antes]
            if ($d -gt 0) { 'Mejora' } elseif ($d -lt 0) { 'Empeora' } else { 'Igual' }
        }
        elseif ($antes -eq $r.Estado) { 'Igual' }
        else { 'Sin comparar' }
        $r | Add-Member -NotePropertyName Anterior -NotePropertyValue $antes -Force
        $r | Add-Member -NotePropertyName Cambio -NotePropertyValue $cambio -Force
    }
}

function ConvertTo-Html-Seguro {
    param([string]$Texto)
    return [System.Net.WebUtility]::HtmlEncode($Texto)
}

$ColoresEstado = @{
    'Cumple' = '#2E7D32'; 'Parcial' = '#E0A100'; 'No cumple' = '#C62828'; 'Revisión manual' = '#3A8C8C'
    'Informativo' = '#1F4E5F'; 'No disponible' = '#6B7280'; 'No evaluado' = '#6B7280'; 'Error' = '#6B7280'
}

function New-InformeHtml {
    param($Datos, [string]$Tenant, [string]$Dominio, [string]$Organizacion, [string]$Ruta, [string]$Anterior, [string]$Licencias)
    $coloresCambio = @{ 'Mejora' = '#2E7D32'; 'Empeora' = '#C62828' }
    $hayComparacion = [bool]$Anterior
    $cuenta = @{}
    foreach ($e in $ColoresEstado.Keys) { $cuenta[$e] = @($Datos | Where-Object { $_.Estado -eq $e }).Count }

    $filas = foreach ($r in $Datos) {
        $c = $ColoresEstado[$r.Estado]
        $celdaAntes = ''
        if ($hayComparacion) {
            $cc = if ($coloresCambio.ContainsKey($r.Cambio)) { "color:$($coloresCambio[$r.Cambio]);font-weight:600" } else { 'color:#52606d' }
            $celdaAntes = "<td>$(ConvertTo-Html-Seguro $r.Anterior)<br><span style=`"$cc`">$(ConvertTo-Html-Seguro $r.Cambio)</span></td>"
        }
        @"
<tr>
  <td>$($r.Id)</td>
  <td>$(ConvertTo-Html-Seguro $r.Area)</td>
  <td>$(ConvertTo-Html-Seguro $r.Control)<br><code>$(ConvertTo-Html-Seguro $r.Medida)</code></td>
  <td><span class="estado" style="background:$c">$(ConvertTo-Html-Seguro $r.Estado)</span></td>
  $celdaAntes
  <td>$(ConvertTo-Html-Seguro $r.Evidencia)</td>
  <td>$(ConvertTo-Html-Seguro $r.Recomendacion)</td>
</tr>
"@
    }
    $bloqueComparacion = ''
    $thAntes = ''
    if ($hayComparacion) {
        $mej = @($Datos | Where-Object { $_.Cambio -eq 'Mejora' }).Count
        $emp = @($Datos | Where-Object { $_.Cambio -eq 'Empeora' }).Count
        $carpetaAnt = Split-Path (Split-Path $Anterior -Parent) -Leaf
        $bloqueComparacion = "<div class=`"comparacion`">Comparación con el informe anterior (<code>$(ConvertTo-Html-Seguro $carpetaAnt)</code>): <strong style=`"color:#2E7D32`">$mej mejoran</strong> &middot; <strong style=`"color:#C62828`">$emp empeoran</strong>.</div>"
        $thAntes = '<th>Antes</th>'
    }
    $fecha = Get-Date -Format 'dd/MM/yyyy HH:mm'
    $html = @"
<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="utf-8">
<title>Comprobación gratuita IA y Copilot - Microsoft 365 - $(ConvertTo-Html-Seguro $Organizacion)</title>
<style>
  body { font-family: Segoe UI, Arial, sans-serif; margin: 32px; color: #1f2933; }
  h1 { font-size: 22px; margin-bottom: 4px; }
  h2 { font-size: 17px; margin-top: 32px; color: #1F4E5F; }
  .meta { color: #52606d; font-size: 13px; margin-bottom: 20px; }
  .resumen { display: flex; gap: 12px; margin: 16px 0 16px; flex-wrap: wrap; }
  .caja { border-radius: 8px; padding: 10px 16px; color: #fff; font-weight: 600; }
  .comparacion { background: #f1f5f9; border-radius: 8px; padding: 10px 14px; margin-bottom: 16px; font-size: 14px; }
  table { border-collapse: collapse; width: 100%; font-size: 13px; }
  th { background: #1F4E5F; color: #fff; text-align: left; padding: 8px; }
  td { border-bottom: 1px solid #e4e7eb; padding: 8px; vertical-align: top; }
  .estado { color: #fff; border-radius: 4px; padding: 2px 8px; white-space: nowrap; font-weight: 600; }
  .aviso { margin-top: 24px; font-size: 12px; color: #52606d; border-left: 3px solid #E0A387; padding-left: 10px; }
  code { background: #f1f5f9; padding: 1px 4px; border-radius: 3px; font-size: 11px; }
</style>
</head>
<body>
<h1>Comprobación gratuita IA y Copilot en Microsoft 365</h1>
<div class="meta">Organización: $(ConvertTo-Html-Seguro $Organizacion) &middot; Tenant: $(ConvertTo-Html-Seguro $Dominio) ($(ConvertTo-Html-Seguro $Tenant)) &middot; Fecha: $fecha &middot; Versión del script: $Version</div>
<div class="meta">Licencias detectadas: $(ConvertTo-Html-Seguro $Licencias)</div>
<div class="resumen">
  <div class="caja" style="background:#2E7D32">Cumple: $($cuenta['Cumple'])</div>
  <div class="caja" style="background:#E0A100">Parcial: $($cuenta['Parcial'])</div>
  <div class="caja" style="background:#C62828">No cumple: $($cuenta['No cumple'])</div>
  <div class="caja" style="background:#3A8C8C">Revisión manual: $($cuenta['Revisión manual'])</div>
  <div class="caja" style="background:#6B7280">Sin evaluar: $($cuenta['No disponible'] + $cuenta['No evaluado'] + $cuenta['Error'])</div>
</div>
$bloqueComparacion
<h2>Detalle de las comprobaciones</h2>
<table>
<thead><tr><th>#</th><th>Área</th><th>Comprobación y referencia</th><th>Estado</th>$thAntes<th>Evidencia</th><th>Qué hacer</th></tr></thead>
<tbody>
$($filas -join "`n")
</tbody>
</table>
<div class="aviso">
Este informe revisa $(@($Datos).Count) aspectos de la configuración de Microsoft 365 relacionados con el uso de la IA:
qué información podría mostrar Copilot a quien no debe, qué aplicaciones de IA tienen acceso a los datos de la empresa y
cómo se protege y registra la información. Las referencias (RGPD, Reglamento de IA, decálogo de la AEPD) indican la
obligación o recomendación con la que se relaciona cada punto; no es una auditoría ni un asesoramiento jurídico.
El script solo lee la configuración y no ha modificado nada en el tenant. Las listas completas están en los archivos
detalle-IA-XX.csv.
</div>
<div class="aviso" style="border-left-color:#1F4E5F">Generado con la comprobación gratuita de Baluarte IT (5 de 23 puntos). El kit completo <strong>IA y Copilot sin sustos</strong> revisa además los enlaces abiertos, el uso de Copilot, las etiquetas, la DLP y la retención, e incluye informe para la dirección, política de uso de IA, formación y guía: <a href="https://baluarteit.github.io/ia-copilot/">https://baluarteit.github.io/ia-copilot/</a></div>
</body>
</html>
"@
    Set-Content -Path $Ruta -Value $html -Encoding utf8
}

# Por comprobación: peso para ordenar prioridades (0-100), esfuerzo y riesgo explicado sin jerga.

# ---------------------------------------------------------------------------
# Ejecución
# ---------------------------------------------------------------------------

Write-Host ''
Write-Host "Comprobación gratuita IA y Copilot en Microsoft 365 $Version (Baluarte IT)" -ForegroundColor Cyan
Write-Host 'Este script SOLO LEE la configuración. No cambia nada en tu tenant.' -ForegroundColor Cyan
Write-Host ''

if ($PSVersionTable.PSVersion.Major -lt 7) {
    Write-Host 'Este script necesita PowerShell 7.2 o superior y estás usando Windows PowerShell 5.1.' -ForegroundColor Yellow
    Write-Host 'Instálalo con:  winget install --id Microsoft.PowerShell --source winget' -ForegroundColor Yellow
    throw 'Versión de PowerShell no compatible.'
}
if (-not (Test-Path -Path $OutputPath -PathType Container)) { throw "La carpeta de salida no existe: $OutputPath" }
$OutputPath = (Resolve-Path -LiteralPath $OutputPath).Path

$resumenAnterior = $null
if (-not $SinComparar) {
    $resumenAnterior = Find-ResumenAnterior -Indicado $InformeAnterior -Carpeta $OutputPath
    if ($resumenAnterior) { Write-Host "Se comparará con el informe anterior: $(Split-Path (Split-Path $resumenAnterior -Parent) -Leaf)" -ForegroundColor Gray }
    else { Write-Host "No hay ningún informe anterior en $OutputPath. Este será la referencia para la próxima comparación." -ForegroundColor Gray }
}

Test-Modulos

$pasosTotal = if ($SinExchange) { 1 } else { 3 }
Write-Host "Paso 1 de ${pasosTotal}: inicio de sesión en Microsoft Graph." -ForegroundColor Cyan
Write-Host '  La primera vez, Microsoft pedirá aceptar los permisos de lectura (es normal).'
try { Connect-MgGraph -Scopes $GraphScopes -NoWelcome -ErrorAction Stop }
catch {
    try {
        Write-Host '  Reintentando el inicio de sesión.' -ForegroundColor Yellow
        Connect-MgGraph -Scopes $GraphScopesKit -NoWelcome -ErrorAction Stop
    }
    catch {
        Write-Host '  No se concedieron todos los permisos (suele faltar la aprobación de un administrador global).' -ForegroundColor Yellow
        Write-Host '  Reintento con los permisos básicos: algunas comprobaciones saldrán como "No disponible".' -ForegroundColor Yellow
        Connect-MgGraph -Scopes $GraphScopesBasicos -NoWelcome
    }
}
$cuenta = if ($UserPrincipalName) { $UserPrincipalName } else { (Get-MgContext).Account }
$org = Get-MgOrganization | Select-Object -First 1
$dominioPrincipal = ($org.VerifiedDomains | Where-Object { $_.IsDefault } | Select-Object -First 1).Name
$dominioInicial = ($org.VerifiedDomains | Where-Object { $_.Name -like '*.onmicrosoft.com' -and $_.Name -notlike '*.mail.onmicrosoft.com' } | Sort-Object { $_.IsInitial } -Descending | Select-Object -First 1).Name
if ($dominioPrincipal -like '*.onmicrosoft.com') {
    $propio = $org.VerifiedDomains | Where-Object { $_.Name -notlike '*.onmicrosoft.com' } | Sort-Object Name | Select-Object -First 1
    if ($propio) { $dominioPrincipal = $propio.Name }
}
$nombreOrg = $org.DisplayName
$script:TenantId = $org.Id
$licencias = Get-Licencias
Write-Host "  Licencias: $($licencias.Texto)" -ForegroundColor Gray

$faltanPermisos = @($GraphScopesKit | Where-Object { @((Get-MgContext).Scopes) -notcontains $_ })
if ($faltanPermisos.Count -gt 0) {
    Write-Host "  Aviso: la sesión no tiene estos permisos: $($faltanPermisos -join ', ')." -ForegroundColor Yellow
    Write-Host '  Las comprobaciones que los necesitan saldrán como "No disponible". Un administrador global debe aceptarlos una vez (ver la guía).' -ForegroundColor Yellow
}

try {
    Write-Host "Ejecutando comprobaciones..."
    $pasos = @(
        { Test-IA01-ComparticionExterna }, { Test-IA06-GruposPublicos }, { Test-IA08-InvitadosInactivos },
        { Test-IA11-AppsIA }, { Test-IA12-ConsentimientoUsuarios }
    )
    $n = 0
    foreach ($p in $pasos) {
        $n++
        Write-Progress -Activity 'Comprobación IA y Copilot' -Status "$n de $($pasos.Count)" -PercentComplete ([int]($n * 100 / $pasos.Count))
        try { & $p }
        catch { Write-Host "  Error inesperado en una comprobación: $($_.Exception.Message)" -ForegroundColor Yellow; [void](Get-MensajeError $_) }
    }
    Write-Progress -Activity 'Comprobación IA y Copilot' -Completed
}
finally {
    $avisoPrevio = $WarningPreference
    $WarningPreference = 'SilentlyContinue'
    try {
        if (-not $SinExchange) { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue 3>$null | Out-Null }
        Disconnect-MgGraph -ErrorAction SilentlyContinue 3>$null | Out-Null
    }
    finally { $WarningPreference = $avisoPrevio }
}

$ahora = Get-Date
$carpeta = Join-Path $OutputPath "$PrefijoInforme$($ahora.ToString('yyyyMMdd-HHmm'))"
New-Item -ItemType Directory -Path $carpeta -Force | Out-Null
$rutaCsv = Join-Path $carpeta 'Resumen.csv'

$ordenados = @($Resultados | Sort-Object Id)
if ($resumenAnterior -and (Split-Path (Split-Path $resumenAnterior -Parent) -Leaf) -eq (Split-Path $carpeta -Leaf)) { $resumenAnterior = $null }
if ($resumenAnterior) {
    try { Add-Comparacion -Datos $ordenados -RutaCsv $resumenAnterior }
    catch {
        Write-Host "  Aviso: no se pudo leer el informe anterior ($($_.Exception.Message)). Se genera sin comparación." -ForegroundColor Yellow
        $resumenAnterior = $null
    }
}

New-InformeHtml -Datos $ordenados -Tenant $script:TenantId -Dominio $dominioPrincipal -Organizacion $nombreOrg -Ruta (Join-Path $carpeta 'Informe.html') -Anterior $resumenAnterior -Licencias $licencias.Texto
$ordenados | Export-Csv -Path $rutaCsv -Encoding utf8BOM -Delimiter ';'
foreach ($k in $script:DetallesInforme.Keys) {
    $script:DetallesInforme[$k] | Export-Csv -Path (Join-Path $carpeta "detalle-$k.csv") -Encoding utf8BOM -Delimiter ';'
}
if (@($script:Inventario).Count) {
    $script:Inventario | Sort-Object @{ e = { $_.Categoria -eq 'Otra' } }, Aplicacion |
        Select-Object Aplicacion, Editor, EditorVerificado, Categoria, AccesoAContenido, PermisosSensibles, Consentimiento, Usuarios, Web, AppId |
        Export-Csv -Path (Join-Path $carpeta 'Inventario-IA.csv') -Encoding utf8BOM -Delimiter ';'
}
if ($script:ErroresTecnicos.Count) { $script:ErroresTecnicos | Set-Content -LiteralPath (Join-Path $carpeta 'errores-tecnicos.txt') -Encoding utf8 }

Write-Host ''
foreach ($r in $ordenados) {
    $color = switch ($r.Estado) { 'Cumple' { 'Green' } 'Parcial' { 'Yellow' } 'No cumple' { 'Red' } 'Revisión manual' { 'Cyan' } default { 'Gray' } }
    $cambio = if ($resumenAnterior -and $r.Cambio -in @('Mejora', 'Empeora')) { "  ($($r.Cambio): antes $($r.Anterior))" } else { '' }
    Write-Host ("{0}  {1,-16} {2}{3}" -f $r.Id, $r.Estado, $r.Control, $cambio) -ForegroundColor $color
}
Write-Host ''
if ($resumenAnterior) {
    Write-Host ("Comparado con {0}: {1} mejoran y {2} empeoran." -f (Split-Path (Split-Path $resumenAnterior -Parent) -Leaf), @($ordenados | Where-Object Cambio -eq 'Mejora').Count, @($ordenados | Where-Object Cambio -eq 'Empeora').Count) -ForegroundColor Cyan
}
Write-Host "Informe y detalles en: $carpeta" -ForegroundColor Green
Write-Host '  Informe.html: resultado de las 5 comprobaciones. Las listas completas están en los archivos detalle-IA-XX.csv.' -ForegroundColor Green
if ($script:ErroresTecnicos.Count) { Write-Host "Hubo $(Format-Num $script:ErroresTecnicos.Count 'aviso técnico' 'avisos técnicos'): detalle en errores-tecnicos.txt (útil para soporte)." -ForegroundColor Gray }
Write-Host 'Contiene nombres de cuentas y configuración del tenant: guárdalo como información interna.' -ForegroundColor Green
Write-Host ''
Write-Host 'Esta es la versión gratuita (5 de 23 comprobaciones). El kit completo "IA y Copilot sin sustos" añade' -ForegroundColor Cyan
Write-Host 'enlaces abiertos, uso de Copilot, etiquetas, DLP, informe para la dirección, política de uso de IA y formación:' -ForegroundColor Cyan
Write-Host '  https://baluarteit.github.io/ia-copilot/' -ForegroundColor Cyan
