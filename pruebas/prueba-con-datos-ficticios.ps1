# Ejecuta el script con datos ficticios, sin conectarse a ningún tenant. Sirve para ver los informes.
# Variables opcionales: $env:CON_SPO=1 (simula el módulo de SharePoint Online), $env:CON_AGENTES=1 (licencia Agent 365), $env:SIN_COPILOT=1, $env:FALLA_CONSENT=1.
param([string]$OutputPath = (Get-Location).Path)
$global:scopes = @('User.Read.All','Directory.Read.All','Policy.Read.All','AuditLog.Read.All','Reports.Read.All','Organization.Read.All','Application.Read.All','Group.Read.All','SharePointTenantSettings.Read.All','TeamworkAppSettings.Read.All')
function global:Get-MgContext { [pscustomobject]@{ Account = 'lector@contoso.es'; Scopes = $global:scopes } }
function global:Get-Module { param([switch]$ListAvailable, $Name) if ($Name -eq 'Microsoft.Online.SharePoint.PowerShell' -and -not $env:CON_SPO) { return $null }; [pscustomobject]@{ Name = $Name } }
function global:Connect-MgGraph { param($Scopes, [switch]$NoWelcome) if ($Scopes -contains 'CopilotPackages.Read.All' -and -not $env:CON_AGENTES) { throw 'AADSTS65001: consent required' }; if ($env:FALLA_CONSENT -and $Scopes.Count -gt 6) { throw 'AADSTS90094: Need admin approval' }; $global:scopes = $Scopes }
function global:Disconnect-MgGraph {}
function global:Connect-ExchangeOnline {}
function global:Connect-IPPSSession {}
function global:Disconnect-ExchangeOnline {}
function global:Import-Module { param([Parameter(ValueFromRemainingArguments)]$x) }
function global:Connect-SPOService { param($Url) }
function global:Disconnect-SPOService {}
function global:Get-SPOTenant { [pscustomobject]@{ DefaultSharingLinkType = 'Internal'; DefaultLinkPermission = 'Edit'; RequireAnonymousLinksExpireInDays = 0; FileAnonymousLinkType = 'Edit'; FolderAnonymousLinkType = 'View'; SharingCapability = 'ExternalUserAndGuestSharing' } }
function global:Get-MgOrganization { [pscustomobject]@{ Id = '0000-tenant'; DisplayName = 'Contoso Ficticia S.L.'; VerifiedDomains = @([pscustomobject]@{ Name = 'contoso.es'; IsDefault = $true; IsInitial = $false }, [pscustomobject]@{ Name = 'contosoficticia.onmicrosoft.com'; IsDefault = $false; IsInitial = $true }) } }
function global:Get-MgSubscribedSku { param([switch]$All)
    [pscustomobject]@{ SkuPartNumber = 'SPB'; CapabilityStatus = 'Enabled'; ConsumedUnits = 18; PrepaidUnits = [pscustomobject]@{ Enabled = 20 } }
    if (-not $env:SIN_COPILOT) { [pscustomobject]@{ SkuPartNumber = 'Microsoft_365_Copilot'; CapabilityStatus = 'Enabled'; ConsumedUnits = 8; PrepaidUnits = [pscustomobject]@{ Enabled = 10 } } } }
function global:Get-MgUser { param([switch]$All, $Filter, $Property, $ConsistencyLevel, $CountVariable)
    [pscustomobject]@{ Id = 'g1'; UserPrincipalName = 'x#EXT#'; Mail = 'x@gmail.com'; CreatedDateTime = (Get-Date).AddDays(-500); SignInActivity = [pscustomobject]@{ LastSignInDateTime = $null; LastNonInteractiveSignInDateTime = $null } }
    [pscustomobject]@{ Id = 'g2'; UserPrincipalName = 'y#EXT#'; Mail = 'y@cliente.es'; CreatedDateTime = (Get-Date).AddDays(-30); SignInActivity = [pscustomobject]@{ LastSignInDateTime = (Get-Date).AddDays(-3); LastNonInteractiveSignInDateTime = $null } } }
function global:Get-AdminAuditLogConfig { [pscustomobject]@{ UnifiedAuditLogIngestionEnabled = $(if ($env:CASO_REAL) { $false } else { $true }) } }
$global:llamadasAuditoria = 0
function global:Search-UnifiedAuditLog { param($StartDate, $EndDate, $Operations, $SessionId, $SessionCommand, $ResultSize)
    $global:llamadasAuditoria++
    if ($global:llamadasAuditoria -gt 1) { return }
    $d = Get-Date
    function New-Reg($op, $user, $file, $site, $target = '', $tipo = 'View', $dias = 10) { [pscustomobject]@{ CreationDate = $d.AddDays(-$dias); Operations = $op; UserIds = $user; AuditData = (@{ SourceFileName = $file; ObjectId = "$site/Shared Documents/$file"; SiteUrl = $site; TargetUserOrGroupName = $target; EventData = "<Type>$tipo</Type>" } | ConvertTo-Json) } }
    New-Reg 'AnonymousLinkCreated' 'ana@contoso.es' 'Nominas-2026.xlsx' 'https://contoso.sharepoint.com/sites/RRHH' '' 'Edit' 20
    New-Reg 'AnonymousLinkCreated' 'luis@contoso.es' 'Catalogo.pdf' 'https://contoso.sharepoint.com/sites/Ventas' '' 'View' 40
    New-Reg 'AnonymousLinkCreated' 'luis@contoso.es' 'Oferta-cliente.docx' 'https://contoso.sharepoint.com/sites/Ventas' '' 'View' 60
    New-Reg 'AnonymousLinkRemoved' 'luis@contoso.es' 'Oferta-cliente.docx' 'https://contoso.sharepoint.com/sites/Ventas' '' 'View' 5
    New-Reg 'CompanyLinkCreated' 'eva@contoso.es' 'Plan-estrategico.pptx' 'https://contoso.sharepoint.com/sites/Direccion' '' 'View' 15
    New-Reg 'SharingSet' 'admin1@contoso.es' 'Contratos' 'https://contoso.sharepoint.com/sites/Legal' 'Todos excepto los usuarios externos' 'View' 90
    if ($env:CASO_REAL) { New-Reg 'SharingSet' 'admin1@contoso.es' 'Bienvenida' 'https://contoso.sharepoint.com/sites/AllCompany.123.abc' 'Todos excepto los usuarios externos' 'View' 30 }
    New-Reg 'SharingSet' 'ana@contoso.es' 'Presupuesto.xlsx' 'https://contoso.sharepoint.com/sites/Finanzas' 'proveedor@externo.com' 'View' 12 }
function global:Get-Label { if ($env:CASO_REAL) { return }; [pscustomobject]@{ DisplayName = 'Confidencial'; Priority = 1; ContentType = 'File, Email'; Disabled = $false }; [pscustomobject]@{ DisplayName = 'Interno'; Priority = 0; ContentType = 'File, Email'; Disabled = $false } }
function global:Get-LabelPolicy { }
function global:Get-DlpCompliancePolicy { if ($env:CASO_REAL) { return [pscustomobject]@{ Name = 'Default DLP policy - Protect sensitive M365 Copilot interactions'; Mode = 'TestWithoutNotifications'; Enabled = $true; Workload = 'Applications' } }; [pscustomobject]@{ Name = 'Datos personales España'; Mode = 'Enable'; Enabled = $true; Workload = 'Exchange, SharePoint, OneDriveForBusiness' } }
function global:Get-RetentionCompliancePolicy { [pscustomobject]@{ Name = 'Correo 6 años'; Enabled = $true; Mode = 'Enforce'; TeamsChatLocation = @(); Workload = 'Exchange' } }
function global:Invoke-MgGraphRequest { param($Method, $Uri, $OutputType, $Headers, $OutputFilePath, $ErrorAction)
    if ($Uri -like '*getMicrosoft365CopilotUsageUserDetail*text/csv*' -and -not $env:FALLA_CSV) {
        "User Principal Name,Last Activity Date,Copilot Chat Last Activity Date`nana@contoso.es,$((Get-Date).AddDays(-2).ToString('yyyy-MM-dd')),`neva@contoso.es,,`nluis@contoso.es,$((Get-Date).AddDays(-50).ToString('yyyy-MM-dd')),`n" | Set-Content -Path $OutputFilePath -Encoding utf8
        return
    }
    if ($env:CASO_REAL -and $Uri -like '*getMicrosoft365CopilotUsageUserDetail*') { $e = [System.Management.Automation.ErrorRecord]::new([Exception]::new('Response status code does not indicate success: BadRequest (Bad Request).'), 'x', 'InvalidOperation', $null); $e.ErrorDetails = [System.Management.Automation.ErrorDetails]::new('{"error":{"code":"BadRequest","message":"Ejemplo de detalle"}}'); throw $e }
    $d = Get-Date
    switch -Wildcard ($Uri) {
        '*admin/sharepoint/settings*' { return [pscustomobject]@{ sharingCapability = $(if ($env:CASO_REAL) { 'externalUserSharingOnly' } else { 'externalUserAndGuestSharing' }); isResharingByExternalUsersEnabled = $true } }
        '*/groups?*' { return [pscustomobject]@{ value = @(
                    [pscustomobject]@{ id = 'gr1'; displayName = 'Dirección'; visibility = 'Private'; resourceProvisioningOptions = @('Team'); createdDateTime = $d.AddDays(-700).ToString('o'); mail = 'direccion@contoso.es'; owners = @([pscustomobject]@{ id = 'u1' }, [pscustomobject]@{ id = 'u2' }) },
                    [pscustomobject]@{ id = 'gr2'; displayName = 'Recursos Humanos'; visibility = 'Public'; resourceProvisioningOptions = @('Team'); createdDateTime = $d.AddDays(-500).ToString('o'); mail = 'rrhh@contoso.es'; owners = @([pscustomobject]@{ id = 'u1' }) },
                    [pscustomobject]@{ id = 'gr3'; displayName = 'Proyecto Olivas 2024'; visibility = 'Public'; resourceProvisioningOptions = @(); createdDateTime = $d.AddDays(-800).ToString('o'); mail = 'olivas@contoso.es'; owners = @() },
                    [pscustomobject]@{ id = 'gr5'; displayName = 'All Company'; visibility = 'Public'; resourceProvisioningOptions = @(); createdDateTime = $d.AddDays(-900).ToString('o'); mail = 'allcompany@contoso.es'; owners = @([pscustomobject]@{ id = 'u1' }, [pscustomobject]@{ id = 'u3' }) },
                    [pscustomobject]@{ id = 'gr4'; displayName = 'Todo Contoso'; visibility = 'Public'; resourceProvisioningOptions = @('Team'); createdDateTime = $d.AddDays(-900).ToString('o'); mail = 'todos@contoso.es'; owners = @([pscustomobject]@{ id = 'u1' }, [pscustomobject]@{ id = 'u3' }) }) } }
        '*authorizationPolicy*' { return [pscustomobject]@{ value = @([pscustomobject]@{ allowInvitesFrom = 'adminsGuestInvitersAndAllMembers'; guestUserRoleId = '10dae51f-b6af-4016-8d66-8c2a99b929b3'; defaultUserRolePermissions = [pscustomobject]@{ permissionGrantPoliciesAssigned = @('ManagePermissionGrantsForSelf.microsoft-user-default-legacy') } }) } }
        '*oauth2PermissionGrants*' { return [pscustomobject]@{ value = @(
                    [pscustomobject]@{ clientId = 'sp-otter'; consentType = 'Principal'; principalId = 'u5'; scope = 'openid profile User.Read Calendars.Read OnlineMeetings.Read offline_access' },
                    [pscustomobject]@{ clientId = 'sp-otter'; consentType = 'Principal'; principalId = 'u6'; scope = 'openid profile User.Read Calendars.Read' },
                    [pscustomobject]@{ clientId = 'sp-chatgpt'; consentType = 'Principal'; principalId = 'u5'; scope = 'Files.Read.All Sites.Read.All offline_access' },
                    [pscustomobject]@{ clientId = 'sp-zoom'; consentType = 'AllPrincipals'; principalId = $null; scope = 'User.Read Calendars.ReadWrite' },
                    [pscustomobject]@{ clientId = 'sp-firma'; consentType = 'Principal'; principalId = 'u7'; scope = 'User.Read' },
                    [pscustomobject]@{ clientId = 'sp-teams'; consentType = 'AllPrincipals'; principalId = $null; scope = 'Mail.Read' }) } }
        '*servicePrincipals/sp-otter?*' { return [pscustomobject]@{ id = 'sp-otter'; appId = 'a-otter'; displayName = 'Otter.ai'; appOwnerOrganizationId = 'otter-tenant'; publisherName = 'Otter.ai'; verifiedPublisher = [pscustomobject]@{ displayName = 'AISense Inc' }; homepage = 'https://otter.ai' } }
        '*servicePrincipals/sp-chatgpt?*' { return [pscustomobject]@{ id = 'sp-chatgpt'; appId = 'a-gpt'; displayName = 'ChatGPT'; appOwnerOrganizationId = 'openai-tenant'; publisherName = 'OpenAI'; verifiedPublisher = [pscustomobject]@{ displayName = 'OpenAI' }; homepage = 'https://chatgpt.com' } }
        '*servicePrincipals/sp-zoom?*' { return [pscustomobject]@{ id = 'sp-zoom'; appId = 'a-zoom'; displayName = 'Zoom for Outlook'; appOwnerOrganizationId = 'zoom-tenant'; publisherName = 'Zoom'; verifiedPublisher = [pscustomobject]@{ displayName = 'Zoom Video Communications' } } }
        '*servicePrincipals/sp-firma?*' { return [pscustomobject]@{ id = 'sp-firma'; appId = 'a-firma'; displayName = 'Firma de correo'; appOwnerOrganizationId = 'firma-tenant'; publisherName = 'Firmas SL'; verifiedPublisher = $null } }
        '*servicePrincipals/sp-teams?*' { return [pscustomobject]@{ id = 'sp-teams'; appId = 'a-ms'; displayName = 'Microsoft Teams'; appOwnerOrganizationId = 'f8cdef31-a31e-4b4a-93e4-5f571e91255a' } }
        '*servicePrincipals/sp-fireflies?*' { return [pscustomobject]@{ id = 'sp-fireflies'; appId = 'a-ff'; displayName = 'Fireflies.ai Notetaker'; appOwnerOrganizationId = 'ff-tenant'; publisherName = 'Fireflies' } }
        '*servicePrincipals/sp-veeam?*' { return [pscustomobject]@{ id = 'sp-veeam'; appId = 'a-veeam'; displayName = 'Copias Veeam'; appOwnerOrganizationId = 'veeam-tenant'; publisherName = 'Veeam' } }
        '*adminConsentRequestPolicy*' { return [pscustomobject]@{ isEnabled = $false; reviewers = @() } }
        "*servicePrincipals(appId='00000003-0000-0000*" { return [pscustomobject]@{ id = 'spg'; displayName = 'Microsoft Graph'; appRoles = @([pscustomobject]@{ id = 'r1'; value = 'Mail.Read' }, [pscustomobject]@{ id = 'r2'; value = 'User.Read.All' }, [pscustomobject]@{ id = 'r3'; value = 'Files.Read.All' }, [pscustomobject]@{ id = 'r4'; value = 'OnlineMeetingTranscript.Read.All' }) } }
        "*servicePrincipals(appId='00000002*" { throw 'Resource not found' }
        "*servicePrincipals(appId='00000003-0000-0ff1*" { throw 'Resource not found' }
        '*servicePrincipals/spg/appRoleAssignedTo*' { return [pscustomobject]@{ value = @([pscustomobject]@{ principalDisplayName = 'Copias Veeam'; principalId = 'sp-veeam'; appRoleId = 'r1' }, [pscustomobject]@{ principalDisplayName = 'Copias Veeam'; principalId = 'sp-veeam'; appRoleId = 'r3' }, [pscustomobject]@{ principalDisplayName = 'Fireflies.ai Notetaker'; principalId = 'sp-fireflies'; appRoleId = 'r4' }, [pscustomobject]@{ principalDisplayName = 'Directorio RRHH'; principalId = 'sp-veeam'; appRoleId = 'r2' }) } }
        '*teamsAppSettings*' { return [pscustomobject]@{ isChatResourceSpecificConsentEnabled = $true; isUserPersonalScopeResourceSpecificConsentEnabled = $false } }
        '*v1.0/copilot/reports/getMicrosoft365CopilotUsageUserDetail*' { if ($env:CASO_REAL) { throw 'Response status code does not indicate success: BadRequest (Bad Request).' } }
        '*getMicrosoft365CopilotUsageUserDetail*' { return [pscustomobject]@{ value = @(
                    [pscustomobject]@{ userPrincipalName = 'ana@contoso.es'; lastActivityDate = $d.AddDays(-1).ToString('yyyy-MM-dd'); copilotChatLastActivityDate = $d.AddDays(-1).ToString('yyyy-MM-dd'); wordCopilotLastActivityDate = $d.AddDays(-3).ToString('yyyy-MM-dd') },
                    [pscustomobject]@{ userPrincipalName = 'eva@contoso.es'; lastActivityDate = $d.AddDays(-2).ToString('yyyy-MM-dd'); outlookCopilotLastActivityDate = $d.AddDays(-2).ToString('yyyy-MM-dd') },
                    [pscustomobject]@{ userPrincipalName = 'luis@contoso.es'; lastActivityDate = '' },
                    [pscustomobject]@{ userPrincipalName = 'marta@contoso.es'; lastActivityDate = $d.AddDays(-50).ToString('yyyy-MM-dd') },
                    [pscustomobject]@{ userPrincipalName = 'jorge@contoso.es'; lastActivityDate = '' },
                    [pscustomobject]@{ userPrincipalName = 'carlos@contoso.es'; lastActivityDate = $d.AddDays(-5).ToString('yyyy-MM-dd') },
                    [pscustomobject]@{ userPrincipalName = 'sara@contoso.es'; lastActivityDate = $d.AddDays(-6).ToString('yyyy-MM-dd') },
                    [pscustomobject]@{ userPrincipalName = 'pablo@contoso.es'; lastActivityDate = '' }) } }
        '*copilot/admin/catalog/packages*' { return [pscustomobject]@{ value = @(
                    [pscustomobject]@{ displayName = 'Agente de ventas Fabrikam'; type = 'external'; publisher = 'Fabrikam'; availableTo = 'all'; deployedTo = 'none'; isBlocked = $false; elementTypes = @('declarativeAgent') },
                    [pscustomobject]@{ displayName = 'Preguntas RRHH'; type = 'custom'; publisher = 'Contoso'; availableTo = 'some'; deployedTo = 'some'; isBlocked = $false; elementTypes = @('declarativeAgent') }) } }
        default { throw "URI no simulada: $Uri" }
    }
}
& (Join-Path (Split-Path $PSScriptRoot -Parent) 'Invoke-IACopilotCheckGratis.ps1') -OutputPath $OutputPath
