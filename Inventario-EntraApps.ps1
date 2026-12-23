<#
.SYNOPSIS
    Inventario de App Registrations e Enterprise Apps (Service Principals) do Microsoft Entra ID.

.DESCRIPTION
    Coleta, via Microsoft Graph, para cada App Registration e Enterprise App:
      - Nome, AppId, ObjectId, origem (interno, terceiro, Microsoft, Managed Identity), publicador
      - Owners
      - Metadados de secrets, certificados e credenciais federadas de App Registrations
      - Permissoes de aplicacao (app roles) e delegadas (scopes) concedidas, com nome e descricao
      - Permissoes solicitadas pelo App Registration e se ja foram concedidas (admin consent)
      - Consentimentos delegados: para todos os usuarios ou limitados a um usuario
      - Usuarios / grupos / apps atribuidos ao Enterprise App
      - Roles do Entra ID atribuidas ao app (ex.: Global Administrator)
      - Ultima atividade app-only como cliente (opcional, -IncludeSignInActivity)
      - Prioridade de revisao (Critico, Alto, Medio, Baixo) baseada em sinais de configuracao,
        nao em deteccoes de comprometimento. Secrets e permissoes sao correlacionados por AppId.

    Gera na pasta de saida:
      Inventario-Apps.csv           (1 linha por app - visao consolidada)
      Inventario-Permissoes.csv     (1 linha por permissao)
      Inventario-Credenciais.csv    (1 linha por secret / certificado / credencial federada)
      Inventario-Atribuicoes.csv    (1 linha por usuario/grupo/app/owner com acesso)
      Inventario-Cobertura.csv      (estado da coleta por fonte e objeto)
      Inventario-Apps.html          (relatorio interativo com busca, filtros e detalhes)

    SOMENTE LEITURA: o script nao altera nada no tenant. Nao coleta Azure RBAC ou
    federacao de managed identities no Azure Resource Manager. Sem Workload ID Premium,
    o inventario continua disponivel; a atividade depende do acesso ao relatorio Graph.

.REQUIREMENTS
    PowerShell 5.1 ou 7+
    Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
    Permissoes (delegadas ou de aplicacao), todas de leitura:
      Application.Read.All, Directory.Read.All, RoleManagement.Read.Directory
      AuditLog.Read.All (somente com -IncludeSignInActivity; exige Entra ID P1/P2)
    Funcao minima recomendada para login interativo: Global Reader.

.EXAMPLE
    .\Inventario-EntraApps.ps1

.EXAMPLE
    # Relatorio em ingles sem perguntar o idioma
    .\Inventario-EntraApps.ps1 -Language en

.EXAMPLE
    # Login por device code (Azure Cloud Shell, servidor sem navegador)
    ./Inventario-EntraApps.ps1 -UseDeviceCode -TenantId <tenant-id-ou-dominio>

.EXAMPLE
    # Regera apenas o HTML a partir dos CSVs ja gerados (sem consultar o Graph)
    .\Inventario-EntraApps.ps1 -FromCsvFolder C:\Temp\Inventario-Apps-20261211-1754

.EXAMPLE
    .\Inventario-EntraApps.ps1 -IncludeSignInActivity -IncludeMicrosoftApps -ExpiringDays 60

.EXAMPLE
    # Execucao nao interativa (app com certificado)
    .\Inventario-EntraApps.ps1 -TenantId <tenant> -ClientId <appId> -CertificateThumbprint <thumb>
#>
[CmdletBinding()]
param(
    [string]$OutputFolder,
    # Mantido para compatibilidade: apps Microsoft ja sao incluidos por padrao.
    [switch]$IncludeMicrosoftApps,
    [switch]$ExcludeManagedIdentities,
    [switch]$IncludeSignInActivity,
    [ValidateRange(0, 36500)][int]$ExpiringDays = 30,
    [string]$Delimiter = ';',
    [string]$TenantId,
    [string]$ClientId,
    [string]$CertificateThumbprint,
    [switch]$SkipConnect,
    # Regera somente o HTML a partir dos CSVs de uma execucao anterior (nao conecta no Graph)
    [string]$FromCsvFolder,
    # Nome opcional exibido no topo do HTML. Por padrao, sem marca.
    [string]$CompanyName,
    # Login por codigo (https://microsoft.com/devicelogin). Automatico no Azure Cloud Shell.
    [switch]$UseDeviceCode,
    # Idioma do relatorio. Sem o parametro, o script pergunta (execucao interativa) ou usa portugues.
    [ValidateSet('en', 'pt')][string]$Language
)

$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'Continue'
$script:Coverage = @{}

function Select-ReportLanguage([string]$Requested, [bool]$Unattended) {
    if ($Requested) { return $Requested.ToLowerInvariant() }
    if ($Unattended -or -not [Environment]::UserInteractive -or [Console]::IsInputRedirected) { return 'pt' }
    Write-Host ''
    Write-Host 'Idioma do relatorio / Report language:' -ForegroundColor Cyan
    Write-Host '  [1] Portugues'
    Write-Host '  [2] English'
    while ($true) {
        try { $answer = "$(Read-Host '1/2 (Enter = 1)')".Trim() } catch { return 'pt' }
        if ($answer -in @('', '1', 'pt')) { return 'pt' }
        if ($answer -in @('2', 'en')) { return 'en' }
    }
}
$Language = Select-ReportLanguage $Language ([bool]($ClientId -or $CertificateThumbprint))

# ----------------------------------------------------------------------------------------------
# Traducao. Os dados internos sao em portugues; o ingles e aplicado nos textos exibidos e na saida.
# ----------------------------------------------------------------------------------------------
# Nomes de coluna
$EnglishHeaders = @{
    Tipo = 'Type'; Nome = 'Name'; Origem = 'Origin'; Publicador = 'Publisher'; TipoSP = 'SPType'; Habilitado = 'Enabled'
    AtribuicaoObrigatoria = 'AssignmentRequired'; ModoSSO = 'SSOMode'; QtdOwners = 'OwnerCount'; QtdSecrets = 'SecretCount'
    QtdCertificados = 'CertificateCount'; QtdFederadas = 'FederatedCount'; SecretsExpirados = 'ExpiredSecrets'
    CertificadosExpirados = 'ExpiredCertificates'; ProximoVencimento = 'NextExpiry'; StatusCredenciais = 'CredentialStatus'
    QtdPermAplicacao = 'AppPermissionCount'; PermissoesAplicacao = 'ApplicationPermissions'
    QtdPermDelegadas = 'DelegatedPermissionCount'; PermissoesDelegadas = 'DelegatedPermissions'
    AdminConsentDelegado = 'DelegatedAdminConsent'; UsuariosQueConsentiram = 'ConsentingUsers'; QtdAtribuidos = 'AssignedCount'
    UsuariosGruposAtribuidos = 'AssignedUsersAndGroups'; RolesEntraID = 'EntraRoles'; UltimoLogin = 'LastAppOnlyActivity'
    UltimoLoginLegado = 'LegacyLastSignIn'; EstadoAtividade = 'ActivityStatus'; EstadoInventario = 'InventoryStatus'
    AppRegistrationNoTenant = 'HasLocalAppRegistration'; CriadoEm = 'CreatedOn'; NivelRisco = 'ReviewPriority'
    MotivosRisco = 'RiskReasons'; Permissao = 'Permission'; TipoPermissao = 'PermissionType'; Descricao = 'Description'
    ConsentidoPor = 'ConsentedBy'; AbrangenciaConsentimento = 'ConsentScope'; DataConcessao = 'GrantDate'
    AltoPrivilegio = 'HighPrivilege'; TipoCredencial = 'CredentialType'; NomeCredencial = 'CredentialName'; Uso = 'Usage'
    Inicio = 'Start'; Fim = 'End'; DiasRestantes = 'DaysRemaining'; Identificador = 'Identifier'; TipoAcesso = 'AccessType'
    PrincipalTipo = 'PrincipalType'; PrincipalNome = 'PrincipalName'; Detalhe = 'Detail'; Data = 'Date'; Fonte = 'Source'
    Estado = 'State'
}
# Colunas com valores fixos, unicas em que os valores sao traduzidos
$EnumColumns = @(
    'Origem', 'Habilitado', 'AtribuicaoObrigatoria', 'StatusCredenciais', 'AdminConsentDelegado', 'EstadoAtividade',
    'EstadoInventario', 'AppRegistrationNoTenant', 'NivelRisco', 'TipoCredencial', 'Uso', 'Status', 'TipoPermissao',
    'AltoPrivilegio', 'TipoAcesso', 'Estado', 'Fonte'
)
$EnglishValues = @{
    'Sim' = 'Yes'; 'Nao' = 'No'; 'Sim (todas)' = 'Yes (all)'; 'Sem Enterprise App' = 'No Enterprise App'
    'Critico' = 'Critical'; 'Alto' = 'High'; 'Medio' = 'Medium'; 'Baixo' = 'Low'; 'Indeterminada' = 'Undetermined'
    'Terceiro (externo)' = 'Third party (external)'; 'Interno (este tenant)' = 'Internal (this tenant)'
    'Sem credenciais' = 'No credentials'; 'Expirando' = 'Expiring'; 'Validade desconhecida' = 'Unknown expiry'
    'Todas expiradas' = 'All expired'; 'Valido (com expiradas)' = 'Valid (with expired)'; 'Valido' = 'Valid'
    'Somente federadas' = 'Federated only'; 'Federacao nao verificada' = 'Federation not verified'
    'Ver App Registration' = 'See App Registration'; 'Sem data' = 'No date'; 'Expirado' = 'Expired'
    'Sem vencimento informado' = 'No expiry reported'
    'Concedida (atribuicao de app role)' = 'Granted (app role assignment)'
    'Concedida (limitada ao usuario)' = 'Granted (single user)'; 'Concedida (todos os usuarios)' = 'Granted (all users)'
    'Solicitada e concedida (admin consent)' = 'Requested and granted (admin consent)'
    'Solicitada - sem Enterprise App local' = 'Requested - no local Enterprise App'
    'Solicitada - consentimento nao verificado' = 'Requested - consent not verified'
    'Solicitada - sem admin consent' = 'Requested - no admin consent'
    'Certificado' = 'Certificate'; 'Federada' = 'Federated'; 'Federacao' = 'Federation'
    'Aplicacao' = 'Application'; 'Delegada' = 'Delegated'
    'Consentimento delegado (usuario)' = 'Delegated consent (user)'
    'App com permissao nesta API' = 'App with permission on this API'; 'Atribuicao ao app' = 'App assignment'
    'Role do Entra ID atribuida ao app' = 'Entra ID role assigned to the app'
    'Observado' = 'Observed'; 'Sem registro de atividade como cliente' = 'No client activity recorded'
    'Nao solicitado' = 'Not requested'; 'Falhou' = 'Failed'; 'Nao coletado' = 'Not collected'
    'Legado - cliente/recurso nao distinguido' = 'Legacy - client/resource not distinguished'
    'Coletado' = 'Collected'; 'Parcial' = 'Partial'; 'Sem resultados' = 'No results'; 'Nao verificado' = 'Not verified'
    'Consentimentos delegados' = 'Delegated consents'; 'Definicoes de roles do Entra' = 'Entra role definitions'
    'Atribuicoes de roles do Entra' = 'Entra role assignments'; 'Atividade app-only como cliente' = 'App-only activity as client'
    'Permissoes de aplicacao concedidas' = 'Granted application permissions'
    'Atribuicoes ao Enterprise App' = 'Enterprise App assignments'; 'Credenciais federadas' = 'Federated credentials'
}
# Textos do relatorio HTML e frases montadas durante a coleta
$EnglishText = @{
    '(objeto removido ou sem acesso)' = '(object removed or no access)'; 'desconhecido' = 'unknown'
    'Acesso padrao' = 'Default access'; 'Todos os usuarios' = 'All users'; 'Outro ({0})' = 'Other ({0})'
    'Owner do Enterprise App' = 'Enterprise App owner'
    'Owner do App Registration (pode criar secrets)' = 'App Registration owner (can create secrets)'
    'API desconhecida ({0})' = 'Unknown API ({0})'; 'Atribuicoes de {0}' = 'Assignments of {0}'
    '{0} (escopo: {1})' = '{0} (scope: {1})'; 'Consulta por role; falhas: {0}. Consulta inicial: {1}' = 'Query per role; failures: {0}. Initial query: {1}'
    'Nao verificado ({0})' = 'Not verified ({0})'; 'Pendente ({0})' = 'Pending ({0})'
    'Permissao de aplicacao de alto privilegio: {0}' = 'High-privilege application permission: {0}'
    'Permissao delegada sensivel limitada ao usuario: {0} ({1})' = 'Sensitive delegated permission limited to a user: {0} ({1})'
    'Permissao delegada de alto privilegio para todos os usuarios: {0}' = 'High-privilege delegated permission for all users: {0}'
    'Possui role do Entra ID: {0}' = 'Holds an Entra ID role: {0}'
    'Credencial expirando em ate {0} dias' = 'Credential expiring within {0} days'
    'Secret em app com permissao de aplicacao (preferir certificado)' = 'Secret on an app with application permissions (prefer a certificate)'
    'Secret ativo no Enterprise App de app Microsoft/terceiro (confirmar quem adicionou)' = 'Active secret on the Enterprise App of a Microsoft/third-party app (confirm who added it)'
    'App de terceiro sem publicador verificado com permissoes' = 'Third-party app without a verified publisher holds permissions'
    'SSO sem requisito de atribuicao no Entra' = 'SSO without required assignment in Entra'
    'Secret ativo ({0}) com permissao de aplicacao de alto privilegio ou role do Entra' = 'Active secret ({0}) with a high-privilege application permission or Entra role'
    ' e ' = ' and '
    'Sem owner retornado pelo Graph' = 'No owner returned by Graph'
    'Solicita permissao de aplicacao de alto privilegio: {0}' = 'Requests a high-privilege application permission: {0}'
    'Possui credenciais expiradas (limpeza recomendada)' = 'Has expired credentials (cleanup recommended)'
    'Secret com validade maior que 2 anos' = 'Secret lifetime longer than 2 years'
    'App multi-tenant/contas pessoais ({0})' = 'Multi-tenant/personal account app ({0})'
    'Redirect URI sem HTTPS' = 'Redirect URI without HTTPS'
    'Enterprise App possui role do Entra ID: {0}' = 'Enterprise App holds an Entra ID role: {0}'
    'Enterprise App tem permissao de aplicacao de alto privilegio concedida' = 'Enterprise App has a granted high-privilege application permission'
    '(gerado a partir dos CSVs)' = '(generated from CSV files)'; 'ver CSV' = 'see CSV'
    'Cobertura indisponivel' = 'Coverage unavailable'; 'incluidos' = 'included'; 'incluidas' = 'included'; 'excluidas' = 'excluded'
    'Inventario de Aplicativos - Microsoft Entra ID' = 'Application Inventory - Microsoft Entra ID'
    'Inventario de App Registrations e Enterprise Apps' = 'App Registrations and Enterprise Apps Inventory'
    'Carregando...' = 'Loading...'; 'Visao geral' = 'Overview'; 'Inventario' = 'Inventory'; 'Permissoes' = 'Permissions'
    'Credenciais' = 'Credentials'; 'Usuarios e acessos' = 'Users and access'; 'Cobertura' = 'Coverage'
    'Apps com prioridade critica ou alta de revisao' = 'Apps with critical or high review priority'
    'Permissoes de alto privilegio mais concedidas' = 'Most granted high-privilege permissions'
    'Credenciais expiradas ou expirando' = 'Expired or expiring credentials'
    'As verificacoes mostram a cobertura das fontes consultadas, nao o acesso efetivo. Sem registro de atividade nao significa que o app esteja inativo.' = 'These checks show coverage of the sources queried, not effective access. No recorded activity does not mean the app is inactive.'
    'Relatorio somente leitura gerado via Microsoft Graph. Clique em uma linha do inventario para ver todos os detalhes do app.' = 'Read-only report generated with Microsoft Graph. Click an inventory row to see all app details.'
    'Erro ao montar o relatorio: ' = 'Error building the report: '; 'Buscar...' = 'Search...'; 'todos' = 'all'
    'Exportar filtro (CSV)' = 'Export filtered (CSV)'; 'de' = 'of'; 'registros' = 'records'; 'Nenhum registro.' = 'No records.'
    'Mostrando {0} de {1}. Refine a busca ou use o CSV.' = 'Showing {0} of {1}. Refine the search or use the CSV.'
    'Fechar' = 'Close'; 'Gerado em' = 'Generated on'; 'Conta' = 'Account'; 'Apps Microsoft' = 'Microsoft apps'
    'Atividade app-only' = 'App-only activity'; 'Prioridade critica' = 'Critical priority'; 'Prioridade alta' = 'High priority'
    'Prioridade media' = 'Medium priority'; 'Inventario parcial' = 'Partial inventory'; 'Certificados' = 'Certificates'
    'Credenciais expiradas' = 'Expired credentials'; 'Expirando em {0} dias' = 'Expiring in {0} days'
    'App Regs sem owner retornado' = 'App Regs with no owner returned'; 'Apps com role no Entra ID' = 'Apps with an Entra ID role'
    'Perm. alto privilegio concedidas' = 'High-privilege permissions granted'; 'Consentimentos de usuarios' = 'User consents'
    'Prioridade de revisao' = 'Review priority'; 'Ultima atividade app-only (cliente)' = 'Last app-only activity (client)'
    'Cobertura indisponivel nestes arquivos CSV.' = 'Coverage is unavailable in these CSV files.'
    'Nenhuma permissao de alto privilegio concedida.' = 'No high-privilege permission granted.'
    'inventario-filtrado.csv' = 'inventory-filtered.csv'; 'permissoes-filtrado.csv' = 'permissions-filtered.csv'
    'credenciais-filtrado.csv' = 'credentials-filtered.csv'; 'acessos-filtrado.csv' = 'access-filtered.csv'
    'cobertura-filtrada.csv' = 'coverage-filtered.csv'
}
$FileNames = @{
    pt = @{ Apps = 'Inventario-Apps'; Permissions = 'Inventario-Permissoes'; Credentials = 'Inventario-Credenciais'; Assignments = 'Inventario-Atribuicoes'; Coverage = 'Inventario-Cobertura' }
    en = @{ Apps = 'Inventory-Apps'; Permissions = 'Inventory-Permissions'; Credentials = 'Inventory-Credentials'; Assignments = 'Inventory-Assignments'; Coverage = 'Inventory-Coverage' }
}

# Traduz um texto ou frase com parametros {0}, {1}
function T([string]$Text) {
    if ($Language -eq 'en' -and $EnglishText.ContainsKey($Text)) { $Text = $EnglishText[$Text] }
    if ($args.Count) { return ($Text -f $args) }
    return $Text
}

function ConvertTo-OutputRows($Rows) {
    foreach ($row in $Rows) {
        if ($Language -ne 'en') { $row; continue }
        $copy = [ordered]@{}
        foreach ($p in $row.PSObject.Properties) {
            $value = $p.Value
            if ($EnumColumns -contains $p.Name -and $EnglishValues.ContainsKey("$value")) { $value = $EnglishValues["$value"] }
            $name = if ($EnglishHeaders.ContainsKey($p.Name)) { $EnglishHeaders[$p.Name] } else { $p.Name }
            $copy[$name] = $value
        }
        [pscustomobject]$copy
    }
}

# Converte linhas de CSVs em ingles de volta para o formato interno (usado por -FromCsvFolder)
function ConvertFrom-EnglishRows($Rows) {
    $headers = @{}; foreach ($k in $EnglishHeaders.Keys) { $headers[$EnglishHeaders[$k]] = $k }
    $values = @{}; foreach ($k in $EnglishValues.Keys) { $values[$EnglishValues[$k]] = $k }
    foreach ($row in $Rows) {
        $copy = [ordered]@{}
        foreach ($p in $row.PSObject.Properties) {
            $name = if ($headers.ContainsKey($p.Name)) { $headers[$p.Name] } else { $p.Name }
            $value = $p.Value
            if ($EnumColumns -contains $name -and $values.ContainsKey("$value")) { $value = $values["$value"] }
            $copy[$name] = $value
        }
        [pscustomobject]$copy
    }
}

if (-not $OutputFolder) {
    $OutputFolder = Join-Path -Path (Get-Location).Path -ChildPath ($FileNames[$Language].Apps + '-' + (Get-Date -Format 'yyyyMMdd-HHmm'))
}

# ----------------------------------------------------------------------------------------------
# Configuracao
# ----------------------------------------------------------------------------------------------
$MicrosoftTenantIds = @(
    'f8cdef31-a31e-4b4a-93e4-5f571e91255a',  # Microsoft Services
    '72f988bf-86f1-41af-91ab-2d7cd011db47'   # Microsoft
)

# Nomes de permissoes sensiveis nas APIs Microsoft conhecidas.
$SensitiveApiIds = @(
    '00000003-0000-0000-c000-000000000000', # Microsoft Graph
    '00000002-0000-0000-c000-000000000000', # Azure AD Graph
    '00000002-0000-0ff1-ce00-000000000000', # Exchange Online
    '00000003-0000-0ff1-ce00-000000000000'  # SharePoint Online
)
$HighPrivilegePermissions = @(
    'Application.ReadWrite.All', 'AppRoleAssignment.ReadWrite.All', 'RoleManagement.ReadWrite.Directory',
    'Directory.ReadWrite.All', 'Directory.AccessAsUser.All', 'User.ReadWrite.All', 'Group.ReadWrite.All',
    'GroupMember.ReadWrite.All', 'Mail.ReadWrite', 'Mail.Send', 'Mail.Read', 'MailboxSettings.ReadWrite',
    'Files.ReadWrite.All', 'Files.Read.All', 'Sites.ReadWrite.All', 'Sites.FullControl.All', 'Sites.Read.All',
    'Sites.Manage.All', 'full_access_as_app', 'Exchange.ManageAsApp', 'EWS.AccessAsUser.All',
    'Policy.ReadWrite.ConditionalAccess', 'Policy.ReadWrite.AuthenticationMethod',
    'UserAuthenticationMethod.ReadWrite.All', 'Domain.ReadWrite.All', 'PrivilegedAccess.ReadWrite.AzureAD',
    'PrivilegedAssignmentSchedule.ReadWrite.AzureADGroup', 'DeviceManagementConfiguration.ReadWrite.All',
    'DeviceManagementManagedDevices.ReadWrite.All', 'DeviceManagementRBAC.ReadWrite.All',
    'DeviceManagementApps.ReadWrite.All', 'Chat.Read.All', 'Chat.ReadWrite.All', 'ChannelMessage.Read.All',
    'User.Export.All', 'Organization.ReadWrite.All', 'Calendars.ReadWrite', 'Contacts.ReadWrite',
    'Notes.ReadWrite.All', 'TeamSettings.ReadWrite.All', 'Policy.ReadWrite.PermissionGrant',
    'IdentityRiskyUser.ReadWrite.All', 'AuditLog.Read.All', 'Application.ReadWrite.OwnedBy',
    'DelegatedPermissionGrant.ReadWrite.All', 'RoleAssignmentSchedule.ReadWrite.Directory',
    'RoleEligibilitySchedule.ReadWrite.Directory', 'PrivilegedEligibilitySchedule.ReadWrite.AzureADGroup',
    'User-PasswordProfile.ReadWrite.All', 'User.EnableDisableAccount.All', 'User.DeleteRestore.All',
    'ServicePrincipalEndpoint.ReadWrite.All', 'Synchronization.ReadWrite.All',
    'Policy.ReadWrite.ApplicationConfiguration', 'Policy.ReadWrite.CrossTenantAccess',
    'EntitlementManagement.ReadWrite.All', 'DeviceManagementScripts.ReadWrite.All',
    'DeviceManagementManagedDevices.PrivilegedOperations.All'
)

# ----------------------------------------------------------------------------------------------
# Funcoes auxiliares
# ----------------------------------------------------------------------------------------------
function Write-Step([string]$Message) {
    Write-Host ("[{0}] {1}" -f (Get-Date -Format 'HH:mm:ss'), $Message) -ForegroundColor Cyan
}

function Invoke-GraphGetAll {
    param([Parameter(Mandatory = $true)][string]$Uri)
    $results = New-Object System.Collections.Generic.List[object]
    $next = $Uri
    while ($next) {
        Update-GraphTokenIfNeeded
        $resp = Invoke-MgGraphRequest -Method GET -Uri $next -OutputType PSObject -Headers @{ ConsistencyLevel = 'eventual' }
        if ($null -eq $resp) { throw "Resposta vazia ao consultar $next." }
        if ($resp.PSObject.Properties.Name -contains 'value') {
            foreach ($v in @($resp.value)) { if ($null -ne $v) { $results.Add($v) } }
        } else {
            $results.Add($resp)
        }
        $next = $resp.'@odata.nextLink'
    }
    return , $results.ToArray()
}

function Invoke-GraphGetAllSafe {
    param([string]$Uri, [string]$What, [string]$ObjectId)
    try {
        $rows = Invoke-GraphGetAll -Uri $Uri
        Set-CollectionState $Uri $What $ObjectId $(if ($rows.Count) { 'Coletado' } else { 'Sem resultados' })
        return , $rows
    }
    catch {
        Set-CollectionState $Uri $What $ObjectId 'Falhou' $_.Exception.Message
        Write-Warning ("Nao foi possivel ler {0}: {1}" -f $What, $_.Exception.Message)
        return , @()
    }
}

function Set-CollectionState([string]$Key, [string]$Source, [string]$ObjectId, [string]$Status, [string]$Detail) {
    $script:Coverage[$Key] = [pscustomobject][ordered]@{
        Fonte = $Source; ObjectId = $ObjectId; Estado = $Status; Detalhe = $Detail
    }
}

function Get-CollectionState([string]$Key) {
    if ($script:Coverage.ContainsKey($Key)) { return $script:Coverage[$Key].Estado }
    return 'Nao coletado'
}

function Test-CollectionComplete([string]$Key) {
    return (Get-CollectionState $Key) -in @('Coletado', 'Sem resultados')
}

function ConvertTo-UtcDate($Value) {
    if ($null -eq $Value -or "$Value" -eq '') { return $null }
    if ($Value -is [datetime]) { return $Value.ToUniversalTime() }
    if ($Value -is [datetimeoffset]) { return $Value.UtcDateTime }
    try {
        return [datetime]::Parse("$Value", [Globalization.CultureInfo]::InvariantCulture,
            [Globalization.DateTimeStyles]'AdjustToUniversal, AssumeUniversal')
    } catch { return $null }
}

function Format-Date($Value) {
    $d = ConvertTo-UtcDate $Value
    if ($null -eq $d) { return '' }
    return $d.ToString('yyyy-MM-dd')
}

function Join-List($Items, [string]$Separator = ' | ') {
    $arr = @($Items | Where-Object { $null -ne $_ -and "$_" -ne '' } | Select-Object -Unique)
    return ($arr -join $Separator)
}

function Get-Thumbprint($CustomKeyIdentifier) {
    if (-not $CustomKeyIdentifier) { return '' }
    try {
        $bytes = [Convert]::FromBase64String("$CustomKeyIdentifier")
        if ($bytes.Length -eq 20) { return ([BitConverter]::ToString($bytes) -replace '-', '') }
        return "$CustomKeyIdentifier"
    } catch { return "$CustomKeyIdentifier" }
}

$script:DirectoryObjectCache = @{}
function Resolve-DirectoryObject([string]$Id) {
    if (-not $Id) { return $null }
    if ($script:DirectoryObjectCache.ContainsKey($Id)) { return $script:DirectoryObjectCache[$Id] }
    $obj = $null
    try {
        Update-GraphTokenIfNeeded
        $r = Invoke-MgGraphRequest -Method GET -OutputType PSObject `
            -Uri ("/v1.0/directoryObjects/{0}?`$select=id,displayName,userPrincipalName,mail" -f $Id)
        $type = ("" + $r.'@odata.type') -replace '#microsoft.graph.', ''
        $obj = [pscustomobject]@{ Id = $Id; Nome = $r.displayName; UPN = $r.userPrincipalName; Tipo = $type }
    } catch {
        $obj = [pscustomobject]@{ Id = $Id; Nome = (T '(objeto removido ou sem acesso)'); UPN = ''; Tipo = (T 'desconhecido') }
    }
    $script:DirectoryObjectCache[$Id] = $obj
    return $obj
}

function Get-Owners([string]$Kind, [string]$ObjectId) {
    $list = Invoke-GraphGetAllSafe -Uri "/v1.0/$Kind/$ObjectId/owners" -What 'Owners' -ObjectId $ObjectId
    foreach ($o in $list) {
        $type = ("" + $o.'@odata.type') -replace '#microsoft.graph.', ''
        [pscustomobject]@{ Id = $o.id; Nome = $o.displayName; UPN = $o.userPrincipalName; Tipo = $type }
    }
}

$script:PermMapCache = @{}
function Get-PermissionMap($ResourceSp) {
    if ($null -eq $ResourceSp) { return $null }
    if ($script:PermMapCache.ContainsKey($ResourceSp.id)) { return $script:PermMapCache[$ResourceSp.id] }
    $m = @{ Roles = @{}; Scopes = @{}; ScopesByValue = @{} }
    foreach ($r in @($ResourceSp.appRoles)) { if ($r) { $m.Roles["$($r.id)"] = $r } }
    foreach ($s in @($ResourceSp.oauth2PermissionScopes)) {
        if ($s) { $m.Scopes["$($s.id)"] = $s; if ($s.value) { $m.ScopesByValue["$($s.value)"] = $s } }
    }
    $script:PermMapCache[$ResourceSp.id] = $m
    return $m
}

function Test-HighPrivilege([string]$ApiAppId, [string]$Permission) {
    return ($SensitiveApiIds -contains $ApiAppId -and $HighPrivilegePermissions -contains $Permission)
}

function Get-ActiveSecrets($Object, [datetime]$Now) {
    # A senha do certificado de assinatura SAML tambem aparece em passwordCredentials, mas nao e client secret
    $signing = @($Object.keyCredentials | Where-Object { $_.usage -eq 'Sign' })
    foreach ($p in @($Object.passwordCredentials)) {
        if ($null -eq $p) { continue }
        $end = ConvertTo-UtcDate $p.endDateTime
        if ($end -and $end -le $Now) { continue }
        $isSigning = @($signing | Where-Object {
            $_.keyId -eq $p.keyId -or ($p.customKeyIdentifier -and $_.customKeyIdentifier -eq $p.customKeyIdentifier)
        }).Count -gt 0
        if (-not $isSigning) { $p }
    }
}

# O mesmo AppId autentica com o secret do App Registration ou do Enterprise App
function Get-SecretSources($Registration, $ServicePrincipal, [datetime]$Now) {
    if (@(Get-ActiveSecrets $Registration $Now).Count) { 'App Registration' }
    if (@(Get-ActiveSecrets $ServicePrincipal $Now).Count) { 'Enterprise App' }
}

function Get-FederatedCredentialRows($App, [string]$Uri) {
    foreach ($f in (Invoke-GraphGetAllSafe -Uri $Uri -What 'Credenciais federadas' -ObjectId $App.id)) {
        [pscustomobject][ordered]@{
            Tipo = 'AppRegistration'; App = $App.displayName; AppId = $App.appId; ObjectId = $App.id
            TipoCredencial = 'Federada'; NomeCredencial = $f.name; KeyId = $f.id; Uso = 'Federacao'
            Inicio = ''; Fim = ''; DiasRestantes = $null; Status = 'Sem vencimento informado'
            Identificador = "Issuer: $($f.issuer) | Subject: $($f.subject) | Audiences: $($f.audiences -join ', ')"
        }
    }
}

function Get-CredentialRows {
    param($Object, [string]$Tipo, [datetime]$Now)
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($p in @($Object.passwordCredentials)) {
        if ($null -eq $p) { continue }
        $end = ConvertTo-UtcDate $p.endDateTime
        $rows.Add((New-CredentialRow -Object $Object -Tipo $Tipo -Kind 'Secret' -Name $p.displayName -KeyId $p.keyId `
            -Usage '' -Start $p.startDateTime -End $end -Ident ("Hint: " + $p.hint) -Now $Now))
    }
    foreach ($k in @($Object.keyCredentials)) {
        if ($null -eq $k) { continue }
        $end = ConvertTo-UtcDate $k.endDateTime
        $thumb = Get-Thumbprint $k.customKeyIdentifier
        $rows.Add((New-CredentialRow -Object $Object -Tipo $Tipo -Kind 'Certificado' -Name $k.displayName -KeyId $k.keyId `
            -Usage ("" + $k.usage) -Start $k.startDateTime -End $end -Ident $thumb -Now $Now))
    }
    return , $rows.ToArray()
}

function New-CredentialRow {
    param($Object, $Tipo, $Kind, $Name, $KeyId, $Usage, $Start, $End, $Ident, [datetime]$Now)
    $days = $null; $status = 'Sem data'
    if ($End) {
        $days = [int][math]::Floor(($End - $Now).TotalDays)
        if ($End -le $Now) { $status = 'Expirado' }
        elseif ($End -le $Now.AddDays($ExpiringDays)) { $status = 'Expirando' }
        else { $status = 'Valido' }
    }
    [pscustomobject][ordered]@{
        Tipo           = $Tipo
        App            = $Object.displayName
        AppId          = $Object.appId
        ObjectId       = $Object.id
        TipoCredencial = $Kind
        NomeCredencial = $Name
        KeyId          = $KeyId
        Uso            = $Usage
        Inicio         = Format-Date $Start
        Fim            = Format-Date $End
        DiasRestantes  = $days
        Status         = $status
        Identificador  = $Ident
    }
}

function Get-CredentialSummary($CredRows) {
    $secrets = @($CredRows | Where-Object { $_.TipoCredencial -eq 'Secret' })
    # SAML gera par Sign/Verify do mesmo certificado: conta certificados distintos
    $certs   = @($CredRows | Where-Object { $_.TipoCredencial -eq 'Certificado' } |
                 Sort-Object -Property @{ Expression = { "$($_.Identificador)|$($_.Fim)" } } -Unique)
    $active  = @($CredRows | Where-Object { $_.Status -ne 'Expirado' -and $_.Fim })
    $next = ''
    if ($active.Count -gt 0) { $next = ($active | Sort-Object Fim | Select-Object -First 1).Fim }
    $status = 'Sem credenciais'
    if ($CredRows.Count -gt 0) {
        if (@($CredRows | Where-Object Status -eq 'Expirando').Count -gt 0) { $status = 'Expirando' }
        elseif (@($CredRows | Where-Object Status -eq 'Sem data').Count -gt 0) { $status = 'Validade desconhecida' }
        elseif ($active.Count -eq 0) { $status = 'Todas expiradas' }
        elseif (@($CredRows | Where-Object Status -eq 'Expirado').Count -gt 0) { $status = 'Valido (com expiradas)' }
        else { $status = 'Valido' }
    }
    [pscustomobject]@{
        QtdSecrets            = $secrets.Count
        QtdCertificados       = $certs.Count
        SecretsExpirados      = @($secrets | Where-Object Status -eq 'Expirado').Count
        CertificadosExpirados = @($certs | Where-Object Status -eq 'Expirado').Count
        Expirando             = @($CredRows | Where-Object Status -eq 'Expirando').Count
        ProximoVencimento     = $next
        Status                = $status
    }
}

# ----------------------------------------------------------------------------------------------
# Relatorio HTML (JavaScript ES5: funciona em Edge, Chrome, Firefox e Internet Explorer 11)
# ----------------------------------------------------------------------------------------------
function ConvertTo-SafeJson($Obj) {
    $json = ConvertTo-Json -InputObject @($Obj) -Depth 4 -Compress
    if (-not $json) { $json = '[]' }
    # '<' e '>' so aparecem dentro de strings JSON; \u003c e \u003e sao escapes validos
    return ($json -replace '<', '\u003c' -replace '>', '\u003e')
}

function New-InventoryHtml {
    param($Inventory, $Permissions, $Credentials, $Assignments, $Coverage, $Meta, [string]$Path)

    # Vazio em portugues: o HTML exibe os dados como estao
    $dictionary = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([StringComparer]::Ordinal)
    if ($Language -eq 'en') {
        foreach ($table in @($EnglishHeaders, $EnglishValues, $EnglishText)) {
            foreach ($k in $table.Keys) { $dictionary[$k] = $table[$k] }
        }
    }

    $template = @'
<!DOCTYPE html>
<!-- saved from url=(0014)about:internet -->
<html lang="pt-BR">
<head>
<meta charset="utf-8">
<meta http-equiv="X-UA-Compatible" content="IE=edge">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title data-t>Inventario de Aplicativos - Microsoft Entra ID</title>
<style>
*{box-sizing:border-box}
body{margin:0;font-family:"Segoe UI",Arial,sans-serif;background:#f5f6f7;color:#23272b;font-size:14px}
header{background:#252b31;color:#fff;padding:20px 28px}
header h1{margin:0 0 4px;font-size:22px;font-weight:600}
header .sub{color:#cbd2d8;font-size:13px}
header .brand{font-weight:600;font-size:13px;color:#cbd2d8;margin-bottom:6px}
header .brand:empty{display:none}
#nav{padding:0 28px;background:#fff;border-bottom:1px solid #d5dadf}
#nav button{background:transparent;border:0;color:#46515b;padding:10px 16px;font-size:14px;cursor:pointer;border-bottom:3px solid transparent}
#nav button.active{color:#23272b;border-bottom-color:#46515b;font-weight:600}
main{padding:20px 28px;display:block}
#err{display:none;background:#fde7e9;color:#c50f1f;border:1px solid #c50f1f;border-radius:6px;padding:12px;margin:16px 28px;white-space:pre-wrap}
.cards{margin-bottom:12px}
.card{display:inline-block;vertical-align:top;width:190px;background:#fff;border:1px solid #e3e6ea;border-radius:8px;padding:14px 16px;margin:0 10px 10px 0}
.card .n{font-size:28px;font-weight:600;color:#23272b}
.card .l{color:#5f6b7a;font-size:12px;margin-top:2px}
.card.hi .n{color:#c50f1f}.card.md .n{color:#8a5300}
.panel{background:#fff;border:1px solid #e3e6ea;border-radius:8px;padding:16px;margin-bottom:20px}
.panel h2{font-size:16px;margin:0 0 12px;color:#23272b}
.toolbar{margin-bottom:10px}
.toolbar input,.toolbar select,.toolbar button{padding:7px 10px;border:1px solid #aeb8bf;border-radius:6px;font-size:13px;background:#fff;margin:0 6px 6px 0}
.toolbar input{width:280px}
.toolbar button{cursor:pointer;background:#37424b;color:#fff;border-color:#37424b;font-weight:600}
.toolbar .count{color:#5f6b7a;font-size:12px}
.tw{overflow:auto;max-height:70vh;border:1px solid #e3e6ea;border-radius:6px}
table{border-collapse:collapse;width:100%;font-size:13px}
th{background:#eceff1;color:#23272b;text-align:left;padding:8px;cursor:pointer;white-space:nowrap;border-bottom:1px solid #e3e6ea}
td{padding:7px 8px;border-bottom:1px solid #e3e6ea;vertical-align:top;max-width:420px;word-wrap:break-word}
tr.click{cursor:pointer}
tr.click:hover td{background:#f1f3f5}
.b{display:inline-block;padding:1px 8px;border-radius:10px;font-size:12px;font-weight:600;white-space:nowrap}
.b-Critico{background:#c50f1f;color:#fff}
.b-Alto,.b-Expirado,.b-Sim,.b-Todas{background:#fde7e9;color:#c50f1f}
.b-Medio,.b-Expirando,.b-Pendente{background:#fff4ce;color:#8a5300}
.b-Baixo,.b-Valido{background:#dff6dd;color:#0e700e}
.muted{color:#5f6b7a}
.bar{margin:4px 0;font-size:13px}
.bar .k{display:inline-block;width:300px;vertical-align:middle}
.bar .t{display:inline-block;width:50%;background:#eef1f5;border-radius:4px;height:14px;vertical-align:middle}
.bar .f{background:#56636d;height:14px;border-radius:4px}
.bar b{margin-left:8px}
#modal{position:fixed;top:0;left:0;right:0;bottom:0;background:rgba(0,0,0,.45);display:none;overflow:auto;z-index:10;padding:40px 16px}
#modal .box{background:#fff;border-radius:10px;max-width:1100px;margin:0 auto;padding:20px 24px}
#modal h2{margin:0 0 4px;color:#23272b}
#modal h3{color:#23272b;border-bottom:1px solid #d5dadf;padding-bottom:4px}
#modal .close{float:right;border:0;background:#37424b;color:#fff;border-radius:6px;padding:6px 12px;cursor:pointer}
table.kv td{border:0;padding:3px 8px}
table.kv td.k{color:#5f6b7a;width:230px}
.sec{display:none}.sec.active{display:block}
footer{color:#5f6b7a;font-size:12px;padding:0 28px 24px}
</style>
</head>
<body>
<header><div class="brand" id="brand"></div><h1 data-t>Inventario de App Registrations e Enterprise Apps</h1><div class="sub" id="sub" data-t>Carregando...</div></header>
<div id="nav">
 <button data-s="ov" class="active" data-t>Visao geral</button><button data-s="inv" data-t>Inventario</button><button data-s="perm" data-t>Permissoes</button><button data-s="cred" data-t>Credenciais</button><button data-s="asg" data-t>Usuarios e acessos</button><button data-s="cov" data-t>Cobertura</button>
</div>
<noscript><div style="background:#fde7e9;color:#c50f1f;padding:12px;margin:16px 28px">O navegador bloqueou o JavaScript deste arquivo. Abra no Microsoft Edge ou Chrome (ou clique em "Permitir conteudo bloqueado"). Os mesmos dados estao nos arquivos CSV.</div></noscript>
<div id="err"></div>
<main>
 <div class="sec active" id="s-ov">
  <div class="cards" id="cards"></div>
  <div class="panel"><h2 data-t>Apps com prioridade critica ou alta de revisao</h2><div id="t-top"></div></div>
  <div class="panel"><h2 data-t>Permissoes de alto privilegio mais concedidas</h2><div id="bars"></div></div>
  <div class="panel"><h2 data-t>Credenciais expiradas ou expirando</h2><div id="t-exp"></div></div>
 </div>
 <div class="sec" id="s-inv"><div class="panel"><div id="t-inv"></div></div></div>
 <div class="sec" id="s-perm"><div class="panel"><div id="t-perm"></div></div></div>
 <div class="sec" id="s-cred"><div class="panel"><div id="t-cred"></div></div></div>
 <div class="sec" id="s-asg"><div class="panel"><div id="t-asg"></div></div></div>
 <div class="sec" id="s-cov"><div class="panel"><p data-t>As verificacoes mostram a cobertura das fontes consultadas, nao o acesso efetivo. Sem registro de atividade nao significa que o app esteja inativo.</p><div id="t-cov"></div></div></div>
</main>
<footer data-t>Relatorio somente leitura gerado via Microsoft Graph. Clique em uma linha do inventario para ver todos os detalhes do app.</footer>
<div id="modal"><div class="box" id="mbox"></div></div>
<script type="application/json" id="d-meta">__META__</script>
<script type="application/json" id="d-inv">__INV__</script>
<script type="application/json" id="d-perm">__PERM__</script>
<script type="application/json" id="d-cred">__CRED__</script>
<script type="application/json" id="d-asg">__ASG__</script>
<script type="application/json" id="d-cov">__COV__</script>
<script type="application/json" id="d-i18n">__I18N__</script>
<script>
var DICT=null;
function T(x){return DICT&&Object.prototype.hasOwnProperty.call(DICT,x)?DICT[x]:x;}
function showError(msg){var e=document.getElementById('err');e.style.display='block';e.appendChild(document.createTextNode(T('Erro ao montar o relatorio: ')+msg+'\n'));}
window.onerror=function(m,src,line){showError(m+' ('+line+')');};
function loadData(id){
  var el=document.getElementById(id),txt=el.text||el.textContent||el.innerHTML,obj=id==='d-meta'||id==='d-i18n';
  try{var v=JSON.parse(txt);if(v===null)return [];if(Object.prototype.toString.call(v)!=='[object Array]'&&!obj)return [v];return v;}
  catch(ex){showError(id+': '+ex.message);return obj?{}:[];}
}
DICT=loadData('d-i18n');
var META=loadData('d-meta'),INV=loadData('d-inv'),PERM=loadData('d-perm'),CRED=loadData('d-cred'),ASG=loadData('d-asg'),COV=loadData('d-cov');
var ENUM={Origem:1,Habilitado:1,AtribuicaoObrigatoria:1,StatusCredenciais:1,AdminConsentDelegado:1,EstadoAtividade:1,EstadoInventario:1,AppRegistrationNoTenant:1,NivelRisco:1,TipoCredencial:1,Uso:1,Status:1,TipoPermissao:1,AltoPrivilegio:1,TipoAcesso:1,Estado:1,Fonte:1};

function s(v){return (v===null||v===undefined)?'':String(v);}
function label(col,v){return ENUM[col]===1?T(s(v)):s(v);}
function fill(text,a,b){return T(text).replace('{0}',a).replace('{1}',b);}
function num(v){var n=parseFloat(v);return isNaN(n)?0:n;}
function esc(v){return s(v).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#39;');}
function filter(a,f){var r=[];for(var i=0;i<a.length;i++){if(f(a[i]))r.push(a[i]);}return r;}
function map(a,f){var r=[];for(var i=0;i<a.length;i++){r.push(f(a[i],i));}return r;}
function byObj(a,id){return filter(a,function(x){return x.ObjectId===id;});}
var BADGE={NivelRisco:1,Status:1,AltoPrivilegio:1,StatusCredenciais:1};
function cell(col,v){
  var t=s(v);
  if(BADGE[col]&&t){return '<span class="b b-'+esc(t.split(' ')[0])+'">'+esc(label(col,t))+'</span>';}
  if(t.indexOf(' | ')>=0){return map(t.split(' | '),esc).join('<br>');}
  return esc(label(col,t));
}

function makeTable(el,rows,cols,opts){
  opts=opts||{};
  var filters=opts.filters||[],sortCol=null,sortDir=1,sel={},current=rows,MAX=2000;
  el.innerHTML='<div class="toolbar"><input type="text" placeholder="'+esc(T('Buscar...'))+'"></div><div class="tw"><table><thead></thead><tbody></tbody></table></div>';
  var tb=el.getElementsByTagName('div')[0],q=tb.getElementsByTagName('input')[0];
  for(var fi=0;fi<filters.length;fi++){
    var f=filters[fi],seen={},vals=[];
    for(var ri=0;ri<rows.length;ri++){var v=s(rows[ri][f]);if(v!==''&&!seen[v]){seen[v]=1;vals.push(v);}}
    vals.sort();
    var sl=document.createElement('select');
    sl.innerHTML='<option value="">'+esc(T(f))+': '+esc(T('todos'))+'</option>'+map(vals,function(x){return '<option value="'+esc(x)+'">'+esc(label(f,x))+'</option>';}).join('');
    sl.onchange=render;tb.appendChild(sl);sel[f]=sl;
  }
  if(opts.csv){var bt=document.createElement('button');bt.innerHTML=esc(T('Exportar filtro (CSV)'));bt.onclick=function(){exportCsv(current,cols,T(opts.csv));};tb.appendChild(bt);}
  var cnt=document.createElement('span');cnt.className='count';tb.appendChild(cnt);
  q.onkeyup=render;q.onchange=render;
  var table=el.getElementsByTagName('table')[0],thead=table.tHead,tbody=table.tBodies[0];
  var hr=thead.insertRow(-1);
  for(var ci=0;ci<cols.length;ci++){(function(c){var th=document.createElement('th');th.innerHTML=esc(T((opts.headers||{})[c]||c))+' &#8597;';th.onclick=function(){sortDir=(sortCol===c)?-sortDir:1;sortCol=c;render();};hr.appendChild(th);})(cols[ci]);}
  var searchCols=cols.concat(opts.searchExtra||[]);
  function render(){
    var term=s(q.value).replace(/^\s+|\s+$/g,'').toLowerCase();
    current=filter(rows,function(r){
      for(var k in sel){if(sel.hasOwnProperty(k)&&sel[k].value&&s(r[k])!==sel[k].value)return false;}
      if(!term)return true;
      for(var i=0;i<searchCols.length;i++){var v=r[searchCols[i]];if((s(v)+'\n'+label(searchCols[i],v)).toLowerCase().indexOf(term)>=0)return true;}
      return false;
    });
    if(sortCol){current=current.slice(0).sort(function(a,b){var x=a[sortCol],y=b[sortCol];
      if(x!==''&&y!==''&&!isNaN(parseFloat(x))&&!isNaN(parseFloat(y))&&isFinite(x)&&isFinite(y))return (parseFloat(x)-parseFloat(y))*sortDir;
      x=s(x).toLowerCase();y=s(y).toLowerCase();return (x<y?-1:x>y?1:0)*sortDir;});}
    var h=[];
    for(var i=0;i<current.length&&i<MAX;i++){
      var r=current[i],tds=[];
      for(var c=0;c<cols.length;c++){tds.push('<td>'+cell(cols[c],r[cols[c]])+'</td>');}
      h.push('<tr'+(opts.onRow?' class="click" data-i="'+i+'"':'')+'>'+tds.join('')+'</tr>');
    }
    if(current.length>MAX){h.push('<tr><td colspan="'+cols.length+'" class="muted">'+esc(fill('Mostrando {0} de {1}. Refine a busca ou use o CSV.',MAX,current.length))+'</td></tr>');}
    if(current.length===0){h.push('<tr><td colspan="'+cols.length+'" class="muted">'+esc(T('Nenhum registro.'))+'</td></tr>');}
    // IE nao permite innerHTML em tbody: recria a tabela inteira
    var tmp=document.createElement('div');
    tmp.innerHTML='<table><tbody>'+h.join('')+'</tbody></table>';
    var nb=tmp.getElementsByTagName('tbody')[0];
    table.replaceChild(nb,tbody);tbody=nb;
    if(opts.onRow){var trs=tbody.getElementsByTagName('tr');for(var t=0;t<trs.length;t++){if(trs[t].className==='click'){trs[t].onclick=function(){opts.onRow(current[parseInt(this.getAttribute('data-i'),10)]);};}}}
    cnt.innerHTML=esc(current.length+' '+T('de')+' '+rows.length+' '+T('registros'));
  }
  render();
}

function exportCsv(rows,cols,name){
  function q(v){return '"'+s(v).replace(/"/g,'""')+'"';}
  var lines=[map(cols,function(c){return q(T(c));}).join(';')];
  for(var i=0;i<rows.length;i++){lines.push(map(cols,function(c){return q(label(c,rows[i][c]));}).join(';'));}
  var blob=new Blob(['\ufeff'+lines.join('\r\n')],{type:'text/csv;charset=utf-8'});
  if(window.navigator&&window.navigator.msSaveOrOpenBlob){window.navigator.msSaveOrOpenBlob(blob,name);return;}
  var a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;document.body.appendChild(a);a.click();document.body.removeChild(a);
}

function openDetail(r){
  var box=document.getElementById('mbox'),kv=[];
  for(var k in r){if(r.hasOwnProperty(k))kv.push('<tr><td class="k">'+esc(T(k))+'</td><td>'+cell(k,r[k])+'</td></tr>');}
  box.innerHTML='<button class="close" id="btn-close">'+esc(T('Fechar'))+'</button><h2>'+esc(r.Nome)+'</h2><div class="muted">'+esc(r.Tipo)+' &middot; AppId '+esc(r.AppId)+'</div>'
    +'<table class="kv">'+kv.join('')+'</table><h3>'+esc(T('Permissoes'))+'</h3><div id="d-p"></div><h3>'+esc(T('Credenciais'))+'</h3><div id="d-c"></div><h3>'+esc(T('Usuarios e acessos'))+'</h3><div id="d-a"></div>';
  document.getElementById('btn-close').onclick=closeDetail;
  makeTable(document.getElementById('d-p'),byObj(PERM,r.ObjectId),['API','Permissao','TipoPermissao','Descricao','Status','AbrangenciaConsentimento','AltoPrivilegio']);
  makeTable(document.getElementById('d-c'),byObj(CRED,r.ObjectId),['TipoCredencial','NomeCredencial','Uso','Inicio','Fim','DiasRestantes','Status','Identificador']);
  makeTable(document.getElementById('d-a'),byObj(ASG,r.ObjectId),['TipoAcesso','PrincipalTipo','PrincipalNome','PrincipalUPN','Role','Detalhe','Data']);
  document.getElementById('modal').style.display='block';
}
function closeDetail(){document.getElementById('modal').style.display='none';}
document.getElementById('modal').onclick=function(e){e=e||window.event;var t=e.target||e.srcElement;if(t.id==='modal')closeDetail();};
document.onkeydown=function(e){e=e||window.event;if(e.keyCode===27)closeDetail();};

function step(name,fn){try{fn();}catch(ex){showError(name+': '+(ex&&ex.message?ex.message:ex));}}

step('abas',function(){
  var btns=document.getElementById('nav').getElementsByTagName('button');
  for(var i=0;i<btns.length;i++){btns[i].onclick=function(){
    for(var j=0;j<btns.length;j++){btns[j].className=(btns[j]===this)?'active':'';}
    var secs=document.getElementsByTagName('main')[0].children;
    for(var k=0;k<secs.length;k++){secs[k].className=(secs[k].id==='s-'+this.getAttribute('data-s'))?'sec active':'sec';}
  };}
});

step('idioma',function(){
  var nodes=document.querySelectorAll('[data-t]');
  for(var i=0;i<nodes.length;i++){nodes[i].textContent=T(nodes[i].textContent);}
});

step('cabecalho',function(){
  document.getElementById('brand').innerHTML=esc(META.company||'');
  if(META.company){document.title=META.company+' - '+document.title;}
  document.getElementById('sub').innerHTML=esc('Tenant: '+s(META.tenant===undefined?'':T(META.tenant))+' ('+s(META.tenantId)+') | '+T('Gerado em')+' '+s(META.generated)+' | '+T('Conta')+': '+s(META.account)
    +' | '+T('Apps Microsoft')+': '+T(s(META.microsoft))+' | Managed identities: '+T(s(META.managed))+' | '+T('Atividade app-only')+': '+T(s(META.signIn)));
});

step('resumo',function(){
  var regs=filter(INV,function(r){return r.Tipo==='AppRegistration';}),ents=filter(INV,function(r){return r.Tipo==='EnterpriseApp';});
  function c(a,f){return filter(a,f).length;}
  var cards=[
   ['App Registrations',regs.length,''],['Enterprise Apps',ents.length,''],
   ['Prioridade critica',c(INV,function(r){return r.NivelRisco==='Critico';}),'hi'],
   ['Prioridade alta',c(INV,function(r){return r.NivelRisco==='Alto';}),'hi'],['Prioridade media',c(INV,function(r){return r.NivelRisco==='Medio';}),'md'],
   ['Inventario parcial',c(INV,function(r){return r.EstadoInventario==='Parcial';}),'md'],
   ['Secrets',c(CRED,function(x){return x.TipoCredencial==='Secret';}),''],['Certificados',c(CRED,function(x){return x.TipoCredencial==='Certificado';}),''],
   ['Credenciais federadas',c(CRED,function(x){return x.TipoCredencial==='Federada';}),''],
   ['Credenciais expiradas',c(CRED,function(x){return x.Status==='Expirado';}),'hi'],[fill('Expirando em {0} dias',s(META.expiringDays)),c(CRED,function(x){return x.Status==='Expirando';}),'md'],
   ['App Regs sem owner retornado',c(regs,function(r){return s(r.QtdOwners)!==''&&num(r.QtdOwners)===0;}),'md'],['Apps com role no Entra ID',c(ents,function(r){return !!r.RolesEntraID;}),'hi'],
   ['Perm. alto privilegio concedidas',c(PERM,function(p){return p.AltoPrivilegio==='Sim'&&p.Tipo==='EnterpriseApp';}),'hi'],
   ['Consentimentos de usuarios',c(ASG,function(a){return s(a.TipoAcesso).indexOf('Consentimento')===0;}),'']
  ];
  document.getElementById('cards').innerHTML=map(cards,function(x){return '<div class="card '+x[2]+'"><div class="n">'+x[1]+'</div><div class="l">'+esc(T(x[0]))+'</div></div>';}).join('');
});

step('risco alto',function(){makeTable(document.getElementById('t-top'),filter(INV,function(r){return r.NivelRisco==='Critico'||r.NivelRisco==='Alto';}),['NivelRisco','Tipo','Nome','Origem','RolesEntraID','MotivosRisco'],{onRow:openDetail});});
step('inventario',function(){makeTable(document.getElementById('t-inv'),INV,['NivelRisco','EstadoInventario','Tipo','Nome','AppId','Origem','QtdOwners','QtdSecrets','QtdCertificados','QtdFederadas','ProximoVencimento','StatusCredenciais','QtdPermAplicacao','QtdPermDelegadas','QtdAtribuidos','RolesEntraID','UltimoLogin','EstadoAtividade','MotivosRisco'],
  {headers:{NivelRisco:'Prioridade de revisao',UltimoLogin:'Ultima atividade app-only (cliente)'},filters:['Tipo','NivelRisco','EstadoInventario','Origem','StatusCredenciais','Habilitado'],onRow:openDetail,csv:'inventario-filtrado.csv',searchExtra:['Owners','PermissoesAplicacao','PermissoesDelegadas','UsuariosGruposAtribuidos','UsuariosQueConsentiram','ObjectId','Publicador']});});
step('permissoes',function(){makeTable(document.getElementById('t-perm'),PERM,['Tipo','App','API','Permissao','TipoPermissao','Descricao','Status','AbrangenciaConsentimento','DataConcessao','AltoPrivilegio'],{filters:['Tipo','TipoPermissao','Status','AltoPrivilegio','API'],csv:'permissoes-filtrado.csv'});});
step('credenciais',function(){makeTable(document.getElementById('t-cred'),CRED,['Tipo','App','AppId','TipoCredencial','NomeCredencial','Uso','Inicio','Fim','DiasRestantes','Status','Identificador'],{filters:['Tipo','TipoCredencial','Status'],csv:'credenciais-filtrado.csv'});});
step('vencimentos',function(){makeTable(document.getElementById('t-exp'),filter(CRED,function(x){return x.Status==='Expirado'||x.Status==='Expirando';}),['Status','Tipo','App','TipoCredencial','NomeCredencial','Fim','DiasRestantes']);});
step('acessos',function(){makeTable(document.getElementById('t-asg'),ASG,['Tipo','App','TipoAcesso','PrincipalTipo','PrincipalNome','PrincipalUPN','Role','Detalhe','Data'],{filters:['Tipo','TipoAcesso','PrincipalTipo'],csv:'acessos-filtrado.csv'});});
step('cobertura',function(){var el=document.getElementById('t-cov');if(!COV.length){el.textContent=T('Cobertura indisponivel nestes arquivos CSV.');return;}makeTable(el,COV,['Fonte','ObjectId','Estado','Detalhe'],{filters:['Fonte','Estado'],csv:'cobertura-filtrada.csv'});});
step('grafico',function(){
  var hp={},keys=[];
  for(var i=0;i<PERM.length;i++){var p=PERM[i];if(p.AltoPrivilegio==='Sim'&&p.Tipo==='EnterpriseApp'){var k=p.Permissao+' ('+T(p.TipoPermissao)+')';if(!hp[k]){hp[k]=0;keys.push(k);}hp[k]++;}}
  keys.sort(function(a,b){return hp[b]-hp[a];});keys=keys.slice(0,15);
  var mx=keys.length?hp[keys[0]]:1;
  document.getElementById('bars').innerHTML=keys.length?map(keys,function(k){return '<div class="bar"><span class="k">'+esc(k)+'</span><span class="t"><div class="f" style="width:'+Math.round(hp[k]/mx*100)+'%"></div></span><b>'+hp[k]+'</b></div>';}).join(''):'<span class="muted">'+esc(T('Nenhuma permissao de alto privilegio concedida.'))+'</span>';
});
</script>
</body>
</html>
'@

    $metaJson = (ConvertTo-Json -InputObject $Meta -Compress) -replace '<', '\u003c' -replace '>', '\u003e'
    $html = $template.Replace('__META__', $metaJson)
    $html = $html.Replace('__INV__',  (ConvertTo-SafeJson $Inventory))
    $html = $html.Replace('__PERM__', (ConvertTo-SafeJson $Permissions))
    $html = $html.Replace('__CRED__', (ConvertTo-SafeJson $Credentials))
    $html = $html.Replace('__ASG__',  (ConvertTo-SafeJson $Assignments))
    $html = $html.Replace('__COV__',  (ConvertTo-SafeJson $Coverage))
    $html = $html.Replace('__I18N__', ((ConvertTo-Json -InputObject $dictionary -Compress) -replace '<', '\u003c' -replace '>', '\u003e'))
    if ($Language -eq 'en') {
        $html = $html.Replace('<html lang="pt-BR">', '<html lang="en">')
        $html = [regex]::Replace($html, '(?s)<noscript>.*?</noscript>', '<noscript><div style="background:#fde7e9;color:#c50f1f;padding:12px;margin:16px 28px">The browser blocked JavaScript in this file. Open it in Microsoft Edge or Chrome. The same data is in the CSV files.</div></noscript>')
    }
    [System.IO.File]::WriteAllText($Path, $html, (New-Object System.Text.UTF8Encoding($true)))
}

# ----------------------------------------------------------------------------------------------
# Modo -FromCsvFolder: gera so o HTML a partir dos CSVs de uma execucao anterior (sem Graph)
# ----------------------------------------------------------------------------------------------
if ($FromCsvFolder) {
    $FromCsvFolder = (Resolve-Path $FromCsvFolder).Path
    $source = if (Test-Path (Join-Path $FromCsvFolder ($FileNames.pt.Apps + '.csv'))) { 'pt' } else { 'en' }
    $sourceNames = $FileNames[$source]
    function Import-InvCsv([string]$Name) {
        $p = Join-Path $FromCsvFolder "$Name.csv"
        if (-not (Test-Path $p) -or (Get-Item $p).Length -lt 5) { return , @() }
        $first = Get-Content -Path $p -TotalCount 1
        $delim = if ($first -match ';') { ';' } else { ',' }
        $rows = @(Import-Csv -Path $p -Delimiter $delim)
        if ($source -eq 'en') { $rows = @(ConvertFrom-EnglishRows $rows) }
        return , $rows
    }
    $inv = Import-InvCsv $sourceNames.Apps
    foreach ($row in $inv) {
        if ($row.PSObject.Properties['UltimoLogin'] -and -not $row.PSObject.Properties['EstadoAtividade']) {
            $row | Add-Member -NotePropertyName UltimoLoginLegado -NotePropertyValue $row.UltimoLogin
            $row | Add-Member -NotePropertyName EstadoAtividade -NotePropertyValue 'Legado - cliente/recurso nao distinguido'
            $row.UltimoLogin = ''
        }
    }
    $coverageRows = Import-InvCsv $sourceNames.Coverage
    $activity = $coverageRows | Where-Object Fonte -eq 'Atividade app-only como cliente' | Select-Object -First 1
    $meta = [pscustomobject]@{
        tenant = '(gerado a partir dos CSVs)'; tenantId = ''; account = ''
        generated = (Get-Item (Join-Path $FromCsvFolder ($sourceNames.Apps + '.csv'))).LastWriteTime.ToString('yyyy-MM-dd HH:mm')
        expiringDays = $ExpiringDays; microsoft = 'ver CSV'; managed = 'ver CSV'
        signIn = $(if ($activity) { $activity.Estado } else { 'Cobertura indisponivel' }); company = $CompanyName
    }
    $htmlPath = Join-Path $FromCsvFolder ($FileNames[$Language].Apps + '.html')
    New-InventoryHtml -Inventory $inv -Permissions (Import-InvCsv $sourceNames.Permissions) `
        -Credentials (Import-InvCsv $sourceNames.Credentials) -Assignments (Import-InvCsv $sourceNames.Assignments) `
        -Coverage $coverageRows -Meta $meta -Path $htmlPath
    Write-Host "HTML gerado: $htmlPath ($($inv.Count) apps)" -ForegroundColor Green
    return
}
# ----------------------------------------------------------------------------------------------
# Login por device code feito pelo proprio script.
# O -UseDeviceCode do Microsoft.Graph.Authentication 2.34+ tem um bug: o login funciona, mas
# toda chamada seguinte falha com "DeviceCodeCredential authentication failed: Object reference
# not set to an instance of an object" (github.com/microsoftgraph/msgraph-sdk-powershell/issues/3495).
# Aqui o token e obtido direto no Entra ID e entregue ao SDK com Connect-MgGraph -AccessToken,
# com renovacao automatica (refresh token) para inventarios longos.
# ----------------------------------------------------------------------------------------------
$script:DcClientId     = '14d82eec-204b-4c2f-b7e8-296a70dab67e'   # Microsoft Graph Command Line Tools
$script:DcTenant       = 'organizations'
$script:DcScope        = ''
$script:RefreshToken   = $null
$script:TokenExpiry    = [datetime]::MaxValue
$script:TokenClaims    = $null

function Get-ErrorBodyJson($ErrorRecord) {
    $txt = $null
    if ($ErrorRecord.ErrorDetails -and $ErrorRecord.ErrorDetails.Message) { $txt = $ErrorRecord.ErrorDetails.Message }
    elseif ($ErrorRecord.Exception.Response) {
        try {
            $sr = New-Object System.IO.StreamReader($ErrorRecord.Exception.Response.GetResponseStream())
            $txt = $sr.ReadToEnd()
        } catch { }
    }
    if ($txt) { try { return ($txt | ConvertFrom-Json) } catch { } }
    return $null
}

function ConvertFrom-JwtPayload([string]$Jwt) {
    try {
        $p = $Jwt.Split('.')[1].Replace('-', '+').Replace('_', '/')
        switch ($p.Length % 4) { 2 { $p += '==' } 3 { $p += '=' } }
        return ([Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($p)) | ConvertFrom-Json)
    } catch { return $null }
}

function Set-GraphToken($TokenResponse) {
    $script:TokenExpiry = (Get-Date).ToUniversalTime().AddSeconds([int]$TokenResponse.expires_in)
    if ($TokenResponse.refresh_token) { $script:RefreshToken = $TokenResponse.refresh_token }
    $script:TokenClaims = ConvertFrom-JwtPayload $TokenResponse.access_token
    $p = @{}
    if ((Get-Command Connect-MgGraph).Parameters['AccessToken'].ParameterType -eq [securestring]) {
        $p.AccessToken = ConvertTo-SecureString -String $TokenResponse.access_token -AsPlainText -Force
    } else { $p.AccessToken = $TokenResponse.access_token }
    if ((Get-Command Connect-MgGraph).Parameters.ContainsKey('NoWelcome')) { $p.NoWelcome = $true }
    Connect-MgGraph @p | Out-Null
}

function Connect-GraphDeviceCode {
    param([string[]]$Scopes, [string]$Tenant)
    if ($Tenant) { $script:DcTenant = $Tenant }
    $script:DcScope = ((@($Scopes) | ForEach-Object { "https://graph.microsoft.com/$_" }) + 'offline_access', 'openid', 'profile') -join ' '
    $base = "https://login.microsoftonline.com/$($script:DcTenant)/oauth2/v2.0"
    $dc = Invoke-RestMethod -Method POST -Uri "$base/devicecode" -Body @{ client_id = $script:DcClientId; scope = $script:DcScope }
    Write-Host ''
    Write-Host ('   ' + $dc.message) -ForegroundColor Yellow
    Write-Host ''
    $interval = [int]$dc.interval; if ($interval -lt 1) { $interval = 5 }
    $deadline = (Get-Date).AddSeconds([int]$dc.expires_in)
    while ((Get-Date) -lt $deadline) {
        Start-Sleep -Seconds $interval
        try {
            $tok = Invoke-RestMethod -Method POST -Uri "$base/token" -Body @{
                grant_type  = 'urn:ietf:params:oauth:grant-type:device_code'
                client_id   = $script:DcClientId
                device_code = $dc.device_code
            }
            Set-GraphToken $tok
            return
        } catch {
            $err = Get-ErrorBodyJson $_
            $code = if ($err) { $err.error } else { '' }
            if ($code -eq 'authorization_pending') { continue }
            if ($code -eq 'slow_down') { $interval += 5; continue }
            $desc = if ($err) { $err.error_description } else { $_.Exception.Message }
            throw "Falha no login por device code: $code $desc"
        }
    }
    throw 'Tempo do codigo de login esgotado. Execute o script novamente.'
}

function Update-GraphTokenIfNeeded {
    if (-not $script:RefreshToken) { return }
    if ((Get-Date).ToUniversalTime() -lt $script:TokenExpiry.AddMinutes(-5)) { return }
    Write-Host '   Renovando token de acesso...' -ForegroundColor DarkGray
    $tok = Invoke-RestMethod -Method POST -Uri "https://login.microsoftonline.com/$($script:DcTenant)/oauth2/v2.0/token" -Body @{
        grant_type = 'refresh_token'; client_id = $script:DcClientId; refresh_token = $script:RefreshToken; scope = $script:DcScope
    }
    Set-GraphToken $tok
}

# ----------------------------------------------------------------------------------------------
# Conexao
# ----------------------------------------------------------------------------------------------
$appOnly = $ClientId -or $CertificateThumbprint
if ($appOnly -and (-not ($TenantId -and $ClientId -and $CertificateThumbprint) -or $SkipConnect -or $UseDeviceCode)) {
    throw 'App-only requer TenantId, ClientId e CertificateThumbprint, sem SkipConnect ou UseDeviceCode.'
}
if ($SkipConnect -and -not $TenantId) { throw 'Informe TenantId ao usar SkipConnect para validar a sessao existente.' }

if (-not $SkipConnect) {
    if (-not (Get-Command Connect-MgGraph -ErrorAction SilentlyContinue)) {
        try { Import-Module Microsoft.Graph.Authentication -ErrorAction Stop }
        catch { throw "Modulo Microsoft.Graph.Authentication nao encontrado. Instale com: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser" }
    }
    $connectParams = @{}
    if ((Get-Command Connect-MgGraph).Parameters.ContainsKey('NoWelcome')) { $connectParams.NoWelcome = $true }
    if ($appOnly) {
        $connectParams.TenantId = $TenantId
        $connectParams.ClientId = $ClientId
        $connectParams.CertificateThumbprint = $CertificateThumbprint
    } else {
        $scopes = @('Application.Read.All', 'Directory.Read.All', 'RoleManagement.Read.Directory')
        if ($IncludeSignInActivity) { $scopes += 'AuditLog.Read.All' }
        $connectParams.Scopes = $scopes
        if ($TenantId) { $connectParams.TenantId = $TenantId }
    }
    # Device code: obrigatorio no Azure Cloud Shell / servidores sem navegador
    $isCloudShell = ($env:ACC_CLOUD -or $env:AZUREPS_HOST_ENVIRONMENT -like 'cloud-shell*' -or $env:ACC_TERM_ID)
    if (-not $connectParams.ContainsKey('CertificateThumbprint') -and ($UseDeviceCode -or $isCloudShell)) {
        Write-Step 'Conectando ao Microsoft Graph (device code)...'
        Connect-GraphDeviceCode -Scopes $connectParams.Scopes -Tenant $TenantId
    } else {
        Write-Step 'Conectando ao Microsoft Graph...'
        Connect-MgGraph @connectParams | Out-Null
    }
}

$ctx = Get-MgContext
if (-not $ctx) { throw 'Sem contexto do Microsoft Graph. Execute Connect-MgGraph ou remova -SkipConnect.' }
$CurrentTenantId = $ctx.TenantId
$CurrentAccount = "$($ctx.Account)"
if ($script:TokenClaims) {
    if (-not $CurrentTenantId) { $CurrentTenantId = $script:TokenClaims.tid }
    if (-not $CurrentAccount) { $CurrentAccount = $script:TokenClaims.upn; if (-not $CurrentAccount) { $CurrentAccount = $script:TokenClaims.unique_name } }
}
$now = (Get-Date).ToUniversalTime()

$org = Invoke-GraphGetAll -Uri '/v1.0/organization?$select=id,displayName,verifiedDomains'
if ($org.Count -ne 1 -or -not $org[0].id) { throw 'O Graph nao retornou uma organizacao identificavel.' }
if ($CurrentTenantId -and $CurrentTenantId -ne $org[0].id) { throw 'O contexto Graph e a organizacao retornada pertencem a tenants diferentes.' }
if ($TenantId -and $TenantId -ne $org[0].id -and $TenantId -notin @($org[0].verifiedDomains | ForEach-Object name)) {
    throw "Tenant solicitado ($TenantId) nao corresponde ao tenant do Graph ($($org[0].id))."
}
$CurrentTenantId = $org[0].id
$tenantName = if ($org[0].displayName) { $org[0].displayName } else { $CurrentTenantId }
Write-Step ("Tenant: {0} ({1}) - conta: {2}" -f $tenantName, $CurrentTenantId, $CurrentAccount)

# ----------------------------------------------------------------------------------------------
# Coleta em massa
# ----------------------------------------------------------------------------------------------
Write-Step 'Lendo Service Principals (Enterprise Apps)...'
$allSps = Invoke-GraphGetAll -Uri ('/v1.0/servicePrincipals?$top=999&$select=id,appId,displayName,servicePrincipalType,' +
    'appOwnerOrganizationId,accountEnabled,appRoleAssignmentRequired,passwordCredentials,keyCredentials,tags,' +
    'preferredSingleSignOnMode,replyUrls,homepage,publisherName,verifiedPublisher,appRoles,oauth2PermissionScopes,' +
    'signInAudience,notes,servicePrincipalNames')
$spById = @{}; $spByAppId = @{}
foreach ($sp in $allSps) { $spById[$sp.id] = $sp; if ($sp.appId) { $spByAppId[$sp.appId] = $sp } }
Set-CollectionState 'ServicePrincipals' 'Enterprise Apps' '' $(if ($allSps.Count) { 'Coletado' } else { 'Sem resultados' })
Write-Host ("   {0} service principals" -f $allSps.Count)

Write-Step 'Lendo App Registrations...'
$allApps = Invoke-GraphGetAll -Uri ('/v1.0/applications?$top=999&$select=id,appId,displayName,createdDateTime,signInAudience,' +
    'passwordCredentials,keyCredentials,requiredResourceAccess,web,spa,publicClient,publisherDomain,notes,tags,' +
    'identifierUris,verifiedPublisher')
Set-CollectionState 'Applications' 'App Registrations' '' $(if ($allApps.Count) { 'Coletado' } else { 'Sem resultados' })
Write-Host ("   {0} app registrations" -f $allApps.Count)

Write-Step 'Lendo consentimentos delegados (oauth2PermissionGrants)...'
$grantUri = '/v1.0/oauth2PermissionGrants'
$allGrants = Invoke-GraphGetAllSafe -Uri $grantUri -What 'Consentimentos delegados'
$grantsComplete = Test-CollectionComplete $grantUri
$grantsByClient = @{}
foreach ($g in $allGrants) {
    if (-not $grantsByClient.ContainsKey($g.clientId)) { $grantsByClient[$g.clientId] = New-Object System.Collections.Generic.List[object] }
    $grantsByClient[$g.clientId].Add($g)
}
Write-Host ("   {0} consentimentos" -f $allGrants.Count)

Write-Step 'Lendo roles do Entra ID atribuidas...'
$roleDefUri = '/v1.0/roleManagement/directory/roleDefinitions?$select=id,displayName'
$roleDefs = Invoke-GraphGetAllSafe -Uri $roleDefUri -What 'Definicoes de roles do Entra'
$roleDefById = @{}; foreach ($rd in $roleDefs) { $roleDefById[$rd.id] = $rd.displayName }
$roleAssignments = @()
try {
    $roleAssignments = Invoke-GraphGetAll -Uri '/v1.0/roleManagement/directory/roleAssignments?$select=id,principalId,roleDefinitionId,directoryScopeId'
    Set-CollectionState 'EntraRoles' 'Atribuicoes de roles do Entra' '' $(if ($roleAssignments.Count) { 'Coletado' } else { 'Sem resultados' })
} catch {
    $failure = $_.Exception.Message
    Write-Warning "Nao foi possivel ler atribuicoes de roles do Entra: $($_.Exception.Message)"
    if ($roleDefs.Count) {
        $fallback = New-Object System.Collections.Generic.List[object]
        $failed = 0
        foreach ($rd in $roleDefs) {
            $uri = "/v1.0/roleManagement/directory/roleAssignments?`$filter=roleDefinitionId eq '$($rd.id)'"
            foreach ($ra in (Invoke-GraphGetAllSafe -Uri $uri -What (T 'Atribuicoes de {0}' $rd.displayName))) { $fallback.Add($ra) }
            if (-not (Test-CollectionComplete $uri)) { $failed++ }
        }
        $roleAssignments = $fallback.ToArray()
        $state = if ($failed -eq $roleDefs.Count) { 'Falhou' } elseif ($failed) { 'Parcial' } elseif ($fallback.Count) { 'Coletado' } else { 'Sem resultados' }
        Set-CollectionState 'EntraRoles' 'Atribuicoes de roles do Entra' '' $state (T 'Consulta por role; falhas: {0}. Consulta inicial: {1}' $failed $failure)
    } else {
        Set-CollectionState 'EntraRoles' 'Atribuicoes de roles do Entra' '' 'Falhou' $failure
    }
}
$rolesByPrincipal = @{}
$rolesComplete = (Test-CollectionComplete 'EntraRoles') -and (Test-CollectionComplete $roleDefUri)
foreach ($ra in $roleAssignments) {
    $name = $roleDefById[$ra.roleDefinitionId]; if (-not $name) { $name = $ra.roleDefinitionId }
    if ($ra.directoryScopeId -and $ra.directoryScopeId -ne '/') { $name = T '{0} (escopo: {1})' $name $ra.directoryScopeId }
    if (-not $rolesByPrincipal.ContainsKey($ra.principalId)) { $rolesByPrincipal[$ra.principalId] = New-Object System.Collections.Generic.List[string] }
    $rolesByPrincipal[$ra.principalId].Add($name)
}

$signInUri = '/beta/reports/servicePrincipalSignInActivities'
$signInByAppId = @{}
if ($IncludeSignInActivity) {
    Write-Step 'Lendo atividade de service principals (Graph beta)...'
    $acts = Invoke-GraphGetAllSafe -Uri $signInUri -What 'Atividade app-only como cliente'
    foreach ($a in $acts) {
        $d = ConvertTo-UtcDate $a.applicationAuthenticationClientSignInActivity.lastSignInDateTime
        if ($a.appId -and $d -and (-not $signInByAppId.ContainsKey($a.appId) -or $d -gt $signInByAppId[$a.appId])) {
            $signInByAppId[$a.appId] = $d
        }
    }
} else {
    Set-CollectionState $signInUri 'Atividade app-only como cliente' '' 'Nao solicitado'
}

function Get-ClientSignIn([string]$AppId) {
    if ($signInByAppId.ContainsKey($AppId)) { return $signInByAppId[$AppId].ToString('o') }
    return ''
}

function Get-ClientSignInState([string]$AppId) {
    if (-not (Test-CollectionComplete $signInUri)) { return Get-CollectionState $signInUri }
    if ($signInByAppId.ContainsKey($AppId)) { return 'Observado' }
    return 'Sem registro de atividade como cliente'
}

function Get-ReviewPriority([int]$Level, [bool]$Complete) {
    if ($Level -eq 0 -and -not $Complete) { return 'Indeterminada' }
    return @('Baixo', 'Medio', 'Alto', 'Critico')[$Level]
}

# ----------------------------------------------------------------------------------------------
# Processamento: Enterprise Apps
# ----------------------------------------------------------------------------------------------
$inventory   = New-Object System.Collections.Generic.List[object]
$permRows    = New-Object System.Collections.Generic.List[object]
$credRowsAll = New-Object System.Collections.Generic.List[object]
$assignRows  = New-Object System.Collections.Generic.List[object]
$grantedKeysBySp = @{}
$assignedCountBySp = @{}  # qtd de usuarios/grupos atribuidos por SP
$accessBySp = @{}         # acesso de aplicacao concedido, usado na linha do App Registration

$appIdsWithRegistration = @{}; foreach ($a in $allApps) { $appIdsWithRegistration[$a.appId] = $a }

$spsToProcess = New-Object System.Collections.Generic.List[object]
foreach ($sp in $allSps) {
    $origin = 'Terceiro (externo)'
    if ($sp.servicePrincipalType -eq 'ManagedIdentity') { $origin = 'Managed Identity' }
    elseif ($sp.appOwnerOrganizationId -eq $CurrentTenantId) { $origin = 'Interno (este tenant)' }
    elseif ($MicrosoftTenantIds -contains $sp.appOwnerOrganizationId) { $origin = 'Microsoft' }
    elseif ($sp.servicePrincipalType -and $sp.servicePrincipalType -ne 'Application') { $origin = T 'Outro ({0})' $sp.servicePrincipalType }

    $include = $true
    if ($origin -eq 'Managed Identity' -and $ExcludeManagedIdentities) { $include = $false }
    if ($include) {
        $sp | Add-Member -NotePropertyName '_Origem' -NotePropertyValue $origin -Force
        $spsToProcess.Add($sp)
    }
}
Write-Step ("Analisando {0} Enterprise Apps (de {1})..." -f $spsToProcess.Count, $allSps.Count)

$i = 0
foreach ($sp in $spsToProcess) {
    $i++
    Write-Progress -Activity 'Enterprise Apps' -Status ("{0}/{1} {2}" -f $i, $spsToProcess.Count, $sp.displayName) -PercentComplete (($i / [math]::Max(1, $spsToProcess.Count)) * 100)
    $granted = New-Object 'System.Collections.Generic.HashSet[string]'
    $risk = New-Object System.Collections.Generic.List[string]
    $riskLevel = 0   # 0 baixo, 1 medio, 2 alto, 3 critico
    $hasHighPrivAppPerm = $false

    # --- Owners
    $ownerUri = "/v1.0/servicePrincipals/$($sp.id)/owners"
    $owners = @(Get-Owners -Kind 'servicePrincipals' -ObjectId $sp.id)
    foreach ($o in $owners) {
        $assignRows.Add([pscustomobject][ordered]@{
            Tipo = 'EnterpriseApp'; App = $sp.displayName; AppId = $sp.appId; ObjectId = $sp.id
            TipoAcesso = 'Owner'; PrincipalTipo = $o.Tipo; PrincipalNome = $o.Nome; PrincipalUPN = $o.UPN; PrincipalId = $o.Id
            Role = (T 'Owner do Enterprise App'); Detalhe = ''; Data = ''
        })
    }

    # --- Permissoes de aplicacao concedidas (app roles)
    $appPerms = New-Object System.Collections.Generic.List[string]
    $appPermUri = "/v1.0/servicePrincipals/$($sp.id)/appRoleAssignments"
    $assignments = Invoke-GraphGetAllSafe -Uri $appPermUri -What 'Permissoes de aplicacao concedidas' -ObjectId $sp.id
    foreach ($a in $assignments) {
        $res = $spById[$a.resourceId]
        $map = Get-PermissionMap $res
        $value = $a.appRoleId; $desc = ''
        if ($map -and $map.Roles.ContainsKey("$($a.appRoleId)")) {
            $role = $map.Roles["$($a.appRoleId)"]; $value = $role.value; if (-not $value) { $value = $role.displayName }; $desc = $role.displayName
        } elseif ("$($a.appRoleId)" -eq '00000000-0000-0000-0000-000000000000') { $value = T 'Acesso padrao' }
        $resName = $a.resourceDisplayName; $resAppId = if ($res) { $res.appId } else { '' }
        $hp = Test-HighPrivilege $resAppId $value
        [void]$granted.Add("Role|$resAppId|$($a.appRoleId)")
        $appPerms.Add("$resName`: $value")
        $permRows.Add([pscustomobject][ordered]@{
            Tipo = 'EnterpriseApp'; App = $sp.displayName; AppId = $sp.appId; ObjectId = $sp.id
            API = $resName; APIAppId = $resAppId; Permissao = $value; TipoPermissao = 'Aplicacao'
            Descricao = $desc; Status = 'Concedida (atribuicao de app role)'; ConsentidoPor = ''; AbrangenciaConsentimento = ''
            DataConcessao = Format-Date $a.createdDateTime; AltoPrivilegio = $(if ($hp) { 'Sim' } else { 'Nao' })
        })
        if ($hp) { $risk.Add((T 'Permissao de aplicacao de alto privilegio: {0}' $value)); $riskLevel = 2; $hasHighPrivAppPerm = $true }
    }

    # --- Permissoes delegadas (oauth2PermissionGrants)
    $delegPerms = New-Object System.Collections.Generic.List[string]
    $consentUsers = New-Object System.Collections.Generic.List[string]
    $adminConsent = $false
    if ($grantsByClient.ContainsKey($sp.id)) {
        foreach ($g in $grantsByClient[$sp.id]) {
            $res = $spById[$g.resourceId]
            $resName = if ($res) { $res.displayName } else { $g.resourceId }
            $resAppId = if ($res) { $res.appId } else { '' }
            $map = Get-PermissionMap $res
            $who = T 'Todos os usuarios'; $principal = $null
            if ($g.consentType -eq 'Principal') {
                $principal = Resolve-DirectoryObject $g.principalId
                $who = if ($principal.UPN) { $principal.UPN } else { $principal.Nome }
                $consentUsers.Add($who)
            } else { $adminConsent = $true }
            $scopes = @(("" + $g.scope) -split '\s+' | Where-Object { $_ })
            foreach ($s in $scopes) {
                $desc = ''
                if ($map -and $map.ScopesByValue.ContainsKey($s)) { $desc = $map.ScopesByValue[$s].adminConsentDisplayName }
                $hp = Test-HighPrivilege $resAppId $s
                if ($g.consentType -ne 'Principal') { [void]$granted.Add("Scope|$resAppId|$s") }
                $delegPerms.Add("$resName`: $s")
                $permRows.Add([pscustomobject][ordered]@{
                    Tipo = 'EnterpriseApp'; App = $sp.displayName; AppId = $sp.appId; ObjectId = $sp.id
                    API = $resName; APIAppId = $resAppId; Permissao = $s; TipoPermissao = 'Delegada'
                    Descricao = $desc
                    Status = $(if ($g.consentType -eq 'Principal') { 'Concedida (limitada ao usuario)' } else { 'Concedida (todos os usuarios)' })
                    ConsentidoPor = ''; AbrangenciaConsentimento = $who
                    DataConcessao = ''; AltoPrivilegio = $(if ($hp) { 'Sim' } else { 'Nao' })
                })
                if ($hp) {
                    if ($g.consentType -eq 'Principal') {
                        $risk.Add((T 'Permissao delegada sensivel limitada ao usuario: {0} ({1})' $s $who)); if ($riskLevel -lt 1) { $riskLevel = 1 }
                    } else {
                        $risk.Add((T 'Permissao delegada de alto privilegio para todos os usuarios: {0}' $s)); $riskLevel = 2
                    }
                }
            }
            if ($g.consentType -eq 'Principal') {
                $assignRows.Add([pscustomobject][ordered]@{
                    Tipo = 'EnterpriseApp'; App = $sp.displayName; AppId = $sp.appId; ObjectId = $sp.id
                    TipoAcesso = 'Consentimento delegado (usuario)'; PrincipalTipo = $principal.Tipo; PrincipalNome = $principal.Nome
                    PrincipalUPN = $principal.UPN; PrincipalId = $g.principalId; Role = "API: $resName"
                    Detalhe = ($scopes -join ' '); Data = ''
                })
            }
        }
    }

    # --- Usuarios / grupos / apps atribuidos a este Enterprise App
    $assignedToUri = "/v1.0/servicePrincipals/$($sp.id)/appRoleAssignedTo?`$top=999"
    $assignedTo = Invoke-GraphGetAllSafe -Uri $assignedToUri -What 'Atribuicoes ao Enterprise App' -ObjectId $sp.id
    $assignedNames = New-Object System.Collections.Generic.List[string]
    $ownMap = Get-PermissionMap $sp
    foreach ($a in $assignedTo) {
        $roleName = if ("$($a.appRoleId)" -eq '00000000-0000-0000-0000-000000000000') { T 'Acesso padrao' } else { $a.appRoleId }
        if ($ownMap -and $ownMap.Roles.ContainsKey("$($a.appRoleId)")) {
            $r = $ownMap.Roles["$($a.appRoleId)"]; $roleName = if ($r.value) { $r.value } else { $r.displayName }
        }
        $upn = ''
        if ($a.principalType -eq 'User') { $u = Resolve-DirectoryObject $a.principalId; if ($u) { $upn = $u.UPN } }
        if ($a.principalType -ne 'ServicePrincipal') { $assignedNames.Add("$($a.principalDisplayName) [$($a.principalType)]") }
        $assignRows.Add([pscustomobject][ordered]@{
            Tipo = 'EnterpriseApp'; App = $sp.displayName; AppId = $sp.appId; ObjectId = $sp.id
            TipoAcesso = $(if ($a.principalType -eq 'ServicePrincipal') { 'App com permissao nesta API' } else { 'Atribuicao ao app' })
            PrincipalTipo = $a.principalType; PrincipalNome = $a.principalDisplayName; PrincipalUPN = $upn; PrincipalId = $a.principalId
            Role = $roleName; Detalhe = ''; Data = Format-Date $a.createdDateTime
        })
    }

    # --- Roles Entra ID
    $roles = @(); if ($rolesByPrincipal.ContainsKey($sp.id)) { $roles = $rolesByPrincipal[$sp.id].ToArray() }
    if ($roles.Count -gt 0) {
        $risk.Add((T 'Possui role do Entra ID: {0}' ($roles -join ', '))); $riskLevel = 2
        foreach ($r in $roles) {
            $assignRows.Add([pscustomobject][ordered]@{
                Tipo = 'EnterpriseApp'; App = $sp.displayName; AppId = $sp.appId; ObjectId = $sp.id
                TipoAcesso = 'Role do Entra ID atribuida ao app'; PrincipalTipo = 'ServicePrincipal'; PrincipalNome = $sp.displayName
                PrincipalUPN = ''; PrincipalId = $sp.id; Role = $r; Detalhe = ''; Data = ''
            })
        }
    }

    # --- Credenciais
    $creds = Get-CredentialRows -Object $sp -Tipo 'EnterpriseApp' -Now $now
    foreach ($c in $creds) { $credRowsAll.Add($c) }
    $cs = Get-CredentialSummary $creds
    if ($cs.Expirando -gt 0) { $risk.Add((T 'Credencial expirando em ate {0} dias' $ExpiringDays)); if ($riskLevel -lt 1) { $riskLevel = 1 } }
    $secretSources = @(Get-SecretSources $appIdsWithRegistration[$sp.appId] $sp $now)
    if ($secretSources.Count -and $appPerms.Count -gt 0) { $risk.Add((T 'Secret em app com permissao de aplicacao (preferir certificado)')); if ($riskLevel -lt 1) { $riskLevel = 1 } }
    if ($secretSources -contains 'Enterprise App' -and $sp._Origem -in @('Microsoft', 'Terceiro (externo)')) {
        $risk.Add((T 'Secret ativo no Enterprise App de app Microsoft/terceiro (confirmar quem adicionou)')); $riskLevel = 2
    }

    # --- Outros fatores
    if ($sp._Origem -eq 'Terceiro (externo)' -and -not $sp.verifiedPublisher.displayName -and ($appPerms.Count + $delegPerms.Count) -gt 0) {
        $risk.Add((T 'App de terceiro sem publicador verificado com permissoes')); if ($riskLevel -lt 1) { $riskLevel = 1 }
    }
    if ($sp.accountEnabled -and -not $sp.appRoleAssignmentRequired -and $sp.preferredSingleSignOnMode -in @('saml', 'password')) {
        $risk.Add((T 'SSO sem requisito de atribuicao no Entra')); if ($riskLevel -lt 1) { $riskLevel = 1 }
    }

    # Delegadas ficam de fora: exigem um usuario autenticado, nao bastando o secret
    $privileged = $hasHighPrivAppPerm -or $roles.Count -gt 0
    $accessBySp[$sp.id] = [pscustomobject]@{
        HasAppPermission = $appPerms.Count -gt 0; HasHighPrivAppPerm = $hasHighPrivAppPerm; Privileged = $privileged
    }
    if ($privileged -and $secretSources.Count -and $sp.accountEnabled -ne $false) {
        $risk.Insert(0, (T 'Secret ativo ({0}) com permissao de aplicacao de alto privilegio ou role do Entra' ($secretSources -join (T ' e ')))); $riskLevel = 3
    }

    $complete = (Test-CollectionComplete $ownerUri) -and (Test-CollectionComplete $appPermUri) -and
        (Test-CollectionComplete $assignedToUri) -and $grantsComplete -and $rolesComplete
    $publisher = $sp.publisherName
    if ($sp.verifiedPublisher -and $sp.verifiedPublisher.displayName) { $publisher = "$($sp.verifiedPublisher.displayName) (verificado)" }

    $grantedKeysBySp[$sp.id] = $granted
    if (Test-CollectionComplete $assignedToUri) { $assignedCountBySp[$sp.id] = $assignedNames.Count }
    $inventory.Add([pscustomobject][ordered]@{
        Tipo                     = 'EnterpriseApp'
        Nome                     = $sp.displayName
        AppId                    = $sp.appId
        ObjectId                 = $sp.id
        Origem                   = $sp._Origem
        Publicador               = $publisher
        TipoSP                   = $sp.servicePrincipalType
        SignInAudience           = $sp.signInAudience
        Habilitado               = $(if ($sp.accountEnabled) { 'Sim' } else { 'Nao' })
        AtribuicaoObrigatoria    = $(if ($sp.appRoleAssignmentRequired) { 'Sim' } else { 'Nao' })
        ModoSSO                  = $sp.preferredSingleSignOnMode
        QtdOwners                = $(if (Test-CollectionComplete $ownerUri) { $owners.Count })
        Owners                   = Join-List ($owners | ForEach-Object { if ($_.UPN) { $_.UPN } else { $_.Nome } })
        QtdSecrets               = $cs.QtdSecrets
        QtdCertificados          = $cs.QtdCertificados
        QtdFederadas             = $null
        SecretsExpirados         = $cs.SecretsExpirados
        CertificadosExpirados    = $cs.CertificadosExpirados
        ProximoVencimento        = $cs.ProximoVencimento
        StatusCredenciais        = $cs.Status
        QtdPermAplicacao         = $(if (Test-CollectionComplete $appPermUri) { @($appPerms | Select-Object -Unique).Count })
        PermissoesAplicacao      = Join-List $appPerms
        QtdPermDelegadas         = $(if ($grantsComplete) { @($delegPerms | Select-Object -Unique).Count })
        PermissoesDelegadas      = Join-List $delegPerms
        AdminConsentDelegado     = $(if (-not $grantsComplete) { 'Nao verificado' } elseif ($adminConsent) { 'Sim' } else { 'Nao' })
        UsuariosQueConsentiram   = Join-List $consentUsers
        QtdAtribuidos            = $assignedCountBySp[$sp.id]
        UsuariosGruposAtribuidos = Join-List $assignedNames
        RolesEntraID             = Join-List $roles
        UltimoLogin              = Get-ClientSignIn $sp.appId
        EstadoAtividade          = Get-ClientSignInState $sp.appId
        EstadoInventario         = $(if ($complete) { 'Coletado' } else { 'Parcial' })
        AppRegistrationNoTenant  = $(if ($appIdsWithRegistration.ContainsKey($sp.appId)) { 'Sim' } else { 'Nao' })
        RedirectUris             = Join-List $sp.replyUrls
        CriadoEm                 = ''
        NivelRisco               = Get-ReviewPriority $riskLevel $complete
        MotivosRisco             = Join-List $risk
    })
}
Write-Progress -Activity 'Enterprise Apps' -Completed

# ----------------------------------------------------------------------------------------------
# Processamento: App Registrations
# ----------------------------------------------------------------------------------------------
Write-Step ("Analisando {0} App Registrations..." -f $allApps.Count)
$i = 0
foreach ($app in $allApps) {
    $i++
    Write-Progress -Activity 'App Registrations' -Status ("{0}/{1} {2}" -f $i, $allApps.Count, $app.displayName) -PercentComplete (($i / [math]::Max(1, $allApps.Count)) * 100)
    $risk = New-Object System.Collections.Generic.List[string]
    $riskLevel = 0
    $localSp = $spByAppId[$app.appId]
    $granted = $null; if ($localSp -and $grantedKeysBySp.ContainsKey($localSp.id)) { $granted = $grantedKeysBySp[$localSp.id] }

    $ownerUri = "/v1.0/applications/$($app.id)/owners"
    $owners = @(Get-Owners -Kind 'applications' -ObjectId $app.id)
    foreach ($o in $owners) {
        $assignRows.Add([pscustomobject][ordered]@{
            Tipo = 'AppRegistration'; App = $app.displayName; AppId = $app.appId; ObjectId = $app.id
            TipoAcesso = 'Owner'; PrincipalTipo = $o.Tipo; PrincipalNome = $o.Nome; PrincipalUPN = $o.UPN; PrincipalId = $o.Id
            Role = (T 'Owner do App Registration (pode criar secrets)'); Detalhe = ''; Data = ''
        })
    }
    if ((Test-CollectionComplete $ownerUri) -and $owners.Count -eq 0) {
        $risk.Add((T 'Sem owner retornado pelo Graph')); if ($riskLevel -lt 1) { $riskLevel = 1 }
    }

    $appPerms = New-Object System.Collections.Generic.List[string]
    $delegPerms = New-Object System.Collections.Generic.List[string]
    $delegPending = 0
    $delegUnknown = 0
    $consentsVerified = $true
    foreach ($rra in @($app.requiredResourceAccess)) {
        if ($null -eq $rra) { continue }
        $res = $spByAppId[$rra.resourceAppId]
        $resName = if ($res) { $res.displayName } else { T 'API desconhecida ({0})' $rra.resourceAppId }
        $map = Get-PermissionMap $res
        foreach ($ra in @($rra.resourceAccess)) {
            if ($null -eq $ra) { continue }
            $isRole = ($ra.type -eq 'Role')
            $value = $ra.id; $desc = ''
            if ($map) {
                if ($isRole -and $map.Roles.ContainsKey("$($ra.id)")) { $r = $map.Roles["$($ra.id)"]; $value = $r.value; $desc = $r.displayName }
                elseif (-not $isRole -and $map.Scopes.ContainsKey("$($ra.id)")) { $s = $map.Scopes["$($ra.id)"]; $value = $s.value; $desc = $s.adminConsentDisplayName }
            }
            $key = if ($isRole) { "Role|$($rra.resourceAppId)|$($ra.id)" } else { "Scope|$($rra.resourceAppId)|$value" }
            $isGranted = ($granted -and $granted.Contains($key))
            $verified = $localSp -and $res -and $(if ($isRole) {
                Test-CollectionComplete "/v1.0/servicePrincipals/$($localSp.id)/appRoleAssignments"
            } else { $grantsComplete -and $map.Scopes.ContainsKey("$($ra.id)") })
            $status = if ($isGranted) { 'Solicitada e concedida (admin consent)' }
                      elseif (-not $localSp) { 'Solicitada - sem Enterprise App local' }
                      elseif (-not $verified) { 'Solicitada - consentimento nao verificado' }
                      else { 'Solicitada - sem admin consent' }
            if ($localSp -and -not $verified -and -not $isGranted) { $consentsVerified = $false }
            if (-not $isRole -and -not $isGranted) {
                if ($localSp -and -not $verified) { $delegUnknown++ } else { $delegPending++ }
            }
            $shownStatus = if ($Language -eq 'en') { $EnglishValues[$status] } else { $status }
            $label = "$resName`: $value" + $(if (-not $isGranted) { " ($shownStatus)" })
            if ($isRole) { $appPerms.Add($label) } else { $delegPerms.Add($label) }
            $hp = Test-HighPrivilege $rra.resourceAppId $value
            $permRows.Add([pscustomobject][ordered]@{
                Tipo = 'AppRegistration'; App = $app.displayName; AppId = $app.appId; ObjectId = $app.id
                API = $resName; APIAppId = $rra.resourceAppId; Permissao = $value
                TipoPermissao = $(if ($isRole) { 'Aplicacao' } else { 'Delegada' })
                Descricao = $desc
                Status = $status
                ConsentidoPor = ''; AbrangenciaConsentimento = ''; DataConcessao = ''; AltoPrivilegio = $(if ($hp) { 'Sim' } else { 'Nao' })
            })
            if ($hp -and $isRole) { $risk.Add((T 'Solicita permissao de aplicacao de alto privilegio: {0}' $value)); if ($riskLevel -lt 1) { $riskLevel = 1 } }
            if ($hp -and $isRole -and $isGranted) { $riskLevel = 2 }
        }
    }

    $creds = Get-CredentialRows -Object $app -Tipo 'AppRegistration' -Now $now
    foreach ($c in $creds) { $credRowsAll.Add($c) }
    $federatedUri = "/v1.0/applications/$($app.id)/federatedIdentityCredentials"
    $federated = @(Get-FederatedCredentialRows $app $federatedUri)
    foreach ($c in $federated) { $credRowsAll.Add($c) }
    $cs = Get-CredentialSummary $creds
    if ($cs.Expirando -gt 0) { $risk.Add((T 'Credencial expirando em ate {0} dias' $ExpiringDays)); if ($riskLevel -lt 1) { $riskLevel = 1 } }
    if (($cs.SecretsExpirados + $cs.CertificadosExpirados) -gt 0) { $risk.Add((T 'Possui credenciais expiradas (limpeza recomendada)')) }
    $longSecrets = @($app.passwordCredentials | Where-Object {
        $start = ConvertTo-UtcDate $_.startDateTime; if (-not $start) { $start = $now }
        $end = ConvertTo-UtcDate $_.endDateTime
        $end -and $end -gt $now -and $end -gt $start.AddYears(2)
    })
    if ($longSecrets.Count -gt 0) { $risk.Add((T 'Secret com validade maior que 2 anos')); if ($riskLevel -lt 1) { $riskLevel = 1 } }
    if ($app.signInAudience -and $app.signInAudience -ne 'AzureADMyOrg') { $risk.Add((T 'App multi-tenant/contas pessoais ({0})' $app.signInAudience)) }

    $redirects = @()
    if ($app.web) { $redirects += @($app.web.redirectUris) }
    if ($app.spa) { $redirects += @($app.spa.redirectUris) }
    if ($app.publicClient) { $redirects += @($app.publicClient.redirectUris) }
    if (@($redirects | Where-Object { $_ -like 'http://*' -and $_ -notlike 'http://localhost*' }).Count -gt 0) {
        $risk.Add((T 'Redirect URI sem HTTPS')); if ($riskLevel -lt 1) { $riskLevel = 1 }
    }

    $roles = @(); if ($localSp -and $rolesByPrincipal.ContainsKey($localSp.id)) { $roles = $rolesByPrincipal[$localSp.id].ToArray() }
    if ($roles.Count -gt 0) { $risk.Add((T 'Enterprise App possui role do Entra ID: {0}' ($roles -join ', '))); $riskLevel = 2 }

    $access = $null; if ($localSp) { $access = $accessBySp[$localSp.id] }
    if ($access) {
        $secretSources = @(Get-SecretSources $app $localSp $now)
        if ($secretSources.Count -and $access.HasAppPermission) { $risk.Add((T 'Secret em app com permissao de aplicacao (preferir certificado)')); if ($riskLevel -lt 1) { $riskLevel = 1 } }
        if ($access.HasHighPrivAppPerm) { $risk.Add((T 'Enterprise App tem permissao de aplicacao de alto privilegio concedida')); $riskLevel = 2 }
        if ($access.Privileged -and $secretSources.Count -and $localSp.accountEnabled -ne $false) {
            $risk.Insert(0, (T 'Secret ativo ({0}) com permissao de aplicacao de alto privilegio ou role do Entra' ($secretSources -join (T ' e ')))); $riskLevel = 3
        }
    }

    $assignedCount = if ($localSp) { $assignedCountBySp[$localSp.id] } else { 0 }
    $complete = (Test-CollectionComplete $ownerUri) -and (Test-CollectionComplete $federatedUri) -and
        $consentsVerified -and (-not $localSp -or ($rolesComplete -and
        (Test-CollectionComplete "/v1.0/servicePrincipals/$($localSp.id)/appRoleAssignments")))

    $inventory.Add([pscustomobject][ordered]@{
        Tipo                     = 'AppRegistration'
        Nome                     = $app.displayName
        AppId                    = $app.appId
        ObjectId                 = $app.id
        Origem                   = 'Interno (este tenant)'
        Publicador               = $(if ($app.verifiedPublisher -and $app.verifiedPublisher.displayName) { "$($app.verifiedPublisher.displayName) (verificado)" } else { $app.publisherDomain })
        TipoSP                   = ''
        SignInAudience           = $app.signInAudience
        Habilitado               = $(if ($localSp) { if ($localSp.accountEnabled) { 'Sim' } else { 'Nao' } } else { 'Sem Enterprise App' })
        AtribuicaoObrigatoria    = $(if ($localSp) { if ($localSp.appRoleAssignmentRequired) { 'Sim' } else { 'Nao' } } else { '' })
        ModoSSO                  = $(if ($localSp) { $localSp.preferredSingleSignOnMode } else { '' })
        QtdOwners                = $(if (Test-CollectionComplete $ownerUri) { $owners.Count })
        Owners                   = Join-List ($owners | ForEach-Object { if ($_.UPN) { $_.UPN } else { $_.Nome } })
        QtdSecrets               = $cs.QtdSecrets
        QtdCertificados          = $cs.QtdCertificados
        QtdFederadas             = $(if (Test-CollectionComplete $federatedUri) { $federated.Count })
        SecretsExpirados         = $cs.SecretsExpirados
        CertificadosExpirados    = $cs.CertificadosExpirados
        ProximoVencimento        = $cs.ProximoVencimento
        StatusCredenciais        = $(if ($federated.Count -gt 0 -and $creds.Count -eq 0) { 'Somente federadas' }
                                     elseif (-not (Test-CollectionComplete $federatedUri) -and $creds.Count -eq 0) { 'Federacao nao verificada' }
                                     else { $cs.Status })
        QtdPermAplicacao         = $appPerms.Count
        PermissoesAplicacao      = Join-List $appPerms
        QtdPermDelegadas         = $delegPerms.Count
        PermissoesDelegadas      = Join-List $delegPerms
        AdminConsentDelegado     = $(if ($delegUnknown) { T 'Nao verificado ({0})' $delegUnknown }
                                     elseif ($delegPending) { T 'Pendente ({0})' $delegPending }
                                     elseif ($delegPerms.Count) { 'Sim (todas)' })
        UsuariosQueConsentiram   = ''
        QtdAtribuidos            = $assignedCount
        UsuariosGruposAtribuidos = ''
        RolesEntraID             = Join-List $roles
        UltimoLogin              = Get-ClientSignIn $app.appId
        EstadoAtividade          = Get-ClientSignInState $app.appId
        EstadoInventario         = $(if ($complete) { 'Coletado' } else { 'Parcial' })
        AppRegistrationNoTenant  = 'Sim'
        RedirectUris             = Join-List $redirects
        CriadoEm                 = Format-Date $app.createdDateTime
        NivelRisco               = Get-ReviewPriority $riskLevel $complete
        MotivosRisco             = Join-List $risk
    })
}
Write-Progress -Activity 'App Registrations' -Completed

# ----------------------------------------------------------------------------------------------
# Exportacao CSV
# ----------------------------------------------------------------------------------------------
if (-not (Test-Path $OutputFolder)) { New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null }
$csvEncoding = if ($PSVersionTable.PSVersion.Major -ge 6) { 'utf8BOM' } else { 'UTF8' }

function Export-InvCsv($Rows, [string]$Name) {
    $path = Join-Path $OutputFolder "$Name.csv"
    if (@($Rows).Count -gt 0) {
        ConvertTo-OutputRows $Rows | Export-Csv -Path $path -NoTypeInformation -Delimiter $Delimiter -Encoding $csvEncoding
    } else {
        Set-Content -Path $path -Value '' -Encoding $csvEncoding
    }
    return $path
}

Write-Step 'Gerando CSVs...'
# "Sem credenciais" no Enterprise App engana quando o App Registration do mesmo AppId tem credencial
$registrationStatus = @{}
foreach ($row in $inventory) { if ($row.Tipo -eq 'AppRegistration') { $registrationStatus[$row.AppId] = $row.StatusCredenciais } }
foreach ($row in $inventory) {
    if ($row.Tipo -eq 'EnterpriseApp' -and $row.StatusCredenciais -eq 'Sem credenciais' -and
        $registrationStatus[$row.AppId] -notin @($null, 'Sem credenciais')) {
        $row.StatusCredenciais = 'Ver App Registration'
    }
}
$inventorySorted = @($inventory | Sort-Object @{ Expression = { @{ 'Critico' = 0; 'Alto' = 1; 'Medio' = 2; 'Indeterminada' = 3; 'Baixo' = 4 }[$_.NivelRisco] } }, Tipo, Nome)
$names = $FileNames[$Language]
$csvMain   = Export-InvCsv $inventorySorted $names.Apps
$csvPerm   = Export-InvCsv @($permRows | Sort-Object App, API, Permissao) $names.Permissions
$csvCred   = Export-InvCsv @($credRowsAll | Sort-Object Fim) $names.Credentials
$csvAssign = Export-InvCsv @($assignRows | Sort-Object App, TipoAcesso, PrincipalNome) $names.Assignments
$coverageRows = @($script:Coverage.Values | Sort-Object Fonte, ObjectId)
$csvCoverage = Export-InvCsv $coverageRows $names.Coverage

# ----------------------------------------------------------------------------------------------
# Relatorio HTML
# ----------------------------------------------------------------------------------------------
Write-Step 'Gerando HTML...'
$meta = [pscustomobject]@{
    tenant = $tenantName; tenantId = $CurrentTenantId; account = $CurrentAccount
    generated = (Get-Date).ToString('yyyy-MM-dd HH:mm'); expiringDays = $ExpiringDays
    microsoft = 'incluidos'; managed = $(if ($ExcludeManagedIdentities) { 'excluidas' } else { 'incluidas' })
    signIn = Get-CollectionState $signInUri; company = $CompanyName
}
$htmlPath = Join-Path $OutputFolder ($names.Apps + '.html')
New-InventoryHtml -Inventory $inventorySorted -Permissions $permRows.ToArray() -Credentials $credRowsAll.ToArray() `
    -Assignments $assignRows.ToArray() -Coverage $coverageRows -Meta $meta -Path $htmlPath

# ----------------------------------------------------------------------------------------------
# Resumo
# ----------------------------------------------------------------------------------------------
Write-Host ''
Write-Host '================ RESUMO ================' -ForegroundColor Green
Write-Host ("App Registrations         : {0}" -f @($inventory | Where-Object Tipo -eq 'AppRegistration').Count)
Write-Host ("Enterprise Apps analisados: {0}" -f @($inventory | Where-Object Tipo -eq 'EnterpriseApp').Count)
Write-Host ("Prioridade critica        : {0}" -f @($inventory | Where-Object NivelRisco -eq 'Critico').Count)
Write-Host ("Prioridade alta / media   : {0} / {1}" -f @($inventory | Where-Object NivelRisco -eq 'Alto').Count, @($inventory | Where-Object NivelRisco -eq 'Medio').Count)
Write-Host ("Inventario parcial        : {0}" -f @($inventory | Where-Object EstadoInventario -eq 'Parcial').Count)
Write-Host ("Credenciais expiradas     : {0}" -f @($credRowsAll | Where-Object Status -eq 'Expirado').Count)
Write-Host ("Expirando em {0} dias     : {1}" -f $ExpiringDays, @($credRowsAll | Where-Object Status -eq 'Expirando').Count)
Write-Host ''
Write-Host "Arquivos gerados em: $OutputFolder" -ForegroundColor Green
Write-Host "  $csvMain"; Write-Host "  $csvPerm"; Write-Host "  $csvCred"; Write-Host "  $csvAssign"; Write-Host "  $csvCoverage"; Write-Host "  $htmlPath"
