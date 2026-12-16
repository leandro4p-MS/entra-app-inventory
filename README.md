# Inventário de aplicações no Microsoft Entra ID

O [Inventario-EntraApps.ps1](./Inventario-EntraApps.ps1) gera um inventário somente leitura de **Enterprise Apps (service principals)** e **App Registrations** em um tenant do Microsoft Entra ID. Ele cruza proprietários, credenciais, permissões e atribuições para ajudar a responder: **quais aplicações existem, como elas se autenticam, quem pode administrá-las e o que elas receberam de acesso?**

O inventário de configuração pode ser executado **sem Microsoft Entra Workload ID Premium**. A atividade de autenticação é opcional e tem requisitos próprios de acesso ao relatório do Microsoft Graph. A ferramenta não detecta comprometimento, não substitui controles de proteção de workload identities e não altera permissões, credenciais ou configurações do tenant.

## O que o inventário mostra

| Objeto | O que aparece no relatório |
|---|---|
| **App Registration** | Registro da aplicação no tenant de origem, owners, audiência, URIs de redirecionamento, metadados de secrets e certificados, credenciais federadas e permissões declaradas como solicitadas. Quando existe um Enterprise App local, o script tenta comparar as permissões solicitadas com as concessões visíveis. |
| **Enterprise App / service principal** | Instância da aplicação neste tenant, origem, publicador, status, owners, permissões de aplicação concedidas, escopos delegados, usuários, grupos e apps atribuídos, roles de diretório do Entra e metadados de credenciais presentes no objeto. |
| **Managed identity** | Aparece como service principal e é incluída por padrão. O relatório mostra as informações e atribuições que o Graph retorna; não enumera atribuições do Azure RBAC ou credenciais federadas armazenadas no Azure Resource Manager. |

O mesmo `AppId` pode aparecer nas linhas de App Registration e Enterprise App. Isso é esperado: o registro e a instância local são objetos distintos. Use `AppId` para correlacioná-los e `ObjectId` para identificar o objeto exato. Um SaaS de terceiro pode ter Enterprise App local sem App Registration local.

### Três distinções importantes

- **Permissão solicitada não é permissão concedida.** Para avaliar o acesso outorgado neste tenant, comece nos registros do tipo `EnterpriseApp`. Uma solicitação com consentimento não verificado não deve ser interpretada como negada ou pendente.
- **Permissão de aplicação não é permissão delegada.** Permissões de aplicação dão acesso ao service principal sem um usuário na sessão. Permissões delegadas são usadas em nome de um usuário; o consentimento pode valer para todos ou estar limitado a um usuário. O destinatário do consentimento não identifica quem realizou a aprovação.
- **Sem secret não significa sem autenticação.** Um App Registration pode autenticar por um certificado ou por uma relação de confiança federada. A ausência de credenciais no objeto local também não descreve a configuração de uma aplicação hospedada em outro tenant.

## Pré-requisitos

- Windows PowerShell 5.1 ou PowerShell 7+.
- Módulo `Microsoft.Graph.Authentication` e acesso ao Microsoft Graph.
- Uma identidade de coleta autorizada no tenant. Para login delegado, verifique tanto o consentimento aos escopos quanto as funções exigidas pelas APIs. Não use Global Administrator como padrão.

```powershell
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
```

| Permissão Graph solicitada | Finalidade |
|---|---|
| `Application.Read.All` | Ler aplicações, service principals e informações associadas, incluindo credenciais federadas dos App Registrations. |
| `Directory.Read.All` | Ler informações de diretório usadas na correlação de objetos, organização e concessões. |
| `RoleManagement.Read.Directory` | Ler definições e atribuições de roles de diretório. |
| `AuditLog.Read.All` | Necessária somente se usar `-IncludeSignInActivity`. Permissão Graph, função e disponibilidade/licença do relatório são verificações distintas. |

O modo interativo solicita os escopos de leitura acima conforme a opção de atividade. Em modo app-only, configure as **permissões de aplicativo** e o consentimento administrativo previamente. Use uma identidade dedicada de inventário e mantenha o certificado e a chave privada fora do repositório.

## Executar

### Inventário de configuração

Abra o PowerShell no diretório do script. Use uma pasta restrita **fora do clone do Git** para os resultados:

```powershell
.\Inventario-EntraApps.ps1 `
  -TenantId '<GUID-do-tenant>' `
  -OutputFolder 'C:\Inventarios\EntraApps\Coleta01'
```

Essa execução inclui apps Microsoft e managed identities por padrão e não consulta atividade. Confira no console e no HTML o tenant efetivamente consultado. Use uma pasta nova para cada execução que precisar preservar, pois os arquivos têm nomes fixos dentro dela.

### Com atividade app-only

```powershell
.\Inventario-EntraApps.ps1 `
  -TenantId '<GUID-do-tenant>' `
  -OutputFolder 'C:\Inventarios\EntraApps\ColetaComAtividade' `
  -IncludeSignInActivity
```

O complemento usa o relatório **beta** `servicePrincipalSignInActivities`. A data representa a última atividade retornada para **autenticação de aplicação como cliente**; não combina atividade como recurso com atividade delegada. `Sem registro de atividade como cliente`, `Falhou` e `Não solicitado` não são evidências de inatividade. Não desabilite uma aplicação apenas por esse campo.

### Outros modos de autenticação e parâmetros

| Opção | Uso |
|---|---|
| `-UseDeviceCode` | Login delegado por código de dispositivo, quando permitido pela política do tenant. O script também detecta Azure Cloud Shell. Use apenas o código mostrado pela sua própria sessão. |
| `-TenantId`, `-ClientId`, `-CertificateThumbprint` | Informe os três juntos para autenticação app-only por certificado. Não combine com `-UseDeviceCode` ou `-SkipConnect`. |
| `-SkipConnect -TenantId <GUID>` | Reutiliza uma sessão `Connect-MgGraph` existente e valida o tenant informado antes do inventário. A sessão precisa ter as permissões de leitura necessárias. |
| `-ExpiringDays 60` | Muda a janela de aviso de expiração de secrets e certificados; o padrão é 30 dias. Não se aplica a credenciais federadas. |
| `-ExcludeManagedIdentities` | Retira managed identities da saída. Não use essa opção se a finalidade for montar uma linha de base de todos os service principals. |
| `-IncludeMicrosoftApps` | Mantido para compatibilidade. Apps Microsoft já são incluídos sem esse parâmetro. |
| `-CompanyName 'Exemplo'` | Adiciona um nome ao cabeçalho HTML. Se omitido, o relatório não exibe marca. |

### Recriar só o HTML

```powershell
.\Inventario-EntraApps.ps1 -FromCsvFolder 'C:\Inventarios\EntraApps\Coleta01'
```

Esse modo não conecta ao Graph. Ele recria o HTML na mesma pasta a partir dos CSVs. Não recupera dados que não foram coletados na execução original. Em exportações antigas sem CSV de cobertura, a interface indica que a cobertura não está disponível.

## Arquivos gerados e como interpretar

| Arquivo | Uso |
|---|---|
| `Inventario-Apps.html` | Visão geral com filtros, detalhes por objeto, atalhos de triagem e aba **Cobertura**. |
| `Inventario-Apps.csv` | Lista de App Registrations e Enterprise Apps, com owners, credenciais, permissões, atividade e estado do inventário. As colunas `NivelRisco` e `UltimoLogin` mantêm seus nomes históricos por compatibilidade. |
| `Inventario-Permissoes.csv` | Permissões solicitadas e concedidas, API de destino, tipo e abrangência do consentimento quando disponível. |
| `Inventario-Credenciais.csv` | Metadados de secrets, certificados e credenciais federadas de App Registrations. O valor dos secrets e as chaves privadas não são exportados; a saída ainda pode conter dicas de secrets e informações sobre relações de confiança. |
| `Inventario-Atribuicoes.csv` | Owners, atribuições a usuários, grupos e aplicações, consentimentos limitados a usuários e roles de diretório concedidas. Atribuições a grupos não são expandidas em uma lista de membros efetivos. |
| `Inventario-Cobertura.csv` | Estado por fonte ou objeto: `Coletado`, `Sem resultados`, `Parcial`, `Falhou` ou `Nao solicitado`, com detalhes quando disponíveis. Leia esta saída antes de concluir que uma coluna vazia representa ausência de acesso. |

### Triagem recomendada

1. **Verifique a cobertura.** Filtre falhas e coletas parciais. Confirme se o tenant e as fontes esperadas correspondem ao escopo.
2. **Priorize as concessões já efetuadas.** Em `EnterpriseApp`, investigue permissões de aplicação sensíveis e roles de diretório. Confirme a API, a permissão exata, sua necessidade e o responsável.
3. **Revise credenciais e confiança.** Verifique credenciais próximas da expiração, apps com secrets e permissões amplas, e credenciais federadas cujo emissor ou sujeito mudou de responsável. Confirme qual integração depende de cada credencial.
4. **Diferencie falta de owner de falha de leitura.** Uma consulta bem-sucedida sem owners retornados merece revisão; um erro de API requer validação antes de atribuir responsabilidade.
5. **Valide antes de alterar.** Cruze os sinais com o portal, a área responsável e as fontes de telemetria disponíveis. Programe a mudança e gere outro inventário para verificar o resultado.

**A prioridade de revisão não é um nível de risco do Entra.** É uma heurística que compara permissões conhecidas de APIs Microsoft e sinais de configuração. Não cobre todas as APIs nem prova exposição ou comprometimento. Para managed identities, complemente com o inventário de recursos, atribuições e escopos do Azure. Para investigar atividade, complemente com logs e retenção disponíveis no seu ambiente.

## Proteção dos dados

Publique ou compartilhe **o código**, não os relatórios reais. HTML e CSV podem revelar tenants, usuários, objetos, aplicações de terceiros, permissões, URLs, emissores de federação, sujeitos de confiança e metadados de credenciais. Aplique os controles de acesso e a retenção da organização. Para material público, use apenas dados fictícios e revise o que foi selecionado para commit.

## Referências

- [Microsoft Entra: objetos de aplicação e service principal](https://learn.microsoft.com/en-us/entra/identity-platform/app-objects-and-service-principals)
- [Microsoft Graph: listar credenciais federadas de aplicações](https://learn.microsoft.com/en-us/graph/api/federatedidentitycredential-list?view=graph-rest-1.0)
- [Microsoft Graph: relatório de atividade de service principals (beta)](https://learn.microsoft.com/en-us/graph/api/reportroot-list-serviceprincipalsigninactivities?view=graph-rest-beta)
- [Microsoft Entra: analisar logs de atividade com o Graph](https://learn.microsoft.com/en-us/entra/identity/monitoring-health/howto-analyze-activity-logs-with-microsoft-graph)
- [Microsoft Entra Workload ID: edições e licenciamento](https://learn.microsoft.com/en-us/entra/workload-id/workload-identities-faqs)
- [Microsoft Entra: proteger managed identities](https://learn.microsoft.com/en-us/entra/architecture/service-accounts-managed-identities)
