# Migracao Portavel SharePoint e OneDrive

Este pacote copia arquivos de uma origem (OneDrive/SharePoint) para um destino (SharePoint), mantendo metadados importantes.

## Para que serve

- Executar a migracao em qualquer maquina
- Guardar segredos fora do script
- Manter todos os arquivos gerados dentro da propria pasta

## Estrutura da pasta

- `migracao_portavel.ps1`: script principal
- `.env.example`: modelo de configuracao
- `.env`: configuracao real (voce cria)
- `artifacts/`: logs, snapshots e estado (criada automaticamente)

## Checklist rapido

Marque os itens antes de rodar:

- [ ] Estou no Windows com PowerShell 7+
- [ ] Tenho permissao de leitura na origem
- [ ] Tenho permissao de escrita no destino
- [ ] Tenho o `PNP_CLIENT_ID`
- [ ] Criei o arquivo `.env`
- [ ] Preenchi os campos obrigatorios

## 1) Pre-requisitos

Se faltar o modulo PnP.PowerShell:

```powershell
Install-Module PnP.PowerShell -Scope CurrentUser
```

## 2) Criar o arquivo .env

Na pasta deste README:

```powershell
Copy-Item .env.example .env
```

## 3) Preencher o .env (guia visual)

### Campos obrigatorios

| Campo | Obrigatorio | Exemplo | Explicacao simples |
|---|---|---|---|
| `PNP_CLIENT_ID` | Sim | `00000000-0000-0000-0000-000000000000` | ID da aplicacao usada para login |
| `SOURCE_URL` | Sim | `https://empresa-my.sharepoint.com/personal/usuario_empresa_com` | URL completa de onde os arquivos serao lidos |
| `TARGET_URL` | Sim | `https://empresa.sharepoint.com/sites/Juridico` | URL completa de onde os arquivos serao gravados |
| `SOURCE_SITE_PREFIX` | Sim | `/personal/usuario_empresa_com` | Prefixo server-relative da origem |
| `FALLBACK_USER_EMAIL` | Sim | `governanca.dados@empresa.com.br` | Usuario fallback para autor/editor |

### Campos com padrao (pode manter)

| Campo | Padrao | Quando mudar |
|---|---|---|
| `TARGET_LIBRARY` | `Documentos Compartilhados` | Se sua biblioteca tiver outro nome |
| `SOURCE_FOLDER` | `Documents` | Se quiser migrar outra pasta da origem |
| `TARGET_FOLDER` | `Documentos Compartilhados` | Se quiser gravar em subpasta especifica |
| `MAX_RETRIES` | `3` | Se a rede estiver instavel |
| `RETRY_DELAY_SECONDS` | `20` | Para aumentar ou reduzir espera entre tentativas |
| `MAX_PARALLEL` | `1` | Mantenha 1 para maior seguranca de metadados |
| `DATE_TOLERANCE_SECONDS` | `5` | Ajuste fino de comparacao de datas |
| `SNAPSHOT_MAX_AGE_DAYS` | `30` | Tempo de validade do snapshot |

### Exemplo de arquivo .env

```dotenv
PNP_CLIENT_ID=00000000-0000-0000-0000-000000000000
SOURCE_URL=https://empresa-my.sharepoint.com/personal/usuario_empresa_com
TARGET_URL=https://empresa.sharepoint.com/sites/Juridico
TARGET_LIBRARY=Documentos Compartilhados
SOURCE_SITE_PREFIX=/personal/usuario_empresa_com
SOURCE_FOLDER=Documents
TARGET_FOLDER=Documentos Compartilhados
FALLBACK_USER_EMAIL=governanca.dados@empresa.com.br

MAX_RETRIES=3
RETRY_DELAY_SECONDS=20
MAX_PARALLEL=1
DATE_TOLERANCE_SECONDS=5
SNAPSHOT_MAX_AGE_DAYS=30
```

## 4) Executar

No PowerShell, dentro desta pasta:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy RemoteSigned
./migracao_portavel.ps1
```

Durante a execucao, e normal:

- Abrir tela de login da Microsoft
- O script perguntar se reaproveita snapshot
- Ver mensagens de progresso no terminal

## 5) Entender os resultados

Tudo fica em `artifacts/`:

- `OneDrive_Copia_Log.csv`: historico detalhado
- `OneDrive_Copia_Estado.csv`: status por arquivo
- `OneDrive_Copia_Divergencias.csv`: itens com diferenca
- `OneDrive_Copia_Snapshot.json`: info do snapshot
- `OneDrive_Copia_Origem_Snapshot.csv`: inventario da origem
- `OneDrive_Copia_Destino_Snapshot.csv`: inventario do destino

## Publicar no GitHub com seguranca

Nunca subir:

- `.env`
- `artifacts/`

Esta pasta ja possui `.gitignore` para isso. Antes do push, valide:

- [ ] `.env` nao entrou no commit
- [ ] `artifacts/` nao entrou no commit
- [ ] Apenas `.env.example` foi versionado

## Problemas comuns (e solucao)

1. `PNP_CLIENT_ID nao definido`
- Verifique se criou o `.env`
- Verifique se o campo foi preenchido

2. Erro de permissao no SharePoint
- Sua conta pode nao ter acesso em origem ou destino
- Peça validacao para administracao do tenant

3. `PnP.PowerShell` nao encontrado
- Instale com `Install-Module PnP.PowerShell -Scope CurrentUser`

4. Bloqueio de execucao de script
- Rode `Set-ExecutionPolicy -Scope Process -ExecutionPolicy RemoteSigned`

## Boa pratica para primeira execucao

Comece com uma pasta pequena para validar:

- login
- permissao
- metadados

Depois execute no volume completo.
