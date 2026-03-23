# Automacao Excel -> SharePoint List

## Pre-requisitos

1. Python 3.10+
2. Registro de App no Azure AD com permissao ao SharePoint

## Instalacao

```bash
cd "C:\caminho\para\Automação List"
pip install -r requirements.txt
```

## Configuracao do Azure AD (App Registration)

1. Acesse https://portal.azure.com > Azure Active Directory > App registrations
2. Clique em "New registration", de um nome (ex: "AutomacaoSharePoint")
3. Em "Certificates & secrets", crie um novo Client Secret e copie o valor
4. Em "API permissions", adicione:
   - SharePoint > Application permissions > Sites.ReadWrite.All
   - Clique em "Grant admin consent"
5. Copie o **Application (client) ID** e o **Client Secret**
6. Edite o arquivo `config.json` e preencha:
   - `client_id`: Application (client) ID
   - `client_secret`: valor do Client Secret

## Configuracao do config.json

- `excel_path`: caminho completo do arquivo Excel (ja preenchido)
- `sharepoint_site_url`: URL do site SharePoint (ja preenchido)
- `sharepoint_list_title`: nome do List no SharePoint (ja preenchido)
- `client_id`: preencher com o Client ID do Azure AD
- `client_secret`: preencher com o Client Secret do Azure AD

## Nomes internos dos campos no SharePoint List

O script usa os nomes internos dos campos do SharePoint:
- `Nota` - campo de texto para o numero da nota
- `Status_x0020_SGO` - campo "Status SGO"
- `Status_x0020_Material` - campo "Status Material"

Se os nomes internos forem diferentes, ajuste no script em `sync_to_sharepoint()` e `fetch_existing_items()`.

Para descobrir os nomes internos, acesse:
```
https://suaempresa.sharepoint.com/sites/SeuSite/_api/web/lists/getbytitle('Nome da Lista')/fields?$filter=Hidden eq false
```

## Execucao

```bash
python sync_sharepoint.py
```

O script roda em loop, executando a cada 1 hora.

## Logs

Os logs ficam na pasta `logs/` com arquivos diarios (ex: `sync_20260305.log`).

## Executar como servico (opcional)

Para rodar em background no Windows, use o Agendador de Tarefas:
1. Abra "Task Scheduler" (Agendador de Tarefas)
2. Crie uma tarefa basica
3. Trigger: ao fazer logon
4. Acao: Iniciar programa
   - Programa: `python`
   - Argumentos: `sync_sharepoint.py`
   - Iniciar em: `C:\caminho\para\Automação List`
5. Marque "Executar com privilegios mais altos" se necessario
