# Automação List

Lê uma planilha Excel e sincroniza os dados com uma lista do SharePoint. Roda de hora em hora pelo Task Scheduler.

## Como funciona

O script compara o que está no Excel com o que está na lista do SharePoint e cria ou atualiza os itens que mudaram. A autenticação é feita via navegador na primeira vez — depois disso reutiliza os cookies salvos.

## Configuração

Edite o `config.json` antes de rodar:

```json
{
    "excel_path": "caminho completo da planilha",
    "excel_sheet_1": "nome da primeira aba",
    "excel_sheet_2": "nome da segunda aba",
    "sharepoint_site_url": "https://suaempresa.sharepoint.com/sites/SeuSite",
    "sharepoint_list_title": "Nome da Lista"
}
```

## Instalação

```bash
pip install -r requirements.txt
```

## Rodando

```bash
python sync_sharepoint.py
```

Na primeira execução abre o Edge para login. Após isso fica em segundo plano.

## Agendamento

Execute o `instalar_tarefa.bat` como administrador — ele cria a tarefa no Task Scheduler pra rodar de hora em hora.

Para remover:
```bash
schtasks /delete /tn "SyncSharePoint" /f
```

## Observações

- Os cookies ficam em `.cookies.pkl` (não sobe pro git)
- Logs diários em `logs/`
- Se o login expirar, o navegador abre sozinho pra renovar
