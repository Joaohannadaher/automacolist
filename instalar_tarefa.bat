@echo off
echo Criando tarefa agendada "SyncSharePoint" no Windows...
echo.

schtasks /create /tn "SyncSharePoint" /tr "pythonw \"%~dp0sync_sharepoint.py\"" /sc HOURLY /mo 1 /f /rl HIGHEST

echo.
if %errorlevel%==0 (
    echo Tarefa criada com sucesso!
    echo A automacao vai rodar a cada 1 hora em background.
    echo.
    echo Para verificar: Agendador de Tarefas ^> SyncSharePoint
    echo Para remover:   schtasks /delete /tn "SyncSharePoint" /f
) else (
    echo ERRO: Execute este arquivo como Administrador.
)
echo.
pause
