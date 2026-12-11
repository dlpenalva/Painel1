@echo off
rem Validacao Windows da correcao dos avisos COM 0x80010001 / 0x80010108.
rem Uso: abra o Prompt de Comando na pasta do repositorio (branch
rem claude/project-thread-omlfqx) e rode:  tools\validar_excel_com_1234.cmd
rem Nao altera arquivos rastreados, nao encerra Excel do usuario.
setlocal EnableDelayedExpansion
cd /d "%~dp0\.."
set "LOG=%CD%\validacao_excel_com_1234.log"
set RUN_EXCEL_INTEGRATION=1
set FALHAS=0

echo === Validacao COM 12.34 === > "%LOG%"
git rev-parse HEAD >> "%LOG%" 2>&1
py --version >> "%LOG%" 2>&1
echo --- Excel antes --- >> "%LOG%"
tasklist /FI "IMAGENAME eq EXCEL.EXE" >> "%LOG%" 2>&1

for %%F in (
  tests\test_excel_com_infra.py
  tests\test_coleta_116_excel_real.py
  tests\test_coleta_117_excel_real.py
  tests\test_coleta_118_excel_real.py
  tests\test_coleta_120_excel_real.py
  tests\test_coleta_oficial_runtime_excel.py
  tests\test_solucao2_excel_real.py
) do (
  echo. >> "%LOG%"
  echo ===== %%F ===== >> "%LOG%"
  py -m pytest -q -s -rA -p no:cacheprovider %%F >> "%LOG%" 2>&1
  echo EXIT=!ERRORLEVEL! %%F >> "%LOG%"
  if not "!ERRORLEVEL!"=="0" set /a FALHAS+=1
)

echo. >> "%LOG%"
echo --- Excel depois --- >> "%LOG%"
tasklist /FI "IMAGENAME eq EXCEL.EXE" >> "%LOG%" 2>&1
echo --- Ocorrencias dos codigos --- >> "%LOG%"
findstr /l /n /c:"0x80010001" /c:"0x80010108" /c:"-2147418111" /c:"-2147417848" "%LOG%" > "%LOG%.codigos" 2>nul
type "%LOG%.codigos" >> "%LOG%"
del "%LOG%.codigos" 2>nul
echo --- Resumo das sessoes Excel --- >> "%LOG%"
findstr /l /c:"[excel_com]" "%LOG%" > "%LOG%.sessoes" 2>nul
type "%LOG%.sessoes" >> "%LOG%"
del "%LOG%.sessoes" 2>nul
echo ARQUIVOS_COM_FALHA=%FALHAS% >> "%LOG%"

echo.
echo Concluido. Arquivos com falha: %FALHAS%
echo Envie o arquivo: %LOG%
endlocal
