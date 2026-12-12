@echo off
rem Validacao Windows ampliada da infraestrutura COM (PR #220, Cl8us 12.34).
rem Uso (Prompt de Comando):
rem   cd /d %USERPROFILE%\Painel1
rem   tools\validar_excel_com_1234.cmd           (rodada completa)
rem   tools\validar_excel_com_1234.cmd curta     (so infra + 121/122/retro/validador)
rem Gera a pasta validacao_excel_com_1234\ (logs brutos, JUnit XML, relacao
rem consolidada) e o arquivo validacao_excel_com_1234.zip para envio.
rem Codigo de saida: 0 somente se o veredito consolidado for APROVADO.
rem Nao altera arquivos rastreados e nao encerra Excel do usuario.
rem Feche o Excel antes de comecar e nao o use durante a rodada.
setlocal EnableExtensions EnableDelayedExpansion
cd /d "%~dp0\.."
set "SO="
if /i "%~1"=="curta" set "SO= 01_infra 12_coleta_121 13_coleta_122 14_retro_reconhecido 14b_executivo_v3 "
set "PY=%LOCALAPPDATA%\Python\pythoncore-3.14-64\python.exe"
if not exist "%PY%" set "PY=py"
set "OUT=%CD%\validacao_excel_com_1234"
if exist "%OUT%" rmdir /s /q "%OUT%"
if exist "%OUT%.zip" del /q "%OUT%.zip"
mkdir "%OUT%"
set "AUD_TMP=%TEMP%\cl8us_aud_excel_1234"
if exist "%AUD_TMP%" rmdir /s /q "%AUD_TMP%"
mkdir "%AUD_TMP%"
type nul > "%OUT%\etapas.txt"

> "%OUT%\ambiente.txt" 2>&1 (
  echo inicio: %DATE% %TIME%
  git rev-parse HEAD
  git status --short
  "%PY%" --version
  "%PY%" -m pip show pywin32 pytest openpyxl
)
tasklist /FO CSV /NH /FI "IMAGENAME eq EXCEL.EXE" > "%OUT%\excel_antes.csv" 2>&1

rem --- Fase 1: casos nativos (RUN_EXCEL_INTEGRATION=1), um processo por arquivo ---
set RUN_EXCEL_INTEGRATION=1
call :rodar 01_infra infra tests\test_excel_com_infra.py
call :rodar 02_coleta_116 direto tests\test_coleta_116_excel_real.py
call :rodar 03_coleta_117 direto tests\test_coleta_117_excel_real.py
call :rodar 04_coleta_118 direto tests\test_coleta_118_excel_real.py
call :rodar 05_coleta_120 direto tests\test_coleta_120_excel_real.py
call :rodar 06_runtime_oficial direto tests\test_coleta_oficial_runtime_excel.py
call :rodar 07_solucao2 direto tests\test_solucao2_excel_real.py
call :rodar 08_vta_equivalencia indireto tests\test_vta_equivalencia_excel_real.py
call :rodar 09_preclusao indireto tests\test_preclusao_fator_anterior_1214.py
call :rodar 10_ciclo_29c1 indireto tests\test_ciclo_em_execucao_itemizado_29c1.py
call :rodar 11_ref_financeiro indireto tests\test_vta_referencia_financeiro_segura.py
call :rodar 12_coleta_121 direto tests\test_coleta_121_orientacao_abas_metodo.py
call :rodar 13_coleta_122 direto tests\test_coleta_122_acabamento_visual.py
call :rodar 14_retro_reconhecido direto tests\test_resultados_retro_reconhecido_potencial.py
call :rodar 14b_executivo_v3 direto tests\test_resultados_executivo_v3.py
set RUN_EXCEL_INTEGRATION=

if defined SO goto :pos_fase2
rem --- Fase 2: oraculo economico e convergencia no Excel nativo (RUN_AUDITORIA_EXCEL=1) ---
set RUN_AUDITORIA_EXCEL=1
call :rodar 15_oraculo oraculo tests\test_economia_independente_libreoffice.py
call :rodar 16_sem_consumo oraculo tests\test_ciclo_sem_consumo_1215.py -k test_lo_declarar
echo [%TIME%] 17_convergencia
"%PY%" tools\validar_convergencia_excel_com.py "%OUT%\17_convergencia.json" > "%OUT%\17_convergencia.log" 2>&1
set "RC=!ERRORLEVEL!"
>> "%OUT%\etapas.txt" echo 17_convergencia^|oraculo^|tools\validar_convergencia_excel_com.py^|!RC!
set RUN_AUDITORIA_EXCEL=
:pos_fase2

tasklist /FO CSV /NH /FI "IMAGENAME eq EXCEL.EXE" > "%OUT%\excel_depois.csv" 2>&1
>> "%OUT%\ambiente.txt" echo fim: %DATE% %TIME%
"%PY%" tools\consolidar_validacao_excel_com.py "%OUT%" > "%OUT%\veredito.txt" 2>&1
set "FINAL=!ERRORLEVEL!"
type "%OUT%\veredito.txt"
powershell -NoProfile -Command "Compress-Archive -Path '%OUT%\*' -DestinationPath '%OUT%.zip' -Force"
echo.
echo Codigo de saida: !FINAL!
echo Envie o arquivo: %OUT%.zip
endlocal & exit /b %FINAL%

:rodar
rem %1 etapa, %2 categoria, %3 arquivo, %4.. argumentos extras do pytest
if defined SO if "!SO: %~1 =!"=="!SO!" exit /b 0
echo [%TIME%] %~1  %~3
"%PY%" -m pytest -q -s -rA -p no:cacheprovider --junitxml="%OUT%\%~1.xml" "%~3" %4 %5 > "%OUT%\%~1.log" 2>&1
set "RC=!ERRORLEVEL!"
>> "%OUT%\etapas.txt" echo %~1^|%~2^|%~3^|!RC!
exit /b 0
