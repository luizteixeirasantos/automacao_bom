@echo off
setlocal

REM ==============================
REM CONFIGURACAO
REM ==============================

set DB_USER=root
set DB_PASSWORD=123456
set DB_NAME=automatic_bom

set MYSQLDUMP="C:\Program Files\MySQL\MySQL Server 8.0\bin\mysqldump.exe"

REM pega o diretorio onde o .bat esta
set SCRIPT_DIR=%~dp0

set BACKUP_DIR=%SCRIPT_DIR%backups
set LOG_DIR=%SCRIPT_DIR%logs

REM cria pastas se nao existirem
if not exist "%BACKUP_DIR%" mkdir "%BACKUP_DIR%"
if not exist "%LOG_DIR%" mkdir "%LOG_DIR%"

REM ==============================
REM DATA E HORA
REM ==============================

for /f "tokens=1-3 delims=/ " %%a in ("%date%") do (
 set DIA=%%a
 set MES=%%b
 set ANO=%%c
)

for /f "tokens=1-2 delims=: " %%a in ("%time%") do (
 set HORA=%%a
 set MIN=%%b
)

set HORA=%HORA: =0%

set FILE_NAME=backup_%DB_NAME%_%ANO%-%MES%-%DIA%_%HORA%-%MIN%.sql
set ZIP_NAME=backup_%DB_NAME%_%ANO%-%MES%-%DIA%_%HORA%-%MIN%.zip

set BACKUP_FILE=%BACKUP_DIR%\%FILE_NAME%
set ZIP_FILE=%BACKUP_DIR%\%ZIP_NAME%

set LOG_FILE=%LOG_DIR%\backup_log.txt

echo ============================= >> "%LOG_FILE%"
echo Backup iniciado %date% %time% >> "%LOG_FILE%"

REM ==============================
REM BACKUP MYSQL
REM ==============================

%MYSQLDUMP% --single-transaction --quick --routines --events --triggers --default-character-set=utf8mb4 -u %DB_USER% -p%DB_PASSWORD% %DB_NAME% > "%BACKUP_FILE%"

if %ERRORLEVEL% neq 0 (
 echo ERRO ao gerar backup >> "%LOG_FILE%"
 exit /b
)

echo Backup gerado: %BACKUP_FILE% >> "%LOG_FILE%"

REM ==============================
REM COMPACTAR BACKUP
REM ==============================

powershell Compress-Archive -Path "%BACKUP_FILE%" -DestinationPath "%ZIP_FILE%"

del "%BACKUP_FILE%"

echo Backup compactado: %ZIP_FILE% >> "%LOG_FILE%"

REM ==============================
REM LIMPAR BACKUPS ANTIGOS
REM (30 dias)
REM ==============================

forfiles /p "%BACKUP_DIR%" /s /m *.zip /d -30 /c "cmd /c del @path"

echo Limpeza de backups antigos concluida >> "%LOG_FILE%"

echo Backup finalizado %date% %time% >> "%LOG_FILE%"
echo ============================= >> "%LOG_FILE%"

echo Backup concluido com sucesso.
pause