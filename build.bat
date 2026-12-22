@echo off
REM Gera dist\RelatorioFunil.exe. O .env e o logo ficam AO LADO do .exe (editáveis sem recompilar).
python -m pip install -r requirements.txt pyinstaller
python -m PyInstaller --onefile --windowed --clean --noconfirm --name RelatorioFunil ^
  --collect-submodules holidays --hidden-import mysql.connector.plugins.mysql_native_password ^
  app_relatorios.py
echo.
echo Executavel em dist\RelatorioFunil.exe - copie o .env para a mesma pasta.
