@echo off
rem Gera sw\dist\lista-corte-sw.exe (um arquivo so). Precisa de Python 3.10+ com pywin32 e pyinstaller:
rem   python -m pip install -r sw\requirements.txt
cd /d "%~dp0"
python -m PyInstaller --noconfirm --clean --onefile --console --name lista-corte-sw ^
  --hidden-import win32timezone --hidden-import leitor_sw --hidden-import tabela ^
  --paths . lista_corte_sw.py
