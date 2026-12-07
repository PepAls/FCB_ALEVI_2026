@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ==========================================================
echo  CONNECTANT TORNEIG 2026 AMB GITHUB: PepAls/FCB_ALEVI_2026
echo ==========================================================
echo.
if not exist ".git" (
    git init
    git branch -M main
    git config user.name "PepAls"
    git config user.email "PepAls@users.noreply.github.com"
)
git remote remove origin 2>nul
git remote add origin https://PepAls@github.com/PepAls/FCB_ALEVI_2026.git
python actualitzar_web.py
git add index.html Torneig_FCB_2026_Directe.html actualitzar_web.py vigilar_i_publicar.py Iniciar_Directe.bat Connectar_GitHub.bat .gitignore
git commit -m "Publicacio Torneig Nadal Handbol Alevi FCB 2026"
git push -u origin main

echo.
echo ==========================================================
echo  Un cop pujat, activa GitHub Pages (Branch: main) a:
echo  https://github.com/PepAls/FCB_ALEVI_2026/settings/pages
echo  Web publica: https://pepals.github.io/FCB_ALEVI_2026/
echo ==========================================================
pause
