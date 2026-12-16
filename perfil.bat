@echo off
chcp 65001 >nul
pushd "C:\workspace\SapScript"
"C:\workspace\SapScript\.venv-rfc\Scripts\python.exe" "C:\workspace\SapScript\Processos\Projeto Autorizações\Projeto Perfil.py" %*
popd
