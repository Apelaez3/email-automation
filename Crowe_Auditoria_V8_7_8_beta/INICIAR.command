#!/bin/zsh
set -e

cd -- "$(dirname -- "$0")"
export PATH="/opt/homebrew/bin:/usr/local/bin:$PATH"

venv_python=.venv-mac/bin/python
requirements_stamp=.venv-mac/.requirements-installed
install_requirements=false

if [[ ! -x "$venv_python" || ! -x .venv-mac/bin/pip ]]; then
    if ! python3 -m venv .venv-mac; then
        echo 'No se pudo preparar el entorno. Instale Python 3 y vuelva a ejecutar INICIAR.command.' >&2
        exit 1
    fi
    install_requirements=true
fi

if [[ "$install_requirements" == true || ! -f "$requirements_stamp" || requirements.txt -nt "$requirements_stamp" ]]; then
    if ! "$venv_python" -m pip install -r requirements.txt; then
        echo 'No se pudieron instalar las dependencias. Revise el error de pip que aparece arriba.' >&2
        exit 1
    fi
    touch "$requirements_stamp"
fi

echo 'Abra http://127.0.0.1:5050 en el navegador y deje esta ventana abierta.'
exec "$venv_python" app.py
