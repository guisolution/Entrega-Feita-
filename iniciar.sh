#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")"
if ! command -v python3 >/dev/null 2>&1; then
  echo "Python 3.10 ou superior não foi encontrado."
  exit 1
fi
if [[ ! -f .env ]]; then
  cp .env.example .env
  echo "Arquivo .env criado. Preencha os dados da Tess antes de processar documentos."
fi
if [[ ! -x .venv/bin/python ]]; then
  python3 -m venv .venv
fi
.venv/bin/python -m pip install --upgrade pip
.venv/bin/python -m pip install -r requirements-web.txt
printf '\nPainel local: http://127.0.0.1:5000\n'
.venv/bin/python local_web.py
