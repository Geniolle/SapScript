# -*- coding: utf-8 -*-
"""
SU53_AGENT.py
======================================================================
Versão independente e autónoma do processo SU53 para execução via agente
na Agents Window do Visual Studio Code.

Regras fixas:
  - Sempre TODOS os departamentos (lidos dinamicamente da folha CONTROLO)
  - Sempre sistema produtivo (PRD)
  - Estritamente SOMENTE LEITURA (nunca efetua correções no SAP)
  - Sem menus interativos nem chamadas a input()
  - Histórico persistente (SQLite) e relatórios automáticos (Markdown + JSON)

O processo original (Pesquisa_Erros_SU53.py) permanece intacto.
======================================================================
"""

from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[2]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

# Garantir execução no .venv-rfc quando disponível e necessário
try:
    import pandas  # noqa: F401
    import openpyxl  # noqa: F401
except ImportError:
    venv_python = PROJECT_ROOT / ".venv-rfc" / "Scripts" / "python.exe"
    if venv_python.exists() and Path(sys.executable).resolve() != venv_python.resolve():
        res = subprocess.run([str(venv_python), str(Path(__file__).resolve()), *sys.argv[1:]])
        sys.exit(res.returncode)

from sap_rfc.su53_agent_cli import main


if __name__ == "__main__":
    sys.exit(main())
