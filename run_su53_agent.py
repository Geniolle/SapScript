# -*- coding: utf-8 -*-
"""
run_su53_agent.py
======================================================================
Ponto de entrada direto na raiz do projeto SapScript (sem espaços no caminho)
para execução autónoma e recorrente do SU53_AGENT.

Delega diretamente para `sap_rfc.su53_agent_cli.main()`, preservando:
  - Todos os argumentos CLI e códigos de saída
  - Resumo de pendências no terminal; saída JSON sanitizada com `--json-stdout`
  - Histórico SQLite, mecanismo de lock, relatórios Markdown/JSON e
    notificações nativas Windows
  - Execução independente do diretório de trabalho inicial (sem subprocessos)
======================================================================
"""

from __future__ import annotations

import os
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))
os.environ.setdefault("SAP_SCRIPT_PROJECT_DIR", str(PROJECT_ROOT))

from sap_rfc.su53_agent_cli import main


if __name__ == "__main__":
    sys.exit(main())
