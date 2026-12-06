"""MSProject MCP Bridge package.

Proporciona un servidor MCP (FastMCP) que conecta Microsoft Project
con un motor de cálculo auxiliar en Excel (formualizer) y un orquestador
basado en Google Gemini.
"""

from __future__ import annotations

import logging
import sys

__version__ = "0.1.0"

_LOG_FORMAT = "%(asctime)s | %(levelname)s | %(name)s | %(message)s"


def configure_stderr_logging(
    level: int = logging.INFO,
    logger_name: str = "msproject_mcp",
) -> logging.Logger:
    """Configura logging dirigido exclusivamente a ``sys.stderr``.

    En servidores MCP con transporte ``stdio``, ``sys.stdout`` está reservado
    íntegramente para mensajes JSON-RPC; cualquier salida accidental a ``stdout``
    corrompería el protocolo.
    """
    if hasattr(sys.stderr, "reconfigure"):
        try:
            sys.stderr.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

    logger = logging.getLogger(logger_name)
    logger.setLevel(level)
    logger.propagate = False

    has_stderr_handler = any(
        isinstance(handler, logging.StreamHandler) and handler.stream is sys.stderr
        for handler in logger.handlers
    )
    if not has_stderr_handler:
        logger.handlers.clear()
        handler = logging.StreamHandler(sys.stderr)
        handler.setLevel(level)
        handler.setFormatter(logging.Formatter(_LOG_FORMAT))
        logger.addHandler(handler)

    return logger


__all__ = ["__version__", "configure_stderr_logging"]
