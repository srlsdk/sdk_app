"""
core/config.py
--------------
Configuration centralisée des modèles IA utilisés dans l'application.
"""

import os

HAIKU_MODEL = os.getenv("ANTHROPIC_HAIKU_MODEL", "claude-haiku-5-5")
