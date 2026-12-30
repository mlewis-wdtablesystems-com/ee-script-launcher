"""Entry point for Electronics Engineering Assistant Lite.

Sets the lite flag before the launcher imports the script registry.
"""

from __future__ import annotations

import os

os.environ["EE_ASSISTANT_LITE"] = "1"

import paths

paths.load_arena_env()

import lite_credentials

os.environ.setdefault("ARENA_EMAIL", lite_credentials.EMAIL)
os.environ.setdefault("ARENA_PASSWORD", lite_credentials.PASSWORD)

from app import main

if __name__ == "__main__":
    main()
