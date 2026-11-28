"""Module entrypoint for ``python -m pdf2word``."""

from __future__ import annotations

from pdf2word.cli import main

if __name__ == "__main__":
    raise SystemExit(main())
