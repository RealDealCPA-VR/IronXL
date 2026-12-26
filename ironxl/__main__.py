"""``python -m ironxl``: the ``ironxl`` command."""
import sys

from .runtime.cli import main

sys.exit(main())
