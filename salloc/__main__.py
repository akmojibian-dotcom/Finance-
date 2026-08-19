"""Allow ``python -m salloc`` as well as ``python -m salloc.cli``."""

import sys

from .cli import main

if __name__ == "__main__":
    sys.exit(main())
