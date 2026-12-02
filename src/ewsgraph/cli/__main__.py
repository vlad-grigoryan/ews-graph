"""`python -m ewsgraph.cli`: the same as the `ewsgraph` command.

tools/tenant/check_env.py --doctor runs doctor this way, with the interpreter of the current venv.
"""

import sys

from ewsgraph.cli import main

if __name__ == "__main__":
    sys.exit(main())
