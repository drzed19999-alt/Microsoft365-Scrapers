r"""Run m365_lake.diag.ms_check - see its docstring. Kept here so the usual command still works."""
import sys

from m365_lake.diag.ms_check import main

if __name__ == "__main__":
    sys.exit(main(sys.argv[1] if len(sys.argv) > 1 else None))
