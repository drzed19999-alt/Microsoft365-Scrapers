r"""Run m365_lake.diag.outlook_pane - see its docstring. Kept here so the usual command still works."""
import asyncio
import sys

from m365_lake.diag.outlook_pane import main

if __name__ == "__main__":
    sys.exit(asyncio.run(main()))
