"""Entry point for aart-cli's launcher: python server.py [serve|login|logout|status]."""

import sys

from m365_mcp.__main__ import main

if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
