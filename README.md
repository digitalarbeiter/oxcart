# oxcart

OX client library for Python, and `lameox` commandline tool.

## Installation

    python3 -m venv .venv
    source .venv/bin/activate
    python -m pip install --upgrade pip
    pip install -e .

Then you can use

    lameox --help

for further information.

Put your credentials (`username|password` in ROT13) in `~/.config/oxcart/token`,
and make it user-only readable:

    chmod 0600 ~/.config/oxcart/token
