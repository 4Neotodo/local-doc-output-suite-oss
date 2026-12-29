"""Start the authenticated instance endpoint before Streamlit serves the UI."""

from __future__ import annotations

import sys
from pathlib import Path
from typing import Sequence

from local_doc_output_app.instance import ensure_instance_server_from_environment


def main(argv: Sequence[str] | None = None) -> None:
    arguments = tuple(sys.argv[1:] if argv is None else argv)
    if any(type(item) is not str for item in arguments):
        raise TypeError("arguments must contain only strings")
    ensure_instance_server_from_environment()
    from streamlit.web import cli as streamlit_cli

    desktop = Path(__file__).with_name("desktop.py").resolve()
    sys.argv = ["streamlit", "run", str(desktop), *arguments]
    streamlit_cli.main()


if __name__ == "__main__":
    main()
