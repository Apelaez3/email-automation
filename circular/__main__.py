import argparse
import os
from pathlib import Path
import subprocess
import sys


def main():
    parser = argparse.ArgumentParser(description="Inicia Circularización de auditoría.")
    parser.add_argument("mode", nargs="?", choices=("web", "beta"), default="web",
                        help="web para demostración o Graph, beta para encuestas y Outlook clásico.")
    if parser.parse_args().mode == "beta":
        root = Path(__file__).resolve().parent.parent
        environment = os.environ.copy()
        environment.setdefault("CROWE_DATA_DIR", str(root / "data" / "beta"))
        return subprocess.call([sys.executable, str(root / "Crowe_Auditoria_V8_7_8_beta" / "app.py")],
                               env=environment)

    from .web import serve

    serve()
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        sys.exit(130)
