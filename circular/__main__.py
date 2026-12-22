import argparse
import os
import subprocess
import sys

from .paths import BETA_ROOT, ROOT


def main():
    parser = argparse.ArgumentParser(description="Inicia Circularización de auditoría.")
    parser.add_argument("mode", nargs="?", choices=("web", "beta"), default="web",
                        help="web para demostración o Graph, beta para encuestas y Outlook clásico.")
    if parser.parse_args().mode == "beta":
        environment = os.environ.copy()
        environment.setdefault("CROWE_DATA_DIR", str(ROOT / "data" / "beta"))
        return subprocess.call([sys.executable, str(BETA_ROOT / "app.py")],
                               env=environment)

    from .web import serve

    serve()
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        sys.exit(130)
