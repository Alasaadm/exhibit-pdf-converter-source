import sys

from .gui import main
from .mail import find_edge


if __name__ == "__main__":
    if sys.argv[1:] == ["--check-edge"]:
        try:
            print(f"Microsoft Edge found at {find_edge()}")
        except FileNotFoundError as error:
            print(error, file=sys.stderr)
            sys.exit(1)
    else:
        main()
