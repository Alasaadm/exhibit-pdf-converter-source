import sys

from exhibit_builder.__main__ import main


if __name__ == "__main__":
    if len(sys.argv) == 4 and sys.argv[1] == "--verify-installation":
        from exhibit_builder.installation_check import check

        sys.exit(check(*sys.argv[2:]))
    else:
        main()
