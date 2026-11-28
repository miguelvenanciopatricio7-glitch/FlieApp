"""Ponto de entrada do FileApp (usado pelo PyInstaller)."""
import sys

if __name__ == "__main__":
    if len(sys.argv) > 1:
        from fileapp.cli import main as cli_main
        sys.exit(cli_main(sys.argv[1:]))
    from fileapp.gui import main
    main()
