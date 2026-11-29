"""Точка входа для запуска и для PyInstaller."""
import sys

from katodlog.app import main

if __name__ == "__main__":
    sys.exit(main())
