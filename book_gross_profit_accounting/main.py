"""打包入口：等价于 python -m book_gross_profit（不带 --worker 即启动 GUI）。"""
import sys

from book_gross_profit.__main__ import main

if __name__ == '__main__':
    sys.exit(main())
