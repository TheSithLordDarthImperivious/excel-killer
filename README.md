# Excel Killer

I've been sick and tired of having to deal with spreadsheets. In my personal opinion, Python is far better for these tasks and more efficient to boot.

I use Linux, so there is no "Excel" I can use. There is LibreOffice Calc, but I don't really like using GUIs that much (might be because of my years of Linux experience having conditioned me).

This Python library aims to demonstrate the power of Python (via xlsxwriter). It's primarily a wrapper that abstracts away xlsxwriter. I personally use this script for whenever someone asks me to use a spreadsheet program, and it's hard to tell the difference (maybe until they click a cell and then they see that zero formulas were used, but no one really cares too much unless they're an extreme excel fan).

Features:
- Graphing (matplotlib, native added in v1.1.0)
- Converting base (used internally but is exposed)
- Writing to a .xlsx file
- Multiple sheet support (via 3d arrays)
- Convert an arbitrary input/output array set into a 3d array you can put into the xlsx file.

Also, no object-oriented programming was used in the making of this script (except by proxy via xlsxwriter and friends). However, it may or may not be used in the future as this script grows in complexity.
