"""CLI entry point for building ``woocommerce_import.xlsx``.

Kept as a thin wrapper so existing commands such as
``python build_woocommerce.py`` keep working.
"""

from luxbaz_import_builder.woocommerce import main

if __name__ == "__main__":
    main()
