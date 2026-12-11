#!/usr/bin/env python3
"""Wrap orders-merge.html into a full page for the 牙材 ERP (dental-erp repo, tools/orders-merge.html).

Same pattern as build_erp_shipping.py: orders-merge.html is page content; the ERP serves it as a static
file, so this adds the document skeleton and <meta name="erp">, which turns on the login check
(/api/auth) and the 檔案網站 open/save buttons (/api/lookup?route=files).

  python scripts/build_erp_orders_merge.py ../dental-erp/tools/orders-merge.html
"""
import os, sys

from build_erp_shipping import HEAD, ROOT


def main():
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(ROOT, '..', 'dental-erp', 'tools', 'orders-merge.html')
    body = open(os.path.join(ROOT, 'orders-merge.html'), encoding='utf-8').read()
    head = HEAD.replace('shipping.html 產生（scripts/build_erp_shipping.py）', 'orders-merge.html 產生（scripts/build_erp_orders_merge.py）')
    with open(out, 'w', encoding='utf-8') as f:
        f.write(head + body.rstrip() + '\n</body>\n</html>\n')
    print('wrote', out)


if __name__ == '__main__':
    main()
