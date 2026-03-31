# -*- coding: utf-8 -*-
{
    'name': 'QuickBooks Export',
    'version': '1.0',
    'category': 'Accounting/Accounting',
    'summary': 'Export Sales, POS, Purchases, and Expenses to Excel for QuickBooks import',
    'description': """
QuickBooks Export
=================
Export a combined Excel report of:
- Sales Orders
- Point of Sale Orders
- Purchase Orders
- Expenses

The exported Excel file is formatted for easy import into QuickBooks.
    """,
    'author': 'Custom',
    'license': 'LGPL-3',
    'depends': ['base', 'web'],
    'data': [
        'security/ir.model.access.csv',
        'views/quickbooks_export_wizard_views.xml',
        'views/quickbooks_export_menu.xml',
    ],
    'installable': True,
    'application': True,
    'auto_install': False,
    'assets': {
        'web.assets_backend': [],
    },
}
