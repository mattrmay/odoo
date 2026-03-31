# -*- coding: utf-8 -*-
import base64
import io
from datetime import date

from odoo import api, fields, models, _
from odoo.exceptions import UserError


class QuickBooksExportWizard(models.TransientModel):
    _name = 'quickbooks.export.wizard'
    _description = 'QuickBooks Export Wizard'

    # ------------------------------------------------------------------
    # Date range & data selection
    # ------------------------------------------------------------------

    date_from = fields.Date(
        string='From Date',
        required=True,
        default=lambda self: date.today().replace(day=1),
    )
    date_to = fields.Date(
        string='To Date',
        required=True,
        default=fields.Date.today,
    )

    include_sales = fields.Boolean(string='Sales Orders', default=True)
    include_pos = fields.Boolean(string='POS Orders', default=True)
    include_purchases = fields.Boolean(string='Purchase Orders', default=True)
    include_expenses = fields.Boolean(string='Expenses', default=True)

    # Computed availability flags (hide options when module not installed)
    sales_available = fields.Boolean(compute='_compute_availability', default=False)
    pos_available = fields.Boolean(compute='_compute_availability', default=False)
    purchases_available = fields.Boolean(compute='_compute_availability', default=False)
    expenses_available = fields.Boolean(compute='_compute_availability', default=False)

    # ------------------------------------------------------------------
    # Export format
    # ------------------------------------------------------------------

    export_format = fields.Selection([
        ('xlsx', 'Excel (.xlsx)'),
        ('iif', 'QuickBooks IIF (.iif)'),
    ], string='Export Format', required=True, default='xlsx')

    # ------------------------------------------------------------------
    # IIF account name configuration
    # ------------------------------------------------------------------

    iif_ar_account = fields.Char(
        string='Accounts Receivable',
        default='Accounts Receivable',
        help='QuickBooks account name used as the receivable account on sales invoices.',
    )
    iif_sales_account = fields.Char(
        string='Sales Income Account',
        default='Sales',
        help='QuickBooks income account credited for each sales line item.',
    )
    iif_undeposited_account = fields.Char(
        string='POS Cash Account',
        default='Undeposited Funds',
        help='QuickBooks account debited for POS/cash sales (e.g. Undeposited Funds).',
    )
    iif_ap_account = fields.Char(
        string='Accounts Payable',
        default='Accounts Payable',
        help='QuickBooks account name used as the payable account on purchase bills.',
    )
    iif_purchase_account = fields.Char(
        string='Purchases Expense Account',
        default='Purchases',
        help='QuickBooks expense account debited for each purchase line item.',
    )
    iif_checking_account = fields.Char(
        string='Expense Payment Account',
        default='Checking Account',
        help='QuickBooks bank/cash account credited when expense reimbursements are paid.',
    )
    iif_expense_account = fields.Char(
        string='General Expense Account',
        default='Office Expenses',
        help='QuickBooks expense account debited for employee expenses.',
    )

    # ------------------------------------------------------------------
    # State & output
    # ------------------------------------------------------------------

    state = fields.Selection([
        ('draft', 'Configure'),
        ('done', 'Download'),
    ], default='draft')

    export_file = fields.Binary(string='Download Export', readonly=True)
    export_filename = fields.Char(string='Filename', readonly=True)

    # ------------------------------------------------------------------
    # Compute
    # ------------------------------------------------------------------

    @api.depends()
    def _compute_availability(self):
        sales_ok = bool(self.env.get('sale.order'))
        pos_ok = bool(self.env.get('pos.order'))
        purchases_ok = bool(self.env.get('purchase.order'))
        expenses_ok = bool(self.env.get('hr.expense'))
        for rec in self:
            rec.sales_available = sales_ok
            rec.pos_available = pos_ok
            rec.purchases_available = purchases_ok
            rec.expenses_available = expenses_ok

    # ------------------------------------------------------------------
    # Actions
    # ------------------------------------------------------------------

    def action_export(self):
        self.ensure_one()
        if not any([
            self.include_sales and self.sales_available,
            self.include_pos and self.pos_available,
            self.include_purchases and self.purchases_available,
            self.include_expenses and self.expenses_available,
        ]):
            raise UserError(_('No data types selected or the required modules are not installed.'))

        if self.export_format == 'iif':
            file_data = self._generate_iif()
            ext = 'iif'
        else:
            file_data = self._generate_excel()
            ext = 'xlsx'

        filename = 'quickbooks_export_%s_%s.%s' % (
            self.date_from.strftime('%Y%m%d'),
            self.date_to.strftime('%Y%m%d'),
            ext,
        )
        self.write({
            'export_file': base64.b64encode(file_data),
            'export_filename': filename,
            'state': 'done',
        })
        return {
            'type': 'ir.actions.act_window',
            'res_model': self._name,
            'res_id': self.id,
            'view_mode': 'form',
            'target': 'new',
        }

    def action_reset(self):
        self.write({'state': 'draft', 'export_file': False, 'export_filename': False})
        return {
            'type': 'ir.actions.act_window',
            'res_model': self._name,
            'res_id': self.id,
            'view_mode': 'form',
            'target': 'new',
        }

    # ======================================================================
    # IIF GENERATION
    # ======================================================================

    # IIF column definitions used for each transaction block.
    # QuickBooks reads these once per section; we re-emit them before each
    # group so a single .iif file can mix transaction types.
    _IIF_TRNS_COLS = [
        'TRNSTYPE', 'DATE', 'ACCNT', 'NAME', 'AMOUNT',
        'DOCNUM', 'MEMO', 'TOPRINT', 'NAMEISTAXABLE',
    ]
    _IIF_SPL_COLS = [
        'SPLID', 'TRNSTYPE', 'DATE', 'ACCNT', 'NAME',
        'AMOUNT', 'MEMO', 'QNTY', 'PRICE', 'INVITEM', 'TAXABLE',
    ]

    @staticmethod
    def _iif_row(*values):
        """Return a tab-joined IIF row, converting None/False to empty string."""
        return '\t'.join(
            '' if v is None or v is False else str(v)
            for v in values
        )

    @staticmethod
    def _iif_date(d):
        """Format a date or datetime as MM/DD/YYYY for IIF."""
        if hasattr(d, 'date'):
            d = d.date()
        return d.strftime('%m/%d/%Y') if d else ''

    @staticmethod
    def _iif_amt(value):
        """Format a float as a two-decimal string."""
        return '%.2f' % (value or 0.0)

    def _iif_section_header(self):
        """Emit the !TRNS / !SPL / !ENDTRNS column-definition lines."""
        cols = self
        trns_header = '!TRNS\t' + '\t'.join(cols._IIF_TRNS_COLS)
        spl_header = '!SPL\t' + '\t'.join(cols._IIF_SPL_COLS)
        return [trns_header, spl_header, '!ENDTRNS']

    def _generate_iif(self):
        """Build and return the full IIF file as bytes."""
        lines = []

        # File-level header (optional but recommended)
        today = date.today().strftime('%m/%d/%Y')
        lines.append('!HDR\tPROD\tVER\tREL\tIIFVER\tDATE\tTIME\tACCNNT\tACCNNTSPLITTIME')
        lines.append('HDR\tOdoo QuickBooks Export\t19.0\t1\t1\t%s\t0\tN\t0' % today)

        if self.include_sales and self.sales_available:
            lines.extend(self._iif_section_header())
            lines.extend(self._iif_sales_transactions())

        if self.include_pos and self.pos_available:
            lines.extend(self._iif_section_header())
            lines.extend(self._iif_pos_transactions())

        if self.include_purchases and self.purchases_available:
            lines.extend(self._iif_section_header())
            lines.extend(self._iif_purchases_transactions())

        if self.include_expenses and self.expenses_available:
            lines.extend(self._iif_section_header())
            lines.extend(self._iif_expenses_transactions())

        # IIF files use Windows line endings
        return '\r\n'.join(lines).encode('utf-8')

    # ------------------------------------------------------------------
    # IIF: Sales Orders → INVOICE transactions
    # ------------------------------------------------------------------

    def _iif_sales_transactions(self):
        lines = []
        domain = [
            ('date_order', '>=', fields.Datetime.to_datetime(self.date_from)),
            ('date_order', '<=', fields.Datetime.to_datetime(self.date_to).replace(
                hour=23, minute=59, second=59)),
        ]
        orders = self.env['sale.order'].search(domain, order='date_order asc')

        ar_account = self.iif_ar_account or 'Accounts Receivable'
        sales_account = self.iif_sales_account or 'Sales'

        for order in orders:
            trns_date = self._iif_date(order.date_order)
            customer = order.partner_id.name or ''
            doc_num = order.name or ''
            total = order.amount_total or 0.0

            # TRNS line: debit Accounts Receivable
            lines.append(self._iif_row(
                'TRNS', 'INVOICE', trns_date, ar_account,
                customer, self._iif_amt(total),
                doc_num, '', 'N', 'N',
            ))

            # SPL lines: credit Sales for each order line
            for idx, line in enumerate(order.order_line, start=1):
                line_total = line.price_total if hasattr(line, 'price_total') else line.price_subtotal
                lines.append(self._iif_row(
                    'SPL', idx, 'INVOICE', trns_date, sales_account,
                    customer, self._iif_amt(-line_total),
                    line.name or '',
                    self._iif_amt(line.product_uom_qty),
                    self._iif_amt(line.price_unit),
                    line.product_id.name or '',
                    'N',
                ))

            lines.append('ENDTRNS')

        return lines

    # ------------------------------------------------------------------
    # IIF: POS Orders → CASH SALE transactions
    # ------------------------------------------------------------------

    def _iif_pos_transactions(self):
        lines = []
        domain = [
            ('date_order', '>=', fields.Datetime.to_datetime(self.date_from)),
            ('date_order', '<=', fields.Datetime.to_datetime(self.date_to).replace(
                hour=23, minute=59, second=59)),
        ]
        orders = self.env['pos.order'].search(domain, order='date_order asc')

        cash_account = self.iif_undeposited_account or 'Undeposited Funds'
        sales_account = self.iif_sales_account or 'Sales'

        for order in orders:
            trns_date = self._iif_date(order.date_order)
            customer = order.partner_id.name if order.partner_id else ''
            doc_num = order.name or ''
            total = order.amount_total or 0.0

            # TRNS line: debit cash/undeposited funds
            lines.append(self._iif_row(
                'TRNS', 'CASH SALE', trns_date, cash_account,
                customer, self._iif_amt(total),
                doc_num, '', 'N', 'N',
            ))

            # SPL lines: credit Sales for each POS line
            for idx, line in enumerate(order.lines, start=1):
                lines.append(self._iif_row(
                    'SPL', idx, 'CASH SALE', trns_date, sales_account,
                    customer, self._iif_amt(-line.price_subtotal_incl),
                    line.full_product_name or line.product_id.name or '',
                    self._iif_amt(line.qty),
                    self._iif_amt(line.price_unit),
                    line.product_id.name or '',
                    'N',
                ))

            lines.append('ENDTRNS')

        return lines

    # ------------------------------------------------------------------
    # IIF: Purchase Orders → BILL transactions
    # ------------------------------------------------------------------

    def _iif_purchases_transactions(self):
        lines = []
        domain = [
            ('date_order', '>=', fields.Datetime.to_datetime(self.date_from)),
            ('date_order', '<=', fields.Datetime.to_datetime(self.date_to).replace(
                hour=23, minute=59, second=59)),
        ]
        orders = self.env['purchase.order'].search(domain, order='date_order asc')

        ap_account = self.iif_ap_account or 'Accounts Payable'
        purchase_account = self.iif_purchase_account or 'Purchases'

        for order in orders:
            trns_date = self._iif_date(order.date_order)
            vendor = order.partner_id.name or ''
            doc_num = order.name or ''
            total = order.amount_total or 0.0

            # TRNS line: credit Accounts Payable (negative = you owe)
            lines.append(self._iif_row(
                'TRNS', 'BILL', trns_date, ap_account,
                vendor, self._iif_amt(-total),
                doc_num, '', 'N', 'N',
            ))

            # SPL lines: debit purchase/expense account for each line
            for idx, line in enumerate(order.order_line, start=1):
                line_total = line.price_total if hasattr(line, 'price_total') else line.price_subtotal
                lines.append(self._iif_row(
                    'SPL', idx, 'BILL', trns_date, purchase_account,
                    vendor, self._iif_amt(line_total),
                    line.name or '',
                    self._iif_amt(line.product_qty),
                    self._iif_amt(line.price_unit),
                    line.product_id.name or '',
                    'N',
                ))

            lines.append('ENDTRNS')

        return lines

    # ------------------------------------------------------------------
    # IIF: Expenses → CHECK transactions
    # ------------------------------------------------------------------

    def _iif_expenses_transactions(self):
        lines = []
        domain = [
            ('date', '>=', self.date_from),
            ('date', '<=', self.date_to),
        ]
        expenses = self.env['hr.expense'].search(domain, order='date asc')

        checking_account = self.iif_checking_account or 'Checking Account'
        expense_account = self.iif_expense_account or 'Office Expenses'

        for idx, exp in enumerate(expenses, start=1):
            trns_date = self._iif_date(exp.date)
            employee = exp.employee_id.name or ''
            doc_num = exp.ref if hasattr(exp, 'ref') and exp.ref else ('EXP-%05d' % exp.id)
            total = exp.total_amount_currency or 0.0
            description = exp.name or ''
            product_name = exp.product_id.name or ''

            # TRNS line: credit checking account (money going out)
            lines.append(self._iif_row(
                'TRNS', 'CHECK', trns_date, checking_account,
                employee, self._iif_amt(-total),
                doc_num, description, 'N', 'N',
            ))

            # SPL line: debit expense account
            qty = exp.quantity if hasattr(exp, 'quantity') else 1.0
            price_unit = total / qty if qty else total
            lines.append(self._iif_row(
                'SPL', 1, 'CHECK', trns_date, expense_account,
                employee, self._iif_amt(total),
                description,
                self._iif_amt(qty),
                self._iif_amt(price_unit),
                product_name,
                'N',
            ))

            lines.append('ENDTRNS')

        return lines

    # ======================================================================
    # EXCEL GENERATION
    # ======================================================================

    def _generate_excel(self):
        import xlsxwriter  # noqa: PLC0415

        output = io.BytesIO()
        workbook = xlsxwriter.Workbook(output, {'in_memory': True})

        fmt_title = workbook.add_format({
            'bold': True, 'font_size': 14, 'font_color': '#FFFFFF',
            'bg_color': '#2E75B6', 'align': 'center', 'valign': 'vcenter',
            'border': 1,
        })
        fmt_header = workbook.add_format({
            'bold': True, 'font_size': 10, 'font_color': '#FFFFFF',
            'bg_color': '#4472C4', 'align': 'center', 'valign': 'vcenter',
            'border': 1, 'text_wrap': True,
        })
        fmt_cell = workbook.add_format({
            'font_size': 10, 'border': 1, 'valign': 'vcenter',
        })
        fmt_cell_alt = workbook.add_format({
            'font_size': 10, 'border': 1, 'valign': 'vcenter',
            'bg_color': '#EBF3FB',
        })
        fmt_money = workbook.add_format({
            'font_size': 10, 'border': 1, 'valign': 'vcenter',
            'num_format': '#,##0.00',
        })
        fmt_money_alt = workbook.add_format({
            'font_size': 10, 'border': 1, 'valign': 'vcenter',
            'num_format': '#,##0.00', 'bg_color': '#EBF3FB',
        })
        fmt_date = workbook.add_format({
            'font_size': 10, 'border': 1, 'valign': 'vcenter',
            'num_format': 'yyyy-mm-dd',
        })
        fmt_date_alt = workbook.add_format({
            'font_size': 10, 'border': 1, 'valign': 'vcenter',
            'num_format': 'yyyy-mm-dd', 'bg_color': '#EBF3FB',
        })

        formats = {
            'title': fmt_title,
            'header': fmt_header,
            'cell': fmt_cell,
            'cell_alt': fmt_cell_alt,
            'money': fmt_money,
            'money_alt': fmt_money_alt,
            'date': fmt_date,
            'date_alt': fmt_date_alt,
        }

        if self.include_sales and self.sales_available:
            self._write_sales_sheet(workbook, formats)
        if self.include_pos and self.pos_available:
            self._write_pos_sheet(workbook, formats)
        if self.include_purchases and self.purchases_available:
            self._write_purchases_sheet(workbook, formats)
        if self.include_expenses and self.expenses_available:
            self._write_expenses_sheet(workbook, formats)

        workbook.close()
        return output.getvalue()

    # ------------------------------------------------------------------
    # Sheet helpers
    # ------------------------------------------------------------------

    def _write_sheet_header(self, ws, title, columns, formats):
        ws.merge_range(0, 0, 0, len(columns) - 1, title, formats['title'])
        ws.set_row(0, 24)
        for col_idx, col_def in enumerate(columns):
            ws.write(1, col_idx, col_def['label'], formats['header'])
            ws.set_column(col_idx, col_idx, col_def.get('width', 18))
        ws.set_row(1, 20)
        return 2

    def _row_formats(self, row_idx, formats):
        alt = (row_idx % 2 == 0)
        return (
            formats['cell_alt'] if alt else formats['cell'],
            formats['money_alt'] if alt else formats['money'],
            formats['date_alt'] if alt else formats['date'],
        )

    # ------------------------------------------------------------------
    # Sales Orders sheet
    # ------------------------------------------------------------------

    def _write_sales_sheet(self, workbook, formats):
        ws = workbook.add_worksheet('Sales Orders')
        columns = [
            {'label': 'Date', 'width': 14},
            {'label': 'Order Number', 'width': 18},
            {'label': 'Customer', 'width': 28},
            {'label': 'Customer Email', 'width': 26},
            {'label': 'Product', 'width': 28},
            {'label': 'Description', 'width': 36},
            {'label': 'Qty', 'width': 10},
            {'label': 'Unit Price', 'width': 14},
            {'label': 'Subtotal', 'width': 14},
            {'label': 'Tax Amount', 'width': 14},
            {'label': 'Total', 'width': 14},
            {'label': 'Currency', 'width': 12},
            {'label': 'Status', 'width': 14},
            {'label': 'Invoice Status', 'width': 16},
        ]
        row = self._write_sheet_header(ws, 'Sales Orders', columns, formats)

        SaleOrder = self.env['sale.order']
        domain = [
            ('date_order', '>=', fields.Datetime.to_datetime(self.date_from)),
            ('date_order', '<=', fields.Datetime.to_datetime(self.date_to).replace(
                hour=23, minute=59, second=59)),
        ]
        orders = SaleOrder.search(domain, order='date_order asc')

        state_labels = dict(SaleOrder._fields['state'].selection)
        invoice_status_labels = dict(SaleOrder._fields['invoice_status'].selection)

        for order in orders:
            for line in order.order_line:
                cell_fmt, money_fmt, date_fmt = self._row_formats(row, formats)
                order_date = order.date_order.date() if order.date_order else ''
                ws.write(row, 0, order_date, date_fmt)
                ws.write(row, 1, order.name or '', cell_fmt)
                ws.write(row, 2, order.partner_id.name or '', cell_fmt)
                ws.write(row, 3, order.partner_id.email or '', cell_fmt)
                ws.write(row, 4, line.product_id.name or '', cell_fmt)
                ws.write(row, 5, line.name or '', cell_fmt)
                ws.write(row, 6, line.product_uom_qty, cell_fmt)
                ws.write(row, 7, line.price_unit, money_fmt)
                ws.write(row, 8, line.price_subtotal, money_fmt)
                tax_amount = line.price_tax if hasattr(line, 'price_tax') else 0.0
                ws.write(row, 9, tax_amount, money_fmt)
                ws.write(row, 10, line.price_total if hasattr(line, 'price_total') else line.price_subtotal, money_fmt)
                ws.write(row, 11, order.currency_id.name or '', cell_fmt)
                ws.write(row, 12, state_labels.get(order.state, order.state), cell_fmt)
                ws.write(row, 13, invoice_status_labels.get(order.invoice_status, order.invoice_status), cell_fmt)
                row += 1

        ws.autofilter(1, 0, row - 1, len(columns) - 1)
        ws.freeze_panes(2, 0)

    # ------------------------------------------------------------------
    # POS Orders sheet
    # ------------------------------------------------------------------

    def _write_pos_sheet(self, workbook, formats):
        ws = workbook.add_worksheet('POS Orders')
        columns = [
            {'label': 'Date', 'width': 14},
            {'label': 'Order Number', 'width': 18},
            {'label': 'Customer', 'width': 28},
            {'label': 'Session', 'width': 22},
            {'label': 'Product', 'width': 28},
            {'label': 'Description', 'width': 36},
            {'label': 'Qty', 'width': 10},
            {'label': 'Unit Price', 'width': 14},
            {'label': 'Subtotal (excl. tax)', 'width': 18},
            {'label': 'Subtotal (incl. tax)', 'width': 18},
            {'label': 'Currency', 'width': 12},
            {'label': 'Status', 'width': 14},
        ]
        row = self._write_sheet_header(ws, 'POS Orders', columns, formats)

        PosOrder = self.env['pos.order']
        domain = [
            ('date_order', '>=', fields.Datetime.to_datetime(self.date_from)),
            ('date_order', '<=', fields.Datetime.to_datetime(self.date_to).replace(
                hour=23, minute=59, second=59)),
        ]
        orders = PosOrder.search(domain, order='date_order asc')

        state_labels = dict(PosOrder._fields['state'].selection)

        for order in orders:
            for line in order.lines:
                cell_fmt, money_fmt, date_fmt = self._row_formats(row, formats)
                order_date = order.date_order.date() if order.date_order else ''
                ws.write(row, 0, order_date, date_fmt)
                ws.write(row, 1, order.name or '', cell_fmt)
                ws.write(row, 2, order.partner_id.name if order.partner_id else '', cell_fmt)
                ws.write(row, 3, order.session_id.name if order.session_id else '', cell_fmt)
                ws.write(row, 4, line.product_id.name or '', cell_fmt)
                ws.write(row, 5, line.full_product_name or line.product_id.name or '', cell_fmt)
                ws.write(row, 6, line.qty, cell_fmt)
                ws.write(row, 7, line.price_unit, money_fmt)
                ws.write(row, 8, line.price_subtotal, money_fmt)
                ws.write(row, 9, line.price_subtotal_incl, money_fmt)
                ws.write(row, 10, order.currency_id.name if order.currency_id else '', cell_fmt)
                ws.write(row, 11, state_labels.get(order.state, order.state), cell_fmt)
                row += 1

        ws.autofilter(1, 0, row - 1, len(columns) - 1)
        ws.freeze_panes(2, 0)

    # ------------------------------------------------------------------
    # Purchase Orders sheet
    # ------------------------------------------------------------------

    def _write_purchases_sheet(self, workbook, formats):
        ws = workbook.add_worksheet('Purchase Orders')
        columns = [
            {'label': 'Date', 'width': 14},
            {'label': 'Order Number', 'width': 18},
            {'label': 'Vendor', 'width': 28},
            {'label': 'Vendor Reference', 'width': 20},
            {'label': 'Product', 'width': 28},
            {'label': 'Description', 'width': 36},
            {'label': 'Qty', 'width': 10},
            {'label': 'Unit Price', 'width': 14},
            {'label': 'Subtotal', 'width': 14},
            {'label': 'Tax Amount', 'width': 14},
            {'label': 'Total', 'width': 14},
            {'label': 'Currency', 'width': 12},
            {'label': 'Status', 'width': 14},
        ]
        row = self._write_sheet_header(ws, 'Purchase Orders', columns, formats)

        PurchaseOrder = self.env['purchase.order']
        domain = [
            ('date_order', '>=', fields.Datetime.to_datetime(self.date_from)),
            ('date_order', '<=', fields.Datetime.to_datetime(self.date_to).replace(
                hour=23, minute=59, second=59)),
        ]
        orders = PurchaseOrder.search(domain, order='date_order asc')

        state_labels = dict(PurchaseOrder._fields['state'].selection)

        for order in orders:
            for line in order.order_line:
                cell_fmt, money_fmt, date_fmt = self._row_formats(row, formats)
                order_date = order.date_order.date() if order.date_order else ''
                ws.write(row, 0, order_date, date_fmt)
                ws.write(row, 1, order.name or '', cell_fmt)
                ws.write(row, 2, order.partner_id.name or '', cell_fmt)
                ws.write(row, 3, order.partner_ref or '', cell_fmt)
                ws.write(row, 4, line.product_id.name or '', cell_fmt)
                ws.write(row, 5, line.name or '', cell_fmt)
                ws.write(row, 6, line.product_qty, cell_fmt)
                ws.write(row, 7, line.price_unit, money_fmt)
                ws.write(row, 8, line.price_subtotal, money_fmt)
                tax_amount = line.price_tax if hasattr(line, 'price_tax') else 0.0
                ws.write(row, 9, tax_amount, money_fmt)
                ws.write(row, 10, line.price_total if hasattr(line, 'price_total') else line.price_subtotal, money_fmt)
                ws.write(row, 11, order.currency_id.name or '', cell_fmt)
                ws.write(row, 12, state_labels.get(order.state, order.state), cell_fmt)
                row += 1

        ws.autofilter(1, 0, row - 1, len(columns) - 1)
        ws.freeze_panes(2, 0)

    # ------------------------------------------------------------------
    # Expenses sheet
    # ------------------------------------------------------------------

    def _write_expenses_sheet(self, workbook, formats):
        ws = workbook.add_worksheet('Expenses')
        columns = [
            {'label': 'Date', 'width': 14},
            {'label': 'Employee', 'width': 26},
            {'label': 'Description', 'width': 36},
            {'label': 'Category / Product', 'width': 28},
            {'label': 'Vendor', 'width': 26},
            {'label': 'Reference', 'width': 20},
            {'label': 'Qty', 'width': 10},
            {'label': 'Unit Price', 'width': 14},
            {'label': 'Untaxed Amount', 'width': 16},
            {'label': 'Tax Amount', 'width': 14},
            {'label': 'Total Amount', 'width': 14},
            {'label': 'Currency', 'width': 12},
            {'label': 'Status', 'width': 16},
        ]
        row = self._write_sheet_header(ws, 'Expenses', columns, formats)

        Expense = self.env['hr.expense']
        domain = [
            ('date', '>=', self.date_from),
            ('date', '<=', self.date_to),
        ]
        expenses = Expense.search(domain, order='date asc')

        state_labels = dict(Expense._fields['state'].selection)

        for exp in expenses:
            cell_fmt, money_fmt, date_fmt = self._row_formats(row, formats)
            ws.write(row, 0, exp.date, date_fmt)
            ws.write(row, 1, exp.employee_id.name or '', cell_fmt)
            ws.write(row, 2, exp.name or '', cell_fmt)
            ws.write(row, 3, exp.product_id.name or '', cell_fmt)
            vendor_name = exp.vendor_id.name if hasattr(exp, 'vendor_id') and exp.vendor_id else ''
            ws.write(row, 4, vendor_name, cell_fmt)
            ref = exp.ref if hasattr(exp, 'ref') else ''
            ws.write(row, 5, ref or '', cell_fmt)
            qty = exp.quantity if hasattr(exp, 'quantity') else 1.0
            ws.write(row, 6, qty, cell_fmt)
            price_unit = exp.total_amount_currency / qty if qty else exp.total_amount_currency
            ws.write(row, 7, price_unit, money_fmt)
            ws.write(row, 8, exp.untaxed_amount_currency, money_fmt)
            tax_amount = exp.tax_amount_currency if hasattr(exp, 'tax_amount_currency') else 0.0
            ws.write(row, 9, tax_amount, money_fmt)
            ws.write(row, 10, exp.total_amount_currency, money_fmt)
            ws.write(row, 11, exp.currency_id.name or '', cell_fmt)
            ws.write(row, 12, state_labels.get(exp.state, exp.state), cell_fmt)
            row += 1

        ws.autofilter(1, 0, row - 1, len(columns) - 1)
        ws.freeze_panes(2, 0)
