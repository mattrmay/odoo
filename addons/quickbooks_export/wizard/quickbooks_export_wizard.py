# -*- coding: utf-8 -*-
import base64
import io
from datetime import date

from odoo import api, fields, models, _
from odoo.exceptions import UserError


class QuickBooksExportWizard(models.TransientModel):
    _name = 'quickbooks.export.wizard'
    _description = 'QuickBooks Export Wizard'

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

    state = fields.Selection([
        ('draft', 'Configure'),
        ('done', 'Download'),
    ], default='draft')

    export_file = fields.Binary(string='Download Export', readonly=True)
    export_filename = fields.Char(string='Filename', readonly=True)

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

    def action_export(self):
        self.ensure_one()
        if not any([
            self.include_sales and self.sales_available,
            self.include_pos and self.pos_available,
            self.include_purchases and self.purchases_available,
            self.include_expenses and self.expenses_available,
        ]):
            raise UserError(_('No data types selected or the required modules are not installed.'))

        xlsx_data = self._generate_excel()
        filename = 'quickbooks_export_%s_%s.xlsx' % (
            self.date_from.strftime('%Y%m%d'),
            self.date_to.strftime('%Y%m%d'),
        )
        self.write({
            'export_file': base64.b64encode(xlsx_data),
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

    # ------------------------------------------------------------------
    # Excel generation
    # ------------------------------------------------------------------

    def _generate_excel(self):
        import xlsxwriter  # noqa: PLC0415

        output = io.BytesIO()
        workbook = xlsxwriter.Workbook(output, {'in_memory': True})

        # Define common formats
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
        """Write a title row and a header row; return starting data row."""
        ws.merge_range(0, 0, 0, len(columns) - 1, title, formats['title'])
        ws.set_row(0, 24)
        for col_idx, col_def in enumerate(columns):
            ws.write(1, col_idx, col_def['label'], formats['header'])
            ws.set_column(col_idx, col_idx, col_def.get('width', 18))
        ws.set_row(1, 20)
        return 2  # first data row

    def _row_formats(self, row_idx, formats):
        """Return (cell_fmt, money_fmt, date_fmt) alternating by row."""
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
