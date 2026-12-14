import calendar
import io
import xlsxwriter
from datetime import date
from odoo import api, fields, models, _
from odoo.exceptions import ValidationError
from datetime import date, timedelta

# ==========================================
# 1. MAIN MODELS
# ==========================================
class TargetAchieve(models.Model):
    _name = 'target.achieve'
    _inherit = ['mail.thread', 'mail.activity.mixin']
    _description = 'Sales Target Plan'

    name = fields.Char(string='Plan Name', compute='_compute_name', store=True, tracking=True)
    state = fields.Selection([('draft', 'Draft'), ('locked', 'Locked')], string="Status", default='draft',
                             tracking=True)
    target_type = fields.Selection([
        ('user', 'Salesperson'),
        ('team', 'Sales Team'),
        ('product', 'Product'),
        ('user_product', 'Salesperson by Product')
    ], string='Target Type', required=True, default='user', tracking=True)
    period_type = fields.Selection([('monthly', 'Monthly'), ('yearly', 'Yearly')], string='Period', required=True,
                                   default='monthly')
    year = fields.Char(string='Year', required=True, default=lambda self: str(date.today().year))
    month = fields.Selection([
        ('1', 'January'), ('2', 'February'), ('3', 'March'), ('4', 'April'),
        ('5', 'May'), ('6', 'June'), ('7', 'July'), ('8', 'August'),
        ('9', 'September'), ('10', 'October'), ('11', 'November'), ('12', 'December')
    ], string='Month', default=lambda self: str(date.today().month))

    date_from = fields.Date(string="Start Date", compute='_compute_dates', store=True)
    date_to = fields.Date(string="End Date", compute='_compute_dates', store=True)
    currency_id = fields.Many2one('res.currency', default=lambda self: self.env.company.currency_id)

    target_line_ids = fields.One2many('target.achieve.line', 'target_id', string="Target Lines")
    salesperson_plan_ids = fields.One2many('target.achieve.user', 'plan_id', string="Salespersons")

    @api.depends('target_type', 'period_type', 'year', 'month')
    def _compute_name(self):
        type_labels = dict(self._fields['target_type'].selection)
        month_labels = dict(self._fields['month'].selection)
        for rec in self:
            type_str = type_labels.get(rec.target_type, 'Target')
            month_str = month_labels.get(rec.month, '')
            if rec.period_type == 'yearly' and rec.year:
                rec.name = f"{rec.year} - {type_str} wise target"
            elif rec.period_type == 'monthly' and rec.year and rec.month:
                rec.name = f"{month_str} - {rec.year} {type_str} wise target"
            else:
                rec.name = "New Target Plan"

    @api.depends('year', 'month', 'period_type')
    def _compute_dates(self):
        for rec in self:
            if not rec.year:
                rec.date_from = rec.date_to = False
                continue
            y = int(rec.year)
            if rec.period_type == 'yearly':
                rec.date_from = date(y, 1, 1)
                rec.date_to = date(y, 12, 31)
            elif rec.period_type == 'monthly' and rec.month:
                m = int(rec.month)
                last_day = calendar.monthrange(y, m)[1]
                rec.date_from = date(y, m, 1)
                rec.date_to = date(y, m, last_day)
            else:
                rec.date_from = rec.date_to = False

    def action_lock(self):
        for rec in self:
            rec.state = 'locked'

    def action_unlock(self):
        for rec in self:
            rec.state = 'draft'

    def action_recalculate_achievement(self):
        for line in self.target_line_ids:
            line._compute_achieved_amount()
        for user_plan in self.salesperson_plan_ids:
            for line in user_plan.product_line_ids:
                line._compute_achieved_amount()

    def action_assign_all_salespersons(self):
        for plan in self:
            team_members = self.env['crm.team.member'].search([])
            sales_users = team_members.mapped('user_id').filtered(lambda u: not u.share)
            if plan.target_type == 'user':
                existing_users = plan.target_line_ids.mapped('user_id')
                new_lines = [(0, 0, {'user_id': user.id, 'target_amount': 0.0}) for user in sales_users if
                             user not in existing_users]
                if new_lines:
                    plan.write({'target_line_ids': new_lines})
            elif plan.target_type == 'user_product':
                existing_users = plan.salesperson_plan_ids.mapped('user_id')
                new_lines = [(0, 0, {'user_id': user.id}) for user in sales_users if user not in existing_users]
                if new_lines:
                    plan.write({'salesperson_plan_ids': new_lines})

    def action_print_report(self):
        self.ensure_one()
        # Dynamically routes to the unique report actions
        if self.period_type == 'yearly':
            return self.env.ref('sales_target_vs_achievement.action_report_target_achieve_landscape').report_action(
                self)
        else:
            return self.env.ref('sales_target_vs_achievement.action_report_target_achieve_portrait').report_action(self)

    def action_print_xlsx(self):
        self.ensure_one()
        output = io.BytesIO()
        workbook = xlsxwriter.Workbook(output, {'in_memory': True})
        self.env['report.sales_target_vs_achievement.report_target_xlsx'].generate_xlsx_report(
            workbook, {}, self
        )
        workbook.close()

        filename = f"Target_Achievement_{self.year or 'Report'}.xlsx"

        # Remove previous export attachment for this record
        self.env['ir.attachment'].search([
            ('res_model', '=', self._name),
            ('res_id', '=', self.id),
            ('name', 'like', 'Target_Achievement_%'),
        ]).unlink()

        attachment = self.env['ir.attachment'].create({
            'name': filename,
            'type': 'binary',
            'raw': output.getvalue(),
            'res_model': self._name,
            'res_id': self.id,
            'mimetype': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        })

        return {
            'type': 'ir.actions.act_url',
            'url': f'/web/content/{attachment.id}?download=true',
            'target': 'self',
        }

    @api.constrains('target_type', 'period_type', 'year', 'month')
    def _check_unique_target_plan(self):
        for rec in self:
            domain = [('id', '!=', rec.id), ('target_type', '=', rec.target_type),
                      ('period_type', '=', rec.period_type), ('year', '=', rec.year)]
            if rec.period_type == 'monthly':
                domain.append(('month', '=', rec.month))
            duplicate = self.search(domain, limit=1)
            if duplicate:
                type_dict = dict(self._fields['target_type'].selection)
                type_label = type_dict.get(rec.target_type, 'this type')
                if rec.period_type == 'monthly':
                    month_dict = dict(self._fields['month'].selection)
                    month_label = month_dict.get(rec.month, '')
                    raise ValidationError(
                        f"You cannot save this record! A Monthly '{type_label}' plan already exists for {month_label} {rec.year}.")
                else:
                    raise ValidationError(
                        f"You cannot save this record! A Yearly '{type_label}' plan already exists for {rec.year}.")

    def action_fetch_monthly_targets(self):
        """ Automatically builds the Yearly Plan by aggregating all Monthly targets """
        for plan in self:
            if plan.period_type != 'yearly':
                raise ValidationError(_("This action is only available for Yearly plans."))

            monthly_plans = self.env['target.achieve'].search([
                ('year', '=', plan.year),
                ('period_type', '=', 'monthly'),
                ('target_type', '=', plan.target_type)
            ])

            if not monthly_plans:
                raise ValidationError(_(f"No monthly plans found for the year {plan.year}."))

            # Target Type: Product (Global)
            if plan.target_type == 'product':
                plan.target_line_ids = [(5, 0, 0)]  # Clears existing lines to prevent duplicates
                product_data = {}
                for m_plan in monthly_plans:
                    for line in m_plan.target_line_ids:
                        if not line.product_id: continue
                        pid = line.product_id.id
                        if pid not in product_data:
                            product_data[pid] = {'qty': 0.0, 'amount': 0.0, 'unit_price': line.unit_price}
                        # Add up the monthly quantities and amounts
                        product_data[pid]['qty'] += line.target_qty
                        product_data[pid]['amount'] += line.target_amount

                new_lines = [(0, 0, {
                    'product_id': pid,
                    'target_qty': data['qty'],
                    'target_amount': data['amount'],
                    'unit_price': data['unit_price']
                }) for pid, data in product_data.items()]

                if new_lines:
                    plan.write({'target_line_ids': new_lines})

            # Target Type: Salesperson by Product (Nested)
            elif plan.target_type == 'user_product':
                plan.salesperson_plan_ids = [(5, 0, 0)]  # Clears existing users
                user_data = {}
                for m_plan in monthly_plans:
                    for u_plan in m_plan.salesperson_plan_ids:
                        uid = u_plan.user_id.id
                        if uid not in user_data:
                            user_data[uid] = {}
                        for line in u_plan.product_line_ids:
                            if not line.product_id: continue
                            pid = line.product_id.id
                            if pid not in user_data[uid]:
                                user_data[uid][pid] = {'qty': 0.0, 'amount': 0.0, 'unit_price': line.unit_price}
                            # Add up the monthly quantities and amounts per salesperson
                            user_data[uid][pid]['qty'] += line.target_qty
                            user_data[uid][pid]['amount'] += line.target_amount

                new_users = []
                for uid, products in user_data.items():
                    new_products = [(0, 0, {
                        'product_id': pid,
                        'target_qty': data['qty'],
                        'target_amount': data['amount'],
                        'unit_price': data['unit_price']
                    }) for pid, data in products.items()]

                    new_users.append((0, 0, {
                        'user_id': uid,
                        'product_line_ids': new_products
                    }))

                if new_users:
                    plan.write({'salesperson_plan_ids': new_users})

            # Universal Support: Also aggregate standard User / Team targets
            elif plan.target_type == 'user':
                plan.target_line_ids = [(5, 0, 0)]
                user_data = {}
                for m_plan in monthly_plans:
                    for line in m_plan.target_line_ids:
                        if not line.user_id: continue
                        uid = line.user_id.id
                        if uid not in user_data:
                            user_data[uid] = 0.0
                        user_data[uid] += line.target_amount
                new_lines = [(0, 0, {'user_id': uid, 'target_amount': amt}) for uid, amt in user_data.items()]
                if new_lines: plan.write({'target_line_ids': new_lines})

            elif plan.target_type == 'team':
                plan.target_line_ids = [(5, 0, 0)]
                team_data = {}
                for m_plan in monthly_plans:
                    for line in m_plan.target_line_ids:
                        if not line.team_id: continue
                        tid = line.team_id.id
                        if tid not in team_data:
                            team_data[tid] = 0.0
                        team_data[tid] += line.target_amount
                new_lines = [(0, 0, {'team_id': tid, 'target_amount': amt}) for tid, amt in team_data.items()]
                if new_lines: plan.write({'target_line_ids': new_lines})

class TargetAchieveUser(models.Model):
    _name = 'target.achieve.user'
    _description = 'Target Plan - Salesperson Level'

    plan_id = fields.Many2one('target.achieve', string="Plan Reference", ondelete='cascade')
    user_id = fields.Many2one('res.users', string="Salesperson", required=True)
    currency_id = fields.Many2one(related='plan_id.currency_id')

    total_target = fields.Monetary(string="Total Target", compute="_compute_totals", store=True)
    total_achieved = fields.Monetary(string="Total Achieved", compute="_compute_totals", store=True)
    achievement_percentage = fields.Float(string="Completed %", compute="_compute_totals", store=True)
    product_line_ids = fields.One2many('target.achieve.line', 'user_plan_id', string="Products")

    @api.depends('product_line_ids.target_amount', 'product_line_ids.achieved_amount',
                 'product_line_ids.yearly_target_amount')
    def _compute_totals(self):
        for rec in self:
            if rec.plan_id.period_type == 'yearly':
                tot_tgt = sum(rec.product_line_ids.mapped('yearly_target_amount'))
            else:
                tot_tgt = sum(rec.product_line_ids.mapped('target_amount'))
            tot_ach = sum(rec.product_line_ids.mapped('achieved_amount'))
            rec.total_target = tot_tgt
            rec.total_achieved = tot_ach
            rec.achievement_percentage = (tot_ach / tot_tgt) if tot_tgt > 0 else 0.0


class TargetAchieveLine(models.Model):
    _name = 'target.achieve.line'
    _description = 'Target Plan Line'

    target_id = fields.Many2one('target.achieve', string="Target Reference", ondelete='cascade')
    user_plan_id = fields.Many2one('target.achieve.user', string="Nested Plan", ondelete='cascade')
    currency_id = fields.Many2one(related='target_id.currency_id')

    user_id = fields.Many2one('res.users', string="Salesperson")
    team_id = fields.Many2one('crm.team', string="Sales Team")
    product_id = fields.Many2one('product.product', string="Product")

    month = fields.Selection([
        ('1', 'Jan'), ('2', 'Feb'), ('3', 'Mar'), ('4', 'Apr'),
        ('5', 'May'), ('6', 'Jun'), ('7', 'Jul'), ('8', 'Aug'),
        ('9', 'Sep'), ('10', 'Oct'), ('11', 'Nov'), ('12', 'Dec')
    ], string='Month', compute='_compute_month', store=True, readonly=False)

    target_qty = fields.Float(string="Target Qty", default=0.0)
    achieved_qty = fields.Float(string="Sold Qty", compute='_compute_achieved_amount', store=True)

    target_amount = fields.Monetary(string="Target Amount", compute='_compute_target_amount', store=True,
                                    readonly=False, required=True, default=0.0)
    achieved_amount = fields.Monetary(string="Current Sales", compute='_compute_achieved_amount', store=True)
    achievement_percentage = fields.Float(string="Completed %", compute='_compute_achieved_amount', store=True)

    # Invoicing & General Margin
    achieved_margin = fields.Monetary(string="Achieved Margin", compute='_compute_achieved_amount', store=True)
    invoice_count = fields.Integer(
        string="Invoice Count",
        compute='_compute_achieved_amount',
        store=True,
    )

    invoice_amount = fields.Monetary(
        string="Invoice Amount",
        compute='_compute_achieved_amount',
        store=True,
    )

    # Product Specific Columns
    unit_price = fields.Float(string="Unit Price")
    shortage_qty = fields.Float(string="Shortage Qty", compute='_compute_shortage_qty', store=True)
    target_margin = fields.Monetary(string="Target Margin", compute='_compute_target_amount', store=True)
    margin_percentage = fields.Float(string="Margin %", compute='_compute_achieved_amount', store=True)

    yearly_target_amount = fields.Monetary(string="Total Monthly Targets (Year)",
                                           compute='_compute_yearly_target_amount')

    # Quotation Target & Achieved (Salesperson Target)
    quotation_target = fields.Monetary(string="Quotation Target", default=0.0)
    quotation_achieved = fields.Monetary(
        string="Quotation Achieved",
        compute='_compute_achieved_amount',
        store=True,
    )

    @api.onchange('product_id')
    def _onchange_product_id(self):
        """ Automatically fetch the sales price from the product """
        if self.product_id:
            self.unit_price = self.product_id.lst_price

    @api.depends('target_id.month', 'user_plan_id.plan_id.month', 'target_id.period_type',
                 'user_plan_id.plan_id.period_type')
    def _compute_month(self):
        for rec in self:
            plan = rec.target_id if rec.target_id else rec.user_plan_id.plan_id
            rec.month = plan.month if plan and plan.period_type == 'monthly' else False

    @api.depends('target_qty', 'unit_price', 'product_id')
    def _compute_target_amount(self):
        """ Target Amount = Qty * Unit Price | Target Margin = Target Amount - (Qty * Cost) """
        for rec in self:
            plan = rec.target_id if rec.target_id else rec.user_plan_id.plan_id
            if plan and plan.target_type in ['product', 'user_product'] and rec.product_id:
                rec.target_amount = rec.target_qty * rec.unit_price

                cost = rec.product_id.standard_price * rec.target_qty
                rec.target_margin = rec.target_amount - cost
            else:
                rec.target_amount = rec.target_amount or 0.0
                rec.target_margin = 0.0

    @api.depends('target_qty', 'achieved_qty')
    def _compute_shortage_qty(self):
        """ Shortage Qty = Target Qty - Achieved Qty (Floored at 0) """
        for rec in self:
            shortage = rec.target_qty - rec.achieved_qty
            rec.shortage_qty = shortage if shortage > 0 else 0.0

    @api.depends('target_id.year', 'user_plan_id.plan_id.year', 'month', 'user_id', 'team_id', 'product_id',
                 'target_amount', 'target_qty', 'unit_price')
    def _compute_achieved_amount(self):
        for rec in self:
            plan = rec.target_id if rec.target_id else rec.user_plan_id.plan_id

            if not plan or not plan.year:
                rec.achieved_amount = rec.achieved_qty = rec.achievement_percentage = 0.0
                rec.achieved_margin = 0.0
                rec.invoice_count = 0
                rec.invoice_amount = 0.0
                rec.margin_percentage = 0.0
                rec.quotation_achieved = 0.0
                continue

            y = int(plan.year)
            if plan.period_type == 'monthly' and rec.month:
                m = int(rec.month)
                calc_date_from = date(y, m, 1)
                calc_date_to = date(y, m, calendar.monthrange(y, m)[1])
            else:
                calc_date_from = date(y, 1, 1)
                calc_date_to = date(y, 12, 31)

            total_sales = total_qty = 0.0
            total_margin = 0.0
            total_quotation = 0.0
            invoice_count = 0
            invoice_amount = 0.0

            if rec.target_id:
                if plan.target_type == 'user' and rec.user_id:
                    orders = self.env['sale.order'].search([
                        ('user_id', '=', rec.user_id.id),
                        ('state', 'in', ['sale', 'done']),
                        ('date_order', '>=', calc_date_from),
                        ('date_order', '<=', calc_date_to)
                    ])
                    total_sales = sum(orders.mapped('amount_untaxed'))
                    total_margin = sum(orders.mapped('margin'))

                    quotations = self.env['sale.order'].search([
                        ('user_id', '=', rec.user_id.id),
                        ('state', 'in', ['draft', 'sent']),
                        ('date_order', '>=', calc_date_from),
                        ('date_order', '<=', calc_date_to),
                    ])
                    total_quotation = sum(quotations.mapped('amount_untaxed'))

                    invoices = orders.mapped('invoice_ids').filtered(
                        lambda inv: inv.move_type == 'out_invoice'
                                    and inv.state == 'posted'
                    )

                    invoice_count = len(invoices)
                    invoice_amount = sum(invoices.mapped('amount_total'))

                elif plan.target_type == 'team' and rec.team_id:
                    orders = self.env['sale.order'].search([
                        ('team_id', '=', rec.team_id.id), ('state', 'in', ['sale', 'done']),
                        ('date_order', '>=', calc_date_from), ('date_order', '<=', calc_date_to)
                    ])
                    total_sales = sum(orders.mapped('amount_untaxed'))

                elif plan.target_type == 'product' and rec.product_id:
                    order_lines = self.env['sale.order.line'].search([
                        ('product_id', '=', rec.product_id.id), ('order_id.state', 'in', ['sale', 'done']),
                        ('order_id.date_order', '>=', calc_date_from), ('order_id.date_order', '<=', calc_date_to)
                    ])
                    total_qty = sum(order_lines.mapped('product_uom_qty'))
                    total_sales = total_qty * rec.unit_price
                    total_margin = sum(order_lines.mapped('margin'))

            elif rec.user_plan_id and rec.product_id:
                order_lines = self.env['sale.order.line'].search([
                    ('order_id.user_id', '=', rec.user_plan_id.user_id.id), ('product_id', '=', rec.product_id.id),
                    ('order_id.state', 'in', ['sale', 'done']), ('order_id.date_order', '>=', calc_date_from),
                    ('order_id.date_order', '<=', calc_date_to)
                ])
                total_qty = sum(order_lines.mapped('product_uom_qty'))
                total_sales = total_qty * rec.unit_price
                total_margin = sum(order_lines.mapped('margin'))

            rec.achieved_amount = total_sales
            rec.achieved_qty = total_qty
            rec.achieved_margin = total_margin
            rec.invoice_count = invoice_count
            rec.invoice_amount = invoice_amount
            rec.quotation_achieved = total_quotation

            if plan.target_type in ['product', 'user_product']:
                rec.achievement_percentage = (total_qty / rec.target_qty) if rec.target_qty > 0 else 0.0
                rec.margin_percentage = (total_margin / rec.target_margin) if rec.target_margin > 0 else 0.0
            else:
                active_target = rec.yearly_target_amount if plan.period_type == 'yearly' else rec.target_amount
                rec.achievement_percentage = (total_sales / active_target) if active_target > 0 else 0.0
                rec.margin_percentage = 0.0

    def _compute_yearly_target_amount(self):
        for rec in self:
            plan = rec.target_id if rec.target_id else rec.user_plan_id.plan_id
            if not plan or not plan.year:
                rec.yearly_target_amount = 0.0
                continue

            monthly_plans = self.env['target.achieve'].search([
                ('year', '=', plan.year), ('period_type', '=', 'monthly'), ('target_type', '=', plan.target_type)
            ])
            total = 0.0

            if not monthly_plans:
                rec.yearly_target_amount = 0.0
                continue

            if plan.target_type == 'user' and rec.user_id:
                lines = monthly_plans.mapped('target_line_ids').filtered(lambda l: l.user_id.id == rec.user_id.id)
                total = sum(lines.mapped('target_amount'))
            elif plan.target_type == 'team' and rec.team_id:
                lines = monthly_plans.mapped('target_line_ids').filtered(lambda l: l.team_id.id == rec.team_id.id)
                total = sum(lines.mapped('target_amount'))
            elif plan.target_type == 'product' and rec.product_id:
                lines = monthly_plans.mapped('target_line_ids').filtered(lambda l: l.product_id.id == rec.product_id.id)
                total = sum(lines.mapped('target_amount'))
            elif plan.target_type == 'user_product' and rec.user_plan_id and rec.product_id:
                user_plans = monthly_plans.mapped('salesperson_plan_ids').filtered(
                    lambda u: u.user_id.id == rec.user_plan_id.user_id.id)
                lines = user_plans.mapped('product_line_ids').filtered(lambda l: l.product_id.id == rec.product_id.id)
                total = sum(lines.mapped('target_amount'))

            rec.yearly_target_amount = total

    def action_view_invoices(self):
        self.ensure_one()
        plan = self.target_id if self.target_id else self.user_plan_id.plan_id
        if not plan or not plan.year or not self.user_id:
            return False

        y = int(plan.year)
        if plan.period_type == 'monthly' and self.month:
            m = int(self.month)
            calc_date_from = date(y, m, 1)
            calc_date_to = date(y, m, calendar.monthrange(y, m)[1])
        else:
            calc_date_from = date(y, 1, 1)
            calc_date_to = date(y, 12, 31)

        orders = self.env['sale.order'].search([
            ('user_id', '=', self.user_id.id),
            ('state', 'in', ['sale', 'done']),
            ('date_order', '>=', calc_date_from),
            ('date_order', '<=', calc_date_to),
        ])
        invoices = orders.mapped('invoice_ids').filtered(
            lambda inv: inv.move_type == 'out_invoice' and inv.state == 'posted'
        )

        return {
            'name': _('Invoices - %s', self.user_id.name),
            'type': 'ir.actions.act_window',
            'res_model': 'account.move',
            'view_mode': 'list,form',
            'domain': [('id', 'in', invoices.ids)],
            'context': {'create': False},
        }

# ==========================================
# 2. REPORT PARSERS
# ==========================================
class ReportTargetAchieve(models.AbstractModel):
    _name = 'report.sales_target_vs_achievement.report_target_template'
    _description = 'Target Achieve Report Parser'

    @api.model
    def _get_report_values(self, docids, data=None):
        docs = self.env['target.achieve'].browse(docids)
        yearly_data = {}

        for doc in docs:
            if doc.period_type == 'yearly':
                yearly_data[doc.id] = []
                for line in doc.target_line_ids:
                    name = ''
                    if doc.target_type == 'user' and line.user_id:
                        name = line.user_id.name
                    elif doc.target_type == 'team' and line.team_id:
                        name = line.team_id.name
                    elif doc.target_type == 'product' and line.product_id:
                        name = line.product_id.name

                    line_data = {'name': name, 'months': [], 'total_tgt': 0.0, 'total_ach': 0.0}

                    for m in range(1, 13):
                        m_plans = self.env['target.achieve'].search(
                            [('year', '=', doc.year), ('period_type', '=', 'monthly'),
                             ('target_type', '=', doc.target_type), ('month', '=', str(m))])
                        tgt = 0.0
                        if m_plans:
                            if doc.target_type == 'user':
                                tgt = sum(m_plans.mapped('target_line_ids').filtered(
                                    lambda l: l.user_id.id == line.user_id.id).mapped('target_amount'))
                            elif doc.target_type == 'team':
                                tgt = sum(m_plans.mapped('target_line_ids').filtered(
                                    lambda l: l.team_id.id == line.team_id.id).mapped('target_amount'))
                            elif doc.target_type == 'product':
                                tgt = sum(m_plans.mapped('target_line_ids').filtered(
                                    lambda l: l.product_id.id == line.product_id.id).mapped('target_amount'))

                        ach = 0.0
                        start_date = date(int(doc.year), m, 1)
                        end_date = date(int(doc.year), m, calendar.monthrange(int(doc.year), m)[1])

                        if doc.target_type == 'user':
                            orders = self.env['sale.order'].search(
                                [('user_id', '=', line.user_id.id), ('state', 'in', ['sale', 'done']),
                                 ('date_order', '>=', start_date), ('date_order', '<=', end_date)])
                            ach = sum(orders.mapped('amount_untaxed'))
                        elif doc.target_type == 'team':
                            orders = self.env['sale.order'].search(
                                [('team_id', '=', line.team_id.id), ('state', 'in', ['sale', 'done']),
                                 ('date_order', '>=', start_date), ('date_order', '<=', end_date)])
                            ach = sum(orders.mapped('amount_untaxed'))
                        elif doc.target_type == 'product':
                            order_lines = self.env['sale.order.line'].search(
                                [('product_id', '=', line.product_id.id), ('order_id.state', 'in', ['sale', 'done']),
                                 ('order_id.date_order', '>=', start_date), ('order_id.date_order', '<=', end_date)])
                            ach = sum(order_lines.mapped('price_subtotal'))

                        perc = (ach / tgt * 100.0) if tgt > 0 else 0.0
                        line_data['months'].append({'tgt': tgt, 'ach': ach, 'perc': perc})
                        line_data['total_tgt'] += tgt
                        line_data['total_ach'] += ach

                    line_data['total_perc'] = (line_data['total_ach'] / line_data['total_tgt'] * 100.0) if line_data[
                                                                                                               'total_tgt'] > 0 else 0.0
                    yearly_data[doc.id].append(line_data)

        return {
            'doc_ids': docids,
            'doc_model': 'target.achieve',
            'docs': docs,
            'yearly_data': yearly_data,
        }


# Wrapper for Portrait Routing
class ReportTargetAchievePortrait(models.AbstractModel):
    _name = 'report.sales_target_vs_achievement.report_target_portrait'
    _description = 'Portrait Parser Wrapper'

    @api.model
    def _get_report_values(self, docids, data=None):
        return self.env['report.sales_target_vs_achievement.report_target_template']._get_report_values(docids, data)


# Wrapper for Landscape Routing
class ReportTargetAchieveLandscape(models.AbstractModel):
    _name = 'report.sales_target_vs_achievement.report_target_landscape'
    _description = 'Landscape Parser Wrapper'

    @api.model
    def _get_report_values(self, docids, data=None):
        return self.env['report.sales_target_vs_achievement.report_target_template']._get_report_values(docids, data)


class TargetAchieveXlsx(models.AbstractModel):
    _name = 'report.sales_target_vs_achievement.report_target_xlsx'
    _inherit = 'report.report_xlsx.abstract'
    _description = 'Target vs Achievement Excel Report'

    def generate_xlsx_report(self, workbook, data, records):
        # 1. Standard Excel Cell Styling
        head_format = workbook.add_format(
            {'bold': True, 'align': 'center', 'valign': 'vcenter', 'bg_color': '#d4edda', 'border': 1})
        head_dark = workbook.add_format(
            {'bold': True, 'align': 'center', 'valign': 'vcenter', 'bg_color': '#c3e6cb', 'border': 1})
        cell_format = workbook.add_format({'border': 1, 'valign': 'vcenter', 'align': 'center'})
        num_format = workbook.add_format({'border': 1, 'num_format': '#,##0.00'})
        perc_format = workbook.add_format({'border': 1, 'num_format': '0.00%'})
        name_format = workbook.add_format({'border': 1, 'bg_color': '#fff3cd', 'bold': True, 'valign': 'vcenter'})
        title_format = workbook.add_format({'bold': True, 'font_size': 14, 'align': 'center'})
        subtitle_format = workbook.add_format({'bold': True, 'font_size': 11, 'align': 'center'})

        # 2. Lavender Styles for Zero Values
        num_lav = workbook.add_format({'border': 1, 'bg_color': '#e6e6fa', 'num_format': '#,##0.00'})
        perc_lav = workbook.add_format({'border': 1, 'bg_color': '#e6e6fa', 'num_format': '0.00%'})

        # 3. Footer Styles (Including Lavender variations)
        foot_num = workbook.add_format({'bold': True, 'border': 1, 'bg_color': '#d4edda', 'num_format': '#,##0.00'})
        foot_perc = workbook.add_format({'bold': True, 'border': 1, 'bg_color': '#d4edda', 'num_format': '0.00%'})
        foot_num_dark = workbook.add_format(
            {'bold': True, 'border': 1, 'bg_color': '#c3e6cb', 'num_format': '#,##0.00'})
        foot_perc_dark = workbook.add_format({'bold': True, 'border': 1, 'bg_color': '#c3e6cb', 'num_format': '0.00%'})
        foot_num_lav = workbook.add_format({'bold': True, 'border': 1, 'bg_color': '#e6e6fa', 'num_format': '#,##0.00'})
        foot_perc_lav = workbook.add_format({'bold': True, 'border': 1, 'bg_color': '#e6e6fa', 'num_format': '0.00%'})

        # 4. Salesperson Grouping Format (for user_product)
        group_format = workbook.add_format({'bold': True, 'bg_color': '#f0f0f0', 'font_color': '#4472c4', 'border': 1})

        main_parser = self.env['report.sales_target_vs_achievement.report_target_template']
        report_data = main_parser._get_report_values(records.ids, data)
        yearly_data_dict = report_data.get('yearly_data', {})

        for doc in records:
            sheet = workbook.add_worksheet(f"Target {doc.year}")

            # Dynamic Header Merging width
            if doc.target_type in ['product', 'user_product']:
                last_col = 11
            elif doc.period_type == 'monthly':
                last_col = 4
            else:
                last_col = 40  # Sl(1) + Name(1) + (12 months * 3) + YearTotal(3) - 1 = 40

            sheet.merge_range(0, 0, 0, last_col, "Target vs Achievement Analysis", title_format)
            if doc.period_type == 'yearly':
                sheet.merge_range(1, 0, 1, last_col, f"For the Year: {doc.year}", subtitle_format)
            else:
                month_dict = dict(doc._fields['month'].selection)
                sheet.merge_range(1, 0, 1, last_col, f"For the Month: {month_dict.get(doc.month, '')} {doc.year}",
                                  subtitle_format)

            row = 4

            # =============================================================
            # LAYOUT 1: FLAT SUMMARY (All Product & User_Product targets)
            # =============================================================
            if doc.target_type in ['product', 'user_product']:
                headers = ['Sl.no', 'Product Name', 'Unit Price', 'Target Qty', 'Sold Qty', 'Shortage',
                           'Target Amount', 'Amount Achieved', 'Achievement %', 'Target Margin', 'Ach Margin',
                           'Margin %']

                for col, head in enumerate(headers):
                    sheet.write(row, col, head, head_format)

                sheet.set_column('B:B', 30)
                sheet.set_column('C:L', 15)

                row += 1
                sl_no = 1
                tot_tgt_qty = tot_ach_qty = tot_shortage = tot_tgt_amt = tot_ach_amt = tot_tgt_margin = tot_ach_margin = 0.0
                current_salesperson = ''

                all_lines = doc.target_line_ids if doc.target_type != 'user_product' else doc.salesperson_plan_ids.mapped(
                    'product_line_ids')

                for line in all_lines:
                    if line.target_amount > 0 or line.target_qty > 0:

                        # Apply Grouping Row for Salespersons
                        if doc.target_type == 'user_product' and current_salesperson != line.user_plan_id.user_id.name:
                            current_salesperson = line.user_plan_id.user_id.name
                            sheet.merge_range(row, 0, row, 11, f"Salesperson: {current_salesperson}", group_format)
                            row += 1

                        col = 0
                        sheet.write(row, col, sl_no, cell_format)
                        col += 1

                        sheet.write(row, col, line.product_id.name, name_format)
                        col += 1
                        sheet.write(row, col, line.unit_price, num_format)
                        col += 1

                        sheet.write(row, col, line.target_qty, num_lav if line.target_qty == 0 else num_format)
                        col += 1
                        sheet.write(row, col, line.achieved_qty, num_lav if line.achieved_qty == 0 else num_format)
                        col += 1
                        sheet.write(row, col, line.shortage_qty, num_lav if line.shortage_qty == 0 else num_format)
                        col += 1

                        sheet.write(row, col, line.target_amount, num_lav if line.target_amount == 0 else num_format)
                        col += 1
                        sheet.write(row, col, line.achieved_amount,
                                    num_lav if line.achieved_amount == 0 else num_format)
                        col += 1
                        sheet.write(row, col, line.achievement_percentage,
                                    perc_lav if line.achievement_percentage == 0 else perc_format)
                        col += 1

                        sheet.write(row, col, line.target_margin, num_lav if line.target_margin == 0 else num_format)
                        col += 1
                        sheet.write(row, col, line.achieved_margin,
                                    num_lav if line.achieved_margin == 0 else num_format)
                        col += 1
                        sheet.write(row, col, line.margin_percentage,
                                    perc_lav if line.margin_percentage == 0 else perc_format)
                        col += 1

                        tot_tgt_qty += line.target_qty
                        tot_ach_qty += line.achieved_qty
                        tot_shortage += line.shortage_qty
                        tot_tgt_amt += line.target_amount
                        tot_ach_amt += line.achieved_amount
                        tot_tgt_margin += line.target_margin
                        tot_ach_margin += line.achieved_margin

                        row += 1
                        sl_no += 1

                # Product Totals Footer
                sheet.merge_range(row, 0, row, 2, 'Total', head_format)
                col = 3
                sheet.write(row, col, tot_tgt_qty, num_lav if tot_tgt_qty == 0 else num_format)
                col += 1
                sheet.write(row, col, tot_ach_qty, num_lav if tot_ach_qty == 0 else num_format)
                col += 1
                sheet.write(row, col, tot_shortage, num_lav if tot_shortage == 0 else num_format)
                col += 1

                sheet.write(row, col, tot_tgt_amt, num_lav if tot_tgt_amt == 0 else num_format)
                col += 1
                sheet.write(row, col, tot_ach_amt, num_lav if tot_ach_amt == 0 else num_format)
                col += 1

                total_perc = (tot_ach_qty / tot_tgt_qty) if tot_tgt_qty > 0 else 0.0
                sheet.write(row, col, total_perc, perc_lav if total_perc == 0 else perc_format)
                col += 1

                sheet.write(row, col, tot_tgt_margin, num_lav if tot_tgt_margin == 0 else num_format)
                col += 1
                sheet.write(row, col, tot_ach_margin, num_lav if tot_ach_margin == 0 else num_format)
                col += 1

                total_margin_perc = (tot_ach_margin / tot_tgt_margin) if tot_tgt_margin > 0 else 0.0
                sheet.write(row, col, total_margin_perc, perc_lav if total_margin_perc == 0 else perc_format)

            # =============================================================
            # LAYOUT 2: MONTHLY SUMMARY (Only User & Team targets)
            # =============================================================
            elif doc.period_type == 'monthly':
                headers = ['Sl.no', 'Name', 'Target Amount', 'Amount Achieved', 'Percentage (%)']

                for col, head in enumerate(headers):
                    sheet.write(row, col, head, head_format)

                sheet.set_column('B:B', 30)
                sheet.set_column('C:E', 18)

                row += 1
                sl_no = 1
                total_tgt = total_ach = 0.0

                for line in doc.target_line_ids:
                    if line.target_amount > 0:
                        col = 0
                        sheet.write(row, col, sl_no, cell_format)
                        col += 1

                        name = line.user_id.name if doc.target_type == 'user' else line.team_id.name
                        sheet.write(row, col, name, name_format)
                        col += 1

                        sheet.write(row, col, line.target_amount, num_lav if line.target_amount == 0 else num_format)
                        col += 1
                        sheet.write(row, col, line.achieved_amount,
                                    num_lav if line.achieved_amount == 0 else num_format)
                        col += 1
                        sheet.write(row, col, line.achievement_percentage,
                                    perc_lav if line.achievement_percentage == 0 else perc_format)
                        col += 1

                        total_tgt += line.target_amount
                        total_ach += line.achieved_amount
                        row += 1
                        sl_no += 1

                # Monthly User/Team Totals
                sheet.merge_range(row, 0, row, 1, 'Total', head_format)
                col = 2
                sheet.write(row, col, total_tgt, num_lav if total_tgt == 0 else num_format)
                col += 1
                sheet.write(row, col, total_ach, num_lav if total_ach == 0 else num_format)
                col += 1

                total_perc = (total_ach / total_tgt) if total_tgt > 0 else 0.0
                sheet.write(row, col, total_perc, perc_lav if total_perc == 0 else perc_format)

            # =============================================================
            # LAYOUT 3: YEARLY 12-MONTH MATRIX (Only User & Team targets)
            # =============================================================
            else:
                months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
                sheet.merge_range(row, 0, row + 1, 0, 'Sl.no', head_format)
                sheet.merge_range(row, 1, row + 1, 1, 'Name', head_format)

                sheet.set_column('B:B', 30)
                sheet.set_column('C:AO', 11)

                col = 2
                for m in months:
                    sheet.merge_range(row, col, row, col + 2, m, head_format)
                    sheet.write(row + 1, col, 'Tgt', head_format)
                    sheet.write(row + 1, col + 1, 'Ach', head_format)
                    sheet.write(row + 1, col + 2, '%', head_format)
                    col += 3

                sheet.merge_range(row, col, row, col + 2, 'Total Year', head_dark)
                sheet.write(row + 1, col, 'Tgt', head_dark)
                sheet.write(row + 1, col + 1, 'Ach', head_dark)
                sheet.write(row + 1, col + 2, '%', head_dark)

                row += 2
                sl_no = 1
                yearly_data = yearly_data_dict.get(doc.id, [])

                for r in yearly_data:
                    sheet.write(row, 0, sl_no, cell_format)
                    sheet.write(row, 1, r['name'], name_format)

                    c = 2
                    for m_data in r['months']:
                        sheet.write(row, c, m_data['tgt'], num_lav if m_data['tgt'] == 0 else num_format)
                        sheet.write(row, c + 1, m_data['ach'], num_lav if m_data['ach'] == 0 else num_format)
                        sheet.write(row, c + 2, (m_data['perc'] / 100.0),
                                    perc_lav if m_data['perc'] == 0 else perc_format)
                        c += 3

                    # Yearly Row Totals
                    sheet.write(row, c, r['total_tgt'], num_lav if r['total_tgt'] == 0 else num_format)
                    sheet.write(row, c + 1, r['total_ach'], num_lav if r['total_ach'] == 0 else num_format)
                    sheet.write(row, c + 2, (r['total_perc'] / 100.0),
                                perc_lav if r['total_perc'] == 0 else perc_format)

                    row += 1
                    sl_no += 1

                # YEARLY GRAND TOTAL FOOTER ROW
                sheet.merge_range(row, 0, row, 1, 'Grand Total', head_format)
                c = 2

                for i in range(12):
                    sum_tgt = sum(r['months'][i]['tgt'] for r in yearly_data)
                    sum_ach = sum(r['months'][i]['ach'] for r in yearly_data)
                    sum_perc = (sum_ach / sum_tgt) if sum_tgt > 0 else 0.0

                    sheet.write(row, c, sum_tgt, foot_num_lav if sum_tgt == 0 else foot_num)
                    sheet.write(row, c + 1, sum_ach, foot_num_lav if sum_ach == 0 else foot_num)
                    sheet.write(row, c + 2, sum_perc, foot_perc_lav if sum_perc == 0 else foot_perc)
                    c += 3

                grand_tgt = sum(r['total_tgt'] for r in yearly_data)
                grand_ach = sum(r['total_ach'] for r in yearly_data)
                grand_perc = (grand_ach / grand_tgt) if grand_tgt > 0 else 0.0

                sheet.write(row, c, grand_tgt, foot_num_lav if grand_tgt == 0 else foot_num_dark)
                sheet.write(row, c + 1, grand_ach, foot_num_lav if grand_ach == 0 else foot_num_dark)
                sheet.write(row, c + 2, grand_perc, foot_perc_lav if grand_perc == 0 else foot_perc_dark)

