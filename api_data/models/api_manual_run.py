# models/api_manual_run_wizard.py
from odoo import models, fields, api
from datetime import datetime

class ApiManualRunWizard(models.TransientModel):
    _name = 'api.manual.run.wizard'
    _description = 'API Manual Run Wizard'

    api_name = fields.Selection([
        # ('activity_master', 'Activity Master'),
        # ('amendment_items', 'Amendment Items'),
        # ('bu', 'Business Unit'),
        # ('item_master', 'Item Master'),
        ('vj_po', 'Purchase Order'),
        # ('sub_bu', 'Sub Business Unit'),
        # ('wo', 'Work Order'),
        # ('bu_hierarchy', 'Bu Hierarchy'),
        # ('inventory', 'Inventory'),
        # ('wo_amd', 'Work Order Amendment')
    ], string="API Name", required=True)

    start_date = fields.Date("Start Date", required=True)
    end_date = fields.Date("End Date", required=True)


    def action_run_manual_api(self):
        self.env['vj.purchase.order'].action_vjpo({
            'start_date': self.start_date.strftime('%Y-%m-%d'),
            'end_date': self.end_date.strftime('%Y-%m-%d'),
            'timestamp': datetime.now(),
        })
        return {'type': 'ir.actions.act_window_close'}


