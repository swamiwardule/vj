from odoo import models, api, fields, _
from odoo.exceptions import UserError, RedirectWarning, ValidationError, Warning
import logging
_logger = logging.getLogger(__name__)
import pandas as pd
from collections import Counter
from datetime import datetime
from pathlib import Path
import xlsxwriter

class TestCode(models.Model):
    _name = 'test.code'
    #_order = 'notification_dt desc, id desc'
    _description = "Test Code"

    name = fields.Char('Name')

    def delete_ff(self):
        """Export activities for project 14 to a timestamped Excel file."""
        export_dir = Path('/opt/odoo16/odoo-custom-addons/vjd')
        export_dir.mkdir(parents=True, exist_ok=True)

        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S_%f')
        file_path = export_dir / f'project_data_{timestamp}.xlsx'

        workbook = xlsxwriter.Workbook(str(file_path))
        project = self.env['project.info'].browse(21)
        used_names = {}

        for tower_line in project.project_info_tower_line_temp:
            sheet_base = (tower_line.tower_id.name or "Unnamed Tower")[:31]
            index = used_names.get(sheet_base.lower(), 0) + 1
            used_names[sheet_base.lower()] = index
            sheet_name = f"{sheet_base[:28]}_{index}" if index > 1 else sheet_base

            ws = workbook.add_worksheet(sheet_name)
            ws.write_row(0, 0, ['Name (Flat/Floor)', 'Activity Name', 'State'])
            row = 1
            for loc in tower_line.tower_id.tower_floor_line_id:
                for act in loc.activity_ids:
                    ws.write_row(row, 0, [loc.name, act.name, act.state])
                    row += 1

            for loc in tower_line.tower_id.tower_flat_line_id:
                for act in loc.activity_ids:
                    ws.write_row(row, 0, [loc.name, act.name, act.state])
                    row += 1


        workbook.close()
        return file_path

        #self.env['project.floors'].search([('vj_floor_id','>',0)],limit=150).unlink()
        #self.env['project.flats'].search([('vj_floor_id','>',0)],limit=150).unlink()
        # records = self.env['vjd.inventory'].search([('floorId','>',0),('unitSubType','=','Flat')])
        # _logger.info("---records--. (%s)", records)
        
        # for record in records:
        #     existing_ids = record.flat_activity_group_ids.ids  # Get current IDs
        #     new_ids = list(set(existing_ids + [24]))  # Avoid duplicates
        #     record.write({'flat_activity_group_ids': [(6, 0, new_ids)]})

    #0  Code to create construction activity group records
    def set_inv_records_To_draft(self):
        records = self.env['vjd.inventory'].search([])
        records.state = 'draft'
        # a = vj_inv_obj = self.env['vjd.inventory'].search([])
        # a.write({
        #     'flat_activity_group_ids': [(5, 0, 0)],  # Clears all records from the many2many field
        #     'floor_activity_group_ids': [(5, 0, 0)]  # Clears all records from the many2many field
        # })
        
        # return
        return

    #1  Code to create construction activity group records
    def create_construction_activity_group(self): 
        activity_master_obj = self.env['activity.master']
        construction_act_grp_obj = self.env['construction.activity.group']
        records = activity_master_obj.search([])  # Fetch all records
        names = records.mapped('constructionActivityGroup')  # Extract names
        name_counts = Counter(names)  # Count occurrences
        duplicate_names = [name for name, count in name_counts.items() if count >= 1]  # Extract only duplicate names
        
        for key in duplicate_names:
            try:
                rec = activity_master_obj.search([('constructionActivityGroup','=',key)],limit=1)
                const_act_grp_rec = construction_act_grp_obj.search([('name','=',key)])
                if not const_act_grp_rec:
                    construction_act_grp_obj.create({'name':key,'activity_group_id':rec.constructionActivityGroupID})
                else:
                    const_act_grp_rec.write({'activity_group_id':rec.constructionActivityGroupID})

            except Exception as e:
                pass

    # #2 code to map construction activity group to construction activity group id from activity.master
    # def map_activity_group_to_id(self):
    #     activity_records = self.env['activity.master'].search([])
    #     for activity in activity_records:
    #         if activity.constructionActivityGroup:
    #             # Find the corresponding construction.activity.group record by name
    #             group = self.env['construction.activity.group'].search([
    #                 ('name', '=', activity.constructionActivityGroup)
    #             ], limit=1)
    #             if group:
    #                 # Update the construction_activity_group_id field
    #                 group.write({'activity_group_id': activity.constructionActivityGroupID})

    #3 Project Activity Name
    def map_activity_with_activity_group(self):
        #path = "/home/chetan/work/VJ/vj-test-env/vjd/api_data/activity_mapping.xlsx"
        prod_path = "/opt/odoo16/odoo-custom-addons/vjd/api_data/activity_mapping.xlsx"

        df = pd.read_excel(prod_path, engine='openpyxl', sheet_name='Quality App activity')
        df = df.applymap(lambda x: x.strip() if isinstance(x, str) else x)
        # Drop rows where all values are NaN
        df = df.dropna(how='all')
        # Select the 4th, 5th, and 7th columns (index starts from 0)
        selected_columns = df.iloc[:, [0,1]]  
        # Drop rows where any of the selected columns have NaN
        selected_columns = selected_columns.dropna(how='any')
        project_act_name_obj = self.env['project.activity.name']
        con_act_group = self.env['construction.activity.group']
        # Print the selected rows
        count = 0
        for index, row in selected_columns.iterrows():
            # if row[0] == 'FLOOR 10' and int(row[1]) == 252:
            #     count+=1
            #print(row[0], row[1], row[2])  # Access column values
            act_records = project_act_name_obj.search([('realname', '=', row[0])]) 
            groups = con_act_group.search([('name', '=', row[1])])  # Search for activity groups by name

            if groups:
                # Assuming 'groups' can have multiple records and you want to add them all
                for group in groups:
                    # Add each group.id to the many2many field of inventory records
                    act_records.write({'construction_activity_group_ids': [(4, group.id)]})  # Add group to Many2many field
                    
        #_logger.info("---selected_columns--count---. (%s)", count)
        return
    #4 Inventory mapping
    def map_floor_id_with_activity_group(self):
        #path = "/home/chetan/work/VJ/vj-test-env/vjd/api_data/activity_mapping.xlsx"
        path = "/opt/odoo16/odoo-custom-addons/vjd/api_data/activity_mapping.xlsx"
        # Load the Excel file
        df = pd.read_excel(path, engine='openpyxl', sheet_name='Mapped')
        # Strip any leading/trailing spaces for all string columns
        df = df.applymap(lambda x: x.strip() if isinstance(x, str) else x)
        # Drop rows where all values are NaN
        df = df.dropna(how='all')
        # Select the 4th, 5th, and 7th columns (index starts from 0)
        selected_columns = df.iloc[:, [3,4,5,6]]  
        # Drop rows where any of the selected columns have NaN
        selected_columns = selected_columns.dropna(how='any')
        vj_inv_obj = self.env['vjd.inventory']
        con_act_group = self.env['construction.activity.group']
        # Print the selected rows
        count = 0
        for index, row in selected_columns.iterrows():
            if row[2] == 'FLOOR WISE':
                #     count+=1
                #print(row[0], row[1], row[2])  # Access column values
                inv_records = vj_inv_obj.search([('floorDesc', '=', row[0]), ('floorId', '=', int(row[1]))]) 
                groups = con_act_group.search([('name', '=', row[3])])  # Search for activity groups by name

                if groups:
                    # Assuming 'groups' can have multiple records and you want to add them all
                    for group in groups:
                        # Add each group.id to the many2many field of inventory records
                        inv_records.write({'floor_activity_group_ids': [(4, group.id)]})  # Add group to Many2many field
                        #inv_records.write({'type':'floor_wise'})
            if row[2] == 'FLAT WISE':
                inv_records = vj_inv_obj.search([('floorDesc', '=', row[0]), ('floorId', '=', int(row[1]))]) 
                groups = con_act_group.search([('name', '=', row[3])])  # Search for activity groups by name

                if groups:
                    # Assuming 'groups' can have multiple records and you want to add them all
                    for group in groups:
                        # Add each group.id to the many2many field of inventory records
                        inv_records.write({'flat_activity_group_ids': [(4, group.id)]})  # Add group to Many2many field
                        #inv_records.write({'type':'flat_wise'})
        #_logger.info("---selected_columns--count---. (%s)", count)
        return

    #5 Set Manual group in the inventory
    def set_manual_group_in_the_inventory(self):
        
        group_ids = [48]
        vj_inv_obj = self.env['vjd.inventory']
        inv_records = vj_inv_obj.search([('unitSubType', '=', 'Flat')])
            
        inv_records.write({'flat_activity_group_ids': [(4, 48)]})

    #_-------------------------------------------------------------#######3
    # def map_floor_id_with_activity_group(self):
    #     path = "/home/chetan/Downloads/activity_mapping.xlsx"
    #     # Load the Excel file
    #     df = pd.read_excel(path, engine='openpyxl', sheet_name='Mapped')
    #     # Strip any leading/trailing spaces for all string columns
    #     df = df.applymap(lambda x: x.strip() if isinstance(x, str) else x)
    #     # Drop rows where all values are NaN
    #     df = df.dropna(how='all')
    #     # Select the 4th, 5th, and 7th columns (index starts from 0)
    #     selected_columns = df.iloc[:, [3, 4, 6]]  
    #     # Drop rows where any of the selected columns have NaN
    #     selected_columns = selected_columns.dropna(how='any')
    #     vj_inv_obj = self.env['vjd.inventory']
    #     con_act_group = self.env['construction.activity.group']
    #     # Print the selected rows
    #     for index, row in selected_columns.iterrows():
    #         print(row[0], row[1], row[2])  # Access column values
    #         inv_records = vj_inv_obj.search([('floorDesc', '=', row[0]), ('floorId', '=', int(row[1]))]) 
    #         group = con_act_group.search([('name', '=', row[2])])
    #         if group:
    #             inv_records.write({'activity_group_id': group.id})
    #         _logger.info("---selected_columns-----. (%s,%s,%s)", row[0], int(row[1]), row[2])

    #     return

