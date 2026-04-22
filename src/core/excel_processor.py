import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
import copy
import os
import re

class ExcelProcessor:
    def __init__(self, template_path):
        # Enforce absolute path
        self.template_path = os.path.abspath(template_path)
        self.wb = None
        self.ws = None

    def _load_template(self):
        if not os.path.exists(self.template_path):
            raise FileNotFoundError(f"Template não encontrado: {self.template_path}")
        self.wb = openpyxl.load_workbook(self.template_path)
        self.ws = self.wb.active

    def _copy_style(self, source_cell, target_cell):
        """Deep copy style components from one cell to another."""
        if source_cell.has_style:
            target_cell.font = copy.copy(source_cell.font)
            target_cell.border = copy.copy(source_cell.border)
            target_cell.fill = copy.copy(source_cell.fill)
            target_cell.number_format = copy.copy(source_cell.number_format)
            target_cell.protection = copy.copy(source_cell.protection)
            target_cell.alignment = copy.copy(source_cell.alignment)

    def fill_data(self, header_data, items_list):
        """
        Populate the MASTER_TEMPLATE with data while preserving user's manual styles.
        """
        if not self.ws:
            self._load_template()

        # 1. Page Setup Stability
        try:
            if hasattr(self.ws.sheet_properties, 'pageSetUpPr'):
                self.ws.sheet_properties.pageSetUpPr.fitToPage = True
            self.ws.page_setup.fitToHeight = 1
            self.ws.page_setup.fitToWidth = 1
        except: pass

        # 2. Fill Headers (B16, B17)
        self.ws['B16'].value = header_data.get('nf_number', '')
        self.ws['B17'].value = header_data.get('po_number', '')

        # 3. Handle Items (Rows starting at 26)
        start_row = 26
        pre_allocated_rows = 10 
        num_items = len(items_list)
        
        rows_to_insert = 0
        if num_items > pre_allocated_rows:
            rows_to_insert = num_items - pre_allocated_rows
            self.ws.insert_rows(start_row + pre_allocated_rows, amount=rows_to_insert)
            
        last_item_row = start_row + num_items - 1
        
        calculated_total_val = 0
        calculated_local_val = 0

        for i, item in enumerate(items_list):
            curr_row = start_row + i
            
            # A. Data Extraction & Parsing (Phase 12 - Hardened)
            p_code = str(item.get('product_code', '')).strip()
            p_desc = str(item.get('description', '')).strip()
            
            raw_val = str(item.get('total_value', item.get('value', '0'))).strip()
            if ',' in raw_val and ('.' not in raw_val or raw_val.rfind(',') > raw_val.rfind('.')):
                val_float = float(raw_val.replace('.', '').replace(',', '.'))
            else:
                val_float = float(raw_val.replace(',', ''))
            
            lc_raw = str(item.get('local_content', '100')).strip('%')
            try:
                lc_percent = float(lc_raw) / 100.0
            except: lc_percent = 1.0

            # B. 60% Business Rule
            if lc_percent >= 0.60:
                applicable_val = val_float
            else:
                applicable_val = val_float * lc_percent

            # C. Fill Cells (Phase 12 - Smart Joiner)
            cell_a = self.ws.cell(row=curr_row, column=1)
            
            # Remove redundant code from description if it already starts with it
            # e.g. code="0020" and desc="Item 0020 Tolueno" -> desc="Item 0020 Tolueno"
            # But avoid joining if it creates triple redundancy
            if p_code and p_desc:
                # Normalizing code for check
                clean_code = p_code.lstrip('0')
                if clean_code and clean_code in p_desc:
                    # Description already looks complete (contains the code)
                    cell_a.value = p_desc
                else:
                    cell_a.value = f"{p_code}\n{p_desc}"
            else:
                cell_a.value = p_desc or p_code
            
            self.ws.cell(row=curr_row, column=3).value = val_float
            
            cell_e = self.ws.cell(row=curr_row, column=5)
            cell_e.value = lc_percent
            cell_e.number_format = '0%'
            
            self.ws.cell(row=curr_row, column=9).value = applicable_val
            
            calculated_total_val += val_float
            calculated_local_val += applicable_val

            # D. Style Replication for New Rows
            if i >= pre_allocated_rows:
                for col in range(1, 11):
                    source = self.ws.cell(row=start_row + pre_allocated_rows - 1, column=col)
                    target = self.ws.cell(row=curr_row, column=col)
                    self._copy_style(source, target)
                    if col == 1: target.alignment = Alignment(wrapText=True, vertical='center')

        # 4. Updating Formula Ranges
        total_mt_row = 36 + rows_to_insert
        self.ws.cell(row=total_mt_row, column=3).value = f"=SUM(C26:C{last_item_row})"
        self.ws.cell(row=total_mt_row, column=9).value = f"=SUM(I26:I{last_item_row})"

        # 5. Intelligent Label Search (Phase 12 - Robust)
        for row in self.ws.iter_rows(min_row=total_mt_row):
            for cell in row:
                v = str(cell.value).upper() if cell.value else ""
                if "TOTAL DA NOTA FISCAL" in v:
                    self.ws.cell(row=cell.row, column=3).value = calculated_total_val
                if "TOTAL DE CONTEÚDO LOCAL" in v:
                    self.ws.cell(row=cell.row, column=9).value = calculated_local_val

        # 6. Intelligent Signature Search
        found_sig = False
        for row_idx in range(total_mt_row, 100):
            for col_idx in range(1, 11):
                val = str(self.ws.cell(row=row_idx, column=col_idx).value).upper()
                if "(ASSINATURA FORNECEDOR)" in val or "ASSINATURA DO FORNECEDOR" in val:
                    name_row = row_idx - 1
                    try:
                        self.ws.merge_cells(start_row=name_row, start_column=5, end_row=name_row, end_column=10)
                    except: pass
                    sig_name_cell = self.ws.cell(row=name_row, column=5)
                    sig_name_cell.value = "Leonardo Brodsky"
                    sig_name_cell.font = Font(name='Segoe Script', size=16, italic=True, color='000000')
                    sig_name_cell.alignment = Alignment(horizontal='center', vertical='bottom')
                    found_sig = True
                    break
            if found_sig: break

        # 7. Final SLB-Private Classification (Lower Margin)
        # We ensure it's at the very end of the document
        last_doc_row = self.ws.max_row + 10
        try:
            self.ws.merge_cells(start_row=last_doc_row, start_column=1, end_row=last_doc_row, end_column=10)
        except: pass
        slb_cell = self.ws.cell(row=last_doc_row, column=1)
        slb_cell.value = "SLB-Private"
        slb_cell.font = Font(size=9, italic=True, color='606060')
        slb_cell.alignment = Alignment(horizontal='center')

    def save(self, output_path):
        abs_output = os.path.abspath(output_path)
        self.wb.save(abs_output)
        return abs_output
