import sys
import os
import shutil

# Add src to path
project_root = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
src_path = os.path.join(project_root, 'src')
sys.path.append(src_path)

from core.excel_processor import ExcelProcessor
import openpyxl

def test_battery():
    print("--- INICIANDO BATERIA DE TESTES DE ROBUSTEZ ---")
    
    master_path = os.path.join(project_root, "DONT_MOVE", "MASTER_TEMPLATE.xlsx")
    if not os.path.exists(master_path):
        print("FAIL: Master Template não encontrado!")
        return

    # Scenario 1: Multi-item scaling (12 items)
    print("\n[Teste 1] Escalonamento de 12 Itens...")
    items = []
    for i in range(12):
        items.append({
            'product_code': f'PROD-{i}',
            'description': f'Descricao do item {i}',
            'total_value': '100.00',
            'local_content': '80%'
        })

    header = {'nf_number': 'TEST-12', 'po_number': 'PO-TEST'}
    processor = ExcelProcessor(master_path)
    processor.fill_data(header, items)
    
    out_file = "TEST_BATTERY_12_ITEMS.xlsx"
    processor.save(out_file)
    
    # Validation
    wb = openpyxl.load_workbook(out_file)
    ws = wb.active
    
    # Total Material Row should be 36 + (12-10) = 38
    total_mt_row = 38 
    total_val = ws.cell(row=total_mt_row, column=3).value
    print(f"DEBUG: Valor Total Materiais na linha {total_mt_row}: {total_val}")
    
    # Test column I logic (80% >= 60% so it should be full 100.00)
    item_1_val = ws.cell(row=26, column=9).value
    if item_1_val == 100.0:
        print("SUCCESS: Regra dos 60% funcionando para col I.")
    else:
        print(f"FAIL: Regra dos 60% falhou. Valor: {item_1_val}")

    # Search for Signature
    found_sig = False
    for r in range(40, 100):
        if "Leonardo Brodsky" in str(ws.cell(r, 5).value):
            print(f"SUCCESS: Assinatura encontrada na linha {r}.")
            found_sig = True
            break
    if not found_sig:
        print("FAIL: Assinatura não encontrada.")

    print("\n--- BATERIA CONCLUÍDA ---")

if __name__ == "__main__":
    test_battery()
