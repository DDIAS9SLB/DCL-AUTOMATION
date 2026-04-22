import sys
import os

# Add src to path
project_root = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.path.append(os.path.join(project_root, 'src'))

from core.extractor import NFExtractor
from core.excel_processor import ExcelProcessor
from core.signature_manager import SignatureManager
import re

def run_verified_35077():
    print("--- EXECUTANDO AUTOMAÇÃO PARA NF 35077 ---")
    
    pdf_path = os.path.join(project_root, "35077.pdf")
    template_path = os.path.join(project_root, "DONT_MOVE", "MASTER_TEMPLATE.xlsx")
    
    # 1. Extraction
    extractor = NFExtractor(pdf_path)
    nf = extractor.get_nf_number()
    po = extractor.get_po_number()
    items = extractor.get_items()
    
    print(f"NF: {nf}, PO: {po}, Itens encontrados: {len(items)}")
    
    # Simulate GUI edits (adding the 'Item' prefix that the user's extractor might have)
    for i, it in enumerate(items):
        it['description'] = f"Item {i*10+20:04d} {it.get('description', '')}"
        it['total_value'] = it.get('unit_price', '0')
        it['local_content'] = '80%' # Simulated
    
    # 2. Filename Cleanup logic (Phase 11.6 - Max Hardened)
    desc = str(items[0]['description']).strip()
    # Recursively remove "Item" or numbers at the start
    desc_clean = re.sub(r'^(?i:\s*item\s*|\s*\d+[\s-]*)*', '', desc).strip()
    product_name = desc_clean[:30].replace("/", "-").strip()
    
    # Use absolute paths for everything to avoid COM errors
    output_xlsx = os.path.abspath(f"FINAL_DCL_{nf}_{product_name}.xlsx")
    
    print(f"Gerando arquivo: {output_xlsx}")
    
    # 3. Excel Processing
    processor = ExcelProcessor(template_path)
    processor.fill_data({'nf_number': nf, 'po_number': po}, items)
    processor.save(output_xlsx)
    
    # 4. PDF Conversion
    sm = SignatureManager()
    output_pdf = output_xlsx.replace('.xlsx', '_assinado.pdf')
    if sm.export_to_pdf(output_xlsx, output_pdf):
        print(f"SUCCESS: PDF gerado em {output_pdf}")
    else:
        print("FAIL: Erro na geração do PDF.")

    print("\n--- PROCESSO CONCLUÍDO ---")

if __name__ == "__main__":
    run_verified_35077()
