import pypdf
import re
import os

class NFExtractor:
    def __init__(self, pdf_path):
        self.pdf_path = pdf_path
        self.text = ""
        self._load_pdf()

    def _load_pdf(self):
        if not os.path.exists(self.pdf_path):
            raise FileNotFoundError(f"Arquivo não encontrado: {self.pdf_path}")
        
        with open(self.pdf_path, 'rb') as f:
            reader = pypdf.PdfReader(f)
            for page in reader.pages:
                self.text += page.extract_text()

    def get_nf_number(self):
        # Look for 000035784 or similar 9-digit patterns often found in DANFE headers
        match = re.search(r'(\d{9})', self.text)
        if match:
            return match.group(1).lstrip('0')
            
        # Pattern 1: Nº 000.035.784
        match = re.search(r'N[º\.]\s*([\d\.]+)[\s\n]', self.text)
        if match:
            return match.group(1).replace('.', '').lstrip('0')
        
        return "N/A"

    def get_po_number(self):
        # Search for PO or Pedido followed by 10 digits
        match = re.search(r'(?:PO|Pedido)\s+(\d{10})', self.text, re.IGNORECASE)
        if match:
            return match.group(1)
        return "N/A"

    def get_total_note_value(self):
        # Look for "VLR TOTAL NOTA 351.670,56" or similar
        match = re.search(r'(?:VLR TOTAL NOTA|VALOR TOTAL DA NOTA)\s*([\d\.,]+)', self.text, re.IGNORECASE)
        if match:
            return match.group(1).strip()
        return "0,00"

    def get_items(self):
        items = []
        
        # Pattern A: "Item XXXX Description ... Qty Price Total BC_ICMS CFOP ICMS_Rate"
        # 29011000Item 0020 Tolueno / Toluou P.A. UN 1,0000 138,54 138,54 138,546102000 12,00
        pattern_a = re.compile(r'Item\s+(\d{4})\s+(.*?)\s+UN\s+[\d,.]+\s+([\d,.]+)\s+([\d,.]+)\s+[\d,.]+\d{7}\s+([\d,.]+)')
        
        # Pattern B: [ProductCode] [Description] [UN] [Qty] [Price] [Total] [BC ICMS] [CFOP] [ICMS_Rate]
        # NAPH22002A.53R NAPH22002A L 9596,2540 34,41 330.207,10 330207,106102000 12,00
        pattern_b = re.compile(r'^([A-Z0-9\.-]{4,})\s+(.*?)\s+[A-Z]{1,2}\s+[\d,.]+\s+([\d,.]+)\s+([\d,.]+)\s+[\d,.]+\d{7}\s+([\d,.]+)', re.MULTILINE)

        # Try Pattern A
        matches = pattern_a.finditer(self.text)
        for match in matches:
            items.append({
                'id': match.group(1),
                'product_code': match.group(1), # Not applicable for Pattern A usually
                'description': f"Item {match.group(1)} {match.group(2).strip()}",
                'unit_price': match.group(3).strip(),
                'total_value': match.group(4).strip(),
                'icms_rate': match.group(5).strip(),
                'local_content': ""
            })

        if not items:
            # Try Pattern B
            matches = pattern_b.finditer(self.text)
            for match in matches:
                items.append({
                    'id': match.group(1),
                    'product_code': match.group(1),
                    'description': f"{match.group(1)} {match.group(2).strip()}",
                    'unit_price': match.group(3).strip(),
                    'total_value': match.group(4).strip(),
                    'icms_rate': match.group(5).strip(),
                    'local_content': ""
                })

        return items

if __name__ == "__main__":
    import sys
    path = sys.argv[1] if len(sys.argv) > 1 else "35784.pdf"
    ext = NFExtractor(path)
    print(f"NF: {ext.get_nf_number()}")
    print(f"PO: {ext.get_po_number()}")
    print("Items:")
    for it in ext.get_items():
        print(it)
