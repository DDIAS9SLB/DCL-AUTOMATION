import customtkinter as ctk
from tkinter import filedialog, messagebox
import sys
import os

# Add src to path
sys.path.append(os.path.join(os.path.dirname(__file__), '..'))

from core.extractor import NFExtractor
from core.excel_processor import ExcelProcessor
from core.signature_manager import SignatureManager
import json

class AntigravityApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("DCL AUTOMATICO")
        self.geometry("1000x700")
        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")

        self.extractor = None
        self.extracted_data = {}
        self.items_widgets = [] 
        self.input_pdf_path = "" # Cache for copying later
        
        # Persistence Logic (Cache)
        self.config_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', 'config.json')
        self.output_dir = self.load_config()

        # Main Container
        self.main_frame = ctk.CTkFrame(self)
        self.main_frame.pack(fill="both", expand=True, padx=20, pady=20)

        self.show_screen_1()

    def clear_main_frame(self):
        for widget in self.main_frame.winfo_children():
            widget.destroy()

    def show_screen_1(self):
        self.clear_main_frame()
        
        lbl_title = ctk.CTkLabel(self.main_frame, text="Automação de Extração NF-e", font=("Outfit", 28, "bold"))
        lbl_title.pack(pady=(50, 20))

        lbl_desc = ctk.CTkLabel(self.main_frame, text="Selecione o PDF da Nota Fiscal para começar", font=("Inter", 16))
        lbl_desc.pack(pady=10)

        btn_select = ctk.CTkButton(self.main_frame, text="Anexar PDF", command=self.select_file, height=50, width=200, font=("Inter", 16, "bold"))
        btn_select.pack(pady=20)

        self.btn_dir = ctk.CTkButton(self.main_frame, text=f"Local de Downloads: {self.output_dir}", 
                                     command=self.select_output_dir, fg_color="transparent", border_width=1)
        self.btn_dir.pack(pady=10)

        btn_open_dir = ctk.CTkButton(self.main_frame, text="📁 Abrir Downloads", 
                                     command=self.open_output_dir, fg_color="#34495e", hover_color="#2c3e50")
        btn_open_dir.pack(pady=5)

        # Decorative footer
        footer_text = "Planned and Developed by Davi Dias\nProduction Chemistry | SLB"
        lbl_footer = ctk.CTkLabel(self.main_frame, text=footer_text, font=("Inter", 12), text_color="gray", justify="center")
        lbl_footer.pack(side="bottom", pady=20)

    def select_output_dir(self):
        folder = filedialog.askdirectory()
        if folder:
            self.output_dir = folder
            self.btn_dir.configure(text=f"Local de Downloads: {self.output_dir}")
            self.save_config()

    def load_config(self):
        default_dir = os.path.join(os.path.expanduser("~"), "Downloads")
        try:
            if os.path.exists(self.config_path):
                with open(self.config_path, 'r') as f:
                    data = json.load(f)
                    return data.get('output_dir', default_dir)
        except: pass
        return default_dir

    def save_config(self):
        try:
            with open(self.config_path, 'w') as f:
                json.dump({'output_dir': self.output_dir}, f)
        except: pass

    def open_output_dir(self):
        path = os.path.abspath(self.output_dir)
        if not os.path.exists(path):
            os.makedirs(path)
        os.startfile(path)

    def select_file(self):
        file_path = filedialog.askopenfilename(filetypes=[("PDF Files", "*.pdf")])
        if file_path:
            self.input_pdf_path = file_path
            self.process_pdf(file_path)

    def process_pdf(self, file_path):
        try:
            self.extractor = NFExtractor(file_path)
            items = self.extractor.get_items()
            total_note_val = self.extractor.get_total_note_value()

            # Apply Phase 3 Logic
            if len(items) == 1:
                # Use product code as description
                items[0]['description'] = items[0].get('product_code', items[0]['description'])
                # Use Total Note Value
                items[0]['total_value'] = total_note_val
            else:
                # Use Item Total Value as value for multi-items
                for it in items:
                    it['total_value'] = it.get('total_value', it['total_value'])

            self.extracted_data = {
                'nf_number': self.extractor.get_nf_number(),
                'po_number': self.extractor.get_po_number(),
                'items': items
            }
            self.show_screen_2()
        except Exception as e:
            messagebox.showerror("Erro", f"Falha ao processar PDF: {e}")
            import traceback
            traceback.print_exc()

    def show_screen_2(self):
        self.clear_main_frame()

        # Header Info
        header_frame = ctk.CTkFrame(self.main_frame, fg_color="transparent")
        header_frame.pack(fill="x", pady=20)

        ctk.CTkLabel(header_frame, text=f"NF: {self.extracted_data['nf_number']}", font=("Inter", 18, "bold")).pack(side="left", padx=20)
        ctk.CTkLabel(header_frame, text=f"PO: {self.extracted_data['po_number']}", font=("Inter", 18, "bold")).pack(side="left", padx=20)

        # Items Table Header
        table_container = ctk.CTkFrame(self.main_frame)
        table_container.pack(fill="both", expand=True, padx=10, pady=10)

        header_row = ctk.CTkFrame(table_container, fg_color="#2b2b2b", height=40)
        header_row.pack(fill="x")
        
        ctk.CTkLabel(header_row, text="Descrição", width=400, anchor="w").pack(side="left", padx=10)
        ctk.CTkLabel(header_row, text="Valor total", width=120).pack(side="left", padx=10)
        ctk.CTkLabel(header_row, text="ICMS (%)", width=80).pack(side="left", padx=10)
        ctk.CTkLabel(header_row, text="Conteúdo Local (%)", width=150).pack(side="left", padx=10)

        # Scrollable area for items
        self.scroll_frame = ctk.CTkScrollableFrame(table_container)
        self.scroll_frame.pack(fill="both", expand=True)

        self.items_widgets = []
        for i, item in enumerate(self.extracted_data['items']):
            row = ctk.CTkFrame(self.scroll_frame, fg_color="transparent")
            row.pack(fill="x", pady=5)

            # Editable Description
            entry_desc = ctk.CTkEntry(row, width=400)
            entry_desc.insert(0, item['description'])
            entry_desc.pack(side="left", padx=10)
            
            entry_val = ctk.CTkEntry(row, width=120)
            entry_val.insert(0, item['total_value'])
            entry_val.pack(side="left", padx=10)
            
            entry_icms = ctk.CTkEntry(row, width=80)
            entry_icms.insert(0, item['icms_rate'])
            entry_icms.pack(side="left", padx=10)
            
            # Default Local Content Logic
            icms_val = item['icms_rate'].replace(',', '.')
            default_lc = "100"
            try:
                if float(icms_val) == 4.0:
                    default_lc = "0"
                elif float(icms_val) == 12.0:
                    default_lc = "100"
            except: pass

            entry_lc = ctk.CTkEntry(row, placeholder_text="100", width=100)
            entry_lc.insert(0, default_lc)
            entry_lc.pack(side="left", padx=10)
            
            self.items_widgets.append({
                'desc': entry_desc,
                'val': entry_val,
                'icms': entry_icms,
                'lc': entry_lc
            })

        # Actions
        btn_frame = ctk.CTkFrame(self.main_frame, fg_color="transparent")
        btn_frame.pack(fill="x", pady=20)

        btn_restart = ctk.CTkButton(btn_frame, text="Anexar Novamente", command=self.show_screen_1, fg_color="gray", hover_color="#555")
        btn_restart.pack(side="left", padx=20)

        btn_sign = ctk.CTkButton(btn_frame, text="Assinar e Baixar", command=self.confirm_and_save, fg_color="#2ecc71", hover_color="#27ae60", font=("Inter", 16, "bold"))
        btn_sign.pack(side="right", padx=20)

    def confirm_and_save(self):
        if messagebox.askyesno("Confirmar", "As informações foram extraídas corretamente, prosseguir?"):
            self.finalize_automation()

    def finalize_automation(self):
        try:
            # Update data from entries
            for i, widgets in enumerate(self.items_widgets):
                self.extracted_data['items'][i]['description'] = widgets['desc'].get()
                self.extracted_data['items'][i]['total_value'] = widgets['val'].get()
                self.extracted_data['items'][i]['icms_rate'] = widgets['icms'].get()
                self.extracted_data['items'][i]['local_content'] = widgets['lc'].get()

            # NEW: Absolute Path Resolution (Phase 11)
            project_root = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
            template_name = os.path.join(project_root, "DONT_MOVE", "MASTER_TEMPLATE.xlsx")
            
            if not os.path.exists(template_name):
                # Fallback: find any DCL*.xlsx and create MASTER_TEMPLATE if missing
                template_dir = os.path.join(project_root, "DONT_MOVE")
                if os.path.exists(template_dir):
                    files = [f for f in os.listdir(template_dir) if f.startswith('DCL') and f.endswith('.xlsx')]
                    if files:
                        import shutil
                        shutil.copy(os.path.join(template_dir, files[0]), template_name)
                    else:
                        messagebox.showerror("Erro", f"Template não encontrado em: {template_name}")
                        return
                else:
                    messagebox.showerror("Erro", f"Pasta DONT_MOVE não encontrada em: {project_root}")
                    return

            output_dir = os.path.abspath(self.output_dir)
            # CREATE NF SUBFOLDER (User Request Phase 12.5)
            nf_number = self.extracted_data['nf_number']
            nf_save_dir = os.path.join(output_dir, nf_number)
            if not os.path.exists(nf_save_dir):
                os.makedirs(nf_save_dir)

            # COPY ORIGINAL NF (User Request Phase 13.5)
            import shutil
            try:
                shutil.copy(self.input_pdf_path, os.path.join(nf_save_dir, f"{nf_number}.pdf"))
            except: pass

            # CLEAN FILENAME (Phase 11.6 - Max Hardened)
            import re
            desc = str(self.extracted_data['items'][0]['description']).strip()
            # Recursively remove "Item" or numbers at the start
            desc_clean = re.sub(r'^(?i:\s*item\s*|\s*\d+[\s-]*)*', '', desc).strip()
            product_name = desc_clean[:30].replace("/", "-").strip()
            
            output_xlsx = os.path.join(nf_save_dir, f"DCL_{nf_number}_{product_name}.xlsx")
            
            processor = ExcelProcessor(template_name)
            processor.fill_data(self.extracted_data, self.extracted_data['items'])
            processor.save(output_xlsx)

            # Export to PDF and Sign
            output_pdf = output_xlsx.replace('.xlsx', '_assinado.pdf')
            sm = SignatureManager()
            if sm.export_to_pdf(output_xlsx, output_pdf):
                messagebox.showinfo("Sucesso", f"Documento processado com sucesso!\nSalvo em: {output_pdf}")
            else:
                messagebox.showwarning("Sucesso Parcial", f"Excel salvo como {output_xlsx}, mas a geração do PDF falhou.")
            
            self.show_screen_1()
        except Exception as e:
            messagebox.showerror("Erro", f"Falha ao salvar documentos: {e}")

if __name__ == "__main__":
    app = AntigravityApp()
    app.mainloop()
