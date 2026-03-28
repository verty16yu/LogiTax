import customtkinter as ctk
from tkinter import ttk, messagebox
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import openpyxl
from datetime import datetime
from PIL import Image
import os
import sys

# --- FONCTION POUR LE MODE EXE ---
def resource_path(relative_path):
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

class LogiTaxSignature(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("LogiTax v3.2 - RTIndustrie Service")
        self.geometry("1450x950")
        ctk.set_appearance_mode("dark")
        
        self.color_logi = "#3498db" 
        self.color_tax = "#1fcf8d"   
        self.data_history = []

        # Chargement Logo avec resource_path
        self.path_png = resource_path("logo.png")
        try:
            self.logo_img = ctk.CTkImage(light_image=Image.open(self.path_png), size=(45, 45)) if os.path.exists(self.path_png) else None
        except: self.logo_img = None

        self.setup_ui()

    def setup_ui(self):
        # Header
        header = ctk.CTkFrame(self, fg_color="#1a1a1a", height=100)
        header.pack(fill="x", padx=10, pady=5)
        
        if self.logo_img:
            ctk.CTkLabel(header, image=self.logo_img, text="").pack(side="left", padx=20)

        ctk.CTkLabel(header, text="Logi", font=("Impact", 42), text_color=self.color_logi).pack(side="left")
        ctk.CTkLabel(header, text="Tax", font=("Impact", 42), text_color=self.color_tax).pack(side="left")
        
        # --- VOTRE SIGNATURE EXCLUSIVE ---
        signature_frame = ctk.CTkFrame(header, fg_color="transparent")
        signature_frame.pack(side="right", padx=20)
        ctk.CTkLabel(signature_frame, text="PROPRIÉTÉ EXCLUSIVE", font=("Arial", 10, "bold"), text_color="gray").pack()
        ctk.CTkLabel(signature_frame, text="© 2026 RTIndustrie Service - Kireche", font=("Arial", 12, "italic"), text_color=self.color_tax).pack()

        # Le reste de l'interface (Saisie, Tableau, Graphes)
        self.main_container = ctk.CTkFrame(self, fg_color="transparent")
        self.main_container.pack(fill="both", expand=True)

        # Panneau Gauche
        self.left_panel = ctk.CTkFrame(self.main_container, width=350, border_width=1, border_color=self.color_logi)
        self.left_panel.pack(side="left", fill="y", padx=15, pady=15)

        self.regime_var = ctk.StringVar(value="REEL")
        ctk.CTkSegmentedButton(self.left_panel, values=["REEL", "IFU"], variable=self.regime_var).pack(pady=20, padx=20, fill="x")

        self.ent_desc = ctk.CTkEntry(self.left_panel, placeholder_text="Produit (ex: Brecoflex AT5)", height=35)
        self.ent_desc.pack(pady=10, padx=20, fill="x")
        self.ent_qte = ctk.CTkEntry(self.left_panel, placeholder_text="Quantité", width=100)
        self.ent_qte.pack(pady=5); self.ent_qte.insert(0, "1")
        self.ent_achat = ctk.CTkEntry(self.left_panel, placeholder_text="Prix Achat Unitaire HT", height=35)
        self.ent_achat.pack(pady=10, padx=20, fill="x")
        self.ent_vente = ctk.CTkEntry(self.left_panel, placeholder_text="Prix Vente Unitaire TTC", height=35)
        self.ent_vente.pack(pady=10, padx=20, fill="x")

        ctk.CTkButton(self.left_panel, text="VALIDER", fg_color=self.color_tax, text_color="black", 
                      font=("Arial", 14, "bold"), command=self.ajouter_ligne).pack(pady=20, padx=20, fill="x")

        # Centre
        self.mid_panel = ctk.CTkFrame(self.main_container)
        self.mid_panel.pack(side="left", fill="both", expand=True, padx=10, pady=15)
        self.setup_table()

    def setup_table(self):
        cols = ("Produit", "Qte", "Marge HT", "Marge %", "Impôts", "Net Final")
        self.tree = ttk.Treeview(self.mid_panel, columns=cols, show="headings")
        for col in cols:
            self.tree.heading(col, text=col)
            self.tree.column(col, anchor="center", width=100)
        self.tree.pack(fill="both", expand=True, padx=10, pady=10)
        ctk.CTkButton(self.mid_panel, text="EXPORTER VERS EXCEL", fg_color="#217346", command=self.export_excel).pack(pady=10)

    def ajouter_ligne(self):
        try:
            qte = int(self.ent_qte.get())
            achat_u = float(self.ent_achat.get().replace(" ", "").replace(",", "."))
            vente_u = float(self.ent_vente.get().replace(" ", "").replace(",", "."))
            regime = self.regime_var.get()

            # Calculs
            if regime == "REEL":
                v_ht = (vente_u * qte) / 1.19
                tva = max(0, ((vente_u * qte) - v_ht) - (achat_u * qte * 0.19))
                tap = v_ht * 0.01
                marge = v_ht - (achat_u * qte)
                ibs = max(0, (marge - tap) * 0.26)
                impot = tva + tap + ibs
                net = marge - tap - ibs
            else:
                impot = (vente_u * qte) * 0.05
                marge = (vente_u * qte) - (achat_u * qte * 1.19)
                net = marge - impot

            m_perc = (net / (achat_u * qte)) * 100 if achat_u > 0 else 0
            self.tree.insert("", "end", values=(self.ent_desc.get(), qte, f"{marge:,.2f}", f"{m_perc:.1f}%", f"{impot:,.2f}", f"{net:,.2f}"))
            self.data_history.append({"qte": qte, "achat": achat_u*qte, "impot": impot, "net": net})
            
        except: messagebox.showerror("Erreur", "Vérifiez vos chiffres.")

    def export_excel(self):
        wb = openpyxl.Workbook(); ws = wb.active
        ws.append(["LogiTax - RTIndustrie Service Bilan"])
        ws.append(["Article", "Qte", "Net Final"])
        for i in self.data_history: ws.append(["Produit", i["qte"], i["net"]])
        wb.save(f"LogiTax_RTI_{datetime.now().strftime('%d%m')}.xlsx")
        messagebox.showinfo("LogiTax", "Bilan Excel Exporté !")

if __name__ == "__main__":
    app = LogiTaxSignature(); app.mainloop()