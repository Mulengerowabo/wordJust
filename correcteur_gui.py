import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx2pdf import convert
import os
import re
import webbrowser

# ===== LOGIQUE DE TRAITEMENT PROFESSIONNEL =====

def corriger_document_word(fichier_entree, police, taille_base, interligne, 
                        justif_texte, justif_titres, ecraser_original):
    
    doc = Document(fichier_entree)
    
    # Mapping des alignements
    align_map = {
        "Justifié": WD_ALIGN_PARAGRAPH.JUSTIFY,
        "Gauche": WD_ALIGN_PARAGRAPH.LEFT,
        "Centre": WD_ALIGN_PARAGRAPH.CENTER,
        "Droite": WD_ALIGN_PARAGRAPH.RIGHT
    }

    # Configuration des marges standards (2.5cm)
    for section in doc.sections:
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)

    for para in doc.paragraphs:
        if not para.text.strip():
            continue

        # 1. Nettoyage Typographique (Espaces insécables avant :;!?)
        text_clean = para.text
        for char in [":", ";", "!", "?"]:
            text_clean = re.sub(r'\s+[' + char + ']', '\u00A0' + char, text_clean)
        para.text = re.sub(r' +', ' ', text_clean)

        # 2. Détection de structure (Titre vs Corps)
        # Un paragraphe est considéré comme titre s'il est court ET (en gras OU en majuscules)
        est_gras = any(run.bold for run in para.runs)
        est_majuscule = para.text.isupper()
        is_titre = (est_gras or est_majuscule) and len(para.text) < 100

        fmt = para.paragraph_format

        if is_titre:
            para.alignment = align_map.get(justif_titres, WD_ALIGN_PARAGRAPH.LEFT)
            fmt.space_before = Pt(18)
            fmt.space_after = Pt(12)
            fmt.keep_with_next = True
            taille_run = taille_base + 4
        else:
            para.alignment = align_map.get(justif_texte, WD_ALIGN_PARAGRAPH.JUSTIFY)
            fmt.line_spacing = interligne
            fmt.space_before = Pt(0)
            fmt.space_after = Pt(8)
            # Ajout d'un alinéa de 1.25cm si justifié
            fmt.first_line_indent = Cm(1.25) if para.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY else Cm(0)
            taille_run = taille_base

        # 3. Application Police et Taille
        for run in para.runs:
            run.font.name = police
            run.font.size = Pt(taille_run)

    # Sauvegarde
    if ecraser_original:
        chemin_final = fichier_entree
    else:
        dossier = os.path.dirname(fichier_entree)
        nom = os.path.splitext(os.path.basename(fichier_entree))[0]
        chemin_final = os.path.join(dossier, f"{nom}_PRO_CORRIGE.docx")

    doc.save(chemin_final)
    return chemin_final

# ===== INTERFACE GRAPHIQUE AMÉLIORÉE =====

class AppCorrecteur:
    def __init__(self, root):
        self.root = root
        self.root.title("Correcteur Word Professionnel v2.0")
        self.root.geometry("750x650")
        self.root.configure(bg="#F0F2F5")
        
        self.setup_ui()

    def setup_ui(self):
        # Frame Principal
        main_frame = tk.Frame(self.root, padx=20, pady=20, bg="#F0F2F5")
        main_frame.pack(expand=True, fill="both")

        # --- SECTION FICHIER ---
        lbl_file = tk.Label(main_frame, text="Document Source", font=("Arial", 10, "bold"), bg="#F0F2F5")
        lbl_file.pack(anchor="w")
        
        f_frame = tk.Frame(main_frame, bg="#F0F2F5")
        f_frame.pack(fill="x", pady=5)
        self.entry_path = tk.Entry(f_frame, font=("Arial", 10))
        self.entry_path.pack(side="left", fill="x", expand=True, padx=(0, 10))
        tk.Button(f_frame, text="Parcourir", command=self.select_file, bg="#E1E4E8").pack(side="right")

        # --- SECTION RÉGLAGES (GRID) ---
        settings_frame = tk.LabelFrame(main_frame, text=" Paramètres de Style ", padx=15, pady=15, bg="#F0F2F5")
        settings_frame.pack(fill="x", pady=20)

        # Police
        tk.Label(settings_frame, text="Police :", bg="#F0F2F5").grid(row=0, column=0, sticky="w")
        self.cb_police = ttk.Combobox(settings_frame, values=["Times New Roman", "Arial", "Calibri", "Garamond"], state="readonly")
        self.cb_police.set("Times New Roman")
        self.cb_police.grid(row=0, column=1, pady=5, padx=10)

        # Taille
        tk.Label(settings_frame, text="Taille Corps :", bg="#F0F2F5").grid(row=0, column=2, sticky="w")
        self.sp_taille = tk.Spinbox(settings_frame, from_=8, to=16, width=5)
        self.sp_taille.delete(0, "end"); self.sp_taille.insert(0, "12")
        self.sp_taille.grid(row=0, column=3, pady=5, padx=10)

        # Justification Texte
        tk.Label(settings_frame, text="Justif. Texte :", bg="#F0F2F5").grid(row=1, column=0, sticky="w")
        self.cb_justif_txt = ttk.Combobox(settings_frame, values=["Justifié", "Gauche", "Centre"], state="readonly")
        self.cb_justif_txt.set("Justifié")
        self.cb_justif_txt.grid(row=1, column=1, pady=5, padx=10)

        # Justification Titres
        tk.Label(settings_frame, text="Justif. Titres :", bg="#F0F2F5").grid(row=1, column=2, sticky="w")
        self.cb_justif_titre = ttk.Combobox(settings_frame, values=["Gauche", "Centre", "Justifié"], state="readonly")
        self.cb_justif_titre.set("Gauche")
        self.cb_justif_titre.grid(row=1, column=3, pady=5, padx=10)

        # Option Ecraser
        self.var_ecraser = tk.BooleanVar(value=False)
        tk.Checkbutton(main_frame, text="Modifier le fichier original directement (Écraser)", 
                    variable=self.var_ecraser, bg="#F0F2F5", fg="#D32F2F", font=("Arial", 9, "bold")).pack(pady=5)

        # --- ACTIONS ---
        tk.Button(main_frame, text="APPLIQUER LA MISE EN PAGE PROFESSIONNELLE", 
                command=self.execute, bg="#2E86C1", fg="white", font=("Arial", 11, "bold"), pady=10).pack(fill="x", pady=15)

        # --- HISTORIQUE ---
        tk.Label(main_frame, text="Historique des documents traités :", bg="#F0F2F5").pack(anchor="w")
        self.list_hist = tk.Listbox(main_frame, height=8)
        self.list_hist.pack(fill="both", expand=True, pady=5)

        h_btns = tk.Frame(main_frame, bg="#F0F2F5")
        h_btns.pack()
        tk.Button(h_btns, text="Ouvrir", command=self.open_doc).pack(side="left", padx=5)
        tk.Button(h_btns, text="Vers PDF", command=self.to_pdf, bg="#C0392B", fg="white").pack(side="left", padx=5)

    def select_file(self):
        f = filedialog.askopenfilename(filetypes=[("Documents Word", "*.docx")])
        if f:
            self.entry_path.delete(0, tk.END)
            self.entry_path.insert(0, f)

    def execute(self):
        path = self.entry_path.get()
        if not path or not os.path.exists(path):
            messagebox.showerror("Erreur", "Fichier invalide.")
            return
        
        try:
            res = corriger_document_word(
                path, self.cb_police.get(), int(self.sp_taille.get()), 1.5,
                self.cb_justif_txt.get(), self.cb_justif_titre.get(), self.var_ecraser.get()
            )
            messagebox.showinfo("Succès", f"Traitement terminé !\nFichier : {res}")
            if res not in self.list_hist.get(0, tk.END):
                self.list_hist.insert(tk.END, res)
        except Exception as e:
            messagebox.showerror("Erreur", f"Échec du traitement : {e}")

    def open_doc(self):
        sel = self.list_hist.curselection()
        if sel: os.startfile(self.list_hist.get(sel[0]))

    def to_pdf(self):
        sel = self.list_hist.curselection()
        if sel:
            try:
                convert(self.list_hist.get(sel[0]))
                messagebox.showinfo("PDF", "Conversion terminée.")
            except Exception as e:
                messagebox.showerror("Erreur", f"La conversion PDF requiert Word installé : {e}")

if __name__ == "__main__":
    root = tk.Tk()
    app = AppCorrecteur(root)
    root.mainloop()