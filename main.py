import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import re
import os
import threading
from openpyxl import load_workbook
from openpyxl.styles import Font
from rapidfuzz import fuzz

class SiVadexApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Si-Vadex: Sistem Validasi Duplikat Excel")
        self.root.geometry("1200x600")
        
        self.file_path = None
        self.df = None
        self.rows_to_color = set() 
        self.rows_to_uncolor = set() 
        self.current_tree = None
        
        self.fuzzy_name_results = []
        self.fuzzy_loc_results = []
        self.owner_dup_results = []
        
        # ----------- UI Layout Utama (Top Bar) -----------
        self.frame_top = tk.Frame(root, padx=10, pady=10)
        self.frame_top.pack(fill="x")

        self.frame_left_header = tk.Frame(self.frame_top)
        self.frame_left_header.pack(side="left")

        tk.Button(self.frame_left_header, text="Load Excel", command=self.load_file, bg="#e67e22", fg="white", width=15, font=("Arial", 9, "bold")).pack(side="left")
        
        self.file_name_var = tk.StringVar(value="Tidak ada file yang dipilih")
        self.file_name_entry = tk.Entry(self.frame_left_header, textvariable=self.file_name_var, width=40, state="readonly", fg="#7f8c8d")
        self.file_name_entry.pack(side="left", padx=10)

        tk.Button(self.frame_top, text="Simpan Perubahan", command=self.save_to_original, bg="#2ecc71", fg="white", width=18, font=("Arial", 9, "bold")).pack(side="right")

        # Global status vars
        self.status_search = tk.StringVar(value="Load Excel terlebih dahulu.")
        self.status_name = tk.StringVar(value="Load Excel terlebih dahulu.")
        self.status_loc = tk.StringVar(value="Load Excel terlebih dahulu.")
        self.status_owner = tk.StringVar(value="Load Excel terlebih dahulu.")

        self.notebook = ttk.Notebook(root)
        self.notebook.pack(pady=5, fill="both", expand=True)

        self.context_menu = tk.Menu(self.root, tearoff=0)
        self.context_menu.add_command(label="Copy Selected Row(s)", command=self.copy_selection)

        # ----------- Tab Setup -----------
        self.tab_search = tk.Frame(self.notebook)
        self.notebook.add(self.tab_search, text="Pencarian Utama")
        self.setup_search_tab()

        self.tab_name_fuzzy = tk.Frame(self.notebook)
        self.notebook.add(self.tab_name_fuzzy, text="Duplikat Nama Usaha")
        self.setup_name_fuzzy_tab()

        self.tab_loc = tk.Frame(self.notebook)
        self.notebook.add(self.tab_loc, text="Duplikat Alamat Usaha")
        self.setup_location_tab()

        self.tab_dup = tk.Frame(self.notebook)
        self.notebook.add(self.tab_dup, text="Duplikat Pemilik Usaha")
        self.setup_duplicate_tab()

    def create_treeview(self, parent, cols):
        tree = ttk.Treeview(parent, columns=cols, show="headings", selectmode="extended")
        for col in cols:
            tree.heading(col, text=col.replace("_", " ").upper())
            if col == "baris":
                tree.column(col, width=70, anchor="center")
            elif col == "idsbr":
                tree.column(col, width=100, anchor="center")
            elif col in ["nmdesa", "nmkec"]:
                tree.column(col, width=150, anchor="w")
            else:
                tree.column(col, width=250)
        
        tree.tag_configure('red_text', foreground='red')
        tree.tag_configure('black_text', foreground='black')
        tree.tag_configure('even_row', background='#f9f9f9')
        tree.tag_configure('group_1', background='#F0F0F0')
        tree.tag_configure('group_2', background='#FFFFFF')
        
        tree.bind("<Control-c>", lambda e: self.copy_selection(tree))
        tree.bind("<Button-3>", lambda e: self.show_context_menu(e, tree))
        return tree

    def show_context_menu(self, event, tree):
        self.current_tree = tree 
        self.context_menu.post(event.x_root, event.y_root)

    def copy_selection(self, tree=None):
        target_tree = tree if tree else self.current_tree
        if not target_tree: return
        selected_items = target_tree.selection()
        if not selected_items: return
        copy_data = ["\t".join(map(str, target_tree.item(item, "values"))) for item in selected_items]
        self.root.clipboard_clear()
        self.root.clipboard_append("\n".join(copy_data))
        self.get_active_status_var().set(f"Copied {len(selected_items)} row(s).")

    def get_active_status_var(self):
        tab_index = self.notebook.index(self.notebook.select())
        if tab_index == 0: return self.status_search
        if tab_index == 1: return self.status_name
        if tab_index == 2: return self.status_loc
        if tab_index == 3: return self.status_owner
        return self.status_search

    # ----------- Tab Pencarian Utama -----------
    def setup_search_tab(self):
        tk.Label(self.tab_search, text="Cari Nama atau Alamat Usaha:").pack(pady=(10, 0))
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", self.auto_search)
        tk.Entry(self.tab_search, textvariable=self.search_var, width=60).pack(pady=5)
        self.create_status_bar_ui(self.tab_search, self.status_search)
        cols = ("baris", "idsbr", "nama_usaha", "alamat_usaha", "nmdesa", "nmkec")
        self.tree = self.create_treeview(self.tab_search, cols)
        self.tree.pack(pady=5, fill="both", expand=True)
        self.setup_color_buttons(self.tab_search, lambda: self.tree)

    # ----------- Tab Duplikat Nama Usaha -----------
    def setup_name_fuzzy_tab(self):
        header_container = tk.Frame(self.tab_name_fuzzy)
        header_container.pack(fill='x', padx=10, pady=10)
        frame_top = tk.Frame(header_container)
        frame_top.pack(side='left')
        tk.Label(frame_top, text="Sensitivitas Nama (%):").grid(row=0, column=0, padx=5)
        self.threshold_name_var = tk.DoubleVar(value=90.0)
        tk.Scale(frame_top, from_=50, to=100, variable=self.threshold_name_var, orient="horizontal", length=150).grid(row=0, column=1, padx=5)
        tk.Button(frame_top, text="Cari Nama Mirip", command=lambda: self.start_fuzzy_thread('nama_usaha', self.tree_name_fuzzy, self.threshold_name_var, self.status_name), bg="#3498db", fg="white", width=15).grid(row=0, column=2, padx=10)
        search_sub_frame = tk.Frame(header_container)
        search_sub_frame.pack(side='right')
        tk.Label(search_sub_frame, text="Cari Hasil (Nama Usaha):").pack(side="left", padx=5)
        self.filter_name_var = tk.StringVar()
        self.filter_name_var.trace_add("write", lambda *a: self.apply_filter(self.tree_name_fuzzy, self.fuzzy_name_results, self.filter_name_var.get(), self.status_name, "nama_usaha"))
        tk.Entry(search_sub_frame, textvariable=self.filter_name_var, width=25).pack(side="left", padx=5)
        self.create_status_bar_ui(self.tab_name_fuzzy, self.status_name)
        cols = ("baris", "idsbr", "skor_mirip", "nama_usaha", "alamat_usaha", "nmdesa", "nmkec")
        self.tree_name_fuzzy = self.create_treeview(self.tab_name_fuzzy, cols)
        self.tree_name_fuzzy.heading("skor_mirip", text="MIRIP (%)")
        self.tree_name_fuzzy.column("skor_mirip", width=100, anchor="center")
        self.tree_name_fuzzy.pack(pady=5, fill="both", expand=True)
        self.setup_color_buttons(self.tab_name_fuzzy, lambda: self.tree_name_fuzzy)

    # ----------- Tab Duplikat Alamat -----------
    def setup_location_tab(self):
        header_container = tk.Frame(self.tab_loc)
        header_container.pack(fill='x', padx=10, pady=10)
        frame_top = tk.Frame(header_container)
        frame_top.pack(side='left')
        tk.Label(frame_top, text="Sensitivitas Alamat (%):").grid(row=0, column=0, padx=5)
        self.threshold_loc_var = tk.DoubleVar(value=90.0)
        tk.Scale(frame_top, from_=50, to=100, variable=self.threshold_loc_var, orient="horizontal", length=150).grid(row=0, column=1, padx=5)
        tk.Button(frame_top, text="Cari Alamat Mirip", command=lambda: self.start_fuzzy_thread('alamat_usaha', self.tree_loc, self.threshold_loc_var, self.status_loc), bg="#3498db", fg="white", width=15).grid(row=0, column=2, padx=10)
        search_sub_frame = tk.Frame(header_container)
        search_sub_frame.pack(side='right')
        tk.Label(search_sub_frame, text="Cari Hasil (Alamat Usaha):").pack(side="left", padx=5)
        self.filter_loc_var = tk.StringVar()
        self.filter_loc_var.trace_add("write", lambda *a: self.apply_filter(self.tree_loc, self.fuzzy_loc_results, self.filter_loc_var.get(), self.status_loc, "alamat_usaha"))
        tk.Entry(search_sub_frame, textvariable=self.filter_loc_var, width=25).pack(side="left", padx=5)
        self.create_status_bar_ui(self.tab_loc, self.status_loc)
        cols = ("baris", "idsbr", "skor_mirip", "alamat_usaha", "nama_usaha", "nmdesa", "nmkec")
        self.tree_loc = self.create_treeview(self.tab_loc, cols)
        self.tree_loc.heading("skor_mirip", text="MIRIP (%)")
        self.tree_loc.column("skor_mirip", width=100, anchor="center")
        self.tree_loc.pack(pady=5, fill="both", expand=True)
        self.setup_color_buttons(self.tab_loc, lambda: self.tree_loc)

    # ----------- Tab Duplikat Pemilik -----------
    def setup_duplicate_tab(self):
        header_container = tk.Frame(self.tab_dup)
        header_container.pack(fill='x', padx=10, pady=10)
        frame_top = tk.Frame(header_container)
        frame_top.pack(side='left')
        tk.Button(frame_top, text="Cari Nama Pemilik Duplikat", command=self.find_duplicates, bg="#3498db", fg="white", width=25, font=("Arial", 9, "bold")).grid(row=0, column=0, padx=5)
        search_sub_frame = tk.Frame(header_container)
        search_sub_frame.pack(side='right')
        tk.Label(search_sub_frame, text="Cari Hasil (Pemilik Usaha):").pack(side="left", padx=5)
        self.filter_owner_var = tk.StringVar()
        self.filter_owner_var.trace_add("write", lambda *a: self.apply_filter(self.tree_dup, self.owner_dup_results, self.filter_owner_var.get(), self.status_owner, "pemilik"))
        tk.Entry(search_sub_frame, textvariable=self.filter_owner_var, width=25).pack(side="left", padx=5)
        self.create_status_bar_ui(self.tab_dup, self.status_owner)
        cols = ("baris", "idsbr", "pemilik", "nama_usaha", "alamat_usaha", "nmdesa", "nmkec")
        self.tree_dup = self.create_treeview(self.tab_dup, cols)
        self.tree_dup.heading("pemilik", text="NAMA PEMILIK")
        self.tree_dup.column("pemilik", width=150)
        self.tree_dup.pack(pady=5, fill="both", expand=True)
        self.setup_color_buttons(self.tab_dup, lambda: self.tree_dup)

    def create_status_bar_ui(self, parent, status_var):
        status_bar = tk.Label(parent, textvariable=status_var, bd=1, relief="sunken", anchor="w")
        status_bar.pack(fill="x", padx=10, pady=(0, 5))

    def setup_color_buttons(self, parent, tree_getter):
        button_frame = tk.Frame(parent)
        button_frame.pack(pady=10)
        tk.Button(button_frame, text="Tandai Merah", command=lambda: self.mark_as_red(tree_getter()), bg="#e74c3c", fg="white", width=15).grid(row=0, column=0, padx=5)
        tk.Button(button_frame, text="Batal Merah", command=lambda: self.unmark_red(tree_getter()), bg="#7f8c8d", fg="white", width=15).grid(row=0, column=1, padx=5)

    def similar(self, a, b):
        a_str = str(a).lower().strip()
        b_str = str(b).lower().strip()
        return fuzz.token_set_ratio(a_str, b_str) / 100.0

    def apply_filter(self, tree_widget, results_list, query, status_var, filter_type=None):
        for item in tree_widget.get_children(): tree_widget.delete(item)
        query = query.lower().strip()
        
        if not query:
            display_list = results_list
        else:
            if filter_type == "nama_usaha":
                display_list = [r for r in results_list if query in str(r[3]).lower()]
            elif filter_type == "alamat_usaha":
                display_list = [r for r in results_list if query in str(r[3]).lower()] # r[3] di tab loc adalah alamat
            elif filter_type == "pemilik":
                display_list = [r for r in results_list if query in str(r[2]).lower()] # r[2] di tab dup adalah pemilik
            else:
                display_list = [r for r in results_list if any(query in str(val).lower() for val in r)]
        
        current_bg_tag = 'group_1'
        for item in display_list:
            if item[-1] is True:
                current_bg_tag = 'group_2' if current_bg_tag == 'group_1' else 'group_1'
            
            tag_color = ('red_text',) if item[0] in self.rows_to_color else ('black_text',)
            display_values = item[:-1] 
            tree_widget.insert("", "end", values=display_values, tags=tag_color + (current_bg_tag,))
        
        status_var.set(f"Filter aktif: {len(display_list)} baris." if query else f"Ditemukan {len(display_list)} baris mirip.")

    def start_fuzzy_thread(self, column_to_check, tree_widget, threshold_var, status_var):
        if self.df is None:
            messagebox.showwarning("Peringatan", "Load Excel terlebih dahulu.")
            return
        status_var.set("Sedang memproses... Mohon tunggu.")
        t = threading.Thread(target=self.run_fuzzy_search, args=(column_to_check, tree_widget, threshold_var, status_var))
        t.daemon = True
        t.start()

    def run_fuzzy_search(self, col, tree_widget, threshold_var, status_var):
        self.root.after(0, lambda: [tree_widget.delete(item) for item in tree_widget.get_children()])
        threshold = threshold_var.get() / 100.0
        data_list = self.df[col].tolist()
        indices = (self.df.index + 2).tolist()
        found_matches = []
        processed = set()
        
        for i in range(len(data_list)):
            if i % 15 == 0: status_var.set(f"Proses {i}/{len(data_list)}...")
            if i in processed or not str(data_list[i]).strip(): continue
            
            group = []
            for j in range(i + 1, len(data_list)):
                if not str(data_list[j]).strip() or j in processed: continue
                score = self.similar(data_list[i], data_list[j])
                if score >= threshold:
                    if not group:
                        row_i = self.df.iloc[i]
                        group.append((indices[i], row_i.get('idsbr', ''), "HEAD", row_i['nama_usaha'], row_i['alamat_usaha'], row_i.get('nmdesa', ''), row_i.get('nmkec', ''), True))
                    
                    row_j = self.df.iloc[j]
                    group.append((indices[j], row_j.get('idsbr', ''), f"{score*100:.1f}%", row_j['nama_usaha'], row_j['alamat_usaha'], row_j.get('nmdesa', ''), row_j.get('nmkec', ''), False))
                    processed.add(j)
            
            if group:
                found_matches.extend(group)
                processed.add(i)

        if col == 'nama_usaha': 
            self.fuzzy_name_results = found_matches
        else:
            self.fuzzy_loc_results = [(r[0], r[1], r[2], r[4], r[3], r[5], r[6], r[7]) for r in found_matches]
            found_matches = self.fuzzy_loc_results
            
        self.root.after(0, lambda: self.finalize_fuzzy_ui(found_matches, tree_widget, status_var))

    def finalize_fuzzy_ui(self, found_matches, tree_widget, status_var):
        if not found_matches:
            status_var.set("Selesai. Tidak ada duplikat.")
            messagebox.showinfo("Info", "Tidak ada data mirip.")
            return
            
        current_bg_tag = 'group_1'
        for item in found_matches:
            if item[-1] is True:
                current_bg_tag = 'group_2' if current_bg_tag == 'group_1' else 'group_1'
            
            tag_color = ('red_text',) if item[0] in self.rows_to_color else ('black_text',)
            
            display_vals = list(item[:-1])
            if display_vals[2] == "HEAD": display_vals[2] = "100.0%"
            
            tree_widget.insert("", "end", values=display_vals, tags=tag_color + (current_bg_tag,))
            
        status_var.set(f"Ditemukan {len(found_matches)} baris mirip.")

    def find_duplicates(self):
        if self.df is None:
            messagebox.showwarning("Peringatan", "Load Excel terlebih dahulu.")
            return

        for item in self.tree_dup.get_children(): self.tree_dup.delete(item)
        
        owner_groups = {} 
        owner_has_special = {} 

        for index, row in self.df.iterrows():
            nama_u = str(row['nama_usaha']).strip()
            if not nama_u: continue
            
            match = re.search(r'[<(](.*?)[)>]', nama_u)
            if match:
                owner = match.group(1).strip().lower()
                is_special_row = True
            else:
                owner = nama_u.lower()
                is_special_row = False
                
            data = (index + 2, row.get('idsbr', ''), owner, nama_u, row['alamat_usaha'], row.get('nmdesa', ''), row.get('nmkec', ''))
            
            if owner not in owner_groups:
                owner_groups[owner] = []
                owner_has_special[owner] = False
            
            owner_groups[owner].append(data)
            if is_special_row:
                owner_has_special[owner] = True

        final_list = []

        for owner, rows in owner_groups.items():
            if len(rows) > 1 and owner_has_special[owner]:
                rows.sort(key=lambda x: x[0])
                for j, r in enumerate(rows):
                    is_header = (j == 0)
                    final_list.append((r[0], r[1], "DUPLIKAT", r[2], r[3], r[4], r[5], r[6], is_header))
        
        final_list.sort(key=lambda x: (x[3], x[0]))
        self.owner_dup_results = final_list
        
        current_bg_tag = 'group_1'
        for data in self.owner_dup_results:
            if data[-1] is True: 
                current_bg_tag = 'group_2' if current_bg_tag == 'group_1' else 'group_1'
                
            tag_color = ('red_text',) if data[0] in self.rows_to_color else ('black_text',)
            display_data = (data[0], data[1], data[3], data[4], data[5], data[6], data[7])
            self.tree_dup.insert("", "end", values=display_data, tags=tag_color + (current_bg_tag,))
            
        self.status_owner.set(f"Ditemukan {len(self.owner_dup_results)} baris pemilik spesial.")

    def load_file(self):
        self.file_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if self.file_path:
            try:
                temp_df = pd.read_excel(self.file_path)
                
                required_cols = ['idsbr', 'nama_usaha', 'alamat_usaha', 'nmdesa', 'nmkec']
                missing_cols = [col for col in required_cols if col not in temp_df.columns]
                
                if missing_cols:
                    error_msg = f"Format Excel tidak sesuai!\nKolom berikut tidak ditemukan: {', '.join(missing_cols)}"
                    messagebox.showerror("Format Error", error_msg)
                    self.file_name_var.set("Format file tidak valid")
                    return 

                self.file_name_var.set(os.path.basename(self.file_path))
                self.df = temp_df
                
                for col in required_cols:
                    self.df[col] = self.df[col].fillna("").astype(str)

                self.rows_to_color.clear()
                self.rows_to_uncolor.clear()
                
                wb = load_workbook(self.file_path, data_only=True)
                ws = wb.active
                for r in range(2, ws.max_row + 1):
                    if ws.cell(row=r, column=2).font and ws.cell(row=r, column=2).font.color and "FF0000" in str(ws.cell(row=r, column=2).font.color.rgb):
                        self.rows_to_color.add(r)

                combined = (self.df['nama_usaha'].str.lower().str.strip() + "|" + 
                            self.df['alamat_usaha'].str.lower().str.strip())
                
                is_dup = combined.duplicated(keep=False)
                for idx, dup_status in is_dup.items():
                    if dup_status:
                        row_num = idx + 2
                        self.rows_to_color.add(row_num)
                
                msg = f"File loaded: {len(self.df)} baris."
                self.status_search.set(msg)
                self.status_name.set(msg)
                self.status_loc.set(msg)
                self.status_owner.set(msg)
                self.show_all_data()
                
                messagebox.showinfo("Ready", f"Data berhasil masuk! {len(self.df)} baris.\n\nBeberapa baris terdeteksi duplikat 100% dan sudah ditandai merah.")
            except Exception as e:
                self.file_name_var.set("Gagal memuat file")
                messagebox.showerror("Error", f"Gagal memuat file: {str(e)}")

    def show_all_data(self):
        if self.df is None: return
        for item in self.tree.get_children(): self.tree.delete(item)
        for i, (idx, row) in enumerate(self.df.iterrows()):
            ex_row = idx + 2
            tags = (('red_text',) if ex_row in self.rows_to_color else ('black_text',)) + (('even_row',) if i % 2 == 0 else ())
            self.tree.insert("", "end", values=(ex_row, row.get('idsbr', ''), row['nama_usaha'], row['alamat_usaha'], row['nmdesa'], row['nmkec']), tags=tags)

    def auto_search(self, *args):
        if self.df is None: return
        query = self.search_var.get().lower()
        if not query:
            self.show_all_data()
            self.status_search.set("Load Excel terlebih dahulu.")
            return

        for item in self.tree.get_children(): self.tree.delete(item)
        
        mask = self.df['nama_usaha'].str.contains(query, case=False, na=False) | \
               self.df['alamat_usaha'].str.contains(query, case=False, na=False)
        
        res = self.df[mask]
        for i, (idx, row) in enumerate(res.iterrows()):
            ex_row = idx + 2
            tags = (('red_text',) if ex_row in self.rows_to_color else ('black_text',)) + (('even_row',) if i % 2 == 0 else ())
            self.tree.insert("", "end", values=(ex_row, row.get('idsbr', ''), row['nama_usaha'], row['alamat_usaha'], row['nmdesa'], row['nmkec']), tags=tags)
        self.status_search.set(f"Hasil pencarian: {len(res)} baris ditemukan.")

    def mark_as_red(self, tree_widget):
        selected = tree_widget.selection()
        if not selected:
            messagebox.showwarning("Peringatan", "Pilih baris yang ingin ditandai merah.")
            return
            
        for item in selected:
            values = tree_widget.item(item)['values']
            if not values: continue
            row_num = values[0]
            self.rows_to_color.add(row_num)
            if row_num in self.rows_to_uncolor: self.rows_to_uncolor.remove(row_num)
            existing_tags = list(tree_widget.item(item, "tags"))
            if 'black_text' in existing_tags: existing_tags.remove('black_text')
            if 'red_text' not in existing_tags: existing_tags.append('red_text')
            tree_widget.item(item, tags=tuple(existing_tags))
        self.get_active_status_var().set(f"Ditandai merah: {len(selected)} baris.")

    def unmark_red(self, tree_widget):
        selected = tree_widget.selection()
        if not selected:
            messagebox.showwarning("Peringatan", "Pilih baris yang ingin dibatalkan merah.")
            return
            
        for item in selected:
            values = tree_widget.item(item)['values']
            if not values: continue
            row_num = values[0]
            self.rows_to_uncolor.add(row_num)
            if row_num in self.rows_to_color: self.rows_to_color.remove(row_num)
            existing_tags = list(tree_widget.item(item, "tags"))
            if 'red_text' in existing_tags: existing_tags.remove('red_text')
            if 'black_text' not in existing_tags: existing_tags.append('black_text')
            tree_widget.item(item, tags=tuple(existing_tags))
        self.get_active_status_var().set(f"Batal merah: {len(selected)} baris.")

    def save_to_original(self):
            if not self.file_path or self.df is None: 
                messagebox.showwarning("Peringatan", "Load Excel terlebih dahulu.")
                return
            active_status = self.get_active_status_var()
            try:
                active_status.set("Menyimpan ke Excel...")
                wb = load_workbook(self.file_path)
                ws = wb.active
                red_font = Font(color="FF0000")
                black_font = Font(color="000000")
                
                for row_idx in self.rows_to_color:
                    ws.cell(row=row_idx, column=1).font = red_font
                    ws.cell(row=row_idx, column=2).font = red_font
                    ws.cell(row=row_idx, column=3).font = red_font
                    
                for row_idx in self.rows_to_uncolor:
                    ws.cell(row=row_idx, column=1).font = black_font
                    ws.cell(row=row_idx, column=2).font = black_font
                    ws.cell(row=row_idx, column=3).font = black_font
                    
                wb.save(self.file_path)
                active_status.set("Perubahan tersimpan.")
                messagebox.showinfo("Selesai", f"Berhasil disimpan ke: {os.path.basename(self.file_path)}.\nTotal baris ditandai merah: {len(self.rows_to_color)}")
                self.rows_to_uncolor.clear()
            except Exception as e:
                messagebox.showerror("Error", f"Gagal menyimpan! Pastikan file '{os.path.basename(self.file_path)}' tidak sedang dibuka di Excel.")

if __name__ == "__main__":
    root = tk.Tk()
    app = SiVadexApp(root)
    root.mainloop()
