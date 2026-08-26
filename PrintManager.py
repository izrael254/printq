import os
import re
import sqlite3
import win32api
import customtkinter as ctk
from tkinter import filedialog, messagebox

ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")

APP_VERSION = "1.0.0"

class ModernPrintApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title(f"TDB Print Queue Manager - v{APP_VERSION}")
        self.geometry("850x650")
        self.minsize(750, 500)

        # Local Database for Persistent History
        self.conn = sqlite3.connect("print_history.db")
        self.cursor = self.conn.cursor()
        self.cursor.execute("""
            CREATE TABLE IF NOT EXISTS printed_files (
                base_name TEXT PRIMARY KEY,
                print_date TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """)
        self.conn.commit()

        # --- HEADER / FOLDER CONTROL ---
        self.header_frame = ctk.CTkFrame(self, corner_radius=10)
        self.header_frame.pack(fill="x", padx=20, pady=(20, 10))

        self.lbl_watch = ctk.CTkLabel(self.header_frame, text="Watch Folder:", font=ctk.CTkFont(weight="bold"))
        self.lbl_watch.pack(side="left", padx=(15, 5), pady=15)

        self.folder_path = ctk.StringVar(value=os.path.expanduser("~/Downloads"))
        self.entry_folder = ctk.CTkEntry(self.header_frame, textvariable=self.folder_path, width=400)
        self.entry_folder.pack(side="left", padx=5, pady=15)

        self.btn_browse = ctk.CTkButton(self.header_frame, text="Browse", width=80, fg_color="gray30", command=self.browse_folder)
        self.btn_browse.pack(side="left", padx=5, pady=15)

        self.btn_refresh = ctk.CTkButton(self.header_frame, text="Scan Queue", width=100, command=self.refresh_queue)
        self.btn_refresh.pack(side="left", padx=(5, 15), pady=15)

        # --- SELECTION TOOLBAR ---
        self.toolbar_frame = ctk.CTkFrame(self, fg_color="transparent")
        self.toolbar_frame.pack(fill="x", padx=25, pady=(5, 0))

        self.select_all_var = ctk.BooleanVar(value=True)
        self.chk_select_all = ctk.CTkCheckBox(
            self.toolbar_frame, 
            text="Select / Deselect All", 
            variable=self.select_all_var, 
            command=self.toggle_select_all,
            font=ctk.CTkFont(weight="bold")
        )
        self.chk_select_all.pack(side="left")

        # --- QUEUE CONTAINER ---
        self.queue_frame = ctk.CTkScrollableFrame(self, label_text="PDF Print Queue (All Files)", label_font=ctk.CTkFont(size=14, weight="bold"))
        self.queue_frame.pack(fill="both", expand=True, padx=20, pady=10)

        self.file_items = []

        # --- FOOTER / MAIN ACTIONS ---
        self.footer_frame = ctk.CTkFrame(self, fg_color="transparent")
        self.footer_frame.pack(fill="x", padx=20, pady=(10, 20))

        self.lbl_count = ctk.CTkLabel(self.footer_frame, text="0 PDF(s) detected", font=ctk.CTkFont(size=13))
        self.lbl_count.pack(side="left", padx=10)

        self.btn_print_all = ctk.CTkButton(
            self.footer_frame, 
            text="PRINT SELECTED QUEUE", 
            font=ctk.CTkFont(size=15, weight="bold"),
            fg_color="#2b8a3e", 
            hover_color="#216e31",
            height=45,
            width=230,
            command=self.execute_batch_print
        )
        self.btn_print_all.pack(side="right", padx=10)

        self.refresh_queue()

    def browse_folder(self):
        selected = filedialog.askdirectory()
        if selected:
            self.folder_path.set(selected)
            self.refresh_queue()

    def get_base_filename(self, filename):
        return re.sub(r'\s*\(\d+\)\.pdf$', '.pdf', filename, flags=re.IGNORECASE)

    def is_already_printed(self, filename):
        base_name = self.get_base_filename(filename)
        self.cursor.execute("SELECT print_date FROM printed_files WHERE base_name = ?", (base_name,))
        return self.cursor.fetchone()

    def toggle_select_all(self):
        state = self.select_all_var.get()
        for item in self.file_items:
            item["var"].set(state)

    def refresh_queue(self):
        for widget in self.queue_frame.winfo_children():
            widget.destroy()
        self.file_items.clear()

        folder = self.folder_path.get()
        if not os.path.exists(folder):
            return

        files = [f for f in os.listdir(folder) if f.lower().endswith(".pdf")]

        for pdf in files:
            history = self.is_already_printed(pdf)
            is_dup = history is not None

            row = ctk.CTkFrame(self.queue_frame, fg_color=("gray85", "gray20"), corner_radius=6)
            row.pack(fill="x", pady=4, padx=5)

            chk_var = ctk.BooleanVar(value=True)
            chk = ctk.CTkCheckBox(row, text="", variable=chk_var, width=20)
            chk.pack(side="left", padx=(10, 5), pady=8)

            lbl_name = ctk.CTkLabel(row, text=pdf, font=ctk.CTkFont(size=13, weight="bold"))
            lbl_name.pack(side="left", padx=10, pady=8)

            if is_dup:
                badge_text = f"ALREADY PRINTED ({history[0][:10]})"
                badge_color = "#c92a2a"
            else:
                badge_text = "READY TO PRINT"
                badge_color = "#2b8a3e"

            lbl_status = ctk.CTkLabel(
                row, 
                text=badge_text, 
                fg_color=badge_color, 
                text_color="white", 
                corner_radius=4,
                font=ctk.CTkFont(size=11, weight="bold"),
                padx=8, pady=2
            )
            lbl_status.pack(side="right", padx=15, pady=8)

            self.file_items.append({"filename": pdf, "is_dup": is_dup, "var": chk_var})

        self.lbl_count.configure(text=f"{len(files)} PDF document(s) detected in folder")

    def execute_batch_print(self):
        selected_items = [item for item in self.file_items if item["var"].get()]

        if not selected_items:
            messagebox.showinfo("Queue Empty", "No checked documents to print.")
            return

        fresh_items = [item for item in selected_items if not item["is_dup"]]
        duplicate_items = [item for item in selected_items if item["is_dup"]]

        printed_count = 0

        # Phase 1: Direct print all fresh files without interruption
        for item in fresh_items:
            filename = item["filename"]
            filepath = os.path.join(self.folder_path.get(), filename)
            base_name = self.get_base_filename(filename)

            try:
                win32api.ShellExecute(0, "print", filepath, None, ".", 0)
                self.cursor.execute("INSERT OR REPLACE INTO printed_files (base_name) VALUES (?)", (base_name,))
                self.conn.commit()
                printed_count += 1
            except Exception as e:
                messagebox.showerror("Error", f"Failed to print {filename}: {e}")

        # Phase 2: Post-print summary review for duplicates
        if duplicate_items:
            self.review_duplicates_window(duplicate_items, printed_count)
        else:
            self.refresh_queue()
            messagebox.showinfo("Print Complete", f"Sent {printed_count} fresh document(s) to the printer!")

    def review_duplicates_window(self, duplicate_items, previous_fresh_count):
        dup_win = ctk.CTkToplevel(self)
        dup_win.title("Duplicate Files Detected")
        dup_win.geometry("600x450")
        dup_win.grab_set()

        lbl_title = ctk.CTkLabel(
            dup_win, 
            text=f"Fresh prints completed ({previous_fresh_count} sent).\nThe following skipped files were previously printed:", 
            font=ctk.CTkFont(size=13, weight="bold")
        )
        lbl_title.pack(pady=15, padx=15)

        scroll_frame = ctk.CTkScrollableFrame(dup_win)
        scroll_frame.pack(fill="both", expand=True, padx=15, pady=10)

        dup_vars = []
        for item in duplicate_items:
            var = ctk.BooleanVar(value=False)
            chk = ctk.CTkCheckBox(scroll_frame, text=item["filename"], variable=var)
            chk.pack(anchor="w", pady=5, padx=10)
            dup_vars.append({"item": item, "var": var})

        def print_selected_duplicates():
            dup_printed = 0
            for entry in dup_vars:
                if entry["var"].get():
                    filename = entry["item"]["filename"]
                    filepath = os.path.join(self.folder_path.get(), filename)
                    base_name = self.get_base_filename(filename)

                    try:
                        win32api.ShellExecute(0, "print", filepath, None, ".", 0)
                        self.cursor.execute("INSERT OR REPLACE INTO printed_files (base_name) VALUES (?)", (base_name,))
                        self.conn.commit()
                        dup_printed += 1
                    except Exception as e:
                        messagebox.showerror("Error", f"Failed to print {filename}: {e}")

            dup_win.destroy()
            self.refresh_queue()
            messagebox.showinfo("Complete", f"Processed total: {previous_fresh_count + dup_printed} document(s).")

        btn_confirm = ctk.CTkButton(dup_win, text="Print Selected Duplicates", fg_color="#2b8a3e", command=print_selected_duplicates)
        btn_confirm.pack(side="right", padx=15, pady=15)

        btn_cancel = ctk.CTkButton(dup_win, text="Skip All Duplicates", fg_color="gray30", command=lambda: [dup_win.destroy(), self.refresh_queue()])
        btn_cancel.pack(side="right", padx=5, pady=15)

if __name__ == "__main__":
    app = ModernPrintApp()
    app.mainloop()
