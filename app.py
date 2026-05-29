import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import threading
import os
from datetime import datetime

from SearchEngine import SearchEngine


def format_path(file_path, root_dir):
    relative_path = os.path.relpath(file_path, root_dir)
    return " → ".join(relative_path.split(os.sep))


class ExcelApp:

    def __init__(self, root):

        self.root = root
        self.root.title("Results Retriever")
        self.root.geometry("850x550")
        self.root.configure(bg="#FFFFFF")

        self.folder_path = None
        self.output_folder = None

        self.entries = []
        self.columns = []
        self.search_engine = None
        self.final_df = None

        self.build_ui()

        # safe initial state
        # self.run_btn.config(state="disabled")

    # ================= UI =================

    def build_ui(self):

        style = ttk.Style()
        style.theme_use("clam")

        style.configure("TFrame", background="#FFFFFF")
        style.configure("TLabel", background="#FFFFFF", foreground="#1F1F1F")

        # ================= HEADER =================
        header = ttk.Frame(self.root)
        header.pack(fill="x", padx=12, pady=10)

        ttk.Label(
            header,
            text="Excel Results Retriever",
            font=("Segoe UI", 18, "bold"),
            foreground="#5B3CC4"
        ).pack()

        # ================= MAIN =================
        main = ttk.Frame(self.root)
        main.pack(fill="both", expand=True, padx=10, pady=10)

        # ================= LEFT =================
        left = ttk.Frame(main)
        left.pack(side="left", fill="y", padx=(0, 10))

        ttk.Label(left, text="Source",
                  font=("Segoe UI", 10, "bold")).pack(anchor="w")

        self.source_label = ttk.Label(left, text="No folder selected")
        self.source_label.pack(fill="x", pady=3)

        tk.Button(
            left,
            text="Select Source Folder",
            command=self.select_folder,
            bg="#5B3CC4",
            fg="white",
            relief="flat",
            font=("Segoe UI", 10, "bold"),
            padx=10,
            pady=6
        ).pack(fill="x", pady=5)

        ttk.Label(left, text="Output",
                  font=("Segoe UI", 10, "bold")).pack(anchor="w")

        self.output_label = ttk.Label(left, text="No output selected")
        self.output_label.pack(fill="x", pady=3)

        tk.Button(
            left,
            text="Select Output Folder",
            command=self.select_output_folder,
            bg="#5B3CC4",
            fg="white",
            relief="flat",
            font=("Segoe UI", 10, "bold"),
            padx=10,
            pady=6
        ).pack(fill="x", pady=5)

        # filename entry (placeholder)
        self.file_name_entry = tk.Entry(left)
        self.file_name_entry.pack(fill="x", pady=8)

        placeholder = "Enter excel name with .xlsx"
        self.file_name_entry.insert(0, placeholder)
        self.file_name_entry.config(fg="grey")

        def on_focus_in(e):
            if self.file_name_entry.get() == placeholder:
                self.file_name_entry.delete(0, tk.END)
                self.file_name_entry.config(fg="black")

        def on_focus_out(e):
            if not self.file_name_entry.get():
                self.file_name_entry.insert(0, placeholder)
                self.file_name_entry.config(fg="grey")

        self.file_name_entry.bind("<FocusIn>", on_focus_in)
        self.file_name_entry.bind("<FocusOut>", on_focus_out)

        # ================= PROGRESS (FIXED) =================
        self.progress = ttk.Progressbar(left, mode="determinate")
        self.progress.pack(fill="x", pady=10)

        # ================= CENTER =================
        center = ttk.Frame(main)
        center.pack(side="left", fill="both", expand=True, padx=10)

        ttk.Label(
            center,
            text="No of conditions to verify",
            font=("Segoe UI", 11, "bold")
        ).pack(anchor="w")

        self.num_entry = ttk.Entry(center)
        self.num_entry.pack(fill="x", pady=5)

        ttk.Button(
            center,
            text="Create Fields",
            command=self.create_fields
        ).pack(fill="x", pady=5)

        container = ttk.Frame(center)
        container.pack(fill="both", expand=True)

        canvas = tk.Canvas(container, bg="#FFFFFF", highlightthickness=0)
        scrollbar = ttk.Scrollbar(container, orient="vertical", command=canvas.yview)

        self.field_frame = ttk.Frame(canvas)

        self.field_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas.create_window((0, 0), window=self.field_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # ================= RIGHT =================
        right = ttk.Frame(main)
        right.pack(side="right", fill="both", expand=True)

        ttk.Label(
            right,
            text="Results",
            font=("Segoe UI", 11, "bold")
        ).pack(anchor="w")

        result_container = ttk.Frame(right)
        result_container.pack(fill="both", expand=True)

        self.output = scrolledtext.ScrolledText(
            result_container,
            font=("Consolas", 10),
            bg="#FFFFFF",
            fg="#1F1F1F",
            wrap="none"
        )

        scrollbar_y = ttk.Scrollbar(result_container, orient="vertical", command=self.output.yview)
        self.output.configure(yscrollcommand=scrollbar_y.set)

        self.output.pack(side="left", fill="both", expand=True)
        scrollbar_y.pack(side="right", fill="y")

        # ================= BUTTONS =================
        btn_frame = ttk.Frame(right)
        btn_frame.pack(fill="x", pady=10)

        self.run_btn = tk.Button(
            btn_frame,
            text="RUN SEARCH",
            command=self.start_search,
            bg="#5B3CC4",
            fg="white",
            font=("Segoe UI", 10, "bold"),
            relief="flat",
            pady=8
        )
        self.run_btn.pack(side="left", expand=True, fill="x", padx=5)

        self.export_btn = tk.Button(
            btn_frame,
            text="EXPORT EXCEL",
            command=self.export_excel,
            bg="#5B3CC4",
            fg="white",
            font=("Segoe UI", 10, "bold"),
            relief="flat",
            pady=8
        )
        self.export_btn.pack(side="left", expand=True, fill="x", padx=5)

    # ================= SOURCE =================

    def select_folder(self):

        path = filedialog.askdirectory()
        if not path:
            return

        self.folder_path = path
        self.source_label.config(text=path)

        self.output.delete("1.0", tk.END)
        self.output.insert(tk.END, "Loading columns...\n")

        self.search_engine = SearchEngine(path)
        self.columns = self.search_engine.get_all_columns()

        self.output.insert(tk.END, f"Loaded {len(self.columns)} columns\n")

        self.run_btn.config(state="normal")

    # ================= OUTPUT =================

    def select_output_folder(self):

        path = filedialog.askdirectory()
        if not path:
            return

        self.output_folder = path
        self.output_label.config(text=path)

    # ================= FIELDS =================

    def create_fields(self):

        for w in self.field_frame.winfo_children():
            w.destroy()

        self.entries.clear()

        try:
            n = int(self.num_entry.get())
        except ValueError:
            messagebox.showerror("Error", "Enter valid number")
            return

        if not self.columns:
            messagebox.showerror("Error", "Select source folder first")
            return

        for _ in range(n):

            row = ttk.Frame(self.field_frame)
            row.pack(fill="x", pady=5)

            combo = ttk.Combobox(row, values=self.columns)
            combo.pack(side="left", expand=True, fill="x")

            entry = ttk.Entry(row)
            entry.pack(side="left", expand=True, fill="x", padx=5)

            self.entries.append((combo, entry))

    # ================= SEARCH =================

    def start_search(self):
        threading.Thread(target=self.run_search, daemon=True).start()

    def run_search(self):

        self.output.delete("1.0", tk.END)

        checks = {}

        for c, v in self.entries:
            col = c.get().strip()
            val = v.get().strip()
            if col and val:
                checks[col] = val

        if not checks:
            messagebox.showerror("Error", "No conditions entered")
            return

        self.output.insert(tk.END, "Scanning...\n\n")

        def update_progress(cur, total):
            value = int((cur / total) * 100)
            self.root.after(0, lambda: self.progress.configure(value=value))

        try:
            summary_results, self.final_df = self.search_engine.run_search(
                checks,
                update_progress
            )
        except Exception as e:
            messagebox.showerror("Search Error", str(e))
            return

        if not summary_results:
            self.output.insert(tk.END, "No matches found.\n")
            return

        for file, result in summary_results:
            self.output.insert(
                tk.END,
                f"{format_path(file, self.folder_path)} → {result}\n"
            )

        self.progress["value"] = 100

    # ================= EXPORT =================

    def export_excel(self):

        if self.final_df is None or self.final_df.empty:
            messagebox.showerror("Error", "No data to export")
            return

        if not self.output_folder:
            messagebox.showerror("Error", "Select output folder")
            return

        file_name = self.file_name_entry.get().strip()
        if file_name == "Enter excel name with .xlsx" or file_name == "":
            messagebox.showerror("Error", "Enter valid file name")
            return

        if not file_name.endswith(".xlsx"):
            file_name += ".xlsx"

        output_path = os.path.join(self.output_folder, file_name)

        try:
            # Excel export (unchanged)
            self.search_engine.export_results(self.final_df, output_path)

            # LOG folder creation
            log_dir = os.path.join(self.output_folder, "logs")
            os.makedirs(log_dir, exist_ok=True)

            timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
            log_path = os.path.join(log_dir, f"export_log_{timestamp}.txt")

            with open(log_path, "w", encoding="utf-8") as f:
                f.write("EXPORT LOG\n\n")
                f.write(f"Source Folder: {self.folder_path}\n")
                f.write(f"Output Excel: {output_path}\n\n")
                f.write("MATCHED RESULTS:\n\n")

                f.write(self.final_df.to_string(index=False) if hasattr(self.final_df, "to_string") else str(self.final_df))

            messagebox.showinfo(
                "Success",
                f"Excel saved:\n{output_path}\n\nLog saved:\n{log_path}"
            )

        except Exception as e:
            messagebox.showerror("Export Error", str(e))


# ================= RUN =================

if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelApp(root)
    root.mainloop()