import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import threading
import os
import sys
import traceback
from pathlib import Path

# Import the scripts as modules
import importlib.util


def run_find_skus(directory, output_callback):
    """
    Run the extract_skus_from_directory function from find_skus.py.

    Args:
        directory (str): Path to the brands directory
        output_callback (callable): Function to send output to the GUI
    """
    try:
        spec = importlib.util.spec_from_file_location("find_skus", "find_skus.py")
        find_skus = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(find_skus)
        df = find_skus.extract_skus_from_directory(directory)
        if df is not None:
            output_callback(f"\nSummary:\n")
            for brand in df.columns:
                non_empty_count = (df[brand] != "").sum()
                output_callback(f"  {brand}: {non_empty_count} SKUs\n")
    except Exception as e:
        output_callback(f"Error: {e}\n{traceback.format_exc()}")


def run_search_for_files(xlsx_file, search_dir, output_dir, output_callback):
    """
    Run the organize_sku_files function from search_for_files.py.

    Args:
        xlsx_file (str): Path to the Excel file
        search_dir (str): Path to the search files directory
        output_dir (str): Path to the output directory
        output_callback (callable): Function to send output to the GUI
    """
    try:
        spec = importlib.util.spec_from_file_location(
            "search_for_files", "search_for_files.py"
        )
        search_for_files = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(search_for_files)
        # Redirect stdout to capture prints
        from io import StringIO

        old_stdout = sys.stdout
        sys.stdout = mystdout = StringIO()
        search_for_files.organize_sku_files(xlsx_file, search_dir, output_dir)
        sys.stdout = old_stdout
        output_callback(mystdout.getvalue())
    except Exception as e:
        output_callback(f"Error: {e}\n{traceback.format_exc()}")


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("SKU Tools GUI")
        self.geometry("850x500")
        self.resizable(True, True)

        # --- Style for tabs ---
        style = ttk.Style(self)
        style.theme_use("default")
        # Tab bar background (sage), selected tab (stars and stripes), tab content (light sage)
        style.configure("TNotebook", background="#B2C2B0", borderwidth=0)
        style.configure(
            "TNotebook.Tab",
            background="#B2C2B0",
            foreground="black",
            padding=[20, 8],
            font=("Arial", 9, "bold"),
            width=35,
        )
        style.map(
            "TNotebook.Tab",
            background=[("selected", "#5C7792")],
            foreground=[("selected", "white")],
        )
        style.configure("TabFrame.TFrame", background="#E8EFE6")

        tab_control = ttk.Notebook(self, style="TNotebook")

        # Tab 1: find_skus.py
        tab1 = ttk.Frame(tab_control, style="TabFrame.TFrame")
        tab_control.add(tab1, text="Extract SKUs from JSON")
        self.init_tab1(tab1)

        # Tab 2: search_for_files.py
        tab2 = ttk.Frame(tab_control, style="TabFrame.TFrame")
        tab_control.add(tab2, text="Find Associated HTML Files")
        self.init_tab2(tab2)

        # Tab 3: remove_transformed_filename.py
        tab3 = ttk.Frame(tab_control, style="TabFrame.TFrame")
        tab_control.add(tab3, text="Clean 'transformed_' Prefix")
        self.init_tab3(tab3)

        # Tab 4: remove_special_chars_description.py
        tab4 = ttk.Frame(tab_control, style="TabFrame.TFrame")
        tab_control.add(tab4, text="Clean / Remove '_description'")
        self.init_tab4(tab4)

        tab_control.pack(expand=1, fill="both")

    def init_tab1(self, frame):
        """Initialize the Extract SKUs tab."""
        title = ttk.Label(
            frame, text="Extract SKUs from JSON files", font=("Arial", 14, "bold")
        )
        title.pack(pady=(10, 0))
        desc = ttk.Label(
            frame,
            text="Extracts SKUs from all JSON files in a directory and saves them to an Excel file.",
            font=("Arial", 10),
        )
        desc.pack(pady=(0, 10))

        input_frame = ttk.Frame(frame)
        input_frame.pack(pady=5, fill="x")

        ttk.Label(input_frame, text="Brands Directory:").grid(
            row=0, column=0, sticky="e"
        )
        self.tab1_dir_var = tk.StringVar(value="./brands")
        dir_entry = ttk.Entry(input_frame, textvariable=self.tab1_dir_var, width=40)
        dir_entry.grid(row=0, column=1, padx=5)
        dir_btn = ttk.Button(
            input_frame,
            text="Browse",
            command=lambda: self.browse_dir(self.tab1_dir_var),
        )
        dir_btn.grid(row=0, column=2)

        run_btn = ttk.Button(frame, text="Run Extraction", command=self.run_tab1)
        run_btn.pack(pady=5)

        self.tab1_output = scrolledtext.ScrolledText(frame, height=15, wrap=tk.WORD)
        self.tab1_output.pack(fill="both", expand=True, padx=10, pady=5)

    def init_tab2(self, frame):
        """Initialize the Organize SKU HTML Files tab."""
        title = ttk.Label(
            frame, text="Organize SKU HTML Files by Brand", font=("Arial", 14, "bold")
        )
        title.pack(pady=(10, 0))
        desc = ttk.Label(
            frame,
            text="Copies HTML files matching SKUs from an Excel file into brand folders.",
            font=("Arial", 10),
        )
        desc.pack(pady=(0, 10))

        input_frame = ttk.Frame(frame)
        input_frame.pack(pady=5, fill="x")

        ttk.Label(input_frame, text="Excel File:").grid(row=0, column=0, sticky="e")
        self.tab2_xlsx_var = tk.StringVar(value="assets/data/brand_skus.xlsx")
        xlsx_entry = ttk.Entry(input_frame, textvariable=self.tab2_xlsx_var, width=30)
        xlsx_entry.grid(row=0, column=1, padx=5)
        xlsx_btn = ttk.Button(
            input_frame,
            text="Browse",
            command=lambda: self.browse_file(
                self.tab2_xlsx_var, [("Excel files", "*.xlsx")]
            ),
        )
        xlsx_btn.grid(row=0, column=2)

        ttk.Label(input_frame, text="Search Files Dir:").grid(
            row=1, column=0, sticky="e"
        )
        self.tab2_search_var = tk.StringVar(value="search_files")
        search_entry = ttk.Entry(
            input_frame, textvariable=self.tab2_search_var, width=30
        )
        search_entry.grid(row=1, column=1, padx=5)
        search_btn = ttk.Button(
            input_frame,
            text="Browse",
            command=lambda: self.browse_dir(self.tab2_search_var),
        )
        search_btn.grid(row=1, column=2)

        ttk.Label(input_frame, text="Output Dir:").grid(row=2, column=0, sticky="e")
        self.tab2_output_var = tk.StringVar(value="organized_brands")
        output_entry = ttk.Entry(
            input_frame, textvariable=self.tab2_output_var, width=30
        )
        output_entry.grid(row=2, column=1, padx=5)
        output_btn = ttk.Button(
            input_frame,
            text="Browse",
            command=lambda: self.browse_dir(self.tab2_output_var),
        )
        output_btn.grid(row=2, column=2)

        run_btn = ttk.Button(frame, text="Run Organization", command=self.run_tab2)
        run_btn.pack(pady=5)

        self.tab2_output = scrolledtext.ScrolledText(frame, height=15, wrap=tk.WORD)
        self.tab2_output.pack(fill="both", expand=True, padx=10, pady=5)

    def init_tab3(self, frame):
        """Tab for removing 'transformed_' prefix from HTML files."""
        title = ttk.Label(
            frame,
            text="Remove 'transformed_' Prefix from HTML Files",
            font=("Arial", 14, "bold"),
        )
        title.pack(pady=(10, 0))
        desc = ttk.Label(
            frame,
            text="Renames all HTML files in a folder by removing the 'transformed_' prefix.",
            font=("Arial", 10),
        )
        desc.pack(pady=(0, 10))

        input_frame = ttk.Frame(frame)
        input_frame.pack(pady=5, fill="x")

        ttk.Label(input_frame, text="Input Directory:").grid(
            row=0, column=0, sticky="e"
        )
        self.tab3_dir_var = tk.StringVar(value="body_en")
        dir_entry = ttk.Entry(input_frame, textvariable=self.tab3_dir_var, width=40)
        dir_entry.grid(row=0, column=1, padx=5)
        dir_btn = ttk.Button(
            input_frame,
            text="Browse",
            command=lambda: self.browse_dir(self.tab3_dir_var),
        )
        dir_btn.grid(row=0, column=2)

        run_btn = ttk.Button(frame, text="Run Rename", command=self.run_tab3)
        run_btn.pack(pady=5)

        self.tab3_output = scrolledtext.ScrolledText(frame, height=15, wrap=tk.WORD)
        self.tab3_output.pack(fill="both", expand=True, padx=10, pady=5)

    def init_tab4(self, frame):
        """Tab for cleaning filenames and removing '_description' from HTML files."""
        title = ttk.Label(
            frame,
            text="Clean Filenames & Remove '_description'",
            font=("Arial", 14, "bold"),
        )
        title.pack(pady=(10, 0))
        desc = ttk.Label(
            frame,
            text="Cleans special characters and removes '_description' from HTML filenames in a folder.",
            font=("Arial", 10),
        )
        desc.pack(pady=(0, 10))

        input_frame = ttk.Frame(frame)
        input_frame.pack(pady=5, fill="x")

        ttk.Label(input_frame, text="Input Directory:").grid(
            row=0, column=0, sticky="e"
        )
        self.tab4_dir_var = tk.StringVar(value="body_content_es")
        dir_entry = ttk.Entry(input_frame, textvariable=self.tab4_dir_var, width=40)
        dir_entry.grid(row=0, column=1, padx=5)
        dir_btn = ttk.Button(
            input_frame,
            text="Browse",
            command=lambda: self.browse_dir(self.tab4_dir_var),
        )
        dir_btn.grid(row=0, column=2)

        run_btn = ttk.Button(frame, text="Run Clean & Remove", command=self.run_tab4)
        run_btn.pack(pady=5)

        self.tab4_output = scrolledtext.ScrolledText(frame, height=15, wrap=tk.WORD)
        self.tab4_output.pack(fill="both", expand=True, padx=10, pady=5)

    def browse_dir(self, var):
        path = filedialog.askdirectory()
        if path:
            var.set(path)

    def browse_file(self, var, filetypes):
        path = filedialog.askopenfilename(filetypes=filetypes)
        if path:
            var.set(path)

    def run_tab1(self):
        directory = self.tab1_dir_var.get()
        self.tab1_output.delete(1.0, tk.END)
        self.tab1_output.insert(tk.END, f"Running extraction on: {directory}\n")
        threading.Thread(
            target=run_find_skus, args=(directory, self.append_tab1_output), daemon=True
        ).start()

    def run_tab2(self):
        xlsx = self.tab2_xlsx_var.get()
        search_dir = self.tab2_search_var.get()
        output_dir = self.tab2_output_var.get()
        self.tab2_output.delete(1.0, tk.END)
        self.tab2_output.insert(
            tk.END,
            f"Running organization with:\n  Excel: {xlsx}\n  Search Dir: {search_dir}\n  Output Dir: {output_dir}\n",
        )
        threading.Thread(
            target=run_search_for_files,
            args=(xlsx, search_dir, output_dir, self.append_tab2_output),
            daemon=True,
        ).start()

    def run_tab3(self):
        directory = self.tab3_dir_var.get()
        self.tab3_output.delete(1.0, tk.END)
        self.tab3_output.insert(tk.END, f"Running rename in: {directory}\n")
        threading.Thread(
            target=self._run_remove_transformed,
            args=(directory, self.append_tab3_output),
            daemon=True,
        ).start()

    def run_tab4(self):
        directory = self.tab4_dir_var.get()
        self.tab4_output.delete(1.0, tk.END)
        self.tab4_output.insert(tk.END, f"Running clean & remove in: {directory}\n")
        threading.Thread(
            target=self._run_remove_special_chars,
            args=(directory, self.append_tab4_output),
            daemon=True,
        ).start()

    def _run_remove_transformed(self, directory, output_callback):
        """Remove 'transformed_' prefix from HTML files in the given directory."""
        try:
            import sys
            import os
            from io import StringIO

            old_stdout = sys.stdout
            sys.stdout = mystdout = StringIO()
            # Run the script logic
            for filename in os.listdir(directory):
                if filename.startswith("transformed_") and filename.endswith(".html"):
                    new_filename = filename.replace("transformed_", "")
                    old_path = os.path.join(directory, filename)
                    new_path = os.path.join(directory, new_filename)
                    os.rename(old_path, new_path)
                    print(f"Renamed: {filename} -> {new_filename}")
            sys.stdout = old_stdout
            output_callback(mystdout.getvalue())
        except Exception as e:
            output_callback(f"Error: {e}\n{traceback.format_exc()}")

    def _run_remove_special_chars(self, directory, output_callback):
        """Clean special characters and remove '_description' from HTML filenames."""
        try:
            import sys
            import os
            import re
            from io import StringIO

            old_stdout = sys.stdout
            sys.stdout = mystdout = StringIO()

            # First pass: Remove '_description'
            def remove_description(filename):
                return filename.replace("_description", "")

            for filename in os.listdir(directory):
                if filename.endswith(".html"):
                    new_filename = remove_description(filename)
                    if new_filename != filename:
                        old_path = os.path.join(directory, filename)
                        new_path = os.path.join(directory, new_filename)
                        os.rename(old_path, new_path)
                        print(f"Removed description: {filename} -> {new_filename}")

            # Second pass: Clean special characters and handle duplicates
            def clean_filename(filename):
                name, ext = os.path.splitext(filename)
                clean_name = re.sub(r"[^a-zA-Z0-9]", "", name)
                return clean_name + ext

            def handle_duplicates(filepath):
                if not os.path.exists(filepath):
                    return filepath
                name, ext = os.path.splitext(filepath)
                counter = 1
                while os.path.exists(filepath):
                    filepath = f"{name}-{counter}{ext}"
                    counter += 1
                return filepath

            for filename in os.listdir(directory):
                if filename.endswith(".html"):
                    clean_name = clean_filename(filename)
                    if clean_name != filename:
                        old_path = os.path.join(directory, filename)
                        new_path = os.path.join(directory, clean_name)
                        new_path = handle_duplicates(new_path)
                        os.rename(old_path, new_path)
                        print(
                            f"Cleaned and handled duplicates: {filename} -> {os.path.basename(new_path)}"
                        )
            sys.stdout = old_stdout
            output_callback(mystdout.getvalue())
        except Exception as e:
            output_callback(f"Error: {e}\n{traceback.format_exc()}")

    def append_tab1_output(self, text):
        self.tab1_output.insert(tk.END, text)
        self.tab1_output.see(tk.END)

    def append_tab2_output(self, text):
        self.tab2_output.insert(tk.END, text)
        self.tab2_output.see(tk.END)

    def append_tab3_output(self, text):
        self.tab3_output.insert(tk.END, text)
        self.tab3_output.see(tk.END)

    def append_tab4_output(self, text):
        self.tab4_output.insert(tk.END, text)
        self.tab4_output.see(tk.END)


if __name__ == "__main__":
    app = App()
    app.mainloop()
