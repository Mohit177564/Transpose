#!/usr/bin/env python3
"""
Bank Automation Script with GUI
- Allows user to select files via file dialogs
- Step 1: Archive Column D amounts to a new column after F with today's date as heading
- Step 2: Extract amounts from PDFs and populate Column D for matched accounts (bold)
- Preserves all original formatting
"""

import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import threading

# Import the core processing function from the main script
from bank_automation import process_master_file


class BankAutomationGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Bank Automation Tool")
        self.root.geometry("700x500")
        self.root.resizable(True, True)
        
        # File paths
        self.master_file = tk.StringVar()
        self.umpqua_checking_pdf = tk.StringVar()
        self.umpqua_investment_pdf = tk.StringVar()
        self.other_banks_pdf = tk.StringVar()
        
        self.create_widgets()
    
    def create_widgets(self):
        # Main frame with padding
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Title
        title_label = ttk.Label(main_frame, text="Bank Automation Tool", font=('Helvetica', 16, 'bold'))
        title_label.pack(pady=(0, 20))
        
        # File selection frame
        files_frame = ttk.LabelFrame(main_frame, text="Select Files", padding="10")
        files_frame.pack(fill=tk.X, pady=(0, 20))
        
        # Master Excel file
        self.create_file_row(files_frame, "Master Excel File:", self.master_file, 
                            [("Excel files", "*.xlsx"), ("All files", "*.*")], 0)
        
        # Umpqua Bank Checking PDF
        self.create_file_row(files_frame, "Umpqua Bank PDF:", self.umpqua_checking_pdf,
                            [("PDF files", "*.pdf"), ("All files", "*.*")], 1)
        
        # Umpqua Bank Investment PDF
        self.create_file_row(files_frame, "Umpqua Investment PDF:", self.umpqua_investment_pdf,
                            [("PDF files", "*.pdf"), ("All files", "*.*")], 2)
        
        # Other Banks PDF (US Bank, 1st Security, JP Morgan)
        self.create_file_row(files_frame, "Other Banks PDF:", self.other_banks_pdf,
                            [("PDF files", "*.pdf"), ("All files", "*.*")], 3)
        
        # Process button
        self.process_btn = ttk.Button(main_frame, text="Process Files", command=self.start_processing)
        self.process_btn.pack(pady=10)
        
        # Progress bar
        self.progress = ttk.Progressbar(main_frame, mode='indeterminate')
        self.progress.pack(fill=tk.X, pady=10)
        
        # Status/Log area
        log_frame = ttk.LabelFrame(main_frame, text="Status", padding="10")
        log_frame.pack(fill=tk.BOTH, expand=True)
        
        self.log_text = tk.Text(log_frame, height=10, wrap=tk.WORD)
        self.log_text.pack(fill=tk.BOTH, expand=True, side=tk.LEFT)
        
        scrollbar = ttk.Scrollbar(log_frame, orient=tk.VERTICAL, command=self.log_text.yview)
        scrollbar.pack(fill=tk.Y, side=tk.RIGHT)
        self.log_text.config(yscrollcommand=scrollbar.set)
    
    def create_file_row(self, parent, label_text, var, filetypes, row):
        frame = ttk.Frame(parent)
        frame.pack(fill=tk.X, pady=5)
        
        label = ttk.Label(frame, text=label_text, width=22)
        label.pack(side=tk.LEFT)
        
        entry = ttk.Entry(frame, textvariable=var, width=50)
        entry.pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)
        
        btn = ttk.Button(frame, text="Browse...", 
                        command=lambda: self.browse_file(var, filetypes))
        btn.pack(side=tk.LEFT)
    
    def browse_file(self, var, filetypes):
        filename = filedialog.askopenfilename(filetypes=filetypes)
        if filename:
            var.set(filename)
    
    def log(self, message):
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)
        self.root.update_idletasks()
    
    def start_processing(self):
        # Validate all files are selected
        if not self.master_file.get():
            messagebox.showerror("Error", "Please select the Master Excel file")
            return
        if not self.umpqua_checking_pdf.get():
            messagebox.showerror("Error", "Please select the Umpqua Bank PDF")
            return
        if not self.umpqua_investment_pdf.get():
            messagebox.showerror("Error", "Please select the Umpqua Investment PDF")
            return
        if not self.other_banks_pdf.get():
            messagebox.showerror("Error", "Please select the Other Banks PDF")
            return
        
        # Validate files exist
        files = [
            ("Master Excel", self.master_file.get()),
            ("Umpqua Bank PDF", self.umpqua_checking_pdf.get()),
            ("Umpqua Investment PDF", self.umpqua_investment_pdf.get()),
            ("Other Banks PDF", self.other_banks_pdf.get()),
        ]
        
        for name, path in files:
            if not os.path.exists(path):
                messagebox.showerror("Error", f"{name} not found: {path}")
                return
        
        # Disable button and start progress
        self.process_btn.config(state=tk.DISABLED)
        self.progress.start()
        self.log_text.delete(1.0, tk.END)
        
        # Run processing in a separate thread
        thread = threading.Thread(target=self.run_processing)
        thread.start()
    
    def run_processing(self):
        try:
            self.log("Starting processing...")
            self.log(f"Master file: {self.master_file.get()}")
            self.log(f"Umpqua Checking PDF: {self.umpqua_checking_pdf.get()}")
            self.log(f"Umpqua Investment PDF: {self.umpqua_investment_pdf.get()}")
            self.log(f"Other Banks PDF: {self.other_banks_pdf.get()}")
            self.log("")
            
            # Redirect print to log
            import io
            from contextlib import redirect_stdout
            
            # Create a custom stdout that logs to our text widget
            class LogWriter:
                def __init__(self, log_func):
                    self.log_func = log_func
                def write(self, text):
                    if text.strip():
                        self.log_func(text.rstrip())
                def flush(self):
                    pass
            
            old_stdout = sys.stdout
            sys.stdout = LogWriter(self.log)
            
            try:
                result = process_master_file(
                    self.master_file.get(),
                    self.umpqua_checking_pdf.get(),
                    self.umpqua_investment_pdf.get(),
                    self.other_banks_pdf.get()
                )
                
                self.log("")
                self.log("=" * 50)
                self.log("PROCESSING COMPLETE!")
                self.log("=" * 50)
                self.log(f"Backup created: {result['backup_path']}")
                self.log(f"Total accounts updated: {result['updated_count']}")
                self.log(f"Accounts not found: {len(result['not_found'])}")
                
                self.root.after(0, lambda: messagebox.showinfo("Success", 
                    f"Processing complete!\n\n"
                    f"Accounts updated: {result['updated_count']}\n"
                    f"Accounts not found: {len(result['not_found'])}\n\n"
                    f"Backup saved to:\n{result['backup_path']}"))
                
            finally:
                sys.stdout = old_stdout
                
        except Exception as e:
            self.log(f"\nERROR: {str(e)}")
            self.root.after(0, lambda: messagebox.showerror("Error", f"Processing failed:\n{str(e)}"))
        
        finally:
            self.root.after(0, self.processing_complete)
    
    def processing_complete(self):
        self.progress.stop()
        self.process_btn.config(state=tk.NORMAL)


def main():
    root = tk.Tk()
    app = BankAutomationGUI(root)
    root.mainloop()


if __name__ == '__main__':
    main()
