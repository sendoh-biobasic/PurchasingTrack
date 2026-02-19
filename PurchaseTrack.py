import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import win32com.client as win32
import os


class PurchaseTrackerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Purchasing Track")
        self.root.geometry("600x750")
        self.root.configure(padx=20, pady=20)

        self.file_path = ""
        # You can preset your colleague's emails here
        self.email_options = ["services@biobasic.com", "warehouse@biobasic.com", "quality@biobasic.com", "stock@biobasic.com", "tech@biobasic.com", "jennifer@biobasic.com", "tracking@biobasicusa.com"]

        self.create_widgets()

    def create_widgets(self):
        # 1. File Selection
        tk.Label(self.root, text="1. Select Excel File", font=('Arial', 10, 'bold')).pack(anchor="w")
        btn_file = tk.Button(self.root, text="Browse and Load File", command=self.select_file, bg="#e1e1e1")
        btn_file.pack(fill="x", pady=5)
        self.lbl_filename = tk.Label(self.root, text="No file selected", fg="gray")
        self.lbl_filename.pack(anchor="w")

        # 2. Sheet Selection
        tk.Label(self.root, text="2. Select Worksheet (Single Selection)", font=('Arial', 10, 'bold')).pack(anchor="w",
                                                                                                            pady=(10,
                                                                                                                  0))
        self.sheet_var = tk.StringVar()
        self.combo_sheet = ttk.Combobox(self.root, textvariable=self.sheet_var, state="readonly")
        self.combo_sheet.pack(fill="x", pady=5)

        # 3. Row Range
        tk.Label(self.root, text="3. Define Row Range (Excel Row Number)", font=('Arial', 10, 'bold')).pack(anchor="w",
                                                                                                            pady=(10,
                                                                                                                  0))
        row_frame = tk.Frame(self.root)
        row_frame.pack(fill="x")
        self.entry_start = tk.Entry(row_frame, width=10)
        self.entry_start.insert(0, "21")
        self.entry_start.pack(side="left", padx=5)
        tk.Label(row_frame, text="to").pack(side="left")
        self.entry_end = tk.Entry(row_frame, width=10)
        self.entry_end.insert(0, "48")
        self.entry_end.pack(side="left", padx=5)

        # Extract Button
        self.btn_extract = tk.Button(self.root, text="Step 1: Extract Data to Editor", command=self.extract_to_text,
                                     bg="#2196F3", fg="white")
        self.btn_extract.pack(fill="x", pady=10)

        # 4. Preview and Editor
        tk.Label(self.root, text="4. Email Body Editor (Manual Editing Supported)", font=('Arial', 10, 'bold')).pack(
            anchor="w", pady=(10, 0))
        self.txt_main = tk.Text(self.root, height=12)
        self.txt_main.pack(fill="x", pady=5)

        # 5. Recipients
        tk.Label(self.root, text="5. Select Recipients", font=('Arial', 10, 'bold')).pack(
            anchor="w", pady=(10, 0))
        self.listbox_email = tk.Listbox(self.root, selectmode="multiple", height=4)
        for email in self.email_options:
            self.listbox_email.insert(tk.END, email)
        self.listbox_email.pack(fill="x", pady=5)

        # 6. Direct Send Button
        self.btn_run = tk.Button(self.root, text="Step 2: Send via Outlook Immediately",
                                 command=self.send_mail_direct,
                                 bg="#FF5722", fg="white", font=('Arial', 11, 'bold'))
        self.btn_run.pack(fill="x", pady=20)

    def select_file(self):
        path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if path:
            self.file_path = path
            self.lbl_filename.config(text=os.path.basename(path), fg="black")
            xl = pd.ExcelFile(path)
            target_sheets = [s for s in xl.sheet_names if s in ['NON-SANGON', 'Sangon-AIR', 'SANGON OCEAN']]
            self.combo_sheet['values'] = target_sheets
            if target_sheets: self.combo_sheet.current(0)

    def extract_to_text(self):
        if not self.file_path:
            messagebox.showwarning("Warning", "Please select a file first.")
            return

        try:
            sheet = self.sheet_var.get()
            df = pd.read_excel(self.file_path, sheet_name=sheet, header=None)

            start_row = int(self.entry_start.get()) - 1
            end_row = int(self.entry_end.get())

            result_text = f"Dear All,\n\nPlease find the updated tracking details for {sheet}:\n\n"

            # Use a list to keep track of POs already added (specifically for SANGON OCEAN)
            seen_pos = []

            for i in range(start_row, end_row):
                if i >= len(df): break

                # Column J index 9, Column U index 20
                po_val = str(df.iloc[i, 9]).strip() if pd.notna(df.iloc[i, 9]) else ""

                if po_val and po_val.lower() != "po#":
                    if sheet in ['NON-SANGON', 'Sangon-AIR']:
                        # Logic for PO + ETA
                        eta_raw = df.iloc[i, 20]
                        if pd.isna(eta_raw):
                            eta_val = "N/A"
                        elif isinstance(eta_raw, (pd.Timestamp, str)):
                            eta_val = str(eta_raw).split(' ')[0]
                        else:
                            eta_val = str(eta_raw)

                        result_text += f"PO#: {po_val}\nETA: {eta_val}\n\n"

                    elif sheet == 'SANGON OCEAN':
                        # Logic for unique PO only
                        if po_val not in seen_pos:
                            result_text += f"PO#: {po_val}\n\n"
                            seen_pos.append(po_val)

            self.txt_main.delete("1.0", tk.END)
            self.txt_main.insert(tk.END, result_text)

        except Exception as e:
            messagebox.showerror("Extraction Error", f"Failed to read data: {e}")

    def send_mail_direct(self):
        email_content = self.txt_main.get("1.0", tk.END).strip()
        if not email_content:
            messagebox.showwarning("Warning", "The email body is empty!")
            return

        selected_indices = self.listbox_email.curselection()
        recipients = [self.listbox_email.get(i) for i in selected_indices]

        if not recipients:
            messagebox.showwarning("Warning", "Please select at least one recipient.")
            return

        confirm = messagebox.askyesno("Confirm Send",
                                      f"Are you sure you want to send this email to {len(recipients)} recipient(s)?")
        if not confirm:
            return

        try:
            outlook = win32.Dispatch('outlook.application')
            mail = outlook.CreateItem(0)
            mail.To = "; ".join(recipients)
            mail.Subject = f"Purchasing Update - {self.sheet_var.get()}"
            mail.Body = email_content

            mail.Send()
            messagebox.showinfo("Success", "Email has been sent successfully!")
        except Exception as e:
            messagebox.showerror("Send Error", f"Failed to send email: {e}")


if __name__ == "__main__":
    root = tk.Tk()
    app = PurchaseTrackerApp(root)
    root.mainloop()