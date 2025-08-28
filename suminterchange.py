import tkinter as tk
from tkinter import filedialog, Listbox, messagebox
from ttkbootstrap import Style
from ttkbootstrap.widgets import Button
from ttkbootstrap.constants import *
import pandas as pd
import multiprocessing
from multiprocessing import Manager
from concurrent.futures import ProcessPoolExecutor, as_completed
from openpyxl import load_workbook
from decimal import Decimal
import os
import re
import time
from openpyxl import load_workbook
import sys
import threading

try:
    import psutil
    physical_cores = psutil.cpu_count(logical=False)
    logical_cores = psutil.cpu_count(logical=True)
except ImportError:
    physical_cores = None
    logical_cores = os.cpu_count()

def sanitize_column_names(df):
    df.columns = [
        re.sub(r'_+$', '', re.sub(r'[^a-zA-Z0-9_]', '_', col.strip().replace('\t', '')).lower())
        for col in df.columns
    ]
    return df

def parse_fixed_width_line(line):
    line = line.strip()
    if len(line) < 263:
        return None
    try:
        return {
            "no": line[0:7].strip(),
            "trx_code": line[7:16].strip(),
            "tanggal_trx": line[16:28].strip(),
            "jam_trx": line[28:37].strip(),
            "ref_no": line[37:50].strip(),
            "trace_no": line[50:59].strip(),
            "terminal_id": line[59:76].strip(),
            "merchant_pan": line[76:96].strip(),
            "acquirer": line[96:108].strip(),
            "issuer": line[108:120].strip(),
            "customer_pan": line[120:140].strip(),
            "nominal": line[140:157].strip().replace(",", ""),
            "merchant_category": line[157:175].strip(),
            "merchant_criteria": line[175:193].strip(),
            "response_code": line[193:207].strip(),
            "merchant_name": line[207:232].strip(),
            "location": line[232:245].strip(),
            "country": line[245:248].strip(),
            "convenience_fee": line[248:261].strip().replace(",", ""),
            "interchange_fee": line[263:].strip().replace(",", "")
        }
    except Exception:
        return None

def process_fixed_width_file(file_path, acq_dfs_list):
    try:
        with open(file_path, 'r', encoding='utf-8') as f:
            lines = f.readlines()
        rows = []
        stop_found = False
        for line in lines:
            if "DISPUTE" in line:
                stop_found = True
                break
            if not stop_found and line[:7].strip().isdigit() and len(line.strip()) > 200:
                parsed = parse_fixed_width_line(line)
                if parsed:
                    rows.append(parsed)
        if not rows:
            return
        df = pd.DataFrame(rows)
        df["nominal"] = pd.to_numeric(df["nominal"], errors="coerce")
        df["convenience_fee"] = pd.to_numeric(df["convenience_fee"], errors="coerce")
        df["interchange_fee"] = pd.to_numeric(df["interchange_fee"], errors="coerce")
        df["credit"] = df["convenience_fee"].astype(str).str[-1:]
        df = sanitize_column_names(df)
        column_order = column_order = [
        "no",
        "trx_code",
        "tanggal_trx",
        "jam_trx",
        "ref_no",
        "trace_no",
        "terminal_id",
        "merchant_pan",
        "acquirer",
        "issuer",
        "customer_pan",
        "nominal",
        "merchant_category",
        "merchant_criteria",
        "response_code",
        "merchant_name",
        "location",
        "country",
        "convenience_fee",
        "interchange_fee"
        ]
        df = df[column_order]
        acq_dfs_list.append(df.to_dict(orient="records"))
        print(f"Processed {file_path} with {len(df)} records.")
    except Exception as e:
        print(f"Error processing {file_path}: {e}")

class FileUploaderApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Sum Interchange Fee & Suspect Transaction")
        self.style = Style("superhero")

        # Upload TXT
        frame1 = tk.Frame(root, bg="#2b2b2b", padx=10, pady=10)
        frame1.pack(pady=10, fill="x")

        self.upload_txt_btn = Button(frame1, text="Upload TXT", command=self.upload_txt, bootstyle=PRIMARY)
        self.upload_txt_btn.pack(anchor="w")

        self.listbox_txt = Listbox(frame1, height=8, bg="#1e1e1e", fg="white", selectbackground="#007bff")
        self.listbox_txt.pack(fill="x", pady=(5, 0))

        self.remove_txt_btn = Button(frame1, text="Remove Selected", command=self.remove_selected_txt, bootstyle=DANGER)
        self.remove_txt_btn.pack(anchor="e", pady=5)

        # Upload CSV
        frame2 = tk.Frame(root, bg="#2b2b2b", padx=10, pady=10)
        frame2.pack(pady=10, fill="x")

        self.upload_csv_btn = Button(frame2, text="Upload CSV", command=self.upload_csv, bootstyle=SUCCESS)
        self.upload_csv_btn.pack(anchor="w")

        self.listbox_csv = Listbox(frame2, height=8, bg="#1e1e1e", fg="white", selectbackground="#28a745")
        self.listbox_csv.pack(fill="x", pady=(5, 0))

        self.remove_csv_btn = Button(frame2, text="Remove Selected", command=self.remove_selected_csv, bootstyle=DANGER)
        self.remove_csv_btn.pack(anchor="e", pady=5)

        # Status Label
        self.status_label = tk.Label(root, text="Idle", fg="white", bg="#2b2b2b", anchor="w")
        self.status_label.pack(fill="x", pady=(5, 0))

        # Run Button (runs in background)
        self.run_btn = Button(root, text="Run", command=self.run_in_background, bootstyle=INFO)
        self.run_btn.pack(pady=15)

    def upload_txt(self):
        files = filedialog.askopenfilenames(title="Select TXT files")
        for file in files:
            self.listbox_txt.insert(tk.END, file)

    def upload_csv(self):
        files = filedialog.askopenfilenames(title="Select CSV files", filetypes=[("CSV Files", "*.csv")])
        for file in files:
            self.listbox_csv.insert(tk.END, file)

    def remove_selected_txt(self):
        selected = self.listbox_txt.curselection()
        for index in reversed(selected):
            self.listbox_txt.delete(index)

    def remove_selected_csv(self):
        selected = self.listbox_csv.curselection()
        for index in reversed(selected):
            self.listbox_csv.delete(index)

    def run_in_background(self):
        # Disable run button and update status
        self.run_btn.config(state="disabled")
        self.status_label.config(text="Processing...")
        thread = threading.Thread(target=self._worker, daemon=True)
        thread.start()

    def _open_save_dialog(self):
        # This runs on main thread via root.after
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            title="Save output Excel file as..."
        )
        # store and signal
        self._save_path = path
        self._save_path_event.set()

    def _worker(self):
        try:
            txt_files = self.listbox_txt.get(0, tk.END)
            csv_files = self.listbox_csv.get(0, tk.END)

            if not txt_files and not csv_files:
                self.root.after(0, lambda: messagebox.showwarning("No Files", "Please upload at least one TXT or CSV file."))
                self.root.after(0, lambda: self.status_label.config(text="Idle"))
                return

            # Transform TXT files
            acq_df_raw = None
            for files_to_process in txt_files:
                try:
                    start_time = time.time()
                    manager = Manager()
                    acq_dfs_list = manager.list()
                    with ProcessPoolExecutor() as executor:
                        print(f"Using {executor._max_workers} worker processes.")
                        futures = {
                            executor.submit(process_fixed_width_file, file, acq_dfs_list): file
                            for file in txt_files
                        }
                        for future in as_completed(futures):
                            future.result()
                    end_time = time.time()
                    print(f"Total time taken: {end_time - start_time:.2f} seconds")
                    # Combine results
                    if acq_dfs_list:
                        all_rows = [row for part in acq_dfs_list for row in part]
                        acq_df_raw = pd.DataFrame(all_rows)
                    else:
                        print("No data extracted.")
                        self.root.after(0, lambda: messagebox.showinfo("No Data", "No data extracted from TXT files."))
                        self.root.after(0, lambda: self.status_label.config(text="Idle"))
                        return
                except Exception as e:
                    self.root.after(0, lambda: messagebox.showerror("TXT Error", f"Failed to process {files_to_process}:\n{e}"))
                    self.root.after(0, lambda: self.status_label.config(text="Idle"))
                    return

            # Transform CSV files
            nms_df_raw = None
            for nms_csv_path in csv_files:
                try:
                    # Step 1: Find where the real header starts
                    with open(nms_csv_path, 'r', encoding='utf-8-sig') as f:
                        lines = f.readlines()
                    header_index = None
                    for i, line in enumerate(lines):
                        if line.startswith('"No","TRX Date","TRX ID"'):
                            header_index = i
                            break
                    if header_index is None:
                        raise ValueError("Could not find the correct CSV header line.")
                    # Step 2: Read the CSV from the correct line
                    df = pd.read_csv(nms_csv_path, encoding='utf-8-sig', skiprows=header_index)
                    # Step 3: Cleanup columns
                    df.columns = df.columns.str.strip()
                    # Step 4: Shift if needed (optional based on your logic)
                    df_shifted = df.shift(periods=1, axis=1).iloc[:, 1:]
                    # Step 5: Select specific columns (check existence first)
                    column_order = [
                        "TRX Date",
                        "TRX ID",
                        "Merchant Name",
                        "Merchant Reff No.",
                        "Trx Amount",
                        "Auth Code",
                        "Issuer",
                        "Trx Type",
                        "Reff Id",
                        "RRN",
                        "Status",
                        "Acquirer",
                        "Merchant Acquirer",
                        "Tip Amount",
                        "Total Amount",
                        "Result Code",
                        "Merchant Criteria",
                        "Merchant Category Code",
                        "Result Description",
                        "Location",
                        "Switching"
                    ]
                    missing_cols = [col for col in column_order if col not in df_shifted.columns]
                    if missing_cols:
                        raise ValueError(f"Missing columns in CSV: {missing_cols}")
                    nms_df_raw = df_shifted[column_order]
                    # Optional: Print preview
                    print(nms_df_raw.head())
                except Exception as e:
                    self.root.after(0, lambda e=e: messagebox.showerror("CSV Error", f"Failed to process {nms_csv_path}:\n{e}"))
                    self.root.after(0, lambda: self.status_label.config(text="Idle"))
                    return

            # Cast numeric and create penjoin ACQ
            # Using copy() for safe assignment to avoid SettingWithCopyWarning
            acq_df_raw["nominal"] = acq_df_raw["nominal"].apply(lambda x: Decimal(str(x)))
            acq_df_raw["convenience_fee"] = acq_df_raw["convenience_fee"].apply(lambda x: Decimal(str(x)))
            acq_df_raw["interchange_fee"] = acq_df_raw["interchange_fee"].apply(lambda x: Decimal(str(x)))
            acq_df_raw["ref_no"] = acq_df_raw["ref_no"].str.strip()
            acq_df_raw['merchant_name'] = acq_df_raw['merchant_name'].str.upper().str.strip()
            print(acq_df_raw)
            print("\nRows in prior acq_df:", len(acq_df_raw))

            # Find duplicated ref_no values
            acq_df_raw["penjoin"] = acq_df_raw["ref_no"] + "_" + acq_df_raw["merchant_name"]
            acq_df_raw.loc[:, "penjoin2"] = acq_df_raw["ref_no"] + "_" + acq_df_raw["merchant_name"] + "_"  + acq_df_raw["nominal"].astype(str)        

            # Cast numeric and create penjoin NMS
            nms_df_raw["Trx Amount"] = nms_df_raw["Trx Amount"].apply(lambda x: Decimal(str(x)))
            nms_df_raw["Tip Amount"] = nms_df_raw["Tip Amount"].apply(lambda x: Decimal(str(x)))
            nms_df_raw["Total Amount"] = nms_df_raw["Total Amount"].apply(lambda x: Decimal(str(x)))
            nms_df_raw["RRN"] = nms_df_raw["RRN"].str.strip()
            nms_df_raw['Merchant Name'] = nms_df_raw['Merchant Name'].str.upper().str.strip()
            print("\nRows in prior nms_df_raw:", len(nms_df_raw))

            # Find duplicated ref_no values
            duplicateNMS = nms_df_raw[nms_df_raw["RRN"].duplicated(keep=False)].copy()
            print("\nRows in ddups nms_df_raw:", len(duplicateNMS))
            # Remove all rows where ref_no appears more than once
            nms_df_raw = nms_df_raw[~nms_df_raw["RRN"].duplicated(keep=False)].copy()
            nms_df_raw["penjoin"] = nms_df_raw["RRN"] + "_" + nms_df_raw["Merchant Name"]
            duplicateNMS.loc[:, "penjoin2"] = duplicateNMS["RRN"] + "_" + duplicateNMS["Merchant Name"] + "_"  + duplicateNMS["Total Amount"].astype(str)
            # Join
            nms_df_raw['Merchant Name'] = nms_df_raw['Merchant Name'].replace('', pd.NA).fillna("no Merchant Name")
            duplicateNMS['Merchant Name'] = duplicateNMS['Merchant Name'].replace('', pd.NA).fillna("no Merchant Name")
            
            finderrorjoined_df = pd.merge(duplicateNMS, acq_df_raw, on="penjoin2", how="left", suffixes=("_nms", "_acq"))
            acq_df_with_rrndup = acq_df_raw[acq_df_raw['ref_no'].isin(duplicateNMS['RRN'])]
            # Cari ref_no yang tidak ada di joined_df (duplicate sets)

            dup_missing_RRN_df = finderrorjoined_df[
                finderrorjoined_df['ref_no'].isna() | (finderrorjoined_df['ref_no'].astype(str).str.strip() == "")
            ].copy()
            dup_missing_RRN_df = dup_missing_RRN_df[
                [
                    "TRX Date",
                    "TRX ID",
                    "Merchant Name",
                    "Merchant Reff No.",
                    "Trx Amount",
                    "Auth Code",
                    "Issuer",
                    "Trx Type",
                    "Reff Id",
                    "RRN",
                    "Status",
                    "Acquirer",
                    "Merchant Acquirer",
                    "Tip Amount",
                    "Total Amount",
                    "Result Code",
                    "Merchant Criteria",
                    "Merchant Category Code",
                    "Result Description",
                    "Location",
                    "Switching"
                ]
            ]
            # Convert rrn column to string first
            dup_missing_RRN_df['RRN'] = dup_missing_RRN_df['RRN'].astype(str)
            # sum_interchange_fee for duplicates
            dup_filtered_acq_df = finderrorjoined_df[
                ~(finderrorjoined_df['ref_no'].isna() |
                (finderrorjoined_df['ref_no'].astype(str).str.strip() == ""))
            ]
            dup_filtered_acq_df = dup_filtered_acq_df[
                [
                    "trx_code",
                    "tanggal_trx",
                    "jam_trx",
                    "ref_no",
                    "trace_no",
                    "terminal_id",
                    "merchant_pan",
                    "acquirer",
                    "issuer",
                    "customer_pan",
                    "nominal",
                    "merchant_category",
                    "merchant_criteria",
                    "response_code",
                    "merchant_name",
                    "location",
                    "country",
                    "convenience_fee",
                    "interchange_fee"
                ]
            ]
            dup_filtered_acq_df["interchange_fee"] = pd.to_numeric(dup_filtered_acq_df["interchange_fee"], errors="coerce")
            dup_newdf = dup_filtered_acq_df.copy()

            acq_df_no_rrndup  = acq_df_raw[~acq_df_raw['ref_no'].isin(duplicateNMS['RRN'])]
            nms_df_no_rrndup  = nms_df_raw[~nms_df_raw['RRN'].isin(duplicateNMS['RRN'])]
            joined_df = pd.merge(nms_df_no_rrndup, acq_df_no_rrndup, on="penjoin", how="left", suffixes=("_nms", "_acq"))
            # Select di acq yg gk ada di join
            ref_acq_df_raw = acq_df_raw.copy()
            ref_nms_df_raw = nms_df_raw.copy()
            # Cari ref_no yang tidak ada di joined_df
            missing_ref_no_df = ref_acq_df_raw[~ref_acq_df_raw['ref_no'].isin(joined_df['RRN'])]
            missing_rrn_no_df = ref_nms_df_raw[~ref_nms_df_raw['RRN'].isin(joined_df['ref_no'])]
            # Drop the temporary columns
            missing_ref_no_df = missing_ref_no_df.drop(columns=['penjoin'])
            missing_ref_no_df = missing_ref_no_df.drop(columns=['penjoin2'])
            missing_rrn_no_df = missing_rrn_no_df.drop(columns=['penjoin'])
            # Convert rrn column to string first
            missing_ref_no_df['ref_no'] = missing_ref_no_df['ref_no'].astype(str)
            missing_rrn_no_df['RRN'] = missing_rrn_no_df['RRN'].astype(str)
            print(missing_ref_no_df)
            print("\n=== Joined Data Sample ===")
            print(joined_df.head(20))
            print("\nRows in acq_df:", len(acq_df_raw))
            print("Rows in nms_df:", len(nms_df_raw))
            print("Rows in joined_df:", len(joined_df))
            # sum_interchange_fee
            filtered_acq_df = acq_df_raw[~acq_df_raw['ref_no'].astype(str).isin(missing_ref_no_df['ref_no'].astype(str))].copy()
            filtered_acq_df["interchange_fee"] = pd.to_numeric(filtered_acq_df["interchange_fee"], errors="coerce")
            print("\nRows in missing_ref_no_df:", len(missing_ref_no_df))
            print("Rows in acq_df_raw:", len(acq_df_raw))
            print("Rows in filtered_acq_df:", len(filtered_acq_df))
            newdf = filtered_acq_df.copy()

            beforegroupby = pd.concat([dup_newdf, newdf], ignore_index=True)
            sum = beforegroupby.groupby([
                beforegroupby['merchant_name']
            ]).agg(
                sum_interchange_fee=('interchange_fee', 'sum')
            ).reset_index()
            # combined_missing_refno = pd.concat([dup_missing_ref_no_df, missing_ref_no_df], ignore_index=True)
            combined_missing_RRN = pd.concat([dup_missing_RRN_df, missing_rrn_no_df], ignore_index=True)
         
            # At this point: ask main thread for save path
            self._save_path = None
            self._save_path_event = threading.Event()
            self.root.after(0, self._open_save_dialog)
            # Wait until main thread opens dialog and sets path
            self._save_path_event.wait()

            # If user cancelled save dialog
            if not self._save_path:
                self.root.after(0, lambda: messagebox.showinfo("Cancelled", "Operation cancelled. No file was saved."))
                self.root.after(0, lambda: self.status_label.config(text="Idle"))
                return

            combined_excel_path = self._save_path

            # Write to Excel with two sheets (do the heavy write in worker thread)
            try:
                with pd.ExcelWriter(combined_excel_path, engine='openpyxl') as writer:
                    sum.to_excel(writer, sheet_name='sum_interchange_fee', index=False)
                    missing_ref_no_df.to_excel(writer, sheet_name='suspect_trx', index=False)
                    combined_missing_RRN.to_excel(writer, sheet_name='Data Waste(cut off)', index=False)

                # Step 2: Load workbook and sheet
                wb = load_workbook(combined_excel_path)
                ws = wb['sum_interchange_fee']
                # Step 3: Write label and sum
                ws['D1'] = 'total:'
                ws['E1'] = sum['sum_interchange_fee'].sum()
                # Step 4: Save the workbook
                wb.save(combined_excel_path)
                print(f"✅ Excel file created at {combined_excel_path}")

                # notify user on main thread
                self.root.after(0, lambda: messagebox.showinfo("Success", f"Excel file created at:\n{combined_excel_path}"))
                self.root.after(0, lambda: self.status_label.config(text="Done!"))

            except Exception as e:
                self.root.after(0, lambda e=e: messagebox.showerror("Save Error", f"Failed to save Excel:\n{e}"))
                self.root.after(0, lambda: self.status_label.config(text="Error"))

        except Exception as e:
            self.root.after(0, lambda e=e: messagebox.showerror("Error", f"An unexpected error occurred:\n{e}"))
            self.root.after(0, lambda: self.status_label.config(text="Error"))
        finally:
            # Re-enable run button
            self.root.after(0, lambda: self.run_btn.config(state="normal"))

if __name__ == "__main__":
    root = tk.Tk()
    app = FileUploaderApp(root)
    root.geometry("600x650")
    root.configure(bg="#2b2b2b")
    root.mainloop()
