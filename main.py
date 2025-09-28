# sbpi_industry_log.py
import os
import pandas as pd
from datetime import datetime
import tkinter as tk
from tkinter import ttk, messagebox
from tkinter.filedialog import asksaveasfilename
from PIL import Image, ImageTk
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

DATAFILE = "industry_log.xlsx"
COLUMNS = ["Date","Vehicle","Driver","Item","Type","Quantity","Rate",
            "Total","GST%","CGST","SGST","IGST","TransportCharge","GrandTotal","Supplier","Notes","Time"]

def ensure_datafile():
    if os.path.exists(DATAFILE):
        try:
            df = pd.read_excel(DATAFILE, engine='openpyxl')
            for c in COLUMNS:
                if c not in df.columns:
                    df[c] = ""
            return df.reindex(columns=COLUMNS)
        except Exception:
            return pd.DataFrame(columns=COLUMNS)
    else:
        df = pd.DataFrame(columns=COLUMNS)
        df.to_excel(DATAFILE, index=False, engine='openpyxl')
        return df

class SBPIApp:
    def __init__(self, root):
        self.root = root
        self.root.title("SBPI Industry Log")
        self.df = ensure_datafile()


        # Header
        header_frame = ttk.Frame(root)
        header_frame.pack(fill="x", padx=10, pady=5)
        try:
            logo_path = r"C:\\Users\\lenovo\\OneDrive\\Documents\\sbpi-industry-log\\LOGO.jpeg"
            if os.path.exists(logo_path):
                logo_image = Image.open(logo_path)
                target_height = 60
                aspect_ratio = logo_image.width / logo_image.height
                target_width = int(target_height * aspect_ratio)
                logo_image = logo_image.resize((target_width, target_height), Image.Resampling.LANCZOS)
                self.logo_photo = ImageTk.PhotoImage(logo_image)
                logo_label = ttk.Label(header_frame, image=self.logo_photo)
                logo_label.pack(side="left", padx=(0, 20))
        except Exception:
            pass

        ttk.Label(header_frame, text="SBPI Industry Log",
                  font=("Segoe UI", 20, "bold"), foreground="black").pack(side="left", padx=10)

        self.root.option_add("*Font", ("Segoe UI", 11))
        self.root.configure(bg='#f0f0f0')
        self.root.geometry("1200x700")
        self.root.minsize(1000, 600)

        # Center the window
        self.root.update_idletasks()
        w = self.root.winfo_width()
        h = self.root.winfo_height()
        x = (self.root.winfo_screenwidth() // 2) - (w // 2)
        y = (self.root.winfo_screenheight() // 2) - (h // 2)
        self.root.geometry(f"{w}x{h}+{x}+{y}")

        # Style for notebook tabs
        style = ttk.Style()
        style.configure('TNotebook.Tab', padding=[15,8], font=('Segoe UI', 11, 'bold'), relief='raised', borderwidth=2)
        style.configure("Treeview.Heading", font=('Segoe UI', 10, 'bold'))
        style.configure("Treeview", font=('Segoe UI', 10))

        self.status = tk.StringVar(value="Ready")

        # Notebook tabs
        notebook_frame = tk.Frame(self.root, bg='#e0e0e0', bd=2, relief='solid', highlightcolor='black', highlightthickness=2)
        self.notebook = ttk.Notebook(notebook_frame)
        self.entry_tab_in = ttk.Frame(self.notebook)
        self.entry_tab_out = ttk.Frame(self.notebook)
        self.view_tab = ttk.Frame(self.notebook)
        self.summary_tab = ttk.Frame(self.notebook)

        self.notebook.add(self.entry_tab_out, text="Entry (Out)")
        self.notebook.add(self.entry_tab_in, text="Entry (In)")
        self.notebook.add(self.view_tab, text="View")
        self.notebook.add(self.summary_tab, text="Summary")
        self.notebook.pack(fill="both", expand=True)
        notebook_frame.pack(fill="both", expand=True)

        # Build tabs
        self._build_entry_tab(self.entry_tab_in, "In")
        self._build_entry_tab(self.entry_tab_out, "Out")
        self._build_view_tab()
        self._build_summary_tab()

        # Status bar
        ttk.Label(self.root, textvariable=self.status, relief="sunken", anchor="w").pack(fill="x", side="bottom")

        self.root.focus_force()
        self.root.lift()

    # ---------------- Entry Tab ----------------
    def _build_entry_tab(self, tab, entry_type="In"):
        main_hframe = ttk.Frame(tab)
        main_hframe.pack(fill="both", expand=True, padx=10, pady=10)

        paned = ttk.PanedWindow(main_hframe, orient=tk.HORIZONTAL)
        paned.pack(fill="both", expand=True)

        # Left: form
        frm = ttk.Frame(paned, width=720)
        frm.pack_propagate(False)
        paned.add(frm, weight=7)

        pad = {'padx': 8, 'pady': 5}
        var_date = tk.StringVar(value=datetime.now().strftime("%d/%m/%Y"))
        var_vehicle = tk.StringVar()
        var_driver = tk.StringVar()
        var_category = tk.StringVar(value="Plywood")
        var_total = tk.StringVar(value="0")
        var_gst = tk.StringVar(value="18")
        var_cgst = tk.StringVar(value="0")
        var_sgst = tk.StringVar(value="0")
        var_igst = tk.StringVar(value="0")
        var_grand = tk.StringVar(value="0")
        var_supplier = tk.StringVar()
        var_notes = tk.StringVar()
        var_transport = tk.StringVar(value="0")

        # Subproducts frame
        r = 0
        ttk.Label(frm, text="Date").grid(row=r, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=var_date, width=25).grid(row=r, column=1, **pad)

        r += 1
        ttk.Label(frm, text="Vehicle").grid(row=r, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=var_vehicle, width=25).grid(row=r, column=1, **pad)

        r += 1
        ttk.Label(frm, text="Driver").grid(row=r, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=var_driver, width=25).grid(row=r, column=1, **pad)

        r += 1
        ttk.Label(frm, text="Product Category").grid(row=r, column=0, sticky="w", **pad)
        cat_frame = ttk.Frame(frm)
        cat_frame.grid(row=r, column=1, sticky="w", **pad)
        ttk.Radiobutton(cat_frame, text="Plywoods", variable=var_category, value="Plywood").pack(side="left", padx=4)
        ttk.Radiobutton(cat_frame, text="Pallets", variable=var_category, value="Pallets").pack(side="left", padx=4)

        r += 1
        product_frame = ttk.LabelFrame(frm, text="Subproducts (Name | Qty | Rate)", padding=5)
        product_frame.grid(row=r, column=0, columnspan=2, sticky="ew", **pad)

        # Keep product entries as list of tuples (name_entry, qty_entry, rate_entry)
        product_entries = []

        def add_product_row(default_name="Enter subproduct name", default_qty="0", default_rate="0"):
            row = ttk.Frame(product_frame)
            row.pack(fill="x", pady=2)
            name_entry = ttk.Entry(row, width=30)
            name_entry.pack(side="left", padx=2)
            name_entry.insert(0, default_name)

            qty_entry = ttk.Entry(row, width=8)
            qty_entry.pack(side="left", padx=2)
            qty_entry.insert(0, default_qty)

            rate_entry = ttk.Entry(row, width=10)
            rate_entry.pack(side="left", padx=2)
            rate_entry.insert(0, default_rate)

            def remove_row():
                try:
                    product_entries.remove((name_entry, qty_entry, rate_entry))
                except ValueError:
                    pass
                row.destroy()

            ttk.Button(row, text="×", width=3, command=remove_row).pack(side="left", padx=6)
            product_entries.append((name_entry, qty_entry, rate_entry))

        # Add an initial row
        add_product_row()

        ttk.Button(product_frame, text="+ Add Subproduct", command=add_product_row).pack(pady=6)

        def calculate_totals():
            total_cost = 0.0
            total_qty = 0.0
            for name_entry, qty_entry, rate_entry in product_entries:
                try:
                    q = float(qty_entry.get() or 0)
                except Exception:
                    q = 0.0
                try:
                    r = float(rate_entry.get() or 0)
                except Exception:
                    r = 0.0
                total_cost += q * r
                total_qty += q
            var_total.set(f"{total_cost:.2f}")
            # Calculate GST breakdown based on manual CGST/SGST/IGST or GST% if user wants auto
            try:
                gst_pct = float(var_gst.get() or 0)
            except Exception:
                gst_pct = 0.0
            # If user hasn't entered CGST/SGST/IGST manually, auto-calc for display
            if float(var_cgst.get() or 0) == 0 and float(var_sgst.get() or 0) == 0 and float(var_igst.get() or 0) == 0:
                cgst_val = sgst_val = total_cost * (gst_pct / 2) / 100
                igst_val = 0.0
                var_cgst.set(f"{cgst_val:.2f}")
                var_sgst.set(f"{sgst_val:.2f}")
                var_igst.set(f"{igst_val:.2f}")
            transport = float(var_transport.get() or 0)
            grand = total_cost + float(var_cgst.get() or 0) + float(var_sgst.get() or 0) + float(var_igst.get() or 0) + transport
            var_grand.set(f"{grand:.2f}")

        r += 1
        ttk.Label(frm, text="Total (₹)").grid(row=r, column=0, sticky="w", **pad)
        ttk.Label(frm, textvariable=var_total).grid(row=r, column=1, sticky="w", **pad)

        r += 1
        ttk.Button(frm, text="Calculate Totals", command=calculate_totals).grid(row=r, column=0, columnspan=2, pady=6)

        r += 1
        ttk.Label(frm, text="GST (%)").grid(row=r, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=var_gst, width=12).grid(row=r, column=1, sticky="w", **pad)

        r += 1
        ttk.Label(frm, text="CGST (₹)").grid(row=r, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=var_cgst, width=20).grid(row=r, column=1, sticky="w", **pad)

        r += 1
        ttk.Label(frm, text="SGST (₹)").grid(row=r, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=var_sgst, width=20).grid(row=r, column=1, sticky="w", **pad)

        r += 1
        ttk.Label(frm, text="IGST (₹)").grid(row=r, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=var_igst, width=20).grid(row=r, column=1, sticky="w", **pad)

        r += 1
        ttk.Label(frm, text="Grand Total (₹)").grid(row=r, column=0, sticky="w", **pad)
        ttk.Label(frm, textvariable=var_grand, foreground="black").grid(row=r, column=1, sticky="w", **pad)

        r += 1
        supplier_label = "Supplied to" if entry_type == "Out" else "Supplier"
        ttk.Label(frm, text=supplier_label).grid(row=r, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=var_supplier, width=30).grid(row=r, column=1, sticky="w", **pad)

        r += 1
        ttk.Label(frm, text="Notes").grid(row=r, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=var_notes, width=40).grid(row=r, column=1, sticky="w", **pad)

        r += 1
        ttk.Label(frm, text="Transportation Charge (₹)").grid(row=r, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=var_transport, width=20).grid(row=r, column=1, sticky="w", **pad)

        r += 1
        def get_var(v):
            try:
                return v.get()
            except Exception:
                return v

        ttk.Button(frm, text="Save Transaction",
                    command=lambda: self.save_transaction(
                        get_var(var_date), get_var(var_vehicle), get_var(var_driver), get_var(var_category),
                        entry_type, list(product_entries), get_var(var_gst),
                        get_var(var_cgst), get_var(var_sgst), get_var(var_igst), get_var(var_transport), get_var(var_grand),
                        get_var(var_supplier), get_var(var_notes)
                    )).grid(row=r, column=0, columnspan=2, pady=10)

        # Right: Today's summary
        summary_frame = ttk.LabelFrame(paned, text="Today's Summary", padding=8, width=300)
        summary_frame.pack_propagate(False)
        paned.add(summary_frame, weight=3)

        self.daily_count_var = tk.StringVar(value="0")
        self.daily_total_var = tk.StringVar(value="₹0")
        self.daily_gst_var = tk.StringVar(value="₹0")
        self.daily_cgst_var = tk.StringVar(value="₹0")
        self.daily_sgst_var = tk.StringVar(value="₹0")
        self.daily_igst_var = tk.StringVar(value="₹0")

        ttk.Label(summary_frame, text=f"Date: {datetime.now().strftime('%d/%m/%Y')}", font=("Segoe UI", 11, "bold")).pack(anchor="w", pady=(4,8))
        ttk.Label(summary_frame, text="Total Records:").pack(anchor="w")
        ttk.Label(summary_frame, textvariable=self.daily_count_var, font=("Segoe UI", 11, "bold")).pack(anchor="w")
        ttk.Label(summary_frame, text="Total Value:").pack(anchor="w", pady=(6,0))
        ttk.Label(summary_frame, textvariable=self.daily_total_var, font=("Segoe UI", 11, "bold"), foreground="black").pack(anchor="w")
        ttk.Label(summary_frame, text="Total GST:").pack(anchor="w", pady=(6,0))
        ttk.Label(summary_frame, textvariable=self.daily_gst_var, font=("Segoe UI", 11, "bold")).pack(anchor="w")

        ttk.Button(summary_frame, text="Refresh", command=lambda: self.update_daily_summary(entry_type)).pack(pady=10)

    # ---------------- Save Transaction ----------------
    def save_transaction(self, date, vehicle, driver, category, ttype,
                           product_entries, gst, cgst, sgst, igst, transport, grand, supplier, notes):
        def safe_float(v, default=0.0):
            try:
                return float(str(v).replace('₹', '').replace(',', '').strip())
            except Exception:
                return default

        try:
            # Parse date to YYYY-MM-DD
            try:
                d = datetime.strptime(date, "%d/%m/%Y")
                date = d.strftime("%Y-%m-%d")
            except:
                pass
            g = safe_float(gst)
            now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            new_rows = []
            total_cost = 0.0
            total_qty = 0.0
            for name_entry, qty_entry, rate_entry in product_entries:
                product_name = name_entry.get().strip() if hasattr(name_entry, "get") else str(name_entry).strip()
                if not product_name or product_name == "Enter subproduct name":
                    continue
                q = safe_float(qty_entry.get() if hasattr(qty_entry, "get") else qty_entry)
                r = safe_float(rate_entry.get() if hasattr(rate_entry, "get") else rate_entry)
                tot = q * r
                total_cost += tot
                total_qty += q
                cgst_val = sgst_val = tot * (g/2)/100
                igst_val = 0.0
                g_total = tot + cgst_val + sgst_val + igst_val
                transport_val = safe_float(transport)
                grand_total = g_total + transport_val
                row = {
                    "Date": date,
                    "Vehicle": vehicle,
                    "Driver": driver,
                    "Item": f"{category} - {product_name}",
                    "Type": ttype,
                    "Quantity": q,
                    "Rate": r,
                    "Total": tot,
                    "GST%": g,
                    "CGST": cgst_val,
                    "SGST": sgst_val,
                    "IGST": igst_val,
                    "TransportCharge": transport_val,
                    "GrandTotal": grand_total,
                    "Supplier": supplier,
                    "Notes": notes,
                    "Time": now
                }
                new_rows.append(row)

            if not new_rows:
                messagebox.showwarning("No Products", "Please enter at least one valid subproduct.")
                return

            df = ensure_datafile()
            df = pd.concat([df, pd.DataFrame(new_rows)], ignore_index=True)
            # Ensure numeric columns are numeric
            for col in ["Quantity", "Rate", "Total", "GST%", "CGST", "SGST", "IGST", "GrandTotal"]:
                if col in df.columns:
                    df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
            df.to_excel(DATAFILE, index=False, engine='openpyxl')
            self.df = ensure_datafile()
            # Update daily summary and view
            self.update_daily_summary(ttype)
            self.update_view_summary()
            messagebox.showinfo("Success", f"Saved {len(new_rows)} item(s). Total Qty: {total_qty}, Total Cost: ₹{total_cost:,.2f}")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save transaction: {str(e)}")

    # ---------------- View Tab ----------------
    def _build_view_tab(self):
        frm = self.view_tab

        # Filters
        filter_frame = ttk.LabelFrame(frm, text="Filters", padding=8)
        filter_frame.pack(fill="x", padx=6, pady=6)
        ttk.Label(filter_frame, text="Start Date (dd/mm/yyyy):").pack(side="left", padx=4)
        self.start_date_var = tk.StringVar()
        self.start_date_entry = ttk.Entry(filter_frame, textvariable=self.start_date_var, width=14)
        self.start_date_entry.pack(side="left", padx=4)
        ttk.Label(filter_frame, text="End Date (dd/mm/yyyy):").pack(side="left", padx=4)
        self.end_date_var = tk.StringVar()
        self.end_date_entry = ttk.Entry(filter_frame, textvariable=self.end_date_var, width=14)
        self.end_date_entry.pack(side="left", padx=4)
        ttk.Label(filter_frame, text="Type:").pack(side="left", padx=4)
        self.type_var = tk.StringVar()
        ttk.Combobox(filter_frame, textvariable=self.type_var, values=["","In","Out"], width=5).pack(side="left", padx=4)
        ttk.Label(filter_frame, text="Supplier:").pack(side="left", padx=4)
        self.supplier_var = tk.StringVar()
        self.supplier_entry = ttk.Entry(filter_frame, textvariable=self.supplier_var, width=15)
        self.supplier_entry.pack(side="left", padx=4)
        ttk.Button(filter_frame, text="Download Filtered Data", command=self.download_filtered_data).pack(side="left", padx=8)

        # Summary Frame
        summary_frame = ttk.LabelFrame(frm, text="Transaction Summary", padding=8)
        summary_frame.pack(fill="x", padx=6, pady=4)
        self.view_count_var = tk.StringVar(value="0")
        self.view_in_count_var = tk.StringVar(value="0")
        self.view_out_count_var = tk.StringVar(value="0")
        self.view_total_var = tk.StringVar(value="₹0")
        self.view_in_total_var = tk.StringVar(value="₹0")
        self.view_out_total_var = tk.StringVar(value="₹0")
        self.view_cgst_var = tk.StringVar(value="₹0")
        self.view_sgst_var = tk.StringVar(value="₹0")
        self.view_igst_var = tk.StringVar(value="₹0")
        self.view_gst_var = tk.StringVar(value="₹0")

        def add_summary(label, var, col):
            ttk.Label(summary_frame, text=label).grid(row=0, column=col*2, sticky="w", padx=6)
            ttk.Label(summary_frame, textvariable=var).grid(row=0, column=col*2+1, sticky="e", padx=6)

        add_summary("Total Transactions:", self.view_count_var, 0)
        add_summary("Total Value:", self.view_total_var, 1)
        add_summary("Total GST:", self.view_gst_var, 2)

        # Treeview
        cols = ["Date","Supplier","Vehicle","Driver","Item","Type","Quantity","Rate","Total","GST%","CGST","SGST","IGST","TransportCharge","GrandTotal","Time"]
        self.view_tree = ttk.Treeview(frm, columns=cols, show="headings", height=18)
        for c in cols:
            self.view_tree.heading(c, text=c)
            # Hide Time column (last) by making it narrow
            if c == "Time":
                self.view_tree.column(c, width=0, stretch=False)
            else:
                self.view_tree.column(c, width=120, anchor="center")
        self.view_tree.pack(fill="both", expand=True, padx=6, pady=6)

        # Buttons
        btn_frame = ttk.Frame(frm)
        btn_frame.pack(fill="x", padx=6, pady=(0,8))
        ttk.Button(btn_frame, text="Edit Selected", command=self.edit_transaction).pack(side="left", padx=6)
        ttk.Button(btn_frame, text="Delete Selected", command=self.delete_transaction).pack(side="left", padx=6)
        ttk.Button(btn_frame, text="Refresh", command=self.update_view_summary).pack(side="left", padx=6)

        # Populate
        self.update_view_summary()

    def update_view_summary(self):
        def format_currency(val):
            try:
                return f"₹{float(val):,.2f}"
            except Exception:
                return "₹0"
        df = ensure_datafile()
        start = self.start_date_var.get().strip() if hasattr(self, 'start_date_var') else ''
        end = self.end_date_var.get().strip() if hasattr(self, 'end_date_var') else ''
        if start:
            try:
                start_parsed = datetime.strptime(start, "%d/%m/%Y").strftime("%Y-%m-%d")
                df = df[df['Date'] >= start_parsed]
            except Exception:
                pass
        if end:
            try:
                end_parsed = datetime.strptime(end, "%d/%m/%Y").strftime("%Y-%m-%d")
                df = df[df['Date'] <= end_parsed]
            except Exception:
                pass
        if hasattr(self, 'type_var') and self.type_var.get():
            df = df[df['Type'] == self.type_var.get()]
        if hasattr(self, 'supplier_var') and self.supplier_var.get():
            df = df[df['Supplier'].str.contains(self.supplier_var.get(), case=False, na=False)]

        # Clear tree
        for r in self.view_tree.get_children():
            self.view_tree.delete(r)

        # Insert rows
        try:
            df_sorted = df.copy()
            # Ensure Time is string
            df_sorted['Time'] = df_sorted['Time'].astype(str)
            # Show up to 1000 records
            for _, row in df_sorted.iterrows():
                date_str = str(row.get("Date",""))
                if date_str:
                    try:
                        from datetime import datetime
                        d = datetime.strptime(date_str, "%Y-%m-%d")
                        date_str = d.strftime("%d/%m/%Y")
                    except:
                        pass
                values = [
                    date_str,
                    str(row.get("Supplier","")),
                    str(row.get("Vehicle","")),
                    str(row.get("Driver","")),
                    str(row.get("Item","")),
                    str(row.get("Type","")),
                    str(row.get("Quantity","")),
                    str(row.get("Rate","")),
                    f"{row.get('Total', '')}",
                    str(row.get("GST%","")),
                    f"{row.get('CGST','')}",
                    f"{row.get('SGST','')}",
                    f"{row.get('IGST','')}",
                    f"{row.get('TransportCharge','')}",
                    f"{row.get('GrandTotal','')}",
                    str(row.get("Time",""))
                ]
                self.view_tree.insert("", "end", values=values)
        except Exception:
            pass

        # Summaries
        total_count = len(df)
        in_count = len(df[df['Type'] == 'In']) if 'Type' in df else 0
        out_count = len(df[df['Type'] == 'Out']) if 'Type' in df else 0
        total = pd.to_numeric(df['Total'], errors='coerce').fillna(0).sum() if not df.empty else 0
        total_in = pd.to_numeric(df[df['Type']=="In"]['Total'], errors='coerce').fillna(0).sum() if 'Type' in df else 0
        total_out = pd.to_numeric(df[df['Type']=="Out"]['Total'], errors='coerce').fillna(0).sum() if 'Type' in df else 0
        cgst = pd.to_numeric(df['CGST'], errors='coerce').fillna(0).sum() if 'CGST' in df else 0
        sgst = pd.to_numeric(df['SGST'], errors='coerce').fillna(0).sum() if 'SGST' in df else 0
        igst = pd.to_numeric(df['IGST'], errors='coerce').fillna(0).sum() if 'IGST' in df else 0
        total_gst = cgst + sgst + igst

        self.view_count_var.set(str(total_count))
        self.view_in_count_var.set(str(in_count))
        self.view_out_count_var.set(str(out_count))
        self.view_total_var.set(format_currency(total))
        self.view_in_total_var.set(format_currency(total_in))
        self.view_out_total_var.set(format_currency(total_out))
        self.view_cgst_var.set(format_currency(cgst))
        self.view_sgst_var.set(format_currency(sgst))
        self.view_igst_var.set(format_currency(igst))
        self.view_gst_var.set(format_currency(total_gst))

    def download_filtered_data(self):
        # Export the currently filtered dataset
        start = self.start_date_var.get().strip()
        end = self.end_date_var.get().strip()
        ttype = self.type_var.get().strip() if hasattr(self, 'type_var') else ''
        supplier = self.supplier_var.get().strip() if hasattr(self, 'supplier_var') else ''
        try:
            df = ensure_datafile()
            if start:
                try:
                    start_parsed = datetime.strptime(start, "%d/%m/%Y").strftime("%Y-%m-%d")
                    df = df[df['Date'] >= start_parsed]
                except:
                    pass
            if end:
                try:
                    end_parsed = datetime.strptime(end, "%d/%m/%Y").strftime("%Y-%m-%d")
                    df = df[df['Date'] <= end_parsed]
                except:
                    pass
            if ttype:
                df = df[df['Type'] == ttype]
            if supplier:
                df = df[df['Supplier'].str.contains(supplier, case=False, na=False)]
            if df.empty:
                messagebox.showinfo("No Data", "No records found for the selected filters.")
                return
            file_path = asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel Files", "*.xlsx"), ("CSV Files", "*.csv")])
            if not file_path:
                return
            if file_path.lower().endswith(".csv"):
                df.to_csv(file_path, index=False)
            else:
                df.to_excel(file_path, index=False, engine='openpyxl')
            messagebox.showinfo("Export Successful", f"Data exported to {file_path}")
        except Exception as e:
            messagebox.showerror("Export Error", str(e))

    # ---------------- Edit / Delete ----------------
    def edit_transaction(self):
        selected = self.view_tree.selection()
        if not selected:
            messagebox.showwarning("No Selection", "Please select a transaction to edit.")
            return
        vals = self.view_tree.item(selected[0])['values']
        if not vals or len(vals) < 15:
            messagebox.showerror("Error", "Selected row does not contain expected data.")
            return
        time_str = str(vals[-1])
        df = ensure_datafile()
        match_mask = df['Time'].astype(str) == time_str
        if not match_mask.any():
            # Try loose matching on Date+Vehicle+Item if Time missing
            alt_mask = (df['Date'].astype(str) == str(vals[0])) & (df['Vehicle'].astype(str) == str(vals[1])) & (df['Item'].astype(str) == str(vals[3]))
            if not alt_mask.any():
                messagebox.showerror("Error", "Could not locate the original record in file.")
                return
            idx = alt_mask.idxmax()
        else:
            idx = match_mask.idxmax()

        row = df.loc[idx]

        # Build edit window
        edit = tk.Toplevel(self.root)
        edit.title("Edit Transaction")
        edit.grab_set()
        pad = {'padx':5, 'pady':4}

        var_date = tk.StringVar(value=str(row.get("Date","")))
        var_vehicle = tk.StringVar(value=str(row.get("Vehicle","")))
        var_driver = tk.StringVar(value=str(row.get("Driver","")))
        var_item = tk.StringVar(value=str(row.get("Item","")).split(" - ",1)[-1])
        var_type = tk.StringVar(value=str(row.get("Type","")))
        var_qty = tk.StringVar(value=str(row.get("Quantity","")))
        var_rate = tk.StringVar(value=str(row.get("Rate","")))
        var_gst = tk.StringVar(value=str(row.get("GST%","")))
        var_cgst = tk.StringVar(value=str(row.get("CGST","")))
        var_sgst = tk.StringVar(value=str(row.get("SGST","")))
        var_igst = tk.StringVar(value=str(row.get("IGST","")))
        var_transport = tk.StringVar(value=str(row.get("TransportCharge","")))
        var_supplier = tk.StringVar(value=str(row.get("Supplier","")))
        var_notes = tk.StringVar(value=str(row.get("Notes","")))

        ttk.Label(edit, text="Date (YYYY-MM-DD):").grid(row=0, column=0, **pad)
        ttk.Entry(edit, textvariable=var_date).grid(row=0, column=1, **pad)
        ttk.Label(edit, text="Vehicle:").grid(row=1, column=0, **pad)
        ttk.Entry(edit, textvariable=var_vehicle).grid(row=1, column=1, **pad)
        ttk.Label(edit, text="Driver:").grid(row=2, column=0, **pad)
        ttk.Entry(edit, textvariable=var_driver).grid(row=2, column=1, **pad)
        ttk.Label(edit, text="Item Name:").grid(row=3, column=0, **pad)
        ttk.Entry(edit, textvariable=var_item).grid(row=3, column=1, **pad)
        ttk.Label(edit, text="Type:").grid(row=4, column=0, **pad)
        ttk.Combobox(edit, textvariable=var_type, values=["In","Out"]).grid(row=4, column=1, **pad)
        ttk.Label(edit, text="Quantity:").grid(row=5, column=0, **pad)
        ttk.Entry(edit, textvariable=var_qty).grid(row=5, column=1, **pad)
        ttk.Label(edit, text="Rate:").grid(row=6, column=0, **pad)
        ttk.Entry(edit, textvariable=var_rate).grid(row=6, column=1, **pad)
        ttk.Label(edit, text="GST %:").grid(row=7, column=0, **pad)
        ttk.Entry(edit, textvariable=var_gst).grid(row=7, column=1, **pad)
        ttk.Label(edit, text="CGST:").grid(row=8, column=0, **pad)
        ttk.Entry(edit, textvariable=var_cgst).grid(row=8, column=1, **pad)
        ttk.Label(edit, text="SGST:").grid(row=9, column=0, **pad)
        ttk.Entry(edit, textvariable=var_sgst).grid(row=9, column=1, **pad)
        ttk.Label(edit, text="IGST:").grid(row=10, column=0, **pad)
        ttk.Entry(edit, textvariable=var_igst).grid(row=10, column=1, **pad)
        ttk.Label(edit, text="Transport Charge:").grid(row=11, column=0, **pad)
        ttk.Entry(edit, textvariable=var_transport).grid(row=11, column=1, **pad)
        ttk.Label(edit, text="Supplier:").grid(row=12, column=0, **pad)
        ttk.Entry(edit, textvariable=var_supplier).grid(row=12, column=1, **pad)
        ttk.Label(edit, text="Notes:").grid(row=13, column=0, **pad)
        ttk.Entry(edit, textvariable=var_notes).grid(row=13, column=1, **pad)

        def save_edit():
            try:
                # Safe numeric parse
                def sf(v):
                    try:
                        return float(str(v).replace('₹','').replace(',','').strip())
                    except Exception:
                        return 0.0
                qty = sf(var_qty.get())
                rate = sf(var_rate.get())
                gst_pct = sf(var_gst.get())
                cgst_v = sf(var_cgst.get())
                sgst_v = sf(var_sgst.get())
                igst_v = sf(var_igst.get())
                transport_v = sf(var_transport.get())
                total = qty * rate
                # If GST parts are zero, derive from gst_pct
                if cgst_v == 0 and sgst_v == 0 and igst_v == 0:
                    cgst_v = sgst_v = total * (gst_pct/2)/100
                    igst_v = 0.0
                grand = total + cgst_v + sgst_v + igst_v + transport_v
                # Update DataFrame
                df = ensure_datafile()
                df.at[idx, 'Date'] = var_date.get().strip()
                df.at[idx, 'Vehicle'] = var_vehicle.get().strip()
                df.at[idx, 'Driver'] = var_driver.get().strip()
                # Keep category prefix if existed
                old_item = str(df.at[idx, 'Item'])
                if " - " in old_item:
                    prefix = old_item.split(" - ",1)[0]
                    df.at[idx, 'Item'] = f"{prefix} - {var_item.get().strip()}"
                else:
                    df.at[idx, 'Item'] = var_item.get().strip()
                df.at[idx, 'Type'] = var_type.get().strip()
                df.at[idx, 'Quantity'] = qty
                df.at[idx, 'Rate'] = rate
                df.at[idx, 'Total'] = total
                df.at[idx, 'GST%'] = gst_pct
                df.at[idx, 'CGST'] = cgst_v
                df.at[idx, 'SGST'] = sgst_v
                df.at[idx, 'IGST'] = igst_v
                df.at[idx, 'TransportCharge'] = transport_v
                df.at[idx, 'GrandTotal'] = grand
                df.at[idx, 'Supplier'] = var_supplier.get().strip()
                df.at[idx, 'Notes'] = var_notes.get().strip()
                df.at[idx, 'Time'] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                df.to_excel(DATAFILE, index=False, engine='openpyxl')
                self.df = ensure_datafile()
                edit.destroy()
                self.update_view_summary()
                self.update_summary()
                messagebox.showinfo("Success", "Transaction updated successfully.")
            except Exception as e:
                messagebox.showerror("Error", f"Failed to save edit: {str(e)}")

        btnf = ttk.Frame(edit)
        btnf.grid(row=14, column=0, columnspan=2, pady=8)
        ttk.Button(btnf, text="Save Changes", command=save_edit).pack(side="left", padx=6)
        ttk.Button(btnf, text="Cancel", command=edit.destroy).pack(side="left", padx=6)

        # Center window
        edit.update_idletasks()
        w = edit.winfo_width()
        h = edit.winfo_height()
        x = (edit.winfo_screenwidth() // 2) - (w // 2)
        y = (edit.winfo_screenheight() // 2) - (h // 2)
        edit.geometry(f"{w}x{h}+{x}+{y}")

    def delete_transaction(self):
        selected = self.view_tree.selection()
        if not selected:
            messagebox.showwarning("No Selection", "Please select a transaction to delete.")
            return
        vals = self.view_tree.item(selected[0])['values']
        if not vals or len(vals) < 15:
            messagebox.showerror("Error", "Selected row does not contain expected data.")
            return
        time_str = str(vals[-1])
        df = ensure_datafile()
        match_mask = df['Time'].astype(str) == time_str
        if not match_mask.any():
            alt_mask = (df['Date'].astype(str) == str(vals[0])) & (df['Vehicle'].astype(str) == str(vals[1])) & (df['Item'].astype(str) == str(vals[3]))
            match_mask = alt_mask
            if not match_mask.any():
                messagebox.showerror("Error", "Could not locate the original record in file.")
                return
        if not messagebox.askyesno("Confirm Delete", "Are you sure you want to delete the selected transaction?"):
            return
        try:
            df = ensure_datafile()
            df = df[~match_mask]
            df.to_excel(DATAFILE, index=False, engine='openpyxl')
            self.df = ensure_datafile()
            self.update_view_summary()
            self.update_summary()
            messagebox.showinfo("Success", "Transaction deleted.")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to delete: {str(e)}")

    # ---------------- Summary Tab ----------------
    def _build_summary_tab(self):
        frm = self.summary_tab
        pad = {'padx':8, 'pady':6}
        ttk.Label(frm, text="Summary Dashboard", font=("Segoe UI", 14, "bold")).pack(anchor="w", **pad)
        self.lbl_total_records = ttk.Label(frm, text="Total Records: 0")
        self.lbl_total_records.pack(anchor="w", **pad)
        self.lbl_in_value = ttk.Label(frm, text="Total In Value (₹): 0")
        self.lbl_in_value.pack(anchor="w", **pad)
        self.lbl_out_value = ttk.Label(frm, text="Total Out Value (₹): 0")
        self.lbl_out_value.pack(anchor="w", **pad)
        self.lbl_total_gst = ttk.Label(frm, text="Total GST Collected (₹): 0")
        self.lbl_total_gst.pack(anchor="w", **pad)
        ttk.Button(frm, text="Refresh Summary", command=self.update_summary).pack(anchor="w", **pad)

        # Chart frame
        self.chart_frame = ttk.LabelFrame(frm, text="Graphical Summary", padding=8)
        self.chart_frame.pack(fill="both", expand=True, **pad)

        # Initial fill
        self.update_summary()

    def update_summary(self):
        df = ensure_datafile()
        total_records = len(df)
        in_value = df[df['Type']=="In"]['GrandTotal'].sum() if 'Type' in df and 'GrandTotal' in df else 0
        out_value = df[df['Type']=="Out"]['GrandTotal'].sum() if 'Type' in df and 'GrandTotal' in df else 0
        cgst = df['CGST'].sum() if 'CGST' in df else 0
        sgst = df['SGST'].sum() if 'SGST' in df else 0
        igst = df['IGST'].sum() if 'IGST' in df else 0
        total_gst = cgst + sgst + igst
        self.lbl_total_records.config(text=f"Total Records: {total_records}")
        self.lbl_in_value.config(text=f"Total In Value (₹): {round(in_value,2)}")
        self.lbl_out_value.config(text=f"Total Out Value (₹): {round(out_value,2)}")
        self.lbl_total_gst.config(text=f"Total GST Collected (₹): {round(total_gst,2)}")

        # Update chart
        if hasattr(self, 'canvas'):
            self.canvas.get_tk_widget().destroy()
        fig = plt.Figure(figsize=(5,4), dpi=100)
        fig.patch.set_facecolor('#f0f0f0')
        ax = fig.add_subplot(111)
        ax.bar(['In', 'Out'], [in_value, out_value], color=['green', 'red'])
        ax.set_title('In vs Out Values')
        ax.set_ylabel('Value (₹)')
        ax.set_facecolor('#ffffff')
        self.canvas = FigureCanvasTkAgg(fig, master=self.chart_frame)
        self.canvas.get_tk_widget().pack(fill="both", expand=True)
        self.canvas.draw()

        self.status.set("Summary updated")

    def update_daily_summary(self, entry_type):
        today = datetime.now().strftime("%Y-%m-%d")
        df = ensure_datafile()
        if 'Date' in df:
            df_today = df[(df['Date'] == today) & (df['Type'] == entry_type)]
        else:
            df_today = pd.DataFrame()
        self.daily_count_var.set(str(len(df_today)))
        total = pd.to_numeric(df_today['Total'], errors='coerce').fillna(0).sum() if not df_today.empty else 0
        cgst = pd.to_numeric(df_today['CGST'], errors='coerce').fillna(0).sum() if 'CGST' in df_today else 0
        sgst = pd.to_numeric(df_today['SGST'], errors='coerce').fillna(0).sum() if 'SGST' in df_today else 0
        igst = pd.to_numeric(df_today['IGST'], errors='coerce').fillna(0).sum() if 'IGST' in df_today else 0
        total_gst = cgst + sgst + igst
        self.daily_total_var.set(f"₹{total:,.2f}")
        self.daily_cgst_var.set(f"₹{cgst:,.2f}")
        self.daily_sgst_var.set(f"₹{sgst:,.2f}")
        self.daily_igst_var.set(f"₹{igst:,.2f}")
        self.daily_gst_var.set(f"₹{total_gst:,.2f}")

from opening_page import OpeningPage

if __name__ == "__main__":
    opening_root = tk.Tk()
    def on_proceed():
        main_root = tk.Tk()
        app = SBPIApp(main_root)
        main_root.mainloop()
    opening_app = OpeningPage(opening_root, on_proceed)
    opening_root.mainloop()
