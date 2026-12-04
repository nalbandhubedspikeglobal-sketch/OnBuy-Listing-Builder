import os, re, sys, json
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinter.scrolledtext import ScrolledText
from openpyxl import load_workbook

APP = "OnBuy Listing Builder"
CFG_DIR = Path(os.environ.get("APPDATA", str(Path.home()))) / "OnBuyListingBuilder"
CFG_FILE = CFG_DIR / "window.json"
APP_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
BUNDLED_TEMPLATE = Path(getattr(sys, "_MEIPASS", APP_DIR)) / "main onbuy file template.xlsx"
if not BUNDLED_TEMPLATE.exists():
    BUNDLED_TEMPLATE = APP_DIR / "main onbuy file template.xlsx"
WORDS = ["One","Two","Three","Four","Five","Six","Seven","Eight","Nine","Ten"]
ALIASES = {
    "sku":"SKU", "productname":"Product_Name", "mainproducttitle":"Product_Name",
    "producttitle":"Product_Name", "description":"Description", "brand":"Brand",
    "categoryid":"Category", "category":"Category", "categorypath":"__category_path__",
    "condition":"Condition", "ean":"EAN / UPC", "eanupc":"EAN / UPC", "upc":"EAN / UPC",
    "price":"Price", "stock":"Stock", "handlingtime":"Handling_Time",
    "shippingtemplateid":"Shipping_Template_Id", "shippingweight":"Shipping Weight (KG)",
    "shippingweightkg":"Shipping Weight (KG)", "warranty":"Warranty (Months)",
    "warrantymonths":"Warranty (Months)", "freereturns":"Free returns",
    "asin":"ASIN", "mpn":"MPN", "rrp":"RRP", "parentgroup":"Parent_Group",
    "variantonename":"Variant_One_Name", "variantonevalue":"Variant_One_Value",
    "varianttwoname":"Variant_Two_Name", "varianttwovalue":"Variant_Two_Value",
    "clothingsize":"Clothing Size", "colour":"Colour", "color":"Colour",
}
for i, word in enumerate(WORDS, 1):
    ALIASES[f"summarypoint{word.lower()}"] = f"Summary_Point_{word}"
    ALIASES[f"summarypoint{i}"] = f"Summary_Point_{word}"
    ALIASES[f"summarypoint{word.lower().replace('one','1')}"] = f"Summary_Point_{word}"
    ALIASES[f"additionalimage{i}"] = f"Additional_images_{word}"
    ALIASES[f"data{i}name"] = f"Data_{word}_Name"
    ALIASES[f"data{i}value"] = f"Data_{word}_Value"
    ALIASES[f"data{i}group"] = f"Data_{word}_Group"
for i, word in enumerate(WORDS[:5], 1):
    ALIASES[f"conditionnote{i}"] = f"Condition_Note_{word}"
for i, word in enumerate(WORDS[:2], 1):
    ALIASES[f"video{word.lower()}"] = f"Video_{word}"
    ALIASES[f"video{word.lower()}name"] = f"Video_{word}_Name"
    ALIASES[f"attachment{word.lower()}"] = f"Attachment_{word}"
    ALIASES[f"attachment{word.lower()}name"] = f"Attachment_{word}_Name"

def norm(s):
    return re.sub(r"[^a-z0-9]", "", str(s).lower())

def parse_details(raw):
    result, current, buf = {}, None, []
    def flush():
        if current and buf:
            value = "\n".join(buf).strip()
            if value: result[current] = value
    for line in raw.replace("\r", "").split("\n"):
        m = re.match(r"^\s*(?:[-*•]\s*)?([^:：=]{2,80})\s*[:：=]\s*(.*)$", line)
        key = norm(m.group(1)) if m else ""
        target = ALIASES.get(key)
        if target:
            flush(); current = target; buf = [m.group(2).strip()] if m.group(2).strip() else []
        elif current and line.strip():
            buf.append(line.strip())
        elif current and not line.strip() and buf:
            buf.append("")
    flush()
    return result

def url_ok(value):
    return bool(re.match(r"^https?://[^\s]+$", value.strip(), re.I))

class App:
    def __init__(self, root):
        self.root = root
        self.root.title(APP)
        self.root.attributes("-topmost", True)
        self.root.minsize(440, 640)
        self.root.geometry(self.load_geometry())
        self.allow_close = False
        self.root.protocol("WM_DELETE_WINDOW", self.ignore_close)
        self.template = tk.StringVar(value=str(BUNDLED_TEMPLATE) if BUNDLED_TEMPLATE.exists() else "")
        self.output = tk.StringVar(value=str(Path.home() / "Documents" / "OnBuy Exports"))
        self.mode = tk.StringVar(value="new")
        self.parsed = {}
        self.category_ids, self.category_paths = set(), {}
        self.make_ui()
        self.load_categories()
        self.root.bind("<Configure>", self.save_geometry_event)

    def load_geometry(self):
        try: return json.loads(CFG_FILE.read_text()).get("geometry", "520x850+1100+80")
        except Exception: return "520x850+1100+80"

    def save_geometry_event(self, event=None):
        if event and event.widget is not self.root: return
        try:
            CFG_DIR.mkdir(parents=True, exist_ok=True)
            CFG_FILE.write_text(json.dumps({"geometry": self.root.geometry()}))
        except Exception: pass

    def ignore_close(self):
        self.status.set("Use the X button inside the app header to close OnBuy Listing Builder.")

    def close_app(self):
        self.allow_close = True
        self.root.destroy()

    def make_ui(self):
        self.root.configure(bg="#f3f5f8")
        style = ttk.Style(); style.theme_use("clam")
        style.configure("TFrame", background="#f3f5f8")
        style.configure("TLabel", background="#f3f5f8", foreground="#1f2937", font=("Segoe UI", 9))
        style.configure("TButton", font=("Segoe UI", 9), padding=7)
        style.configure("Accent.TButton", background="#2563eb", foreground="white", font=("Segoe UI", 9, "bold"))
        header = tk.Frame(self.root, bg="#172554", height=48); header.pack(fill="x"); header.pack_propagate(False)
        tk.Label(header, text="  OnBuy Listing Builder", bg="#172554", fg="white", font=("Segoe UI", 12, "bold")).pack(side="left")
        tk.Button(header, text="—", command=self.root.iconify, bg="#172554", fg="white", bd=0, font=("Segoe UI", 13)).pack(side="right", padx=4)
        tk.Button(header, text="×", command=self.close_app, bg="#172554", fg="white", bd=0, font=("Segoe UI", 17)).pack(side="right", padx=8)
        outer = ttk.Frame(self.root, padding=10); outer.pack(fill="both", expand=True)
        top = ttk.Frame(outer); top.pack(fill="x")
        ttk.Label(top, text="Persistent desktop panel • Always on top").pack(side="left")
        ttk.Button(top, text="Keep on top", command=lambda: self.root.attributes("-topmost", True)).pack(side="right")
        tabs = ttk.Notebook(outer); tabs.pack(fill="both", expand=True, pady=8)
        details_tab, images_tab, export_tab = ttk.Frame(tabs, padding=8), ttk.Frame(tabs, padding=8), ttk.Frame(tabs, padding=8)
        tabs.add(details_tab, text="Product Details"); tabs.add(images_tab, text="Images"); tabs.add(export_tab, text="Template & Export")
        ttk.Label(details_tab, text="PASTE ONBUY PRODUCT DETAILS FROM CHATGPT").pack(anchor="w")
        self.details = ScrolledText(details_tab, wrap="word", font=("Consolas", 9), undo=True)
        self.details.pack(fill="both", expand=True, pady=6)
        row = ttk.Frame(details_tab); row.pack(fill="x")
        ttk.Button(row, text="PREVIEW LISTING", style="Accent.TButton", command=self.preview).pack(side="left")
        ttk.Button(row, text="CLEAR PRODUCT DETAILS", command=lambda: self.details.delete("1.0", "end")).pack(side="right")
        ttk.Label(images_tab, text="PASTE PRODUCT IMAGE URLS – ONE URL PER LINE").pack(anchor="w")
        self.images = ScrolledText(images_tab, wrap="none", font=("Consolas", 9))
        self.images.pack(fill="both", expand=True, pady=6)
        self.image_status = ttk.Label(images_tab, text="0 valid images detected"); self.image_status.pack(anchor="w")
        row = ttk.Frame(images_tab); row.pack(fill="x")
        ttk.Button(row, text="CHECK IMAGE URLS", command=self.check_images).pack(side="left")
        ttk.Button(row, text="CLEAR IMAGE URLS", command=lambda: self.images.delete("1.0", "end")).pack(side="right")
        ttk.Label(export_tab, text="OFFICIAL ONBUY EXCEL TEMPLATE").pack(anchor="w")
        row = ttk.Frame(export_tab); row.pack(fill="x", pady=4)
        ttk.Entry(row, textvariable=self.template).pack(side="left", fill="x", expand=True)
        ttk.Button(row, text="Browse", command=self.choose_template).pack(side="right", padx=(5,0))
        ttk.Label(export_tab, text="Export mode").pack(anchor="w", pady=(12,2))
        ttk.Radiobutton(export_tab, text="Create a new copy of the template", variable=self.mode, value="new").pack(anchor="w")
        ttk.Radiobutton(export_tab, text="Append to an existing OnBuy workbook", variable=self.mode, value="existing").pack(anchor="w")
        ttk.Button(export_tab, text="SELECT EXISTING WORKBOOK", command=self.choose_existing).pack(anchor="w", pady=8)
        ttk.Label(export_tab, text="Output folder").pack(anchor="w", pady=(8,2))
        row = ttk.Frame(export_tab); row.pack(fill="x")
        ttk.Entry(row, textvariable=self.output).pack(side="left", fill="x", expand=True)
        ttk.Button(row, text="Browse", command=self.choose_output).pack(side="right", padx=(5,0))
        ttk.Separator(export_tab).pack(fill="x", pady=10)
        ttk.Button(export_tab, text="GENERATE ONBUY EXCEL", style="Accent.TButton", command=self.generate).pack(fill="x", pady=4)
        ttk.Button(export_tab, text="OPEN OUTPUT FOLDER", command=self.open_output).pack(fill="x", pady=4)
        self.status = tk.StringVar(value="Ready. Click outside or switch apps; the panel stays open.")
        ttk.Label(outer, textvariable=self.status, wraplength=480, foreground="#1d4ed8").pack(fill="x")

    def load_categories(self):
        self.category_ids, self.category_paths = set(), {}
        p = Path(self.template.get())
        if not p.exists(): return
        try:
            wb = load_workbook(p, read_only=True, data_only=True)
            ws = wb["Categories"]
            for row in ws.iter_rows(min_row=3, values_only=True):
                if row[0] is not None and row[1]:
                    cid, path = str(row[0]).strip(), str(row[1]).strip()
                    self.category_ids.add(cid); self.category_paths[norm(path)] = cid
            wb.close()
            self.status.set(f"Loaded {len(self.category_ids):,} official OnBuy categories.")
        except Exception as e:
            self.status.set("Could not read Categories worksheet: " + str(e))

    def choose_template(self):
        p = filedialog.askopenfilename(filetypes=[("Excel workbooks", "*.xlsx")])
        if p: self.template.set(p); self.load_categories()

    def choose_existing(self):
        p = filedialog.askopenfilename(filetypes=[("Excel workbooks", "*.xlsx")])
        if p: self.existing_path = p; self.mode.set("existing"); self.status.set("Existing workbook selected.")

    def choose_output(self):
        p = filedialog.askdirectory()
        if p: self.output.set(p)

    def check_images(self):
        lines = [x.strip() for x in self.images.get("1.0", "end").splitlines() if x.strip()]
        good = [x for x in lines if url_ok(x)]
        bad = len(lines) - len(good)
        self.image_status.config(text=f"{len(good)} valid images detected (maximum 11)." + (f" {bad} invalid lines ignored." if bad else ""))
        return good[:11]

    def collect(self):
        data = parse_details(self.details.get("1.0", "end"))
        urls = self.check_images()
        image_columns = ["Default_Image"] + [f"Additional_images_{w}" for w in WORDS]
        for col in image_columns: data.pop(col, None)
        for i, url in enumerate(urls): data[image_columns[i]] = url
        category_path = data.pop("__category_path__", None)
        if category_path and norm(category_path) in self.category_paths:
            data["Category"] = self.category_paths[norm(category_path)]
        return data, urls

    def validate(self, data):
        required = ["SKU","Product_Name","Description","Default_Image","Brand","Category","Condition","EAN / UPC"]
        missing = [k for k in required if not data.get(k)]
        invalid = bool(data.get("Category")) and str(data["Category"]) not in self.category_ids
        return missing, invalid

    def preview(self):
        self.parsed, urls = self.collect()
        missing, invalid = self.validate(self.parsed)
        win = tk.Toplevel(self.root); win.title("Listing Preview & Validation"); win.geometry("700x620"); win.attributes("-topmost", True)
        tree = ttk.Treeview(win, columns=("field","value"), show="headings")
        tree.heading("field", text="Template field"); tree.heading("value", text="Value")
        tree.column("field", width=220); tree.column("value", width=440)
        tree.pack(fill="both", expand=True, padx=10, pady=10)
        for key, value in self.parsed.items(): tree.insert("", "end", values=(key, str(value)))
        warning = "Missing required: " + (", ".join(missing) if missing else "None")
        warning += "\nInvalid category ID: " + ("Yes" if invalid else "No")
        ttk.Label(win, text=warning, wraplength=660, foreground="#b45309" if missing or invalid else "#15803d").pack(anchor="w", padx=10)
        ttk.Label(win, text="Correct values in the Product Details box, then preview again.").pack(anchor="w", padx=10, pady=6)
        ttk.Button(win, text="Close", command=win.destroy).pack(anchor="e", padx=10, pady=10)
        self.status.set(f"Parsed {len(self.parsed)} fields; {len(missing)} required fields missing; {len(urls)} images detected.")

    def generate(self):
        self.parsed, urls = self.collect()
        if not urls:
            messagebox.showwarning(APP, "Add at least one valid image URL. The first URL becomes Default_Image."); return
        missing, invalid = self.validate(self.parsed)
        if invalid:
            messagebox.showerror(APP, "Category must match an ID in the selected template's Categories worksheet."); return
        if missing and not messagebox.askyesno(APP, "Missing required fields:\n" + ", ".join(missing) + "\n\nGenerate anyway?"): return
        source = getattr(self, "existing_path", None) if self.mode.get() == "existing" else self.template.get()
        if not source or not Path(source).exists():
            messagebox.showerror(APP, "Select the official OnBuy template or an existing workbook."); return
        try:
            wb = load_workbook(source)
            ws = wb["Template"]
            headers = {str(ws.cell(2,c).value): c for c in range(1, ws.max_column+1) if ws.cell(2,c).value is not None}
            row = 3
            while row <= ws.max_row and any(ws.cell(row,c).value is not None for c in range(1, ws.max_column+1)): row += 1
            for key, value in self.parsed.items():
                if key in headers and value is not None: ws.cell(row, headers[key]).value = value
            outdir = Path(self.output.get()); outdir.mkdir(parents=True, exist_ok=True)
            sku = re.sub(r"[^A-Za-z0-9_-]+", "_", str(self.parsed.get("SKU","listing"))).strip("_") or "listing"
            out = outdir / f"OnBuy_{sku}.xlsx"
            suffix = 2
            while out.exists(): out = outdir / f"OnBuy_{sku}_{suffix}.xlsx"; suffix += 1
            wb.save(out); wb.close()
            self.status.set(f"Generated: {out}")
            messagebox.showinfo(APP, f"Workbook generated. Product row: {row}\n\n{out}")
        except Exception as e:
            messagebox.showerror(APP, "Excel generation failed:\n" + str(e))

    def open_output(self):
        p = Path(self.output.get()); p.mkdir(parents=True, exist_ok=True)
        if sys.platform == "win32": os.startfile(str(p))
        else: messagebox.showinfo(APP, str(p))

def main():
    root = tk.Tk()
    App(root)
    root.mainloop()

if __name__ == "__main__":
    main()
