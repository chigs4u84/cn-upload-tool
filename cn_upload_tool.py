"""Scheme CN Upload Generator (desktop tool).

Pick the scheme working file (sheets WORKING + SALE) -> creates
CN_Header_*.xlsx (format 2), CN_Lines_*.xlsx (format 3) and CN_Log_*.xlsx
in the same folder as the input file.
"""
import json
import os
import subprocess
import sys
import tempfile
import threading
import traceback
import urllib.request
import webbrowser
from datetime import date, datetime
try:
    from tkinter import Tk, StringVar, filedialog, messagebox, ttk, END
    from tkinter.scrolledtext import ScrolledText
except ImportError:  # headless test environment
    pass

import openpyxl

try:
    from version import VERSION  # written by the build workflow
except ImportError:
    VERSION = "dev"

APP_NAME = "CN Upload Generator"
REPO = "chigs4u84/cn-upload-tool"
EXE_ASSET = "CNUploadTool.exe"
TODAY = int(date.today().strftime("%Y%m%d"))

# key, label, default, used in
SETTINGS = [
    ("scheme", "Scheme name (Remark)", "", "Header: Comments + JournalMemo"),
    ("docdate", "Doc Date (YYYYMMDD)", TODAY, "Header: DocDate"),
    ("duedate", "Due Date (YYYYMMDD)", TODAY, "Header: DocDueDate"),
    ("taxdate", "Tax Date (YYYYMMDD)", TODAY, "Header: TaxDate"),
    ("doctype", "DocType", "I", "Header"),
    ("utcn", "U_TCN", "", "Header"),
    ("tycdss", "U_IK_TYCDSS", "", "Header"),
    ("origno", "OriginalRefNo", 1, "Header"),
    ("origdate", "OriginalRefDate (YYYYMMDD)", TODAY, "Header"),
    ("startdoc", "Start DocNum", 1, "Header DocNum / Lines ParentKey"),
    ("account", "Account Code", "", "Lines"),
    ("tax_same", "Tax Code - same state", "", "Lines, sale without IGST"),
    ("tax_igst", "Tax Code - other state (IGST)", "", "Lines, sale with IGST - confirm SAP code"),
    ("noinv", "WithoutInventoryMovement", "Y", "Lines"),
    ("qty", "Quantity", 1, "Lines"),
    ("dec", "Price decimals", 2, "Rounding; difference goes to biggest line"),
    ("wh_ovr", "Warehouse override (blank = from branch table)", "", "Header U_WC + Lines WarehouseCode"),
    ("br_ovr", "Branch ID override (blank = from sale)", "", "Header BPLId + Series lookup"),
    ("flag", "Scheme flag in SALE col 'Scheme'", "YES", "Only these sale lines are used"),
]
DATE_KEYS = {"docdate", "duedate", "taxdate", "origdate"}
REQUIRED = ["scheme", "utcn", "tycdss", "account", "tax_same", "tax_igst"]

HDR1 = ["DocNum", "DocType", "DocDate", "DocDueDate", "TaxDate", "CardCode", "Comments", "JournalMemo",
        "Series", "U_WC", "U_TCN", "U_IK_TYCDSS", "BPL_IDAssignedToInvoice", "OriginalRefNo", "OriginalRefDate"]
HDR2 = ["DocNum", "DocType", "DocDate", "DocDueDate", "TaxDate", "CardCode", "Comments", "JrnlMemo",
        "Series", "U_WC", "U_TCN", "U_IK_TYCDSS", "BPLId", "RevRefNo", "RevRefDate"]
LIN1 = ["ParentKey", "LineNum", "ItemCode", "Quantity", "Price", "WarehouseCode", "AccountCode", "TaxCode",
        "WithoutInventoryMovement"]
LIN2 = ["DocNum", "LineNum", "ItemCode", "Quantity", "Price", "WhsCode", "AcctCode", "TaxCode", "NoInvtryMv"]


def settings_path():
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    d = os.path.join(base, "CNUploadTool")
    os.makedirs(d, exist_ok=True)
    return os.path.join(d, "settings.json")


def load_settings():
    vals = {k: d for k, _, d, _ in SETTINGS}
    vals["branches"] = {}
    try:
        with open(settings_path(), encoding="utf-8") as f:
            vals.update(json.load(f))
    except Exception:
        pass
    return vals


def save_settings(vals):
    with open(settings_path(), "w", encoding="utf-8") as f:
        json.dump(vals, f, indent=2)


def typed(v):
    """Keep numbers as numbers (upload templates expect dates/codes as numbers)."""
    s = str(v).strip()
    if s == "":
        return ""
    try:
        f = float(s)
        return int(f) if f.is_integer() else f
    except ValueError:
        return s


def num(v):
    if v is None or isinstance(v, str) and v.strip() == "":
        return 0.0
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def col_index(header, name, sheet, required=True):
    norm = [str(h).strip().upper() if h is not None else "" for h in header]
    try:
        return norm.index(name.upper())
    except ValueError:
        if required:
            raise ValueError(f"Sheet '{sheet}' has no column '{name}'.")
        return None


def find_sheet(wb, name):
    for s in wb.sheetnames:
        if s.strip().upper() == name:
            return wb[s]
    raise ValueError(f"Input file has no sheet '{name}'.")


def read_branch_table(path):
    """Excel/CSV with columns Branch ID, Series, Default Warehouse ID -> {branch: {series, wh}}."""
    if path.lower().endswith(".csv"):
        import csv
        with open(path, encoding="utf-8-sig") as f:
            rows = [r for r in csv.reader(f)]
    else:
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        rows = [list(r) for r in wb.worksheets[0].iter_rows(values_only=True)]
        wb.close()
    rows = [r for r in rows if r and any(c not in (None, "") for c in r)]
    hdr = rows[0]
    cB = col_index(hdr, "Branch ID", "branch table")
    cS = col_index(hdr, "Series", "branch table")
    cW = col_index(hdr, "Default Warehouse ID", "branch table")
    out = {}
    for r in rows[1:]:
        b = typed(r[cB]) if cB < len(r) and r[cB] is not None else ""
        if b == "":
            continue
        out[str(b)] = {"series": typed(r[cS]), "wh": str(r[cW] or "").strip()}
    if not out:
        raise ValueError("Branch table has no rows.")
    return out


def generate(path, cfg, log):
    branch_tbl = {str(k): v for k, v in (cfg.pop("branches", None) or {}).items()}
    if not branch_tbl:
        raise ValueError("Branch table is empty - use 'Import settings...' or 'Import branch table...'.")
    cfg = {k: typed(v) for k, v in cfg.items()}
    missing = [lbl for k, lbl, _, _ in SETTINGS if k in REQUIRED and str(cfg.get(k, "")).strip() == ""]
    if missing:
        raise ValueError("Fill these settings first (or use Import settings):\n- " + "\n- ".join(missing))
    for k in DATE_KEYS:
        if isinstance(cfg[k], str) and cfg[k]:
            raise ValueError(f"Date '{cfg[k]}' must be YYYYMMDD, e.g. {TODAY}")
    dec = int(cfg["dec"] or 2)
    flag = str(cfg["flag"]).strip().upper()

    log("Reading input file ...")
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)

    # ---- WORKING ----
    rows = find_sheet(wb, "WORKING").iter_rows(values_only=True)
    hdr = next(rows)
    cPC = col_index(hdr, "Party Code", "WORKING")
    cCN = col_index(hdr, "CN AMOUNT", "WORKING")
    cPN = col_index(hdr, "Party Name", "WORKING", required=False)
    order, cn_amt, names = [], {}, {}
    blank_formulas = 0
    for r in rows:
        if cPC >= len(r) or r[cPC] is None:
            continue
        pc = str(r[cPC]).strip()
        v = r[cCN] if cCN < len(r) else None
        if v is None:
            blank_formulas += 1
        if pc and num(v) > 0 and pc not in cn_amt:
            cn_amt[pc] = num(v)
            names[pc] = r[cPN] if cPN is not None and cPN < len(r) else ""
            order.append(pc)
    if not order:
        msg = "No party has CN AMOUNT > 0 on WORKING sheet."
        if blank_formulas:
            msg += ("\n\nCN AMOUNT cells look empty - the file was probably not saved in Excel after "
                    "the formulas were filled. Open it in Excel, press Save, then try again.")
        raise ValueError(msg)
    log(f"WORKING: {len(order)} parties with CN > 0, total {sum(cn_amt.values()):,.2f}")

    # ---- SALE ----
    rows = find_sheet(wb, "SALE").iter_rows(values_only=True)
    hdr = next(rows)
    sPC, sIt, sVal, sSch, sBr, sWh, sIG = (col_index(hdr, n, "SALE") for n in
        ["Party Code", "Item No.", "Final taxable Value", "Scheme", "Branch Code", "Warehouse", "IGST"])
    items, branches, wh_of, igst = {}, {}, {}, set()
    nsale = 0
    for r in rows:
        if r is None or sPC >= len(r) or r[sPC] is None:
            continue
        pc = str(r[sPC]).strip()
        if pc not in cn_amt:
            continue
        if flag and str(r[sSch] or "").strip().upper() != flag:
            continue
        nsale += 1
        it = str(r[sIt] or "").strip()
        v = num(r[sVal])
        br = r[sBr]
        br = int(br) if isinstance(br, float) and br.is_integer() else br
        br = str(br).strip() if br is not None else ""
        items.setdefault(pc, {})
        items[pc][it] = items[pc].get(it, 0.0) + v
        branches.setdefault(pc, {})
        branches[pc][br] = branches[pc].get(br, 0.0) + v
        wh_of.setdefault((pc, br), str(r[sWh] or "").strip())
        if num(r[sIG]) != 0:
            igst.add((pc, br))
    wb.close()
    log(f"SALE: {nsale:,} scheme lines used for these parties")

    # ---- build ----
    hdr_rows, line_rows, log_rows = [], [], []
    doc = int(cfg["startdoc"] or 1)
    for pc in order:
        cn = cn_amt[pc]
        if pc not in items:
            log_rows.append(["", pc, names[pc], cn, "", "", "", "", 0, 0, "SKIPPED - no scheme sale lines"])
            continue
        bd = branches[pc]
        best = max(bd, key=bd.get)
        note = f"Billed from {len(bd)} branches - used branch {best}" if len(bd) > 1 else ""
        pos = sorted(((k, v) for k, v in items[pc].items() if v > 0.0001), key=lambda x: x[0].lower())
        tot = sum(v for _, v in pos)
        if not pos or tot <= 0:
            log_rows.append(["", pc, names[pc], cn, "", "", "", "", 0, 0, "SKIPPED - net scheme sale zero/negative"])
            continue
        prices = [round(cn * v / tot, dec) for _, v in pos]
        big = max(range(len(pos)), key=lambda i: pos[i][1])
        prices[big] = round(prices[big] + cn - sum(prices), dec)

        bpl = typed(cfg["br_ovr"]) if str(cfg["br_ovr"]).strip() else typed(best)
        bt = branch_tbl.get(str(bpl))
        if bt is None:
            log_rows.append(["", pc, names[pc], cn, bpl, "", "", "", 0, 0,
                             f"SKIPPED - branch {bpl} not in branch table"])
            continue
        series = bt["series"]
        wh = str(cfg["wh_ovr"]).strip() or bt["wh"]
        tax = cfg["tax_igst"] if (pc, best) in igst else cfg["tax_same"]

        hdr_rows.append([doc, cfg["doctype"], cfg["docdate"], cfg["duedate"], cfg["taxdate"], pc,
                         cfg["scheme"], cfg["scheme"], series, wh, cfg["utcn"], cfg["tycdss"],
                         bpl, cfg["origno"], cfg["origdate"]])
        for j, ((code, _), p) in enumerate(zip(pos, prices)):
            line_rows.append([doc, j, code, cfg["qty"], p, wh, cfg["account"], tax, cfg["noinv"]])
        log_rows.append([doc, pc, names[pc], cn, bpl, series, wh, tax, len(pos), round(sum(prices), dec), note])
        doc += 1

    # ---- write ----
    out_dir = os.path.dirname(os.path.abspath(path))
    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    f_h = os.path.join(out_dir, f"CN_Header_{stamp}.xlsx")
    f_l = os.path.join(out_dir, f"CN_Lines_{stamp}.xlsx")
    f_g = os.path.join(out_dir, f"CN_Log_{stamp}.xlsx")
    write_xlsx(f_h, [HDR1, HDR2], hdr_rows, text_cols={6})
    write_xlsx(f_l, [LIN1, LIN2], line_rows, text_cols={3})
    write_xlsx(f_g, [["DocNum", "Party Code", "Party Name", "CN Amount", "Branch", "Series", "Warehouse", "TaxCode",
                      "Items", "Lines Total", "Note"]], log_rows, text_cols={2})

    ndoc = len(hdr_rows)
    skipped = sum(1 for r in log_rows if str(r[10]).startswith("SKIPPED"))
    multi = sum(1 for r in log_rows if str(r[10]).startswith("Billed"))
    total = sum(r[9] for r in log_rows if r[0] != "")
    log(f"Created {ndoc} CN documents, {len(line_rows):,} lines, total {total:,.2f}")
    if skipped:
        log(f"WARNING: {skipped} parties skipped - see Log file")
    if multi:
        log(f"NOTE: {multi} parties billed from more than one branch - highest-sale branch used")
    log("Saved:\n  " + f_h + "\n  " + f_l + "\n  " + f_g)
    return f_h, f_l, f_g, ndoc


def write_xlsx(fn, headers, rows, text_cols=()):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    for h in headers:
        ws.append(h)
    for r in rows:
        ws.append(r)
    for c in text_cols:
        for cell in ws.iter_cols(min_col=c, max_col=c, min_row=len(headers) + 1):
            for x in cell:
                x.number_format = "@"
    for i, h in enumerate(headers[0], start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = max(10, len(str(h)) + 2)
    wb.save(fn)


def _ver(t):
    try:
        return tuple(int(x) for x in str(t).lstrip("vV").split("."))
    except ValueError:
        return ()


def latest_release():
    req = urllib.request.Request(f"https://api.github.com/repos/{REPO}/releases/latest",
                                 headers={"Accept": "application/vnd.github+json", "User-Agent": "CNUploadTool"})
    with urllib.request.urlopen(req, timeout=8) as r:
        data = json.load(r)
    url = next((a["browser_download_url"] for a in data.get("assets", []) if a["name"] == EXE_ASSET), None)
    return data.get("tag_name", ""), url, data.get("html_url", "")


def self_update(url):
    """Download new exe next to the current one, swap it in after this process exits, restart."""
    exe = sys.executable
    new = exe + ".new"
    urllib.request.urlretrieve(url, new)
    bat = os.path.join(tempfile.gettempdir(), "cn_upload_update.bat")
    with open(bat, "w") as f:
        f.write(f"""@echo off
set n=0
:wait
timeout /t 1 /nobreak >nul
move /y "{new}" "{exe}" >nul 2>&1 && goto done
set /a n+=1
if %n% lss 30 goto wait
exit
:done
start "" "{exe}"
del "%~f0"
""")
    subprocess.Popen(["cmd", "/c", bat], creationflags=0x08000000 | 0x00000008)  # no window, detached


class App:
    def __init__(self, root):
        self.root = root
        root.title(f"{APP_NAME}  v{VERSION}")
        root.geometry("820x700")
        self.vals = load_settings()
        self.vars = {}
        self.branches = dict(self.vals.get("branches") or {})

        top = ttk.Frame(root, padding=10)
        top.pack(fill="x")
        ttk.Label(top, text="Input file (WORKING + SALE):").grid(row=0, column=0, sticky="w")
        self.file_var = StringVar()
        ttk.Entry(top, textvariable=self.file_var, width=70).grid(row=0, column=1, padx=5)
        ttk.Button(top, text="Browse...", command=self.browse).grid(row=0, column=2)

        box = ttk.LabelFrame(root, text="Settings (fixed columns - edit as needed, saved automatically)", padding=10)
        box.pack(fill="x", padx=10)
        for i, (k, label, _, used) in enumerate(SETTINGS):
            ttk.Label(box, text=label).grid(row=i, column=0, sticky="w", pady=1)
            v = StringVar(value=str(self.vals.get(k, "")))
            self.vars[k] = v
            ttk.Entry(box, textvariable=v, width=40).grid(row=i, column=1, sticky="w", padx=5)
            ttk.Label(box, text=used, foreground="#666").grid(row=i, column=2, sticky="w")

        brf = ttk.Frame(root, padding=(10, 5))
        brf.pack(fill="x")
        self.br_lbl = ttk.Label(brf, text="")
        self.br_lbl.pack(side="left")
        ttk.Button(brf, text="Import branch table...", command=self.import_branches).pack(side="left", padx=8)
        self.refresh_br_lbl()

        btns = ttk.Frame(root, padding=10)
        btns.pack(fill="x")
        ttk.Button(btns, text="Set all dates to today", command=self.dates_today).pack(side="left")
        ttk.Button(btns, text="Reset defaults", command=self.reset).pack(side="left", padx=5)
        ttk.Button(btns, text="Import settings...", command=self.import_settings).pack(side="left")
        ttk.Button(btns, text="Export settings...", command=self.export_settings).pack(side="left", padx=5)
        ttk.Button(btns, text="GENERATE UPLOAD FILES", command=self.run).pack(side="right")

        self.out = ScrolledText(root, height=10, font=("Consolas", 9))
        self.out.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        if getattr(sys, "frozen", False) and VERSION != "dev":
            threading.Thread(target=self.check_update, daemon=True).start()

    def check_update(self):
        try:
            tag, url, page = latest_release()
        except Exception:
            return  # offline / blocked - ignore silently
        if url and _ver(tag) > _ver(VERSION):
            self.root.after(0, lambda: self.offer_update(tag, url, page))

    def offer_update(self, tag, url, page):
        if not messagebox.askyesno(APP_NAME, f"New version {tag} available (you have v{VERSION}).\n\nUpdate now?"):
            return
        try:
            self.log(f"Downloading {tag} ...")
            self_update(url)
            self.root.destroy()
            sys.exit(0)
        except Exception as e:
            messagebox.showerror(APP_NAME, f"Auto-update failed ({e}).\nDownload manually from the page that will open.")
            webbrowser.open(page)

    def all_settings(self):
        d = {k: v.get() for k, v in self.vars.items()}
        d["branches"] = self.branches
        return d

    def refresh_br_lbl(self):
        n = len(self.branches)
        self.br_lbl.config(text=f"Branch table (Branch ID -> Series, Warehouse): {n} branches loaded"
                           if n else "Branch table: NOT LOADED - import it", foreground="#000" if n else "#c00")

    def import_branches(self):
        f = filedialog.askopenfilename(title="Branch table (Branch ID, Series, Default Warehouse ID)",
                                       filetypes=[("Excel / CSV", "*.xlsx *.xlsm *.csv")])
        if not f:
            return
        try:
            self.branches = read_branch_table(f)
            save_settings(self.all_settings())
            self.refresh_br_lbl()
            self.log(f"Branch table imported: {len(self.branches)} branches")
        except Exception as e:
            messagebox.showerror(APP_NAME, f"Could not read branch table: {e}")

    def import_settings(self):
        f = filedialog.askopenfilename(title="Import settings", filetypes=[("Settings", "*.json")])
        if not f:
            return
        try:
            with open(f, encoding="utf-8") as fh:
                data = json.load(fh)
            for k, v in data.items():
                if k in self.vars:
                    self.vars[k].set(str(v))
            if data.get("branches"):
                self.branches = {str(k): v for k, v in data["branches"].items()}
                self.refresh_br_lbl()
            save_settings(self.all_settings())
            self.log("Settings imported from " + f)
        except Exception as e:
            messagebox.showerror(APP_NAME, f"Could not read settings file: {e}")

    def export_settings(self):
        f = filedialog.asksaveasfilename(title="Export settings", defaultextension=".json",
                                         filetypes=[("Settings", "*.json")], initialfile="cn_settings.json")
        if f:
            with open(f, "w", encoding="utf-8") as fh:
                json.dump(self.all_settings(), fh, indent=2)
            self.log("Settings exported to " + f)

    def browse(self):
        f = filedialog.askopenfilename(title="Select scheme working file",
                                       filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")])
        if f:
            self.file_var.set(f)

    def dates_today(self):
        for k in DATE_KEYS:
            self.vars[k].set(str(TODAY))

    def reset(self):
        for k, _, d, _ in SETTINGS:
            self.vars[k].set(str(d))

    def log(self, msg):
        self.out.insert(END, msg + "\n")
        self.out.see(END)
        self.root.update_idletasks()

    def run(self):
        path = self.file_var.get().strip()
        if not path or not os.path.isfile(path):
            messagebox.showwarning(APP_NAME, "Select the input Excel file first.")
            return
        cfg = self.all_settings()
        try:
            save_settings(cfg)
        except Exception:
            pass
        self.out.delete("1.0", END)
        self.root.config(cursor="watch")
        try:
            f_h, f_l, f_g, n = generate(path, dict(cfg), self.log)
            messagebox.showinfo(APP_NAME, f"{n} CN documents created.\n\nFiles saved next to the input file.")
            if sys.platform.startswith("win"):
                os.startfile(os.path.dirname(f_h))
        except PermissionError:
            messagebox.showerror(APP_NAME, "Cannot write output - close any open CN_* file in Excel and retry.")
        except ValueError as e:
            self.log("ERROR: " + str(e))
            messagebox.showerror(APP_NAME, str(e))
        except Exception as e:
            self.log(traceback.format_exc())
            messagebox.showerror(APP_NAME, f"Unexpected error: {e}")
        finally:
            self.root.config(cursor="")


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "--cli":  # test mode: --cli input.xlsx [settings.json]
        c = {k: d for k, _, d, _ in SETTINGS}
        if len(sys.argv) > 3:
            c.update(json.load(open(sys.argv[3], encoding="utf-8")))
        generate(sys.argv[2], c, print)
    else:
        root = Tk()
        App(root)
        root.mainloop()
