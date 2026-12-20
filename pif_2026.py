import argparse
import glob
import os
import shutil
import sys
import tempfile
import threading
import time
import warnings
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta

import pandas as pd

warnings.filterwarnings("ignore", message="Could not infer format")

# -------------------- FOLDER PATH --------------------
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
    bundled_dir = getattr(sys, "_MEIPASS", BASE_DIR)
    external_data_dir = os.path.join(BASE_DIR, "data")
    bundled_data_dir = os.path.join(bundled_dir, "data")
    FOLDER_PATH = (
        external_data_dir
        if os.path.isdir(external_data_dir)
        else bundled_data_dir
    )
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
    FOLDER_PATH = os.path.join(BASE_DIR, "data")

# -------------------- CONSTANTS --------------------
ADDED_COLUMNS = [
    "FIELD RESULT",
    "FIELD RESULT DATE",
    "POUT DATE",
    "SUB STATUS",
    "POUT / ACTIVE",
    "DISPO STATUS",
    "DISPO SUB-STATUS",
    "CURED/CANCEL",
    "PROCESS COUNT",
    "PAYMENT REMARKS",
    "TAGGED",
    "TAGGED TO",
    "PRINTED",
    "FIELD MAN",
]

VISITED_RESULTS = {"POS", "POS W/C", "PTP", "TP", "NEG"}

# Columns na gagawing date format sa Excel
EXCEL_DATE_COLUMNS = {"AUTOFIELD DATE", "ENDO DATE", "FIELD RESULT DATE", "POUT DATE"}
# Columns na gagawing number format sa Excel
EXCEL_AMOUNT_COLUMNS = {"OB", "AMOUNT DUE"}

EXCEL_DATE_FORMAT = "mm/dd/yyyy"
EXCEL_AMOUNT_FORMAT = "#,##0.00"
EXCEL_FONT_SIZE = 9

REF_NAMES = ["REFERENCE CODE", "REFERENCE", "REF"]

# Lookup files (name -> filename pattern)
LOOKUP_PATTERNS = {
    "field_result": "FIELD RESULT 2026*",
    "pullout": "PULLOUT 2026*",
    "masterlist": "MASTERLIST 2026*",
    "criteria": "CRITERIA 2026*",
    "payment": "PAYMENT 2026*",
    "tagged": "NEW VRP ACCOUNTS FOR TAG_RELEASED WITH PIF_JOREM*",
    "printed": "NEW VRP ACCOUNTS FOR TAG_PRINTED WITH PIF_JOREM*",
    "fieldman": "fieldman*",
}

WRITE_CHUNK_ROWS = 50_000


# -------------------- HELPERS --------------------
def blank_mask(s, none_is_blank=True):
    """Vectorized: True where value is NaN/NaT or blank text (and 'NONE' if enabled)."""
    mask = s.isna()
    if not pd.api.types.is_datetime64_any_dtype(s):
        text = s.astype(str).str.strip()
        if none_is_blank:
            mask = mask | text.str.upper().isin({"", "NONE"})
        else:
            mask = mask | text.eq("")
    return mask


def find_column(df, possible_names):
    df_cols_clean = {str(col).strip().upper(): col for col in df.columns}
    for name in possible_names:
        name_clean = name.strip().upper()
        if name_clean in df_cols_clean:
            return df_cols_clean[name_clean]
    return None


def _fix_sci(value):
    try:
        return f"{float(value):.0f}"
    except ValueError:
        return value


def normalize_ref_series(s):
    """Vectorized normalization of reference codes (handles 1.23E+12 style values)."""
    s = s.astype(str).str.strip().str.upper()
    s = s.str.replace(r"\.0$", "", regex=True)
    s = s.replace({"NAN": "", "NONE": ""})
    sci_mask = s.str.contains(r"E[+-]", regex=True)
    if sci_mask.any():
        s = s.copy()
        s.loc[sci_mask] = s[sci_mask].map(_fix_sci)
    return s


def make_lookup(keys, values):
    """Series usable with .map(); duplicate keys -> last one wins (same as dict(zip()))."""
    s = pd.Series(values.to_numpy(), index=pd.Index(keys.to_numpy()))
    return s[~s.index.duplicated(keep="last")]


def upper_or_nan(s):
    return s.astype(str).str.upper().where(s.notna())


# -------------------- FILE LOADING (PARALLEL) --------------------
def load_file(path):
    if path.lower().endswith(".csv"):
        for enc in ["utf-8", "latin1", "iso-8859-1", "cp1252"]:
            try:
                return pd.read_csv(path, encoding=enc, dtype=str)
            except Exception:
                continue
        return None
    try:
        return pd.read_excel(path, sheet_name=0, dtype=str, engine="calamine")
    except Exception:
        try:
            return pd.read_excel(path, sheet_name=0, dtype=str)
        except Exception:
            return None


def find_and_load(pattern):
    for d in [FOLDER_PATH, BASE_DIR]:
        if not os.path.isdir(d):
            continue
        files = glob.glob(os.path.join(d, pattern))
        files = [
            f for f in files
            if f.lower().endswith((".xlsx", ".xls", ".csv"))
            and not os.path.basename(f).startswith("~$")
        ]
        if files:
            path = max(files, key=os.path.getmtime)  # newest file wins
            return load_file(path), path
    return None, None


def load_everything(source_path, on_done=None):
    """Read the main file and all lookup files at the same time."""
    tasks = {"main": lambda: (load_file(source_path), source_path)}
    for name, pattern in LOOKUP_PATTERNS.items():
        tasks[name] = (lambda p=pattern: find_and_load(p))

    results = {}
    workers = min(len(tasks), (os.cpu_count() or 4) + 2)
    with ThreadPoolExecutor(max_workers=workers) as pool:
        futures = {pool.submit(fn): name for name, fn in tasks.items()}
        for fut in as_completed(futures):
            name = futures[fut]
            try:
                results[name] = fut.result()
            except Exception:
                results[name] = (None, None)
            if on_done is not None:
                on_done(name, len(results), len(tasks))
    return results


# -------------------- PROCESSOR --------------------
class ProcessingCancelled(Exception):
    pass


def process_dataframe(df, lookups=None, cancel_event=None, progress_callback=None, log=print):
    def report(percent, message):
        if progress_callback is not None:
            progress_callback(percent, message)

    def check_cancel():
        if cancel_event is not None and cancel_event.is_set():
            raise ProcessingCancelled()

    if lookups is None:
        lookups = {name: find_and_load(pat)[0] for name, pat in LOOKUP_PATTERNS.items()}

    report(5, "Preparing input columns...")
    check_cancel()
    df = df.reset_index(drop=True)

    for col in ADDED_COLUMNS:
        if col not in df.columns:
            df[col] = ""

    has_ch = "CH CODE" in df.columns
    if has_ch:
        ch_strip = df["CH CODE"].astype(str).str.strip()
        ch_upper = ch_strip.str.upper()

    # ========== LOOKUP 1: FIELD RESULT 2026 ==========
    report(8, "Applying Field Result lookup...")
    check_cancel()
    lookup_df = lookups.get("field_result")
    if lookup_df is not None:
        try:
            ref_main = find_column(df, REF_NAMES)
            ref_lk = find_column(lookup_df, REF_NAMES)
            status_col = find_column(lookup_df, ["STATUS"])
            sub_col = find_column(lookup_df, ["SUB STATUS", "SUBSTATUS"])
            date_col = find_column(lookup_df, ["DATE"])

            if all([ref_main, ref_lk, status_col, sub_col, date_col]):
                sub = lookup_df[[ref_lk, status_col, sub_col, date_col]].copy()
                sub[ref_lk] = sub[ref_lk].astype(str).str.strip()
                sub = sub.drop_duplicates(subset=[ref_lk], keep="first").set_index(ref_lk)
                keys = df[ref_main].astype(str).str.strip()
                df[ref_main] = keys
                for target, src in (
                    ("FIELD RESULT", status_col),
                    ("SUB STATUS", sub_col),
                    ("FIELD RESULT DATE", date_col),
                ):
                    current = df[target]
                    empty = current.isna() | current.astype(str).str.strip().eq("")
                    df[target] = current.mask(empty, keys.map(sub[src]))
        except Exception as e:
            log(f"[WARN] FIELD RESULT lookup skipped: {e}")
    else:
        log("[WARN] FIELD RESULT 2026 file not found - lookup skipped.")
    report(18, "Field Result lookup complete.")

    # ========== LOOKUP 2: POUT DATE ==========
    report(18, "Applying Pullout lookup...")
    check_cancel()
    if has_ch:
        pullout_df = lookups.get("pullout")
        if pullout_df is not None:
            try:
                ch_col = find_column(pullout_df, ["CH CODE", "CHCODE", "CH"])
                pout_col = find_column(pullout_df, ["POUT DATE", "POUTDATE", "PULLOUT DATE", "DATE"])
                if ch_col and pout_col:
                    pout_lookup = make_lookup(
                        pullout_df[ch_col].astype(str).str.strip(),
                        pd.to_datetime(pullout_df[pout_col], errors="coerce"),
                    )
                    df["POUT DATE"] = ch_strip.map(pout_lookup)
            except Exception as e:
                log(f"[WARN] PULLOUT lookup skipped: {e}")
        else:
            log("[WARN] PULLOUT 2026 file not found - lookup skipped.")
    report(28, "Pullout lookup complete.")

    # Blank/NaT -> "ACTIVE" (text; Excel ignores date format for text)
    pout_blank = blank_mask(df["POUT DATE"], none_is_blank=False)
    df["POUT DATE"] = df["POUT DATE"].astype(object).mask(pout_blank, "ACTIVE")

    # ========== LOOKUP 3: MASTERLIST 2026 ==========
    report(28, "Applying Masterlist lookup...")
    check_cancel()
    if has_ch:
        masterlist_df = lookups.get("masterlist")
        if masterlist_df is not None:
            try:
                ch_col = find_column(masterlist_df, ["CH CODE", "CHCODE", "CH"])
                remarks_col = find_column(masterlist_df, ["ACCOUNT REMARKS", "REMARKS", "REMARK"])
                last_status_col = find_column(masterlist_df, ["LAST STATUS", "STATUS"])
                last_substatus_col = find_column(
                    masterlist_df, ["LAST SUBSTATUS", "SUB STATUS", "SUBSTATUS"]
                )

                if last_status_col is None and len(masterlist_df.columns) > 7:
                    last_status_col = masterlist_df.columns[7]
                if last_substatus_col is None and len(masterlist_df.columns) > 8:
                    last_substatus_col = masterlist_df.columns[8]
                if remarks_col is None and len(masterlist_df.columns) > 10:
                    remarks_col = masterlist_df.columns[10]

                if ch_col:
                    master_keys = masterlist_df[ch_col].astype(str).str.strip()
                    for target, src in (
                        ("POUT / ACTIVE", remarks_col),
                        ("DISPO STATUS", last_status_col),
                        ("DISPO SUB-STATUS", last_substatus_col),
                    ):
                        if src:
                            lk = make_lookup(master_keys, upper_or_nan(masterlist_df[src]))
                            df[target] = ch_strip.map(lk).fillna(df[target])
            except Exception as e:
                log(f"[WARN] MASTERLIST lookup skipped: {e}")
        else:
            log("[WARN] MASTERLIST 2026 file not found - lookup skipped.")

    # ========== LOOKUP 4: CURED/CANCEL ==========
    report(42, "Applying Criteria lookup...")
    check_cancel()
    criteria_df = lookups.get("criteria")
    df["CURED/CANCEL"] = "0"
    if criteria_df is not None:
        try:
            c_status = find_column(criteria_df, ["DISPO STATUS", "STATUS"])
            c_sub = find_column(
                criteria_df, ["DISPO SUB-STATUS", "DISPO SUB STATUS", "SUB STATUS", "SUBSTATUS"]
            )
            c_result = find_column(criteria_df, ["REMARKS", "RESULT"])
            if c_status and c_sub and c_result:
                sep = "\x1f"
                c_keys = (
                    criteria_df[c_status].astype(str).str.strip().str.upper()
                    + sep
                    + criteria_df[c_sub].astype(str).str.strip().str.upper()
                )
                c_values = criteria_df[c_result].fillna(0).astype(str).str.strip()
                lk = make_lookup(c_keys, c_values)
                main_keys = (
                    df["DISPO STATUS"].astype(str).str.strip().str.upper()
                    + sep
                    + df["DISPO SUB-STATUS"].astype(str).str.strip().str.upper()
                )
                df["CURED/CANCEL"] = main_keys.map(lk).fillna("0")
        except Exception as e:
            log(f"[WARN] CRITERIA lookup skipped: {e}")
    else:
        log("[WARN] CRITERIA 2026 file not found - lookup skipped.")

    report(48, "Applying status and date updates...")
    existing_cols = [c for c in df.columns if c not in ADDED_COLUMNS]
    ordered_cols = existing_cols + [c for c in ADDED_COLUMNS if c in df.columns]
    df = df[ordered_cols]

    # ---- Convert DATE columns to datetime (para ma-format ng Excel) ----
    for col in ["FIELD RESULT DATE", "AUTOFIELD DATE", "ENDO DATE"]:
        if col in df.columns:
            try:
                df[col] = pd.to_datetime(df[col], errors="coerce")
            except Exception:
                pass

    # ---- Uppercase (except REFERENCE CODE, dates, at amounts) ----
    preserve_cols = {
        "REFERENCE CODE", "OB", "AMOUNT DUE",
        "FIELD RESULT DATE", "AUTOFIELD DATE", "ENDO DATE", "POUT DATE",
    }
    for col in df.select_dtypes(include=["object", "string"]).columns:
        if col not in preserve_cols:
            df[col] = df[col].where(df[col].notna(), "").astype(str).str.upper()

    # ---- OB / AMOUNT DUE -> numeric ----
    for col in ["OB", "AMOUNT DUE"]:
        if col in df.columns:
            cleaned = df[col].astype(str).str.replace(r"[₱,]", "", regex=True).str.strip()
            df[col] = pd.to_numeric(cleaned, errors="coerce")

    # PROCESS COUNT from UNIQ
    uniq_column = find_column(df, ["UNIQ"])
    if uniq_column:
        df["PROCESS COUNT"] = (
            df.groupby(uniq_column, dropna=False).cumcount() + 1
        ).astype("int64")

    # PULLOUT handling
    pullout = df["POUT / ACTIVE"].astype(str).str.strip().str.upper().eq("PULLOUT")
    if pullout.any():
        df["FIELD RESULT DATE"] = df["FIELD RESULT DATE"].astype(object)
        for col, default_value in {
            "FIELD RESULT": "RETURNS",
            "FIELD RESULT DATE": "PULLOUT",
            "SUB STATUS": "PULLOUT",
        }.items():
            sub = df.loc[pullout, col]
            idx = sub.index[blank_mask(sub)]
            df.loc[idx, col] = default_value

    # Reference code not found in FIELD RESULT 2026 (still blank, not pullout)
    # -> NO RESULT / PENDING / PENDING
    df["FIELD RESULT DATE"] = df["FIELD RESULT DATE"].astype(object)
    for col, default_value in {
        "FIELD RESULT": "NO RESULT",
        "FIELD RESULT DATE": "PENDING",
        "SUB STATUS": "PENDING",
    }.items():
        df.loc[blank_mask(df[col]), col] = default_value

    cured =df["CURED/CANCEL"].astype(str).str.strip().str.upper().eq("CURED")
    no_result = df["FIELD RESULT"].astype(str).str.strip().str.upper().eq("NO RESULT")
    df.loc[cured & no_result, "FIELD RESULT"] = "CANCEL"
    report(58, "Status and date updates complete.")

    # ========== LOOKUP 5: PAYMENT REMARKS ==========
    report(58, "Applying Payment lookup...")
    check_cancel()
    df["PAYMENT REMARKS"] = "No Payment"
    payment_df = lookups.get("payment")
    if payment_df is not None and has_ch:
        try:
            card_col = find_column(payment_df, ["CARD NO.", "CARD NO", "CARD NUMBER", "CH CODE"])
            if card_col:
                payment_keys = set(
                    payment_df[card_col].dropna().astype(str).str.strip().str.upper()
                )
                df.loc[ch_upper.isin(payment_keys), "PAYMENT REMARKS"] = "Payment"
        except Exception as e:
            log(f"[WARN] PAYMENT lookup skipped: {e}")
    elif payment_df is None:
        log("[WARN] PAYMENT 2026 file not found - lookup skipped.")
    report(68, "Payment lookup complete.")

    # ========== VISITED + REF ==========
    field_result_upper = df["FIELD RESULT"].astype(str).str.strip().str.upper()
    visited_mask = field_result_upper.isin(VISITED_RESULTS)

    main_ref_col = find_column(df, REF_NAMES)
    if main_ref_col:
        main_ref_values = normalize_ref_series(df[main_ref_col])
    else:
        main_ref_values = pd.Series([""] * len(df), index=df.index)

    # ========== LOOKUP 6: TAGGED ==========
    report(70, "Applying Tagged Accounts lookup...")
    check_cancel()
    df["TAGGED"] = "UNTAGGED"
    df["TAGGED TO"] = ""
    tagged_df = lookups.get("tagged")
    if tagged_df is not None and main_ref_col:
        try:
            t_ref = find_column(tagged_df, REF_NAMES)
            released_to_col = find_column(tagged_df, ["RELEASED TO"])
            if t_ref and released_to_col:
                rows = pd.DataFrame({
                    "REF": normalize_ref_series(tagged_df[t_ref]),
                    "TO": tagged_df[released_to_col].fillna("").astype(str).str.strip(),
                })
                rows = rows[(rows["REF"] != "") & (rows["TO"] != "")]
                rows = rows.drop_duplicates(subset=["REF"], keep="first")
                lk = pd.Series(rows["TO"].to_numpy(), index=rows["REF"].to_numpy())
                df["TAGGED TO"] = main_ref_values.map(lk).fillna("").str.upper()

            t_clean = find_column(tagged_df, ["CLEANED REF CODE"])
            if t_clean:
                tagged_keys = set(normalize_ref_series(tagged_df[t_clean]).tolist())
                tagged_keys.discard("")
                df.loc[main_ref_values.isin(tagged_keys), "TAGGED"] = "TAGGED"
        except Exception as e:
            log(f"[WARN] TAGGED lookup skipped: {e}")
    elif tagged_df is None:
        log("[WARN] NEW VRP ... RELEASED file not found - lookup skipped.")
    df.loc[visited_mask, "TAGGED"] = "TAGGED"

    # FIELD RESULT may have changed (CURED + NO RESULT -> CANCEL), so recompute
    is_cancel = df["FIELD RESULT"].astype(str).str.strip().str.upper().eq("CANCEL")
    cancelled_with_date_mask = pd.Series(False, index=df.index)
    if is_cancel.any():
        date_col_values = df.loc[is_cancel, "FIELD RESULT DATE"]
        pending = date_col_values.astype(str).str.strip().str.upper().eq("PENDING")
        has_date = ~(blank_mask(date_col_values) | pending)
        cancelled_with_date_mask.loc[is_cancel] = has_date.to_numpy()
    df.loc[cancelled_with_date_mask, "TAGGED"] = "TAGGED"

    # ========== LOOKUP 7: PRINTED ==========
    report(80, "Applying Printed Accounts lookup...")
    check_cancel()
    df["PRINTED"] = "NOT PRINTED"
    printed_df = lookups.get("printed")
    if printed_df is not None and main_ref_col:
        try:
            printed_ref_col = find_column(printed_df, ["CLEANED REPORT"])
            if printed_ref_col:
                printed_keys = set(normalize_ref_series(printed_df[printed_ref_col]).tolist())
                printed_keys.discard("")
                df.loc[main_ref_values.isin(printed_keys), "PRINTED"] = "PRINTED"
        except Exception as e:
            log(f"[WARN] PRINTED lookup skipped: {e}")
    elif printed_df is None:
        log("[WARN] NEW VRP ... PRINTED file not found - lookup skipped.")
    df.loc[visited_mask, "PRINTED"] = "PRINTED"
    df.loc[cancelled_with_date_mask, "PRINTED"] = "PRINTED"
    tagged_mask = df["TAGGED"].astype(str).str.strip().str.upper().eq("TAGGED")
    df.loc[tagged_mask, "PRINTED"] = "PRINTED"

    # ========== LOOKUP 8: FIELD MAN ==========
    report(88, "Applying Field Man lookup...")
    check_cancel()
    df["FIELD MAN"] = "UNKNOWN"
    fieldman_df = lookups.get("fieldman")
    if fieldman_df is not None and main_ref_col:
        try:
            fm_ref_col = find_column(fieldman_df, [
                "REF_CODE", "REFERENCE CODE", "REFERECE CODE",
                "REF CODE", "REF NO", "REF#", "REF",
            ])
            fm_name_col = find_column(fieldman_df, [
                "FIELD_MAN", "FIELD MAN", "FIELDMAN", "FIELD NAME",
                "FIELD_REP", "REP NAME", "REP", "NAME",
            ])
            if fm_ref_col and fm_name_col:
                fm = pd.DataFrame({
                    "REF": normalize_ref_series(fieldman_df[fm_ref_col]),
                    "NAME": fieldman_df[fm_name_col].fillna("UNKNOWN").astype(str).str.strip().str.upper(),
                })
                fm = fm[fm["REF"] != ""].drop_duplicates(subset=["REF"])
                lk = pd.Series(fm["NAME"].to_numpy(), index=fm["REF"].to_numpy())
                df["FIELD MAN"] = main_ref_values.map(lk).fillna("UNKNOWN")
        except Exception as e:
            log(f"[WARN] FIELD MAN lookup skipped: {e}")
    elif fieldman_df is None:
        log("[WARN] fieldman file not found - lookup skipped.")

    # TAGGED TO blank pero may FIELD MAN -> gamitin ang FIELD MAN
    tagged_to_blank = df["TAGGED TO"].astype(str).str.strip().eq("")
    has_field_man = ~df["FIELD MAN"].astype(str).str.strip().str.upper().isin({"", "UNKNOWN"})
    df.loc[tagged_to_blank & has_field_man, "TAGGED TO"] = df["FIELD MAN"]

    check_cancel()
    report(95, "All lookups and row updates complete.")
    return df


def find_main_file():
    for folder in [FOLDER_PATH, BASE_DIR]:
        if not os.path.isdir(folder):
            continue
        files = glob.glob(os.path.join(folder, "PIF MONITORING 2026*"))
        files = [
            p for p in files
            if p.lower().endswith((".xlsx", ".xls"))
            and not os.path.basename(p).startswith("~$")
        ]
        if files:
            return max(files, key=os.path.getmtime)
    return None


# -------------------- EXCEL WRITER (xlsxwriter) --------------------
def write_excel(df, path, progress_callback=None):
    """
    Fast export with xlsxwriter. Number formats are set per column (not per cell):
      - AUTOFIELD DATE, ENDO DATE, FIELD RESULT DATE, POUT DATE -> MM/DD/YYYY
      - OB, AMOUNT DUE -> #,##0.00
    """
    sheet = "PIF 2026"
    rows = len(df)
    with pd.ExcelWriter(
        path,
        engine="xlsxwriter",
        engine_kwargs={"options": {"default_format_properties": {"font_size": EXCEL_FONT_SIZE}}},
        datetime_format=EXCEL_DATE_FORMAT,
        date_format=EXCEL_DATE_FORMAT,
    ) as writer:
        if rows == 0:
            df.to_excel(writer, index=False, sheet_name=sheet)
        else:
            for start in range(0, rows, WRITE_CHUNK_ROWS):
                end = min(start + WRITE_CHUNK_ROWS, rows)
                df.iloc[start:end].to_excel(
                    writer,
                    index=False,
                    sheet_name=sheet,
                    startrow=start + (1 if start else 0),
                    header=(start == 0),
                )
                if progress_callback is not None:
                    progress_callback(
                        round(90 * end / rows),
                        f"Writing workbook rows {end:,}/{rows:,}...",
                    )

        worksheet = writer.sheets[sheet]
        amount_format = writer.book.add_format({"num_format": EXCEL_AMOUNT_FORMAT})
        for idx, col in enumerate(df.columns):
            if str(col).strip().upper() in EXCEL_AMOUNT_COLUMNS:
                worksheet.set_column(idx, idx, None, amount_format)

        if progress_callback is not None:
            progress_callback(95, "Finalizing workbook...")
    if progress_callback is not None:
        progress_callback(100, "Workbook written.")


def save_as_xlsb(xlsx_path, out_path):
    try:
        import win32com.client as win32
    except ImportError as error:
        raise RuntimeError(
            "XLSB export requires Microsoft Excel and the pywin32 package."
        ) from error

    excel = None
    workbook = None
    try:
        excel = win32.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False
        excel.EnableEvents = False
        workbook = excel.Workbooks.Open(os.path.abspath(xlsx_path), 0, True)
        if os.path.exists(out_path):
            os.remove(out_path)
        workbook.SaveAs(os.path.abspath(out_path), FileFormat=50)
    except Exception as error:
        raise RuntimeError(
            "Microsoft Excel is required to export XLSB files "
            "(and the output file must not be open). "
            f"Details: {error}"
        ) from error
    finally:
        if workbook is not None:
            try:
                workbook.Close(SaveChanges=False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass


def extract_accounts(df, mode):
    """Return filtered account list for export.
    mode: 'payment' | 'active' | 'payment_active'
    """
    if df is None or df.empty:
        return pd.DataFrame()

    df = df.copy()
    mode = (mode or "").strip().lower()
    payment_mask = df["PAYMENT REMARKS"].astype(str).str.strip().str.upper() == "PAYMENT"
    active_mask = df["POUT / ACTIVE"].astype(str).str.strip().str.upper() == "ACTIVE"

    if mode == "payment":
        return df[payment_mask].copy()
    if mode == "active":
        return df[active_mask].copy()
    if mode == "payment_active":
        return df[payment_mask & active_mask].copy()
    return df.copy()


# -------------------- CONSOLE UI --------------------
def _enable_ansi():
    if not sys.stdout.isatty():
        return False
    if os.name != "nt":
        return True
    try:
        import ctypes
        kernel32 = ctypes.windll.kernel32
        handle = kernel32.GetStdHandle(-11)
        mode = ctypes.c_uint32()
        if not kernel32.GetConsoleMode(handle, ctypes.byref(mode)):
            return False
        return bool(kernel32.SetConsoleMode(handle, mode.value | 0x0004))
    except Exception:
        return False


def _fmt_duration(seconds):
    seconds = int(round(seconds))
    hours, rest = divmod(seconds, 3600)
    minutes, secs = divmod(rest, 60)
    if hours:
        return f"{hours:d}:{minutes:02d}:{secs:02d}"
    return f"{minutes:02d}:{secs:02d}"


class ConsoleProgress:
    """Single live progress line + permanent [OK] lines per finished stage."""

    SPINNER = "|/-\\"
    GREEN, GRAY, CYAN, RESET = "\x1b[32m", "\x1b[90m", "\x1b[36m", "\x1b[0m"

    def __init__(self):
        self.started_at = time.perf_counter()
        self.percent = 0
        self.message = "Starting..."
        self.stage_name = None
        self.stage_started = self.started_at
        self.stage_times = []
        self._total_estimate = None
        self._frame = 0
        self._lock = threading.RLock()
        self._stop = threading.Event()
        self._live = sys.stdout.isatty()
        self._ansi = _enable_ansi() and not os.environ.get("NO_COLOR")
        encoding = (getattr(sys.stdout, "encoding", "") or "").lower()
        self._fill, self._empty = ("█", "░") if "utf" in encoding else ("#", "-")
        self._thread = threading.Thread(target=self._loop, daemon=True)

    # ---- public ----
    def start(self):
        if self._ansi:
            sys.stdout.write("\x1b[?25l")  # hide cursor
        self._thread.start()
        self.update(0, "Starting...")

    def stage(self, name):
        with self._lock:
            now = time.perf_counter()
            self._finish_stage(now)
            self.stage_name = name
            self.stage_started = now

    def log(self, text):
        with self._lock:
            self._print_line(text)

    def update(self, percent, message):
        with self._lock:
            self.percent = max(0, min(100, percent))
            self.message = message
            elapsed = time.perf_counter() - self.started_at
            if self.percent >= 8:
                estimate = elapsed * 100 / self.percent
                self._total_estimate = (
                    estimate if self._total_estimate is None
                    else 0.6 * self._total_estimate + 0.4 * estimate
                )
            self._draw()

    def close(self, ok=True):
        self._stop.set()
        if self._thread.is_alive():
            self._thread.join()
        with self._lock:
            self._finish_stage(time.perf_counter())
            if self._live:
                if ok:
                    self.percent = 100
                    self._draw()
                    sys.stdout.write("\n")
                else:
                    sys.stdout.write("\r" + self._erase())
            if self._ansi:
                sys.stdout.write("\x1b[?25h")  # show cursor
            sys.stdout.flush()

    # ---- internals ----
    def _loop(self):
        while not self._stop.wait(0.5):
            with self._lock:
                self._frame += 1
                self._draw()

    def _erase(self):
        if self._ansi:
            return "\x1b[2K"
        cols = shutil.get_terminal_size((100, 24)).columns - 1
        return " " * cols + "\r"

    def _finish_stage(self, now):
        if self.stage_name is None:
            return
        took = now - self.stage_started
        self.stage_times.append((self.stage_name, took))
        self._print_line(f"  [OK] {self.stage_name} ({took:.1f}s)")
        self.stage_name = None

    def _print_line(self, text):
        if self._live:
            sys.stdout.write("\r" + self._erase() + text + "\n")
        else:
            sys.stdout.write(text + "\n")
        sys.stdout.flush()
        self._draw()

    def _draw(self):
        if not self._live:
            return
        now = time.perf_counter()
        cols = shutil.get_terminal_size((100, 24)).columns - 1
        bar_width = 28 if cols >= 90 else 16 if cols >= 60 else 8
        filled = round(bar_width * self.percent / 100)

        if self._total_estimate is not None:
            remaining = max(0.0, self._total_estimate - (now - self.started_at))
            finish = datetime.now() + timedelta(seconds=remaining)
            eta = f"ETA {finish:%I:%M:%S %p} ({_fmt_duration(remaining)} left)"
        else:
            eta = "ETA calculating..."

        elapsed = _fmt_duration(now - self.started_at)
        tail_plain = f" {self.percent:3d}% | {elapsed} | {eta} | "
        room = cols - bar_width - len(tail_plain) - 2
        msg = self.message
        if room < 4:
            msg = ""
        elif len(msg) > room:
            msg = msg[: room - 3] + "..."
        spinner = self.SPINNER[self._frame % 4]

        if self._ansi:
            bar = (
                f"{self.GREEN}{self._fill * filled}"
                f"{self.GRAY}{self._empty * (bar_width - filled)}{self.RESET}"
            )
            tail = (
                f" {self.percent:3d}% | {elapsed} | "
                f"{self.CYAN}{eta}{self.RESET} | "
            )
        else:
            bar = self._fill * filled + self._empty * (bar_width - filled)
            tail = tail_plain
        sys.stdout.write("\r" + self._erase() + bar + tail + msg + " " + spinner)
        sys.stdout.flush()


# -------------------- RUNNER --------------------
def run_automated(use_xlsb=True):
    progress = ConsoleProgress()
    progress.start()
    started_at = time.perf_counter()
    ok = False
    temp_xlsx = None
    try:
        source_path = find_main_file()
        if source_path is None:
            raise FileNotFoundError(
                "PIF MONITORING 2026 Excel file was not found in the data or app folder."
            )
        out_dir = os.path.dirname(source_path)

        # ---- Stage 1: load everything in parallel ----
        progress.stage("Loading files")
        progress.update(1, f"Reading {os.path.basename(source_path)} and lookup files...")

        def on_loaded(name, done, total):
            progress.update(1 + round(9 * done / total), f"Loaded {name} ({done}/{total})")

        loaded = load_everything(source_path, on_loaded)
        df_raw = loaded["main"][0]
        if df_raw is None:
            raise ValueError(f"Unable to read the selected Excel file: {source_path}")
        lookups = {k: v[0] for k, v in loaded.items() if k != "main"}

        # ---- Stage 2: lookups / transformations ----
        progress.stage("Applying lookups")

        def on_process(percent, message):
            progress.update(10 + round((percent - 5) * 25 / 90), message)

        processed_df = process_dataframe(
            df_raw, lookups, progress_callback=on_process, log=progress.log
        )

        # ---- Stage 3: write workbook ----
        progress.stage("Writing workbook")
        if use_xlsb:
            fd, temp_xlsx = tempfile.mkstemp(suffix=".xlsx")
            os.close(fd)
            xlsx_target = temp_xlsx
        else:
            xlsx_target = os.path.join(out_dir, "PIF PEN RATE.xlsx")

        def on_write(percent, message):
            progress.update(35 + round(percent * 0.40), message)

        write_excel(processed_df, xlsx_target, on_write)
        output_path = xlsx_target

        # ---- Stage 4: XLSB conversion ----
        if use_xlsb:
            progress.stage("Exporting XLSB (Excel)")
            progress.update(76, "Converting to XLSB with Microsoft Excel...")
            xlsb_path = os.path.join(out_dir, "PIF PEN RATE.xlsb")
            try:
                save_as_xlsb(temp_xlsx, xlsb_path)
                output_path = xlsb_path
            except RuntimeError as error:
                fallback = os.path.join(out_dir, "PIF PEN RATE.xlsx")
                shutil.move(temp_xlsx, fallback)
                temp_xlsx = None
                output_path = fallback
                progress.log(f"[WARN] {error}")
                progress.log(f"[WARN] Saved as XLSX instead: {fallback}")

        progress.update(100, "Export complete.")
        ok = True
    finally:
        progress.close(ok)
        if temp_xlsx and os.path.exists(temp_xlsx):
            try:
                os.remove(temp_xlsx)
            except OSError:
                pass

    elapsed_seconds = round(time.perf_counter() - started_at)
    minutes, seconds = divmod(elapsed_seconds, 60)
    duration = (
        f"{minutes} minute(s) {seconds:02d} second(s)" if minutes else f"{seconds} second(s)"
    )
    print(
        f"Done. Saved: {output_path}\n"
        f"Rows: {len(processed_df):,} | Columns: {len(processed_df.columns)}\n"
        f"Processing time: {duration}",
        flush=True,
    )


def main():
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(errors="replace")
        except Exception:
            pass

    parser = argparse.ArgumentParser(description="PIF 2026 processor")
    parser.add_argument(
        "--xlsx",
        action="store_true",
        help="Save as .xlsx only (skips the slow Microsoft Excel XLSB conversion).",
    )
    args = parser.parse_args()

    os.makedirs(FOLDER_PATH, exist_ok=True)
    try:
        run_automated(use_xlsb=not args.xlsx)
    except KeyboardInterrupt:
        print("Cancelled.", file=sys.stderr, flush=True)
        sys.exit(130)
    except Exception as error:
        print(f"ERROR: {error}", file=sys.stderr, flush=True)
        sys.exit(1)


if __name__ == "__main__":
    main()
