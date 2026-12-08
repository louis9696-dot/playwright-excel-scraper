from datetime import datetime
import json
import re
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill

BASE_DIR = Path(__file__).resolve().parent

FILL_OK = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
FILL_DIFF = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
FILL_WARN = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")


def load_rule(rule_path: str = "rule.json") -> dict:
    p = BASE_DIR / rule_path
    text = p.read_bytes().decode("utf-8-sig").lstrip("\ufeff").strip()
    if not text:
        return {
            "ignore_keywords": ["Col", "ok", "Col", "Col", "Col", "Col"],
            "extract_pattern": r"(?P<ref>[A-Z]{2,4}\d+|\d{6,})[\s,，|:-]+(?P<account>[a-zA-Z0-9_@-]+)[\s,，|:-]+(?P<amount>-?\d+(?:\.\d+)?)",
            "match_key": "ref",
            "amount_tolerance": 0.01,
            "output_xlsx": "reconcile_result.xlsx",
        }
    return json.loads(text)


def parse_raw_text(raw_text: str, rule: dict):
    ignore_kws = [k.lower() for k in rule.get("ignore_keywords", [])]
    pattern = re.compile(rule["extract_pattern"])

    parsed_rows = []
    unmatched_lines = []

    for idx, line in enumerate(raw_text.splitlines(), start=1):
        text = line.strip()
        if not text:
            continue
        low = text.lower()
        if any(k in low for k in ignore_kws):
            continue

        m = pattern.search(text)
        if m:
            gd = m.groupdict()
            parsed_rows.append({
                "line_no": idx,
                "ref": gd.get("ref", "").strip(),
                "account": gd.get("account", "").strip(),
                "amount": float(str(gd.get("amount", 0.0)).replace(",", "").strip() or 0.0),
                "raw": text,
            })
        else:
            unmatched_lines.append({"line_no": idx, "raw": text})

    return parsed_rows, unmatched_lines


def load_ledger_xlsx(xlsx_path: str, match_key: str = "ref"):
    wb = load_workbook(xlsx_path)
    ws = wb.active
    headers = [str(c.value).strip() if c.value is not None else "" for c in ws[1]]
    key_idx = headers.index(match_key) if match_key in headers else 0
    acc_idx = headers.index("account") if "account" in headers else 1
    amt_idx = headers.index("amount") if "amount" in headers else 2

    ledger_map = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or row[key_idx] is None:
            continue
        k = str(row[key_idx]).strip()
        ledger_map[k] = {
            "ref": k,
            "account": str(row[acc_idx]).strip() if acc_idx < len(row) and row[acc_idx] is not None else "",
            "amount": float(row[amt_idx]) if amt_idx < len(row) and row[amt_idx] is not None else 0.0,
        }
    return ledger_map


def _save_workbook_safe(wb: Workbook, target_path: Path) -> Path:
    try:
        wb.save(target_path)
        return target_path
    except PermissionError:
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        fallback = target_path.with_name(f"{target_path.stem}_{ts}{target_path.suffix}")
        wb.save(fallback)
        return fallback


def run_reconcile(raw_text: str, ledger_xlsx_path: str, rule_path: str = "rule.json"):
    rule = load_rule(rule_path)
    tol = float(rule.get("amount_tolerance", 0.01))
    parsed_rows, unmatched_lines = parse_raw_text(raw_text, rule)
    ledger_map = load_ledger_xlsx(ledger_xlsx_path, rule.get("match_key", "ref"))

    wb = Workbook()
    ws_res = wb.active
    ws_res.title = "Reconciled"
    ws_res.append(["Ref", "Log Account", "Log Amount", "Ledger Amount", "Diff", "Status", "Raw Line"])

    seen_refs = set()
    stats = {"Matched": 0, "Amount Mismatch": 0, "Missing in Ledger": 0, "Extra in Ledger": 0, "Unparsed Lines": len(unmatched_lines)}

    for item in parsed_rows:
        ref = item["ref"]
        amt = item["amount"]
        seen_refs.add(ref)

        if ref in ledger_map:
            l_amt = ledger_map[ref]["amount"]
            diff = round(amt - l_amt, 4)
            if abs(diff) <= tol:
                status = "Matched"
                fill = FILL_OK
                stats["Matched"] += 1
            else:
                status = "Amount Mismatch"
                fill = FILL_DIFF
                stats["Amount Mismatch"] += 1
            ws_res.append([ref, item["account"], amt, l_amt, diff, status, item["raw"]])
        else:
            status = "Missing in Ledger"
            fill = FILL_WARN
            stats["Missing in Ledger"] += 1
            ws_res.append([ref, item["account"], amt, None, amt, status, item["raw"]])

        for cell in ws_res[ws_res.max_row]:
            cell.fill = fill

    for ref, l_item in ledger_map.items():
        if ref not in seen_refs:
            stats["Extra in Ledger"] += 1
            ws_res.append([ref, l_item["account"], None, l_item["amount"], -l_item["amount"], "Extra in Ledger", ""])
            for cell in ws_res[ws_res.max_row]:
                cell.fill = FILL_WARN

    if unmatched_lines:
        ws_err = wb.create_sheet("Unparsed_Raw")
        ws_err.append(["Col", "Col"])
        for u in unmatched_lines:
            ws_err.append([u["line_no"], u["raw"]])

    out_path = _save_workbook_safe(wb, BASE_DIR / rule.get("output_xlsx", "reconcile_result.xlsx"))
    return str(out_path), stats
