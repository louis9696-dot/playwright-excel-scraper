import json
from pathlib import Path
from openpyxl import Workbook

base = Path(r"C:\DataReconciler")

# 1. EN（EN/EN）
rule = {
    "ignore_keywords": [
        "ok", "okay", "got it", "noted", "thanks", "thank you",
        "hold on", "wait a sec", "testing", "test line", "random chat"
    ],
    "extract_pattern": r"(?:Order\s*ID[:：]\s*|Ref[:：]\s*)?(?P<ref>[A-Z]{2,6}[-_]?\d+|\d{6,})[\s,，|:-]+(?:(?:->|Acc(?:ount)?[:：])\s*)?(?P<account>[\w.@+-]+)[\s,，|:-]+(?:Amount[:：]\s*)?(?P<amount>-?\d{1,3}(?:,\d{3})*(?:\.\d+)?|-?\d+(?:\.\d+)?)",
    "match_key": "ref",
    "amount_tolerance": 0.01,
    "output_xlsx": "reconcile_result_en.xlsx"
}
(base / "rule_en.json").write_bytes(json.dumps(rule, ensure_ascii=False, indent=2).encode("utf-8"))

# 2. EN sample_ledger_en.xlsx
wb = Workbook()
ws = wb.active
ws.title = "Ledger"
ws.append(["ref", "account", "amount"])
ws.append(["ORD1001", "acc_01", 120.50])       # Matched
ws.append(["ORD1002", "acc_02", 80.00])        # Amount mismatch (+8.00)
ws.append(["TXN9001", "user_88@vip", 1250.00]) # Matched with comma thousands separator
ws.append(["REF-778899", "player09", -35.80])  # Matched negative amount
ws.append(["99283711", "agent_a", 520.00])     # Amount mismatch (-20.00)
ws.append(["ORD1099", "acc_99", 99.00])        # Missing in raw logs (Extra in ledger)
wb.save(base / "sample_ledger_en.xlsx")

# 3. EN main_ui.py EN engine.py，EN Demo
ui_path = base / "main_ui.py"
if ui_path.exists():
    ui_code = ui_path.read_text(encoding="utf-8")
    replacements = {
        "EN v0.1": "Offline Messy Log Cleaner & Auto Reconciler v0.1",
        "EN:": "Master Ledger Excel:",
        "EN Excel...": "Browse Ledger Excel...",
        "EN / EN(EN .txt):": "Raw Messy Logs / Text (Paste directly or import .txt):",
        "EN .txt EN": "Import .txt File",
        "⚡ EN": "⚡ Clean & Reconcile",
        "EN Excel": "Open Result Excel",
        "EN": "Reconciliation Complete",
        "EN:": "Report Generated:",
        "EN": "Matched",
        "EN": "Amount Mismatch",
        "EN": "Missing in Ledger",
        "EN": "Extra in Ledger",
        "EN": "Unparsed Lines",
        "EN": "Reconciled",
        "EN": "Unparsed_Raw"
    }
    for zh, en in replacements.items():
        ui_code = ui_code.replace(zh, en)
    ui_code = ui_code.replace("rule.json", "rule_en.json").replace("sample_ledger.xlsx", "sample_ledger_en.xlsx").replace("reconcile_result.xlsx", "reconcile_result_en.xlsx")
    (base / "main_ui_en.py").write_text(ui_code, encoding="utf-8")

print("EN_DEMO_READY")

