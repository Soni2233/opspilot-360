"""
Comprehensive static, security, schema, and OOXML verifier for OpsPilot 360 Final.
Validates:
  1. appsscript.json manifest (Asia/Kolkata, V8, least-privilege OAuth scopes)
  2. Balanced delimiters/strings/regexes and absence of TODO/FIXME/PLACEHOLDER in all .gs & .html files
  3. Zero exposure of unintended external submission emails in operational code/configs/templates
  4. TEST_MODE defaults to TRUE across 00_Config.gs and XLSX template
  5. Cross-file RPC, trigger handler, and menu item resolution
  6. XLSX template structure, 8 sheets, 4 default tasks, formulas, sheet cross-refs, CF, validations, protections.
"""

from __future__ import annotations

import json
import os
import re
import zipfile
import xml.etree.ElementTree as ET

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
GAS_DIR = os.path.join(ROOT, "appsscript")
XLSX_PATH = os.path.join(ROOT, "template", "OpsPilot_360_Operations_Template.xlsx")
NS = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def scan_js_delimiters(source: str, label: str) -> list[str]:
    errors = []
    stack = []
    pairs = {"(": ")", "[": "]", "{": "}"}
    closing = {")": "(", "]": "[", "}": "{"}
    i = 0
    n = len(source)
    line = 1
    in_line_comment = False
    in_block_comment = False
    quote = None

    while i < n:
        ch = source[i]
        nxt = source[i + 1] if i + 1 < n else ""
        if ch == "\n":
            line += 1
            in_line_comment = False
            i += 1
            continue
        if in_line_comment:
            i += 1
            continue
        if in_block_comment:
            if ch == "*" and nxt == "/":
                in_block_comment = False
                i += 2
                continue
            i += 1
            continue
        if quote:
            if ch == "\\":
                i += 2
                continue
            if ch == quote:
                quote = None
            i += 1
            continue
        if ch == "/" and nxt == "/":
            in_line_comment = True
            i += 2
            continue
        if ch == "/" and nxt == "*":
            in_block_comment = True
            i += 2
            continue
        if ch in ("'", '"', "`"):
            quote = ch
            i += 1
            continue
        if ch == "/":
            prev_word = source[max(0, i - 10):i].strip()
            if prev_word == "" or prev_word[-1] in "(=,:;[!&|?+-\n" or prev_word.endswith("return"):
                j = i + 1
                escaped = False
                in_class = False
                found_end = False
                while j < n and source[j] != "\n":
                    rc = source[j]
                    if escaped:
                        escaped = False
                    elif rc == "\\":
                        escaped = True
                    elif rc == "[":
                        in_class = True
                    elif rc == "]" and in_class:
                        in_class = False
                    elif rc == "/" and not in_class:
                        found_end = True
                        break
                    j += 1
                if found_end:
                    i = j + 1
                    while i < n and source[i].isalpha():
                        i += 1
                    continue
        if ch in pairs:
            stack.append((ch, line))
        elif ch in closing:
            if not stack or stack[-1][0] != closing[ch]:
                errors.append(f"{label}:{line}: unmatched '{ch}'")
            else:
                stack.pop()
        i += 1

    if quote:
        errors.append(f"{label}: unterminated string literal ({quote})")
    if in_block_comment:
        errors.append(f"{label}: unterminated block comment")
    for op, ln in stack:
        errors.append(f"{label}:{ln}: unclosed '{op}'")
    return errors


def verify_apps_script() -> tuple[list[str], dict]:
    errors = []
    stats = {"gs_files": 0, "html_files": 0, "top_functions": 0, "rpc_calls_checked": 0}

    with open(os.path.join(GAS_DIR, "appsscript.json"), "r", encoding="utf-8") as f:
        manifest = json.load(f)

    if manifest.get("timeZone") != "Asia/Kolkata":
        errors.append(f"appsscript.json timeZone expected Asia/Kolkata, got {manifest.get('timeZone')}")
    if manifest.get("runtimeVersion") != "V8":
        errors.append(f"appsscript.json runtimeVersion expected V8, got {manifest.get('runtimeVersion')}")
    webapp_cfg = manifest.get("webapp", {})
    if webapp_cfg.get("access") != "MYSELF":
        errors.append(f"appsscript.json webapp.access expected MYSELF (personal Gmail safe default), got {webapp_cfg.get('access')}")
    scopes = set(manifest.get("oauthScopes", []))
    if "https://www.googleapis.com/auth/script.send_mail" not in scopes:
        errors.append("appsscript.json missing least-privilege script.send_mail scope")
    if "https://mail.google.com/" in scopes:
        errors.append("appsscript.json contains overly broad mail.google.com scope")

    gs_sources = {}
    all_top_funcs = set()
    for fname in sorted(os.listdir(GAS_DIR)):
        fpath = os.path.join(GAS_DIR, fname)
        if fname.endswith(".gs"):
            stats["gs_files"] += 1
            with open(fpath, "r", encoding="utf-8") as f:
                src = f.read()
            gs_sources[fname] = src
            errors.extend(scan_js_delimiters(src, fname))
            if re.search(r"\b(TODO|FIXME|PLACEHOLDER)\b", src):
                errors.append(f"{fname}: contains prohibited TODO/FIXME/PLACEHOLDER marker")
            if re.search(r"hr\.ops\..+@gmail\.com", src, re.IGNORECASE):
                errors.append(f"{fname}: prohibited submission email found in code")
            for m in re.finditer(r"^function\s+([A-Za-z0-9_]+)\s*\(", src, re.MULTILINE):
                all_top_funcs.add(m.group(1))

    stats["top_functions"] = len(all_top_funcs)

    cfg_src = gs_sources.get("00_Config.gs", "")
    if "['TEST_MODE', 'TRUE'" not in cfg_src:
        errors.append("00_Config.gs: TEST_MODE must default to 'TRUE'")
    if "['ALLOW_REAL_TEST_EMAILS', 'FALSE'" not in cfg_src:
        errors.append("00_Config.gs: ALLOW_REAL_TEST_EMAILS must default to 'FALSE'")

    for fname in sorted(os.listdir(GAS_DIR)):
        if fname.endswith(".html"):
            stats["html_files"] += 1
            with open(os.path.join(GAS_DIR, fname), "r", encoding="utf-8") as f:
                html_src = f.read()
            if re.search(r"hr\.ops\..+@gmail\.com", html_src, re.IGNORECASE):
                errors.append(f"{fname}: prohibited submission email found in HTML")
            for idx, sm in enumerate(re.finditer(r"<script>([\s\S]*?)</script>", html_src), start=1):
                errors.extend(scan_js_delimiters(sm.group(1), f"{fname}#script{idx}"))
            for rm in re.finditer(r"\.(api_[A-Za-z0-9_]+)\s*\(", html_src):
                stats["rpc_calls_checked"] += 1
                if rm.group(1) not in all_top_funcs:
                    errors.append(f"{fname}: calls undefined server RPC {rm.group(1)}()")

    web_menu_src = gs_sources.get("12_WebAppAndMenu.gs", "")
    for tm in re.finditer(r"\.addItem\([^,]+,\s*'([A-Za-z0-9_]+)'\)", web_menu_src):
        if tm.group(1) not in all_top_funcs:
            errors.append(f"Menu item references missing global function: {tm.group(1)}")

    trig_src = gs_sources.get("10_TriggerHealthService.gs", "")
    for hm in re.finditer(r"const\s+[A-Z_]+_HANDLER\s*=\s*'([A-Za-z0-9_]+)'", trig_src):
        if hm.group(1) not in all_top_funcs:
            errors.append(f"Trigger handler missing top-level function: {hm.group(1)}")

    # Audit security & reliability invariants
    audit_checks = [
        ("01_Security.gs", ["scriptLockDepth", "parseBooleanInput"], "re-entrant lock & strict boolean helper"),
        ("02_SettingsService.gs", ["SUPPORTED_KEYS", "UNSUPPORTED_SETTING_KEY", "READONLY_SETTING", "withScriptLock"], "settings allowlist & locked sequence"),
        ("03_AuditService.gs", ["PENDING_QUEUE_KEY", "withScriptLock", "flushPendingEventsLocked"], "locked append-only audit & fallback buffer"),
        ("04_DateRecurrenceEngine.gs", ["isValidCalendarComponents"], "strict calendar date validation"),
        ("06_TaskService.gs", ["MAX_COLLISION_RETRIES", "RECURRENCE_COLLISION_LIMIT", "parseValidatedDueDateInput", "parseBooleanInput", "canManageTask"], "boolean, date, collision & manager isolation checks"),
        ("07_CompletionService.gs", ["canManageTask", "findCompletionById"], "manager-scoped completion access"),
        ("09_ManagerService.gs", ["canManageTask: canManageTask", "listEscalations", "verifyCompletion"], "manager isolation & verification RBAC"),
        ("10_TriggerHealthService.gs", ["OWNED_SPECS", "isOwnedHandler", "isTriggerMatchingSpec"], "owned-trigger safety & exact handler verification"),
        ("12_WebAppAndMenu.gs", ["serializeForClientRpc"], "Date-safe google.script.run serialization"),
        ("13_Tests.gs", [f"runScenario{i}_" for i in range(1, 18)], "all 17 test scenarios registered"),
    ]
    for fname, markers, desc in audit_checks:
        src = gs_sources.get(fname, "")
        for m in markers:
            if m not in src:
                errors.append(f"{fname}: missing audit control marker '{m}' ({desc})")

    return errors, stats


def verify_xlsx() -> tuple[list[str], dict]:
    errors = []
    stats = {"sheets": 0, "formulas": 0, "validations": 0, "cf_rules": 0}
    expected_sheets = [
        "Dashboard",
        "Task Master",
        "Employee Workspace",
        "Completion History",
        "Manager Dashboard",
        "Escalation Log",
        "System Settings",
        "Audit Log",
    ]

    if not os.path.exists(XLSX_PATH):
        return [f"Missing XLSX template: {XLSX_PATH}"], stats

    with zipfile.ZipFile(XLSX_PATH, "r") as zf:
        bad_crc = zf.testzip()
        if bad_crc:
            errors.append(f"Corrupt ZIP entry in XLSX: {bad_crc}")

        wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
        actual_names = [el.attrib["name"] for el in wb_root.findall(".//main:sheet", NS)]
        stats["sheets"] = len(actual_names)
        if actual_names != expected_sheets:
            errors.append(f"Sheet names mismatch: expected {expected_sheets}, got {actual_names}")

        sheet_data_by_name = {}
        for idx, name in enumerate(actual_names, start=1):
            ws_xml = zf.read(f"xl/worksheets/sheet{idx}.xml").decode("utf-8")
            if re.search(r"hr\.ops\..+@gmail\.com", ws_xml, re.IGNORECASE):
                errors.append(f"{name}: prohibited email found in XLSX template")
            ws_root = ET.fromstring(ws_xml)
            sheet_data_by_name[name] = ws_root

            for f_el in ws_root.findall(".//main:f", NS):
                stats["formulas"] += 1
                f_txt = f_el.text or ""
                if f_txt.count("(") != f_txt.count(")"):
                    errors.append(f"{name}: unbalanced parentheses in formula: {f_txt}")
                if "#REF!" in f_txt or "#NAME?" in f_txt or "_xlfn." in f_txt:
                    errors.append(f"{name}: invalid token in formula: {f_txt}")
                if "-COUNTIF(" in f_txt.replace(" ", ""):
                    errors.append(f"{name}: fragile COUNTIF subtraction in formula: {f_txt}")
                for ref_m in re.finditer(r"'([^']+)'!", f_txt):
                    if ref_m.group(1) not in expected_sheets:
                        errors.append(f"{name}: formula references unknown sheet '{ref_m.group(1)}'")

            stats["validations"] += len(ws_root.findall(".//main:dataValidation", NS))
            stats["cf_rules"] += len(ws_root.findall(".//main:cfRule", NS))
            if ws_root.find(".//main:sheetProtection", NS) is None:
                errors.append(f"{name}: missing <sheetProtection>")

        tm_ws = sheet_data_by_name.get("Task Master")
        if tm_ws is not None:
            cells_text = {}
            for c in tm_ws.findall(".//main:c", NS):
                t_el = c.find(".//main:t", NS)
                if t_el is not None:
                    cells_text[c.attrib["r"]] = t_el.text or ""
            expected_tasks = {
                "B5": "Daily Operations Update",
                "D5": "High",
                "E5": "Employee A",
                "H5": "DAILY_WORKING_DAY",
                "B6": "Portal Task A",
                "D6": "High",
                "E6": "Employee B",
                "H6": "EVERY_N_DAYS",
                "B7": "Portal Task B",
                "D7": "Medium",
                "E7": "Employee C",
                "H7": "EVERY_N_DAYS",
                "B8": "Portal Task C",
                "D8": "Medium",
                "E8": "Employee D",
                "H8": "EVERY_N_DAYS",
            }
            for ref, exp_val in expected_tasks.items():
                if cells_text.get(ref) != exp_val:
                    errors.append(f"Task Master!{ref} expected '{exp_val}', got '{cells_text.get(ref)}'")

        ss_ws = sheet_data_by_name.get("System Settings")
        if ss_ws is not None:
            ss_text = {}
            for c in ss_ws.findall(".//main:c", NS):
                t_el = c.find(".//main:t", NS)
                if t_el is not None:
                    ss_text[c.attrib["r"]] = t_el.text or ""
            if ss_text.get("A25") != "TEST_MODE" or ss_text.get("B25") != "TRUE":
                errors.append(f"System Settings!A25:B25 expected TEST_MODE=TRUE, got {ss_text.get('A25')}={ss_text.get('B25')}")

    return errors, stats


def main():
    gas_errors, gas_stats = verify_apps_script()
    xlsx_errors, xlsx_stats = verify_xlsx()
    all_errors = gas_errors + xlsx_errors
    print("=== OPSPILOT 360 FINAL PROJECT VERIFICATION ===")
    print(f"Apps Script stats : {json.dumps(gas_stats)}")
    print(f"XLSX stats        : {json.dumps(xlsx_stats)}")
    if all_errors:
        print(f"FAILED with {len(all_errors)} error(s):")
        for err in all_errors:
            print("  -", err)
        raise SystemExit(1)
    print("STATUS: ALL CHECKS PASSED (0 errors)")


if __name__ == "__main__":
    main()
