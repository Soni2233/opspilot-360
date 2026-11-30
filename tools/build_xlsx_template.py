"""
Zero-dependency OOXML (.xlsx) generator for OpsPilot 360 (Allo Innoware).
Produces template/OpsPilot_360_Operations_Template.xlsx with all 8 required sheets,
priority & verification schemas, TEST_MODE=TRUE defaults, dummy identities,
formulas, validations, conditional formatting, frozen panes, and protections.
"""

from __future__ import annotations

import datetime
import os
import zipfile
from xml.sax.saxutils import escape

OUT_PATH = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
    "template",
    "OpsPilot_360_Operations_Template.xlsx",
)

SHEET_NAMES = [
    "Dashboard",
    "Task Master",
    "Employee Workspace",
    "Completion History",
    "Manager Dashboard",
    "Escalation Log",
    "System Settings",
    "Audit Log",
]

STYLE_DEFAULT = 0
STYLE_BANNER = 1
STYLE_SUBTITLE = 2
STYLE_TBL_HEADER = 3
STYLE_DATA = 4
STYLE_DATA_BOLD = 5
STYLE_DATE = 6
STYLE_DATETIME = 7
STYLE_KPI_LABEL = 8
STYLE_KPI_VAL = 9
STYLE_KPI_PCT = 10
STYLE_KPI_YELLOW = 11
STYLE_KPI_RED = 12
STYLE_KPI_GREEN = 13
STYLE_INPUT = 14
STYLE_INPUT_UNLOCKED = 15
STYLE_SECTION_HDR = 16
STYLE_PCT = 17
STYLE_NUM2 = 18
STYLE_UNLOCKED_BOLD = 19


def col_letter(col_idx_1: int) -> str:
    res = ""
    n = col_idx_1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res


def cell_ref(row: int, col: int) -> str:
    return f"{col_letter(col)}{row}"


def excel_serial(dt: datetime.datetime) -> float:
    epoch = datetime.datetime(1899, 12, 30)
    delta = dt - epoch
    return delta.days + delta.seconds / 86400.0


class SheetBuilder:
    def __init__(self, name: str):
        self.name = name
        self.cells: dict[tuple[int, int], tuple[str, object, int]] = {}
        self.merges: list[str] = []
        self.col_widths: dict[int, float] = {}
        self.row_heights: dict[int, float] = {}
        self.freeze_row = 0
        self.freeze_col = 0
        self.autofilter: str | None = None
        self.validations: list[dict] = []
        self.cf_rules: list[dict] = []
        self.protect_sheet = True
        self.unlocked_ranges: list[tuple[int, int, int, int]] = []

    def set_cell(self, row: int, col: int, value, style: int = STYLE_DEFAULT, is_formula: bool = False):
        if is_formula:
            f = str(value).lstrip("=")
            self.cells[(row, col)] = ("f", f, style)
        elif isinstance(value, bool):
            self.cells[(row, col)] = ("b", 1 if value else 0, style)
        elif isinstance(value, (int, float)):
            self.cells[(row, col)] = ("n", value, style)
        elif isinstance(value, datetime.datetime):
            self.cells[(row, col)] = ("n", excel_serial(value), style)
        else:
            self.cells[(row, col)] = ("s", "" if value is None else str(value), style)

    def set_row(self, row: int, start_col: int, values: list, style: int = STYLE_DATA):
        for idx, v in enumerate(values):
            if isinstance(v, str) and v.startswith("="):
                self.set_cell(row, start_col + idx, v, style=style, is_formula=True)
            else:
                self.set_cell(row, start_col + idx, v, style=style)

    def merge(self, r1: int, c1: int, r2: int, c2: int):
        self.merges.append(f"{cell_ref(r1, c1)}:{cell_ref(r2, c2)}")

    def banner(self, num_cols: int, title: str, subtitle: str):
        self.set_cell(1, 1, title, STYLE_BANNER)
        for c in range(2, num_cols + 1):
            self.set_cell(1, c, "", STYLE_BANNER)
        self.merge(1, 1, 1, num_cols)
        self.row_heights[1] = 30

        self.set_cell(2, 1, subtitle, STYLE_SUBTITLE)
        for c in range(2, num_cols + 1):
            self.set_cell(2, c, "", STYLE_SUBTITLE)
        self.merge(2, 1, 2, num_cols)
        self.row_heights[2] = 22

    def headers(self, row: int, start_col: int, cols: list[str]):
        self.set_row(row, start_col, cols, style=STYLE_TBL_HEADER)
        self.row_heights[row] = 26

    def add_list_validation(self, sqref: str, formula1: str):
        self.validations.append({"type": "list", "sqref": sqref, "formula1": formula1})

    def add_text_cf(self, sqref: str, text: str, dxf_id: int, priority: int):
        self.cf_rules.append({"sqref": sqref, "text": text, "dxfId": dxf_id, "priority": priority})

    def is_cell_unlocked(self, row: int, col: int) -> bool:
        for r1, c1, r2, c2 in self.unlocked_ranges:
            if r1 <= row <= r2 and c1 <= col <= c2:
                return True
        return False

    def to_xml(self) -> str:
        max_row = max((r for r, _ in self.cells.keys()), default=1)
        max_col = max((c for _, c in self.cells.keys()), default=1)
        dim = f"A1:{cell_ref(max_row, max_col)}"

        parts = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">',
            f'<dimension ref="{dim}"/>',
            '<sheetViews><sheetView workbookViewId="0">',
        ]
        if self.freeze_row > 0 or self.freeze_col > 0:
            tl = cell_ref(self.freeze_row + 1, self.freeze_col + 1)
            active_pane = "bottomRight" if (self.freeze_row and self.freeze_col) else ("bottomLeft" if self.freeze_row else "topRight")
            parts.append(
                f'<pane xSplit="{self.freeze_col}" ySplit="{self.freeze_row}" '
                f'topLeftCell="{tl}" activePane="{active_pane}" state="frozen"/>'
            )
        parts.append("</sheetView></sheetViews>")
        parts.append('<sheetFormatPr defaultRowHeight="20"/>')

        if self.col_widths:
            parts.append("<cols>")
            for col_idx in sorted(self.col_widths.keys()):
                w = self.col_widths[col_idx]
                parts.append(f'<col min="{col_idx}" max="{col_idx}" width="{w:.2f}" customWidth="1"/>')
            parts.append("</cols>")

        parts.append("<sheetData>")
        rows_map: dict[int, list[tuple[int, tuple[str, object, int]]]] = {}
        for (r, c), payload in self.cells.items():
            rows_map.setdefault(r, []).append((c, payload))

        for r in sorted(rows_map.keys()):
            ht_attr = f' ht="{self.row_heights[r]:.1f}" customHeight="1"' if r in self.row_heights else ""
            parts.append(f'<row r="{r}"{ht_attr}>')
            for c, (kind, val, style) in sorted(rows_map[r], key=lambda x: x[0]):
                ref = cell_ref(r, c)
                eff_style = style
                if self.is_cell_unlocked(r, c) and style in (STYLE_DEFAULT, STYLE_INPUT, STYLE_DATA):
                    eff_style = STYLE_INPUT_UNLOCKED
                if kind == "f":
                    parts.append(f'<c r="{ref}" s="{eff_style}"><f>{escape(str(val))}</f></c>')
                elif kind == "b":
                    parts.append(f'<c r="{ref}" s="{eff_style}" t="b"><v>{val}</v></c>')
                elif kind == "n":
                    parts.append(f'<c r="{ref}" s="{eff_style}"><v>{val}</v></c>')
                else:
                    parts.append(f'<c r="{ref}" s="{eff_style}" t="inlineStr"><is><t xml:space="preserve">{escape(str(val))}</t></is></c>')
            parts.append("</row>")
        parts.append("</sheetData>")

        if self.protect_sheet:
            parts.append('<sheetProtection sheet="1" objects="1" scenarios="1"/>')
        if self.autofilter:
            parts.append(f'<autoFilter ref="{self.autofilter}"/>')
        if self.merges:
            parts.append(f'<mergeCells count="{len(self.merges)}">')
            for m in self.merges:
                parts.append(f'<mergeCell ref="{m}"/>')
            parts.append("</mergeCells>")

        if self.cf_rules:
            by_sqref: dict[str, list[dict]] = {}
            for rule in self.cf_rules:
                by_sqref.setdefault(rule["sqref"], []).append(rule)
            for sqref, rules in by_sqref.items():
                parts.append(f'<conditionalFormatting sqref="{sqref}">')
                for r in rules:
                    txt_esc = escape(r["text"]).replace('"', '""')
                    parts.append(
                        f'<cfRule type="cellIs" dxfId="{r["dxfId"]}" priority="{r["priority"]}" operator="equal">'
                        f'<formula>"{txt_esc}"</formula></cfRule>'
                    )
                parts.append("</conditionalFormatting>")

        if self.validations:
            parts.append(f'<dataValidations count="{len(self.validations)}">')
            for v in self.validations:
                parts.append(
                    f'<dataValidation type="{v["type"]}" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="{v["sqref"]}">'
                    f'<formula1>{escape(v["formula1"])}</formula1></dataValidation>'
                )
            parts.append("</dataValidations>")

        parts.append("</worksheet>")
        return "".join(parts)


def build_styles_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="3">
    <numFmt numFmtId="164" formatCode="yyyy-mm-dd hh:mm"/>
    <numFmt numFmtId="165" formatCode="yyyy-mm-dd hh:mm:ss"/>
    <numFmt numFmtId="166" formatCode="0.0%"/>
  </numFmts>
  <fonts count="8">
    <font><sz val="10"/><color rgb="FF1E293B"/><name val="Calibri"/></font>
    <font><b/><sz val="13"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><sz val="10"/><color rgb="FF334155"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF1E293B"/><name val="Calibri"/></font>
    <font><b/><sz val="15"/><color rgb="FF1B365D"/><name val="Calibri"/></font>
    <font><b/><sz val="15"/><color rgb="FF854D0E"/><name val="Calibri"/></font>
    <font><b/><sz val="15"/><color rgb="FF991B1B"/><name val="Calibri"/></font>
  </fonts>
  <fills count="10">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1B365D"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEDF2F7"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF2C5282"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF8FAFC"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEF9C3"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEE2E2"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFDCFCE7"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEFF6FF"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFCBD5E1"/></left>
      <right style="thin"><color rgb="FFCBD5E1"/></right>
      <top style="thin"><color rgb="FFCBD5E1"/></top>
      <bottom style="thin"><color rgb="FFCBD5E1"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="20">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="3" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="4" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="3" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="5" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="166" fontId="5" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="6" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="7" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="5" fillId="8" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="9" borderId="1" xfId="0" applyFill="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="0" fillId="9" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyProtection="1"><protection locked="0"/></xf>
    <xf numFmtId="0" fontId="3" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="166" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
    <xf numFmtId="2" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="4" fillId="9" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyProtection="1"><protection locked="0"/></xf>
  </cellXfs>
  <dxfs count="4">
    <dxf><font><b/><color rgb="FF166534"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFDCFCE7"/></patternFill></fill></dxf>
    <dxf><font><b/><color rgb="FF854D0E"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFFEF9C3"/></patternFill></fill></dxf>
    <dxf><font><b/><color rgb="FF991B1B"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFFEE2E2"/></patternFill></fill></dxf>
    <dxf><font><color rgb="FF475569"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFF1F5F9"/></patternFill></fill></dxf>
  </dxfs>
</styleSheet>"""


def build_sheets() -> list[SheetBuilder]:
    now_dt = datetime.datetime(2026, 12, 1, 9, 0, 0)
    daily_due = datetime.datetime(2026, 12, 1, 18, 0, 0)
    due_7 = datetime.datetime(2026, 12, 8, 18, 0, 0)
    due_15 = datetime.datetime(2026, 12, 16, 18, 0, 0)
    due_30 = datetime.datetime(2026, 12, 31, 18, 0, 0)

    # 1. System Settings
    s_settings = SheetBuilder("System Settings")
    s_settings.banner(
        10,
        "OPSPILOT 360 - SYSTEM SETTINGS & ROLE DIRECTORY (ALLO INNOWARE)",
        "Admin-only config. TEST_MODE defaults to TRUE with dummy identities. Replace *.test.local before enabling production emails.",
    )
    s_settings.headers(4, 1, ["Setting Key", "Value", "Description", "Category"])
    s_settings.headers(4, 6, ["Email", "Display Name", "Role", "Manager Email", "Active"])
    settings_rows = [
        ["TIMEZONE", "Asia/Kolkata", "System reference timezone (fixed IST)", "General"],
        ["ORG_NAME", "Allo Innoware", "Organization display name", "General"],
        ["WORKING_DAYS", "1,2,3,4,5", "Working ISO weekdays (1=Mon..7=Sun). e.g. 1,2,3,4,5 or 1,2,3,4,5,6", "Recurrence"],
        ["HOLIDAY_DATES", "", "Comma-separated YYYY-MM-DD non-working holiday dates", "Recurrence"],
        ["RECURRENCE_ANCHOR_MODE", "FROM_COMPLETION", "FROM_COMPLETION or FIXED_SCHEDULE for next cycle date anchor", "Recurrence"],
        ["PORTAL_ROLL_TO_WORKING_DAY", "FALSE", "TRUE rolls portal due dates off weekends/holidays", "Recurrence"],
        ["DEFAULT_DAILY_DUE_HOUR", "18", "Daily task cutoff hour (0-23, IST)", "SLA"],
        ["DEFAULT_DAILY_DUE_MINUTE", "0", "Daily task cutoff minute (0-59, IST)", "SLA"],
        ["PORTAL_DUE_HOUR", "18", "Portal task cutoff hour (0-23, IST)", "SLA"],
        ["PENDING_GRACE_MINUTES", "0", "Minutes after deadline before marking Overdue", "SLA"],
        ["MGR_FIRST_ALERT_HOURS", "0", "Hours after deadline (same day) for 1st Manager alert", "Notifications"],
        ["MGR_FOLLOWUP_HOURS", "24", "Hours unresolved after deadline for Manager follow-up", "Notifications"],
        ["LEADERSHIP_ESCALATION_HOURS", "48", "Hours unresolved after deadline to escalate to Leadership", "Escalation"],
        ["MGR_ACK_ESCALATION_HOURS", "24", "Hours missing Manager acknowledgement after 1st alert to escalate", "Escalation"],
        ["DEFAULT_MANAGER_EMAIL", "manager@opspilot360.test.local", "Fallback Manager email (replace before production)", "Contacts"],
        ["MANAGER_EMAILS", "manager@opspilot360.test.local", "Global Manager emails (replace before production)", "Contacts"],
        ["LEADERSHIP_EMAILS", "leadership@opspilot360.test.local", "Leadership escalation emails (replace before production)", "Contacts"],
        ["ADMIN_ALERT_EMAILS", "admin@opspilot360.test.local", "Admin trigger-health emails (replace before production)", "Contacts"],
        ["DRIVE_ROOT_FOLDER_ID", "", "Google Drive folder ID for proofs & exports (auto-created)", "Drive"],
        ["WEB_APP_URL", "", "Deployed Apps Script Web App URL for portal navigation", "Deployment"],
        ["TEST_MODE", "TRUE", "TRUE enables mock notification log & simulated clock (safe default)", "Testing"],
        ["SIMULATED_NOW_ISO", "", "Optional IST timestamp when TEST_MODE=TRUE (YYYY-MM-DDTHH:mm:ss+05:30)", "Testing"],
        ["TEST_EMAIL_RECIPIENT", "", "Optional sandbox email address (used ONLY if ALLOW_REAL_TEST_EMAILS=TRUE)", "Testing"],
        ["ALLOW_REAL_TEST_EMAILS", "FALSE", "FALSE guarantees zero real emails are ever sent during testing", "Testing"],
        ["TRIGGER_HEARTBEAT_LAST", "", "Last successful scheduled automation timestamp (IST)", "Health"],
        ["TRIGGER_HEALTH_MAX_GAP_HOURS", "2", "Max hours before trigger health monitor flags stale trigger", "Health"],
        ["HEALTH_MIN_MAIL_QUOTA", "20", "Minimum daily MailApp quota threshold for health check", "Health"],
        ["EMAIL_SENDING_ENABLED", "TRUE", "Master switch to enable/pause production email delivery", "Notifications"],
    ]
    for idx, row in enumerate(settings_rows, start=5):
        s_settings.set_row(idx, 1, row, STYLE_DATA)

    s_settings.set_cell(35, 1, "EFFECTIVE_CLOCK_SERIAL", STYLE_DATA_BOLD)
    s_settings.set_cell(
        35,
        2,
        '=IF(UPPER(INDEX($B$5:$B$33,MATCH("TEST_MODE",$A$5:$A$33,0))&"")="TRUE",'
        'IFERROR(DATEVALUE(LEFT(INDEX($B$5:$B$33,MATCH("SIMULATED_NOW_ISO",$A$5:$A$33,0)),10))+'
        'TIMEVALUE(MID(INDEX($B$5:$B$33,MATCH("SIMULATED_NOW_ISO",$A$5:$A$33,0)),12,8)),NOW()),NOW())',
        STYLE_DATETIME,
        is_formula=True,
    )
    s_settings.set_cell(35, 3, "Auto-computed IST clock (uses SIMULATED_NOW_ISO when TEST_MODE=TRUE)", STYLE_DATA)
    s_settings.set_cell(35, 4, "Computed", STYLE_DATA)

    users = [
        ["admin@opspilot360.test.local", "System Admin (Test)", "Admin", "leadership@opspilot360.test.local", True],
        ["manager@opspilot360.test.local", "Operations Manager (Test)", "Manager", "leadership@opspilot360.test.local", True],
        ["leadership@opspilot360.test.local", "Executive Leadership (Test)", "Admin", "", True],
        ["employee.a@opspilot360.test.local", "Employee A", "Employee", "manager@opspilot360.test.local", True],
        ["employee.b@opspilot360.test.local", "Employee B", "Employee", "manager@opspilot360.test.local", True],
        ["employee.c@opspilot360.test.local", "Employee C", "Employee", "manager@opspilot360.test.local", True],
        ["employee.d@opspilot360.test.local", "Employee D", "Employee", "manager@opspilot360.test.local", True],
    ]
    for idx, u in enumerate(users, start=5):
        s_settings.set_row(idx, 6, u, STYLE_DATA)

    s_settings.add_list_validation("H5:H100", '"Admin,Manager,Employee"')
    s_settings.add_list_validation("J5:J100", '"TRUE,FALSE"')
    s_settings.freeze_row = 4
    s_settings.col_widths = {1: 28, 2: 34, 3: 52, 4: 15, 5: 4, 6: 34, 7: 24, 8: 13, 9: 32, 10: 10}

    # 2. Task Master (27 cols A..AA)
    s_tm = SheetBuilder("Task Master")
    tm_headers = [
        "Task ID", "Task Name", "Category", "Priority", "Assigned Employee", "Employee Email",
        "Manager Email", "Frequency Type", "Frequency Days", "Due Time (IST)", "Requires Ticket ID",
        "Requires Proof", "Active", "Current Cycle ID", "Cycle Number", "Cycle Start Date",
        "Current Due DateTime", "Current Status", "Last Completed At", "Last Completed By",
        "Last Ticket / Proof Ref", "Last Verification Status", "Notification State", "SOP Notes",
        "Created At", "Updated At", "Updated By"
    ]
    s_tm.banner(
        len(tm_headers),
        "OPSPILOT 360 - TASK MASTER (RECURRING TASK REGISTRY)",
        "Single source of truth for recurring tasks, priority, and active cycles. Admins manage tasks via Allo Ops -> Admin Console.",
    )
    s_tm.headers(4, 1, tm_headers)

    def tm_status_formula(r: int) -> str:
        return (
            f'=IF(A{r}="","",IF(M{r}=FALSE,"Inactive",'
            f'IF(\'System Settings\'!$B$35 > Q{r} + TIME(0,VALUE(INDEX(\'System Settings\'!$B$5:$B$33,MATCH("PENDING_GRACE_MINUTES",\'System Settings\'!$A$5:$A$33,0))),0),"Overdue","Pending")))'
        )

    default_tasks = [
        [
            "TSK-001", "Daily Operations Update", "Daily WhatsApp", "High", "Employee A",
            "employee.a@opspilot360.test.local", "manager@opspilot360.test.local",
            "DAILY_WORKING_DAY", 1, "18:00", False, True, True, "TSK-001-C0001", 1,
            now_dt, daily_due, tm_status_formula(5), "", "", "", "", "NONE",
            "Share daily operations update on WhatsApp and submit WhatsApp update reference (no Ticket ID required).",
            now_dt, now_dt, "admin@opspilot360.test.local"
        ],
        [
            "TSK-002", "Portal Task A", "Portal Task", "High", "Employee B",
            "employee.b@opspilot360.test.local", "manager@opspilot360.test.local",
            "EVERY_N_DAYS", 7, "18:00", True, True, True, "TSK-002-C0001", 1,
            now_dt, due_7, tm_status_formula(6), "", "", "", "", "NONE",
            "Weekly portal reconciliation task (every 7 days). Ticket ID and proof required.",
            now_dt, now_dt, "admin@opspilot360.test.local"
        ],
        [
            "TSK-003", "Portal Task B", "Portal Task", "Medium", "Employee C",
            "employee.c@opspilot360.test.local", "manager@opspilot360.test.local",
            "EVERY_N_DAYS", 15, "18:00", True, True, True, "TSK-003-C0001", 1,
            now_dt, due_15, tm_status_formula(7), "", "", "", "", "NONE",
            "Bi-monthly portal compliance task (every 15 days). Ticket ID and proof required.",
            now_dt, now_dt, "admin@opspilot360.test.local"
        ],
        [
            "TSK-004", "Portal Task C", "Portal Task", "Medium", "Employee D",
            "employee.d@opspilot360.test.local", "manager@opspilot360.test.local",
            "EVERY_N_DAYS", 30, "18:00", True, True, True, "TSK-004-C0001", 1,
            now_dt, due_30, tm_status_formula(8), "", "", "", "", "NONE",
            "Monthly portal audit task (every 30 days). Ticket ID and proof required.",
            now_dt, now_dt, "admin@opspilot360.test.local"
        ],
    ]
    for r_idx, row in enumerate(default_tasks, start=5):
        for c_idx, val in enumerate(row, start=1):
            st = STYLE_DATA
            if c_idx in (16, 17):
                st = STYLE_DATE
            elif c_idx in (19, 25, 26):
                st = STYLE_DATETIME
            s_tm.set_cell(r_idx, c_idx, val, style=st, is_formula=(isinstance(val, str) and val.startswith("=")))

    s_tm.add_list_validation("C5:C200", '"Daily WhatsApp,Portal Task"')
    s_tm.add_list_validation("D5:D200", '"High,Medium,Low"')
    s_tm.add_list_validation("H5:H200", '"DAILY_WORKING_DAY,EVERY_N_DAYS"')
    s_tm.add_list_validation("K5:M200", '"TRUE,FALSE"')
    s_tm.add_text_cf("R5:R200", "Completed", 0, 1)
    s_tm.add_text_cf("R5:R200", "Pending", 1, 2)
    s_tm.add_text_cf("R5:R200", "Overdue", 2, 3)
    s_tm.add_text_cf("R5:R200", "Inactive", 3, 4)
    s_tm.add_text_cf("D5:D200", "High", 2, 5)
    s_tm.add_text_cf("D5:D200", "Medium", 1, 6)
    s_tm.freeze_row = 4
    s_tm.freeze_col = 2
    s_tm.autofilter = "A4:AA200"
    s_tm.col_widths = {1: 12, 2: 26, 3: 16, 4: 12, 5: 18, 6: 32, 7: 30, 8: 20, 9: 14, 14: 18, 16: 18, 17: 20, 18: 14, 19: 20, 22: 20, 23: 20, 24: 40, 25: 20, 26: 20, 27: 28}

    # 3. Completion History (25 cols A..Y)
    s_ch = SheetBuilder("Completion History")
    ch_headers = [
        "Completion ID", "Task ID", "Task Name", "Priority", "Cycle ID", "Cycle #",
        "Employee Name", "Employee Email", "Due DateTime (IST)", "Completed At (IST)",
        "Timeliness", "Delay Hours", "Ticket ID", "WhatsApp Shared",
        "Proof / Update Ref", "Employee Remarks", "Drive File URL", "Channel",
        "Recorded By", "Submission Token", "Idempotency Key",
        "Verification Status", "Verified By", "Verified At", "Manager Remarks"
    ]
    s_ch.banner(len(ch_headers), "OPSPILOT 360 - COMPLETION HISTORY & VERIFICATION LEDGER", "Append-only completion log with Ticket/WhatsApp proof, employee remarks, duplicate tokens, and manager verification.")
    s_ch.headers(4, 1, ch_headers)
    s_ch.add_text_cf("K5:K2000", "On Time", 0, 1)
    s_ch.add_text_cf("K5:K2000", "Late", 1, 2)
    s_ch.add_text_cf("V5:V2000", "Verified", 0, 3)
    s_ch.add_text_cf("V5:V2000", "Pending Verification", 1, 4)
    s_ch.add_text_cf("V5:V2000", "Rejected", 2, 5)
    s_ch.freeze_row = 4
    s_ch.freeze_col = 5
    s_ch.autofilter = "A4:Y2000"
    s_ch.col_widths = {1: 15, 2: 12, 3: 24, 4: 12, 5: 18, 7: 18, 8: 30, 9: 20, 10: 20, 11: 13, 13: 18, 15: 28, 16: 26, 17: 26, 22: 20, 25: 28}

    # 4. Escalation Log (26 cols A..Z)
    s_el = SheetBuilder("Escalation Log")
    el_headers = [
        "Escalation ID", "Task ID", "Task Name", "Priority", "Cycle ID", "Employee Name",
        "Employee Email", "Manager Email", "Due DateTime (IST)", "Issue Detected At (IST)",
        "Issue Status", "Overdue Hours", "First Alert Sent At", "Follow-Up 24h Sent At",
        "Leadership Escalated At", "Escalation Reason", "Manager Ack Status",
        "Manager Ack By", "Manager Ack At", "Manager Comments", "Action Taken",
        "Resolved At", "Resolution Note", "Delivery Mode", "Notified Recipients", "Notification Keys"
    ]
    s_el.banner(len(el_headers), "OPSPILOT 360 - ESCALATION LOG, MOCK TEST NOTIFICATIONS & MANAGER ACKNOWLEDGEMENTS", "Tracks overdue cycles, mock/live SLA notifications, Manager acknowledgements, completion rejections, and Leadership escalations.")
    s_el.headers(4, 1, el_headers)
    s_el.add_text_cf("K5:K1000", "Resolved", 0, 1)
    s_el.add_text_cf("K5:K1000", "Acknowledged", 0, 2)
    s_el.add_text_cf("K5:K1000", "Mgr Alerted", 1, 3)
    s_el.add_text_cf("K5:K1000", "Follow-Up 24h Sent", 1, 4)
    s_el.add_text_cf("K5:K1000", "Leadership Escalated", 2, 5)
    s_el.add_text_cf("K5:K1000", "Completion Rejected", 2, 6)
    s_el.add_text_cf("Q5:Q1000", "Acknowledged", 0, 7)
    s_el.add_text_cf("Q5:Q1000", "Pending", 1, 8)
    s_el.freeze_row = 4
    s_el.freeze_col = 5
    s_el.autofilter = "A4:Z1000"
    s_el.col_widths = {1: 15, 2: 12, 3: 24, 4: 12, 5: 18, 7: 30, 8: 30, 9: 20, 10: 20, 11: 20, 17: 18, 20: 28, 21: 28, 24: 20, 26: 30}

    # 5. Audit Log
    s_al = SheetBuilder("Audit Log")
    al_headers = ["Audit ID", "Timestamp (IST)", "Actor Email", "Actor Role", "Action Type", "Target Entity", "Outcome", "Details", "Environment"]
    s_al.banner(len(al_headers), "OPSPILOT 360 - SECURITY & SYSTEM AUDIT LOG", "Protected immutable security, mock notification, verification, and operational trail.")
    s_al.headers(4, 1, al_headers)
    s_al.add_text_cf("G5:G5000", "SUCCESS", 0, 1)
    s_al.add_text_cf("G5:G5000", "DENIED", 2, 2)
    s_al.add_text_cf("G5:G5000", "ERROR", 2, 3)
    s_al.freeze_row = 4
    s_al.autofilter = "A4:I5000"
    s_al.col_widths = {1: 14, 2: 20, 3: 30, 4: 12, 5: 22, 6: 22, 7: 16, 8: 48, 9: 13}

    # 6. Employee Workspace (10 cols A..J)
    s_ew = SheetBuilder("Employee Workspace")
    s_ew.banner(
        10,
        "OPSPILOT 360 - EMPLOYEE WORKSPACE (SINGLE TASK SUBMISSION LOCATION)",
        "1) Filter name in B3  2) Select Task ID in B6  3) Portal: enter Ticket ID & Proof; Daily: tick WhatsApp & enter Update Ref -> Tick H6 to SUBMIT.",
    )
    s_ew.set_cell(3, 1, "Filter Employee:", STYLE_DATA_BOLD)
    s_ew.set_cell(3, 2, "ALL", STYLE_UNLOCKED_BOLD)
    s_ew.set_cell(3, 4, "Web Portal:", STYLE_DATA_BOLD)
    s_ew.set_cell(3, 5, "Recommended: Allo Ops -> Open Employee Workspace Portal (supports Remarks & Drive file proof upload)", STYLE_SUBTITLE)
    s_ew.merge(3, 5, 3, 10)

    s_ew.set_cell(5, 1, "SUBMIT PANEL", STYLE_SECTION_HDR)
    s_ew.headers(5, 2, [
        "Task ID (Select)", "Task Name (Auto)", "Current Cycle ID (Auto)",
        "Ticket ID (Portal Only)", "WhatsApp Shared? (Daily)", "Proof / Update Ref (Required)", "SUBMIT (Tick Box)"
    ])
    s_ew.set_cell(5, 9, "Employee Remarks (Optional)", STYLE_TBL_HEADER)
    s_ew.set_cell(5, 10, "Guidance", STYLE_TBL_HEADER)

    s_ew.set_cell(6, 2, "", STYLE_INPUT_UNLOCKED)
    s_ew.set_cell(6, 3, '=IFERROR(INDEX(\'Task Master\'!B$5:B$104,MATCH(B6,\'Task Master\'!A$5:A$104,0)),"")', STYLE_DATA, is_formula=True)
    s_ew.set_cell(6, 4, '=IFERROR(INDEX(\'Task Master\'!N$5:N$104,MATCH(B6,\'Task Master\'!A$5:A$104,0)),"")', STYLE_DATA, is_formula=True)
    s_ew.set_cell(6, 5, "", STYLE_INPUT_UNLOCKED)
    s_ew.set_cell(6, 6, False, STYLE_INPUT_UNLOCKED)
    s_ew.set_cell(6, 7, "", STYLE_INPUT_UNLOCKED)
    s_ew.set_cell(6, 8, False, STYLE_INPUT_UNLOCKED)
    s_ew.set_cell(6, 9, "", STYLE_INPUT_UNLOCKED)
    s_ew.set_cell(
        6,
        10,
        '=IF(B6="","Select Task ID",IFERROR(IF(INDEX(\'Task Master\'!K$5:K$104,MATCH(B6,\'Task Master\'!A$5:A$104,0))=TRUE,"Portal: Ticket ID & Proof Ref required","Daily: Tick WhatsApp & enter Update Ref (No Ticket)"),"Select valid Task ID"))',
        STYLE_DATA,
        is_formula=True,
    )
    s_ew.row_heights[6] = 28

    s_ew.set_cell(7, 1, "Submission Result:", STYLE_DATA_BOLD)
    s_ew.set_cell(7, 2, "Ready. Select Task ID in B6, fill required proof/WhatsApp reference in G6, and tick H6 to submit.", STYLE_DATA)
    s_ew.merge(7, 2, 7, 10)

    s_ew.set_cell(10, 1, "ASSIGNED RECURRING TASKS, PRIORITY & OVERDUE TRACKER (READ-ONLY)", STYLE_SECTION_HDR)
    for c in range(2, 11):
        s_ew.set_cell(10, c, "", STYLE_SECTION_HDR)
    s_ew.merge(10, 1, 10, 10)
    s_ew.headers(11, 1, [
        "Task ID", "Task Name", "Priority", "Assigned Employee", "Cycle ID",
        "Frequency", "Due DateTime (IST)", "Status", "Last Completed At", "Verification"
    ])
    for idx in range(20):
        tm_r = 5 + idx
        ew_r = 12 + idx
        cond = f'AND(\'Task Master\'!A{tm_r}<>"",\'Task Master\'!M{tm_r}=TRUE,OR($B$3="ALL",$B$3="",\'Task Master\'!E{tm_r}=$B$3))'
        s_ew.set_cell(ew_r, 1, f'=IF({cond},\'Task Master\'!A{tm_r},"")', STYLE_DATA, is_formula=True)
        s_ew.set_cell(ew_r, 2, f'=IF({cond},\'Task Master\'!B{tm_r},"")', STYLE_DATA, is_formula=True)
        s_ew.set_cell(ew_r, 3, f'=IF({cond},\'Task Master\'!D{tm_r},"")', STYLE_DATA, is_formula=True)
        s_ew.set_cell(ew_r, 4, f'=IF({cond},\'Task Master\'!E{tm_r},"")', STYLE_DATA, is_formula=True)
        s_ew.set_cell(ew_r, 5, f'=IF({cond},\'Task Master\'!N{tm_r},"")', STYLE_DATA, is_formula=True)
        s_ew.set_cell(ew_r, 6, f'=IF({cond},IF(\'Task Master\'!H{tm_r}="DAILY_WORKING_DAY","Daily working day","Every "&\'Task Master\'!I{tm_r}&" days"),"")', STYLE_DATA, is_formula=True)
        s_ew.set_cell(ew_r, 7, f'=IF({cond},\'Task Master\'!Q{tm_r},"")', STYLE_DATE, is_formula=True)
        s_ew.set_cell(ew_r, 8, f'=IF({cond},\'Task Master\'!R{tm_r},"")', STYLE_DATA, is_formula=True)
        s_ew.set_cell(ew_r, 9, f'=IF({cond},\'Task Master\'!S{tm_r},"")', STYLE_DATETIME, is_formula=True)
        s_ew.set_cell(ew_r, 10, f'=IF({cond},\'Task Master\'!V{tm_r},"")', STYLE_DATA, is_formula=True)

    s_ew.set_cell(34, 1, "COMPLETION HISTORY & VERIFICATION STATUS (FILTERED BY EMPLOYEE)", STYLE_SECTION_HDR)
    for c in range(2, 11):
        s_ew.set_cell(34, c, "", STYLE_SECTION_HDR)
    s_ew.merge(34, 1, 34, 10)
    s_ew.headers(35, 1, [
        "Completion ID", "Task ID", "Task Name", "Priority", "Cycle ID", "Employee",
        "Completed At (IST)", "Ticket / WhatsApp", "Timeliness", "Verification Status"
    ])
    for idx in range(15):
        ch_r = 5 + idx
        ew_r = 36 + idx
        cond = f'AND(\'Completion History\'!A{ch_r}<>"",OR($B$3="ALL",$B$3="",\'Completion History\'!G{ch_r}=$B$3))'
        s_ew.set_cell(ew_r, 1, f'=IF({cond},\'Completion History\'!A{ch_r},"")', STYLE_DATA, is_formula=True)
        s_ew.set_cell(ew_r, 2, f'=IF({cond},\'Completion History\'!B{ch_r},"")', STYLE_DATA, is_formula=True)
        s_ew.set_cell(ew_r, 3, f'=IF({cond},\'Completion History\'!C{ch_r},"")', STYLE_DATA, is_formula=True)
        s_ew.set_cell(ew_r, 4, f'=IF({cond},\'Completion History\'!D{ch_r},"")', STYLE_DATA, is_formula=True)
        s_ew.set_cell(ew_r, 5, f'=IF({cond},\'Completion History\'!E{ch_r},"")', STYLE_DATA, is_formula=True)
        s_ew.set_cell(ew_r, 6, f'=IF({cond},\'Completion History\'!G{ch_r},"")', STYLE_DATA, is_formula=True)
        s_ew.set_cell(ew_r, 7, f'=IF({cond},\'Completion History\'!J{ch_r},"")', STYLE_DATETIME, is_formula=True)
        s_ew.set_cell(ew_r, 8, f'=IF({cond},IF(\'Completion History\'!M{ch_r}<>"",\'Completion History\'!M{ch_r},"WhatsApp Shared"),"")', STYLE_DATA, is_formula=True)
        s_ew.set_cell(ew_r, 9, f'=IF({cond},\'Completion History\'!K{ch_r},"")', STYLE_DATA, is_formula=True)
        s_ew.set_cell(ew_r, 10, f'=IF({cond},\'Completion History\'!V{ch_r},"")', STYLE_DATA, is_formula=True)

    s_ew.add_list_validation("B3", '"ALL,Employee A,Employee B,Employee C,Employee D"')
    s_ew.add_list_validation("B6", "='Task Master'!$A$5:$A$104")
    s_ew.add_list_validation("F6", '"TRUE,FALSE"')
    s_ew.add_list_validation("H6", '"TRUE,FALSE"')
    s_ew.add_text_cf("H12:H31", "Completed", 0, 1)
    s_ew.add_text_cf("H12:H31", "Pending", 1, 2)
    s_ew.add_text_cf("H12:H31", "Overdue", 2, 3)
    s_ew.add_text_cf("C12:C31", "High", 2, 4)
    s_ew.add_text_cf("C12:C31", "Medium", 1, 5)
    s_ew.unlocked_ranges = [(3, 2, 3, 2), (6, 2, 6, 2), (6, 5, 6, 9)]
    s_ew.freeze_row = 4
    s_ew.col_widths = {1: 18, 2: 24, 3: 18, 4: 20, 5: 20, 6: 22, 7: 26, 8: 16, 9: 24, 10: 30}

    # 7. Manager Dashboard (9 cols A..I)
    s_md = SheetBuilder("Manager Dashboard")
    s_md.banner(
        9,
        "OPSPILOT 360 - MANAGER OPERATIONS, PENDING TASK REPORT & ESCALATION DASHBOARD",
        "Live SLA health, employee performance, completion verification, pending task report, and leadership escalations.",
    )
    s_md.set_cell(3, 1, "Filter Employee:", STYLE_DATA_BOLD)
    s_md.set_cell(3, 2, "ALL", STYLE_DATA_BOLD)
    s_md.set_cell(3, 4, "Effective Clock:", STYLE_DATA_BOLD)
    s_md.set_cell(3, 5, "='System Settings'!B35", STYLE_DATETIME, is_formula=True)
    s_md.set_cell(3, 6, "Mode:", STYLE_DATA_BOLD)
    s_md.set_cell(3, 7, '=IF(UPPER(INDEX(\'System Settings\'!B5:B33,MATCH("TEST_MODE",\'System Settings\'!A5:A33,0))&"")="TRUE","TEST MODE (MOCK EMAILS)","PRODUCTION LIVE")', STYLE_DATA_BOLD, is_formula=True)
    s_md.merge(3, 7, 3, 9)

    s_md.set_row(5, 1, [
        "Total Assigned", "Completed Cycles", "Pending Tasks", "Overdue Tasks",
        "On-Time Rate", "Pending Verification", "Pending Mgr Ack", "Acknowledged", "Leadership Escalations"
    ], STYLE_KPI_LABEL)
    s_md.set_cell(6, 1, '=COUNTIF(\'Task Master\'!M5:M200,TRUE)', STYLE_KPI_VAL, is_formula=True)
    s_md.set_cell(6, 2, '=COUNTIF(\'Completion History\'!A5:A5000,"?*")', STYLE_KPI_GREEN, is_formula=True)
    s_md.set_cell(6, 3, '=COUNTIFS(\'Task Master\'!M5:M200,TRUE,\'Task Master\'!R5:R200,"Pending")', STYLE_KPI_YELLOW, is_formula=True)
    s_md.set_cell(6, 4, '=COUNTIFS(\'Task Master\'!M5:M200,TRUE,\'Task Master\'!R5:R200,"Overdue")', STYLE_KPI_RED, is_formula=True)
    s_md.set_cell(6, 5, '=IFERROR(COUNTIF(\'Completion History\'!K5:K5000,"On Time")/COUNTIF(\'Completion History\'!A5:A5000,"?*"),1)', STYLE_KPI_PCT, is_formula=True)
    s_md.set_cell(6, 6, '=COUNTIF(\'Completion History\'!V5:V5000,"Pending Verification")', STYLE_KPI_YELLOW, is_formula=True)
    s_md.set_cell(6, 7, '=COUNTIFS(\'Escalation Log\'!Q5:Q2000,"Pending",\'Escalation Log\'!K5:K2000,"<>Resolved")', STYLE_KPI_YELLOW, is_formula=True)
    s_md.set_cell(6, 8, '=COUNTIF(\'Escalation Log\'!Q5:Q2000,"Acknowledged")', STYLE_KPI_GREEN, is_formula=True)
    s_md.set_cell(6, 9, '=COUNTIFS(\'Escalation Log\'!A5:A2000,"?*",\'Escalation Log\'!P5:P2000,"?*")', STYLE_KPI_RED, is_formula=True)
    s_md.row_heights[6] = 32

    s_md.set_cell(8, 1, "EMPLOYEE-WISE PERFORMANCE BREAKDOWN", STYLE_SECTION_HDR)
    for c in range(2, 10):
        s_md.set_cell(8, c, "", STYLE_SECTION_HDR)
    s_md.merge(8, 1, 8, 9)
    s_md.headers(9, 1, ["Employee Name", "Employee Email", "Assigned Active", "Pending", "Overdue", "Completed Total", "On-Time Rate", "Pending Verification", "Open Escalations"])
    for r in range(10, 20):
        s_row = r - 5
        s_md.set_cell(r, 1, f'=IF(\'System Settings\'!H{s_row}="Employee",\'System Settings\'!G{s_row},"")', STYLE_DATA, is_formula=True)
        s_md.set_cell(r, 2, f'=IF(A{r}="","",\'System Settings\'!F{s_row})', STYLE_DATA, is_formula=True)
        s_md.set_cell(r, 3, f'=IF(A{r}="","",COUNTIFS(\'Task Master\'!$F$5:$F$200,B{r},\'Task Master\'!$M$5:$M$200,TRUE))', STYLE_DATA, is_formula=True)
        s_md.set_cell(r, 4, f'=IF(A{r}="","",COUNTIFS(\'Task Master\'!$F$5:$F$200,B{r},\'Task Master\'!$M$5:$M$200,TRUE,\'Task Master\'!$R$5:$R$200,"Pending"))', STYLE_DATA, is_formula=True)
        s_md.set_cell(r, 5, f'=IF(A{r}="","",COUNTIFS(\'Task Master\'!$F$5:$F$200,B{r},\'Task Master\'!$M$5:$M$200,TRUE,\'Task Master\'!$R$5:$R$200,"Overdue"))', STYLE_DATA, is_formula=True)
        s_md.set_cell(r, 6, f'=IF(A{r}="","",COUNTIF(\'Completion History\'!$H$5:$H$5000,B{r}))', STYLE_DATA, is_formula=True)
        s_md.set_cell(r, 7, f'=IF(A{r}="","",IFERROR(COUNTIFS(\'Completion History\'!$H$5:$H$5000,B{r},\'Completion History\'!$K$5:$K$5000,"On Time")/F{r},1))', STYLE_PCT, is_formula=True)
        s_md.set_cell(r, 8, f'=IF(A{r}="","",COUNTIFS(\'Completion History\'!$H$5:$H$5000,B{r},\'Completion History\'!$V$5:$V$5000,"Pending Verification"))', STYLE_DATA, is_formula=True)
        s_md.set_cell(r, 9, f'=IF(A{r}="","",COUNTIFS(\'Escalation Log\'!$G$5:$G$2000,B{r},\'Escalation Log\'!$K$5:$K$2000,"<>Resolved"))', STYLE_DATA, is_formula=True)

    s_md.set_cell(21, 1, "EMPLOYEE PENDING TASK REPORT (PENDING & OVERDUE BY DUE DATE)", STYLE_SECTION_HDR)
    for c in range(2, 10):
        s_md.set_cell(21, c, "", STYLE_SECTION_HDR)
    s_md.merge(21, 1, 21, 9)
    s_md.headers(22, 1, ["Task ID", "Task Name", "Priority", "Employee", "Cycle ID", "Due DateTime (IST)", "Status", "Notification State", "Last Verification"])
    for idx in range(12):
        tm_r = 5 + idx
        md_r = 23 + idx
        cond = f'AND(\'Task Master\'!A{tm_r}<>"",\'Task Master\'!M{tm_r}=TRUE)'
        s_md.set_cell(md_r, 1, f'=IF({cond},\'Task Master\'!A{tm_r},"")', STYLE_DATA, is_formula=True)
        s_md.set_cell(md_r, 2, f'=IF({cond},\'Task Master\'!B{tm_r},"")', STYLE_DATA, is_formula=True)
        s_md.set_cell(md_r, 3, f'=IF({cond},\'Task Master\'!D{tm_r},"")', STYLE_DATA, is_formula=True)
        s_md.set_cell(md_r, 4, f'=IF({cond},\'Task Master\'!E{tm_r},"")', STYLE_DATA, is_formula=True)
        s_md.set_cell(md_r, 5, f'=IF({cond},\'Task Master\'!N{tm_r},"")', STYLE_DATA, is_formula=True)
        s_md.set_cell(md_r, 6, f'=IF({cond},\'Task Master\'!Q{tm_r},"")', STYLE_DATE, is_formula=True)
        s_md.set_cell(md_r, 7, f'=IF({cond},\'Task Master\'!R{tm_r},"")', STYLE_DATA, is_formula=True)
        s_md.set_cell(md_r, 8, f'=IF({cond},\'Task Master\'!W{tm_r},"")', STYLE_DATA, is_formula=True)
        s_md.set_cell(md_r, 9, f'=IF({cond},\'Task Master\'!V{tm_r},"")', STYLE_DATA, is_formula=True)

    s_md.add_text_cf("G23:G34", "Completed", 0, 1)
    s_md.add_text_cf("G23:G34", "Pending", 1, 2)
    s_md.add_text_cf("G23:G34", "Overdue", 2, 3)
    s_md.add_text_cf("C23:C34", "High", 2, 4)
    s_md.add_text_cf("C23:C34", "Medium", 1, 5)
    s_md.freeze_row = 4
    s_md.col_widths = {1: 20, 2: 32, 3: 14, 4: 18, 5: 18, 6: 20, 7: 16, 8: 22, 9: 22}

    # 8. Dashboard (9 cols A..I)
    s_dash = SheetBuilder("Dashboard")
    s_dash.banner(
        9,
        "OPSPILOT 360 - AI OPERATIONS & RECURRING TASK CONTROL CENTER (ALLO INNOWARE)",
        "Task Creation -> Assignment -> Due Date -> Employee Completion -> Manager Verification -> Pending Report -> Alert -> Ack -> Escalation -> Next Cycle.",
    )
    s_dash.set_cell(3, 1, "Environment:", STYLE_DATA_BOLD)
    s_dash.set_cell(3, 2, "='Manager Dashboard'!G3", STYLE_DATA_BOLD, is_formula=True)
    s_dash.merge(3, 2, 3, 3)
    s_dash.set_cell(3, 4, "Last Automation Run:", STYLE_DATA_BOLD)
    s_dash.set_cell(3, 5, '=IF(INDEX(\'System Settings\'!B5:B33,MATCH("TRIGGER_HEARTBEAT_LAST",\'System Settings\'!A5:A33,0))="","Not Run Yet",INDEX(\'System Settings\'!B5:B33,MATCH("TRIGGER_HEARTBEAT_LAST",\'System Settings\'!A5:A33,0)))', STYLE_DATA, is_formula=True)
    s_dash.merge(3, 5, 3, 6)
    s_dash.set_cell(3, 7, "Trigger Health:", STYLE_DATA_BOLD)
    s_dash.set_cell(3, 8, '=IF(E3="Not Run Yet","PENDING SETUP",IFERROR(IF((\'System Settings\'!B35-DATEVALUE(LEFT(E3,10))-TIMEVALUE(MID(E3,12,8)))*24<=VALUE(INDEX(\'System Settings\'!B5:B33,MATCH("TRIGGER_HEALTH_MAX_GAP_HOURS",\'System Settings\'!A5:A33,0))),"HEALTHY","STALE ALERT"),"PENDING SETUP"))', STYLE_DATA_BOLD, is_formula=True)
    s_dash.merge(3, 8, 3, 9)

    s_dash.set_row(5, 1, ["Active Recurring Tasks", "Pending", "Overdue", "Completed Cycles", "Pending Verification", "Open Escalations", "On-Time Rate"], STYLE_KPI_LABEL)
    s_dash.set_cell(6, 1, "='Manager Dashboard'!A6", STYLE_KPI_VAL, is_formula=True)
    s_dash.set_cell(6, 2, "='Manager Dashboard'!C6", STYLE_KPI_YELLOW, is_formula=True)
    s_dash.set_cell(6, 3, "='Manager Dashboard'!D6", STYLE_KPI_RED, is_formula=True)
    s_dash.set_cell(6, 4, "='Manager Dashboard'!B6", STYLE_KPI_GREEN, is_formula=True)
    s_dash.set_cell(6, 5, "='Manager Dashboard'!F6", STYLE_KPI_YELLOW, is_formula=True)
    s_dash.set_cell(6, 6, '=COUNTIFS(\'Escalation Log\'!A5:A2000,"?*",\'Escalation Log\'!K5:K2000,"<>Resolved")', STYLE_KPI_VAL, is_formula=True)
    s_dash.set_cell(6, 7, "='Manager Dashboard'!E6", STYLE_KPI_PCT, is_formula=True)
    s_dash.row_heights[6] = 32

    s_dash.set_cell(8, 1, "QUICK ROLE ACCESS & WORKFLOW NAVIGATION", STYLE_SECTION_HDR)
    for c in range(2, 10):
        s_dash.set_cell(8, c, "", STYLE_SECTION_HDR)
    s_dash.merge(8, 1, 8, 9)
    s_dash.headers(9, 1, ["Role", "Operating Interface", "Primary Actions"])
    s_dash.set_row(10, 1, ["Employee", "Allo Ops -> Employee Workspace Portal OR Employee Workspace tab", "View tasks/priority/due dates, complete Daily WhatsApp (no Ticket ID, ref required) or Portal Ticket + proof & remarks."], STYLE_DATA)
    s_dash.set_row(11, 1, ["Manager", "Allo Ops -> Manager Console OR Manager Dashboard tab", "Inspect all tasks & Pending Task Report, Verify/Reject completions with remarks, Acknowledge overdue issues."], STYLE_DATA)
    s_dash.set_row(12, 1, ["Admin", "Allo Ops -> Admin Console OR System Settings tab", "Manage Task Master, Role Directory, System Settings (TEST_MODE/SLA), Triggers, and Run Automated Tests."], STYLE_DATA)

    s_dash.set_cell(14, 1, "ACTIVE RECURRING TASKS - LIVE SNAPSHOT", STYLE_SECTION_HDR)
    for c in range(2, 10):
        s_dash.set_cell(14, c, "", STYLE_SECTION_HDR)
    s_dash.merge(14, 1, 14, 9)
    s_dash.headers(15, 1, ["Task ID", "Task Name", "Priority", "Assigned To", "Cycle ID", "Frequency", "Due DateTime (IST)", "Status", "Last Completed"])
    for idx in range(12):
        tm_r = 5 + idx
        d_r = 16 + idx
        cond = f'AND(\'Task Master\'!A{tm_r}<>"",\'Task Master\'!M{tm_r}=TRUE)'
        s_dash.set_cell(d_r, 1, f'=IF({cond},\'Task Master\'!A{tm_r},"")', STYLE_DATA, is_formula=True)
        s_dash.set_cell(d_r, 2, f'=IF({cond},\'Task Master\'!B{tm_r},"")', STYLE_DATA, is_formula=True)
        s_dash.set_cell(d_r, 3, f'=IF({cond},\'Task Master\'!D{tm_r},"")', STYLE_DATA, is_formula=True)
        s_dash.set_cell(d_r, 4, f'=IF({cond},\'Task Master\'!E{tm_r},"")', STYLE_DATA, is_formula=True)
        s_dash.set_cell(d_r, 5, f'=IF({cond},\'Task Master\'!N{tm_r},"")', STYLE_DATA, is_formula=True)
        s_dash.set_cell(d_r, 6, f'=IF({cond},IF(\'Task Master\'!H{tm_r}="DAILY_WORKING_DAY","Daily working day","Every "&\'Task Master\'!I{tm_r}&" days"),"")', STYLE_DATA, is_formula=True)
        s_dash.set_cell(d_r, 7, f'=IF({cond},\'Task Master\'!Q{tm_r},"")', STYLE_DATE, is_formula=True)
        s_dash.set_cell(d_r, 8, f'=IF({cond},\'Task Master\'!R{tm_r},"")', STYLE_DATA, is_formula=True)
        s_dash.set_cell(d_r, 9, f'=IF({cond},\'Task Master\'!S{tm_r},"")', STYLE_DATETIME, is_formula=True)

    s_dash.add_text_cf("H16:H27", "Completed", 0, 1)
    s_dash.add_text_cf("H16:H27", "Pending", 1, 2)
    s_dash.add_text_cf("H16:H27", "Overdue", 2, 3)
    s_dash.add_text_cf("C16:C27", "High", 2, 4)
    s_dash.add_text_cf("C16:C27", "Medium", 1, 5)
    s_dash.freeze_row = 4
    s_dash.col_widths = {1: 18, 2: 28, 3: 16, 4: 22, 5: 18, 6: 20, 7: 22, 8: 16, 9: 22}

    by_name = {s.name: s for s in [s_dash, s_tm, s_ew, s_ch, s_md, s_el, s_settings, s_al]}
    return [by_name[n] for n in SHEET_NAMES]


def write_xlsx(sheets: list[SheetBuilder], out_path: str):
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    content_types_sheets = "".join(
        f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
        f'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        for i in range(1, len(sheets) + 1)
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        f"{content_types_sheets}</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>'
    )
    wb_sheets = "".join(f'<sheet name="{escape(s.name)}" sheetId="{i}" r:id="rId{i}"/>' for i, s in enumerate(sheets, start=1))
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        "<workbookPr/>"
        f"<sheets>{wb_sheets}</sheets>"
        '<calcPr calcId="191029" fullCalcOnLoad="1"/>'
        "</workbook>"
    )
    wb_rels = "".join(
        f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
        for i in range(1, len(sheets) + 1)
    ) + f'<Relationship Id="rId{len(sheets)+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    wb_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f"{wb_rels}</Relationships>"
    )

    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels_xml)
        zf.writestr("xl/styles.xml", build_styles_xml())
        for i, sh in enumerate(sheets, start=1):
            zf.writestr(f"xl/worksheets/sheet{i}.xml", sh.to_xml())


def main():
    sheets = build_sheets()
    write_xlsx(sheets, OUT_PATH)
    print(f"Generated {OUT_PATH} ({os.path.getsize(OUT_PATH)} bytes) with {len(sheets)} sheets.")


if __name__ == "__main__":
    main()
