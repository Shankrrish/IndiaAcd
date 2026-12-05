"""
Excel & live HTML dashboard reporting for IndiaAcdBot.
Maintains UserInput.xlsx (Sheet1 + Archive) and UserInput_ExecutionStatus.html.
"""
import logging
import os
import time
from threading import Lock

import pandas as pd

logger = logging.getLogger(__name__)

REQUIRED_COLUMNS = [
    "Username",
    "Password",
    "Status",
    "Exception",
    "Candidate Name",
    "Time Spent",
    "Required Hours",
    "Due Date",
    "Last Updated",
    "Progress (%)",
]


def create_blank_template(excel_path: str) -> None:
    """Create an empty UserInput.xlsx template with Sheet1 and Archive headers."""
    parent = os.path.dirname(os.path.abspath(excel_path))
    if parent:
        os.makedirs(parent, exist_ok=True)
    blank = pd.DataFrame(columns=REQUIRED_COLUMNS)
    with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
        blank.to_excel(writer, sheet_name="Sheet1", index=False)
        blank.to_excel(writer, sheet_name="Archive", index=False)


def clean_candidate_frame(df: pd.DataFrame) -> pd.DataFrame:
    """Drop empty or NaN trailing rows and ensure all required columns exist."""
    if df is None or df.empty:
        return pd.DataFrame(columns=REQUIRED_COLUMNS)

    cleaned = df.copy()
    for col in REQUIRED_COLUMNS:
        if col not in cleaned.columns:
            cleaned[col] = ""

    if "Username" in cleaned.columns:
        users = cleaned["Username"].astype(str).str.strip()
        mask = cleaned["Username"].notna() & users.ne("") & users.str.lower().ne("nan")
        cleaned = cleaned[mask].copy()

    for col in cleaned.columns:
        cleaned[col] = cleaned[col].astype(object)
    return cleaned


class ExcelReport:
    """Thread-safe Excel workbook and live dark HTML dashboard manager."""

    def __init__(self, excel_path: str):
        self.excel_path = excel_path
        self.lock = Lock()
        self.started_at = pd.Timestamp.now().strftime("%d %b %Y, %I:%M:%S %p")
        self._sheet1_df = pd.DataFrame(columns=REQUIRED_COLUMNS)
        self._archive_df = pd.DataFrame(columns=REQUIRED_COLUMNS)
        self._ensure_workbook()

    def _read_sheets(self) -> tuple[pd.DataFrame, pd.DataFrame]:
        sheet1 = pd.read_excel(self.excel_path, sheet_name="Sheet1", engine="openpyxl", dtype=str, keep_default_na=False)
        try:
            archive = pd.read_excel(self.excel_path, sheet_name="Archive", engine="openpyxl", dtype=str, keep_default_na=False)
        except Exception:
            archive = pd.DataFrame(columns=REQUIRED_COLUMNS)
        return clean_candidate_frame(sheet1), clean_candidate_frame(archive)

    def _ensure_workbook(self) -> None:
        with self.lock:
            try:
                if not os.path.exists(self.excel_path):
                    create_blank_template(self.excel_path)
                    self._sheet1_df = pd.DataFrame(columns=REQUIRED_COLUMNS)
                    self._archive_df = pd.DataFrame(columns=REQUIRED_COLUMNS)
                    self.generate_html_report(self._sheet1_df, self._archive_df)
                    return

                raw_s1 = pd.read_excel(self.excel_path, sheet_name="Sheet1", engine="openpyxl", dtype=str, keep_default_na=False)
                missing = [col for col in REQUIRED_COLUMNS if col not in raw_s1.columns]
                self._sheet1_df, self._archive_df = self._read_sheets()
                if missing:
                    self._save(self._sheet1_df, self._archive_df)
                else:
                    self.generate_html_report(self._sheet1_df, self._archive_df)
            except Exception as exc:
                logger.error("[Reporting] Workbook initialization failed: %s", exc)

    def _save(self, df: pd.DataFrame, archive_df: pd.DataFrame | None = None) -> None:
        clean_s1 = clean_candidate_frame(df)
        clean_arch = clean_candidate_frame(archive_df) if archive_df is not None else pd.DataFrame(columns=REQUIRED_COLUMNS)
        self._sheet1_df = clean_s1
        self._archive_df = clean_arch

        # Always keep live HTML dashboard updated even if Excel is locked open by the user
        self.generate_html_report(clean_s1, clean_arch)

        for attempt in range(3):
            try:
                with pd.ExcelWriter(self.excel_path, engine="openpyxl", mode="w") as writer:
                    clean_s1.to_excel(writer, sheet_name="Sheet1", index=False)
                    clean_arch.to_excel(writer, sheet_name="Archive", index=False)
                return
            except PermissionError:
                if attempt < 2:
                    time.sleep(0.5)
                else:
                    logger.warning(
                        "[Reporting] '%s' is open/locked in Excel; HTML dashboard updated, Excel write will retry next cycle.",
                        os.path.basename(self.excel_path),
                    )
            except Exception as exc:
                logger.error("[Reporting] Failed to save workbook: %s", exc)
                return

    def update_status(self, username: str, status: str, exception: str | None = None, **kwargs) -> None:
        """Update status, optional exception, and metric columns for a candidate in Sheet1."""
        with self.lock:
            try:
                df = self._sheet1_df.copy()
                archive_df = self._archive_df.copy()
                mask = df["Username"].astype(str).str.strip() == str(username).strip()
                if not mask.any():
                    logger.warning("[Reporting] User %s not found in Sheet1", username)
                    return

                df.loc[mask, "Status"] = str(status)
                if exception is not None:
                    df.loc[mask, "Exception"] = str(exception)
                elif str(status).strip().lower() in ("completed", "in progress", "logged in", "refreshing"):
                    df.loc[mask, "Exception"] = ""

                for key, val in kwargs.items():
                    norm_key = key.lower().replace(" ", "_").replace("(", "").replace(")", "").replace("%", "")
                    matched_col = next(
                        (
                            col
                            for col in df.columns
                            if col.lower().replace(" ", "_").replace("(", "").replace(")", "").replace("%", "") == norm_key
                        ),
                        None,
                    )
                    if matched_col:
                        df.loc[mask, matched_col] = str(val)

                df.loc[mask, "Last Updated"] = pd.Timestamp.now().strftime("%Y-%m-%d %H:%M:%S")
                self._save(df, archive_df)
            except Exception as exc:
                logger.error("[Reporting] Update failed for %s: %s", username, exc)

    def archive_user(self, username: str, final_status: str = "Completed", **kwargs) -> None:
        """Update final metrics and move a completed candidate row from Sheet1 to Archive."""
        with self.lock:
            try:
                df = self._sheet1_df.copy()
                archive_df = self._archive_df.copy()
                mask = df["Username"].astype(str).str.strip() == str(username).strip()
                if not mask.any():
                    return

                row = df[mask].copy()
                row["Status"] = str(final_status)
                row["Exception"] = ""
                for key, val in kwargs.items():
                    if key in row.columns:
                        row[key] = str(val)
                row["Last Updated"] = pd.Timestamp.now().strftime("%Y-%m-%d %H:%M:%S")

                archive_df = pd.concat([archive_df, row], ignore_index=True)
                df = df[~mask].copy()
                self._save(df, archive_df)
                logger.info("[Reporting] Archived %s (%s)", username, final_status)
            except Exception as exc:
                logger.error("[Reporting] Archival failed for %s: %s", username, exc)

    def generate_html_report(self, df: pd.DataFrame, archive_df: pd.DataFrame | None = None) -> None:
        """Render responsive dark-themed HTML execution dashboard without exposing credentials or usernames."""
        try:
            html_path = os.path.splitext(self.excel_path)[0] + "_ExecutionStatus.html"
            active_df = clean_candidate_frame(df)
            archived_df = clean_candidate_frame(archive_df) if archive_df is not None else pd.DataFrame(columns=REQUIRED_COLUMNS)

            active_clean = active_df.where(active_df.notna(), "")
            archived_clean = archived_df.where(archived_df.notna(), "")
            full_df = pd.concat([active_clean, archived_clean], ignore_index=True)
            display_df = full_df.drop(columns=["Password", "Username"], errors="ignore")

            preferred_columns = [
                "Status",
                "Exception",
                "Candidate Name",
                "Time Spent",
                "Required Hours",
                "Progress (%)",
                "Due Date",
                "Last Updated",
            ]
            ordered = [c for c in preferred_columns if c in display_df.columns]
            ordered += [c for c in display_df.columns if c not in ordered]
            display_df = display_df[ordered]

            status_series = full_df.get("Status", pd.Series(dtype=str)).astype(str).str.lower()
            total_count = len(full_df.index)
            completed_count = int(status_series.str.contains("completed", regex=False).sum())
            failed_count = int(status_series.str.contains("fail|error", regex=True).sum())
            active_count = max(0, total_count - completed_count - failed_count)

            table_html = (
                display_df.to_html(index=False, border=0, classes="status-table", escape=True)
                if total_count
                else '<div class="empty">No candidates found in Sheet1.</div>'
            )
            updated = pd.Timestamp.now().strftime("%d %b %Y, %I:%M:%S %p")

            style = """<style>
  :root { color-scheme: dark; --bg:#0b1220; --panel:#111b2e; --line:#263650; --text:#e8eef8; --muted:#91a2bb; --blue:#66a6ff; --green:#45d483; --amber:#ffc857; --red:#ff7070; }
  * { box-sizing:border-box; }
  body { margin:0; min-height:100vh; background:linear-gradient(145deg,#09111f,#101a2e 55%,#0b1425); color:var(--text); font:14px/1.45 system-ui,-apple-system,"Segoe UI",sans-serif; }
  .wrap { width:min(1480px,100%); margin:auto; padding:22px clamp(12px,3vw,34px) 30px; }
  .top { display:flex; align-items:flex-end; justify-content:space-between; gap:16px; margin-bottom:18px; }
  h1 { margin:0; font-size:clamp(20px,3vw,28px); letter-spacing:-.03em; }
  .subtitle { color:var(--muted); margin-top:4px; }
  .updated { color:var(--muted); white-space:nowrap; font-size:12px; text-align:right; }
  .dot { display:inline-block; width:8px; height:8px; margin-right:6px; border-radius:50%; background:var(--green); box-shadow:0 0 0 4px rgba(69,212,131,.12); }
  .cards { display:grid; grid-template-columns:repeat(4,minmax(0,1fr)); gap:10px; margin-bottom:16px; }
  .card { background:rgba(17,27,46,.88); border:1px solid var(--line); border-radius:12px; padding:13px 15px; }
  .label { color:var(--muted); font-size:11px; text-transform:uppercase; letter-spacing:.08em; }
  .value { margin-top:3px; font-size:24px; font-weight:700; letter-spacing:-.04em; }
  .table-shell { overflow:auto; background:rgba(17,27,46,.9); border:1px solid var(--line); border-radius:12px; }
  table { width:100%; min-width:920px; border-collapse:separate; border-spacing:0; }
  th { position:sticky; top:0; z-index:1; padding:11px 12px; background:#16243a; color:var(--muted); border-bottom:1px solid var(--line); font-size:10px; text-align:left; text-transform:uppercase; letter-spacing:.08em; white-space:nowrap; }
  td { padding:14px 12px; border-bottom:1px solid rgba(38,54,80,.7); vertical-align:middle; white-space:nowrap; max-width:280px; overflow:hidden; text-overflow:ellipsis; }
  tbody tr:last-child td { border-bottom:0; }
  tbody tr:hover td { background:rgba(102,166,255,.06); }
  .pill { display:inline-flex; align-items:center; padding:4px 9px; border-radius:999px; font-size:11px; font-weight:700; }
  .pill.good { color:#9af0bd; background:rgba(69,212,131,.14); }
  .pill.warn { color:#ffe09a; background:rgba(255,200,87,.16); }
  .pill.bad { color:#ffb0b0; background:rgba(255,112,112,.15); }
  .pill.neutral { color:#c7d2e3; background:rgba(145,162,187,.14); }
  .exception { color:var(--amber); background:rgba(255,200,87,.12); font-weight:600; }
  .progress { display:flex; align-items:center; gap:8px; min-width:120px; }
  .bar { width:76px; height:6px; overflow:hidden; border-radius:9px; background:#263650; }
  .bar > i { display:block; height:100%; border-radius:inherit; background:linear-gradient(90deg,var(--blue),var(--green)); }
  .percent { color:var(--muted); font-size:12px; }
  .empty { padding:30px; color:var(--muted); text-align:center; }
  @media (max-width:700px) { .top { display:block; } .updated { text-align:left; margin-top:10px; } .cards { grid-template-columns:repeat(2,minmax(0,1fr)); } }
</style>"""

            script = """<script>
(() => {
  const table = document.querySelector('.status-table');
  if (!table) return;
  const headers = [...table.querySelectorAll('thead th')].map(x => x.textContent.trim().toLowerCase());
  const statusCol = headers.indexOf('status');
  const exceptionCol = headers.indexOf('exception');
  const progressCol = headers.findIndex(x => x.includes('progress'));
  table.querySelectorAll('tbody tr').forEach(row => {
    const cells = row.children;
    if (statusCol >= 0 && cells[statusCol]) {
      const cell = cells[statusCol], text = cell.textContent.trim(), low = text.toLowerCase();
      let cls = 'neutral';
      if (low.includes('completed')) cls = 'good';
      else if (low.includes('refresh') || low.includes('progress') || low.includes('retry')) cls = 'warn';
      else if (low.includes('fail') || low.includes('error')) cls = 'bad';
      cell.innerHTML = '<span class="pill ' + cls + '">' + (text || 'Pending') + '</span>';
    }
    if (exceptionCol >= 0 && cells[exceptionCol] && cells[exceptionCol].textContent.trim()) {
      cells[exceptionCol].classList.add('exception');
    }
    if (progressCol >= 0 && cells[progressCol]) {
      const cell = cells[progressCol], raw = cell.textContent.trim(), val = Math.max(0, Math.min(100, parseInt(raw, 10) || 0));
      cell.innerHTML = '<div class="progress"><span class="bar"><i style="width:' + val + '%"></i></span><span class="percent">' + (raw || '0%') + '</span></div>';
    }
  });
})();
</script>"""

            html_doc = f"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width,initial-scale=1">
  <meta http-equiv="refresh" content="60">
  <title>IndiaAcdBot Execution Status</title>
  {style}
</head>
<body>
  <main class="wrap">
    <header class="top">
      <div>
        <h1>IndiaAcdBot</h1>
        <div class="subtitle">III India Academy multi-session timer dashboard (Started {self.started_at})</div>
      </div>
      <div class="updated"><span class="dot"></span>Updated {updated}<br>Auto-refreshes every 60s</div>
    </header>
    <section class="cards">
      <div class="card"><div class="label">Total Candidates</div><div class="value">{total_count}</div></div>
      <div class="card"><div class="label">Active / Queued</div><div class="value">{active_count}</div></div>
      <div class="card"><div class="label">Completed</div><div class="value">{completed_count}</div></div>
      <div class="card"><div class="label">Failed / Error</div><div class="value">{failed_count}</div></div>
    </section>
    <section class="table-shell">{table_html}</section>
  </main>
  {script}
</body>
</html>"""

            with open(html_path, "w", encoding="utf-8") as handle:
                handle.write(html_doc)
        except Exception as exc:
            logger.error("[Reporting] Failed to write HTML dashboard: %s", exc)
