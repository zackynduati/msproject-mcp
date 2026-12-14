"""MS Project MCP server.

Drives the Microsoft Project Professional instance running on this PC through COM
(Windows automation): read tasks and resources, change the schedule, and export
PDF / Excel reports that do not depend on Project's on-screen layout.

Run:  python server.py        (stdio transport, started by Claude Code)
Needs: Windows, Microsoft Project running, pip install mcp pywin32 reportlab openpyxl
"""

from __future__ import annotations

import datetime as dt
import os
from typing import Any

import pythoncom
import win32com.client
import functools

from mcp.server.mcpserver import MCPServer
from mcp.server.mcpserver.exceptions import ToolError

PJ_TASK = 0  # pjTask: field constants for tasks

DEFAULT_FIELDS = [
    "ID", "Outline Level", "Name", "Duration", "Start", "Finish",
    "% Complete", "Resource Names", "Predecessors",
]

server = MCPServer(
    name="msproject",
    instructions=(
        "Tools for the Microsoft Project Professional instance running on this PC. "
        "Call status first. Task ids are the ID column shown in Project. "
        "Edits (update_task, add_task, delete_task, set_columns) change the OPEN schedule "
        "immediately but are not written to the .mpp file until save/save_as; ask the user "
        "before calling save or save_as, and only then pass confirmed=true. undo reverts edits. "
        "For PDFs prefer export_pdf: it lays the table out itself, so it ignores Project's "
        "page setup, divider position and window size."
    ),
)


def _tool(fn):
    """Register fn as an MCP tool; report COM failures as readable tool errors."""
    @functools.wraps(fn)
    def run(*args, **kwargs):
        try:
            return fn(*args, **kwargs)
        except ToolError:
            raise
        except pythoncom.com_error as e:
            detail = e.excepinfo[2] if getattr(e, "excepinfo", None) and e.excepinfo[2] else str(e)
            raise ToolError(f"Microsoft Project refused the request: {detail} "
                            "(a dialog may be open in Project)") from None
    return server.tool()(run)


# ---------------------------------------------------------------- COM helpers

def _app():
    pythoncom.CoInitialize()
    try:
        return win32com.client.GetActiveObject("MSProject.Application")
    except pythoncom.com_error as e:  # noqa: F841
        raise ToolError(
            "Microsoft Project is not running. Open Project (and the schedule) first."
        ) from None


def _project(app, project: str | None = None):
    if not project:
        p = app.ActiveProject
        if p is None:
            raise ToolError("No schedule is open in Microsoft Project.")
        return p
    want = project.lower()
    for i in range(1, app.Projects.Count + 1):
        p = app.Projects(i)
        if want in (p.Name.lower(), p.FullName.lower()) or want in p.Name.lower():
            return p
    raise ToolError(f"No open schedule matches '{project}'.")


def _field_const(app, field: str) -> int:
    try:
        return app.FieldNameToFieldConstant(field, PJ_TASK)
    except pythoncom.com_error:
        raise ToolError(f"Unknown task field '{field}'.") from None


def _tasks(proj):
    """Yield (task) for every non-blank row, in ID order."""
    for t in proj.Tasks:
        if t is not None:
            yield t


def _find_task(proj, task_id: int):
    for t in _tasks(proj):
        if t.ID == task_id:
            return t
    raise ToolError(f"No task with ID {task_id}.")


def _make_active(app, proj):
    """Bring proj to the front so File* commands act on it."""
    if app.ActiveProject is not None and app.ActiveProject.FullName == proj.FullName:
        return
    try:
        _make_active(app, proj)
    except pythoncom.com_error:
        pass
    if app.ActiveProject is None or app.ActiveProject.FullName != proj.FullName:
        raise ToolError(f"Could not switch Project to '{proj.Name}'; switch to it in Project and retry.")


def _set_field(app, t, field: str, value) -> None:
    """Set one task field as typed in Project's table; Task Mode is handled directly."""
    if field.strip().lower() in ("task mode", "mode", "manual"):
        t.Manual = str(value).strip().lower().startswith("man")
        return
    t.SetField(_field_const(app, field), str(value))


def _iso(value) -> str | None:
    try:
        return dt.datetime(value.year, value.month, value.day, value.hour, value.minute).isoformat()
    except Exception:
        return None


def _row(app, t, fields: list[str], consts: dict[str, int]) -> dict[str, Any]:
    row: dict[str, Any] = {}
    for f in fields:
        row[f] = t.GetField(consts[f])
    row["_summary"] = bool(t.Summary)
    row["_milestone"] = bool(t.Milestone)
    row["_outline_level"] = int(t.OutlineLevel)
    return row


def _read_rows(app, proj, fields: list[str], max_outline_level: int | None = None,
               ids: set[int] | None = None) -> list[dict[str, Any]]:
    consts = {f: _field_const(app, f) for f in fields}
    rows = []
    for t in _tasks(proj):
        if max_outline_level and t.OutlineLevel > max_outline_level:
            continue
        if ids is not None and t.ID not in ids:
            continue
        rows.append(_row(app, t, fields, consts))
    return rows


# ---------------------------------------------------------------- status / files

@_tool
def status() -> dict:
    """Report the running Microsoft Project: version, open schedules, active schedule and view."""
    app = _app()
    projects = [app.Projects(i).FullName for i in range(1, app.Projects.Count + 1)]
    out = {"version": app.Version, "open_schedules": projects}
    p = app.ActiveProject
    if p is not None:
        out.update({
            "active_schedule": p.FullName,
            "active_view": p.CurrentView,
            "active_table": p.CurrentTable,
            "task_count": p.Tasks.Count,
            "project_start": _iso(p.ProjectStart),
            "project_finish": _iso(p.ProjectFinish),
            "unsaved_changes": not bool(p.Saved),
        })
    return out


@_tool
def open_schedule(path: str, read_only: bool = False) -> dict:
    """Open an .mpp (or Project XML) file in the running Project and make it active."""
    if not os.path.exists(path):
        raise ToolError(f"File not found: {path}")
    app = _app()
    ok = app.FileOpenEx(path, read_only)
    if not ok:
        raise ToolError("Project did not open the file (a dialog may be waiting in Project).")
    return status()


@_tool
def list_schedules(folder: str) -> list[dict]:
    """List .mpp / .xml schedule files in a folder (not recursive), newest first."""
    if not os.path.isdir(folder):
        raise ToolError(f"Folder not found: {folder}")
    items = []
    for name in os.listdir(folder):
        if name.lower().endswith((".mpp", ".xml")):
            full = os.path.join(folder, name)
            st = os.stat(full)
            items.append({"file": full, "size_kb": round(st.st_size / 1024),
                          "modified": dt.datetime.fromtimestamp(st.st_mtime).isoformat(timespec="minutes")})
    return sorted(items, key=lambda x: x["modified"], reverse=True)


# ---------------------------------------------------------------- read

@_tool
def list_tasks(fields: list[str] | None = None, max_outline_level: int | None = None,
               project: str | None = None) -> dict:
    """List tasks with their values as Project displays them.

    fields: Project field names (default: ID, Outline Level, Name, Duration, Start, Finish,
    % Complete, Resource Names, Predecessors). Any task field works, e.g. "Baseline Finish",
    "Total Slack", "Text1", "Notes". max_outline_level: only rows down to this level.
    Each row also carries _summary, _milestone and _outline_level.
    """
    app = _app()
    proj = _project(app, project)
    fields = fields or DEFAULT_FIELDS
    rows = _read_rows(app, proj, fields, max_outline_level)
    return {"schedule": proj.Name, "count": len(rows), "tasks": rows}


@_tool
def get_task(task_id: int, fields: list[str] | None = None, project: str | None = None) -> dict:
    """All main fields of one task (or the fields given), plus notes and successors."""
    app = _app()
    proj = _project(app, project)
    t = _find_task(proj, task_id)
    fields = fields or DEFAULT_FIELDS + [
        "Successors", "Constraint Type", "Constraint Date", "Deadline", "Total Slack",
        "Critical", "Baseline Start", "Baseline Finish", "Actual Start", "Actual Finish",
        "Work", "Cost", "Task Mode", "Notes",
    ]
    consts = {f: _field_const(app, f) for f in fields}
    return _row(app, t, fields, consts)


@_tool
def list_resources(project: str | None = None) -> list[dict]:
    """Resources in the schedule: name, type, max units, standard rate, cost, work."""
    app = _app()
    proj = _project(app, project)
    out = []
    for r in proj.Resources:
        if r is None:
            continue
        out.append({
            "id": r.ID, "name": r.Name, "type": ["work", "material", "cost"][r.Type] if r.Type in (0, 1, 2) else r.Type,
            "max_units": r.MaxUnits, "standard_rate": str(r.StandardRate),
            "cost": float(r.Cost or 0), "work_hours": round(float(r.Work or 0) / 60, 1),
        })
    return out


@_tool
def critical_path(project: str | None = None) -> dict:
    """Critical tasks (no summaries), in ID order, with dates and total slack."""
    app = _app()
    proj = _project(app, project)
    fields = ["ID", "Name", "Duration", "Start", "Finish", "Total Slack", "Predecessors"]
    consts = {f: _field_const(app, f) for f in fields}
    rows = [_row(app, t, fields, consts) for t in _tasks(proj) if t.Critical and not t.Summary]
    return {"schedule": proj.Name, "count": len(rows), "tasks": rows}


@_tool
def baseline_variance(min_days: float = 0.0, project: str | None = None) -> dict:
    """Tasks whose finish has slipped against the baseline by more than min_days working days.

    Returns nothing useful if no baseline has been set (Project > Set Baseline)."""
    app = _app()
    proj = _project(app, project)
    minutes_per_day = float(proj.HoursPerDay) * 60
    fields = ["ID", "Name", "Baseline Finish", "Finish", "Finish Variance"]
    consts = {f: _field_const(app, f) for f in fields}
    rows = []
    for t in _tasks(proj):
        if t.Summary:
            continue
        var = float(t.FinishVariance or 0) / minutes_per_day
        if var > min_days:
            r = _row(app, t, fields, consts)
            r["variance_days"] = round(var, 1)
            rows.append(r)
    rows.sort(key=lambda r: r["variance_days"], reverse=True)
    return {"schedule": proj.Name, "count": len(rows), "tasks": rows}


# ---------------------------------------------------------------- edit

@_tool
def update_task(task_id: int, changes: dict[str, str], project: str | None = None) -> dict:
    """Change fields of one task, typed exactly as you would in Project's table.

    changes: {field: value}, e.g. {"Duration": "10d", "Start": "1/12/27", "% Complete": "50",
    "Resource Names": "Engineer A", "Predecessors": "12,15FS+2d", "Name": "New name",
    "Task Mode": "Auto" or "Manual"}.
    Dates use the PC's date format (as list_tasks shows them). Returns before/after values.
    Not saved to the file until save."""
    app = _app()
    proj = _project(app, project)
    t = _find_task(proj, task_id)
    consts = {f: _field_const(app, f) for f in changes}
    before = {f: t.GetField(c) for f, c in consts.items()}
    errors = {}
    for f, value in changes.items():
        try:
            _set_field(app, t, f, value)
        except pythoncom.com_error as e:
            errors[f] = str(e.excepinfo[2] if e.excepinfo else e)
    after = {f: t.GetField(c) for f, c in consts.items()}
    warnings = []
    if t.Manual and "Duration" in changes and not any(ch.isdigit() for ch in after.get("Duration", "")):
        warnings.append("Manually scheduled task: Project stored the duration as text, so it "
                        "does not drive the schedule. Use a value like '5d' or set Task Mode to "
                        "'Auto Scheduled'.")
    return {"task": task_id, "task_mode": "Manual" if t.Manual else "Auto",
            "before": before, "after": after, "errors": errors, "warnings": warnings}


@_tool
def add_task(name: str, after_id: int | None = None, outline_level: int | None = None,
             fields: dict[str, str] | None = None, project: str | None = None) -> dict:
    """Insert a task after task `after_id` (default: at the end).

    outline_level sets its indent (1 = top level). fields: extra values as in update_task,
    e.g. {"Duration": "5d", "Predecessors": "40"}. Returns the new task's ID."""
    app = _app()
    proj = _project(app, project)
    if after_id is None:
        t = proj.Tasks.Add(name)
    else:
        _find_task(proj, after_id)
        t = proj.Tasks.Add(name, after_id + 1)
    if outline_level:
        t.OutlineLevel = outline_level
    errors = {}
    for f, value in (fields or {}).items():
        try:
            _set_field(app, t, f, value)
        except pythoncom.com_error as e:
            errors[f] = str(e.excepinfo[2] if e.excepinfo else e)
    consts = {f: _field_const(app, f) for f in DEFAULT_FIELDS}
    return {"added": _row(app, t, DEFAULT_FIELDS, consts), "errors": errors}


@_tool
def delete_task(task_id: int, project: str | None = None) -> dict:
    """Delete one task (a summary task deletes its subtasks too). Use undo to revert."""
    app = _app()
    proj = _project(app, project)
    t = _find_task(proj, task_id)
    info = {"id": t.ID, "name": t.Name, "summary": bool(t.Summary)}
    t.Delete()
    return {"deleted": info}


@_tool
def undo(steps: int = 1) -> dict:
    """Undo the last edit(s) in Project."""
    app = _app()
    app.Undo(steps)
    return {"undone_steps": steps}


@_tool
def set_columns(columns: list[dict], remove_others: bool = False, project: str | None = None) -> dict:
    """Show/size columns in the current table of the active view.

    columns: [{"field": "Name", "width": 60}, {"field": "Resource Names", "width": 20}].
    Missing fields are added at the end. remove_others drops columns not listed.
    Changes the view (affects Project's own print/PDF), not the task data."""
    app = _app()
    proj = _project(app, project)
    table = proj.TaskTables(proj.CurrentTable)
    want = {app.FieldNameToFieldConstant(c["field"], PJ_TASK): c for c in columns}
    present = set()
    for i in range(table.TableFields.Count, 0, -1):
        f = table.TableFields(i)
        if f.Field in want:
            present.add(f.Field)
            if want[f.Field].get("width"):
                f.Width = int(want[f.Field]["width"])
        elif remove_others and i > 1:  # keep the first (ID) column
            f.Delete()
    for const, c in want.items():
        if const not in present:
            table.TableFields.Add(const, 0, int(c.get("width", 15)))
    table.Apply()
    result = []
    for i in range(1, table.TableFields.Count + 1):
        f = table.TableFields(i)
        result.append({"field": app.FieldConstantToFieldName(f.Field), "width": f.Width})
    return {"table": table.Name, "columns": result}


@_tool
def save(confirmed: bool = False, project: str | None = None) -> dict:
    """Save the schedule to its .mpp file. Ask the user first; pass confirmed=true only after they agree."""
    if not confirmed:
        raise ToolError("Not saved: ask the user, then call again with confirmed=true.")
    app = _app()
    proj = _project(app, project)
    _make_active(app, proj)
    app.FileSave()
    return {"saved": proj.FullName}


@_tool
def save_as(path: str, confirmed: bool = False, project: str | None = None) -> dict:
    """Save the schedule as a new .mpp file (the open schedule then points at it). Ask the user first."""
    if not confirmed:
        raise ToolError("Not saved: ask the user, then call again with confirmed=true.")
    app = _app()
    proj = _project(app, project)
    _make_active(app, proj)
    app.FileSaveAs(path)
    return {"saved_as": path}


# ---------------------------------------------------------------- exports

# Row styles by outline level for summary rows: (background, font size, bold)
LEVEL_STYLES = {
    1: ("#A9D08E", 11.5, True),
    2: ("#C6E0B4", 11, True),
    3: ("#5B9BD5", 10.5, True),
    4: ("#DDEBF7", 9.5, True),
    5: ("#DDEBF7", 9, True),
}
COLUMN_WEIGHTS = {"ID": 4, "Name": 40, "Duration": 10, "Start": 12, "Finish": 12,
                  "Resource Names": 20, "% Complete": 7, "Predecessors": 10}


@_tool
def export_pdf(path: str, columns: list[str] | None = None, title: str | None = None,
               landscape: bool = True, paper: str = "A4", font_size: float = 8.5,
               max_outline_level: int | None = None, styled_summaries: bool = True,
               project: str | None = None) -> dict:
    """Write the task table as a PDF, laid out independently of Project's view.

    Every column fits the page width; long names and resource lists wrap; the header row
    repeats on each page; footer shows page numbers. columns default: ID, Name, Duration,
    Start, Finish, Resource Names. styled_summaries colours summary rows by outline level."""
    from reportlab.lib import colors, pagesizes
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
    from xml.sax.saxutils import escape

    fonts = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
    try:
        pdfmetrics.registerFont(TTFont("SegoeUI", os.path.join(fonts, "segoeui.ttf")))
        pdfmetrics.registerFont(TTFont("SegoeUI-Bold", os.path.join(fonts, "segoeuib.ttf")))
        reg, bold = "SegoeUI", "SegoeUI-Bold"
    except Exception:
        reg, bold = "Helvetica", "Helvetica-Bold"

    app = _app()
    proj = _project(app, project)
    columns = columns or ["ID", "Name", "Duration", "Start", "Finish", "Resource Names"]
    rows = _read_rows(app, proj, columns, max_outline_level)

    size = getattr(pagesizes, paper.upper(), pagesizes.A4)
    size = pagesizes.landscape(size) if landscape else pagesizes.portrait(size)
    margin = 10 * mm
    usable = size[0] - 2 * margin
    weights = [COLUMN_WEIGHTS.get(c, 12) for c in columns]
    widths = [usable * w / sum(weights) for w in weights]

    head_style = ParagraphStyle("h", fontName=bold, fontSize=font_size, leading=font_size * 1.25)
    data = [[Paragraph(escape("Task Name" if c == "Name" else c), head_style) for c in columns]]
    style_cmds: list = [
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#BFBFBF")),
        ("BOX", (0, 0), (-1, -1), 0.8, colors.HexColor("#7F7F7F")),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#F2F2F2")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 2), ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
    ]
    for r_i, row in enumerate(rows, start=1):
        lvl = row["_outline_level"]
        is_sum = row["_summary"]
        bg, fs, is_bold = (LEVEL_STYLES.get(lvl, LEVEL_STYLES[5]) if (is_sum and styled_summaries)
                           else (None, font_size, is_sum))
        fs = max(fs * font_size / 8.5, font_size) if is_sum and styled_summaries else font_size
        cells = []
        for c in columns:
            text = escape(str(row.get(c, "") or ""))
            indent = (lvl - 1) * 3.5 * mm if c == "Name" else 0
            st = ParagraphStyle(f"c{r_i}{c}", fontName=bold if is_bold else reg, fontSize=fs,
                                leading=fs * 1.2, leftIndent=indent,
                                alignment=1 if c == "ID" else 0)
            cells.append(Paragraph(text, st))
        data.append(cells)
        if bg:
            style_cmds.append(("BACKGROUND", (0, r_i), (-1, r_i), colors.HexColor(bg)))

    table = Table(data, colWidths=widths, repeatRows=1)
    table.setStyle(TableStyle(style_cmds))

    head_text = title or proj.Name.rsplit(".", 1)[0]
    stamp = dt.date.today().strftime("%d %b %Y")

    def decorate(canvas, doc):
        canvas.saveState()
        canvas.setFont(reg, 8)
        canvas.drawString(margin, size[1] - margin + 3 * mm, head_text)
        canvas.drawRightString(size[0] - margin, size[1] - margin + 3 * mm, stamp)
        canvas.drawCentredString(size[0] / 2, margin - 6 * mm, f"Page {doc.page}")
        canvas.restoreState()

    os.makedirs(os.path.dirname(os.path.abspath(path)) or ".", exist_ok=True)
    doc = SimpleDocTemplate(path, pagesize=size, leftMargin=margin, rightMargin=margin,
                            topMargin=margin + 2 * mm, bottomMargin=margin, title=head_text,
                            author="", creator="msproject-mcp")
    doc.build([table, Spacer(1, 1)], onFirstPage=decorate, onLaterPages=decorate)
    return {"pdf": os.path.abspath(path), "tasks": len(rows), "pages": doc.page,
            "size_kb": round(os.path.getsize(path) / 1024)}


@_tool
def export_project_pdf(path: str, project: str | None = None) -> dict:
    """Project's own PDF export of the active view, exactly as Project prints it.

    It follows what is on screen (visible columns, divider position, Gantt bars) and ignores
    the page-setup scale; use export_pdf for a layout that always fits."""
    app = _app()
    proj = _project(app, project)
    _make_active(app, proj)
    app.DocumentExport(path, 0)
    return {"pdf": path, "size_kb": round(os.path.getsize(path) / 1024)}


@_tool
def export_excel(path: str, fields: list[str] | None = None, max_outline_level: int | None = None,
                 project: str | None = None) -> dict:
    """Write tasks to an .xlsx sheet (summary rows bold, names indented by outline level)."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    app = _app()
    proj = _project(app, project)
    fields = fields or DEFAULT_FIELDS
    rows = _read_rows(app, proj, fields, max_outline_level)
    wb = Workbook()
    ws = wb.active
    ws.title = "Tasks"
    ws.append(fields)
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="F2F2F2")
    for row in rows:
        ws.append([row.get(f) for f in fields])
        if row["_summary"]:
            for c in ws[ws.max_row]:
                c.font = Font(bold=True)
        if "Name" in fields:
            ws.cell(ws.max_row, fields.index("Name") + 1).alignment = Alignment(indent=row["_outline_level"] - 1)
    for i, f in enumerate(fields, start=1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = 50 if f == "Name" else max(12, len(f) + 2)
    ws.freeze_panes = "A2"
    os.makedirs(os.path.dirname(os.path.abspath(path)) or ".", exist_ok=True)
    wb.save(path)
    return {"xlsx": os.path.abspath(path), "tasks": len(rows)}


if __name__ == "__main__":
    server.run()
