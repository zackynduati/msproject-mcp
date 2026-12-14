# msproject-mcp

An MCP server that lets Claude read and change schedules in **Microsoft Project Professional**
running on the same Windows PC, and export them to PDF or Excel.

It drives Project through its COM automation interface, so Project must be installed and open.
Nothing leaves the PC.

## Tools

| Group | Tools |
|---|---|
| Status | `status`, `open_schedule`, `list_schedules` |
| Read | `list_tasks` (any task field), `get_task`, `list_resources`, `critical_path`, `baseline_variance` |
| Change | `update_task`, `add_task`, `delete_task`, `undo`, `set_columns` |
| Save | `save`, `save_as` (refuse unless called with `confirmed=true`, after the user agrees) |
| Export | `export_pdf`, `export_excel`, `export_project_pdf` |

- Edits change the open schedule immediately but are only written to the `.mpp` on `save` / `save_as`.
- `export_pdf` lays the task table out itself (A4 landscape by default): every column fits the
  page, long names wrap, the header repeats, summary rows are coloured by outline level. It does
  not depend on Project's page setup, divider position or window size.
- `export_project_pdf` is Project's own PDF export of the active view, exactly as Project prints it.
- `update_task` takes values as typed in Project's table, e.g.
  `{"Duration": "10d", "Start": "1/12/27", "Predecessors": "12,15FS+2d", "Resource Names": "Engineer A", "Task Mode": "Auto"}`.

## Setup

Requirements: Windows, Microsoft Project Professional (tested with Project 2016/365, version 16.0),
Python 3.10+.

```bash
pip install --user -r requirements.txt
```

Register the server with Claude Code (user scope), pointing at your copy of `server.py`:

```bash
claude mcp add --scope user msproject -- python "<path-to>\msproject-mcp\server.py"
```

or add this entry under `mcpServers` in `%USERPROFILE%\.claude.json`:

```json
"msproject": {
  "type": "stdio",
  "command": "<path-to-python>\\python.exe",
  "args": ["<path-to>\\msproject-mcp\\server.py"],
  "env": {}
}
```

Replace `<path-to-python>` with the folder of your Python (`python -c "import sys; print(sys.executable)"`
prints it) and `<path-to>` with the folder you cloned this repo into.
Start a new Claude Code session afterwards; the server loads at session start.

## Notes

- Summary-row colours in `export_pdf` come from the `LEVEL_STYLES` palette in `server.py`, not
  from Project's view formatting.
- Manually scheduled tasks accept text durations (e.g. "TBD"); `update_task` warns when that
  happens because such a task does not drive the schedule.
- If a tool reports "Microsoft Project refused the request", a dialog is usually waiting in Project.
