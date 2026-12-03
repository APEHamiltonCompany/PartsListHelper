# PartsListHelper

Desktop helper for entering the custom parts of a Hamilton project into the
SharePoint **APE Parts List**. It reads the CPR (custom parts request) `.docx`
and the sales order `.xlsx`/`.xlsm`, runs the same SO-vs-CPR check the Wire
Diagram Builder uses, stores the result in the project's shared
`.projectdata\` folder, and walks the user through the parts-list fields before
submitting them to SharePoint.

## How Project Hub launches it

Project Hub starts the executable with the project folder it already knows:

```
PartsListHelper.exe --project-folder "<folder>"
```

With no other flags the Tkinter wizard opens on that folder. The check results
and the parts list are read from and written to `<folder>\.projectdata\`.

## Command line

| Flag | Meaning |
| --- | --- |
| `--project-folder <folder>` | Project folder that holds (or will hold) `.projectdata\`. |
| `--dry-run` | Open the wizard without writing anything back. |
| `--run-check --cpr <file.docx> --so <file.xlsx>` | Run the SO vs CPR check, write `so_cpr.json` and merge into `parts_list.json`, then exit. |
| `--dump-schema [--out <file>]` | Read the SharePoint list fields, save them to `schema.json` and print the table. |
| `--auth` | Open the sign-in window and save the SharePoint session. |
| `--sign-out` | Forget the saved SharePoint session. |

The executable is built windowed (no console), so `--dump-schema` and
`--run-check` write their output to `%APPDATA%\PartsListHelper\cli_output.log`
(overwritten on every run) and open that file when they finish. Set
`PLH_NO_OPEN=1` to suppress the automatic open.

## Where data lives

Per project, in the project folder:

- `<project>\.projectdata\project.json` — project identity and metadata
- `<project>\.projectdata\so_cpr.json` — latest check result
- `<project>\.projectdata\so_cpr_history\` — earlier check results
- `<project>\.projectdata\parts_list.json` — the parts list being built
- `<project>\.projectdata\sources\` — copies of the CPR/SO files the check used

If the project folder is not writable (read-only share), the same layout is
used under `%APPDATA%\PartsListHelper\context\<project name>\` instead.

Per user, in `%APPDATA%\PartsListHelper\`:

- `session.bin` — saved SharePoint session (`--sign-out` removes it)
- `schema.json` — last dumped parts-list schema
- `config.yaml` — optional overrides (`site_url`, `list_id`,
  `content_type_id`, `list_title`, `field_map_path`, `parts_request_to`,
  `parts_request_cc`)

The Parts Request e-mail always includes the fixed To/CC addresses from the
bundled `config\email.yaml` (currently Aman.Aman@hamiltoncompany.com on To).
To change them without rebuilding, set `parts_request_to: [a@x.com, b@x.com]`
(or `parts_request_cc`) in `%APPDATA%\PartsListHelper\config.yaml`; that list
replaces the bundled one. To change the default for everyone, edit
`config\email.yaml` and rebuild.
- `webview\` — pywebview profile used by the sign-in window
- `partslisthelper.log` — application log
- `cli_output.log` — output of the last `--dump-schema` / `--run-check` run

## First run

1. Run `PartsListHelper.exe --dump-schema` once to save the real list schema.
2. Compare the titles in `config\field_map.yaml` with the dumped schema and
   adjust them to the real column titles.
3. If a title cannot be changed in the bundled file, override the mapping from
   `%APPDATA%\PartsListHelper\config.yaml` with `field_map_path: <your yaml>`.
4. Run `PartsListHelper.exe --auth` once so the session is stored.

## Build

```
build_exe.bat
```

The script uses `.venv\Scripts\python.exe`, installs PyInstaller if it is
missing, runs `python -m pytest -q` (and aborts on failure), then runs
`pyinstaller --noconfirm --clean partslisthelper.spec` and prints the output
path. The result is the single windowed file `dist\PartsListHelper.exe`;
`config\field_map.yaml` and `config\sample_schema.json` are bundled into its
`config\` folder. PyInstaller is build-only and is not listed in
`requirements.txt`. Set `PLH_NO_PAUSE=1` to skip the final pause.

## Keeping vendored code in sync

`app\check\so_cpr_check\`, `app\check\cpr_check.py` and
`app\project_context.py` are copies. After changing any of them, run:

```
powershell -ExecutionPolicy Bypass -File tools\sync_vendor.ps1
```

It copies the check modules from the Wire Diagram repo
(`C:\repos\Wiring_Diagram_Generation_App-PartsList`) into `app\check\`, and
copies `app\project_context.py` out to that repo and to Project Hub
(`C:\repos\Projects\ProjectHub\tracker\project_context.py`). Both paths can be
overridden with `-WireDiagramRepo` / `-ProjectHubRepo`.
