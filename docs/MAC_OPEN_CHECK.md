# Checking that Excel for Mac opens xlpivot's files

The Windows check (`docs/WINDOWS_CHECK.md`) compares cells. This check asks a simpler question: does Excel for Mac open the file without a repair prompt. Excel for Mac found the slicer bug in 0.18.2 that Excel for Windows opened without complaint, so it stays in every release.

## Run it

1. Build the files. The Windows check's builder writes the charts and slicers group and the dashboards, each one built and refreshed three ways (no change, a changed amount, a new item):

       python tools/windows/build_files.py _local/mac-check/run --only chartslicer --seed 1
       python tools/windows/build_files.py _local/mac-check/dash --only dashboard --seed 1

2. Open them: `python tools/mac_open_check.py _local/mac-check/run _local/mac-check/dash examples/dashboards`

The script opens each file with `open -a "Microsoft Excel"`, waits up to 40 seconds for it to appear in Excel's workbook list, and closes it again by name. It prints one line, for example `Excel for Mac: OPENED 40`.

## Results

| Status | Meaning |
|---|---|
| OPENED | The file is in Excel's workbook list and its title does not say it was repaired. |
| REPAIRED | Excel opened it after repairing it. |
| BLOCKED | The file did not appear: Excel is showing "We found a problem with some content" or cannot open it. The script stops, because a person has to answer the prompt. |

Every file passed to the script must be an xlpivot file or a copy under `_local`. Never pass a workbook somebody else has open. If Excel shows a prompt from an earlier run, answer it before the next run.

## Release step

Run it on every built and every refreshed file with charts or slicers, including the random group and the committed examples. Put the line it prints in the release notes. `python tools/check_release.py vX.Y.Z --notes notes.md` fails when the notes have no `Excel for Mac: OPENED <n>` line, when that line reports REPAIRED or BLOCKED, or when the Windows result is missing.
