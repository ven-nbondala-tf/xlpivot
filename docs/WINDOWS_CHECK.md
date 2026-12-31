# Checking xlpivot in Excel for Windows

Before every release, `tools/windows/run_windows_check.sh` opens xlpivot's files in Excel for Windows, refreshes every pivot and compares the cells. It runs on a Windows 11 virtual machine on the maintainer's Mac. Nothing on the machine is reachable from GitHub, so this check is a release step and not part of CI.

## What one run does

1. Rebuilds every file into `_local/windows-check/run/` from the current checkout: the Windows check pack, the 56 layouts compared with Excel for Mac, the 18 layout grids, the date grouping, values on rows and show values as cases, 200 random pivots (the seed is printed and can be passed back with `--seed`), the files written by xlpivot 0.12.0 and 0.6.0, and files made by `xlpivot build`. It also writes `expected.json`, the stored value of every cell in every pivot.
2. Starts or resumes the VM `xlpivot-win` and waits until it answers.
3. Runs `tools/windows/excel_check.py` inside Windows. For each file it opens the workbook read-only, records every pivot's `TableRange2` address and `Value2`, refreshes every pivot, records again, and closes without saving. It compares the two grids, and it compares the pivot body after the refresh with `expected.json`. The second comparison is the one that matters for pivots that refresh on open, because Excel has refreshed those before any cell can be read.
4. Copies `results.csv` and `results.json` to `_local/windows-check/results/`. The first line of the CSV and the `excel` field of the JSON hold the Excel version and build.
5. Prints a summary and exits with a non-zero code on anything other than SAME.
6. Suspends the VM.

The file builder and the checker's comparison functions are tested on Linux in CI (`tests/test_windows_tools.py`), and CI builds a set of files with `--seed 1 --random 20`, so a change to xlpivot's API cannot break the tools unseen until release day. After every run, `results.json` and `results.csv` are attached to the GitHub release.

## Statuses

| Status | Meaning |
|---|---|
| SAME | Excel loaded every pivot and the refresh changed no cell. Numbers are equal within 1e-9 relative, errors equal errors, empty equals empty. |
| DIFFERENT | The refresh changed a cell or an address, or Excel loaded fewer pivots than the file holds. |
| REPAIRED | The normal load failed, but Excel's repair load opened the file. In the Excel window this is the "We found a problem with some content" prompt. |
| ERROR | The file did not open even with repair, holds no pivot, or Excel returned an error. |
| HUNG | The file took longer than 120 seconds. Only the Excel process the script started is stopped. |

## How repair is detected

Excel does not mark a repaired workbook through COM, so the check uses the load mode. Excel's normal load fails for a file that would show the repair prompt, and the repair load (`CorruptLoad = xlRepairFile`) opens it. Hard corruption inside a pivot part fails in both modes and comes out as ERROR. As a second guard, the number of pivots Excel loaded must equal the number of pivot parts in the package.

Every run includes four control files, and the run fails if any control does not behave:

- `control__broken.xlsx` has a duplicated cell and must come out REPAIRED or ERROR.
- `control__excel-built.xlsx` is a pivot that Excel for Windows builds itself, and must come out SAME.
- `control__stale.xlsx` stores one wrong number in a pivot cell and must come out DIFFERENT.
- `control__stale-on-open.xlsx` is the same, with a pivot that refreshes on open, and must come out DIFFERENT. Only the comparison with the stored values can see it.

## Setting up the machine

The VM is a Parallels Desktop (Pro edition) Windows 11 Arm machine called `xlpivot-win`, with 4 CPUs and 6 GB of memory. Only `_local/windows-check/` is shared with it, as `\\Mac\windows-check`. Shared profile, shared applications, clipboard sharing and the Mac home, Desktop and Downloads folders are off. Windows has Python 3.12 (arm64), `pywin32` and Microsoft 365 Excel. `prlctl exec --current-user` runs the commands in the logged-in session, so no password is passed. A snapshot called `clean-excel` holds the state after the installation.

Windows 11 on Arm runs the same Excel for Windows as an x64 PC. Excel on an x64 PC has not been checked separately.
