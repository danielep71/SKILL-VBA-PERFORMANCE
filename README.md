<div align="center">

# ⚡ VBA-PERFORMANCE

**Find what makes VBA slow, fix it without changing results, measure the gain.**

[![Plugin](https://img.shields.io/badge/plugin-v1.0.0-6f42c1?style=for-the-badge)](.claude-plugin/plugin.json)
[![VBA](https://img.shields.io/badge/VBA-.bas%20%C2%B7%20.cls%20%C2%B7%20.frm-217346?style=for-the-badge)](skills/vba-performance/references/M_PerfTimer.bas)
[![Python](https://img.shields.io/badge/python-3%20%C2%B7%20stdlib%20only-3776AB?style=for-the-badge&logo=python&logoColor=white)](skills/vba-performance/scripts/check_vba_perf.py)
[![EOL](https://img.shields.io/badge/line%20endings-CRLF-555555?style=for-the-badge)](.gitattributes)
[![License](https://img.shields.io/badge/license-MIT-2ea44f?style=for-the-badge)](LICENSE)
[![Clones](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FSKILL-VBA-PERFORMANCE%2Ftraffic-history%2Fdata%2Fbadges%2Fclones.json&style=for-the-badge&label=clones)](https://github.com/danielep71/SKILL-VBA-PERFORMANCE)
[![Visitors](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FSKILL-VBA-PERFORMANCE%2Ftraffic-history%2Fdata%2Fbadges%2Fvisitors.json&style=for-the-badge&label=visitors%20(14d))](https://github.com/danielep71/SKILL-VBA-PERFORMANCE)
[![Visits](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FSKILL-VBA-PERFORMANCE%2Ftraffic-history%2Fdata%2Fbadges%2Fvisits.json&style=for-the-badge&label=visits)](https://github.com/danielep71/SKILL-VBA-PERFORMANCE)

[✨ Features](#-features) ·
[📁 Layout](#-layout) ·
[🔍 Checker](#-the-checker) ·
[⏱️ Measure](#️-measure-in-excel) ·
[🚀 Release](#-release-a-new-version) ·
[💻 Local install](#-local-only-install)

</div>

---

## ✨ Features

| | Step | In short |
|---|---|---|
| 🔍 | **Static scan** | 25 rules in two categories (workbook interaction, pure VBA) for the shapes that make VBA slow: `Range`/`Cells` in loops, `Select`/`Activate`, `S = S & X`, `ReDim Preserve` in loops, row deletes in loops, clipboard copies, per-row `VLookup`/`Match`/`Find`, volatile UDFs, missing `ScreenUpdating`/`Calculation` guards |
| 🎯 | **Hot-path triage** | Findings ranked by how often the code runs; a slow line that runs five times is dismissed, with the reason |
| 🧰 | **Fix recipes** | Arrays instead of cell-by-cell, Dictionary instead of repeated lookups, `Join` instead of concatenation, one-block deletes, and the traps that would change results (`.Value` vs `.Value2`, single cells, formulas overwritten) |
| 📊 | **Measured rules** | Each rule's cost was timed in Excel (median of five runs): [`docs/RECOMMENDATIONS.md`](docs/RECOMMENDATIONS.md) lists the figures, the benchmark modules in `docs/benchmarks/` reproduce them |
| ⏱️ | **Measured gain** | `M_PerfTimer.bas`: section timers and an old-versus-new benchmark (median of several runs) in the Immediate window |
| 🛡️ | **Behavior preserving** | Same results, same errors, same sheet state on exit; a fix that changes behavior is proposed, not applied |

## 📁 Layout

```text
vba-performance/
├── .claude-plugin/
│   ├── icon.png                    🖼️ listing icon (1024 px), named in plugin.json
│   ├── marketplace.json            🛒 lets claude.ai sync the plugin from this repo
│   └── plugin.json                 📦 name, version, description, icon
├── .github/
│   ├── workflows/                  ⚙️ CI, label sync and drift, release signing, daily traffic export
│   ├── scripts/                    🏷️ label sync and drift scripts
│   ├── dependabot.yml              🔄 weekly updates of the pinned actions
│   ├── labels.json                 🏷️ the issue-label catalogue
│   └── PULL_REQUEST_TEMPLATE.md    📝 includes the final-head record
├── skills/
│   └── vba-performance/
│       ├── SKILL.md                📘 the workflow and the report format
│       ├── references/
│       │   ├── patterns.md         🧰 fix recipes: part A workbook, part B pure VBA
│       │   └── M_PerfTimer.bas     ⏱️ timing module to import into Excel
│       └── scripts/
│           └── check_vba_perf.py   🔍 static checker
├── docs/
│   ├── RECOMMENDATIONS.md          📊 what was measured in Excel (runs A-K) and what it changes
│   ├── benchmarks/                 🏁 the M_BookBench modules and their result files
│   ├── release-audits/             🔎 one report per release
│   └── ISSUE_LABELS.md             🏷️ issue rules and labels
├── tests/
│   ├── fixtures/M_Slow.bas         🐢 a deliberately slow module
│   ├── modules/
│   │   ├── M_PerfTimer.bas         ⏱️ copy of the skill's timer (a test keeps it identical)
│   │   └── M_PerfTimer_Test.bas    🧪 Excel benchmark: per-cell vs array write
│   ├── test_check_vba_perf.py      🧪 checker tests
│   ├── test_line_endings.py        🧪 VBA stored with CRLF, no converting rule in .gitattributes
│   └── test_release_tools.py       🧪 release check, reproducible build and icon tests
├── tools/
│   ├── build_plugin.py             🛠️ builds the uploadable ZIP, reproducibly
│   └── check_release.py            🏷️ changelog and version agree
├── CHANGELOG.md                    📜 what changed in each version
├── CONTRIBUTING.md                 🤝 branch model and how a change lands
├── RELEASING.md                    🚀 how a version is released
├── SECURITY.md                     🔒 how to report a vulnerability
├── CODE_OF_CONDUCT.md              🤝 conduct and how to report it
├── LICENSE                         ⚖️ MIT
├── .gitattributes                  🧷 line endings: LF, exported VBA stored CRLF and never converted
└── .editorconfig                   ✏️ editing baseline for editors
```

## 🔍 The checker

```powershell
python skills\vba-performance\scripts\check_vba_perf.py src\                          # report
python skills\vba-performance\scripts\check_vba_perf.py src\ --min-severity MEDIUM    # hide LOW
python skills\vba-performance\scripts\check_vba_perf.py src\ --category vba           # pure VBA only (any host)
python skills\vba-performance\scripts\check_vba_perf.py src\ --json                   # for tools
python skills\vba-performance\scripts\check_vba_perf.py --list-rules                  # every rule and its fix
```

Each rule has a **category**. 🧮 **workbook** rules find calls into the Excel
object model and apply to Excel only; ⚙️ **vba** rules find costs inside VBA
itself and apply to any VBA host (Excel, Access, Word, Outlook). The report
groups each file's findings by category, workbook first, then by severity;
`--category workbook|vba` shows one category only.

| Level | 🧮 workbook | ⚙️ vba |
|---|---|---|
| 🔴 **HIGH** | `Range` / `Cells` / `.Value` / `.Font`... inside a loop · row / cell `Delete` or `Insert` in a loop · `VLookup` / `Match` / `CountIf` / `.Find` in a loop · `Calculate` in a loop · `Select` / `Activate` or clipboard in a loop | `S = S & X` in a loop · `ReDim Preserve` in a loop |
| 🟠 **MEDIUM** | `.Select` / `.Activate` · `.Copy` / `.Paste` / `.PasteSpecial` · `Evaluate` / `[A1]` in a loop · whole column / row (`"A:A"`) · `Application.Volatile` · sheet writes in a loop without `ScreenUpdating = False` · application state turned off and never restored | `DoEvents` every iteration · `Collection(i)` by index in a loop |
| 🟡 **LOW** | `Selection` / `ActiveCell` reads | implicit Variant (`Dim A, B As Long`) · `As Integer` · `Left` / `Mid` / `Trim` without `$` in a loop · `As New` · `IIf` / `Debug.Print` / `CreateObject` in a loop · `Do While` condition with `.Count` / `UBound` / `Len` · a `ByVal X As Variant` that the body indexes as an array (HIGH if it is walked or 2-D and called in a loop) |
| ⚪ **INFO** | | three or more nested loops |

The checker reads text, not a compiled project: it does not know types or data
sizes, and it does not follow calls into helpers. Every finding is a lead to
confirm. Silence a confirmed false positive with a trailing `'perf-ignore` or
`'perf-ignore: PERF002, PERF016`. `--fail-on HIGH` exits `1` when a finding at
that level or above remains.

Tests (standard library only):

```powershell
python -m unittest discover -s tests
```

## ⏱️ Measure in Excel

Import `skills\vba-performance\references\M_PerfTimer.bas` into the workbook
(**VBE > File > Import File**), then in the Immediate window (**Ctrl+G**):

```vb
M_Perf_Compare "Report_BuildOld", "Report_BuildNew", 5, "Data_Reset"
```

It runs each macro once untimed, then five timed runs (calling `Data_Reset`
before each, when given), and prints both medians and the speed-up. For one
procedure, wrap blocks in `M_Perf_Start "label"` / `M_Perf_Stop "label"` and
call `M_Perf_Report`. Remove the module when the measurement is done.

To check the timing module itself, import `tests\modules\M_PerfTimer.bas`
and `tests\modules\M_PerfTimer_Test.bas` into an empty `.xlsm` and run
`M_PerfTest_Run` in the Immediate window. It writes 5,000 values to its own
`PerfTest` sheet, one cell at a time and then from one array; the array
write should be more than 50 times faster (x147.6 on the first check,
2026-11-24; x156.0 on the v1.0.0 candidate, 2026-12-04). Edit the timer in `skills\vba-performance\references\` and copy
it to `tests\modules\`: a unit test fails while the two differ.

## 🚀 Release a new version

Releases are made only on request and follow [`RELEASING.md`](RELEASING.md).
In short: work collects on the active `release/X.Y.Z` branch
([`CONTRIBUTING.md`](CONTRIBUTING.md)); the changelog, `plugin.json` and the
**plugin** badge name the version; the release branch is merged into `main`;
that merge commit is checked in CI and in Excel, tagged `vX.Y.Z` and
published with the plugin ZIP, `SHA256SUMS.txt` and a Sigstore signature for
each.

Only a raised version reaches claude.ai: after a release, **Manage
marketplaces > Check for updates**, then open a new session (a running
session keeps the version it started with).

### ☁️ One-time setup on claude.ai

**Customize > Plugins > Add > Add marketplace**, enter
`danielep71/SKILL-VBA-PERFORMANCE` and turn on **Sync automatically**. Then
open the plugin `vba-performance` and press **Add**: until then it is only
listed, not installed, and gets no updates. After each release, **Check for
updates** pulls the new version.

### 📦 Fallback: upload a ZIP

```powershell
python tools\build_plugin.py
```

It writes `dist\vba-performance-plugin-<version>.zip`; the **Repository integrity** run of the
same commit has the same ZIP, byte for byte, as the artifact
`vba-performance-plugin`, and each release carries it as an asset with its
checksum and signature. Upload it under **Plugins > Add > Upload plugin**.

## 💻 Local-only install

Without claude.ai, copy the skill folder into your user skills:

```powershell
$dest = Join-Path $HOME '.claude\skills'
New-Item -ItemType Directory -Force $dest | Out-Null
git clone https://github.com/danielep71/SKILL-VBA-PERFORMANCE.git "$env:TEMP\vba-performance"
Copy-Item "$env:TEMP\vba-performance\skills\vba-performance" $dest -Recurse -Force
Remove-Item "$env:TEMP\vba-performance" -Recurse -Force
```

> [!WARNING]
> Install one way only: the claude.ai plugin already syncs to a signed-in
> local Claude Code, and two copies (marketplace, ZIP upload, `.skill` file or
> folder) would show up as two skills. If you saved the `.skill` file earlier,
> remove that copy before adding the plugin.

---

<div align="center">
<sub>MIT licensed · see <a href="LICENSE">LICENSE</a></sub>
</div>
