<div align="center">

# ⚡ VBA-PERFORMANCE

### Find what makes VBA slow. Fix it without changing results. Measure the gain.

**42 rules · Hot-path triage · Fix recipes with their traps · Every figure timed in Excel · Plugin for Claude**

<br>

[![Plugin](https://img.shields.io/badge/plugin-v1.0.0-6f42c1?style=for-the-badge)](.claude-plugin/plugin.json)
[![VBA](https://img.shields.io/badge/VBA-.bas%20%C2%B7%20.cls%20%C2%B7%20.frm-217346?style=for-the-badge)](skills/vba-performance/references/M_PerfTimer.bas)
[![Python](https://img.shields.io/badge/python-3%20%C2%B7%20stdlib%20only-3776AB?style=for-the-badge&logo=python&logoColor=white)](skills/vba-performance/scripts/check_vba_perf.py)
[![EOL](https://img.shields.io/badge/line%20endings-CRLF-555555?style=for-the-badge)](.gitattributes)
[![License](https://img.shields.io/badge/license-MIT-2ea44f?style=for-the-badge)](LICENSE)

<br>

[![Repository integrity](https://img.shields.io/github/actions/workflow/status/danielep71/SKILL-VBA-PERFORMANCE/ci.yml?branch=main&style=flat-square&label=repository%20integrity)](https://github.com/danielep71/SKILL-VBA-PERFORMANCE/actions/workflows/ci.yml)
[![OpenSSF Best Practices](https://www.bestpractices.dev/projects/17519/badge)](https://www.bestpractices.dev/projects/17519)
[![Last commit](https://img.shields.io/github/last-commit/danielep71/SKILL-VBA-PERFORMANCE/main?style=flat-square&label=last%20commit&color=217346)](https://github.com/danielep71/SKILL-VBA-PERFORMANCE/commits/main)
[![Clones](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FSKILL-VBA-PERFORMANCE%2Ftraffic-history%2Fdata%2Fbadges%2Fclones.json&style=flat-square&label=clones)](https://github.com/danielep71/SKILL-VBA-PERFORMANCE)
[![Visitors](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FSKILL-VBA-PERFORMANCE%2Ftraffic-history%2Fdata%2Fbadges%2Fvisitors.json&style=flat-square&label=visitors%20(14d))](https://github.com/danielep71/SKILL-VBA-PERFORMANCE)
[![Visits](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FSKILL-VBA-PERFORMANCE%2Ftraffic-history%2Fdata%2Fbadges%2Fvisits.json&style=flat-square&label=visits)](https://github.com/danielep71/SKILL-VBA-PERFORMANCE)
[![P1 issues](https://img.shields.io/github/issues/danielep71/SKILL-VBA-PERFORMANCE/P1?style=flat-square&label=P1&color=B60205)](https://github.com/danielep71/SKILL-VBA-PERFORMANCE/issues?q=is%3Aissue%20is%3Aopen%20label%3AP1)
[![P2 issues](https://img.shields.io/github/issues/danielep71/SKILL-VBA-PERFORMANCE/P2?style=flat-square&label=P2&color=D93F0B)](https://github.com/danielep71/SKILL-VBA-PERFORMANCE/issues?q=is%3Aissue%20is%3Aopen%20label%3AP2)
[![P3 issues](https://img.shields.io/github/issues/danielep71/SKILL-VBA-PERFORMANCE/P3?style=flat-square&label=P3&color=FBCA04)](https://github.com/danielep71/SKILL-VBA-PERFORMANCE/issues?q=is%3Aissue%20is%3Aopen%20label%3AP3)

<br>

**No add-in · No dependency · Standard-library Python · Signed releases**

[Quick start](#quick-start)
&nbsp;·&nbsp;
[How it works](#how-it-works)
&nbsp;·&nbsp;
[See it work](#see-it-work)
&nbsp;·&nbsp;
[Measured](#measured-not-guessed)
&nbsp;·&nbsp;
[Checker](#the-checker)
&nbsp;·&nbsp;
[Measure in Excel](#measure-in-excel)
&nbsp;·&nbsp;
[Documentation](#documentation)
&nbsp;·&nbsp;
[Website](https://danielep71.github.io/SKILL-VBA-PERFORMANCE/)
&nbsp;·&nbsp;
[Wiki](https://github.com/danielep71/SKILL-VBA-PERFORMANCE/wiki)

---

<p align="center">
  <img width="100%"
       alt="VBA-PERFORMANCE: scan, triage, fix, measure"
       src="docs/assets/banner.svg">
</p>

---

</div>

> [!NOTE]
> **VBA-PERFORMANCE** is a plugin for Claude with one skill, `vba-performance`.
> Give it exported VBA (`.bas`, `.cls`, `.frm`) or a macro that is slow, and it
> scans the code, ranks the findings by how often each line runs, proposes
> fixes that keep the results identical, and times the old and new versions in
> Excel. The scanner is a plain Python script you can also run on its own.

> [!IMPORTANT]
> A finding is a lead, not a verdict. The checker reads text: it does not know
> types or data sizes, so the skill confirms each lead against how often the
> code runs before it proposes a change, and a fix that would change behavior
> is proposed, never applied.

## ✨ Features

| | Step | In short |
|---|---|---|
| 🔍 | **Static scan** | 42 rules in two categories (workbook interaction, pure VBA) for the shapes that make VBA slow: `Range`/`Cells` in loops, `Select`/`Activate`, `S = S & X`, `ReDim Preserve` in loops, row deletes in loops, clipboard copies, per-row `VLookup`/`Match`/`Find`, volatile UDFs, missing `ScreenUpdating`/`Calculation` guards |
| 🎯 | **Hot-path triage** | Findings ranked by how often the code runs; a slow line that runs five times is dismissed, with the reason |
| 🧰 | **Fix recipes** | Arrays instead of cell-by-cell, Dictionary instead of repeated lookups, `Join` instead of concatenation, one-block deletes, and the traps that would change results (`.Value` vs `.Value2`, single cells, formulas overwritten) |
| 📊 | **Measured rules** | Each rule's cost was timed in Excel (median of five runs): [`docs/RECOMMENDATIONS.md`](docs/RECOMMENDATIONS.md) lists the figures, the benchmark modules in `docs/benchmarks/` reproduce them |
| ⏱️ | **Measured gain** | `M_PerfTimer.bas`: section timers and an old-versus-new benchmark (median of several runs) in the Immediate window |
| 🛡️ | **Behavior preserving** | Same results, same errors, same sheet state on exit; a fix that changes behavior is proposed, not applied |

<a id="how-it-works"></a>

## 🧭 How it works

```mermaid
flowchart LR
    A["1 · Scan<br/>42 rules<br/>check_vba_perf.py"] --> B["2 · Triage<br/>how often<br/>does it run?"]
    B --> C["3 · Fix<br/>recipes in<br/>patterns.md"]
    C --> D["4 · Measure<br/>old vs new<br/>M_PerfTimer.bas"]
    D -. "gain too small" .-> B
```

1. **Scan.** The checker lists every line that matches a known cost, with its
   rule, severity and the fix behind it.
2. **Triage.** A finding inside a loop that runs 100,000 times matters; the
   same finding in a macro that runs once does not. The skill infers the data
   size from the code and the project, keeps what is hot and says why it
   drops the rest.
3. **Fix.** Each rule has a recipe and the traps that would change the result.
4. **Measure.** The old and the new macro run in Excel, one after the other, and
   the medians say whether the change paid off.

<a id="see-it-work"></a>

## 👀 See it work

A deliberately slow module ([`tests/fixtures/M_Slow.bas`](tests/fixtures/M_Slow.bas)):

```vb
For i = 2 To Cells(Rows.Count, 1).End(xlUp).Row
    Cells(i, 3).Value = Cells(i, 1).Value * 2
    Buffer = Buffer & Cells(i, 2).Text & ","
    ReDim Preserve Items(i)
    If Cells(i, 4).Value = "" Then Rows(i).Delete
Next i
```

and what the checker reports (`--min-severity HIGH`, abridged):

```text
tests/fixtures/M_Slow.bas
  [workbook]
     12  HIGH   PERF002  Excel object-model access inside a loop in SlowReport
         | Cells(i, 3).Value = Cells(i, 1).Value * 2
     15  HIGH   PERF005  Rows/cells deleted or inserted inside a loop in SlowReport
         | If Cells(i, 4).Value = "" Then Rows(i).Delete
  [vba]
     13  HIGH   PERF003  String built by repeated concatenation in a loop in SlowReport
         | Buffer = Buffer & Cells(i, 2).Text & ","

13 finding(s)
  workbook: 9 (9 HIGH)
  vba: 4 (4 HIGH)
Run with --list-rules for the fix behind each rule.
```

Inside Claude the skill goes on from there: it keeps the lines that run most,
rewrites them, and prints the speed-up it measured.

<a id="measured-not-guessed"></a>

## 📊 Measured, not guessed

Every rule rests on a timing taken in Excel 365 (64-bit), median of five runs,
every variant checked to return the same result. A selection from
[`docs/RECOMMENDATIONS.md`](docs/RECOMMENDATIONS.md), which has all the rows,
the machines and the raw output:

| Pattern | Rule | Cost | Against the fix |
| --- | --- | --- | --- |
| Large array passed `ByVal ... As Variant` (10,000 x 20) | `PERF025` | 3.4 ms per call | 26,000x `ByRef` |
| Array in extra parentheses, `Foo (Data)` (10,000 x 20) | `PERF037` | 6.4-17 ms per call | 21,000-30,000x `Foo Data` |
| `Debug.Print` on every loop pass, editor open or closed | `PERF020` | 0.45-1.8 ms per line | 10,700-46,000x the loop without it |
| `ws.UsedRange.Rows.Count` in a loop condition | `PERF024` | 0.21 ms per pass | 7,200-10,600x a bound read once |
| `DoEvents` on every loop pass | `PERF009` | 46 us-0.3 ms per pass | 1,700-11,900x no `DoEvents` |
| A row deleted per loop pass (2,500 of 5,000 rows) | `PERF005` | 0.86 ms per delete | 152x rebuilding the block in an array |
| `.Select` then `ActiveCell` per cell, `ScreenUpdating` on | `PERF001` | 1.6 ms per cell | 55x a direct write |
| `Cells(r, c).Value` read and write per row | `PERF002` | 31 us per row | 42-46x one read and one write of the block |

Ratios hold better than absolute times, so the figures are quoted to two
significant figures and the ratio is what to rely on.

<a id="quick-start"></a>

## ⚡ Quick start

### ☁️ On claude.ai (recommended)

**Customize > Plugins > Add > Add marketplace**, enter
`danielep71/SKILL-VBA-PERFORMANCE` and turn on **Sync automatically**. Then
open the plugin `vba-performance` and press **Add**: until then it is only
listed, not installed, and gets no updates. After each release, **Check for
updates** pulls the new version, and a new session picks it up (a running
session keeps the version it started with).

### 📦 From a ZIP

```powershell
python tools\build_plugin.py
```

It writes `dist\vba-performance-plugin-<version>.zip`; the **Repository integrity** run of the
same commit has the same ZIP, byte for byte, as the artifact
`vba-performance-plugin`, and each release carries it as an asset with its
checksum and signature. Upload it under **Plugins > Add > Upload plugin**.

### 💻 Local only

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

### 🪄 Then ask

> *"This macro takes four minutes on 80,000 rows. Find out why and speed it up
> without changing the results."*

<a id="the-checker"></a>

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
| 🔴 **HIGH** | `Range` / `Cells` / `.Value` / `.Font` / `.UsedRange`... inside a loop · row / cell `Delete` or `Insert` in a loop · `VLookup` / `Match` / `CountIf` / `.Find` in a loop · `Evaluate` / `[A1]` in a loop · `Calculate` in a loop · `Application.Volatile` · `Select` / `Activate` or clipboard in a loop | `S = S & X` (or `S = S + X` on text) in a loop · `DoEvents` every iteration · `Collection(i)` by index in a loop · `CreateObject("Scripting.Dictionary")` in a loop · a `Do While` bound read from the sheet (`UsedRange`, `.End(`) |
| 🟠 **MEDIUM** | `.Select` / `.Activate` · whole column / row (`"A:A"`) read into VBA · any other `WorksheetFunction` call in a loop · `Application.StatusBar` in a loop without a throttle · sheet writes in a loop without `ScreenUpdating = False` · application state turned off and never restored | `ReDim Preserve` in a loop · `Debug.Print` in a loop · `RegExp` / `FileSystemObject` created in a loop · `Do While` condition with `.Count` on an `As Object` variable · calls through an `As Object` variable in a loop · `Join` of the array the loop fills, or inside `InStr` |
| 🟡 **LOW** | `Selection` / `ActiveCell` reads · `.Copy` / `.Paste` / `.PasteSpecial` outside a loop | implicit Variant (`Dim A, B As Long`) · `As Integer` · `Left` / `Mid` / `Trim` without `$` in a loop · `As New` · `IIf` / `Choose` / `Switch` / other `CreateObject` in a loop · `Do While` condition with `.Count` on another object · `Declare`d API calls in a loop (MEDIUM for `Sleep` or `DoEvents` polling) · `DateDiff` / `DatePart` / `Format$` in a loop · `ADODB.Stream` `ReadText` of UTF-8 · a `ByVal X As Variant` that the body indexes as an array (HIGH if it is walked or 2-D and called in a loop) |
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

<a id="measure-in-excel"></a>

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

## 🚀 Releases

Releases are made only on request and follow [`RELEASING.md`](RELEASING.md).
In short: work collects on the active `release/X.Y.Z` branch
([`CONTRIBUTING.md`](CONTRIBUTING.md)); the changelog, `plugin.json` and the
**plugin** badge name the version; the release branch is merged into `main`;
that merge commit is checked in CI and in Excel, tagged `vX.Y.Z` and
published with the plugin ZIP, `SHA256SUMS.txt` and a Sigstore signature for
each. Only a raised version reaches claude.ai.

## 📁 Layout

<details>
<summary>The repository tree</summary>

```text
vba-performance/
├── .claude-plugin/
│   ├── icon.png                    🖼️ listing icon (1024 px), named in plugin.json
│   ├── marketplace.json            🛒 lets claude.ai sync the plugin from this repo
│   └── plugin.json                 📦 name, version, description, icon
├── .github/
│   ├── workflows/                  ⚙️ CI, label sync and drift, release signing, daily traffic export, issue milestone
│   ├── ISSUE_TEMPLATE/             🗂️ task template, problem-report form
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
│   ├── assets/                     🖼️ the banner at the top of this page, the website's social preview
│   ├── index.html                  🌐 the project website (GitHub Pages)
│   ├── WEBSITE.md                  🌐 how the website is published and kept
│   ├── RECOMMENDATIONS.md          📊 what was measured in Excel (runs A-K) and what it changes
│   ├── benchmarks/                 🏁 the M_BookBench modules and their result files
│   ├── release-audits/             🔎 one report per release
│   └── ISSUE_LABELS.md             🏷️ issue rules and labels
├── tests/
│   ├── fixtures/M_Slow.bas         🐢 a deliberately slow module
│   ├── fixtures/issues/            📋 recorded GitHub API answers for the issue check
│   ├── modules/
│   │   ├── M_PerfTimer.bas         ⏱️ copy of the skill's timer (a test keeps it identical)
│   │   └── M_PerfTimer_Test.bas    🧪 Excel benchmark: per-cell vs array write
│   ├── test_check_issues.py        🧪 issue-check tests
│   ├── test_check_vba_perf.py      🧪 checker tests
│   ├── test_line_endings.py        🧪 VBA stored with CRLF, no converting rule in .gitattributes
│   └── test_release_tools.py       🧪 release check, reproducible build and icon tests
├── tools/
│   ├── build_plugin.py             🛠️ builds the uploadable ZIP, reproducibly
│   ├── check_issues.py             📋 issue schedule, labels, assignee, milestone, `blocked`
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

</details>

<a id="documentation"></a>

## 📚 Documentation

| Document | What it covers |
| --- | --- |
| [`skills/vba-performance/SKILL.md`](skills/vba-performance/SKILL.md) | The workflow, the rule table and the report format |
| [`skills/vba-performance/references/patterns.md`](skills/vba-performance/references/patterns.md) | Fix recipe and behavior traps for every rule |
| [`docs/RECOMMENDATIONS.md`](docs/RECOMMENDATIONS.md) | What was timed in Excel, on which runs, and what each result changed |
| [`CHANGELOG.md`](CHANGELOG.md) | What changed in each version |
| [`CONTRIBUTING.md`](CONTRIBUTING.md) | Branch model and how a change lands |
| [`RELEASING.md`](RELEASING.md) | How a version is released, checked and signed |
| [`docs/ISSUE_LABELS.md`](docs/ISSUE_LABELS.md) | Issue priorities and labels |
| [`docs/WEBSITE.md`](docs/WEBSITE.md) | The GitHub Pages landing page: publishing and maintenance |
| [Website](https://danielep71.github.io/SKILL-VBA-PERFORMANCE/) | The project landing page: workflow, measured results, install |
| [Wiki](https://github.com/danielep71/SKILL-VBA-PERFORMANCE/wiki) | Long-form guides: the rules, the measurement method, working with Excel |
| [`SECURITY.md`](SECURITY.md) | How to report a vulnerability |

---

<div align="center">
<sub>MIT licensed · see <a href="LICENSE">LICENSE</a></sub>
</div>
