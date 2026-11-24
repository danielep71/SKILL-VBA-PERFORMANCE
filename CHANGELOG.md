# Changelog

All notable changes to the `vba-performance` plugin. Dates are in
Europe/Rome time. Versions follow `.claude-plugin/plugin.json`.

## [Unreleased]

### Added

- `tests/modules/`: a copy of `M_PerfTimer.bas` (a unit test fails when it
  differs from the skill copy) and `M_PerfTimer_Test.bas`, the Excel
  benchmark that compares a per-cell write with an array write on its own
  `PerfTest` sheet (#1). Plugin content unchanged.

## [1.0.0] - 2026-11-23

### Added

- Skill `vba-performance`: workflow to scope the slow path, scan, triage
  findings by how often the code runs, fix without changing results, and
  measure the gain; ranked report format.
- Checker `check_vba_perf.py` with 24 rules (`PERF001`-`PERF024`), loop
  awareness (`For` bounds read once, `Do` / `While` conditions every pass),
  line continuations, `:` separators, string and comment masking,
  `'perf-ignore` suppression, `--json`, `--min-severity`, `--fail-on` and
  `--list-rules`. Standard library only.
- `references/patterns.md`: fix recipe and behavior traps for every rule.
- `references/M_PerfTimer.bas`: high-resolution section timers and an
  old-versus-new benchmark harness (median of several runs, optional reset
  macro), Windows and Mac.
- Tests with a deliberately slow fixture module; CI runs them, the label
  self-tests and the plugin build.
- Issue-label catalogue, sync and drift workflows.
