# Security policy

## Supported versions

The latest release and the active release branch (`release/X.Y.Z`) are
supported on a best-effort basis. Until a release is published, only the
active release branch and `main` are. Reports must name a full commit SHA.
Modified copies are unsupported unless the problem reproduces in this
repository.

## Reporting a vulnerability

Do **not** describe a suspected vulnerability in an issue, pull request,
commit message, sample file or screenshot.

Report it privately through **Security -> Report a vulnerability** on this
repository's GitHub page. The report stays visible only to you and the
people who manage the repository's security until an advisory is published.

Include:

- the full commit SHA and the affected file or workflow;
- the impact and minimal reproduction steps, with synthetic data only;
- any workaround you tested.

## Response targets

I maintain this repository alone; the targets are best effort, not a
commitment:

- acknowledgement within 5 business days;
- an initial assessment within 10 business days of receiving enough
  evidence;
- an update at least every 14 days while the report is investigated.

## Scope

**In scope:** the repository's skill files, the checker
(`skills/vba-performance/scripts/check_vba_perf.py`), the VBA modules, the
build and release tooling under `tools/`, and the GitHub Actions workflows.

**Out of scope:**

- vulnerabilities in Excel, Office, Windows, GitHub, Python or Node.js
  themselves;
- organization-controlled macro and deployment policy;
- modified copies;
- a slow macro, a missed finding or an incorrect recommendation, which are
  ordinary defects: report them as issues.

## What the code does when it runs

- The checker reads the VBA files you give it and prints findings. It writes
  nothing and makes no network request.
- `tools/build_plugin.py` reads the tracked plugin files and writes one ZIP
  under `dist/`. `tools/check_release.py` reads three files and writes
  nothing.
- `M_PerfTimer.bas` and the benchmark modules in `tests/modules/` and
  `docs/benchmarks/` run inside a workbook you open and enable macros for.
  They time code, write scratch sheets they create and delete, and call
  Windows timing and WMI read APIs. `M_BookBench8` also uses the clipboard.
  Run them only in a workbook you control.
- The release workflow signs published assets with Sigstore keyless signing
  and uploads the signatures to the release.

## Safe harbor

I welcome good-faith security research within this scope. If you report
privately as described above, use only synthetic data and your own copies
and accounts, do not access, change or delete anyone else's data, and give
me reasonable time to respond before any disclosure, I will not pursue or
support legal action against you for that research. This cannot authorize
testing of GitHub, Microsoft or other third-party systems, whose own
policies apply.
