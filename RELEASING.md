# 🚀 Releasing vba-performance

This is the maintainer runbook for **releasing a version** of the plugin.
The branch model and day-to-day changes are in
[`CONTRIBUTING.md`](CONTRIBUTING.md); the changelog format is in
[`CHANGELOG.md`](CHANGELOG.md).

> [!IMPORTANT]
> Nothing is released, versioned, tagged or integrated into `main` unless the
> owner asks for it explicitly. Closing a milestone does not authorize a
> release, and unreleased work stays under `## [Unreleased]` in the
> changelog.

<a id="current-status"></a>

## 🧭 Current status

| Property | State |
| --- | --- |
| Released versions | 1.1.0 (2026-12-10), tag `v1.1.0` (#56). 1.0.0 (2026-12-05), tag `v1.0.0`, the first tagged release (#5); plugin 1.0.0 was installed from `main` through the marketplace from 2026-11-23, before the tag |
| Active branch | `release/1.1.0` ([branch model](CONTRIBUTING.md#branches)) |
| Version | `version` in `.claude-plugin/plugin.json`, shown by the **plugin** badge in `README.md` |
| Checks | `python tools/check_release.py` (changelog and version), `python -m unittest discover -s tests`, the checker on `references/`, the plugin build; all run in **CI**. `python tools/check_issues.py --all` (issue metadata) runs by hand: it reads GitHub |
| Excel check | `M_PerfTest_Run` from `tests/modules/` ([step 6](#6-check-in-excel)) |

<a id="versioning"></a>

## 🏷️ Versioning

| Item | Convention |
| --- | --- |
| Version | Semantic Versioning `MAJOR.MINOR.PATCH`. Patch: a correction that changes no rule, severity or recipe on purpose. Minor: a new rule, recipe or option, or a changed severity. Major: a removed rule or option, or a changed report format that a caller may parse (`--json`) |
| Where it lives | `.claude-plugin/plugin.json` and the README badge, raised together. There is no separate version file: `tools/build_plugin.py` and `tools/check_release.py` both refuse a badge that differs from `plugin.json` |
| Release branch | `release/X.Y.Z`, without `v`, opened only by owner decision |
| Milestone | `vX.Y.Z - <title>`, matching the release branch |
| Changelog | Work stays under `## [Unreleased]` until release preparation is approved; the release PR moves it to `## [X.Y.Z] - YYYY-MM-DD` (Europe/Rome date) and adds the link reference |
| Tag | Annotated `vX.Y.Z` on the certified commit on `main` |
| GitHub release | Created from the tag, with the certified assets only |

`python tools/check_release.py` enforces the link between the changelog and
the version: `[Unreleased]` first, `## [X.Y.Z] - YYYY-MM-DD` with a real date,
newest first, a link reference for every heading, and `plugin.json` equal to
the newest dated version. The link references of a version resolve once its
tag exists.

Only a raised version reaches claude.ai users: the marketplace compares
`plugin.json` with the installed copy, so a change merged into `main` without
a new version is never offered as an update.

<a id="release-invariants"></a>

## 🔒 Release invariants

A release is valid only when:

1. one exact candidate SHA is frozen and reviewable;
2. the changelog entry for the version is dated and matches the scope;
3. **CI** is green on that candidate, and `tools/check_release.py` passes;
4. the Excel check passes on that candidate;
5. the plugin ZIP is built from that candidate and its SHA-256 equals the
   ZIP that **CI** built from the same commit;
6. an annotated `vX.Y.Z` tag targets the candidate on `main`; and
7. the post-publication checks pass.

If source changes after the checks, the evidence is stale and the checks run
again. Never repair an asset that has been checked or published: build a new
one from a new candidate.

## 📦 Releasing a version

Performed only on the owner's explicit request.

The candidate is the merge commit that brings the release branch into `main`:
it is checked, the ZIP is built from it, and the tag is put on it, so all
three name one SHA.

### 1. Run the maintenance audit

Before the scope is fixed, check that GitHub tells the truth about the work.
The audit corrects issues, comments and other repository text; it changes no
code, merges no PR, changes no setting, deletes no branch and publishes
nothing. Go through every page of each list, not only the first.

Judge each item by its evidence: the current code, the merged PRs, the CI and
Excel results, the linked discussions and the dependencies. A title, a label,
a ticked checkbox, a merged PR or a green check is not proof on its own that
every acceptance criterion is met.

1. **Issues in the release milestone, open and closed.** Check that each
   closed one really meets its scope and acceptance criteria: title, body,
   labels (one priority; `blocked` only while a named prerequisite is open),
   assignee, milestone, checkboxes, the `## Schedule` section, linked PRs and
   follow-ups, as [closing an issue](CONTRIBUTING.md#closing-an-issue)
   describes. Start with `python tools/check_issues.py --all`: it checks the
   Schedule dates against the milestone, the priority, the assignee, the
   milestone and the `blocked` label; the rest is judged by hand. Reopen an issue closed too early and say what remains. Tell
   completed work apart from duplicates, rejected proposals and work deferred
   on purpose, and close each with the matching reason; for a duplicate, name
   the issue it duplicates and carry over any requirement only the duplicate
   had. Never tick a criterion that has not been verified. An issue that
   still needs work is assigned to the maintainer.
2. **Other open issues.** Check that each is still outstanding work, bring
   stale text and links up to date, and move it out of the milestone, or
   into it, only by decision (a new issue gets the active milestone
   automatically: [issue automation](CONTRIBUTING.md#issue-automation)).
3. **PR comments and review threads**, on open and closed PRs. Look for wrong
   claims, stale instructions and unresolved findings. Check review evidence
   against the commit it names, and tell an automated review, CI and a manual
   test apart. A statement that was true when written stays; a later change
   is noted next to it. Never edit another contributor's words, or a bot's
   status summary, so that it implies an approval or a completion. Resolve a
   thread only when its concern is addressed or explicitly accepted; a
   finding that needs code is reported, not resolved.
4. **Notifications** of this repository. Mark one done only when nothing
   remains to do.
5. **Repository wording.** Look for text that does not belong to this
   repository or is no longer true: copied instructions, wrong paths, stale
   versions, names of other projects that are not real dependencies,
   comparisons or deliberate links. Keep licence notices and source
   attribution. In text written for the maintainer, prefer direct, impersonal
   wording to "the owner" or "the user", but keep the records of who
   requested, approved or did something.
6. **Automated signatures.** Issue and PR bodies and comments, milestone
   descriptions and release notes carry no signature or footer that a tool
   appended on its own; remove any, without changing the rest of the text.

Apply routine corrections that the evidence supports directly. Leave an item
unchanged when it is ambiguous or needs a decision, and report it.

End with a report in [`docs/release-audits/`](docs/release-audits/README.md),
one dated file per audit, merged through a documentation PR into the release
branch. A finding that needs code is fixed through a task PR before step 2.

### 2. Finalize the changelog and the version

In one task PR into the release branch:

- move the `[Unreleased]` entries into `## [X.Y.Z] - YYYY-MM-DD`, keep an empty
  `## [Unreleased]`, and add the link references:

  ```text
  [Unreleased]: https://github.com/danielep71/SKILL-VBA-PERFORMANCE/compare/vX.Y.Z...HEAD
  [X.Y.Z]: https://github.com/danielep71/SKILL-VBA-PERFORMANCE/compare/vPREVIOUS...vX.Y.Z
  ```

  (the first release links to `releases/tag/vX.Y.Z` instead of a comparison);
- set `version` in `.claude-plugin/plugin.json` and the README badge to
  `X.Y.Z`;
- update [Current status](#current-status).

`python tools/check_release.py` must pass.

### 3. Integrate into main and freeze the candidate

Follow [integrating the release branch into main](CONTRIBUTING.md#integrating-the-release-branch-into-main),
which leaves the release branch level with `main`. The merge commit on `main`
is the candidate: record its full SHA, the previous tag (if any) and the
version. Review its diff against the previous tag (for the first release, the
diff of the integration PR), and check in **Settings > Rules** that the
rulesets in [recommended GitHub settings](CONTRIBUTING.md#recommended-github-settings)
are active, the `v*` tag ruleset above all. Until the tag exists, the
release branch takes only fixes for a check that failed on the candidate;
such a fix records its change in the dated `## [X.Y.Z]` section, is
integrated again, and the new merge commit becomes the candidate.

### 4. Check CI on the candidate

The push to `main` runs the **Repository integrity** workflow (`ci.yml`, the
CI) on the candidate. Every job must be green:
unit tests on Python 3.11, 3.12 and 3.13, the checker on `references/`, the
label self-tests, `tools/check_release.py` and the plugin build. Locally, on a
clean checkout of the candidate:

```sh
git switch --detach FULL_SHA
python -m unittest discover -s tests
python tools/check_release.py
```

### 5. Build the plugin ZIP

On the same clean checkout:

```sh
python tools/build_plugin.py
```

It writes `dist/vba-performance-plugin-X.Y.Z.zip`. The build is reproducible,
so its SHA-256 must equal that of the artifact `vba-performance-plugin` of the
**Repository integrity** run on the candidate (download it from the run page and unzip the
outer archive GitHub adds). Then write the checksum file next to it:

```powershell
Set-Location .\dist
$h = (Get-FileHash .\vba-performance-plugin-X.Y.Z.zip -Algorithm SHA256).Hash.ToLower()
"$h  vba-performance-plugin-X.Y.Z.zip" | Set-Content -Encoding ascii SHA256SUMS.txt
```

### 6. Check in Excel

On Windows desktop Excel, with the candidate checked out:

1. Import `tests/modules/M_PerfTimer.bas` and `tests/modules/M_PerfTimer_Test.bas`
   into an empty macro-enabled workbook.
2. **Debug > Compile VBAProject**: no error.
3. In the Immediate window run `M_PerfTest_Run`. It must finish without an
   error and print a speed-up above x50, as the module's header expects.
4. Keep the Immediate-window output with the host: Excel version and build,
   bitness, Windows version.

If a check fails, fix it through a task PR into the release branch, integrate
again and check the new merge commit.

### 7. Create the annotated tag

Tag only the checked candidate, from the command line so the tag is annotated:

```sh
git fetch origin
git tag -a vX.Y.Z FULL_SHA -F ../tag-message-vX.Y.Z.txt
git cat-file -t vX.Y.Z        # must print: tag
git push origin vX.Y.Z
```

The tag message is the release's permanent record:

```text
vX.Y.Z - <short release title>

Candidate <full 40-character SHA>.
CI: green (tests 3.11/3.12/3.13, checker, labels, release metadata, build).
Excel: compile OK; M_PerfTest_Run speed-up x<value> (<Excel build>, <bitness>).
ZIP: vba-performance-plugin-X.Y.Z.zip sha256 <hash>, equal to the CI artifact.
Fixes #<n>, #<n>.
Deviations: none.
```

`Deviations:` is mandatory: write `none`, or list each check that was not run
and why. Copy figures verbatim from the run. Never delete and recreate a
published tag.

### 8. Publish the GitHub release

Create the release from the tag as a **draft**, attach
`vba-performance-plugin-X.Y.Z.zip` and `SHA256SUMS.txt`, write the notes from
the changelog section, and only then publish it.

Publishing starts **Sign release assets**
([`.github/workflows/release-signing.yml`](.github/workflows/release-signing.yml)).
It downloads the assets and refuses them unless `SHA256SUMS.txt` lists exactly
the other assets, every hash matches and no signature is attached yet. It then
signs each file with Sigstore keyless signing under the workflow's GitHub
identity, verifies each signature and attaches `<file>.sigstore.json` for each.
Check that the run passed and that the release lists two bundles. If it failed
because an asset was attached after publication, run it by hand: **Actions >
Sign release assets > Run workflow**, from `main`, with the tag.

> [!NOTE]
> Sigstore's transparency log is public: each signature records the
> repository name and the workflow path. Do not turn on GitHub's immutable
> releases: an immutable release accepts no file after publication, so the
> signatures could not be attached.

### 9. Check the published release

1. Download the ZIP, `SHA256SUMS.txt` and the bundle from the release page,
   check the hash, and verify the signature:

   ```sh
   sha256sum --check SHA256SUMS.txt
   cosign verify-blob --new-bundle-format \
     --bundle vba-performance-plugin-X.Y.Z.zip.sigstore.json \
     --certificate-identity-regexp '^https://github.com/danielep71/SKILL-VBA-PERFORMANCE/\.github/workflows/release-signing\.yml@refs/(tags/v[0-9.]+|heads/main)$' \
     --certificate-oidc-issuer https://token.actions.githubusercontent.com \
     vba-performance-plugin-X.Y.Z.zip
   ```

   The signing workflow attaches Sigstore bundles in format v0.3: without
   `--new-bundle-format`, cosign 2.4.1 stops with "bundle does not contain
   cert for verification". The release notes carry the same command.

2. A fresh clone of the tag passes `python -m unittest discover -s tests`.
3. On claude.ai, **Manage marketplaces > Check for updates**: the plugin shows
   version `X.Y.Z`. When the installed copy already carries the same version
   (the first tagged release, 1.0.0), remove the plugin and add it again.
4. In a new session, exactly one copy of the skill is listed; ask it to check
   `tests/fixtures/` and confirm it reports findings.
5. **Detect issue-label drift** reports no drift.
6. The wiki's **Skill-Rules** page lists the same rules and severities as
   `python skills/vba-performance/scripts/check_vba_perf.py --list-rules` on
   a checkout of the tag; if not, correct the wiki and record it.
7. The texts written during the release (release notes, the release issue,
   the milestone description, closing comments) carry no signature or footer
   that a tool appended on its own; remove any.

## 🧾 Evidence record

Keep, in the release notes or the issue of the release: the candidate SHA, the
previous tag, the CI run, the Excel host and the `M_PerfTest_Run` output, the
ZIP name, size and SHA-256 and its match with the CI artifact, the signing
run, the integration PR, the post-publication checks, the date and time of
each check (Europe/Rome), and any deviation. A release note summarizes the
evidence; it does not replace it.

## 🧯 Recovery

- **Before tagging:** fix through a task PR, integrate again and rerun the
  checks on the new candidate.
- **After tagging, before publishing:** stop and record the problem; prefer a
  new patch version if the tag may have been fetched.
- **After publishing:** do not replace assets or move the tag; the only files
  added are the signatures. Publish a corrected patch version and record the
  problem in its changelog entry. Report a vulnerability as
  [`SECURITY.md`](SECURITY.md) describes.

## ☑️ Maintainer checklist

| # | Gate | Done |
| ---: | --- | :---: |
| 1 | Owner requested the release | ☐ |
| 2 | Maintenance audit done, report merged; every finding fixed, moved out of the release or accepted | ☐ |
| 3 | Changelog, `plugin.json` and README badge finalized; `tools/check_release.py` passes | ☐ |
| 4 | Release branch merged into `main` with a merge commit, and level with `main` again | ☐ |
| 5 | Candidate frozen: the merge commit's full SHA recorded, its diff reviewed, the rulesets active | ☐ |
| 6 | CI green on the candidate; local tests pass on a clean checkout | ☐ |
| 7 | ZIP built from the candidate, SHA-256 equal to the CI artifact, `SHA256SUMS.txt` written | ☐ |
| 8 | Excel check passed and recorded | ☐ |
| 9 | Annotated tag `vX.Y.Z` on the candidate, message complete with `Deviations:` | ☐ |
| 10 | Release published from a draft, signing run green, two bundles attached | ☐ |
| 11 | Published assets verified; claude.ai shows `X.Y.Z`, one copy of the skill, label drift none; the wiki's rule list matches the tag; no tool-appended footer in the release texts | ☐ |
