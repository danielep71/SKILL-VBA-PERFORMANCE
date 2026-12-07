# 🤝 Contributing

How a change reaches the plugin. Releasing a version is in
[`RELEASING.md`](RELEASING.md); issue labels are in
[`docs/ISSUE_LABELS.md`](docs/ISSUE_LABELS.md).

<a id="branches"></a>

## 🌿 Branches

The active release branch is `release/1.1.0`.

| Branch | Purpose and allowed work |
| --- | --- |
| `release/1.1.0` | Active integration branch for all development. Kept after each integration and brought level with `main` through a pull request |
| `main` | Default branch, read by the claude.ai marketplace. Receives the active release branch only through an owner-requested PR merged with a merge commit. Nothing is committed to `main` directly |
| Task branches | Every change: branch from the active release branch, open the PR against it, squash-merge it. Names: `fix/<issue>-<slug>`, `docs/<slug>`, `chore/<slug>` |
| `traffic-history` | Orphan branch written only by `daily-traffic.yml` ([traffic history](#traffic-history)). Never merged, never edited by hand |
| Other `release/*` branches | Created only for an agreed milestone; a version number alone does not open one |

The default branch stays `main`; it is not the development branch. Check the
PR base. Nothing is committed directly to the release branch or to `main`, and
nothing is integrated, versioned, tagged or released without the owner's
explicit request. Never force-push or reset a shared branch.

When a new release branch is created, update this section,
[Current status](RELEASING.md#current-status) in `RELEASING.md` and
`target-branch` in `.github/dependabot.yml`. CI already runs on every
`release/*` branch.

<a id="integrating-the-release-branch-into-main"></a>

### Integrating the release branch into main

Done only when the owner asks. This is an integration, not a release.

1. Confirm the release branch is green and has no open review findings.
2. Open a PR from the release branch into `main`.
3. Merge it with a **merge commit**, not a squash, once CI is green, so the
   history of the release branch stays visible.
4. Bring the release branch level with `main` through a second PR, from
   `main` into the release branch, merged with a **merge commit** once CI is
   green. It carries only the integration merge commit, never new work. It
   needs no new review when its head is the integration merge commit and its
   diff against the release branch is empty; its description then names the
   review of the integration PR.
5. Check that the release branch contains the integration merge commit and
   that CI passed on both branches.

## 🔁 Making a change

1. **Issue first.** Objective, finding, scope, acceptance criteria,
   dependencies, and a `## 📅 Schedule — aligned YYYY-MM-DD` section with start
   date ≤ target date ≤ milestone due date, time zone Europe/Rome. One priority
   label, the type labels that fit ([labels](docs/ISSUE_LABELS.md)), an
   assignee and the milestone. The **Task** issue template holds these
   sections; a new issue with no milestone gets the open milestone with the
   earliest due date ([issue automation](#issue-automation)).
   `python tools/check_issues.py` checks these fields, and the `blocked`
   label, on every open issue (it needs `gh`, logged in; it changes nothing).
2. **Branch** from the active release branch, named after the issue.
3. **Commit** with a subject line and a body that says what changed, why, and
   what was validated at that commit. Commit messages, code and documentation
   carry no personal or employer data.
   Exported VBA (`.bas`, `.cls`, `.frm`) is committed with CRLF line endings
   and marked `-text` in `.gitattributes`: the bytes in Git are the bytes
   installed, and the plugin directory refuses a repository whose rules
   convert line endings. `* text=auto eol=lf` is the only converting rule
   allowed; a test checks both.
4. **Pull request** against the active release branch, using the template.
   A change that adds or alters behavior adds or updates its tests in the
   same pull request; the CI runs them with every warning raised as an error
   (`python -X dev -W error -m unittest discover -s tests`).
   Add a changelog entry under `## [Unreleased]` in the same PR when users of
   the plugin would notice the change.
5. **Review.** CI must be green and the automated review must have covered
   the **exact final head**; record both in the PR's final-head record. Answer
   a review thread before pushing its fix, and resolve it after.
6. **Merge** with a squash, message `Refs #N`, only on the owner's go-ahead.
7. **Close the issue** when its work is merged, as described in
   [closing an issue](#closing-an-issue).

<a id="closing-an-issue"></a>

## ✅ Closing an issue

An issue is closed only when its body records what was done. Before closing
it, or when a closed issue lacks this record:

1. **Acceptance criteria.** Check each one against the merged result: the
   merge commit, CI on that commit and the review of the final head. Tick it
   only if it holds; otherwise leave it unticked and say why, or keep the
   issue open.
2. **Resolution line.** Right after the criteria, one paragraph:
   `Done in #PR, squash-merged into release/X.Y.Z as <short SHA>; in main with #PR (<short SHA>); <tests and checks that passed>; CI green on <commit>; automated review of head <short SHA> with <no findings | findings fixed, answered and resolved>.`
   When several PRs did the work, name each with its merge commit.
3. **Differences from the scope.** One sentence on what the result does
   beyond or short of the written scope, and a link to any later issue that
   changed or replaced it.
4. **Stale notes.** Update any sentence that is no longer true ("still to
   do", "after the owner's setup"), with the date and the evidence.
5. **Metadata.** Labels, assignee and milestone match the work done, and
   `python tools/check_issues.py --all` reports nothing for the issue. The
   `## 📅 Schedule` section keeps its planned dates; the resolution line
   gives the actual ones.
6. **Public text.** No names of other projects, employers, clients,
   machines, user paths or personal data in the title, body or comments.
7. **Close reason.** `completed` when the work merged; `not planned` for a
   duplicate, a rejected proposal or work deferred on purpose, with a
   one-line reason.

In the same pass, update the issues that depend on it: tick their
prerequisite line, and remove `blocked` once every named prerequisite is
closed.

## 📝 Changelog entries

- Describe what a user of the plugin gets: the rule, the recipe, the option,
  the report, and any change in what the checker flags.
- Record only validation actually performed; a unit test is not an Excel
  check.
- Until a version is released, edit the existing entry of a change instead of
  adding a correction to it.
- Never edit a released entry except to fix a factual or link error.

<a id="traffic-history"></a>

## 📈 Traffic history

GitHub keeps repository traffic for 14 days only. `.github/workflows/daily-traffic.yml`
runs every day at 06:00 UTC and by hand, from `main` only, and appends the
day's snapshot to CSV files under `data/` on the orphan `traffic-history`
branch: totals, daily views and clones, referrers and popular paths. It also
writes the three shields.io endpoint files that the README badges read
(`data/badges/`), and opens an alert issue, assigned to the owner and labelled
`P3`, on a views spike, a new star or fork, or a new referrer with at least
five views. The first run creates the branch.

- **What the branch holds:** aggregate counts, the same data GitHub shows to
  repository admins. No visitor is identified. Because the repository is
  public, the branch and the badges are readable by anyone.
- **Not CI:** the workflow runs inline scripts, never repository code, and
  must not be extended to compile or test anything. Software quality stays in
  `ci.yml`, so that the analytics token is never available to a job that
  executes repository code.
- **Permissions:** `contents: read` by default; the `traffic` job alone gets
  `contents: write` to push the history, and the `alert` job alone gets
  `issues: write`, with no checkout and no credentials. History is pushed
  with three attempts and never forced; a newer remote snapshot wins.
- **Credentials:** a dedicated GitHub App with **Administration: Read-only**,
  installed on this repository only. Its Client ID is the variable
  `TRAFFIC_APP_CLIENT_ID` and its private key the secret
  `TRAFFIC_APP_PRIVATE_KEY`, both in the `analytics` environment, whose
  deployment rule allows `main` only. Only the token step receives the key and
  only the fetch step the short-lived token. There is no personal-token
  fallback.
- **Activation:** the schedule runs from `main`, so a change to the workflow
  on the release branch is not active until it is integrated. After the
  integration of a change to the workflow, and after a first setup, the owner
  runs **Actions > Daily traffic export > Run workflow** on `main` once and
  checks for a new commit on `traffic-history` with the four CSV files and
  `data/badges/`. Until the first run the badges read as invalid; the first
  run was made on 2026-12-02 and the scheduled runs follow.
- **Key rotation:** every 90 days, at once if the key may be exposed, and when
  anyone other than the owner changes the workflow: generate a new key,
  replace the secret in `analytics`, run the workflow on `main`, then delete
  the old key. Data older than 14 days cannot be recovered by a later run.

<a id="recommended-github-settings"></a>

## 🔐 Recommended GitHub settings

Rulesets keep the branch model honest; they are set in **Settings > Rules**
and are not checked by CI:

| Ruleset | Targets | Rules |
| --- | --- | --- |
| Protect `main` | `main` | Require a pull request; require CI; block force pushes and deletion |
| Protect release branches | `release/*` | Require a pull request; require CI; block force pushes and deletion |
| Protect release tags | `v*` | Block updates and deletion |

<a id="issue-automation"></a>

## 🗂️ Issue templates and automation

- **Templates** (`.github/ISSUE_TEMPLATE/`): **Task** is a Markdown template
  with the sections of an issue and its Schedule, so the body keeps its
  `## ` headings; **Checker or skill problem** is a form for reports from
  users of the plugin, without labels: the maintainer triages it and adds the
  schedule, priority and milestone. Blank issues are off in the web form, and
  vulnerabilities go to the private channel of `SECURITY.md`.
- **Milestone** (`issue-milestone.yml`): a new or reopened issue with no
  milestone gets the open milestone with the earliest due date; traffic
  alerts are left alone. Moving an issue out of a milestone, or into
  another, stays a decision. Issue events run the copy of the workflow on
  `main`.

Deferred from v1.0.0 (#24) and decided in v1.1.0 (#55):

| Workflow | Decision |
| --- | --- |
| Issue templates | Adopted, as above |
| Milestone on new issues | Adopted, as above |
| CodeQL | No workflow file: the default setup in **Settings > Code security** scans Python and GitHub Actions |
| OpenSSF Scorecard | Dropped: on a one-maintainer repository its review and maintenance checks score low by design, and the pinning, permission and token rules it checks are already followed here |
| PR reference check (`Refs #N`, no closing keyword) | Dropped: the PR template and the squash message `Refs #N` set the reference; issues are closed by hand with their Progress record |
| Settings drift | Dropped: it needs an App token with Administration read in a protected environment; the rulesets above are checked by hand on each release candidate ([RELEASING.md](RELEASING.md), checklist row 5) |
