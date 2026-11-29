# 🤝 Contributing

How a change reaches the plugin. Releasing a version is in
[`RELEASING.md`](RELEASING.md); issue labels are in
[`docs/ISSUE_LABELS.md`](docs/ISSUE_LABELS.md).

<a id="branches"></a>

## 🌿 Branches

The active release branch is `release/1.0.0`.

| Branch | Purpose and allowed work |
| --- | --- |
| `release/1.0.0` | Active integration branch for all development. Kept after each integration and brought level with `main` through a pull request |
| `main` | Default branch, read by the claude.ai marketplace. Receives the active release branch only through an owner-requested PR merged with a merge commit. Nothing is committed to `main` directly |
| Task branches | Every change: branch from the active release branch, open the PR against it, squash-merge it. Names: `fix/<issue>-<slug>`, `docs/<slug>`, `chore/<slug>` |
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
   assignee and the milestone.
2. **Branch** from the active release branch, named after the issue.
3. **Commit** with a subject line and a body that says what changed, why, and
   what was validated at that commit. Commit messages, code and documentation
   carry no personal or employer data.
4. **Pull request** against the active release branch, using the template.
   Add a changelog entry under `## [Unreleased]` in the same PR when users of
   the plugin would notice the change.
5. **Review.** CI must be green and the automated review must have covered
   the **exact final head**; record both in the PR's final-head record. Answer
   a review thread before pushing its fix, and resolve it after.
6. **Merge** with a squash, message `Refs #N`, only on the owner's go-ahead.

## 📝 Changelog entries

- Describe what a user of the plugin gets: the rule, the recipe, the option,
  the report, and any change in what the checker flags.
- Record only validation actually performed; a unit test is not an Excel
  check.
- Until a version is released, edit the existing entry of a change instead of
  adding a correction to it.
- Never edit a released entry except to fix a factual or link error.

## 🔐 Recommended GitHub settings

Rulesets keep the branch model honest; they are set in **Settings > Rules**
and are not checked by CI:

| Ruleset | Targets | Rules |
| --- | --- | --- |
| Protect `main` | `main` | Require a pull request; require CI; block force pushes and deletion |
| Protect release branches | `release/*` | Require a pull request; require CI; block force pushes and deletion |
| Protect tags | `v*` | Block updates and deletion |
