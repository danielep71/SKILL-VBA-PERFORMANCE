# Release audits

One file per maintenance audit, named `YYYY-MM-DD-vX.Y.Z.md`, merged through a
documentation PR into the release branch before the changelog is finalized
([`RELEASING.md`](../../RELEASING.md#1-run-the-maintenance-audit)).

Each report has these sections:

- **Scope**: what was audited and how much (issues, PRs and comments,
  notifications examined).
- **Changes**: by category, with links and a short reason each.
- **Issues**: reopened, closed, dependencies corrected, review threads
  resolved.
- **Notifications**: marked done, and those left pending with what remains.
- **Open findings**: what is still open and the next actions recommended.
- **Not examined**: what could not be examined, and why.

Keep verified facts apart from assumptions. If pagination, permissions or
missing evidence left something unexamined, say so and do not claim a
complete audit.
