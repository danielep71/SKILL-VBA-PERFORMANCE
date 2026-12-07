#!/usr/bin/env python3
"""Check the metadata of the repository's issues.

Usage:
    python tools/check_issues.py [--repo OWNER/NAME] [--all] [--input FILE]

Reads the issues and milestones through ``gh api`` (REST) and checks every
open issue, or every issue with ``--all``:

- a ``## 📅 Schedule — aligned YYYY-MM-DD`` section with a start date, a
  target date, the milestone due date followed by the milestone title in
  brackets, and ``Time zone: Europe/Rome``; start <= target <= milestone due
  date, and the due date and title equal those of the issue's milestone;
- exactly one priority label (``P1``, ``P2``, ``P3``);
- at least one assignee and a milestone;
- ``blocked`` exactly while the ``Blocked by #N, #M`` sentence of its
  ``## 🔗 Dependencies`` section names an open issue (never on a closed one);
- no cycle among the ``Blocked by`` links of open issues.

Issues opened by the daily traffic workflow (title ``Traffic alert: ...``)
and pull requests are skipped. ``--input`` reads a saved JSON object
``{"issues": [...], "milestones": [...]}`` instead of calling GitHub.

Read-only: it changes nothing on GitHub. Prints one line per problem and
exits 1 when there is any, 2 when the data cannot be read. CONTRIBUTING.md
and RELEASING.md say when to run it. Standard library only.
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import subprocess
import sys
from pathlib import Path
from typing import Iterable

ROOT = Path(__file__).resolve().parent.parent
PRIORITIES = ("P1", "P2", "P3")
SKIP_TITLE = re.compile(r"^Traffic alert: ")
SECTION = re.compile(r"^## (?P<title>.+?)\s*$", re.M)
SCHEDULE = re.compile(r"^## 📅 Schedule — aligned (?P<date>\d{4}-\d{2}-\d{2})\s*$", re.M)
START = re.compile(r"^- Start date: (?P<date>\d{4}-\d{2}-\d{2})\s*$", re.M)
TARGET = re.compile(r"^- Target date: (?P<date>\d{4}-\d{2}-\d{2})\s*$", re.M)
DUE = re.compile(r"^- Milestone due date: (?P<date>\d{4}-\d{2}-\d{2}) \((?P<title>[^\r\n]+)\)\s*$",
                 re.M)
ZONE = re.compile(r"^- Time zone: Europe/Rome\s*$", re.M)
BLOCKED_BY = re.compile(r"\bBlocked by (?P<refs>#\d+(?:(?:,\s*|,?\s+and\s+)#\d+)*)")
REF = re.compile(r"#(\d+)")


def section(body: str, title: str) -> str | None:
    """Return the text of the ``## ...`` section whose title contains title."""
    matches = list(SECTION.finditer(body))
    for index, match in enumerate(matches):
        if title in match["title"]:
            end = matches[index + 1].start() if index + 1 < len(matches) else len(body)
            return body[match.end():end]
    return None


def _date(text: str, where: str, problems: list[str]) -> dt.date | None:
    try:
        return dt.date.fromisoformat(text)
    except ValueError:
        problems.append(f"{where}: {text} is not a calendar date")
        return None


def blocked_by(body: str) -> list[int]:
    """Issue numbers named by 'Blocked by #N, #M' in the Dependencies section."""
    text = section(body, "Dependencies")
    if text is None:
        return []
    numbers: list[int] = []
    for match in BLOCKED_BY.finditer(text):
        numbers.extend(int(n) for n in REF.findall(match["refs"]))
    return numbers


def check_schedule(number: int, body: str, milestone: dict | None) -> list[str]:
    where = f"#{number}"
    problems: list[str] = []
    if not SCHEDULE.search(body):
        return [f"{where}: no Schedule section headed 'aligned YYYY-MM-DD'"]
    text = section(body, "Schedule") or ""
    found = {}
    for name, pattern in (("start date", START), ("target date", TARGET),
                          ("milestone due date", DUE)):
        match = pattern.search(text)
        if not match:
            problems.append(f"{where}: Schedule has no '{name}' line"
                            + (" with the milestone title in brackets"
                               if name == "milestone due date" else ""))
            continue
        found[name] = (_date(match["date"], where, problems), match)
    if not ZONE.search(text):
        problems.append(f"{where}: Schedule has no 'Time zone: Europe/Rome' line")
    start = found.get("start date", (None, None))[0]
    target = found.get("target date", (None, None))[0]
    due, due_match = found.get("milestone due date", (None, None))
    if start and target and start > target:
        problems.append(f"{where}: start date {start} is after target date {target}")
    if target and due and target > due:
        problems.append(f"{where}: target date {target} is after milestone due date {due}")
    if due_match and milestone:
        real_due = (milestone.get("due_on") or "")[:10]
        if not real_due:
            problems.append(f"{where}: milestone '{milestone.get('title')}' has no due date")
        elif due_match["date"] != real_due:
            problems.append(f"{where}: Schedule says milestone due {due_match['date']}, "
                            f"the milestone is due {real_due}")
        if due_match["title"] != milestone.get("title"):
            problems.append(f"{where}: Schedule names milestone '{due_match['title']}', "
                            f"the issue is in '{milestone.get('title')}'")
    return problems


def _cycles(edges: dict[int, list[int]]) -> list[list[int]]:
    """Return each cycle once, as the list of issue numbers along it."""
    cycles: list[list[int]] = []
    seen: set[tuple[int, ...]] = set()
    state: dict[int, int] = {}
    path: list[int] = []

    def visit(node: int) -> None:
        state[node] = 1
        path.append(node)
        for nxt in edges.get(node, []):
            if state.get(nxt) == 1:
                cycle = path[path.index(nxt):]
                low = cycle.index(min(cycle))
                key = tuple(cycle[low:] + cycle[:low])
                if key not in seen:
                    seen.add(key)
                    cycles.append(list(key))
            elif nxt in edges and state.get(nxt) is None:
                visit(nxt)
        path.pop()
        state[node] = 2

    for node in sorted(edges):
        if state.get(node) is None:
            visit(node)
    return cycles


def check(issues: Iterable[dict], milestones: Iterable[dict],
          include_closed: bool = False) -> tuple[list[str], int]:
    """Return the problems found and the number of issues checked."""
    issues = [i for i in issues if "pull_request" not in i]
    milestones = {m.get("number"): m for m in milestones}
    by_number = {i["number"]: i for i in issues}
    problems: list[str] = []
    checked = 0
    edges: dict[int, list[int]] = {}
    for issue in sorted(issues, key=lambda i: i["number"]):
        number = issue["number"]
        is_open = issue.get("state") == "open"
        if SKIP_TITLE.match(issue.get("title", "")):
            continue
        if not is_open and not include_closed:
            continue
        checked += 1
        where = f"#{number}"
        body = issue.get("body") or ""
        labels = {label["name"] for label in issue.get("labels", [])}
        priorities = sorted(labels & set(PRIORITIES))
        if len(priorities) != 1:
            problems.append(f"{where}: expected one priority label, found "
                            + (", ".join(priorities) or "none"))
        if not issue.get("assignees"):
            problems.append(f"{where}: no assignee")
        milestone = issue.get("milestone")
        if milestone:
            milestone = milestones.get(milestone.get("number"), milestone)
        else:
            problems.append(f"{where}: no milestone")
        problems.extend(check_schedule(number, body, milestone))

        deps = blocked_by(body)
        unknown = [n for n in deps if n not in by_number]
        for n in unknown:
            problems.append(f"{where}: 'Blocked by' names #{n}, which is not an issue")
        open_deps = [n for n in deps
                     if n in by_number and by_number[n].get("state") == "open"]
        if not is_open:
            if "blocked" in labels:
                problems.append(f"{where}: closed, but still labelled 'blocked'")
            continue
        if open_deps:
            edges[number] = open_deps
            if "blocked" not in labels:
                problems.append(f"{where}: blocked by open "
                                + ", ".join(f"#{n}" for n in open_deps)
                                + ", but not labelled 'blocked'")
        elif "blocked" in labels:
            problems.append(f"{where}: labelled 'blocked', but "
                            + ("no issue named in 'Blocked by' is open"
                               if deps else "its Dependencies name no 'Blocked by #N'"))
    for cycle in _cycles(edges):
        problems.append("blocked cycle: " + " -> ".join(f"#{n}" for n in cycle + cycle[:1]))
    return problems, checked


def _pages(text: str) -> list:
    """Join the JSON arrays that 'gh api --paginate' prints one after another."""
    decoder = json.JSONDecoder()
    items: list = []
    index = 0
    while True:
        while index < len(text) and text[index].isspace():
            index += 1
        if index >= len(text):
            return items
        page, index = decoder.raw_decode(text, index)
        if not isinstance(page, list):
            raise ValueError("expected a JSON array from the GitHub API")
        items.extend(page)


def _gh(path: str) -> list:
    result = subprocess.run(["gh", "api", "--paginate", path],
                            capture_output=True, text=True, encoding="utf-8",
                            check=False)
    if result.returncode != 0:
        raise RuntimeError(f"gh api {path}: {result.stderr.strip()}")
    return _pages(result.stdout)


def _origin_repo() -> str | None:
    try:
        url = subprocess.run(["git", "-C", str(ROOT), "remote", "get-url", "origin"],
                             capture_output=True, text=True, check=True).stdout.strip()
    except (OSError, subprocess.CalledProcessError):
        return None
    match = re.search(r"github\.com[:/](?P<repo>[^/]+/[^/]+?)(?:\.git)?/?$", url)
    return match["repo"] if match else None


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--repo", help="OWNER/NAME (default: the origin remote)")
    parser.add_argument("--all", action="store_true",
                        help="also check closed issues")
    parser.add_argument("--input", type=Path,
                        help='saved {"issues": [...], "milestones": [...]} JSON')
    args = parser.parse_args(argv)
    try:
        if args.input:
            data = json.loads(args.input.read_text(encoding="utf-8"))
            issues, milestones = data["issues"], data["milestones"]
        else:
            repo = args.repo or _origin_repo()
            if not repo:
                print("no --repo given and no GitHub origin remote", file=sys.stderr)
                return 2
            issues = _gh(f"repos/{repo}/issues?state=all&per_page=100")
            milestones = _gh(f"repos/{repo}/milestones?state=all&per_page=100")
    except (OSError, RuntimeError, ValueError, KeyError, TypeError) as error:
        print(f"cannot read the issues: {error}", file=sys.stderr)
        return 2
    problems, checked = check(issues, milestones, include_closed=args.all)
    for problem in problems:
        print(problem, file=sys.stderr)
    if problems:
        return 1
    print(f"issues: OK ({checked} checked)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
