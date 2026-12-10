"""Tests for tools/check_issues.py.

Run: python -m unittest discover -s tests
"""
import contextlib
import copy
import importlib.util
import io
import json
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
RECORDED = ROOT / "tests" / "fixtures" / "issues" / "recorded.json"

spec = importlib.util.spec_from_file_location("check_issues",
                                              ROOT / "tools" / "check_issues.py")
ci = importlib.util.module_from_spec(spec)
spec.loader.exec_module(ci)

MILESTONE = {"number": 2, "title": "v1.1.0 - Measured rules",
             "due_on": "2027-01-31T00:00:00Z", "state": "open"}


def body(start="2026-12-05", target="2026-12-12", due="2027-01-31",
         title="v1.1.0 - Measured rules", zone=True, dependencies="None."):
    lines = ["## 🎯 Objective", "Do it.", "", "## 🔗 Dependencies", dependencies, "",
             "## 📅 Schedule — aligned 2026-12-05", ""]
    if start:
        lines.append(f"- Start date: {start}")
    if target:
        lines.append(f"- Target date: {target}")
    if due:
        lines.append(f"- Milestone due date: {due} ({title})")
    if zone:
        lines.append("- Time zone: Europe/Rome")
    return "\n".join(lines) + "\n"


def issue(number=10, state="open", labels=("P3",), assignee=True,
          milestone=True, text=None, title="Do it"):
    return {"number": number, "title": title, "state": state,
            "labels": [{"name": name} for name in labels],
            "assignees": [{"login": "maintainer"}] if assignee else [],
            "milestone": dict(MILESTONE) if milestone else None,
            "body": body() if text is None else text}


def run(*issues, include_closed=False):
    return ci.check(list(issues), [MILESTONE], include_closed=include_closed)[0]


class RecordedResponses(unittest.TestCase):
    """The recorded API responses of this repository pass as they are."""

    def setUp(self):
        self.data = json.loads(RECORDED.read_text(encoding="utf-8"))

    def test_recorded_open_issues_pass(self):
        problems, checked = ci.check(self.data["issues"], self.data["milestones"])
        self.assertEqual(problems, [])
        self.assertGreater(checked, 0)

    def test_recorded_issues_pass_with_closed(self):
        problems, _ = ci.check(self.data["issues"], self.data["milestones"],
                               include_closed=True)
        self.assertEqual(problems, [])

    def test_recorded_blocked_issue_loses_its_label_when_dependency_closes(self):
        data = copy.deepcopy(self.data)
        for item in data["issues"]:
            if item["number"] == 53:
                item["state"] = "closed"
        problems, _ = ci.check(data["issues"], data["milestones"])
        self.assertIn("#54: labelled 'blocked', but no issue named in "
                      "'Blocked by' is open", problems)

    def test_pull_requests_are_skipped(self):
        numbers = [i["number"] for i in self.data["issues"] if "pull_request" in i]
        self.assertTrue(numbers)
        pr = copy.deepcopy(next(i for i in self.data["issues"] if "pull_request" in i))
        pr["labels"], pr["assignees"], pr["milestone"] = [], [], None
        self.assertEqual(ci.check([pr], [])[0], [])


class Schedule(unittest.TestCase):

    def test_complete_schedule_passes(self):
        self.assertEqual(run(issue()), [])

    def test_missing_section(self):
        self.assertEqual(run(issue(text="## 🎯 Objective\nDo it.\n")),
                         ["#10: no Schedule section headed 'aligned YYYY-MM-DD'"])

    def test_missing_start_line(self):
        self.assertEqual(run(issue(text=body(start=None))),
                         ["#10: Schedule has no 'start date' line"])

    def test_missing_due_line_or_title(self):
        text = body().replace(" (v1.1.0 - Measured rules)", "")
        self.assertEqual(run(issue(text=text)),
                         ["#10: Schedule has no 'milestone due date' line with the "
                          "milestone title in brackets"])

    def test_missing_time_zone(self):
        self.assertEqual(run(issue(text=body(zone=False))),
                         ["#10: Schedule has no 'Time zone: Europe/Rome' line"])

    def test_start_after_target(self):
        self.assertEqual(run(issue(text=body(start="2026-12-13"))),
                         ["#10: start date 2026-12-13 is after target date 2026-12-12"])

    def test_start_equal_to_target_passes(self):
        self.assertEqual(run(issue(text=body(start="2026-12-12"))), [])

    def test_target_after_due(self):
        self.assertEqual(run(issue(text=body(target="2027-02-01"))),
                         ["#10: target date 2027-02-01 is after milestone due date "
                          "2027-01-31"])

    def test_due_date_differs_from_milestone(self):
        self.assertEqual(run(issue(text=body(due="2027-02-28", target="2027-01-20"))),
                         ["#10: Schedule says milestone due 2027-02-28, the milestone "
                          "is due 2027-01-31"])

    def test_milestone_title_with_brackets(self):
        milestone = dict(MILESTONE, title="v1.1.0 - Measured rules (final)")
        item = issue(text=body(title=milestone["title"]))
        item["milestone"] = dict(milestone)
        self.assertEqual(ci.check([item], [milestone])[0], [])
        other = issue(text=body(title="v1.1.0 - Measured rules (draft)"))
        other["milestone"] = dict(milestone)
        self.assertEqual(ci.check([other], [milestone])[0],
                         ["#10: Schedule names milestone 'v1.1.0 - Measured rules "
                          "(draft)', the issue is in 'v1.1.0 - Measured rules (final)'"])

    def test_windows_line_endings(self):
        self.assertEqual(run(issue(text=body().replace("\n", "\r\n"))), [])

    def test_milestone_title_differs(self):
        self.assertEqual(run(issue(text=body(title="v1.0.0 - First release"))),
                         ["#10: Schedule names milestone 'v1.0.0 - First release', "
                          "the issue is in 'v1.1.0 - Measured rules'"])

    def test_invalid_calendar_date(self):
        self.assertEqual(run(issue(text=body(start="2026-02-30"))),
                         ["#10: 2026-02-30 is not a calendar date"])


class Metadata(unittest.TestCase):

    def test_no_priority(self):
        self.assertEqual(run(issue(labels=("documentation",))),
                         ["#10: expected one priority label, found none"])

    def test_two_priorities(self):
        self.assertEqual(run(issue(labels=("P2", "P3"))),
                         ["#10: expected one priority label, found P2, P3"])

    def test_no_assignee(self):
        self.assertEqual(run(issue(assignee=False)), ["#10: no assignee"])

    def test_no_milestone(self):
        self.assertEqual(run(issue(milestone=False)), ["#10: no milestone"])

    def test_closed_issues_only_with_flag(self):
        closed = issue(state="closed", assignee=False)
        self.assertEqual(run(closed), [])
        self.assertEqual(run(closed, include_closed=True), ["#10: no assignee"])

    def test_traffic_alerts_are_skipped(self):
        alert = issue(title="Traffic alert: 2026-12-07", milestone=False,
                      text="Views went up.")
        self.assertEqual(run(alert), [])


class Blocked(unittest.TestCase):

    def deps(self, number, refs, labels=("P2",), state="open"):
        return issue(number, state=state, labels=labels,
                     text=body(dependencies=f"Blocked by {refs}: remove `blocked` "
                                            "once each is closed."))

    def test_open_dependency_with_label_passes(self):
        self.assertEqual(run(self.deps(2, "#1", ("P2", "blocked")), issue(1)), [])

    def test_open_dependency_without_label(self):
        self.assertEqual(run(self.deps(2, "#1"), issue(1)),
                         ["#2: blocked by open #1, but not labelled 'blocked'"])

    def test_label_with_every_dependency_closed(self):
        self.assertEqual(run(self.deps(2, "#1", ("P2", "blocked")),
                             issue(1, state="closed")),
                         ["#2: labelled 'blocked', but no issue named in "
                          "'Blocked by' is open"])

    def test_label_without_blocked_by_sentence(self):
        self.assertEqual(run(issue(2, labels=("P2", "blocked"))),
                         ["#2: labelled 'blocked', but its Dependencies name no "
                          "'Blocked by #N'"])

    def test_list_with_and(self):
        self.assertEqual(ci.blocked_by(body(dependencies="Blocked by #3, #4 and #5.")),
                         [3, 4, 5])

    def test_blocked_by_outside_dependencies_is_ignored(self):
        text = "## 🔍 Finding\nBlocked by #7 once.\n" + body()
        self.assertEqual(ci.blocked_by(text), [])

    def test_unknown_dependency(self):
        self.assertEqual(run(self.deps(2, "#99", ("P2", "blocked"))),
                         ["#2: 'Blocked by' names #99, which is not an issue",
                          "#2: labelled 'blocked', but no issue named in "
                          "'Blocked by' is open"])

    def test_closed_issue_keeps_blocked_label(self):
        closed = issue(3, state="closed", labels=("P3", "blocked"))
        self.assertEqual(run(closed), [])
        self.assertEqual(run(closed, include_closed=True),
                         ["#3: closed, but still labelled 'blocked'"])

    def test_cycle(self):
        problems = run(self.deps(1, "#2", ("P2", "blocked")),
                       self.deps(2, "#3", ("P2", "blocked")),
                       self.deps(3, "#1", ("P2", "blocked")))
        self.assertEqual(problems, ["blocked cycle: #1 -> #2 -> #3 -> #1"])

    def test_chain_without_cycle_passes(self):
        self.assertEqual(run(self.deps(1, "#2", ("P2", "blocked")),
                             self.deps(2, "#3", ("P2", "blocked")), issue(3)), [])


class TaskTemplate(unittest.TestCase):
    """The issue template carries a Schedule section the check accepts."""

    def setUp(self):
        text = (ROOT / ".github" / "ISSUE_TEMPLATE" / "task.md").read_text(encoding="utf-8")
        self.body = text.split("---", 2)[2]

    def test_unfilled_template_is_reported(self):
        self.assertEqual(run(issue(text=self.body)),
                         ["#10: no Schedule section headed 'aligned YYYY-MM-DD'"])

    def test_filled_template_passes(self):
        text = self.body.replace("(milestone title)", f"({MILESTONE['title']})")
        for date in ("2026-12-05", "2026-12-05", "2026-12-12", "2027-01-31"):
            text = text.replace("YYYY-MM-DD", date, 1)
        self.assertEqual(run(issue(text=text)), [])
        self.assertEqual(ci.blocked_by(text), [])


class Command(unittest.TestCase):

    def test_pages_are_joined(self):
        self.assertEqual(ci._pages('[{"a": 1}]\n[{"a": 2}]\n'), [{"a": 1}, {"a": 2}])
        with self.assertRaises(ValueError):
            ci._pages('{"message": "Not Found"}')

    def main(self, data):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "data.json"
            path.write_text(data, encoding="utf-8")
            out, err = io.StringIO(), io.StringIO()
            with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
                code = ci.main(["--input", str(path)])
        return code, out.getvalue(), err.getvalue()

    def test_main_ok(self):
        code, out, _ = self.main(json.dumps({"issues": [issue()],
                                             "milestones": [MILESTONE]}))
        self.assertEqual((code, out), (0, "issues: OK (1 checked)\n"))

    def test_main_problems(self):
        code, _, err = self.main(json.dumps({"issues": [issue(assignee=False)],
                                             "milestones": [MILESTONE]}))
        self.assertEqual((code, err), (1, "#10: no assignee\n"))

    def test_main_unreadable(self):
        code, _, err = self.main("{not json")
        self.assertEqual(code, 2)
        self.assertTrue(err.startswith("cannot read the issues:"))


if __name__ == "__main__":
    unittest.main()
