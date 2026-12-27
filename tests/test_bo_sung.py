"""Bài kiểm tra bổ sung bằng đối tượng giả: các công cụ còn lại và các lỗi đã từng gặp."""
import sys
import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import server  # noqa: E402


class Fake:
    """Đối tượng giả: chỉ có đúng các mục được khai báo, gọi mục khác là báo lỗi. Ghi lại mọi lần put, call."""

    def __init__(self, **members):
        self.m, self.log = members, []

    def _use(self, name, args):
        v = self.m[name]
        return v(*args) if callable(v) else v

    def get(self, name, *args):
        return self._use(name, args)

    def call(self, name, *args):
        self.log.append((name, *args))
        return self._use(name, args)

    def put(self, name, value):
        if name not in self.m:
            raise KeyError(name)
        self.log.append(("put", name, value))
        self.m[name] = value

    def has(self, name):
        return name in self.m

    def item(self, i):
        return self.m["_items"][i]

    def items(self):
        return iter(self.m["_items"])


def col(*items, **more):
    return Fake(_items=list(items), Count=len(items), **more)


from project_com import ProjectError  # noqa: E402


def task(uid, name, links=(), **more):
    base = dict(UniqueID=uid, ID=uid, OutlineNumber=str(uid), Name=name, OutlineLevel=1, Summary=False, Duration=480, Start=datetime(2026, 3, 2),
                Finish=datetime(2026, 3, 2), Critical=True, PercentComplete=0, ResourceNames="", Manual=False, ConstraintType=0, TotalSlack=0,
                BaselineStart=datetime(2026, 3, 2), BaselineFinish=datetime(2026, 3, 2), TaskDependencies=col(*links))
    t = Fake(**{**base, **more})
    t.m["LinkPredecessors"] = lambda src, kind, lag: t.m["TaskDependencies"].m["_items"].append(Fake(From=src, Type=kind, Lag=lag))
    return t


class T(unittest.TestCase):
    def setUp(self):
        self.a, self.b = task(1, "Móng"), task(2, "Cột")
        self.project = Fake(Name="P", Path="", ProjectStart=datetime(2026, 3, 2), ProjectFinish=datetime(2026, 3, 12), HoursPerDay=8,
                            Tasks=col(self.a, None, self.b), Resources=col(), NewTasksCreatedAsManual=True, BaselineSavedDate=lambda i: "NA",
                            Calendar=Fake(Name="Standard"))
        self.app = Fake(Version="16.0", Projects=col(self.project), ActiveProject=self.project, Alerts=None, OpenUndoTransaction=None,
                        CloseUndoTransaction=None, Undo=None, CalculateProject=None, FileNew=True, FileOpenEx=True)
        p = mock.patch.object(server, "connect", lambda: self.app)
        p.start()
        self.addCleanup(p.stop)

    def test_ping_no_file(self):
        self.assertEqual(server.msp_ping()["active"], "P")
        self.app.m["Projects"] = col()
        self.assertIsNone(server.msp_ping()["active"])
        with self.assertRaisesRegex(ProjectError, "chưa mở file"):
            server.msp_list_tasks()

    def test_new_and_open(self):
        self.assertEqual(server.msp_new_project("2026-04-01")["start"], "2026-04-01")
        self.assertIs(self.project.m["NewTasksCreatedAsManual"], False)
        with self.assertRaises(ValueError):
            server.msp_new_project("01/04/2026")
        with self.assertRaises(ProjectError):
            server.msp_open("C:/khong co.mpp")
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "a.mpp"
            p.write_bytes(b"x")
            server.msp_open(str(p), read_only=True)
            self.assertEqual(self.app.log[-1], ("FileOpenEx", str(p), True))

    def test_link_tasks(self):
        row = server.msp_link_tasks(2, 1, "SS", 2)
        self.assertEqual(row["predecessors"], [{"uid": 1, "type": "SS", "lag_days": 2}])
        with self.assertRaises(ValueError):
            server.msp_link_tasks(2, 2)
        self.assertEqual(self.app.log.count(("Undo", 1)), 1)  # chỉ lần lỗi mới hoàn tác
        self.assertEqual(self.app.log[-1], ("Alerts", True))

    def test_resources(self):
        self.project.m["Resources"] = col(Fake(ID=1, Name="Thợ nề", Type=0, MaxUnits=5, Overallocated=True), None, Fake(ID=2, Name="Xi măng", Type=1))
        self.assertEqual(server.msp_list_resources(), [
            {"id": 1, "name": "Thợ nề", "kind": "work", "max_units": 5, "overallocated": True}, {"id": 2, "name": "Xi măng", "kind": "material"}])

    def test_check_summary_as_predecessor(self):
        self.a.m["Summary"] = True
        self.b.m["TaskDependencies"].m["_items"].append(Fake(From=self.a, Type=1, Lag=0))
        self.assertEqual(server.msp_check()["linked_summary"], [{"uid": 1, "name": "Móng"}])

    def test_compare_baseline_half_empty(self):
        self.project.m["BaselineSavedDate"] = lambda i: datetime(2026, 3, 1)
        self.a.m["BaselineFinish"] = "NA"
        self.b.m["Finish"] = datetime(2026, 3, 5)
        out = server.msp_compare_baseline()
        self.assertEqual(out["not_in_baseline"], ["Móng"])
        self.assertEqual((out["rows"][0]["start_late"], out["rows"][0]["finish_late"]), (0, 3))


if __name__ == "__main__":
    unittest.main()
