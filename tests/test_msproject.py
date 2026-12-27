"""Kiểm tra giả lập (unittest) cho C:\\HP-MCP-MSProject\\server.py + project_com.py.

Thay server.connect bằng lớp giả có get/call/put/has/items (ném AttributeError nếu tên chưa khai báo).
Chạy trong thư mục đã giải nén: python -m unittest discover -s tests
"""
import importlib.util
import sys
import tempfile
import unittest
from datetime import datetime
from pathlib import Path

_PARENT = Path(__file__).resolve().parent.parent
_SRC = _PARENT if (_PARENT / "server.py").is_file() else Path(r"C:\HP-MCP-MSProject")
if str(_SRC) not in sys.path:
    sys.path.insert(0, str(_SRC))

import project_com  # noqa: E402

_spec = importlib.util.spec_from_file_location("hp_msproject_server", _SRC / "server.py")
server = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(server)


class FakeCom:
    """Lớp giả giống project_com.Com: gọi/đọc/ghi tên không khai báo sẽ ném AttributeError."""

    _props = ()
    _methods = ()
    _writable = ()

    def get(self, name, *args):
        if name not in self._props:
            raise AttributeError(f"{type(self).__name__}.get không có '{name}'")
        attr = getattr(self, f"_get_{name}", None)
        if attr is not None:
            return attr(*args)
        return getattr(self, name)

    def call(self, name, *args):
        if name not in self._methods:
            raise AttributeError(f"{type(self).__name__}.call không có '{name}'")
        return getattr(self, f"_call_{name}")(*args)

    def put(self, name, value, *index):
        if name not in self._writable:
            raise AttributeError(f"{type(self).__name__}.put không có '{name}'")
        attr = getattr(self, f"_put_{name}", None)
        if attr is not None:
            attr(value, *index)
        else:
            setattr(self, name, value)

    def has(self, name):
        return name in self._props or name in self._methods or name in self._writable

    def items(self):
        # MS Project đánh số 1..Count
        for i in range(1, self.get("Count") + 1):
            yield self.get("Item", i)


class FakeCollection(FakeCom):
    _props = ("Count", "Item")
    _methods = ("Item",)

    def __init__(self, data=None):
        self._data = list(data or [])

    def _get_Count(self):
        return len(self._data)

    def _get_Item(self, i):
        return self._data[i - 1]

    def _call_Item(self, i):
        return self._data[i - 1]


class FakeDependency(FakeCom):
    _props = ("From", "Type", "Lag")

    def __init__(self, source, link_type, lag_min):
        self.From = source
        self.Type = link_type
        self.Lag = lag_min


class FakeAssignments(FakeCollection):
    _methods = ("Add",)

    def __init__(self, task, project):
        super().__init__()
        self.task = task
        self.project = project

    def _call_Add(self, task_id, res_id, units):
        res = next(r for r in self.project.Resources._data if r is not None and r.ID == res_id)
        names = [x for x in (self.task.ResourceNames.split(",") if self.task.ResourceNames else []) if x]
        names.append(res.Name)
        self.task.ResourceNames = ",".join(names)
        self._data.append((task_id, res_id, units))
        return self._data[-1]


class FakeTask(FakeCom):
    _props = (
        "UniqueID", "ID", "OutlineNumber", "Name", "OutlineLevel", "Summary", "Duration",
        "Start", "Finish", "BaselineStart", "BaselineFinish", "Critical", "PercentComplete",
        "TaskDependencies", "ResourceNames", "Manual", "ConstraintType", "TotalSlack", "Assignments",
    )
    _writable = ("Name", "Manual", "OutlineLevel", "Duration", "PercentComplete")
    _methods = ("LinkPredecessors", "Delete")

    def __init__(
        self, project, uid, name, *, level=1, duration=480, summary=False,
        start=datetime(2026, 1, 5), finish=datetime(2026, 1, 6),
        baseline_start="NA", baseline_finish="NA", critical=False, percent=0,
        manual=False, constraint_type=0, total_slack=0,
    ):
        self.project = project
        self.UniqueID = uid
        self.ID = uid
        self.OutlineNumber = str(uid)
        self.Name = name
        self.OutlineLevel = level
        self.Summary = summary
        self._duration = duration
        self.Start = start
        self.Finish = finish
        self.BaselineStart = baseline_start
        self.BaselineFinish = baseline_finish
        self.Critical = critical
        self.PercentComplete = percent
        self.Manual = manual
        self.ConstraintType = constraint_type
        self.TotalSlack = total_slack
        self.ResourceNames = ""
        self.TaskDependencies = FakeCollection()
        self.Assignments = FakeAssignments(self, project)

    def _get_Duration(self):
        return self._duration

    def _put_Duration(self, minutes):
        if not self.project.ignore_duration_put:
            self._duration = int(minutes)

    def _call_LinkPredecessors(self, source, link_type, lag_min):
        if self.project.drop_links:
            return
        self.TaskDependencies._data.append(FakeDependency(source, link_type, lag_min))

    def _call_Delete(self):
        self.project.Tasks._data = [t for t in self.project.Tasks._data if t is not self]


class FakeTasksCollection(FakeCollection):
    _methods = ("Add",)

    def __init__(self, project, data=None):
        super().__init__(data)
        self.project = project
        self.add_calls = 0

    def _call_Add(self, name):
        self.add_calls += 1
        self.project.next_uid += 1
        t = FakeTask(self.project, self.project.next_uid, name, duration=self.project.HoursPerDay * 60)
        self._data.append(t)
        return t


class FakeResource(FakeCom):
    _props = ("ID", "Name", "Type", "MaxUnits", "Overallocated")
    _writable = ("Type", "MaxUnits")

    def __init__(self, rid, name, rtype=0, max_units=1.0, overallocated=False):
        self.ID = rid
        self.Name = name
        self.Type = rtype
        self.MaxUnits = max_units
        self.Overallocated = overallocated


class FakeResourcesCollection(FakeCollection):
    _methods = ("Add",)

    def _call_Add(self, name):
        r = FakeResource(len(self._data) + 1, name)
        self._data.append(r)
        return r


class FakeWeekDay(FakeCom):
    _props = ("Working",)
    _writable = ("Working",)

    def __init__(self, working):
        self.Working = working


class FakeExceptions(FakeCollection):
    _methods = ("Add",)

    def _call_Add(self, exc_type, start, finish, occurrences, name):
        self._data.append((exc_type, start, finish, occurrences, name))


class FakeCalendar(FakeCom):
    _props = ("Name", "WeekDays", "Exceptions")

    def __init__(self):
        self.Name = "Standard"
        # 1=Sun .. 7=Sat
        self.WeekDays = FakeCollection([FakeWeekDay(i not in (1, 7)) for i in range(1, 8)])
        self.Exceptions = FakeExceptions()


class FakeProject(FakeCom):
    _props = (
        "Name", "Path", "ProjectStart", "ProjectFinish", "HoursPerDay",
        "Calendar", "Tasks", "Resources", "BaselineSavedDate",
    )
    _writable = ("ProjectStart", "NewTasksCreatedAsManual")

    def __init__(self, hours_per_day=8, baseline_date="NA"):
        self.Name = "duan.mpp"
        self.Path = r"C:\Temp"
        self.ProjectStart = datetime(2026, 1, 5)
        self.ProjectFinish = datetime(2026, 1, 20)
        self.HoursPerDay = hours_per_day
        self.NewTasksCreatedAsManual = False
        self.BaselineSavedDate = baseline_date
        self.Calendar = FakeCalendar()
        self.Tasks = FakeTasksCollection(self)
        self.Resources = FakeResourcesCollection()
        self.next_uid = 0
        self.ignore_duration_put = False
        self.drop_links = False

    def _get_BaselineSavedDate(self, index=0):
        return self.BaselineSavedDate


class FakeMspApp(FakeCom):
    _props = ("Version", "Projects", "ActiveProject")
    _methods = (
        "Alerts", "OpenUndoTransaction", "CloseUndoTransaction", "Undo",
        "CalculateProject", "BaselineSave", "FileSaveAs", "DocumentExport",
    )

    def __init__(self, project):
        self.Version = "16.0"
        self.ActiveProject = project
        self.Projects = FakeCollection([project])
        self.call_log = []
        self._undo_snapshot = None

    def _call_Alerts(self, enabled):
        self.call_log.append(("Alerts", enabled))

    def _call_OpenUndoTransaction(self, label):
        self.call_log.append(("OpenUndoTransaction", label))
        self._undo_snapshot = list(self.ActiveProject.Tasks._data)

    def _call_CloseUndoTransaction(self):
        self.call_log.append(("CloseUndoTransaction",))

    def _call_Undo(self, steps):
        self.call_log.append(("Undo", steps))
        if self._undo_snapshot is not None:
            self.ActiveProject.Tasks._data = list(self._undo_snapshot)
            self._undo_snapshot = None

    def _call_CalculateProject(self):
        self.call_log.append(("CalculateProject",))

    def _call_BaselineSave(self, entire):
        self.call_log.append(("BaselineSave", entire))
        self.ActiveProject.BaselineSavedDate = datetime(2026, 1, 5)

    def _call_FileSaveAs(self, path):
        self.call_log.append(("FileSaveAs", path))
        Path(path).write_bytes(b"FAKE-MPP")

    def _call_DocumentExport(self, path, file_type):
        self.call_log.append(("DocumentExport", path, file_type))
        Path(path).write_bytes(b"%PDF-FAKE")


class TestMsProjectMcp(unittest.TestCase):
    def setUp(self):
        self.orig_connect = server.connect
        self.project = FakeProject(hours_per_day=8)
        self.app = FakeMspApp(self.project)
        server.connect = lambda: self.app

    def tearDown(self):
        server.connect = self.orig_connect

    def test_01_days_minutes_hours_per_day_8(self):
        # 8 giờ/ngày = 480 phút/ngày; 2.5 ngày = 1200 phút; mốc 0 ngày = 0 phút
        res = server.msp_add_tasks([
            {"key": "a", "name": "Đào đất", "level": 1, "days": 2.5},
            {"key": "b", "name": "Nghiệm thu", "level": 1, "days": 0},
        ])
        self.assertEqual(res["added"], 2)
        self.assertEqual(self.project.Tasks._data[0].get("Duration"), 1200)
        self.assertEqual(self.project.Tasks._data[1].get("Duration"), 0)
        listed = server.msp_list_tasks()
        self.assertEqual(listed["rows"][0]["days"], 2.5)
        self.assertEqual(listed["rows"][1]["days"], 0.0)

    def test_02_days_minutes_hours_per_day_10(self):
        # 10 giờ/ngày = 600 phút/ngày; 3.25 ngày = 1950 phút; sửa thành 1.5 ngày = 900 phút
        self.project.HoursPerDay = 10
        server.msp_add_tasks([{"key": "a", "name": "Lắp dựng", "level": 1, "days": 3.25}])
        t = self.project.Tasks._data[0]
        self.assertEqual(t.get("Duration"), 1950)

        upd = server.msp_update_task(t.get("UniqueID"), days=1.5)
        self.assertEqual(t.get("Duration"), 900)
        self.assertEqual(upd["before"]["days"], 3.25)
        self.assertEqual(upd["after"]["days"], 1.5)

    def test_03_blank_rows_none_ignored(self):
        t1 = FakeTask(self.project, 1, "Việc 1", duration=480)
        t2 = FakeTask(self.project, 2, "Việc 2", duration=960)
        self.project.Tasks._data = [t1, None, t2, None, None]

        info = server.msp_project_info()
        self.assertEqual(info["tasks"], 2)
        listed = server.msp_list_tasks()
        self.assertEqual(listed["count"], 2)
        self.assertEqual([r["name"] for r in listed["rows"]], ["Việc 1", "Việc 2"])

    def test_04_level_jump_blocked_before_any_write(self):
        bad_batches = [
            [{"name": "Sai cấp đầu", "level": 2, "days": 1}],
            [{"name": "Gốc", "level": 1}, {"name": "Nhảy cấp", "level": 3, "days": 2}],
            [{"name": "Cấp 0", "level": 0, "days": 1}],
        ]
        for batch in bad_batches:
            with self.assertRaises(ValueError):
                server.msp_add_tasks(batch)
        self.assertEqual(self.project.Tasks.add_calls, 0)
        self.assertEqual(self.app.call_log, [])

    def test_05_summary_days_and_invalid_leaf_blocked_before_write(self):
        bad_batches = [
            [{"name": "Tổng", "level": 1, "days": 5}, {"name": "Con", "level": 2, "days": 2}],
            [{"name": "Thiếu ngày", "level": 1}],
            [{"name": "Âm", "level": 1, "days": -1}],
            [{"key": "x", "name": "A", "level": 1, "days": 1}, {"key": "x", "name": "B", "level": 1, "days": 1}],
        ]
        for batch in bad_batches:
            with self.assertRaises(ValueError):
                server.msp_add_tasks(batch)
        self.assertEqual(self.project.Tasks.add_calls, 0)
        self.assertEqual(self.app.call_log, [])

    def test_06_error_midway_calls_undo_once(self):
        # Lỗi type liên kết không hợp lệ xảy ra SAU khi đã thêm công việc -> Undo đúng 1 lần
        with self.assertRaises(ValueError):
            server.msp_add_tasks([
                {"key": "a", "name": "Việc A", "level": 1, "days": 2},
                {"key": "b", "name": "Việc B", "level": 1, "days": 3, "after": [{"key": "a", "type": "XX"}]},
            ])
        undos = [c for c in self.app.call_log if c[0] == "Undo"]
        self.assertEqual(undos, [("Undo", 1)])
        self.assertEqual(self.app.call_log[0], ("Alerts", False))
        self.assertEqual(self.app.call_log[-1], ("Alerts", True))
        self.assertEqual(self.project.Tasks._data, [])

        # Project bỏ qua Duration -> kiểm tra sau khi ghi báo lỗi -> Undo đúng 1 lần
        self.app.call_log.clear()
        self.project.ignore_duration_put = True
        with self.assertRaises(project_com.ProjectError):
            server.msp_add_tasks([{"key": "a", "name": "Việc A", "level": 1, "days": 3}])
        self.assertEqual([c for c in self.app.call_log if c[0] == "Undo"], [("Undo", 1)])
        self.assertEqual(self.project.Tasks._data, [])

    def test_07_links_fs_and_ss_with_lag(self):
        # 8 giờ/ngày (480 phút/ngày):
        # FS +1.5 ngày = 720 phút; SS +0.5 ngày = 240 phút; FS -1.0 ngày = -480 phút
        res = server.msp_add_tasks([
            {"key": "a", "name": "A", "level": 1, "days": 2},
            {"key": "b", "name": "B", "level": 1, "days": 3, "after": [{"key": "a", "type": "FS", "lag_days": 1.5}]},
            {"key": "c", "name": "C", "level": 1, "days": 2, "after": [{"key": "b", "type": "SS", "lag_days": 0.5}]},
            {"key": "d", "name": "D", "level": 1, "days": 1, "after": [{"key": "c", "type": "FS", "lag_days": -1.0}]},
        ])
        tb, tc, td = self.project.Tasks._data[1], self.project.Tasks._data[2], self.project.Tasks._data[3]
        self.assertEqual((tb.TaskDependencies._data[0].Type, tb.TaskDependencies._data[0].Lag), (1, 720))
        self.assertEqual((tc.TaskDependencies._data[0].Type, tc.TaskDependencies._data[0].Lag), (3, 240))
        self.assertEqual((td.TaskDependencies._data[0].Type, td.TaskDependencies._data[0].Lag), (1, -480))
        self.assertEqual(res["rows"][1]["predecessors"], [{"uid": 1, "type": "FS", "lag_days": 1.5}])
        self.assertEqual(res["rows"][2]["predecessors"], [{"uid": 2, "type": "SS", "lag_days": 0.5}])
        self.assertEqual(res["rows"][3]["predecessors"], [{"uid": 3, "type": "FS", "lag_days": -1.0}])

    def test_08_compare_baseline_late_early_and_new(self):
        # Chưa có baseline -> lỗi
        with self.assertRaises(project_com.ProjectError):
            server.msp_compare_baseline()

        self.project.BaselineSavedDate = datetime(2026, 1, 5)
        t_late = FakeTask(
            self.project, 1, "Trễ",
            start=datetime(2026, 1, 7), finish=datetime(2026, 1, 12),
            baseline_start=datetime(2026, 1, 5), baseline_finish=datetime(2026, 1, 8),
        )
        t_early = FakeTask(
            self.project, 2, "Sớm",
            start=datetime(2026, 1, 4), finish=datetime(2026, 1, 7),
            baseline_start=datetime(2026, 1, 5), baseline_finish=datetime(2026, 1, 10),
        )
        t_same = FakeTask(
            self.project, 3, "Đúng hạn",
            start=datetime(2026, 1, 5), finish=datetime(2026, 1, 8),
            baseline_start=datetime(2026, 1, 5), baseline_finish=datetime(2026, 1, 8),
        )
        t_new = FakeTask(self.project, 4, "Mới thêm")
        self.project.Tasks._data = [t_late, None, t_early, t_same, t_new]

        cmp = server.msp_compare_baseline()
        self.assertEqual(cmp["changed"], 2)
        self.assertEqual(cmp["not_in_baseline"], ["Mới thêm"])
        self.assertEqual((cmp["rows"][0]["start_late"], cmp["rows"][0]["finish_late"]), (2, 4))
        self.assertEqual((cmp["rows"][1]["start_late"], cmp["rows"][1]["finish_late"]), (-1, -3))

    def test_09_msp_check_detects_all_flags(self):
        t_sum = FakeTask(self.project, 1, "Hạng mục", summary=True)
        t_a = FakeTask(self.project, 2, "Móng")
        t_b = FakeTask(self.project, 3, "Cột", manual=True, constraint_type=4, total_slack=-960)  # -960/480 = -2 ngày
        t_c = FakeTask(self.project, 4, "Bình thường")
        t_d = FakeTask(self.project, 5, "Sau bình thường")
        # Summary nối việc đi trước -> linked_summary
        t_sum.TaskDependencies._data.append(FakeDependency(t_a, 1, 0))
        t_b.TaskDependencies._data.append(FakeDependency(t_a, 1, 0))
        t_d.TaskDependencies._data.append(FakeDependency(t_c, 1, 0))
        self.project.Tasks._data = [t_sum, None, t_a, t_b, t_c, t_d]
        self.project.Resources._data = [
            FakeResource(1, "Thợ sắt", rtype=0, max_units=2, overallocated=True),
            FakeResource(2, "Xi măng", rtype=1, overallocated=False),
        ]

        chk = server.msp_check()
        self.assertEqual(chk["tasks"], 5)
        self.assertEqual([x["name"] for x in chk["linked_summary"]], ["Hạng mục"])
        self.assertEqual([x["name"] for x in chk["no_predecessor"]], ["Móng", "Bình thường"])
        self.assertEqual([x["name"] for x in chk["no_successor"]], ["Cột", "Sau bình thường"])
        self.assertEqual([x["name"] for x in chk["manual"]], ["Cột"])
        self.assertEqual(chk["hard_constraint"][0]["constraint"], "không bắt đầu trước ngày")
        self.assertEqual(chk["negative_slack"][0]["days"], -2.0)
        self.assertEqual(chk["overallocated"], ["Thợ sắt"])

    def test_10_delete_task_requires_confirmed(self):
        t_sum = FakeTask(self.project, 1, "Phần thô", summary=True)
        t_leaf = FakeTask(self.project, 2, "Xây tường")
        self.project.Tasks._data = [t_sum, t_leaf]

        with self.assertRaises(project_com.ProjectError) as ctx:
            server.msp_delete_task(1, confirmed=False)
        self.assertIn("TẤT CẢ việc con", str(ctx.exception))
        self.assertEqual(len(self.project.Tasks._data), 2)

        server.msp_delete_task(2, confirmed=True)
        self.assertEqual([t.UniqueID for t in self.project.Tasks._data], [1])

    def test_11_save_baseline_requires_confirmed_when_existing(self):
        # Chưa có baseline -> cho phép lưu dù confirmed=False
        self.assertEqual(server.msp_save_baseline(confirmed=False), "Đã lưu baseline")
        self.assertEqual([c for c in self.app.call_log if c[0] == "BaselineSave"], [("BaselineSave", True)])

        # Đã có baseline -> chặn nếu confirmed=False
        self.app.call_log.clear()
        with self.assertRaises(project_com.ProjectError):
            server.msp_save_baseline(confirmed=False)
        self.assertEqual(self.app.call_log, [])

        # Xác nhận -> cho phép ghi đè baseline
        self.assertEqual(server.msp_save_baseline(confirmed=True), "Đã lưu baseline")
        self.assertEqual(self.app.call_log, [("BaselineSave", True)])

    def test_12_save_new_and_export_pdf_no_overwrite(self):
        with tempfile.TemporaryDirectory() as d:
            old_mpp = Path(d) / "old.mpp"
            old_mpp.write_bytes(b"OLD")
            with self.assertRaises(project_com.ProjectError):
                server.msp_save_new(str(old_mpp))
            with self.assertRaises(ValueError):
                server.msp_save_new("rel.mpp")

            new_mpp = Path(d) / "new.mpp"
            res_mpp = server.msp_save_new(str(new_mpp))
            self.assertTrue(new_mpp.is_file())
            self.assertEqual(res_mpp["bytes"], len(b"FAKE-MPP"))

            new_pdf = Path(d) / "gantt.pdf"
            res_pdf = server.msp_export_pdf(str(new_pdf))
            self.assertTrue(new_pdf.is_file())
            self.assertEqual(res_pdf["bytes"], len(b"%PDF-FAKE"))

    def test_13_assign_resource_and_type_check(self):
        t = FakeTask(self.project, 1, "Đổ BT", duration=960)
        t_sum = FakeTask(self.project, 2, "Tổng", summary=True)
        self.project.Tasks._data = [t, t_sum]

        out = server.msp_assign_resource(1, "Tổ BT", units=3, kind="work")
        self.assertEqual(out["resources"], "Tổ BT")
        self.assertEqual(out["days_before"], 2.0)
        self.assertEqual(self.project.Resources._data[0].MaxUnits, 3)

        with self.assertRaises(project_com.ProjectError):
            server.msp_assign_resource(1, "Tổ BT", units=1, kind="material")
        with self.assertRaises(project_com.ProjectError):
            server.msp_assign_resource(2, "Tổ BT", units=1, kind="work")

    def test_14_set_workdays_and_add_holiday(self):
        work = ["monday", "tuesday", "wednesday", "thursday", "friday", "saturday"]
        res = server.msp_set_workdays(work)
        self.assertEqual(set(res["working"]), set(work))

        hol = server.msp_add_holiday("Nghỉ Tết", "2026-02-16", "2026-02-20")
        self.assertEqual(hol["holiday"], "Nghỉ Tết")
        self.assertEqual(self.project.Calendar.Exceptions._data[0][3], project_com.MISSING)
        with self.assertRaises(ValueError):
            server.msp_add_holiday("Sai", "2026-02-20", "2026-02-16")

    def test_15_run_python_confirmed_and_link_drop_undo(self):
        with self.assertRaises(project_com.ProjectError):
            server.msp_run_python("print(1)")
        out = server.msp_run_python("print(project.get('HoursPerDay'))", confirmed=True)
        self.assertEqual(out.strip(), "8")

        # Project không nhận liên kết -> ném ProjectError và Undo(1)
        self.project.drop_links = True
        self.app.call_log.clear()
        with self.assertRaises(project_com.ProjectError):
            server.msp_add_tasks([
                {"key": "a", "name": "A", "level": 1, "days": 1},
                {"key": "b", "name": "B", "level": 1, "days": 1, "after": [{"key": "a"}]},
            ])
        self.assertEqual([c for c in self.app.call_log if c[0] == "Undo"], [("Undo", 1)])

    def test_16_fake_com_strict_and_project_com_helpers(self):
        with self.assertRaises(AttributeError):
            self.project.get("KhongCo")
        with self.assertRaises(AttributeError):
            self.app.call("HamLa")
        with self.assertRaises(AttributeError):
            self.project.put("ThuocTinhLa", 1)

        with self.assertRaises(ValueError):
            server._date("25/12/2026")

        class DummyErr:
            hresult = project_com.E_BUSY[0]
            excepinfo = None
            strerror = ""

        self.assertIn("bận", project_com._explain(DummyErr(), "CalculateProject"))


if __name__ == "__main__":
    unittest.main()
