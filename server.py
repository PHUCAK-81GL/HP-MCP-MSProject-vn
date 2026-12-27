"""HP-MCP-MSProject: cầu nối MCP giữa Claude và Microsoft Project đang mở.

Thời lượng tính bằng ngày làm việc (bên trong Project dùng phút). Ngày tháng ghi YYYY-MM-DD.
Công việc được gọi bằng uid (UniqueID): số này không đổi khi chèn thêm dòng, khác với số thứ tự ID.
"""
import contextlib
import io
from datetime import datetime
from pathlib import Path

from mcp.server.fastmcp import FastMCP

from project_com import MISSING, ProjectError, connect

__version__ = "0.1.0"
mcp = FastMCP("hp-msproject")

LINKS = {"FF": 0, "FS": 1, "SF": 2, "SS": 3}
LINK_NAMES = {v: k for k, v in LINKS.items()}
CONSTRAINTS = {0: "ASAP", 1: "ALAP", 2: "phải bắt đầu đúng ngày", 3: "phải xong đúng ngày", 4: "không bắt đầu trước ngày",
               5: "không bắt đầu sau ngày", 6: "không xong trước ngày", 7: "không xong sau ngày"}
RESOURCES = {"work": 0, "material": 1, "cost": 2}
RESOURCE_NAMES = {v: k for k, v in RESOURCES.items()}
WEEKDAYS = {"sunday": 1, "monday": 2, "tuesday": 3, "wednesday": 4, "thursday": 5, "friday": 6, "saturday": 7}
DAILY = 1


# ---------- Hàm dùng chung ----------

def _project():
    app = connect()
    if not app.get("Projects").get("Count"):
        raise ProjectError("Microsoft Project chưa mở file nào.")
    return app, app.get("ActiveProject")


def _date(text):
    try:
        return datetime.strptime(text, "%Y-%m-%d")
    except (TypeError, ValueError):
        raise ValueError(f"Ngày phải ghi dạng YYYY-MM-DD, không phải: {text!r}") from None


def _shown(value):
    """Ngày của Project -> YYYY-MM-DD; ô trống Project trả chữ 'NA'."""
    return value.strftime("%Y-%m-%d") if hasattr(value, "strftime") else None


def _day_minutes(project):
    return project.get("HoursPerDay") * 60


def _tasks(project):
    """Dòng trống trong bảng công việc được Project trả về là None, bỏ qua."""
    return [t for t in project.get("Tasks").items() if t is not None]


def _task(tasks, uid):
    if uid not in tasks:
        raise ProjectError(f"Không có công việc uid={uid}. Gọi msp_list_tasks để xem uid.")
    return tasks[uid]


def _by_uid(project):
    return {t.get("UniqueID"): t for t in _tasks(project)}


def _links(task, day):
    """Các việc đi trước của một công việc."""
    uid, out = task.get("UniqueID"), []
    for d in task.get("TaskDependencies").items():
        source = d.get("From")
        if source.get("UniqueID") != uid:
            out.append({"uid": source.get("UniqueID"), "type": LINK_NAMES.get(d.get("Type")), "lag_days": round(d.get("Lag") / day, 3)})
    return out


def _row(task, day):
    return {"uid": task.get("UniqueID"), "id": task.get("ID"), "wbs": task.get("OutlineNumber"), "name": task.get("Name"),
            "level": task.get("OutlineLevel"), "summary": task.get("Summary"), "days": round(task.get("Duration") / day, 3),
            "start": _shown(task.get("Start")), "finish": _shown(task.get("Finish")), "critical": task.get("Critical"),
            "percent": task.get("PercentComplete"), "predecessors": _links(task, day), "resources": task.get("ResourceNames") or ""}


@contextlib.contextmanager
def _edit(app, name):
    """Gom thay đổi thành MỘT bước Ctrl+Z; lỗi giữa chừng thì hoàn tác. Tắt hộp thoại trong lúc chạy."""
    app.call("Alerts", False)
    app.call("OpenUndoTransaction", f"Claude: {name}")
    try:
        yield
    except BaseException:
        app.call("CloseUndoTransaction")
        with contextlib.suppress(ProjectError):
            app.call("Undo", 1)
        raise
    else:
        app.call("CloseUndoTransaction")
    finally:
        app.call("Alerts", True)


def _link(task, tasks, link, day):
    kind = link.get("type", "FS")
    if kind not in LINKS:
        raise ValueError(f"type phải là một trong: {', '.join(LINKS)}")
    lag = round(link.get("lag_days", 0) * day)
    source = _task(tasks, link["uid"])
    if source.get("UniqueID") == task.get("UniqueID"):
        raise ValueError("Công việc không thể nối với chính nó")
    task.call("LinkPredecessors", source, LINKS[kind], lag)
    want = {"uid": link["uid"], "type": kind, "lag_days": round(lag / day, 3)}
    if want not in _links(task, day):
        raise ProjectError(f"Project không nhận đúng liên kết {want} cho '{task.get('Name')}'")


def _new_file(path, ext):
    p = Path(path)
    if not p.is_absolute() or p.suffix.lower() != ext:
        raise ValueError(f"Cần đường dẫn đầy đủ, đuôi {ext}")
    if p.exists():
        raise ProjectError(f"File đã có, không ghi đè: {p}")
    if not p.parent.is_dir():
        raise ProjectError(f"Chưa có thư mục: {p.parent}")
    return p


def _saved_ok(p):
    if not p.is_file() or p.stat().st_size == 0:
        raise ProjectError(f"Project không tạo được file: {p}")
    return {"path": str(p), "bytes": p.stat().st_size}


# ---------- Kết nối, file ----------

@mcp.tool()
def msp_ping() -> dict:
    """Kiểm tra kết nối: phiên bản Project, các file đang mở, file đang hiện."""
    app = connect()
    names = [p.get("Name") for p in app.get("Projects").items()]
    return {"msproject": app.get("Version"), "mcp": __version__, "projects": names, "active": app.get("ActiveProject").get("Name") if names else None}


@mcp.tool()
def msp_project_info() -> dict:
    """Thông tin dự án: ngày bắt đầu, kết thúc, số việc, số giờ một ngày, đã lưu baseline chưa."""
    _, p = _project()
    tasks = _tasks(p)
    return {"name": p.get("Name"), "path": p.get("Path") or None, "start": _shown(p.get("ProjectStart")), "finish": _shown(p.get("ProjectFinish")),
            "hours_per_day": p.get("HoursPerDay"), "calendar": p.get("Calendar").get("Name"), "tasks": len(tasks),
            "summary_tasks": sum(bool(t.get("Summary")) for t in tasks), "critical_tasks": sum(bool(t.get("Critical")) for t in tasks),
            "resources": p.get("Resources").get("Count"), "baseline_saved": _shown(p.get("BaselineSavedDate", 0))}


@mcp.tool()
def msp_new_project(start: str) -> dict:
    """Tạo file dự án mới (chưa lưu) với ngày khởi công start (YYYY-MM-DD). Công việc mới đặt chế độ tự tính ngày (Auto Scheduled)."""
    day = _date(start)
    app = connect()
    if not app.call("FileNew", False):
        raise ProjectError("Project không tạo được file mới")
    p = app.get("ActiveProject")
    p.put("ProjectStart", day)
    p.put("NewTasksCreatedAsManual", False)
    return {"name": p.get("Name"), "start": _shown(p.get("ProjectStart"))}


@mcp.tool()
def msp_open(path: str, read_only: bool = False) -> dict:
    """Mở file .mpp trong Project đang chạy."""
    p = Path(path)
    if p.suffix.lower() != ".mpp" or not p.is_file():
        raise ProjectError(f"Không thấy file .mpp: {p}")
    app = connect()
    if not app.call("FileOpenEx", str(p), read_only):
        raise ProjectError(f"Project không mở được file: {p}")
    return msp_project_info()


@mcp.tool()
def msp_save_new(path: str) -> dict:
    """Lưu dự án thành file .mpp MỚI (không ghi đè). File đang mở chuyển sang tên mới, file cũ trên đĩa không đổi."""
    p = _new_file(path, ".mpp")
    app, _ = _project()
    app.call("FileSaveAs", str(p))
    return _saved_ok(p)


@mcp.tool()
def msp_export_pdf(path: str) -> dict:
    """Xuất khung nhìn đang hiện (vd Gantt Chart) ra PDF mới, không ghi đè. Khổ giấy theo Page Setup trong Project."""
    p = _new_file(path, ".pdf")
    app, _ = _project()
    app.call("DocumentExport", str(p), 0)
    return _saved_ok(p)


# ---------- Công việc ----------

@mcp.tool()
def msp_list_tasks(critical_only: bool = False, limit: int = 500) -> dict:
    """Bảng tiến độ: uid, WBS, tên, cấp, số ngày, bắt đầu, kết thúc, đường găng, % hoàn thành, việc đi trước, tài nguyên."""
    _, p = _project()
    day = _day_minutes(p)
    tasks = [t for t in _tasks(p) if not critical_only or (t.get("Critical") and not t.get("Summary"))]
    return {"count": len(tasks), "rows": [_row(t, day) for t in tasks[:limit]]}


@mcp.tool()
def msp_add_tasks(tasks: list[dict]) -> dict:
    """Thêm nhiều công việc vào cuối bảng, theo thứ tự.

    tasks: [{"key": "a", "name": "Phần móng", "level": 1},
            {"key": "b", "name": "Đào móng", "level": 2, "days": 3},
            {"key": "c", "name": "Đổ bê tông lót", "level": 2, "days": 1, "after": [{"key": "b", "type": "FS", "lag_days": 0}]}]
    level là cấp thụt dòng (1 là cao nhất); việc có việc con bên dưới tự thành việc tổng, không ghi days. days=0 là mốc.
    after nối bằng key của việc trong lần gọi này, hoặc uid của việc đã có. Số ngày thi công do người dùng cung cấp, không tự đoán.
    """
    if not tasks:
        raise ValueError("Chưa có công việc")
    keys, prev = set(), None
    app, p = _project()
    existing = _by_uid(p)
    for i, t in enumerate(tasks):
        level = t.get("level", 1)
        if not str(t.get("name", "")).strip():
            raise ValueError(f"Công việc thứ {i + 1} chưa có tên")
        if set(t) - {"key", "name", "level", "days", "after"}:
            raise ValueError(f"'{t['name']}' có trường lạ: {sorted(set(t) - {'key', 'name', 'level', 'days', 'after'})}")
        if level < 1 or (prev is None and level != 1) or (prev is not None and level > prev + 1):
            raise ValueError(f"'{t['name']}': level nhảy cấp, chỉ được sâu hơn dòng trên một cấp")
        parent = i + 1 < len(tasks) and tasks[i + 1].get("level", 1) > level
        if parent and "days" in t:
            raise ValueError(f"'{t['name']}' là việc tổng, không ghi days")
        if not parent and not (isinstance(t.get("days"), (int, float)) and t["days"] >= 0):
            raise ValueError(f"'{t['name']}' chưa có số ngày (days). Hãy hỏi người dùng.")
        if t.get("key") in keys and t.get("key") is not None:
            raise ValueError(f"key trùng: {t['key']}")
        keys.add(t.get("key"))
        prev = level
    for t in tasks:
        for link in t.get("after", []):
            if ("key" in link) == ("uid" in link) or ("key" in link and link["key"] not in keys) or ("uid" in link and link["uid"] not in existing):
                raise ValueError(f"'{t['name']}': liên kết sai {link}")
    day, created, by_key = _day_minutes(p), [], {}
    with _edit(app, f"thêm {len(tasks)} công việc"):
        for t in tasks:
            o = p.get("Tasks").call("Add", t["name"])
            o.put("Manual", False)
            o.put("OutlineLevel", t.get("level", 1))
            if "days" in t:
                o.put("Duration", round(t["days"] * day))
            created.append(o)
            if t.get("key") is not None:
                by_key[t["key"]] = o.get("UniqueID")
        known = _by_uid(p)
        for t, o in zip(tasks, created):
            for link in t.get("after", []):
                _link(o, known, {**link, "uid": link.get("uid", by_key.get(link.get("key")))}, day)
        app.call("CalculateProject")
        for t, o in zip(tasks, created):
            if o.get("OutlineLevel") != t.get("level", 1) or ("days" in t and abs(o.get("Duration") - t["days"] * day) > 1):
                raise ProjectError(f"Project không nhận đúng cấp hoặc số ngày của '{t['name']}'")
    return {"added": len(created), "project_finish": _shown(p.get("ProjectFinish")), "rows": [_row(o, day) for o in created]}


@mcp.tool()
def msp_update_task(uid: int, name: str = "", days: float | None = None, percent: int | None = None) -> dict:
    """Sửa một công việc: tên, số ngày, phần trăm hoàn thành. Trả về trước và sau, kèm ngày kết thúc dự án thay đổi thế nào."""
    if days is not None and days < 0 or percent is not None and not 0 <= percent <= 100:
        raise ValueError("days không được âm, percent từ 0 đến 100")
    app, p = _project()
    t, day = _task(_by_uid(p), uid), _day_minutes(p)
    if t.get("Summary") and days is not None:
        raise ProjectError("Đây là việc tổng, số ngày do các việc con quyết định.")
    before, finish = _row(t, day), _shown(p.get("ProjectFinish"))
    with _edit(app, "sửa công việc"):
        if name.strip():
            t.put("Name", name)
        if days is not None:
            t.put("Duration", round(days * day))
        if percent is not None:
            t.put("PercentComplete", percent)
        app.call("CalculateProject")
    return {"before": before, "after": _row(t, day), "project_finish": {"before": finish, "after": _shown(p.get("ProjectFinish"))}}


@mcp.tool()
def msp_link_tasks(uid: int, predecessor_uid: int, type: str = "FS", lag_days: float = 0) -> dict:
    """Nối việc đi trước. type: FS (xong mới làm), SS (cùng bắt đầu), FF (cùng xong), SF. lag_days: chờ (dương) hoặc gối đầu (âm)."""
    app, p = _project()
    tasks, day = _by_uid(p), _day_minutes(p)
    t = _task(tasks, uid)
    with _edit(app, "nối công việc"):
        _link(t, tasks, {"uid": predecessor_uid, "type": type, "lag_days": lag_days}, day)
        app.call("CalculateProject")
    return _row(t, day)


@mcp.tool()
def msp_delete_task(uid: int, confirmed: bool = False) -> str:
    """Xóa một công việc (việc tổng thì xóa cả việc con). CHỈ đặt confirmed=true sau khi người dùng đồng ý."""
    app, p = _project()
    t = _task(_by_uid(p), uid)
    name = t.get("Name")
    if not confirmed:
        extra = " và TẤT CẢ việc con" if t.get("Summary") else ""
        raise ProjectError(f"Sắp xóa '{name}'{extra}. Hỏi người dùng, đồng ý thì gọi lại với confirmed=true.")
    with _edit(app, "xóa công việc"):
        t.call("Delete")
    return f"Đã xóa '{name}'. Bấm Ctrl+Z trong Project nếu muốn lấy lại."


# ---------- Lịch, tài nguyên, baseline ----------

@mcp.tool()
def msp_set_workdays(working: list[str]) -> dict:
    """Đặt các ngày làm việc trong tuần của lịch dự án, ví dụ thêm saturday. Ghi tiếng Anh: monday ... sunday. Làm thay đổi toàn bộ tiến độ."""
    if not working or set(working) - set(WEEKDAYS):
        raise ValueError(f"Chỉ nhận: {', '.join(WEEKDAYS)}")
    app, p = _project()
    finish, days = _shown(p.get("ProjectFinish")), p.get("Calendar").get("WeekDays")
    for name, index in WEEKDAYS.items():
        d = days.call("Item", index)
        if bool(d.get("Working")) != (name in working):
            d.put("Working", name in working)
    app.call("CalculateProject")
    now = [n for n, i in WEEKDAYS.items() if days.call("Item", i).get("Working")]
    if set(now) != set(working):
        raise ProjectError(f"Project chỉ nhận được: {', '.join(now)}")
    return {"working": now, "project_finish": {"before": finish, "after": _shown(p.get("ProjectFinish"))}}


@mcp.tool()
def msp_add_holiday(name: str, start: str, finish: str) -> dict:
    """Thêm kỳ nghỉ vào lịch dự án (vd nghỉ Tết), ngày YYYY-MM-DD, tính cả hai đầu. Ngày nghỉ do người dùng cung cấp."""
    a, b = _date(start), _date(finish)
    if b < a:
        raise ValueError("Ngày cuối phải sau ngày đầu")
    app, p = _project()
    before = _shown(p.get("ProjectFinish"))
    p.get("Calendar").get("Exceptions").call("Add", DAILY, a, b, MISSING, name)
    app.call("CalculateProject")
    return {"holiday": name, "start": start, "finish": finish, "project_finish": {"before": before, "after": _shown(p.get("ProjectFinish"))}}


@mcp.tool()
def msp_list_resources() -> list[dict]:
    """Danh sách tài nguyên: nhân công, vật liệu, chi phí; số lượng tối đa; có bị quá tải không."""
    _, p = _project()
    out = []
    for r in p.get("Resources").items():
        if r is not None:
            kind = r.get("Type")
            out.append({"id": r.get("ID"), "name": r.get("Name"), "kind": RESOURCE_NAMES.get(kind, kind),
                        **({"max_units": r.get("MaxUnits"), "overallocated": bool(r.get("Overallocated"))} if kind == 0 else {})})
    return out


@mcp.tool()
def msp_assign_resource(uid: int, resource: str, units: float = 1, kind: str = "work") -> dict:
    """Gán tài nguyên cho công việc, chưa có thì tạo mới. units: số người/tổ/máy (work) hoặc khối lượng vật liệu (material).

    Với việc tự tính theo công, gán thêm người có thể làm Project đổi số ngày: xem days_before, days_after.
    """
    if kind not in RESOURCES or not units > 0:
        raise ValueError(f"kind phải là {', '.join(RESOURCES)} và units lớn hơn 0")
    app, p = _project()
    t, day = _task(_by_uid(p), uid), _day_minutes(p)
    if t.get("Summary"):
        raise ProjectError("Không nên gán tài nguyên cho việc tổng. Hãy gán cho việc con.")
    before = round(t.get("Duration") / day, 3)
    resources = p.get("Resources")
    r = next((r for r in resources.items() if r is not None and r.get("Name").lower() == resource.lower()), None)
    if r is not None and RESOURCE_NAMES.get(r.get("Type")) != kind:
        raise ProjectError(f"'{resource}' đã có nhưng thuộc loại {RESOURCE_NAMES.get(r.get('Type'))}")
    with _edit(app, "gán tài nguyên"):
        if r is None:
            r = resources.call("Add", resource)
            r.put("Type", RESOURCES[kind])
            if kind == "work" and units > 1:
                r.put("MaxUnits", units)
        t.get("Assignments").call("Add", t.get("ID"), r.get("ID"), units)
        app.call("CalculateProject")
    return {"task": t.get("Name"), "resources": t.get("ResourceNames"), "days_before": before, "days_after": round(t.get("Duration") / day, 3)}


@mcp.tool()
def msp_save_baseline(confirmed: bool = False) -> str:
    """Lưu tiến độ hiện tại làm baseline để so sánh. Đã có baseline thì sẽ bị thay: hỏi người dùng rồi mới đặt confirmed=true."""
    app, p = _project()
    old = _shown(p.get("BaselineSavedDate", 0))
    if old and not confirmed:
        raise ProjectError(f"Đã có baseline lưu ngày {old}, lưu mới sẽ thay thế. Hỏi người dùng rồi gọi lại với confirmed=true.")
    app.call("BaselineSave", True)
    if not _shown(p.get("BaselineSavedDate", 0)):
        raise ProjectError("Project không lưu được baseline")
    return "Đã lưu baseline"


@mcp.tool()
def msp_compare_baseline(limit: int = 300) -> dict:
    """So tiến độ hiện tại với baseline, CHỈ ĐỌC: số ngày lịch trễ (dương) hoặc sớm (âm) của ngày bắt đầu và kết thúc."""
    _, p = _project()
    if not _shown(p.get("BaselineSavedDate", 0)):
        raise ProjectError("Dự án chưa lưu baseline.")
    rows, added = [], []
    for t in _tasks(p):
        b0, b1 = t.get("BaselineStart"), t.get("BaselineFinish")
        if None in (_shown(b0), _shown(b1)):
            added.append(t.get("Name"))
            continue
        s, f = (t.get("Start").date() - b0.date()).days, (t.get("Finish").date() - b1.date()).days
        if s or f:
            rows.append({"uid": t.get("UniqueID"), "name": t.get("Name"), "summary": t.get("Summary"), "start_late": s, "finish_late": f,
                         "finish": _shown(t.get("Finish")), "baseline_finish": _shown(b1)})
    return {"changed": len(rows), "rows": rows[:limit], "not_in_baseline": added}


@mcp.tool()
def msp_check() -> dict:
    """Soát tiến độ, CHỈ ĐỌC: việc không có việc đi trước hoặc đi sau, việc nhập ngày bằng tay, ràng buộc ngày cứng, độ trễ âm, tài nguyên quá tải.

    Kết quả là chỗ CẦN XEM, chưa chắc là sai: việc đầu tiên không có việc đi trước, việc cuối cùng không có việc đi sau là bình thường.
    """
    _, p = _project()
    day, tasks = _day_minutes(p), _tasks(p)
    links = {t.get("UniqueID"): _links(t, day) for t in tasks}
    followed = {link["uid"] for ls in links.values() for link in ls}
    out = {k: [] for k in ("no_predecessor", "no_successor", "manual", "hard_constraint", "negative_slack", "linked_summary")}
    for t in tasks:
        uid = t.get("UniqueID")
        label = {"uid": uid, "name": t.get("Name")}
        if t.get("Summary"):
            if links[uid] or uid in followed:
                out["linked_summary"].append(label)
            continue
        if not links[uid]:
            out["no_predecessor"].append(label)
        if uid not in followed:
            out["no_successor"].append(label)
        if t.get("Manual"):
            out["manual"].append(label)
        c = t.get("ConstraintType")
        if c not in (0, 1):
            out["hard_constraint"].append(label | {"constraint": CONSTRAINTS.get(c, c)})
        slack = t.get("TotalSlack") / day
        if slack < 0:
            out["negative_slack"].append(label | {"days": round(slack, 2)})
    out["overallocated"] = [r["name"] for r in msp_list_resources() if r.get("overallocated")]
    return {"tasks": len(tasks), **{k: v for k, v in out.items() if v}}


@mcp.tool()
def msp_run_python(code: str, confirmed: bool = False) -> str:
    """Chạy mã Python tự do khi không công cụ nào khác làm được. CHỈ đặt confirmed=true sau khi người dùng đã xem mã và đồng ý.

    Biến có sẵn: app (Project), project (file đang hiện). Gọi: obj.get('Ten'), obj.call('Ham', ...), obj.put('Ten', v), obj.items().
    Thời lượng tính bằng phút. Dùng print() để trả kết quả.
    """
    if not confirmed:
        raise ProjectError("Mã tự do có thể sửa hoặc xóa dữ liệu. Hãy cho người dùng xem mã, đồng ý thì gọi lại với confirmed=true.")
    app, p = _project()
    out = io.StringIO()
    with contextlib.redirect_stdout(out):
        exec(code, {"app": app, "project": p})
    return out.getvalue() or "(không có kết quả in ra)"


if __name__ == "__main__":
    mcp.run()
