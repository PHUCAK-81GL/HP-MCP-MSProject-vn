# HP-MCP-MSProject-vn

Cầu nối MCP giữa **Claude** và **Microsoft Project** (19 công cụ). Bạn nói bằng tiếng Việt, Claude lập tiến độ, nối công việc, xem đường găng, soát lỗi, so với baseline ngay trong Project đang mở.

> ### ⚠️ Bản thử nghiệm: CHƯA chạy trên Microsoft Project thật
> Tác giả không có Microsoft Project trên máy. Mã mới được kiểm tra bằng **Microsoft Project giả lập** và đối chiếu tên lệnh với tài liệu.
> - **Chỉ dùng trên file bản sao**, và tự kiểm tra lại số liệu.
> - Có Microsoft Project, bạn hãy chạy [bảng kiểm](#bảng-kiểm) và gửi kết quả giúp.

## Phiên bản Microsoft Project

| Phiên bản | Tình trạng |
|---|---|
| 2016, 2019, 2021, 2024 và bản Microsoft 365 cài trên máy | **Dự kiến hỗ trợ, cần kiểm tra.** Chưa có phiên bản nào được chạy thử |
| Project trên trình duyệt (Project for the web, Planner) | Không dùng được |

Tên lệnh đã đối chiếu với tài liệu VBA của Microsoft.

## Cần có trước

1. Windows 10 hoặc 11, đã cài Microsoft Project.
2. **Python 3.10 trở lên**: tải ở <https://www.python.org/downloads/>. Khi cài, nhớ tick ô **"Add python.exe to PATH"** ở màn hình đầu tiên.
3. **Claude Desktop** hoặc **Claude Code**.

## Cài đặt từng bước

1. Trên trang GitHub này, bấm nút xanh **Code**, chọn **Download ZIP**.
2. Bấm chuột phải vào file ZIP, chọn **Extract All** (Giải nén tất cả). *Không chạy thẳng từ trong file ZIP.*
3. **Tắt hẳn Claude**: bấm chuột phải biểu tượng Claude ở góc phải thanh Taskbar, chọn **Quit**.
4. Mở thư mục vừa giải nén, bấm đúp **`CaiDat.bat`**. Nếu Windows hiện cảnh báo màu xanh, chọn **More info**, rồi **Run anyway**.
5. Chờ đến khi hiện chữ xanh **CAI XONG**.

Trình cài chép chương trình vào `C:\HP-MCP-MSProject`, cài thư viện, rồi tự khai báo `hp-msproject` với Claude. Các MCP khác giữ nguyên, file cấu hình cũ được sao lưu bên cạnh (đuôi `.bak-hpmsproject-...`).

## Kiểm tra kết nối

1. Mở Microsoft Project, chờ hiện xong màn hình chính.
2. Mở Claude, tạo cuộc trò chuyện mới.
3. Gõ: **kiểm tra kết nối Microsoft Project**. Đúng thì Claude báo số phiên bản và tên file đang mở.

Thử tiếp: *"Tạo dự án mới khởi công 2026-03-02, gồm: đào móng 3 ngày, đổ lót 1 ngày, đổ móng 5 ngày, làm nối tiếp nhau."*

## Xử lý lỗi thường gặp

| Hiện tượng | Cách xử lý |
|---|---|
| "Chua co Python 3.10 tro len" | Cài Python, nhớ tick "Add python.exe to PATH", rồi chạy lại `CaiDat.bat` |
| "Thieu file ..." | Bạn đang chạy trong file ZIP. Giải nén ra thư mục rồi chạy lại |
| "Cai thu vien bi loi" | Kiểm tra mạng, tắt VPN/proxy, chạy lại |
| Claude không thấy công cụ `msp_...` | Tắt hẳn Claude (Quit ở góc phải Taskbar) rồi mở lại. Vẫn không có thì khai báo thủ công bên dưới |
| "Máy này chưa cài Microsoft Project" | Mở Microsoft Project một lần bằng tay rồi thử lại. Vẫn lỗi thì chạy Repair bộ cài Microsoft Project |
| "không thấy cửa sổ nào đang mở" dù Microsoft Project đang mở | Microsoft Project và Claude phải cùng chạy ở chế độ thường. Tắt cả hai, mở lại, **không** chọn "Run as administrator" |
| "Microsoft Project đang bận hoặc đang mở một hộp thoại" | Đóng hộp thoại, bấm Esc vài lần rồi thử lại |
| Mở hai phiên bản Microsoft Project cùng lúc | Chương trình chỉ bám vào một cửa sổ. Hãy đóng bớt, chỉ để lại một |
| Ngày tháng không đổi sau khi sửa số ngày | Công việc đang ở chế độ Manually Scheduled. Bảo Claude soát tiến độ để tìm các việc này |
| Thêm người mà số ngày bị đổi | Việc đang tính theo công (effort driven). Xem Task Type trong Task Information |

<details>
<summary>Khai báo thủ công</summary>

Thêm vào mục `mcpServers` trong `%USERPROFILE%\.claude.json` (Claude Code) hoặc `%APPDATA%\Claude\claude_desktop_config.json` (Claude Desktop):

```json
"hp-msproject": {
  "type": "stdio",
  "command": "C:\\HP-MCP-MSProject\\.venv\\Scripts\\python.exe",
  "args": ["C:\\HP-MCP-MSProject\\server.py"]
}
```
</details>

**Cập nhật:** tải ZIP mới và chạy lại `CaiDat.bat`. **Gỡ:** bấm đúp `GoCai.bat`.

## Danh sách công cụ

| Nhóm | Công cụ |
|---|---|
| Kết nối, file | `msp_ping`, `msp_project_info`, `msp_new_project`, `msp_open`, `msp_save_new`, `msp_export_pdf` |
| Công việc | `msp_list_tasks`, `msp_add_tasks`, `msp_update_task`, `msp_link_tasks` |
| Lịch, tài nguyên | `msp_set_workdays`, `msp_add_holiday`, `msp_list_resources`, `msp_assign_resource` |
| Kiểm soát tiến độ | `msp_check`, `msp_save_baseline`, `msp_compare_baseline` |
| Cần xác nhận | `msp_delete_task`, `msp_run_python` |

**Đơn vị:** thời lượng tính bằng ngày làm việc, ngày tháng ghi YYYY-MM-DD.

## Chốt an toàn

- Không ghi đè file nào: lưu và xuất luôn ra file mới.
- Thêm, sửa công việc gom thành một bước **Ctrl+Z**; lỗi giữa chừng thì tự hoàn tác. Riêng đổi lịch làm việc và ngày nghỉ có thể không Ctrl+Z được, hãy lưu trước.
- Xóa công việc, thay baseline cũ, chạy mã tự do phải có xác nhận.
- Số ngày thi công và ngày nghỉ do bạn cung cấp, Claude không tự đoán.
- Bước xác nhận là chốt nhắc Claude hỏi bạn, không phải khóa tuyệt đối: đọc kỹ trước khi bấm cho phép, nhất là với `msp_run_python`.
- Chương trình chỉ nói chuyện với Microsoft Project trên máy bạn, không tự gửi file đi đâu. Số liệu mà công cụ đọc ra sẽ hiện trong cuộc trò chuyện với Claude.

## Bảng kiểm

Dành cho người có Microsoft Project. Làm trên file mới, không dùng file công việc. Chép bảng này, điền kết quả rồi gửi vào mục **Issues** của trang GitHub này. Ghi kèm: phiên bản Microsoft Project, ngôn ngữ cài đặt, phiên bản Windows.

| # | Nói với Claude | Kết quả đúng | Đạt? |
|---|---|---|---|
| 1 | Kiểm tra kết nối Project | Đúng phiên bản, tên file | |
| 2 | Tạo dự án mới khởi công 2026-03-02 (thứ Hai) | Đúng ngày bắt đầu | |
| 3 | Thêm "Phần móng" gồm: đào móng 3 ngày, đổ lót 1 ngày, đổ móng 5 ngày, nối FS | Dài 9 ngày làm việc, kết thúc 2026-03-12 | |
| 4 | Nối thêm một việc SS chờ 2 ngày | Đúng ngày trên Gantt | |
| 5 | Bấm Ctrl+Z một lần | Mất đúng thay đổi vừa rồi | |
| 6 | Thêm thứ Bảy làm việc | Ngày kết thúc sớm lên thành 2026-03-11 | |
| 7 | Thêm một kỳ nghỉ | Công việc né đúng ngày nghỉ | |
| 8 | Gán tổ nề 5 người cho một việc | Thấy số ngày trước và sau | |
| 9 | Hỏi đường găng | Khớp cột Critical | |
| 10 | Lưu baseline, kéo dài một việc 2 ngày, so sánh | Báo trễ đúng | |
| 11 | Lưu baseline lần hai | Claude hỏi trước | |
| 12 | Soát tiến độ | Nêu đúng việc chưa nối | |
| 13 | Lưu file mới, lưu lại đúng tên | Lần hai bị từ chối | |
| 14 | Xuất PDF Gantt | File mở được | |
| 15 | Xóa một công việc | Claude hỏi trước | |

## Dành cho người biết lập trình

Python + COM (`MSProject.Application`), gọi theo tên lúc chạy. `project_com.py`: lớp gọi COM, thử lại khi bận, đổi mã lỗi thành lời.

- `server.py`: các công cụ. `register.py`: khai báo với Claude.
- `tests/`: Microsoft Project giả lập và bộ test (chạy trong thư mục đã giải nén).

```powershell
C:\HP-MCP-MSProject\.venv\Scripts\python.exe -m unittest discover -s tests
```

Giấy phép MIT. Microsoft và Microsoft Project là thương hiệu của Microsoft Corporation; dự án này không thuộc Microsoft.
