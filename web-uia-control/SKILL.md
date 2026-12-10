---
name: web-uia-control
description: Control web pages on Windows through Microsoft UI Automation (UIA), reusing an already-open logged-in Chrome/Edge tab or opening a new tab. Use when the user asks to xem lịch/tính học phí/truy cứu trên web, mở trang web, thao tác tab đang mở, bấm link/nút, điền form, đọc bảng dữ liệu trên web, hoặc nói "để tôi nhập" khi thiếu giá trị. Do not use for Playwright/Selenium/Puppeteer code, PDF/Word files, or non-browser desktop apps.
---

# Web UIA Control

Điều khiển web cấp hệ điều hành bằng cây accessibility của Chrome/Edge. Cách này tận dụng session đang đăng nhập của người dùng, không cần bật `--remote-debugging-port`, không đọc cookie hay lưu mật khẩu. Dùng khi người dùng muốn thao tác trên tab web thật, đặc biệt là tab đã mở sẵn.

## Cách chạy script

Script: `C:\Users\Duc Binh Nguyen\.config\opencode\skills\web-uia-control\scripts\browser-uia.ps1`

Gọi từ công cụ bash (PowerShell 5.1), luôn dùng đường dẫn tuyệt đối:

```powershell
$s = 'C:\Users\Duc Binh Nguyen\.config\opencode\skills\web-uia-control\scripts\browser-uia.ps1'
& $s -Action windows
& $s -Action url -ProcId 16168
& $s -Action snapshot -ProcId 16168 -Type Hyperlink -Max 40
```

Mọi action trả JSON compact. Giữ `-Max` nhỏ (20–80) và lọc bằng `-Name`/`-Type`/`-Pattern` để tiết kiệm context; không dump toàn bộ cây UIA.

## Actions

| Action | Mục đích | Tham số chính |
|---|---|---|
| `windows` | Liệt kê cửa sổ Chrome/Edge kèm `procId` | — |
| `tabs` | Liệt kê tab trong cửa sổ | `-ProcId` |
| `url` | Đọc URL tab hiện tại | `-ProcId` |
| `snapshot` | Liệt kê control theo bộ lọc, kèm tọa độ và pattern | `-ProcId -Type -Name -Pattern -Max -Index -WaitFor` |
| `read` | Chỉ đọc control `Text` + tọa độ (dùng cho bảng/lịch) | `-ProcId -Name -Max -WaitFor` |
| `navigate` | Mở tab mới hoặc đổi URL tab được chọn | `-Url [-Tab] [-TabName] [-WaitFor] [-WaitMs]` |
| `invoke` | Bấm link/nút có `InvokePattern` | `-ProcId -Name -Type -Index [-WaitFor]` |
| `fill` | Ghi giá trị vào ô `Edit` | `-ProcId -Name -Index -Value` |
| `keys` | Gửi phím SendKeys sau khi focus cửa sổ | `-ProcId -Keys` |

`-Type` nhận: `link`, `button`, `edit`, `text`, `checkbox`, `combo`, `tab`, `radio`, `listitem`.
`-Name` hỗ trợ so sánh chính xác hoặc wildcard `*`. `-Index` là chỉ số trong kết quả đã lọc, sắp theo `y` rồi `x`.

## Quy trình

1. Phân loại ý định: **đọc** (xem, trích, tính toán) hay **ghi** (điền, bấm, xác nhận). Chỉ hỏi xác nhận bổ sung cho hành động ghi/submit.
2. Chạy `windows`. Nếu có nhiều cửa sổ, dùng tool `question` để hỏi người dùng chọn; nếu không có cửa sổ, hỏi trước rồi mới `Start-Process chrome <url>`.
3. Chạy `url` để xác nhận đúng trang/tab. Không bao giờ giả định tab đang active là tab cần thao tác.
4. Mở trang:
   - Trang đã mở: dùng `navigate -Url ... -TabName "..."` hoặc chọn tab rồi thao tác.
   - Trang chưa mở: `navigate -Url ...` sẽ `Ctrl+T` rồi dán URL. Cookie thường được dùng lại, nhưng session có thể đã hết hạn hoặc gắn với tab cũ. Nếu URL chuyển tới `login.aspx` hoặc trang hiện "Đăng nhập", dừng lại và nhờ người dùng đăng nhập trong tab đó rồi báo "xong".
   - Thêm `-WaitFor "<text xuất hiện sau khi tải>"` để đợi nội dung thật (trang anchor như `#lichhoc` không reload toàn bộ).
5. `snapshot` có lọc → `invoke` → `snapshot` lại sau mỗi lần chuyển trang. Luôn lấy control mới vì DOM/UIA thay đổi sau navigate.
6. Với bảng/lịch: dùng `read`, lấy `x/y/w/h` của header và từng ô để khớp cột ngày, hàng giờ. Không đoán thứ tự cột nếu chưa đối chiếu header.
7. Gặp ô cần nhập giá trị: dùng tool `question` hỏi người dùng, rồi `fill -Value ...`.
8. Trước khi bấm nút có tên chứa **Xác nhận / Gửi / Lưu / Thanh toán / Đăng ký / Xóa / Submit**: dùng `question` nêu rõ nội dung sẽ gửi và chờ đồng ý. Link điều hướng chỉ đọc thì bấm luôn.
9. Trả lời đúng định dạng người dùng yêu cầu trong lần đó. Nếu không nói gì, mặc định là câu trả lời ngắn trong chat (bảng/tổng), không tự tạo file.

## Ví dụ thực tế

```powershell
# 1. Tìm cửa sổ và kiểm tra tab
$s = 'C:\Users\Duc Binh Nguyen\.config\opencode\skills\web-uia-control\scripts\browser-uia.ps1'
& $s -Action windows
& $s -Action url -ProcId 16168

# 2. Mở menu: bấm link có tên chứa "Thời khóa biểu", đợi cho tới khi hiện "Lịch học"
& $s -Action snapshot -ProcId 16168 -Type Hyperlink -Name '*Thời khóa biểu*'
& $s -Action invoke -ProcId 16168 -Type Hyperlink -Name '*Thời khóa biểu*' -WaitFor 'Lịch học'

# 3. Chọn "Lịch học" rồi đọc các ô text có tọa độ
& $s -Action invoke -ProcId 16168 -Type Hyperlink -Name 'Lịch học' -WaitFor 'Giờ VN'
& $s -Action read -ProcId 16168 -Max 80

# 4. Điền form: hỏi người dùng trước bằng tool question, rồi fill
& $s -Action snapshot -ProcId 16168 -Type Edit
& $s -Action fill -ProcId 16168 -Type Edit -Index 0 -Value 'Nguyễn Đức Bình'
```

## Nguyên tắc an toàn

- Không đọc cookie, không truy cập kho mật khẩu, không bật remote debugging chỉ để tiện.
- Không hỏi người dùng gõ mật khẩu/OTP/CVV vào chat. Bảo họ tự gõ trong trình duyệt; skill chỉ check ô đã có giá trị (`value` của ô password bị script trả về dạng `***`). Script cũng từ chối `fill` trên ô password.
- Không tự submit biểu mẫu có tác động (đăng ký, xóa, thanh toán, xác nhận) khi chưa có xác nhận rõ ràng.
- Nếu phát hiện trang yêu cầu đăng nhập, dừng và nhờ người dùng đăng nhập trong tab rồi báo "xong"; không tự điền credential.
- Không dùng DevTools Console để lấy nội dung: Chrome chặn paste bằng cảnh báo "allow pasting". Nếu bắt buộc, báo người dùng tự gõ lệnh đó.

## Xử lý sự cố

- `snapshot`/`read` trả về 0 phần tử: kiểm tra lại `-ProcId`, thử `keys -Keys '{F5}'`, hoặc nhờ người dùng bật accessibility của trình duyệt. Fallback cuối là `keys -Keys '^a'` rồi `'^c'` và `Get-Clipboard -Raw`.
- Nhiều cửa sổ cùng tiêu đề: dùng `windows` lấy `procId` cụ thể, không đoán.
- Tọa độ bị lệch sau khi cuộn ngang/dọc: chạy lại `snapshot`/`read`, không dùng tọa độ cũ.
- `matchedWaitFor: false`: chạy lại `read`/`snapshot`; nội dung có thể tải chậm hoặc nằm trong iframe khác.
- `invoke` báo thiếu `InvokePattern`: thử `keys` với `Tab`/`Enter` sau khi focus phần tử, hoặc tìm nút khác cùng chức năng.

## Kiểm tra sau khi sửa script

Chạy lần lượt: `windows`, `url`, `snapshot -Type Hyperlink -Max 10`. Ba lệnh này chỉ đọc, an toàn ngay cả trên trang đang đăng nhập.
