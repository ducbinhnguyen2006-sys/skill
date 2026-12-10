---
name: bao-cao-btl
description: Dựng báo cáo .docx BÀI TẬP LỚN / báo cáo môn học / đồ án / báo cáo thực tập cho MỌI MÔN theo mẫu chuẩn đã chuẩn hoá từ 3 báo cáo mẫu (BaoCao_TTTM, CRM, QLNH): bìa ĐH Công nghệ Đông Á, Times New Roman 13, lề 3/2/3.5/2 (trên 3, dưới 2, trái 3.5, phải 2), giãn dòng 1.5, MỤC LỤC + DANH MỤC BẢNG BIỂU & SƠ ĐỒ + DANH MỤC CHỮ VIẾT TẮT với PAGEREF, caption Bảng/Hình n.m đếm chung mỗi chương, số trang La Mã rồi Ả Rập, mỗi chương sang trang mới. Nhận môn học/đề tài/mô tả (markdown hoặc lời kể) → trả về file .docx 1 lệnh, không cần chỉnh tay. Triggers: 'làm báo cáo', 'báo cáo BTL', 'bài tập lớn', 'BTL', 'báo cáo môn học', 'đồ án', 'báo cáo thực tập', 'dựng báo cáo', 'mẫu báo cáo', 'bao cao theo mau', 'word report'. Dùng chung cho mọi môn với cùng template; luận văn/khoá luận đầy đủ xem skill thesis-report; thao tác docx đơn lẻ xem skill docx.
---

# Báo cáo BTL đa môn — mẫu chuẩn chuẩn hoá từ 3 báo cáo mẫu

Tạo file `.docx` báo cáo BTL/đồ án/báo cáo môn học với **một template chung cho mọi môn**, chuẩn hoá từ 3 mẫu thật: `BaoCao_TTTM.docx` (Oracle DB), `BTL_HTTTQL_CRM_ChoThue_NhomToi.docx` (CRM/Odoo), `BaoCao_QLNH_final_v6.docx` (Quản lý nhà hàng). Kết quả tin cậy vì cùng dùng engine đã trả giá khi dựng `BaoCao_TTTM.docx` (bảng không dãn chữ, caption đúng chỗ, danh mục có số trang, heading chữ đen).

## Công cụ

- `scripts/build_btl.py` — wrapper: nhận outline markdown → gọi engine `academic-report`/`thesis-report` với preset `btl` (chuẩn TTTM) → xuất docx hoàn chỉnh (bìa, mục lục, danh mục, caption, footer số trang, post-fix, verify).
- `scripts/fix_danhmuc_pageref.py` — sửa CHÍNH XÁC cột Trang của bảng DANH MỤC BẢNG BIỂU & SƠ ĐỒ trong file .docx CÓ SẴN: số gõ tay (8, 9, 10...) → field `PAGEREF` tự cập nhật (thêm bookmark quanh caption). Ô đã có PAGEREF → bỏ qua. Chạy cho từng file cũ trước khi bàn giao.
- `scripts/update_fields_word.ps1` — dùng Word COM mở từng .docx (ẩn), cập nhật toàn bộ field `PAGEREF`/mục lục (`Fields.Update()` + TOC/TablesOfFigures + `Repaginate`), lưu lại. Bắt buộc chạy SAU bước fix danh mục (Word bỏ `updateFields` khi lưu nên số trang chỉ hiện đúng sau bước này).
- `templates/outline-mau.md` — outline markdown tổng quát: frontmatter bìa + sườn 6 chương + phần chỉ dẫn theo từng loại môn (CSDL/Oracle, UML/OOAD, Web/App, phần mềm QT...). Luôn đọc file này trước khi soạn outline.
- `references/cau-truc-chuan.md` — cấu trúc chuẩn + quy ước đánh số (caption, chương, phụ lục), đối chiếu 3 mẫu thật.
- `references/gotchas.md` — các lỗi đã trả giá từ các báo cáo mẫu; mọi build phải lướt qua sau khi tạo.
- `examples/` — outline mẫu hoàn chỉnh đã build được để đối chiếu.

## Workflow

1. **Nhận thông tin**: môn học, tên đề tài, học phần, mã đề (nếu có), thành viên nhóm, giảng viên, địa điểm – năm. Soạn outline markdown (frontmatter + thân) theo `templates/outline-mau.md`. Nếu người dùng chỉ mô tả bằng lời, tự cấu trúc thành outline; hỏi lại nếu thiếu tối thiểu (tên đề tài hoặc môn) và điền placeholder còn lại.
2. **Sinh ảnh/sơ đồ** (nếu có yêu cầu): dùng skill `kroki-diagrams` cho ERD/use case/activity/lớp, lưu PNG gần outline, rồi chèn `![Mô tả](duong-dan/erd.png)`.
3. **Build** một lệnh:

   ```
   python <skill-dir>/scripts/build_btl.py --input outline.md --output BaoCao.docx [--meta meta.json] [--images-dir ../screenshots] [--no-verify]
   ```

   `<skill-dir>` = thư mục skill `bao-cao-btl`.
4. **Chỉ báo**: đường dẫn file `.docx`; nhắc mở bằng **Microsoft Word → Ctrl+A → F9** (Word bỏ `updateFields` khi lưu lại nên số trang trong DANH MỤC/mục lục chỉ tự cập nhật bằng F9).

## Sửa/file cũ chưa có PAGEREF (quan trọng khi dựng lại từ bản nháp)

Khi báo cáo .docx CÓ SẴN (bản nháp, file cũ) mà cột Trang trong bảng DANH MỤC toàn số gõ tay hoặc bạn vừa build xong:

1. Chạy `fix_danhmuc_pageref.py` để biến số gõ tay thành field `PAGEREF` (tự tạo bookmark quanh từng caption, ô đã có PAGEREF thì bỏ qua):

   ```
   python <skill-dir>/scripts/fix_danhmuc_pageref.py --input BaoCao.docx --output BaoCao_fixed.docx
   ```

2. Chạy Word COM để tái tính số trang (danh mục + mục lục), ghi đè file:

   ```
   # list.txt = UTF-8, mỗi dòng 1 đường dẫn .docx đầy đủ (tên có thể có dấu Tiếng Việt)
   powershell -NoProfile -ExecutionPolicy Bypass -File <skill-dir>/scripts/update_fields_word.ps1 -List list.txt
   ```

3. Kiểm số dòng DANH MỤC == số caption thân bài (xem `references/gotchas.md`).

Vì sao phải 2 bước: Word COM không tự bật `updateFields` mỗi lần mở, và một số file gõ tay số trang không phải field nên Word không biết để cập nhật. `fix_danhmuc_pageref.py` chuyển chúng thành field trước, `update_fields_word.ps1` đọc giá trị thật rồi lưu (số trang giờ luôn đúng, không cần nhắc F9).

⚠️ Lỗi đã trả giá: thư mục giải nén để sót file tạm (`.orig`, `.backup`, `.bak`) — đóng gói lại sẽ làm **Word báo “file appears to be corrupted”** vì package OPC chứa part không khai báo trong `[Content_Types].xml`. Script `fix_danhmuc_pageref.py` tự xoá các file `.orig/.backup/.bak` trước khi pack; nếu tự unpack/pack thủ công (skill docx), phải tự xoá chúng trước khi chạy `pack.py`.

## Sườn outline (mặc định cho mọi môn)

1. Bìa (preset `btl` — mẫu Đông Á: trường/khoa/toàn/`BÀI TẬP LỚN`/học phần/mã đề/tên đề tài/lớp tín chỉ/GV/bảng sinh viên/địa điểm–năm).
2. MỤC LỤC — field `TOC \o "1-3"`.
3. DANH MỤC BẢNG BIỂU VÀ SƠ ĐỒ — bảng `Số hiệu | Tên | Trang`, cột Trang là `PAGEREF`.
4. DANH MỤC CHỮ VIẾT TẮT — bảng `Từ viết tắt | Nghĩa đầy đủ` (nếu có).
5. Các chương nội dung.
6. TÀI LIỆU THAM KHẢO.

Caption đánh số `Bảng n.m.` / `Hình n.m.` đếm chung toàn chương (`n` = số chương). Cấu trúc chương chi tiết theo loại môn đọc trong `templates/outline-mau.md`.

## Quy tắc định dạng (preset `btl` — chuẩn hoá từ TTTM)

- A4; lề trên 3cm, dưới 2cm, trái 3.5cm, phải 2cm.
- Times New Roman 13, giãn dòng 1.5.
- Mỗi chương sang trang mới; H1 giữa in hoa 16pt, H2/H3 trái đậm 13pt, tất cả chữ ĐEN.
- Bảng: `Table Grid`, caption `Bảng n.x.` đặt TRÊN bảng; Hình: ảnh giữa, caption `Hình n.x.` đặt DƯỚI ảnh.
- Code/SQL: khối 1 cột, căn trái, KHÔNG căn giữa.
- Số trang: phần trước nội dung La Mã thường (i, ii…), nội dung Ả Rập bắt đầu lại từ 1.

## Kiểm soát chất lượng

Sau build, đọc `references/gotchas.md`+`references/cau-truc-chuan.md` và lướt từng mục. `build_btl.py` tự chạy `verify_report` cuối pipeline (đếm caption/bookmark/PAGEREF/ảnh, kiểm heading đen, lề, updateFields).

## Khi nào KHÔNG dùng

- Chỉ sửa một `.docx` có sẵn → skill `docx`.
- Luận văn/khoá luận (lời cam đoan, bìa lót ký tên...) → skill `thesis-report`.
- Vẽ sơ đồ → skill `kroki-diagrams`, rồi chèn ảnh vào outline.