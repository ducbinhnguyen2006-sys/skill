---
name: academic-report
description: "Dựng báo cáo .docx học thuật Việt Nam chuẩn (bìa ĐH Công nghệ Đông Á mặc định, Times New Roman 13, lề 3/2/3.5/2, giãn dòng 1.5, mục lục, danh mục bảng/hình với PAGEREF, đánh số caption Bảng N.x tường minh, bảng căn lề không bị dãn chữ) từ outline markdown/JSON bằng 1 lệnh. Triggers: 'báo cáo', 'bài tập lớn', 'BTL', 'đồ án', 'báo cáo môn học', 'báo cáo thực tập', 'làm báo cáo', 'dựng báo cáo', 'bao cao', 'word report'. Dùng cho báo cáo tổng quát mọi môn; luận văn chi tiết xem skill thesis-report; thao tác docx đơn lẻ xem skill docx."
---

# Academic Report — form báo cáo Word chuẩn Việt Nam (tổng quát mọi môn)

Chạy **một lệnh** để sinh file `.docx` báo cáo chuẩn từ outline markdown/JSON, kèm sẵn toàn bộ bài học đã trả giá khi xây `BaoCao_TTTM.docx` (bảng không dãn chữ, caption đúng vị trí, heading đen, danh mục bảng/hình có số trang, mục lục field). Không cần chỉnh tay sau build.

## Công cụ

- `scripts/build_report.py` — orchestrator: sinh bản nháp rồi áp toàn bộ post-fix, xuất file cuối.
- `scripts/fix_headings.py` — Heading 1/2/3: chữ đen, TNR, cỡ 16/13/13, H1 giữa.
- `scripts/fix_align_tables.py` — mọi cell bảng nội dung: header căn giữa, **dữ liệu căn trái** (hết lỗi dãn chữ do justify kế thừa), **xóa right indent**, caption "Bảng n.x." đặt **trên bảng** (đúng chuẩn).
- `scripts/insert_cover.py` — bìa mẫu BTL ĐH Công nghệ Đông Á (mặc định), lấy thông tin từ frontmatter outline.
- `scripts/fill_images.py` — (tùy chọn) placeholder `[ẢNH n]` → đường dẫn ảnh thật.
- `scripts/verify_report.py` — tự chạy cuối pipeline: đếm caption/bookmark/PAGEREF/ảnh, check heading đen, lề, updateFields.
- `presets.json` — chuẩn định dạng + bìa; mặc định `default` = mẫu Đông Á. Thêm trường mới = thêm 1 preset.
- `examples/sample-outline.md` — mẫu nguồn đầu vào.
- Dùng tầng sinh sẵn có của skill `thesis-report` (`scripts/build_thesis.py`) — không viết lại parser markdown.

## Workflow

1. **Soạn outline** (markdown có frontmatter, xem `examples/sample-outline.md`) hoặc JSON: metadata + `# CHƯƠNG n - TÊN`, `## n.n.`, `### n.n.n.`, bảng pipe có dòng `**Bảng:** <mô tả>` ngay TRÊN bảng, ảnh `![Mô tả](duong-dan/anh.png)` (caption Hình tự dưới ảnh).
2. **Build** một lệnh:

   ```
   python <skill-dir>/scripts/build_report.py --input outline.md --output BaoCao.docx [--preset default] [--no-verify]
   ```

   `<skill-dir>` = thư mục skill `academic-report`. Nếu dùng placeholder `[ẢNH n]`, thêm `--images-dir ../screenshots` để `fill_images` tự chuyển thành `![](path)`.
3. **Chỉ báo**: đường dẫn file `.docx`; nhắc người dùng mở bằng Microsoft Word rồi **Ctrl+A → F9** (Word bỏ `updateFields` khi lưu lại nên số trang trong danh mục chỉ tự cập nhật bằng F9).
4. Bìa mặc định hiện placeholder `<MÃ ĐỀ THI>`, `<TÊN ĐỀ TÀI>`, `<TÊN LỚP TÍN CHỈ>` — điền thật trong frontmatter để không còn placeholder.

## Quy tắc định dạng (preset `default` — Đông Á)

- A4; lề trái 3.5cm, phải 2cm, trên 3cm, dưới 2cm.
- Times New Roman 13, giãn dòng 1.5.
- Mỗi chương sang trang mới; H1 giữa, in hoa; H2/H3 trái, in đậm; tất cả chữ ĐEN.
- Bảng: `Table Grid`, caption `Bảng n.x.` trên bảng; Hình: ảnh giữa, caption `Hình n.x.` dưới ảnh.
- MỤC LỤC = field `TOC \o "1-3"`; DANH MỤC BẢNG BIỂU = bảng `Số hiệu | Tên | Trang` với `PAGEREF` vào bookmark caption.
- Số trang: phần trước nội dung La Mã thường, nội dung Ả Rập bắt đầu lại từ 1.

## Khi nào KHÔNG dùng

- Chỉ sửa một file `.docx` có sẵn → skill `docx`.
- Luận văn/khoá luận đầy đủ (lời cam đoan, bìa lót ký tên...) → skill `thesis-report`.
- Vẽ sơ đồ ERD/use case/activity → skill `kroki-diagrams`, rồi chèn kết quả như ảnh vào outline.

## Kiểm soát chất lượng (đọc thêm)

`references/gotchas.md` — chính là các lỗi từng mất thời gian sửa ở BaoCao_TTTM; script đã tự tránh, nhưng mọi kết quả build đều lướt qua từng mục một.