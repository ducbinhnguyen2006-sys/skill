---
name: thesis-report
description: "Tạo báo cáo Word chuẩn luận văn / khóa luận / đồ án / báo cáo thực tập Việt Nam (Times New Roman 13, margin 3/2/3.5/2, giãn dòng 1.5, đánh số 1.1.1, bìa, mục lục, danh mục bảng/hình, tài liệu tham khảo) từ nội dung có cấu trúc (markdown/JSON outline). Triggers: 'báo cáo', 'luận văn', 'khóa luận', 'đồ án', 'báo cáo word chuẩn', 'định dạng luận văn', 'word docx theo trường', 'thesis', 'word report'. Dùng khi người dùng muốn một file .docx trình bày chuẩn học thuật; nếu chỉ cần thao tác docx chung chung hãy dùng skill docx."
---

# Báo cáo Word chuẩn Luận văn / Học thuật Việt Nam

Sinh file `.docx` trình bày theo chuẩn luận văn Đại học Việt Nam từ **nội dung có cấu trúc** (markdown hoặc JSON outline). Bạn chỉ cung cấp nội dung + thông tin bìa, mọi thứ còn lại (bìa, bìa lót, mục lục, danh mục bảng/hình, số trang, tài liệu tham khảo) được dựng tự động.

## Công cụ

- `scripts/build_thesis.py` — trình sinh `.docx` chính (dùng `python-docx`, đã cài).
- `--preset <tên>` để dùng chuẩn trường cụ thể (xem `references/university-presets.md`, dữ liệu ở `scripts/presets.json`). Mặc định: chuẩn chung VN.
- `references/thesis-format-vn.md` — bảng chuẩn định dạng đầy đủ (đọc trước khi build để biết quy tắc).
- `examples/sample-outline.md` — mẫu nguồn đầu vào.
- Khi cần thao tác .docx nâng cao (sửa file sẵn, redline, chuyển PDF...), nạp skill `docx` (đã cài) song song.

## Workflow

1. **Nhận nội dung**: người dùng cung cấp outline dạng markdown có heading (`# CHƯƠNG 1`, `## 1.1`, `### 1.1.1`) hoặc JSON, kèm metadata: tên đề tài, trường, khoa, sinh viên, GVHD, năm, kiểu trích dẫn. Nếu họ chưa có file, gõ outline trực tiếp trong clone/lần trả lời này vào file `output` theo `examples/sample-outline.md`.
2. **Chọn preset**: nếu người dùng nêu tên trường, đối chiếu `references/university-presets.md` và truyền `--preset`. Không có thông tin → dùng preset `default`.
3. **Build**:
   ```
   python <skill-dir>/scripts/build_thesis.py --input outline.md --output BaoCao.docx [--preset ten] [--no-cover]
   ```
   Trong đó `<skill-dir>` là thư mục của skill này.
4. **Kiểm tra ngay sau build** (bắt buộc): mở lại file bằng python-docx kiểm tra:
   - đủ các section/chương theo outline,
   - mục lục là field `TOC \o "1-3"` và có `<w:updateFields/>`,
   - caption `Bảng N.x` / `Hình N.x` tự động qua field `SEQ`,
   - margin trái 3.5cm, font Times New Roman 13, giãn dòng 1.5.
   Nếu lệch, sửa preset/script hoặc dùng `scripts/fine_tune.py` (áp font/cỡ chữ/giãn dòng/lề lên file đã sinh) và chạy lại.
5. **Trả kết quả**: báo đường dẫn file `.docx`, nói rõ người dùng **mở bằng Microsoft Word** để mục lục/số bảng hình cập nhật (`Ctrl+A` rồi `F9` nếu Word không tự hỏi), và đổi font của nội dung dán từ nơi khác nếu cần.

## Quy tắc định dạng cố định (không hỏi lại)

- A4; margin trái 3.5cm, phải 2cm, trên 3cm, dưới 2cm (0 − lệch theo preset).
- Times New Roman cỡ 13 (0 12–14 theo trường), giãn dòng 1.5, căn đều 2 bên.
- Mỗi chương bắt đầu trang mới (`CHƯƠNG n` + tiêu đề in hoa, đậm, giữa).
- Trang bìa (không số trang) + bìa lót + lời cam đoan → mục lục + danh mục bảng + danh mục hình + danh mục chữ viết tắt (số La Mã) → nội dung chương (số Ả Rập, bắt đầu lại từ 1).
- Bảng/hình: caption `Bảng n.x` / `Hình n.x` tự động (field `SEQ \s 1`), nguồn ảnh từ đường dẫn trong nội dung.
- Tài liệu tham khảo: `[n]` theo Vancouver hoặc IEEE tùy metadata `cite_style`.

## Khi nào KHÔNG dùng

- Chỉ đọc/sửa một file `.docx` có sẵn → dùng skill `docx`.
- Báo cáo kiểu hành chính/doanh nghiệp ngắn không cần mục lục chương → có thể vẫn dùng nhưng chọn `--no-cover` hoặc tự làm nhanh bằng skill `docx`.
- Xuất PDF/đồ họa: chuyển sang skill tương ứng.

## Cấu trúc nguồn (đặt nơi tài liệu hướng dẫn)

Xem `references/thesis-format-vn.md` mục "Đầu vào" và `examples/sample-outline.md` để biết cú pháp chính xác (frontmatter metadata, `# CHƯƠNG`, bảng pipe, ảnh `![caption](path)`, phần `TÀI LIỆU THAM KHẢO`).