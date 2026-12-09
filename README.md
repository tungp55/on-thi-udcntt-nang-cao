# Ôn thi chứng chỉ Ứng dụng CNTT nâng cao

Website tĩnh hỗ trợ ôn thi chứng chỉ Ứng dụng CNTT nâng cao (TT 03/2014/TT-BTTTT): Word, Excel, PowerPoint.

1. **Tài liệu gốc** – đề cương, hướng dẫn, đề thi thử, 15 đề trắc nghiệm, ngân hàng câu hỏi (số hóa).
2. **Lý thuyết & trắc nghiệm** – hệ thống kiến thức theo chủ đề; luyện trắc nghiệm theo đề / trộn đề / theo chủ đề / câu hay sai; chế độ luyện tập hoặc thi thử có giờ.
3. **Thực hành nâng cao** – 11 đề thật, ảnh đề, bài mẫu, hướng dẫn từng bước; ôn theo đề hoặc theo dạng bài.
4. **Bài luyện thêm** – 10 đề Excel, 10 đề PowerPoint, 4 đề Word kèm hướng dẫn.

Mở `index.html` trực tiếp hoặc qua GitHub Pages. Tiến độ lưu trong localStorage của trình duyệt.

## Cấu trúc
- `content/` – nội dung hướng dẫn/lý thuyết viết bằng Markdown (`<!-- tags: ... -->`, `<!-- topic: w1 -->`).
- `tools/build.py` – dựng `data/data.js` từ Markdown (pandoc) + `tools/quiz_raw.json`, `tools/bank.json` và thư mục tài liệu gốc.
- `files/` – tài liệu gốc, ảnh đề, bài mẫu.
