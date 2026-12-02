# Kỹ năng 02: Chỉnh sửa & Điền mẫu `.docx` giữ nguyên 100% khung gốc

triggers: mau, bieu mau, giu nguyen, giu khung, dien vao, thay the, sua o, bang, ke hoach, giao an, lich, cot, template, placeholder

Khi người dùng đưa sẵn tệp `.docx` mẫu và muốn giữ nguyên bố cục, độ rộng cột, ô gộp dọc/ngang, màu chữ, phông chữ:

1. BẮT BUỘC gọi `inspect_docx` trước tiên để xem chính xác số bảng (`table`), số hàng (`rows`), số cột lưới (`grid_cols`), và xem nhanh các ô/placeholder hiện có.
2. TUYỆT ĐỐI KHÔNG gọi `create_vn_document` để ghi đè hoặc dựng lại từ đầu một tài liệu mẫu có sẵn khung!
3. Nếu mẫu có thẻ giữ chỗ như `{{TEN}}`, `[NGAY_THANG]`, hoặc từ cần đổi đồng loạt: gọi `replace_placeholders` (tự xử lý kể cả khi Word tách thẻ qua nhiều `<w:r>`).
4. Nếu cần cập nhật nội dung từng ô bảng cụ thể theo tọa độ `(table, row, col)`: gọi `fill_template_cells` với mảng `lines` cho mỗi đoạn trong ô. Hàm này giữ nguyên `<w:tblGrid>`, `<w:tcW>`, `<w:vMerge>`, `<w:gridSpan>` và màu chữ gốc (như `#EE0000`).
5. Nếu dựa trên mẫu chủ đề/thời gian cũ, luôn truyền `forbidden_terms` (các từ khóa chủ đề cũ không được phép còn sót) vào `fill_template_cells` / `replace_placeholders`.
