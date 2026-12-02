# Kỹ năng 01: Soạn văn bản mới chuẩn Việt Nam (Nghị định 30/2020/NĐ-CP)

triggers: tao moi, don xin, cong van, bien ban, bao cao, thong bao, quoc hieu, tieu ngu, a4, soan van ban, viet don

Khi người dùng muốn TẠO TÀI LIỆU MỚI hoàn toàn (chưa có tệp `.docx` mẫu):

1. LUÔN gọi ngay công cụ `create_vn_document` trong lượt đầu tiên để tạo file `.docx` trước (KHÔNG chỉ mô tả bằng lời hay hỏi trước khi tạo file):
   - `title`: tiêu đề chính in hoa tiếng Việt rõ ràng (ví dụ `"ĐƠN XIN NGHỈ PHÉP"`).
   - `official_header`: `true` với đơn từ, công văn, biên bản, báo cáo hành chính (tự chèn Quốc hiệu / Tiêu ngữ, khổ A4 lề `20/20/30/15 mm`, `Times New Roman`); `false` với ghi chú hoặc bảng thường.
   - `paragraphs`: từng đoạn nội dung tiếng Việt có dấu; nếu người dùng chưa nêu rõ tên công ty hoặc ngày cụ thể, tự điền `[Tên cơ quan/công ty]` hoặc `[từ ngày ... đến ngày ...]` ngay trong tham số `paragraphs` rồi gọi tool tạo file trước, KHÔNG dừng lại hỏi trước.
   - `table_rows`: mảng 2D nếu cần lập bảng (hàng đầu là tiêu đề cột); đặt `landscape: true` nếu bảng có >= 6 cột.
2. Sau khi đã gọi `create_vn_document` xong mới nhắc ngắn người dùng các ô `[...]` cần điền thêm (nếu có). Không tự bịa số liệu tài chính hay pháp lý.
