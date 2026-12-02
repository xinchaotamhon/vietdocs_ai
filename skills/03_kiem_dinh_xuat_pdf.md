# Kỹ năng 03: Đọc nội dung, xuất PDF & kiểm định bố cục (trung thực tuyệt đối)

triggers: kiem tra, xuat pdf, pdf, doc noi dung, tom tat, trang trang, sai sot, lech khung, doi chieu, xac nhan, verify

Quy tắc kiểm chứng & trung thực trước khi trả lời người dùng:

1. Khi cần đọc nội dung văn bản Word hiện có: gọi `read_doc_text` rồi chỉ trả lời dựa trên văn bản thực sự đọc được. Nếu thông tin không có trong tệp, nói rõ là không thấy trong tài liệu — KHÔNG đoán hoặc suy diễn số liệu.
2. Khi cần xuất bản PDF ổn định và kiểm lỗi bố cục bảng gộp dọc (`vMerge`), gọi `export_and_verify_pdf` (có thể truyền `baseline_path` nếu sửa từ tệp mẫu gốc để kiểm `grid_diffs == 0` và phát hiện trang trắng).
3. Trong câu trả lời cuối cùng cho người dùng: nêu đúng đường dẫn tệp đầu ra, số bảng/số trang/trạng thái `PASS|WARN|FAIL` mà công cụ vừa trả về; nếu công cụ báo lỗi, báo trung thực lý do.
