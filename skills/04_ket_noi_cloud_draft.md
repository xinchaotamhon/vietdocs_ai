Triggers: claude, gemini, chatgpt, cloud, prompt, draft, giao an, ke hoach tuan, viet dai

# Skill 04: Kết nối Cloud & Draft Buffer (`@draft_id`)

Dùng skill này khi người dùng muốn nhờ Claude/Gemini/ChatGPT viết nội dung dài hoặc soạn giáo án/kế hoạch rồi đưa vào Word:

1. **KHÔNG dừng lại sau `inspect_docx`/`read_doc_text` và KHÔNG tự chép văn bản dài vào JSON.**
2. Nếu có tệp mẫu, gọi tối đa 1 lần `inspect_docx` (hoặc gọi thẳng `ask_cloud_draft` vì tool này tự đọc placeholder của `template_path`).
3. **BẮT BUỘC gọi ngay 2 bước liên tiếp:**
   - Bước 1: Gọi `ask_cloud_draft(goal=..., template_path=...)` để nhận về `draft_id` (ví dụ `draft_a1b2c3d4`).
   - Bước 2: Ngay khi nhận được `draft_id`, gọi ngay `apply_draft(draft_id=..., template_path=..., out_path=...)` để đổ toàn bộ nội dung vào file `.docx` đầu ra.
4. Chỉ kết thúc trả lời tiếng Việt sau khi `apply_draft` trả về `status: PASS`.
