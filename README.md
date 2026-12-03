# VietDocs AI

**Sản phẩm làm Word (`.docx` / `.pdf`) cho người Việt cùng AI cục bộ — không lo hết token.**

VietDocs AI giúp soạn mới văn bản chuẩn **Nghị định 30/2020/NĐ-CP** (khổ A4, lề `20/20/30/15 mm`, `Times New Roman`) **và** điền/sửa các biểu mẫu `.docx` phức tạp mà vẫn **giữ nguyên 100% khung bảng, độ rộng cột, ô gộp dọc/ngang (`vMerge`/`gridSpan`), màu sắc gốc**, đồng thời tự xuất PDF và kiểm tra lỗi hiển thị — không phụ thuộc bản quyền Microsoft Word.

---

## Điểm cốt lõi về kiến trúc ("không lo hết token" với LFM3)

Các mô hình nhỏ cục bộ (~`1.7B` như **LiquidAI `LFM3-1.7B`**) dễ sai nếu phải đọc hàng trăm lệnh API cùng lúc. VietDocs AI giải quyết bài toán này theo 3 tầng:

1. **Skill Router gọn ngữ cảnh (`skills/`):** Tự lọc 1–2 kỹ năng tiếng Việt sát yêu cầu (`01_tao_van_ban_nd30.md`, `02_giu_khung_mau_docx.md`, `03_kiem_dinh_xuat_pdf.md`, `04_ket_noi_cloud_draft.md`) cùng ví dụ gọi tool mẫu (`lfm3_tool_examples.json`), tắt thinking dài dòng thừa token và giữ tổng ngữ cảnh hệ thống gọn nhẹ.
2. **Macro-Tools xác định & `DraftBuffer` Pass-by-Reference (`src/vietdocs_ai/lfm3_agent.py`, `draft_bridge.py`):**
   - `6` công cụ cục bộ: `inspect_docx`, `read_doc_text`, `create_vn_document`, `replace_placeholders`, `fill_template_cells`, `export_and_verify_pdf`.
   - Khi cần nhờ AI mạnh hơn viết văn bản dài (giáo án, báo cáo nhiều trang), bật `--cloud-tools` (`ask_cloud_draft` + `apply_draft`) để lưu bản nháp thành mã **`@draft_id`** trên đĩa; mô hình nhỏ `1.7B` chỉ truyền mã ID thay vì phải sao chép lại hàng nghìn chữ tiếng Việt qua JSON.
3. **MCP Server cho Claude Desktop / Cursor (`src/vietdocs_ai/mcp_server.py`):** Chạy `vietdocs-ai mcp-serve --work-dir <thư-mục>` để bất kỳ ứng dụng hỗ trợ MCP nào (như **Claude Desktop**) tự gọi thẳng công cụ sửa/giữ khung `.docx` và xuất PDF của VietDocs AI.
4. **OOXML Template-First Patcher & Visual QA (`src/vietdocs_ai/ooxml_qa.py`):**
   - Vá trực tiếp `word/document.xml` bằng Python chuẩn (`0` thư viện ngoài bắt buộc), bảo toàn `<w:tblGrid>`, `<w:tcW>`, `<w:vMerge>`, `<w:gridAfter>`, `<w:rPr>` (`#EE0000`), ngắt xuống dòng `<w:br/>` chuẩn khi thay chuỗi nhiều dòng, và thay placeholder chia qua nhiều `<w:r>`.
   - Tích hợp kiểm tra từ khóa mẫu cũ còn sót (`forbidden_terms`), phát hiện lệch cột, xuất PDF qua LibreOffice (hoặc MS Word COM nếu máy có sẵn), và kiểm tra trang trắng qua `Pillow`/`NumPy`.

---

## Cài đặt & Sử dụng nhanh

### 1. Cài đặt (Python `>= 3.11`)

```bash
git clone https://github.com/xinchaotamhon/vietdocs_ai.git
cd vietdocs_ai
pip install -e .
# Tùy chọn thêm Pillow + NumPy để phân tích mực/trang trắng trên ảnh PDF:
pip install -e ".[qa]"
```

Để xuất PDF và ảnh kiểm tra trên máy không có Microsoft Word, cài thêm LibreOffice (`soffice` trên `PATH`) và `poppler` (`pdftoppm` trên `PATH`).

### 2. Chạy AI cục bộ với `LFM3-1.7B` qua `llama.cpp`

Tải một bản `LFM3-1.7B-Q4_K_M.gguf` (chạy mượt cả CPU ~13 tok/s lẫn GPU ~77 tok/s với ~1.2 GB VRAM) và bật `llama-server`:

```bash
llama-server -m LFM3-1.7B-Q4_K_M.gguf --port 8080 -c 4096 --jinja
```

Sau đó trò chuyện hoặc chạy lệnh tiếng Việt với **VietDocs AI**:

```bash
# Trò chuyện tương tác
vietdocs-ai chat --work-dir ./tai_lieu

# Chạy một lệnh tạo văn bản chuẩn A4
vietdocs-ai run "Tạo đơn xin nghỉ phép chuẩn A4 tên don.docx cho Nguyễn Văn A" --work-dir ./tai_lieu

# Chỉnh sửa / điền mẫu .docx có sẵn mà giữ nguyên khung gốc
vietdocs-ai run "Xem cấu trúc rồi thay {{HO_TEN}} thành Trần Thị B lưu ra out.docx" --file mau.docx --work-dir ./tai_lieu
```

*(Bạn cũng có thể dùng với bất kỳ server chuẩn OpenAI nào qua `--base-url` như Ollama, LM Studio, hoặc `Qwen3-4B-Instruct` nếu muốn độ chính xác tiếng Việt cao hơn trên máy có GPU 4 GB+).*

### 3. Kết nối Claude / ChatGPT / Gemini & MCP Server

```bash
# Chế độ 1: Gắn làm MCP Server vào Claude Desktop / IDE (JSON-RPC 2.0 stdio)
vietdocs-ai mcp-serve --work-dir ./tai_lieu

# Chế độ 2: Tạo Prompt chuẩn có sẵn thẻ [SLOT:...] từ file mẫu để dán lên web chat (0% vi phạm ToS)
vietdocs-ai prompt "Soạn giáo án tuần mới cho trẻ 3 tuổi" --template mau.docx --provider claude --copy

# Nạp câu trả lời dài thành @draft_id rồi đổ vào file mẫu giữ nguyên khung
vietdocs-ai draft-ingest --file cau_tra_loi.txt --work-dir ./tai_lieu
vietdocs-ai draft-apply draft_a1b2c3d4 ket_qua.docx --template mau.docx --work-dir ./tai_lieu

# Chế độ 3: Gọi API chính thức (OpenAI-compatible / Gemini) khi đặt biến VIETDOCS_CLOUD_API_KEY
vietdocs-ai cloud-draft "Soạn báo cáo tổng kết" --template mau.docx --out bao_cao.docx --work-dir ./tai_lieu
```

### 4. Dùng trực tiếp bộ công cụ OOXML QA (không cần LLM)

```bash
vietdocs-ai inspect mau.docx
vietdocs-ai patch mau.docx spec.json out.docx
vietdocs-ai verify out.docx --baseline mau.docx --pdf-out out.pdf --pages 1,2
vietdocs-ai selftest --fast
```

---

## Giấy phép & Ranh giới mô hình

- Mã nguồn **VietDocs AI** (Python OOXML patcher, skill files, CLI agent) được phát hành theo giấy phép **MIT** ([LICENSE](LICENSE)).
- Trọng số mô hình AI **không được đóng gói sẵn** trong kho mã này. Nếu bạn tải và phân phối kèm `LiquidAI/LFM3-1.7B-GGUF`, lưu ý trọng số LFM3 tuân theo **LFM Open License v1.0** (miễn phí cho cá nhân, nghiên cứu, phi lợi nhuận và tổ chức thương mại có doanh thu năm dưới `$10,000,000 USD` kèm nghĩa vụ giữ thông báo bản quyền Liquid AI). Nếu cần giấy phép Apache-2.0 thuần túy cho mô hình, bạn có thể dùng `Qwen/Qwen3-4B-Instruct-2507-GGUF` hoặc model tương thích OpenAI API khác. Xem thêm [NOTICE](NOTICE).
