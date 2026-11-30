# Hệ thống Tự động Điền Biểu mẫu Tùy biến từ Dữ liệu Data Warehouse (DATA2Pro)

Hệ thống tự động hóa quy trình trích xuất dữ liệu từ **ClickHouse Data Warehouse** dựa trên cấu hình ánh xạ động (**PostgreSQL**) và điền trực tiếp vào các biểu mẫu Word (`.docx`) do người dùng tự thiết kế, sau đó xuất ra file Word và PDF hoàn chỉnh.

---

## 1. Giới thiệu bài toán & Mục tiêu

### Bối cảnh
Trong doanh nghiệp, thông tin nhân sự và các dữ liệu liên quan thường được lưu trữ tập trung trong Data Warehouse (DWH). Việc tạo các văn bản hành chính/nhân sự như *Thông báo tiếp nhận thử việc, Giấy xác nhận lương & phụ cấp, Hồ sơ tóm tắt nhân sự (CV)* theo cách thủ công (tra cứu từng trường và nhập tay vào biểu mẫu) tốn nhiều thời gian và dễ phát sinh sai sót.

### Bài toán cốt lõi
Biểu mẫu văn bản do **người dùng tự thiết kế và thay đổi linh hoạt** (self-service). Người dùng có thể tạo mẫu Word mới, tự bố trí nội dung và đặt các thẻ dữ liệu (`placeholder`) tại bất kỳ vị trí nào mà **không cần lập trình viên sửa code hay deploy lại hệ thống**.

### Mục tiêu giải quyết
- Tự động bóc tách danh sách placeholder từ file `.docx` bằng phân tích cú pháp (Jinja2 AST).
- Lưu trữ cấu hình ánh xạ động (`placeholder` ↔ `dwh_table.dwh_column`) trong Database để truy vấn linh hoạt.
- Tự động sinh câu truy vấn DWH cho cả dữ liệu 1-1 (Dimension) và dữ liệu bảng 1-N (Fact), xử lý an toàn dữ liệu thiếu/`NULL`.
- Render file Word hoàn chỉnh (hỗ trợ vòng lặp bảng, điều kiện rẽ nhánh, định dạng tiền tệ, nhúng ảnh chữ ký từ S3) và chuyển đổi sang PDF đa nền tảng.

---

## 2. Kiến trúc hệ thống

```mermaid
flowchart LR
    T[".docx Template<br/>(Templates/*.docx)"] -->|"1. Bóc tách placeholder<br/>(Jinja2 AST)"| P["Parser Engine<br/>(Tools/parser_engine.py)"]
    PG[("PostgreSQL (app_db)<br/>Bảng mapping_configs")] -->|"2. Đọc cấu hình mapping<br/>theo template_id"| E["Data Extraction Engine<br/>(ExtractData.py)"]
    CH[("ClickHouse DWH (DwhNhanvien)<br/>dim_nhan_su & fact_*")] -->|"3. Dynamic Query 1-1 & 1-N<br/>theo entity_id"| E
    E -->|"4. data_dict chuẩn hóa"| R["Render Engine<br/>(render_engine.py)"]
    T -->|"5. Sanitize XML + docxtpl"| R
    S3["S3 Storage<br/>(Ảnh chữ ký Giám đốc)"] -->|"Tải InlineImage"| R
    R -->|".docx hoàn chỉnh"| DS["Document Service<br/>(document_service.py)"]
    DS -->|"6. Chuyển đổi PDF"| PDF["PDF Engine<br/>(pdf_engine.py)"]
    PDF --> OUT["Output (.docx / .pdf)<br/>(Generated/)"]
```

### Các thành phần chính

1. **Tầng cấu hình & Trích xuất dữ liệu (`ExtractData.py`)**:
   - Kết nối **PostgreSQL** (`app_db`) để lấy danh sách ánh xạ từ bảng `mapping_configs` theo `template_id`.
   - Phân nhóm các trường cần lấy theo bảng **Dimension** (1-1, ví dụ `dim_nhan_su`) và bảng **Fact** (1-N, tên bảng chứa `fact_`, ví dụ `fact_phu_cap`, `fact_qua_trinh_cong_tac`).
   - Tự động sinh câu lệnh truy vấn **ClickHouse** (`DwhNhanvien`) theo `entity_id` (`ma_nhan_vien`), hỗ trợ `LEFT JOIN` chính bảng `dim_nhan_su` để lấy thông tin & URL chữ ký Giám đốc (`ho_ten_giam_doc`, `chu_ky_giam_doc`).
   - Tự động thay thế giá trị rỗng/`None` bằng `default_value` từ bảng cấu hình (và tự sinh 1 dòng mặc định nếu bảng Fact không có bản ghi).

2. **Tầng phân tích Template (`Tools/parser_engine.py`)**:
   - Đọc trực tiếp các file `word/*.xml` trong gói nén `.docx` (tránh lỗi `NoneType` của `docxtpl` trên macOS).
   - Loại bỏ toàn bộ thẻ XML rác do MS Word chèn xen kẽ vào thẻ Jinja2, sau đó phân tích bằng **Jinja2 AST** để trích xuất chính xác tất cả biến đơn và biến lồng nhau (ví dụ `item.ten_phu_cap`).

3. **Tầng Render Word (`render_engine.py`)**:
   - **Làm sạch & chuẩn hóa XML (`fix_template_xml`)**:
     - Gom các thẻ Jinja2 bị Word cắt mảnh bởi thẻ XML (`<w:t>`, `<w:rPr>`).
     - Tái cấu trúc vòng lặp `{% tr for ... %}` / `{% tr endfor %}` đặt trong cùng một hàng `<w:tr>` bằng cách đưa `{% for %}` / `{% endfor %}` ra ngoài `<w:tr>`, giúp sinh đúng `N` dòng trong bảng.
     - Chuẩn hóa khoảng trắng cho thẻ loop nhiều dòng để tương thích với `docxtpl`.
   - **Phòng thủ lỗi & Tùy biến (`SafeUndefined`, `format_money`)**: Không văng lỗi `UndefinedError` khi thiếu key; hỗ trợ filter định dạng tiền tệ (`1500000` → `1.500.000`).
   - **Nhúng ảnh chữ ký S3**: Tải ảnh chữ ký từ URL (`chu_ky_giam_doc`) qua HTTP và chèn `InlineImage` vào văn bản.

4. **Tầng Xuất PDF & Quản lý vòng đời file (`pdf_engine.py`, `document_service.py`)**:
   - Tự động chọn engine xuất PDF theo hệ điều hành: dùng `docx2pdf` (MS Word Native) trên **Windows / macOS** và `LibreOffice --headless` trên **Linux**.
   - Tự động đặt tên file đầu ra (`{entity_id}_{template_name}_{ddmmyyyy}`) và dọn dẹp các file `.docx` tạm tồn tại quá 60 phút (`cleanup_old_files`).

---

## 3. Cấu trúc thư mục

```text
Data2_VTIT/
├── main.py                  # Điểm chạy tích hợp End-to-End (Extract -> Render -> PDF)
├── ExtractData.py           # Kết nối PostgreSQL & ClickHouse, sinh query động trả về data_dict
├── document_service.py      # API điều phối sinh Word/PDF và dọn dẹp file tạm
├── render_engine.py         # Tiền xử lý XML template, nhúng chữ ký S3, render docxtpl/Jinja2
├── pdf_engine.py            # Chuyển đổi .docx sang .pdf đa nền tảng (docx2pdf / LibreOffice)
├── Tools/
│   └── parser_engine.py     # Trình bóc tách placeholder từ .docx bằng Jinja2 AST
├── Templates/               # Thư mục chứa các biểu mẫu Word (.docx)
│   ├── bieu_mau_1.docx      # Mẫu thông tin nhân sự & chế độ thử việc
│   ├── bieu_mau_2.docx      # Mẫu giấy xác nhận mức lương và phụ cấp (bảng 1-N)
│   └── bieu_mau_3.docx      # Mẫu hồ sơ tóm tắt nhân sự / CV (bảng 1-N)
├── Images/                  # Ảnh mẫu (ví dụ: chu_ky_mau.jpg)
└── Generated/               # Thư mục lưu file .docx và .pdf đầu ra
```

---

## 4. Yêu cầu môi trường & Cài đặt

### Yêu cầu hệ thống
- **Python 3.10+**
- **PostgreSQL** (lưu bảng cấu hình `mapping_configs`)
- **ClickHouse** (Data Warehouse lưu các bảng `dim_*` và `fact_*`)
- **Trình xuất PDF**:
  - Windows / macOS: Đã cài đặt **Microsoft Word** (dùng với `docx2pdf`).
  - Linux Server: Đã cài đặt **LibreOffice** (`libreoffice --headless`).

### Cài đặt thư viện Python

```bash
pip install python-dotenv psycopg2-binary clickhouse-connect python-docx docxtpl Jinja2 requests docx2pdf
```

### Cấu hình biến môi trường (`.env`)

Tạo file `.env` tại thư mục gốc `Data2_VTIT/` với các thông số kết nối phù hợp:

```env
HOST=localhost

# PostgreSQL (App Config DB)
POSTGRES_PORT=5432
POSTGRES_DB=app_db
POSTGRES_USER=postgres
POSTGRES_PASSWORD=12345

# ClickHouse (Data Warehouse)
CLICKHOUSE_PORT=8124
CLICKHOUSE_USER=default
CLICKHOUSE_PASSWORD=
CLICKHOUSE_DATABASE=DwhNhanvien

# Tham số chạy thử
TEST_TEMPLATE_ID=a0eebc99-9c0b-4ef8-bb6d-6bb9bd380a11
TEST_ENTITY_ID=NV0004
```

### Cấu trúc dữ liệu yêu cầu

- **PostgreSQL (`mapping_configs`)**: Cần có các cột `template_id`, `placeholder`, `dwh_table`, `dwh_column`, `default_value`.
- **ClickHouse (`DwhNhanvien`)**:
  - Bảng Dimension (ví dụ `dim_nhan_su`): chứa khóa `ma_nhan_vien`, `ma_giam_doc`, `ho_ten`, `url_chu_ky` và các cột thông tin nhân sự.
  - Các bảng Fact (tên bắt đầu/chứa `fact_`, ví dụ `fact_phu_cap`, `fact_qua_trinh_cong_tac`): chứa khóa `ma_nhan_vien` để truy vấn danh sách 1-N.

---

## 5. Hướng dẫn chạy

### Chạy luồng tích hợp đầy đủ (DWH → Word → PDF)
Mở terminal tại thư mục `Data2_VTIT/` và chạy:

```bash
python main.py
```
Kết quả `.docx` và `.pdf` sẽ được lưu tại thư mục `Generated/` theo định dạng `{entity_id}_{template_name}_{ddmmyyyy}.pdf`.

### Chạy kiểm thử từng module độc lập

- **Kiểm tra trích xuất dữ liệu từ PostgreSQL & ClickHouse**:
  ```bash
  python ExtractData.py
  ```
- **Kiểm tra chuyển đổi Word sang PDF**:
  ```bash
  python pdf_engine.py
  ```
- **Sử dụng như một module trong Backend**:
  ```python
  from ExtractData import get_exact_data_for_template
  from document_service import generate_custom_document

  data_dict = get_exact_data_for_template(template_id, entity_id)
  result = generate_custom_document("Templates/bieu_mau_3.docx", data_dict, "NV0005_bieu_mau_3")
  ```

---

## 6. Quy ước thiết kế biểu mẫu Word (`.docx`)

Người dùng có thể tự soạn thảo file Word theo cú pháp Jinja2 sau:
- **Trường dữ liệu đơn**: `{{ ho_ten }}`, `{{ phong_ban }}`, `{{ ngay_sinh }}`
- **Định dạng tiền tệ**: `{{ luong_co_ban | format_money }}`
- **Điều kiện logic**: `{% if la_nhan_vien_chinh_thuc == True %}Nhân viên chính thức{% else %}Đang thử việc{% endif %}`
- **Bảng động 1-N**: Đặt thẻ `{% tr for item in fact_phu_cap %}` ... `{% tr endfor %}` trong hàng dữ liệu của bảng Word (hỗ trợ cả trường hợp cùng 1 hàng hoặc 2 hàng tách biệt).
- **Chữ ký điện tử (S3 URL)**: `{{ chu_ky_giam_doc }}`
