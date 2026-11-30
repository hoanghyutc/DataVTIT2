import os
import time
from render_engine import render_document
from pdf_engine import convert_to_pdf

# ==========================================
# TASK 11: HÀM TỰ ĐỘNG DỌN RÁC
# ==========================================
def cleanup_old_files(directory="Generated", max_age_minutes=60):
    """Xóa các file tạm (.docx) đã tồn tại quá 60 phút để giải phóng Server"""
    if not os.path.exists(directory):
        return
        
    now = time.time()
    cutoff_time = now - (max_age_minutes * 60)
    
    for filename in os.listdir(directory):
        file_path = os.path.join(directory, filename)
        if os.path.isfile(file_path) and filename.endswith('.docx'):
            if os.path.getmtime(file_path) < cutoff_time:
                os.remove(file_path)
                print(f"🧹 [Garbage Collector] Đã dọn file rác: {filename}")

# ==========================================
# TASK 12: MODULE API ĐỂ BÀN GIAO CHO BACKEND
# ==========================================
def generate_custom_document(template_path, data_dict, output_filename):
    """
    Hàm API trung tâm. Backend của Huy chỉ cần gọi hàm này và truyền Data vào.
    """
    # Task 10: Tự động tạo thư mục lưu trữ nếu chưa có
    os.makedirs("Generated", exist_ok=True)
    
    # Task 11: Tự động quy hoạch tên file
    output_word = f"Generated/{output_filename}.docx"
    output_pdf = f"Generated/{output_filename}.pdf"

    print(f"\n🚀 [Core Engine] Đang xử lý tài liệu: {output_filename}...")

    # 1. Render Word (Đã bao gồm bẫy lỗi Task 9 và dọn XML Task 8)
    is_rendered = render_document(template_path, data_dict, output_word)
    if not is_rendered:
        return {"status": "error", "message": "Lỗi khi bơm dữ liệu vào Word"}

    # 2. Xuất PDF (Task 7)
    is_pdf = convert_to_pdf(output_word, output_pdf)
    if not is_pdf:
        return {"status": "error", "message": "Lỗi khi chuyển đổi sang PDF"}
    
    # 3. Kích hoạt dọn rác (Task 11)
    cleanup_old_files()

    print(f" [Core Engine] Hoàn tất mỹ mãn: {output_pdf}")
    return {
        "status": "success", 
        "pdf_path": output_pdf, 
        "word_path": output_word
    }