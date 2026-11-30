import os
import platform
import subprocess

def convert_to_pdf(input_docx, output_pdf=None):
    """
    Module chuyển đổi Word sang PDF thông minh.
    Tự động nhận diện Hệ điều hành để chọn Engine xuất file tốt nhất.
    """
    if not os.path.exists(input_docx):
        print(f" LỖI: Không tìm thấy file gốc -> {input_docx}")
        return False

    # Nếu không truyền tên file output, tự động đổi đuôi .docx thành .pdf
    if output_pdf is None:
        output_pdf = input_docx.replace(".docx", ".pdf")

    system_os = platform.system()

    try:
        # Nếu đang chạy trên máy tính cá nhân (Mac/Windows) -> Dùng MS Word Native
        if system_os in ["Windows", "Darwin"]: # Darwin chính là macOS
            print(" [PDF Engine] Đang dùng Native MS Word (docx2pdf) để xuất file...")
            from docx2pdf import convert
            convert(input_docx, output_pdf)
            
        # Nếu đang chạy trên Server (Linux) -> Dùng LibreOffice
        else:
            print(" [PDF Engine] Đang dùng LibreOffice (Headless) để xuất file...")
            output_dir = os.path.dirname(output_pdf)
            command = [
                "libreoffice", "--headless", "--convert-to", "pdf",
                input_docx, "--outdir", output_dir
            ]
            subprocess.run(command, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)

        print(f" HOÀN TẤT: Đã xuất file PDF tại -> {output_pdf}")
        return True

    except Exception as e:
        print(f" LỖI ENGINE PDF: {e}")
        return False

# ==========================================
# TEST CHẠY THỬ MODULE ĐỘC LẬP
# ==========================================
if __name__ == "__main__":
    # Test thử với một file Word đã sinh ra ở Task trước
    test_word_file = "Generated/hop_dong_lao_dong_FINAL.docx"
    test_pdf_file = "Generated/hop_dong_lao_dong_FINAL.pdf"
    
    print("\n--- BẮT ĐẦU CHUYỂN ĐỔI PDF ---")
    convert_to_pdf(test_word_file, test_pdf_file)