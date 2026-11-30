import os
import zipfile
import re
from jinja2 import Environment, nodes

def extract_advanced_placeholders(file_path):
    """
    Hàm bóc tách placeholder ĐỘC LẬP HOÀN TOÀN khỏi docxtpl.
    Giải quyết dứt điểm 100% lỗi NoneType trên Mac và lỗi XML rác của Word.
    """
    try:
        xml_src = ""
        
        # 1. Đọc trực tiếp mã XML từ file Word (né lỗi NoneType của docxtpl)
        with zipfile.ZipFile(file_path, 'r') as z:
            for filename in z.namelist():
                if filename.startswith('word/') and filename.endswith('.xml'):
                    xml_src += z.read(filename).decode('utf-8') + "\n"
        
        # 2. THANH TẨY XML: Xóa sạch mọi thẻ <...>, chỉ giữ lại text thuần túy
        # Ví dụ: {<w:t>% for pc in list %</w:t>} -> biến thành {% for pc in list %}
        clean_text = re.sub(r'<[^>]+>', '', xml_src)
        
        # 3. Dịch đoạn text sạch thành cây AST và bóc tách biến lồng nhau
        env = Environment()
        ast = env.parse(clean_text)
        
        variables = set()
        
        def find_vars(node, current_path=""):
            if isinstance(node, nodes.Name):
                full_var = f"{node.name}.{current_path}" if current_path else node.name
                variables.add(full_var)
            elif isinstance(node, nodes.Getattr):
                new_path = f"{node.attr}.{current_path}" if current_path else node.attr
                find_vars(node.node, new_path)
            else:
                for child in node.iter_child_nodes():
                    find_vars(child)
        
        find_vars(ast)
        return sorted(list(variables))
        
    except zipfile.BadZipFile:
        print(f" LỖI: File {os.path.basename(file_path)} không phải là file Word hợp lệ.")
        return []
    except Exception as e:
        print(f" LỖI HỆ THỐNG: {e}")
        return []

# ==========================================
# TEST THỬ KẾT QUẢ VỚI BIỂU MẪU MỚI NHẤT
# ==========================================
if __name__ == "__main__":
    template_dir = "Templates"
    
    file_moi_nhat = os.path.join(template_dir, "bieu_mau_nhan_su_v2.docx")
    
    print("\n--- KẾT QUẢ BÓC TÁCH AST ---")
    print(f"Biểu mẫu v2:\n   {extract_advanced_placeholders(file_moi_nhat)}\n")