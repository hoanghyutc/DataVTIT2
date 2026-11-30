from dotenv import load_dotenv
load_dotenv() 

import os
from datetime import datetime
from ExtractData import get_exact_data_for_template
from document_service import generate_custom_document

def run_system_integration_test():
    print("\n" + "="*50)
    print(" BẮT ĐẦU QUY TRÌNH TỰ ĐỘNG HÓA BIỂU MẪU ĐỘNG")
    print("="*50)

    # 1. Thông số đầu vào
    template_id = os.getenv("TEST_TEMPLATE_ID", "a0eebc99-9c0b-4ef8-bb6d-6bb9bd380a11")
    entity_id = "NV0005"  
    template_file = "Templates/bieu_mau_3.docx"

    # ==========================================
    # TASK 11: TỰ ĐỘNG ĐẶT TÊN FILE KHI XUẤT
    # ==========================================
    template_name = os.path.splitext(os.path.basename(template_file))[0]
    date_str = datetime.now().strftime("%d%m%Y")
    output_name = f"{entity_id}_{template_name}_{date_str}"
    # ==========================================

    print(f"\n🚀 Đang xử lý: {entity_id} | File xuất: {output_name}.pdf")

    print("\n [1] Đang gọi API truy xuất DWH và Postgres...")
    try:
        # Gọi thẳng data từ Huy, KHÔNG can thiệp, KHÔNG hard-code
        data_dict = get_exact_data_for_template(template_id, entity_id)
        print(f"   -> Lấy thành công dữ liệu cho: {data_dict.get('ho_ten', entity_id)}")
    except Exception as e:
        print(f" Lỗi tầng DWH: {e}")
        return

    print("\n [2] Đang gọi Core Engine xử lý Word & PDF...")
    result = generate_custom_document(template_file, data_dict, output_name)
    
    if result.get("status") == "success":
        print("\n" + "="*50)
        print(" TÍCH HỢP HỆ THỐNG THÀNH CÔNG 100%!")
        print("="*50)

if __name__ == "__main__":
    run_system_integration_test()