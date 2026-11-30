import os
import re
import copy
import zipfile
import shutil
import docx
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import jinja2
from docxtpl import DocxTemplate, InlineImage
from docx.shared import Mm
import requests
from io import BytesIO


def transform_table_data(raw_db_list, mapping_keys):
    """
    (Task 6) Biến đổi dữ liệu thô (List of Tuples) từ ClickHouse DB
    thành dạng List of Dictionaries để đổ vào bảng Word.
    """
    formatted_list = []
    for row in raw_db_list:
        row_dict = dict(zip(mapping_keys, row))
        formatted_list.append(row_dict)
    return formatted_list


def _clean_fragmented_jinja_tags(xml):
    """
    Word hay chèn thẻ XML vào giữa tag Jinja (VD: {<w:rPr>...</w:rPr>{ biến thành {{).
    Hàm này gom lại cho nguyên vẹn.
    """
    # Xóa XML tags chen giữa { và { hoặc { và %
    xml = re.sub(
        r'({[%{])(<[^>]*>)+([%}])',
        r'\1\3',
        xml
    )

    # Xóa XML tags (</w:t>...<w:t>) nằm giữa nội dung tag Jinja
    def strip_inner_xml(m):
        return re.sub(r'</w:t>.*?(<w:t>|<w:t [^>]*>)', '', m.group(0), flags=re.DOTALL)

    xml = re.sub(
        r'\{%(?:(?!%\}).)*|{{(?:(?!}}).)*',
        strip_inner_xml,
        xml,
        flags=re.DOTALL
    )
    return xml


def _restructure_tr_loops(xml):
    """
    ✅ FIX CHÍNH: Xử lý {%tr for %} / {%tr endfor %} nằm trong CÙNG 1 hàng <w:tr>.

    Vấn đề: docxtpl yêu cầu {%tr for%} và {%tr endfor%} ở 2 hàng riêng.
    Template đặt cả 2 trong 1 hàng → docxtpl không xử lý được → Jinja2 lỗi.

    Giải pháp: Di chuyển {% for %} ra TRƯỚC <w:tr> và {% endfor %} ra SAU </w:tr>.
    Khi Jinja2 render, nó sẽ lặp toàn bộ <w:tr>...</w:tr> → tạo đúng N hàng.

    Trước:
        <w:tr>
          <w:p>{% tr for item in list %}</w:p>
          <w:p>{{ loop.index }}</w:p>
          <w:p>{{ item.name }}</w:p>
          <w:p>{% tr endfor %}</w:p>
        </w:tr>

    Sau:
        {% for item in list %}
        <w:tr>
          <w:p>{{ loop.index }}</w:p>
          <w:p>{{ item.name }}</w:p>
        </w:tr>
        {% endfor %}
    """
    # Pattern khớp từng <w:tr>...</w:tr> (không lồng nhau)
    tr_pattern = r'<w:tr[ >](?:(?!<w:tr[ >]).)*</w:tr>'

    def process_tr(m):
        tr_xml = m.group(0)

        # Kiểm tra hàng này có cả for lẫn endfor không
        for_match = re.search(r'\{%-?\s*tr\s+for\s+(.*?)\s*%\}', tr_xml)
        endfor_match = re.search(r'\{%-?\s*tr\s+endfor\s*-?%\}', tr_xml)

        if not for_match or not endfor_match:
            return tr_xml  # Không phải hàng loop → giữ nguyên

        for_expr = for_match.group(1)  # VD: "item in danh_sach_phu_cap"

        # ── Chỉ xóa TAG TEXT — KHÔNG xóa <w:p> ─────────────────────
        # Lý do: tag có thể nằm CHUNG <w:p> với placeholder dữ liệu
        # VD: <w:p>{{ item.mo_ta_cong_viec }}{% tr endfor %}</w:p>
        #     Nếu xóa <w:p> → mất luôn {{ item.mo_ta_cong_viec }}!
        # Giải pháp: chỉ xóa đoạn text tag, giữ mọi thứ khác nguyên.
        tr_xml = re.sub(r'\{%-?\s*tr\s+for\s+[^%]*%\}\s*', '', tr_xml)
        tr_xml = re.sub(r'\s*\{%-?\s*tr\s+endfor\s*-?%\}', '', tr_xml)

        # Đặt {% for %} TRƯỚC <w:tr> và {% endfor %} SAU </w:tr>
        return '{%% for %s %%}%s{%% endfor %%}' % (for_expr, tr_xml)

    return re.sub(tr_pattern, process_tr, xml, flags=re.DOTALL)


def _fix_separate_row_tr_tags(xml):
    """
    Xử lý {%tr for%} / {%tr endfor%} nằm ở 2 hàng RIÊNG BIỆT (đúng chuẩn docxtpl).
    Chỉ cần fix spacing: '{% tr for' → '{%tr for' để docxtpl.patch_xml() nhận ra.
    """
    xml = re.sub(r'\{%-?\s+tr\s+', '{%tr ', xml)
    return xml


def fix_template_xml(template_path, output_path):
    """
    Fix toàn bộ cú pháp Jinja trong XML template Word.

    Quy trình 3 bước:
    1. Gom mảnh vỡ XML trong tag Jinja (do Word chèn thẻ format).
    2. Tách {%tr for%}/{%tr endfor%} ra ngoài <w:tr> nếu chúng cùng 1 hàng.
    3. Fix spacing cho tag ở 2 hàng riêng (để docxtpl xử lý).
    """
    shutil.copy2(template_path, output_path)

    with zipfile.ZipFile(output_path, 'r') as zin:
        file_contents = {name: zin.read(name) for name in zin.namelist()}

    # Patch tất cả XML parts (document + headers + footers)
    xml_parts = [n for n in file_contents if n.startswith('word/') and n.endswith('.xml')]

    for part_name in xml_parts:
        xml = file_contents[part_name].decode('utf-8')
        original = xml

        xml = _clean_fragmented_jinja_tags(xml)
        xml = _restructure_tr_loops(xml)
        xml = _fix_separate_row_tr_tags(xml)

        if xml != original:
            file_contents[part_name] = xml.encode('utf-8')

    with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zout:
        for name, data in file_contents.items():
            zout.writestr(name, data)

    print("   Đã fix cú pháp tag Jinja trong XML template.")


def add_table_row(table, values, template_row=None):
    """
    Thêm 1 hàng mới vào cuối bảng với các giá trị cho trước.
    Clone định dạng từ template_row nếu có.
    """
    if template_row is not None:
        new_tr = copy.deepcopy(template_row._tr)
        table._tbl.append(new_tr)
        new_row = table.rows[-1]
        for i, cell in enumerate(new_row.cells):
            if i < len(values):
                for p in cell.paragraphs:
                    for run in p.runs:
                        run.text = ''
                if cell.paragraphs and cell.paragraphs[0].runs:
                    cell.paragraphs[0].runs[0].text = str(values[i])
                else:
                    cell.paragraphs[0].add_run(str(values[i]))
    else:
        new_row = table.add_row()
        for i, val in enumerate(values):
            if i < len(new_row.cells):
                new_row.cells[i].text = str(val)
    return new_row

# ==========================================
# TASK 9: LỚP PHÒNG THỦ BẪY LỖI NULL/MISSING
# ==========================================
class SafeUndefined(jinja2.Undefined):
    """
    Nếu trong Word có placeholder nhưng data_dict không có key tương ứng (bị thiếu),
    Jinja2 sẽ tự động gọi class này thay vì văng lỗi UndefinedError.
    Hàm __str__ sẽ quyết định in ra cái gì trên file Word (ở đây là in ra chuỗi rỗng).
    """
    def __str__(self):
        return "" 
        # Mẹo: Nếu muốn Word hiện chữ báo lỗi cho người dùng dễ check, 
        # bạn có thể đổi thành return "___" hoặc return "[Thiếu dữ liệu]"

def format_money(value):
    """Hàm định dạng tiền tệ (VD: 1500000 -> 1.500.000)"""
    try:
        if value is None:
            return "0"
        return f"{int(str(value).replace('.', '').replace(',', '')):,.0f}".replace(",", ".")
    except Exception:
        return str(value)

def render_document(template_path, data_dict, output_path):
    if data_dict is None: data_dict = {} 
    temp_fixed = template_path + ".fixed.docx"

    try:
        fix_template_xml(template_path, temp_fixed)
        doc = DocxTemplate(temp_fixed)

        # ==========================================
        # XỬ LÝ CHỮ KÝ TỪ LINK S3 (KHỚP VỚI CODE CỦA HUY)
        # ==========================================
        # Huy đang nhét link S3 thẳng vào biến 'chu_ky_giam_doc'
        link_s3 = data_dict.get('chu_ky_giam_doc') 
        
        # Kiểm tra xem có link không và link có hợp lệ bắt đầu bằng "http" không
        if link_s3 and isinstance(link_s3, str) and link_s3.startswith("http"):
            try:
                print(f"🔄 Đang tải chữ ký từ S3: {link_s3}")
                response = requests.get(link_s3, timeout=5)
                if response.status_code == 200:
                    image_stream = BytesIO(response.content)
                    # Gán đè bức ảnh lên chính biến đó
                    data_dict['chu_ky_giam_doc'] = InlineImage(doc, image_stream, width=Mm(40))
                else:
                    data_dict['chu_ky_giam_doc'] = "" # Link lỗi thì để trống
            except Exception as e:
                print(f"  ⚠️ CẢNH BÁO: Không thể tải chữ ký: {e}")
                data_dict['chu_ky_giam_doc'] = ""
        else:
            # Nếu Huy trả về None hoặc chuỗi rỗng
            data_dict['chu_ky_giam_doc'] = "" 
        # ==========================================

        env = jinja2.Environment(undefined=SafeUndefined)
        env.filters['format_money'] = format_money

        doc.render(data_dict, env)
        doc.save(output_path)

        print(f"  ✅ THÀNH CÔNG: Đã xuất file Word tại -> {output_path}")
        return True

    except Exception as e:
        print(f"  ❌ LỖI RENDER: {e}")
        import traceback
        traceback.print_exc()
        return False

    finally:
        if os.path.exists(temp_fixed):
            os.remove(temp_fixed)