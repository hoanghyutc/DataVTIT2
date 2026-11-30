import os
import json
import psycopg2
from psycopg2.extras import RealDictCursor
import clickhouse_connect
from dotenv import load_dotenv

load_dotenv()

def get_exact_data_for_template(
    template_id: str, 
    entity_id: str, 
    pg_config: dict = None, 
    ch_config: dict = None
) -> dict:
    if pg_config is None:
        pg_config = {
            "host": os.getenv("HOST", "localhost"),
            "port": int(os.getenv("POSTGRES_PORT", 5432)),
            "database": os.getenv("POSTGRES_DB", "app_db"),
            "user": os.getenv("POSTGRES_USER", "postgres"),
            "password": os.getenv("POSTGRES_PASSWORD", "12345")
        }

    if ch_config is None:
        ch_config = {
            "host": os.getenv("HOST", "localhost"),
            "port": int(os.getenv("CLICKHOUSE_PORT", 8124)),
            "username": os.getenv("CLICKHOUSE_USER", "default"),
            "password": os.getenv("CLICKHOUSE_PASSWORD", ""),
            "database": os.getenv("CLICKHOUSE_DATABASE", "DwhNhanvien")
        }

    pg_conn = psycopg2.connect(**pg_config)
    ch_client = clickhouse_connect.get_client(**ch_config)

    try:
        cursor = pg_conn.cursor(cursor_factory=RealDictCursor)

        cursor.execute("""
            SELECT placeholder, dwh_table, dwh_column, default_value 
            FROM mapping_configs 
            WHERE template_id = %s
        """, (template_id,))
        
        mappings = cursor.fetchall()
        cursor.close()

        if not mappings:
            raise ValueError(f"Template {template_id} chưa được cấu hình mapping.")

        table_columns_map = {}
        tag_lookup = {}

        for m in mappings:
            tbl = m['dwh_table']
            col = m['dwh_column']
            tag = m['placeholder']

            if tbl not in table_columns_map:
                table_columns_map[tbl] = set()
            
            table_columns_map[tbl].add((col, tag))

            tag_lookup[f"{tbl}.{tag}"] = {
                'col': col,
                'default': m['default_value']
            }

        data_dict = {}

        for table_name, col_tag_pairs in table_columns_map.items():
            is_fact_table = "fact_" in table_name.lower()

            if is_fact_table:
                cols_str = ", ".join(set([col for col, tag in col_tag_pairs]))
                query = f"SELECT {cols_str} FROM {table_name} WHERE ma_nhan_vien = '{entity_id}'"
                
                print(f"🔍 Executing Fact Query (1-N): {query}")
                result = ch_client.query(query)

                list_key = table_name.split('.')[-1]
                list_data = []

                if result.result_rows:
                    col_names = result.column_names
                    for row in result.result_rows:
                        item = {}
                        row_dict = dict(zip(col_names, row))
                        for col, tag in col_tag_pairs:
                            val = row_dict.get(col)
                            val_str = str(val).strip() if val is not None else ""
                            default_val = tag_lookup[f"{table_name}.{tag}"]['default']
                            item[tag] = val_str if val_str != "" else default_val
                        list_data.append(item)
                else:
                    # Tự động gán 1 dòng mặc định từ mapping_configs khi không có bản ghi nào
                    default_item = {}
                    for col, tag in col_tag_pairs:
                        default_item[tag] = tag_lookup[f"{table_name}.{tag}"]['default']
                    list_data.append(default_item)

                data_dict[list_key] = list_data

            else:
                # Xử lý bảng dim_nhan_su: Lấy thông tin cá nhân + Thông tin Giám đốc (họ tên, chữ ký)
                select_clauses = []
                for col, tag in col_tag_pairs:
                    if tag == "chu_ky_giam_doc":
                        select_clauses.append(f"g.url_chu_ky AS {tag}")
                    elif tag == "ho_ten_giam_doc":
                        select_clauses.append(f"g.ho_ten AS {tag}")
                    else:
                        select_clauses.append(f"e.{col} AS {tag}")

                select_str = ", ".join(select_clauses)
                query = f"""
                    SELECT {select_str}
                    FROM {table_name} AS e
                    LEFT JOIN {table_name} AS g ON e.ma_giam_doc = g.ma_nhan_vien
                    WHERE e.ma_nhan_vien = '{entity_id}'
                    LIMIT 1
                """
                
                print(f"🔍 Executing Dim Query (Lấy dữ liệu nhân viên + Giám đốc): {query}")
                result = ch_client.query(query)

                if result.result_rows:
                    row = result.result_rows[0]
                    col_names = result.column_names

                    for tag_name, val in zip(col_names, row):
                        val_str = str(val).strip() if val is not None else ""
                        default_val = tag_lookup[f"{table_name}.{tag_name}"]['default']
                        data_dict[tag_name] = val_str if val_str != "" else default_val
                else:
                    for col, tag in col_tag_pairs:
                        data_dict[tag] = tag_lookup[f"{table_name}.{tag}"]['default']

        return data_dict

    finally:
        pg_conn.close()


if __name__ == "__main__":
    TEST_TEMPLATE_ID = os.getenv("TEST_TEMPLATE_ID", "a0eebc99-9c0b-4ef8-bb6d-6bb9bd380a11")
    TEST_ENTITY_ID = os.getenv("TEST_ENTITY_ID", "NV0004")

    print("==================================================")
    print("🚀 Bắt đầu lấy data_dict cho biểu mẫu...")
    print("==================================================")

    try:
        result_data = get_exact_data_for_template(
            template_id=TEST_TEMPLATE_ID,
            entity_id=TEST_ENTITY_ID
        )

        print("\n==================================================")
        print("✅ KẾT QUẢ DATA_DICT TRẢ VỀ CHO RENDER ENGINE:")
        print("==================================================")
        print(json.dumps(result_data, indent=4, ensure_ascii=False))

    except Exception as err:
        print(f"\n❌ Lỗi khi thực thi test: {err}")