
import json
import time
from pathlib import Path
from typing import Literal

from ollama import Client
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string
from pydantic import BaseModel


# ==================================================
# 1. CONFIGURATION
# ==================================================

MODEL = "medgemma2"
OLLAMA_HOST = "http://127.0.0.1:11434"

PPTX_JSON = "pptx_extract.json"
INPUT_XLSX = "excel.xlsx"
OUTPUT_XLSX = "output.xlsx"
OUTPUT_JSON = "mapping_result.json"

TARGET_ROW = 7

START_COLUMN = "A"
END_COLUMN = "HQ"

SHOW_THINKING = True
WRITE_EXCEL = True

NUM_CTX = 16384

client = Client(
    host=OLLAMA_HOST,
    timeout=600
)


# ==================================================
# 2. OUTPUT SCHEMA
# ==================================================

class ExtractionResult(BaseModel):

    status: Literal[
        "found",
        "not_found",
        "ambiguous"
    ]

    value: str | int | float | None
    evidence: str | None
    source: str | None


# ==================================================
# 3. SYSTEM PROMPT
# ==================================================

SYSTEM_PROMPT = """
Bạn là hệ thống trích xuất thông tin từ tài liệu.

Nhiệm vụ:
Tìm duy nhất một trường thông tin được yêu cầu
trong dữ liệu nguồn JSON.

Quy tắc:

1. Đọc và phân tích dữ liệu nguồn.
2. Xác định thông tin phù hợp với tên trường.
5. Nếu tìm thấy, status = found.
6. Nếu không tìm thấy, status = not_found.
7. Nếu thông tin không rõ ràng hoặc mâu thuẫn,
   status = ambiguous.
8. Nếu status khác found, value phải là null.
9. Evidence là nội dung gốc hỗ trợ kết quả.
10. Source là vị trí thông tin trong tài lieu.
12. Chỉ trả về kết quả theo JSON Schema.
"""


# ==================================================
# 4. LOAD PPTX JSON
# ==================================================

with open(PPTX_JSON, "r", encoding="utf-8") as f:
    source_data = json.load(f)

document = json.dumps(
    source_data,
    ensure_ascii=False,
    indent=2
)


# ==================================================
# 5. LOAD EXCEL AND EXTRACT FIELD NAMES
# ==================================================

# Nếu output.xlsx đã tồn tại thì tiếp tục từ file đó.
# Nếu chưa tồn tại thì đọc template.xlsx.

if Path(OUTPUT_XLSX).exists():

    wb = load_workbook(OUTPUT_XLSX)

    print(f"[RESUME] Loading {OUTPUT_XLSX}")

else:

    wb = load_workbook(INPUT_XLSX)

    print(f"[NEW] Loading {INPUT_XLSX}")


ws = wb.active

start_col = column_index_from_string(START_COLUMN)
end_col = column_index_from_string(END_COLUMN)

fields = []

for col in range(start_col, end_col + 1):

    header = ws.cell(row=1, column=col)

    if header.value is None:
        continue

    field_name = str(header.value).strip()

    if not field_name:
        continue

    fields.append({
        "column": col,
        "letter": header.column_letter,
        "name": field_name
    })


# ==================================================
# 6. CALL LLM FOR ONE FIELD
# ==================================================

def extract_field(field_name):

    prompt = f"""
DỮ LIỆU NGUỒN:

<document>
{document}
</document>

TRƯỜNG CẦN TÌM:
{field_name}

Hãy tìm giá trị chính xác của trường trên.
"""

    stream = client.chat(

        model=MODEL,

        messages=[
            {
                "role": "system",
                "content": SYSTEM_PROMPT
            },
            {
                "role": "user",
                "content": prompt
            }
        ],

        format=ExtractionResult.model_json_schema(),

        think=SHOW_THINKING,
        stream=True,

        options={
            "temperature": 0.6,
            "num_predict": 2048,
            "num_ctx": NUM_CTX,
            "top_p": 0.95,
            "top_k": 20,
            "repeat_penalty": 1.1
        },

        keep_alive="30m"
    )

    content = ""

    thinking_started = False
    answer_started = False

    for chunk in stream:

        thought = chunk.message.thinking or ""
        answer = chunk.message.content or ""

        # Hiển thị thinking trực tiếp trên terminal.
        # Không tích lũy và không lưu thinking.

        if thought and SHOW_THINKING:

            if not thinking_started:

                print("\n[THINKING]")

                thinking_started = True

            print(
                thought,
                end="",
                flush=True
            )

        # Hiển thị và tích lũy JSON output.

        if answer:

            if not answer_started:

                print("\n\n[ANSWER]")

                answer_started = True

            print(
                answer,
                end="",
                flush=True
            )

            content += answer

    print()

    # Kiểm tra cấu trúc JSON trả về.

    result = ExtractionResult.model_validate_json(
        content
    )

    return result


# ==================================================
# 7. LOAD AND SAVE MAPPING RESULTS
# ==================================================

results = {}

if Path(OUTPUT_JSON).exists():

    with open(OUTPUT_JSON, "r", encoding="utf-8") as f:
        results = json.load(f)

    # Xóa thinking đã lưu từ phiên bản cũ.

    for record in results.values():
        record.pop("thinking", None)


def save_results():

    temp_path = Path(OUTPUT_JSON + ".tmp")

    temp_path.write_text(

        json.dumps(
            results,
            ensure_ascii=False,
            indent=2
        ),

        encoding="utf-8"
    )

    temp_path.replace(OUTPUT_JSON)


def save_excel():

    # Lưu qua file tạm để hạn chế nguy cơ
    # hỏng output.xlsx khi chương trình bị dừng.

    output_path = Path(OUTPUT_XLSX)

    temp_path = output_path.with_name(
        output_path.stem + ".tmp.xlsx"
    )

    wb.save(temp_path)

    temp_path.replace(output_path)


save_results()


# ==================================================
# 8. MAIN LOOP
# ==================================================

print("=" * 60)

print(f"Model        : {MODEL}")
print(f"Source       : {PPTX_JSON}")
print(f"Input Excel  : {INPUT_XLSX}")
print(f"Output Excel : {OUTPUT_XLSX}")
print(f"Target row   : {TARGET_ROW}")
print(f"Start column : {START_COLUMN}")
print(f"End column   : {END_COLUMN}")
print(f"Total fields : {len(fields)}")
print(f"Thinking     : {SHOW_THINKING}")
print(f"Write Excel  : {WRITE_EXCEL}")

print("=" * 60)


for index, field in enumerate(fields, start=1):

    cell = ws.cell(
        row=TARGET_ROW,
        column=field["column"]
    )

    coordinate = cell.coordinate
    field_name = field["name"]

    print("\n" + "=" * 60)

    print(
        f"[{index}/{len(fields)}] "
        f"{coordinate} - {field_name}"
    )

    print("=" * 60)

    # Bỏ qua ô đã có dữ liệu.

    if cell.value is not None:

        print("[SKIP] Cell already contains data")
        print(f"[VALUE] {cell.value}")

        continue

    start_time = time.perf_counter()

    written = False

    try:

        # ------------------------------------------
        # Gọi LLM tìm thông tin cho một ô
        # ------------------------------------------

        result = extract_field(field_name)

        duration = round(
            time.perf_counter() - start_time,
            2
        )

        # ------------------------------------------
        # Lưu kết quả mapping trước khi ghi Excel
        # ------------------------------------------

        results[coordinate] = {
            "field": field_name,
            "status": result.status,
            "value": result.value,
            "evidence": result.evidence,
            "source": result.source,
            "written": False,
            "duration_seconds": duration
        }

        save_results()

        # ------------------------------------------
        # Ghi trực tiếp kết quả vào Excel
        # ------------------------------------------

        if (
            WRITE_EXCEL
            and result.status == "found"
            and result.value is not None
            and (
                not isinstance(result.value, str)
                or result.value.strip()
            )
        ):

            cell.value = result.value

            # Không diễn giải chuỗi thành công thức.

            if isinstance(result.value, str):

                cell.data_type = "s"

            # Lưu Excel ngay sau khi điền một ô.

            try:

                save_excel()

            except Exception:

                # Hoàn tác ô trong RAM nếu lưu thất bại.

                cell.value = None

                raise

            written = True

            print(
                f"\n[WRITE] {coordinate} = "
                f"{result.value}"
            )

            print(f"[SAVED] {OUTPUT_XLSX}")

        else:

            print("\n[SKIP WRITE] No valid value or writing disabled")

        # ------------------------------------------
        # Cập nhật trạng thái ghi Excel
        # ------------------------------------------

        results[coordinate]["written"] = written

        save_results()

        # ------------------------------------------
        # Hiển thị kết quả
        # ------------------------------------------

        print(f"[STATUS]   {result.status}")
        print(f"[VALUE]    {result.value}")
        print(f"[EVIDENCE] {result.evidence}")
        print(f"[SOURCE]   {result.source}")
        print(f"[WRITTEN]  {written}")
        print(f"[TIME]     {duration}s")

    except KeyboardInterrupt:

        print("\n[STOP] Process interrupted by user")

        break

    except Exception as error:

        duration = round(
            time.perf_counter() - start_time,
            2
        )

        print(f"\n[ERROR] {coordinate}: {error}")

        # Giữ lại kết quả trích xuất nếu đã có.

        record = results.get(coordinate, {})

        record.update({
            "field": field_name,
            "status": "error",
            "error": str(error),
            "written": written,
            "duration_seconds": duration
        })

        results[coordinate] = record

        save_results()


# ==================================================
# 9. FINISH
# ==================================================

if WRITE_EXCEL:

    save_excel()

save_results()

print("\n" + "=" * 60)

print("PROCESS FINISHED")

print(f"JSON result  : {OUTPUT_JSON}")

if WRITE_EXCEL:

    print(f"Excel result : {OUTPUT_XLSX}")

print("=" * 60)

