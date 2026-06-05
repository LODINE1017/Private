import io
import requests
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.styles.colors import Color
from openpyxl.drawing.image import Image as XLImage
from flask import Flask, request, jsonify

app = Flask(__name__)


# ═══════════════════════════════════════════════════════
#  工具函数
# ═══════════════════════════════════════════════════════

THIN = Side(border_style='thin')
THIN_BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

def thin_border(left=True, right=True, top=True, bottom=True):
    return Border(
        left=THIN if left else Side(),
        right=THIN if right else Side(),
        top=THIN if top else Side(),
        bottom=THIN if bottom else Side(),
    )

def header_style(cell, text, wrap=True):
    cell.value = text
    cell.font = Font(bold=True, size=10, color=Color(theme=1))
    cell.fill = PatternFill('solid', fgColor=Color(theme=4, tint=0.6))
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=wrap)
    cell.border = thin_border(top=False, bottom=False)


# ═══════════════════════════════════════════════════════
#  阶段一：在内存中构建装箱单模板
# ═══════════════════════════════════════════════════════

def build_template() -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = '패킹리스트'
    ws.sheet_properties.tabColor = 'FF00B050'
    ws.page_setup.orientation = 'portrait'
    ws.page_setup.paperSize = 9  # A4

    # 列宽
    col_widths = {
        'A': 11.25, 'B': 19.875, 'C': 18.892, 'D': 14.717,
        'E': 11.5,  'G': 30.0,   'H': 15.75,  'I': 13.375,
        'J': 13.875,'K': 10.375, 'L': 10.625, 'M': 10.875,
        'P': 11.5,  'Q': 12.0,   'R': 9.0,
    }
    for col, width in col_widths.items():
        ws.column_dimensions[col].width = width

    # 行高
    ws.row_dimensions[1].height = 27.75
    for r in range(2, 114):
        ws.row_dimensions[r].height = 103.0
    for r in range(106, 114):
        ws.row_dimensions[r].height = 77.0
    ws.row_dimensions[114].height = 32.25
    ws.row_dimensions[115].height = 32.25
    ws.row_dimensions[119].height = 19.5
    ws.row_dimensions[120].height = 20.25

    # 第1行：表头
    headers = [
        ('A', 'Marking NO\n마킹 번호'),
        ('B', '제품 URL'),
        ('C', 'Image\n이미지'),
        ('D', 'Name\n상품명'),
        ('E', '재질'),
        ('F', '용도\n用途'),
        ('G', '색상/사이즈'),
        ('H', 'U. Price\n신고 단가'),
        ('I', 'QTY/CTN\n1박스당 수량'),
        ('J', 'CTN QTY\n박스수량'),
        ('K', 'Telpkg .Qty\n총수량'),
        ('L', 'CBM/CTN\n1박스당 부피'),
        ('M', 'Telpkg. CBM\n총 부피'),
        ('N', 'KG/CTN\n1박스당 무게'),
        ('O', 'Telpkg. KG\n총 무게'),
    ]
    for col, text in headers:
        header_style(ws[f'{col}1'], text)

    ws.merge_cells('P1:Q1')
    header_style(ws['P1'], '비고')
    ws['P1'].border = thin_border(top=True, bottom=False, left=True, right=True)

    # 第2~113行：数据行
    for r in range(2, 114):
        ws[f'A{r}'] = 'NYH 1'
        ws[f'A{r}'].alignment = Alignment(horizontal='center', vertical='center')
        ws[f'A{r}'].border = THIN_BORDER

        for col in ['B', 'C', 'D', 'E', 'F', 'G']:
            ws[f'{col}{r}'].border = THIN_BORDER
            ws[f'{col}{r}'].alignment = Alignment(vertical='center')

        ws[f'H{r}'] = '=0*(0+0)'
        ws[f'H{r}'].alignment = Alignment(horizontal='center', vertical='center')
        ws[f'H{r}'].border = THIN_BORDER

        for col in ['I', 'J']:
            ws[f'{col}{r}'].border = THIN_BORDER
            ws[f'{col}{r}'].alignment = Alignment(horizontal='center', vertical='center')

        ws[f'K{r}'] = f'=I{r}*LOOKUP(9E+307,$J$2:J{r})'
        ws[f'K{r}'].alignment = Alignment(horizontal='center', vertical='center')
        ws[f'K{r}'].border = THIN_BORDER

        ws[f'L{r}'].border = THIN_BORDER
        ws[f'L{r}'].alignment = Alignment(horizontal='center', vertical='center')

        ws[f'M{r}'] = f'=L{r}*J{r}'
        ws[f'M{r}'].alignment = Alignment(horizontal='center', vertical='center')
        ws[f'M{r}'].border = THIN_BORDER

        ws[f'N{r}'].border = THIN_BORDER
        ws[f'N{r}'].alignment = Alignment(horizontal='center', vertical='center')

        ws[f'O{r}'] = f'=N{r}*J{r}'
        ws[f'O{r}'].alignment = Alignment(horizontal='center', vertical='center')
        ws[f'O{r}'].border = THIN_BORDER

        for col in ['P', 'Q']:
            ws[f'{col}{r}'].border = THIN_BORDER
            ws[f'{col}{r}'].alignment = Alignment(vertical='center')

        ws.merge_cells(f'V{r}:Y{r}')
        ws[f'V{r}'] = '사업자 등록증 부착 면'
        ws[f'V{r}'].font = Font(bold=True, size=11)
        ws[f'V{r}'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    # 第114行：合计行
    ws['A114'] = '합계'
    ws['A114'].font = Font(bold=True, size=11)
    ws['A114'].alignment = Alignment(horizontal='center', vertical='center')
    ws['A114'].border = THIN_BORDER

    for col in ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'L', 'N', 'P', 'Q']:
        ws[f'{col}114'].border = THIN_BORDER

    for col, formula in [('J', '=SUM(J2:J113)'), ('K', '=SUM(K2:K113)'),
                         ('M', '=SUM(M2:M113)'), ('O', '=SUM(O2:O113)')]:
        ws[f'{col}114'] = formula
        ws[f'{col}114'].alignment = Alignment(horizontal='center', vertical='center')
        ws[f'{col}114'].border = THIN_BORDER

    # 第116~125行：附加费用区域
    fee_rows = [
        (116, '1) 추가원산지 비용/产地标费',       0),
        (117, '2) 파렛트비용/托盘费（公司打托盘）', 0),
        (118, '3)  택배착불비용/快递到付费',        None),
        (119, '4) 박스비용/纸箱费',                110),
        (120, '5) 지게차비용/叉车费（商家打托盘）', None),
        (121, '6) 내륙비용/物流公司送货费',         None),
        (122, '7) 기타비용/其他费用',               None),
    ]
    for idx, (row, label, value) in enumerate(fee_rows):
        ws.merge_cells(f'M{row}:O{row}')
        ws[f'M{row}'] = label
        ws[f'M{row}'].font = Font(size=9)
        ws[f'M{row}'].alignment = Alignment(horizontal='left', vertical='center')
        is_first = (idx == 0)
        ws[f'M{row}'].border = thin_border(left=True, right=True, top=is_first, bottom=True)
        ws[f'N{row}'].border = thin_border(left=False, right=False, top=is_first, bottom=True)
        ws[f'O{row}'].border = thin_border(left=False, right=True, top=is_first, bottom=True)
        if value is not None:
            ws[f'P{row}'] = value
            ws[f'P{row}'].font = Font(size=9)
            ws[f'P{row}'].border = THIN_BORDER

    ws.merge_cells('M123:O123')
    ws['M123'] = '합계  (인민페)'
    ws['M123'].font = Font(size=9)
    ws['M123'].alignment = Alignment(horizontal='center', vertical='center')
    ws['M123'].border = THIN_BORDER
    ws['N123'].border = thin_border(left=False, right=False, top=True, bottom=True)
    ws['O123'].border = thin_border(left=False, right=True, top=True, bottom=True)
    ws['P123'] = '=SUM(P116:P122)'
    ws['P123'].font = Font(size=9)
    ws['P123'].border = THIN_BORDER

    ws.merge_cells('M124:O124')
    ws['M124'] = '환율/汇率'
    ws['M124'].font = Font(size=9)
    ws['M124'].alignment = Alignment(horizontal='center', vertical='center')
    ws['M124'].border = thin_border(left=True, right=True, top=False, bottom=True)
    ws['N124'].border = thin_border(left=False, right=False, top=False, bottom=True)
    ws['O124'].border = thin_border(left=False, right=True, top=False, bottom=True)
    ws['P124'] = 224.24
    ws['P124'].font = Font(size=11)

    ws.merge_cells('M125:O125')
    ws['M125'] = '지불 하실 총 한화'
    ws['M125'].font = Font(bold=True, size=11)
    ws['M125'].alignment = Alignment(horizontal='center', vertical='center')
    ws['M125'].border = thin_border(left=False, right=True, top=False, bottom=False)
    ws['P125'] = '=P123*P124'
    ws['P125'].font = Font(bold=True, size=11)
    ws['P125'].border = THIN_BORDER

    return wb


# ═══════════════════════════════════════════════════════
#  阶段二：从报价单提取数据（文字 + 图片）
# ═══════════════════════════════════════════════════════

def extract_data(file_bytes: bytes) -> dict:

    # ── 2-A：提取文字数据 ──
    wb_data = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws_data = wb_data.active

    a = ws_data["S1"].value if ws_data["S1"].value is not None else 0  # 汇率
    c = ws_data["T1"].value if ws_data["T1"].value is not None else 0  # 手续费
    order_string = ws_data["Q1"].value                                  # 排列顺序

    # 智能提取发票号作为文件名
    raw_e = str(ws_data["E2"].value or "")
    raw_g = str(ws_data["G2"].value or "")
    if "Invoice No:" in raw_e:
        final_filename = raw_e.split("Invoice No:")[-1].strip().replace("B", "")
    elif "Invoice No:" in raw_g:
        final_filename = raw_g.split("Invoice No:")[-1].strip().replace("B", "")
    else:
        final_filename = "装箱单结果"

    raw_data_blocks = {}
    for start_row in range(6, 501, 6):
        item_name = ws_data.cell(row=start_row, column=2).value  # B列：商品名

        if item_name is not None and str(item_name).strip() != "":
            sum_f, sum_i = 0, 0
            styles_list = []

            for scan_row in range(start_row, start_row + 6):
                val_f = ws_data.cell(row=scan_row, column=6).value  # F列：数量
                val_i = ws_data.cell(row=scan_row, column=9).value  # I列：金额
                if type(val_f) in (int, float): sum_f += val_f
                if type(val_i) in (int, float): sum_i += val_i

                val_e = ws_data.cell(row=scan_row, column=5).value  # E列：款式
                if val_e is not None and str(val_e).strip() != "":
                    styles_list.append(str(val_e).strip())

            # b = 总金额 / 总数量 = 该商品每件平均价
            b = round(sum_i / sum_f, 3) if sum_f != 0 else 0
            formula_str = f"={a}*({b}+{c})"

            count = len(styles_list)
            style_display = (
                styles_list[0] if count == 1
                else (f"{count}种款式" if count > 1 else "")
            )

            raw_data_blocks[start_row] = {
                "name":        item_name,
                "formula":     formula_str,
                "styles":      style_display,
                "image_bytes": None,
            }

    wb_data.close()

    # ── 2-B：提取图片（图片在D列，匹配到对应商品行范围） ──
    wb_img = openpyxl.load_workbook(io.BytesIO(file_bytes))
    ws_img = wb_img.active

    for img in ws_img._images:
        try:
            row_idx = img.anchor._from.row + 1  # openpyxl行号从0开始，+1转换
            img_bytes = img._data()
            for start_row in raw_data_blocks.keys():
                if start_row <= row_idx < start_row + 6:
                    raw_data_blocks[start_row]["image_bytes"] = img_bytes
                    break
        except Exception:
            pass

    wb_img.close()

    return {
        "order_string":   order_string,
        "final_filename": final_filename,
        "blocks": [raw_data_blocks[k] for k in sorted(raw_data_blocks.keys())],
    }


# ═══════════════════════════════════════════════════════
#  阶段三：将数据写入模板
# ═══════════════════════════════════════════════════════

def fill_template(wb: Workbook, extracted: dict) -> Workbook:
    ws = wb.active
    order_string = extracted["order_string"]
    all_blocks   = extracted["blocks"]
    SIZE_4CM     = 113.4  # 4cm 对应的磅值

    if order_string is None or str(order_string).strip() == "":
        return wb

    target_row = 2
    for cmd in str(order_string).split("."):
        cmd = cmd.strip()
        if not cmd.isdigit():
            continue

        real_index = int(cmd) - 1
        if 0 <= real_index < len(all_blocks):
            pkg = all_blocks[real_index]

            # B列：商品名
            ws.cell(row=target_row, column=2, value=pkg["name"])
            # G列：款式描述
            ws.cell(row=target_row, column=7, value=pkg["styles"])
            # H列：单价公式
            ws.cell(row=target_row, column=8, value=pkg["formula"])

            # C列：图片（来自报价单D列，转移到装箱单C列）
            if pkg["image_bytes"]:
                try:
                    clean_img = XLImage(io.BytesIO(pkg["image_bytes"]))
                    clean_img.width  = SIZE_4CM
                    clean_img.height = SIZE_4CM
                    ws.add_image(clean_img, f"C{target_row}")
                except Exception:
                    pass

            target_row += 1

    return wb


# ═══════════════════════════════════════════════════════
#  阶段四：上传到 file.io，返回下载链接
# ═══════════════════════════════════════════════════════

def upload_to_fileio(wb: Workbook, filename: str) -> str:
    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    response = requests.post(
        "https://file.io",
        files={"file": (f"{filename}.xlsx", buffer,
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
        data={"expires": "1d", "maxDownloads": 1, "autoDelete": True},
        timeout=30,
    )
    response.raise_for_status()
    result = response.json()

    if result.get("success"):
        return result["link"]
    else:
        raise RuntimeError(f"file.io 上传失败：{result}")


# ═══════════════════════════════════════════════════════
#  Flask 路由
# ═══════════════════════════════════════════════════════

@app.route("/generate", methods=["POST"])
def generate():
    import traceback

    # 1. 解析请求
    body = request.get_json(silent=True)
    if not body or "file_url" not in body:
        return jsonify({"error": "缺少 file_url 字段"}), 400

    file_url = body["file_url"]

    # 2. 下载报价单
    try:
        headers = {"User-Agent": "Mozilla/5.0", "Accept": "*/*"}
        resp = requests.get(file_url, timeout=120, headers=headers, allow_redirects=True)
        resp.raise_for_status()
        file_bytes = resp.content
    except Exception as e:
        return jsonify({
            "error": "文件下载失败",
            "detail": str(e),
            "trace": traceback.format_exc()
        }), 400

    # 3. 构建模板
    try:
        wb = build_template()
    except Exception as e:
        return jsonify({
            "error": "模板构建失败",
            "detail": str(e),
            "trace": traceback.format_exc()
        }), 500

    # 4. 提取数据
    try:
        extracted = extract_data(file_bytes)
    except Exception as e:
        return jsonify({
            "error": "数据提取失败",
            "detail": str(e),
            "trace": traceback.format_exc()
        }), 500

    # 5. 填充数据
    try:
        wb = fill_template(wb, extracted)
    except Exception as e:
        return jsonify({
            "error": "数据填充失败",
            "detail": str(e),
            "trace": traceback.format_exc()
        }), 500

    # 6. 上传并返回链接
    try:
        download_url = upload_to_fileio(wb, extracted["final_filename"])
    except Exception as e:
        return jsonify({
            "error": "文件上传失败",
            "detail": str(e),
            "trace": traceback.format_exc()
        }), 500

    return jsonify({"download_url": download_url})


@app.route("/health", methods=["GET"])
def health():
    return jsonify({"status": "ok"})


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=8080)
