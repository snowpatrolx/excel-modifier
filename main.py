"""
Excel 自动修改器 - 后端 API
功能：上传 Excel → 按规则修改 → 下载结果
支持的规则类型：查找替换、数值计算、格式转换、筛选删除
"""

import io
import re
import json
import urllib.parse
from datetime import datetime
from typing import Any, Optional

from fastapi import FastAPI, File, UploadFile, Form, HTTPException
from fastapi.responses import StreamingResponse, HTMLResponse
from fastapi.middleware.cors import CORSMiddleware
from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter

app = FastAPI(title="Excel 自动修改器")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

# ─── 工具函数 ───

def auto_type_convert(value):
    """尝试把字符串转成 int / float / 留空"""
    if value is None:
        return None
    if isinstance(value, str):
        s = value.strip()
        if s == "":
            return None
        try:
            return int(s)
        except ValueError:
            pass
        try:
            return float(s)
        except ValueError:
            pass
    return value


# ─── 四种规则处理器 ───

def rule_find_replace(ws, rule, headers):
    """
    查找替换：在指定列中，把「旧值」替换成「新值」。
    rule 字段：column, find, replace, match_case(是否区分大小写), whole_word(是否全词匹配)
    """
    col = rule["column"]
    find_text = str(rule.get("find", ""))
    replace_text = str(rule.get("replace", ""))
    match_case = rule.get("match_case", False)
    whole_word = rule.get("whole_word", False)
    count = 0

    for row_idx in range(2, ws.max_row + 1):  # 跳过表头
        cell = ws.cell(row=row_idx, column=col)
        if cell.value is None:
            continue
        original = str(cell.value)
        if not match_case:
            compare_text = original.lower()
            find_lower = find_text.lower()
        else:
            compare_text = original
            find_lower = find_text

        if find_text == "":
            continue

        if whole_word:
            pattern = re.escape(find_text) if match_case else re.escape(find_text)
            flags = 0 if match_case else re.IGNORECASE
            new_text, n = re.subn(r'\b' + pattern + r'\b', replace_text, original, flags=flags)
        else:
            if match_case:
                new_text = original.replace(find_text, replace_text)
                n = original.count(find_text)
            else:
                new_text = re.sub(re.escape(find_text), replace_text, original, flags=re.IGNORECASE)
                n = len(re.findall(re.escape(find_text), original, flags=re.IGNORECASE))

        if new_text != original:
            # 尝试保持数据类型
            cell.value = auto_type_convert(new_text) if rule.get("keep_type", True) else new_text
            count += n

    return f"查找替换完成：共替换 {count} 处"


def rule_numeric_calc(ws, rule, headers):
    """
    数值计算：对指定列做四则运算。
    rule 字段：column, operator(+,-,*,/,round), operand(操作数)
    支持运算符：add(加), sub(减), mul(乘), div(除), percent(百分比), round(保留小数)
    """
    col = rule["column"]
    operator = rule["operator"]
    operand = rule.get("operand")
    count = 0
    errors = 0

    for row_idx in range(2, ws.max_row + 1):
        cell = ws.cell(row=row_idx, column=col)
        val = auto_type_convert(cell.value)

        if not isinstance(val, (int, float)):
            continue

        try:
            if operator == "add":
                result = val + operand
            elif operator == "sub":
                result = val - operand
            elif operator == "mul":
                result = val * operand
            elif operator == "div":
                if operand == 0:
                    errors += 1
                    continue
                result = val / operand
            elif operator == "percent":
                # 百分比：值 * operand / 100（比如打8折 operand=80）
                result = val * operand / 100
            elif operator == "round":
                # 保留 N 位小数
                result = round(val, int(operand))
            else:
                continue

            cell.value = result
            count += 1
        except Exception:
            errors += 1

    msg = f"数值计算完成：共处理 {count} 个单元格"
    if errors:
        msg += f"，{errors} 个出错跳过"
    return msg


def rule_format_convert(ws, rule, headers):
    """
    格式转换：转换日期/电话/自定义格式。
    rule 字段：column, format_type(date, phone, currency, custom), format_str
    """
    col = rule["column"]
    fmt_type = rule["format_type"]
    fmt_str = rule.get("format_str", "")
    count = 0

    for row_idx in range(2, ws.max_row + 1):
        cell = ws.cell(row=row_idx, column=col)
        val = cell.value
        if val is None or str(val).strip() == "":
            continue

        original = str(val).strip()

        try:
            if fmt_type == "date":
                # 尝试解析各种日期格式，统一输出
                parsed = _parse_date(original)
                if parsed:
                    if fmt_str:
                        cell.value = parsed.strftime(fmt_str)
                    else:
                        cell.value = parsed.strftime("%Y-%m-%d")
                    count += 1
            elif fmt_type == "phone":
                # 电话号码：去除非数字，按格式组合
                digits = re.sub(r'\D', '', original)
                if len(digits) >= 7:
                    if fmt_str:
                        # 支持占位符 {area}-{prefix}-{suffix}
                        if len(digits) >= 11:
                            cell.value = fmt_str.format(
                                area=digits[:3], prefix=digits[3:7], suffix=digits[7:11],
                                full=digits
                            )
                        else:
                            cell.value = digits
                    else:
                        if len(digits) == 11:
                            cell.value = f"{digits[:3]}-{digits[3:7]}-{digits[7:]}"
                        else:
                            cell.value = digits
                    count += 1
            elif fmt_type == "currency":
                # 货币格式：加前缀符号
                num_val = auto_type_convert(original)
                if isinstance(num_val, (int, float)):
                    prefix = fmt_str or "¥"
                    cell.value = f"{prefix}{num_val:,.2f}"
                    count += 1
            elif fmt_type == "number_round":
                # 数字保留 N 位小数
                num_val = auto_type_convert(original)
                if isinstance(num_val, (int, float)):
                    decimals = int(fmt_str) if fmt_str else 2
                    cell.value = round(num_val, decimals)
                    count += 1
            elif fmt_type == "uppercase":
                cell.value = original.upper()
                count += 1
            elif fmt_type == "lowercase":
                cell.value = original.lower()
                count += 1
            elif fmt_type == "trim":
                cell.value = original.strip()
                count += 1
        except Exception:
            continue

    return f"格式转换完成：共处理 {count} 个单元格"


def _parse_date(date_str):
    """尝试解析各种常见日期格式"""
    # 常见日期格式列表
    formats = [
        "%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d",
        "%d-%m-%Y", "%d/%m/%Y", "%d.%m.%Y",
        "%m-%d-%Y", "%m/%d/%Y",
        "%Y年%m月%d日", "%Y年%m月", "%m月%d日",
        "%Y%m%d",
        "%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S",
    ]
    for fmt in formats:
        try:
            return datetime.strptime(date_str, fmt)
        except ValueError:
            continue
    return None


def rule_filter_delete(ws, rule, headers):
    """
    筛选删除：按条件删除行。
    rule 字段：column, condition, value
    支持条件：equals(等于), contains(包含), empty(为空), not_empty(非空),
              gt(大于), lt(小于), gte(大于等于), lte(小于等于),
              starts_with(开头是), ends_with(结尾是), duplicate(重复值)
    """
    col = rule["column"]
    condition = rule["condition"]
    value = rule.get("value", "")
    deleted = 0

    # 重复值检测需要先收集所有值
    if condition == "duplicate":
        seen = {}
        # 从后往前删，避免索引偏移
        for row_idx in range(ws.max_row, 1, -1):
            cell_val = ws.cell(row=row_idx, column=col).value
            val_key = str(cell_val) if cell_val is not None else ""
            if val_key in seen and val_key != "":
                ws.delete_rows(row_idx, 1)
                deleted += 1
            else:
                seen[val_key] = True
        return f"筛选删除完成：删除 {deleted} 行重复数据"

    # 其他条件：从后往前遍历，避免删除后索引偏移
    for row_idx in range(ws.max_row, 1, -1):
        cell = ws.cell(row=row_idx, column=col)
        cell_val = cell.value
        cell_str = str(cell_val) if cell_val is not None else ""

        should_delete = False

        if condition == "empty":
            should_delete = cell_val is None or cell_str.strip() == ""
        elif condition == "not_empty":
            should_delete = cell_val is not None and cell_str.strip() != ""
        elif condition == "equals":
            should_delete = cell_str == str(value)
        elif condition == "contains":
            should_delete = str(value) in cell_str
        elif condition == "starts_with":
            should_delete = cell_str.startswith(str(value))
        elif condition == "ends_with":
            should_delete = cell_str.endswith(str(value))
        elif condition in ("gt", "lt", "gte", "lte"):
            num_val = auto_type_convert(cell_val)
            num_cmp = auto_type_convert(value)
            if isinstance(num_val, (int, float)) and isinstance(num_cmp, (int, float)):
                if condition == "gt":
                    should_delete = num_val > num_cmp
                elif condition == "lt":
                    should_delete = num_val < num_cmp
                elif condition == "gte":
                    should_delete = num_val >= num_cmp
                elif condition == "lte":
                    should_delete = num_val <= num_cmp

        if should_delete:
            ws.delete_rows(row_idx, 1)
            deleted += 1

    return f"筛选删除完成：删除 {deleted} 行"


# 规则类型映射
RULE_HANDLERS = {
    "find_replace": rule_find_replace,
    "numeric_calc": rule_numeric_calc,
    "format_convert": rule_format_convert,
    "filter_delete": rule_filter_delete,
}


# ─── API 路由 ───

@app.get("/")
async def index():
    """返回前端页面"""
    with open(__file__.replace("main.py", "index.html"), "r", encoding="utf-8") as f:
        return HTMLResponse(f.read())


@app.post("/api/process")
async def process_excel(
    file: UploadFile = File(...),
    rules_json: str = Form(...),
):
    """
    接收 Excel 文件和规则 JSON，返回修改后的 Excel。
    rules_json 格式：[{"type": "find_replace", "column": 1, "find": "旧", "replace": "新"}, ...]
    """
    try:
        rules = json.loads(rules_json)
    except json.JSONDecodeError:
        raise HTTPException(400, "规则 JSON 解析失败")

    # 读取上传文件
    content = await file.read()
    wb = load_workbook(io.BytesIO(content))

    # 获取第一个工作表（或用户指定的）
    ws = wb.active

    # 读取表头
    headers = []
    for col_idx in range(1, ws.max_column + 1):
        headers.append(ws.cell(row=1, column=col_idx).value)

    # 依次执行每条规则
    results = []
    for i, rule in enumerate(rules):
        rule_type = rule.get("type")
        handler = RULE_HANDLERS.get(rule_type)

        if not handler:
            results.append(f"规则 {i+1}：未知规则类型「{rule_type}」，跳过")
            continue

        try:
            msg = handler(ws, rule, headers)
            results.append(f"规则 {i+1}（{rule_type}）：{msg}")
        except Exception as e:
            results.append(f"规则 {i+1}（{rule_type}）：执行出错 - {str(e)}")

    # 自动调整列宽
    for col in ws.columns:
        max_length = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            try:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            except Exception:
                pass
        adjusted_width = min(max_length + 4, 50)
        ws.column_dimensions[col_letter].width = max(adjusted_width, 10)

    # 输出到内存
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    # 把处理结果放到自定义 header（前端展示用）
    # URL 编码，避免 latin-1 无法处理中文
    summary = urllib.parse.quote(" | ".join(results))

    filename = f"modified_{file.filename}"
    return StreamingResponse(
        output,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": f'attachment; filename="{filename}"',
            "X-Process-Summary": summary[:2000],  # URL编码后长度
        }
    )


@app.post("/api/preview")
async def preview_excel(file: UploadFile = File(...)):
    """预览上传的 Excel：返回表头和前 20 行数据"""
    content = await file.read()
    wb = load_workbook(io.BytesIO(content))
    ws = wb.active

    headers = []
    for col_idx in range(1, ws.max_column + 1):
        val = ws.cell(row=1, column=col_idx).value
        headers.append(str(val) if val is not None else f"列{col_idx}")

    rows = []
    max_preview = min(ws.max_row, 21)  # 表头 + 20 行
    for row_idx in range(2, max_preview + 1):
        row_data = []
        for col_idx in range(1, ws.max_column + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            row_data.append(str(val) if val is not None else "")
        rows.append(row_data)

    return {
        "headers": headers,
        "rows": rows,
        "total_rows": ws.max_row - 1,
        "total_cols": ws.max_column,
    }


@app.get("/api/sample")
async def sample_data():
    """生成示例 Excel 文件供用户体验"""
    wb = Workbook()
    ws = wb.active
    ws.title = "员工数据"
    headers = ["姓名", "性别", "年龄", "工资", "电话", "入职日期", "部门"]
    ws.append(headers)
    data = [
        ["张三", "男", 25, 8000, "13812345678", "2024/1/1", "技术部"],
        ["李四", "女", 30, 12000, "13898765432", "2024/3/15", "市场部"],
        ["王五", "男", 28, 9500, "13900001111", "2024.5.20", "技术部"],
        ["赵六", "男", 35, 15000, "13700007777", "2024年6月1日", "销售部"],
        ["钱七", "女", 22, 6000, "13600008888", "2024-08-10", "市场部"],
        ["孙八", "男", 40, 20000, "13500009999", "20240101", "技术部"],
        ["周九", "", 27, 7000, "13811112222", "2024/2/28", "销售部"],
        ["吴十", "男", 33, 11000, "13933334444", "2024.12.25", "技术部"],
        ["郑一", "女", 29, 8500, "13755556666", "2024-01-15", "市场部"],
        ["王二", "男", 31, 13000, "13677778888", "2024/4/8", "销售部"],
    ]
    for row in data:
        ws.append(row)

    # 自动调整列宽
    for col_idx, h in enumerate(headers, 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = max(len(h) * 2 + 4, 12)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return StreamingResponse(
        output,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="sample_data.xlsx"'},
    )


# ─── 启动 ───
if __name__ == "__main__":
    import os
    import uvicorn
    port = int(os.environ.get("PORT", 8000))
    uvicorn.run(app, host="0.0.0.0", port=port)
