#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
BOM / 物料清单批量合并工具
==========================
功能：
  1. 批量读取一个文件夹内的 .xlsx / .csv 表格
  2. 自动识别常见列名（支持中英文别名与空格差异）
  3. 按「零件名称 + 规格型号 + 材质」合并同名物料、累加数量、计算金额
  4. 输出一个带 3 个工作表的汇总 Excel：
       - 合并清单：去重汇总后的正式 BOM
       - 数据异常：缺字段 / 数量或单价非数字的行，便于人工核对
       - 来源明细：每一行来自哪个原始文件，方便追溯
  5. 支持 --demo 一键生成测试样例并跑通全流程

用法：
  python3 bom_tool.py --demo
  python3 bom_tool.py --input ./待合并表格 --output 汇总BOM.xlsx
  python3 bom_tool.py --input 单个文件.xlsx --output 汇总BOM.xlsx

依赖：openpyxl（pip install openpyxl）
作者备注：本脚本为可编辑源文件，列名别名、合并键、计价规则均可在下方常量区修改。
"""

import argparse
import csv
import os
import sys
from collections import OrderedDict
from pathlib import Path

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("缺少依赖 openpyxl，请先执行：pip install openpyxl")


# ---------------------------------------------------------------------------
# 可配置区：按客户实际表格修改这里的别名与合并键即可
# ---------------------------------------------------------------------------
COLUMN_ALIASES = {
    "name": ["零件名称", "名称", "物料名称", "品名", "item", "name", "part name"],
    "spec": ["规格型号", "规格", "型号", "尺寸", "spec", "model", "size"],
    "material": ["材质", "材料", "material"],
    "qty": ["数量", "qty", "quantity", "count"],
    "unit_price": ["单价", "单价(元)", "单价（元）", "unit price", "price"],
    "category": ["类别", "分类", "类型", "category", "type"],
    "note": ["备注", "说明", "note", "remark"],
}

# 合并键：决定哪两行会被视为同一种物料
MERGE_KEYS = ("name", "spec", "material")

SUPPORTED_EXT = (".xlsx", ".xlsm", ".csv")
# ---------------------------------------------------------------------------


def clean(value):
    """把单元格值规范化为去空格的字符串。"""
    if value is None:
        return ""
    return str(value).strip()


def normalize_header(header):
    """把表头映射到标准字段名，识别失败返回 None。"""
    key = clean(header).lower().replace(" ", "").replace("　", "")
    for field, aliases in COLUMN_ALIASES.items():
        for alias in aliases:
            if key == alias.lower().replace(" ", ""):
                return field
    return None


def read_table(path):
    """读取单个 xlsx / csv，返回 (标准化行列表, 标准字段集合)。"""
    path = Path(path)
    rows_raw = []
    if path.suffix.lower() == ".csv":
        for encoding in ("utf-8-sig", "gbk", "gb18030"):
            try:
                with open(path, "r", encoding=encoding, newline="") as f:
                    rows_raw = [dict(r) for r in csv.DictReader(f)]
                break
            except UnicodeDecodeError:
                continue
    else:
        wb = load_workbook(path, data_only=True, read_only=True)
        ws = wb.active
        iterator = ws.iter_rows(values_only=True)
        try:
            headers = list(next(iterator))
        except StopIteration:
            wb.close()
            return [], set()
        for values in iterator:
            if all(v is None or clean(v) == "" for v in values):
                continue
            rows_raw.append({headers[i] if i < len(headers) else f"col{i}": v
                             for i, v in enumerate(values)})
        wb.close()

    normalized = []
    seen_fields = set()
    for raw in rows_raw:
        item = {"__source__": path.name}
        for header, value in raw.items():
            field = normalize_header(header)
            if field:
                item[field] = value
                seen_fields.add(field)
        # 跳过完全空白行
        if any(clean(item.get(f)) for f in COLUMN_ALIASES):
            normalized.append(item)
    return normalized, seen_fields


def to_number(value):
    """把数量/单价转成 float；失败返回 None。"""
    s = clean(value).replace(",", "").replace("￥", "").replace("¥", "")
    if s == "":
        return None
    try:
        return float(s)
    except ValueError:
        return None


def fmt_number(num):
    """金额与数量美化输出：整数不带小数点，小数最多两位。"""
    if num is None:
        return ""
    if abs(num - round(num)) < 1e-9:
        return str(int(round(num)))
    return f"{num:.2f}".rstrip("0").rstrip(".")


def merge_tables(all_rows):
    """合并行并按 MERGE_KEYS 分组汇总，同时收集异常行。"""
    merged = OrderedDict()
    issues = []
    detail = []

    for idx, row in enumerate(all_rows, start=1):
        source = row["__source__"]
        name = clean(row.get("name"))
        spec = clean(row.get("spec"))
        material = clean(row.get("material"))
        category = clean(row.get("category"))
        note = clean(row.get("note"))
        qty = to_number(row.get("qty"))
        price = to_number(row.get("unit_price"))

        reasons = []
        if not name:
            reasons.append("缺少零件名称")
        if qty is None:
            reasons.append("数量为空或不是数字")
        elif qty <= 0:
            reasons.append("数量小于等于 0")
        if price is None and clean(row.get("unit_price")) != "":
            reasons.append("单价不是数字")

        detail.append([source, name, spec, material, category,
                       fmt_number(qty), fmt_number(price),
                       "；".join(reasons) if reasons else "正常"])

        if reasons:
            issues.append([source, name, spec, material,
                           clean(row.get("qty")), clean(row.get("unit_price")),
                           "；".join(reasons)])
            continue

        key = tuple(clean(row.get(f)) for f in MERGE_KEYS)
        if key not in merged:
            merged[key] = {
                "name": name,
                "spec": spec,
                "material": material,
                "category": category,
                "qty": 0.0,
                "unit_price": price,
                "amount": 0.0,
                "sources": set(),
                "note": note,
            }
        entry = merged[key]
        entry["qty"] += qty
        entry["sources"].add(source)
        if price is not None:
            # 同一物料出现不同单价时保留最后一条并在备注中提示
            if entry["unit_price"] is not None and abs(entry["unit_price"] - price) > 1e-6:
                entry["note"] = (entry["note"] + "；单价不一致，请核对").strip("；")
            entry["unit_price"] = price
        if not entry["category"] and category:
            entry["category"] = category
        if note and note not in entry["note"]:
            entry["note"] = (entry["note"] + "；" + note).strip("；")

    result = list(merged.values())
    for entry in result:
        entry["amount"] = (entry["qty"] * entry["unit_price"]
                           if entry["unit_price"] is not None else None)
    return result, issues, detail


def style_header(ws):
    fill = PatternFill("solid", fgColor="1F4E79")
    font = Font(color="FFFFFF", bold=True)
    for cell in ws[1]:
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"


def auto_width(ws, max_width=42):
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        longest = max((len(clean(c.value)) for c in col), default=0)
        ws.column_dimensions[letter].width = min(max(longest * 1.5 + 4, 10), max_width)


def write_output(merged, issues, detail, output_path):
    wb = Workbook()

    ws = wb.active
    ws.title = "合并清单"
    ws.append(["序号", "零件名称", "规格型号", "材质", "类别", "数量", "单价(元)", "金额(元)", "备注", "来源文件"])
    for i, e in enumerate(merged, start=1):
        ws.append([i, e["name"], e["spec"], e["material"], e["category"],
                   e["qty"], e["unit_price"], e["amount"], e["note"], "、".join(sorted(e["sources"]))])
        for col in (6, 7, 8):
            ws.cell(row=ws.max_row, column=col).number_format = "#,##0.##"
    ws.append(["", "合计", "", "", "",
               sum(e["qty"] for e in merged), "",
               sum(e["amount"] for e in merged if e["amount"] is not None), "", ""])
    ws.cell(row=ws.max_row, column=8).number_format = "#,##0.##"
    ws.cell(row=ws.max_row, column=8).font = Font(bold=True)
    style_header(ws)
    auto_width(ws)

    ws2 = wb.create_sheet("数据异常")
    ws2.append(["来源文件", "零件名称", "规格型号", "材质", "原始数量", "原始单价", "异常原因"])
    for row in issues:
        ws2.append(row)
    style_header(ws2)
    auto_width(ws2)

    ws3 = wb.create_sheet("来源明细")
    ws3.append(["来源文件", "零件名称", "规格型号", "材质", "类别", "数量", "单价(元)", "校验结果"])
    for row in detail:
        ws3.append(row)
    style_header(ws3)
    auto_width(ws3)

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path


def make_demo(input_dir):
    """生成 3 个带真实感、且含少量脏数据的测试表格。"""
    input_dir = Path(input_dir)
    input_dir.mkdir(parents=True, exist_ok=True)

    wb1 = Workbook()
    ws = wb1.active
    ws.title = "加工件"
    ws.append(["零件名称", "规格型号", "材质", "数量", "单价", "类别", "备注"])
    ws.append(["连接板", "L120x60x5", "6061铝", 4, 38.5, "结构件", "阳极氧化"])
    ws.append(["安装板", "80x80x6", "6061铝", 2, 45, "结构件", ""])
    ws.append(["轴套", "ID8xOD14x20", "POM", 8, 6.2, "传动件", ""])
    ws.append(["连接板", "L120x60x5", "6061铝", 2, 38.5, "结构件", "第二批补料"])
    ws.append(["", "M4x10", "不锈钢", 10, 0.5, "紧固件", "故意留空名称用于演示异常检查"])
    wb1.save(input_dir / "01_加工件.xlsx")

    with open(input_dir / "02_标准件.csv", "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["名称", "型号", "材料", "数量", "单价(元)", "类别", "备注"])
        w.writerow(["内六角螺丝", "M4x10", "不锈钢", 40, 0.5, "紧固件", ""])
        w.writerow(["内六角螺丝", "M4x16", "不锈钢", 20, 0.6, "紧固件", ""])
        w.writerow([" deep groove bearing ", "608-2RS", "轴承钢", 6, 4.8, "传动件", ""])
        w.writerow(["尼龙扎带", "200mm", "尼龙", "", 0.2, "辅料", "数量缺失演示"])

    wb3 = Workbook()
    ws = wb3.active
    ws.title = "电子件"
    ws.append(["物料名称", "规格", "材质", "qty", "unit price", "分类", "说明"])
    ws.append(["控制板模块", "TB6612FNG", "PCB", 2, 32, "电子", ""])
    ws.append(["传动组件", "标准型 200RPM", "组件", 2, 89, "电子", "含装配支架"])
    ws.append(["轴套", "ID8xOD14x20", "POM", 4, 6.2, "传动件", "另一张表重复项"])
    wb3.save(input_dir / "03_电子件.xlsx")


def main():
    parser = argparse.ArgumentParser(description="BOM / 物料清单批量合并工具")
    parser.add_argument("--input", "-i", help="输入文件夹或单个表格文件")
    parser.add_argument("--output", "-o", default="汇总BOM.xlsx", help="输出 Excel 路径")
    parser.add_argument("--demo", action="store_true", help="生成测试样例并运行")
    args = parser.parse_args()

    if args.demo:
        demo_dir = Path(__file__).resolve().parent / "测试样例"
        make_demo(demo_dir)
        args.input = str(demo_dir)
        args.output = str(Path(__file__).resolve().parent / "演示输出_汇总BOM.xlsx")
        print(f"[演示] 已生成测试表格：{demo_dir}")

    src = Path(args.input)
    if not src.exists():
        sys.exit(f"输入路径不存在：{src}")

    files = sorted([p for p in src.rglob("*") if p.suffix.lower() in SUPPORTED_EXT and not p.name.startswith("~$")]) \
        if src.is_dir() else [src]
    if not files:
        sys.exit(f"未找到可处理的表格（支持 {', '.join(SUPPORTED_EXT)}）：{src}")

    all_rows = []
    for f in files:
        rows, _ = read_table(f)
        all_rows.extend(rows)
        print(f"  读取 {f.name}：{len(rows)} 行")

    merged, issues, detail = merge_tables(all_rows)
    out = write_output(merged, issues, detail, args.output)

    total_amount = sum(e["amount"] for e in merged if e["amount"] is not None)
    print(f"\n完成：读取 {len(files)} 个文件 / {len(all_rows)} 行，"
          f"合并为 {len(merged)} 种物料，发现 {len(issues)} 行异常")
    print(f"金额合计：¥{fmt_number(total_amount)}")
    print(f"结果已保存：{out}")


if __name__ == "__main__":
    main()
