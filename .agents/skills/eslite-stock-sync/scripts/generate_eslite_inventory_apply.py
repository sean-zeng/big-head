#!/usr/bin/env python3
"""比對公司每日庫存表與誠品 SCM 轉單可銷售數，產出官方異動申請表與核對明細。

使用方式：
    uv run --with openpyxl .agents/skills/eslite-stock-sync/scripts/generate_eslite_inventory_apply.py \
        --inventory workspace/每日庫存表_含凱耀倉.xlsx \
        --eslite-json workspace/tmp/eslite_inventory.json \
        --template workspace/tmp/template_inventory_apply.xlsx \
        --out-dir workspace/outputs/2026-12-19_誠品庫存異動
"""

from __future__ import annotations

import argparse
import json
from collections import Counter
from datetime import date
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


RULE_LT3 = "合計 < 3，調為 0"
RULE_3_TO_5 = "合計 3～5，誠品上限 1"
RULE_OVER_TOTAL = "誠品大於兩倉合計，下調至合計"
RULE_ORDER = {RULE_LT3: 0, RULE_3_TO_5: 1, RULE_OVER_TOTAL: 2}


def to_int(val: Any, default: int = 0) -> int:
    if val is None:
        return default
    if isinstance(val, bool):
        return default
    if isinstance(val, (int, float)):
        return int(val)
    s = str(val).strip().replace(",", "")
    if s and (s.isdigit() or (s.startswith("-") and s[1:].isdigit())):
        return int(s)
    return default


def load_company_inventory(
    inventory_path: Path, sheet_name: str
) -> tuple[dict[str, dict[str, Any]], dict[str, dict[str, Any]], list[str]]:
    wb = openpyxl.load_workbook(inventory_path, data_only=True)
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"找不到工作表 '{sheet_name}'，可用工作表：{wb.sheetnames}")
    ws = wb[sheet_name]

    headers = [str(ws.cell(1, c).value or "").strip() for c in range(1, ws.max_column + 1)]
    required = ["品號", "本倉", "凱耀"]
    missing = [h for h in required if h not in headers]
    if missing:
        raise ValueError(f"工作表 '{sheet_name}' 缺少必要欄位：{missing}，目前欄位：{headers}")

    col_sku = headers.index("品號")
    col_main = headers.index("本倉")
    col_ky = headers.index("凱耀")
    col_ean = headers.index("國際條碼") if "國際條碼" in headers else None
    col_name = headers.index("品名") if "品名" in headers else None

    by_sku: dict[str, dict[str, Any]] = {}
    by_ean: dict[str, dict[str, Any]] = {}
    whitespace_skus: list[str] = []

    for row in ws.iter_rows(min_row=2, values_only=True):
        raw_sku = row[col_sku]
        if raw_sku is None:
            continue
        raw_sku_str = str(raw_sku)
        sku = raw_sku_str.strip()
        if not sku:
            continue
        if raw_sku_str != sku:
            whitespace_skus.append(repr(raw_sku_str))

        main_q = to_int(row[col_main], 0)
        ky_raw = row[col_ky]
        ky_q = to_int(ky_raw, 0)
        ean = str(row[col_ean]).strip() if col_ean is not None and row[col_ean] is not None else ""
        name = str(row[col_name]).strip() if col_name is not None and row[col_name] is not None else ""

        rec = {
            "sku": sku,
            "name": name,
            "main": main_q,
            "ky": ky_q,
            "ky_present": ky_raw is not None and str(ky_raw).strip() != "",
            "total": main_q + ky_q,
            "ean": ean,
        }
        by_sku[sku] = rec
        by_sku[sku.upper()] = rec
        if ean:
            by_ean[ean] = rec
            by_ean[ean.lstrip("0")] = rec

    return by_sku, by_ean, whitespace_skus


def compute_adjustments(
    eslite_rows: list[list[Any]],
    by_sku: dict[str, dict[str, Any]],
    by_ean: dict[str, dict[str, Any]],
) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]]]:
    changes: list[dict[str, Any]] = []
    unmatched_pos: list[dict[str, Any]] = []
    pending_items: list[dict[str, Any]] = []

    for r in eslite_rows:
        if len(r) < 8:
            continue
        ename, ecode, _isbn, ean, vsku, _cat, eqty_s, epend_s = r[:8]
        ecode_str = str(ecode or "").strip()
        vsku_c = str(vsku or "").strip()
        ean_c = str(ean or "").strip()
        eqty = to_int(eqty_s, 0)
        epend = to_int(epend_s, 0)

        if epend != 0:
            pending_items.append(
                {
                    "ecode": ecode_str,
                    "vsku": vsku_c,
                    "ename": str(ename or "").strip(),
                    "eqty": eqty,
                    "epend": epend,
                }
            )

        if eqty <= 0:
            continue

        rec = None
        mtype = ""
        if vsku_c and (vsku_c in by_sku or vsku_c.upper() in by_sku):
            rec = by_sku.get(vsku_c) or by_sku.get(vsku_c.upper())
            mtype = "品號匹配"
        elif ean_c and (ean_c in by_ean or ean_c.lstrip("0") in by_ean):
            rec = by_ean.get(ean_c) or by_ean.get(ean_c.lstrip("0"))
            mtype = "國際條碼匹配"

        if rec is None:
            unmatched_pos.append(
                {
                    "ecode": ecode_str,
                    "vsku": vsku_c,
                    "ean": ean_c,
                    "ename": str(ename or "").strip(),
                    "eqty": eqty,
                    "epend": epend,
                }
            )
            continue

        total = rec["total"]
        if total < 3:
            target, reason = 0, RULE_LT3
        elif total <= 5:
            target, reason = 1, RULE_3_TO_5
        else:
            target, reason = total, RULE_OVER_TOTAL

        if eqty > target:
            changes.append(
                {
                    "ecode": ecode_str,
                    "vsku": vsku_c,
                    "ean": ean_c or rec["ean"],
                    "ename": str(ename or "").strip(),
                    "main": rec["main"],
                    "ky": rec["ky"],
                    "total": total,
                    "eqty": eqty,
                    "epend": epend,
                    "target": target,
                    "delta": target - eqty,
                    "reason": reason,
                    "mtype": mtype,
                }
            )

    changes.sort(key=lambda x: (RULE_ORDER[x["reason"]], x["delta"], x["vsku"]))
    return changes, unmatched_pos, pending_items


def write_apply_workbook(template_path: Path, out_path: Path, changes: list[dict[str, Any]]) -> None:
    wb = openpyxl.load_workbook(template_path)
    ws = wb[wb.sheetnames[0]]

    # 清除範本第 2 列以後可能殘留的範例資料
    if ws.max_row >= 2:
        ws.delete_rows(2, ws.max_row - 1)

    for idx, item in enumerate(changes, start=2):
        c_code = ws.cell(idx, 1, item["ecode"])
        c_code.number_format = "@"
        c_code.font = Font(name="Arial", size=11)

        c_qty = ws.cell(idx, 2, item["delta"])
        c_qty.number_format = "#,##0"
        c_qty.font = Font(name="Arial", size=11)

    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 30
    wb.save(out_path)


def write_detail_workbook(
    out_path: Path,
    run_date: str,
    eslite_count: int,
    eslite_pos_count: int,
    changes: list[dict[str, Any]],
    unmatched_pos: list[dict[str, Any]],
    pending_items: list[dict[str, Any]],
    whitespace_skus: list[str],
) -> None:
    wb = openpyxl.Workbook()

    hdr_font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    hdr_fill = PatternFill("solid", fgColor="5B4E3B")
    body_font = Font(name="Arial", size=10)
    bold_font = Font(name="Arial", size=10, bold=True)
    cap1_fill = PatternFill("solid", fgColor="FFF2CC")
    over_fill = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(border_style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Sheet 1: 總覽統計
    ws_sum = wb.active
    ws_sum.title = "總覽統計"
    ws_sum["A1"] = "誠品轉單可銷售數異動 — 總覽統計"
    ws_sum["A1"].font = Font(name="Arial", size=14, bold=True)
    ws_sum["A2"] = f"產出日期：{run_date} ｜ 僅供人工核對，尚未上傳誠品 SCM"
    ws_sum["A2"].font = Font(name="Arial", size=10, color="666666")

    det_end = max(len(changes) + 1, 2)
    um_end = max(len(unmatched_pos) + 1, 2)
    pd_end = max(len(pending_items) + 1, 2)

    summary_rows = [
        ("統計項目", "數值", "說明"),
        ("誠品平台總商品數", eslite_count, "自轉單可銷售數查詢擷取"),
        ("誠品目前庫存 > 0 商品數", eslite_pos_count, "僅針對目前庫存 > 0 的商品檢查下調"),
        ("本次需異動筆數", f"=COUNTA('異動明細'!A2:A{det_end})" if changes else 0, "已寫入官方異動範本"),
        ("本次異動總數量", f"=SUM('異動明細'!I2:I{det_end})" if changes else 0, "負數代表下調"),
        (f"  - {RULE_LT3}", f"=COUNTIF('異動明細'!J2:J{det_end},\"{RULE_LT3}\")" if changes else 0, "兩倉合計 0～2"),
        (f"  - {RULE_3_TO_5}", f"=COUNTIF('異動明細'!J2:J{det_end},\"{RULE_3_TO_5}\")" if changes else 0, "兩倉合計 3～5，超過 1 下調至 1"),
        (f"  - {RULE_OVER_TOTAL}", f"=COUNTIF('異動明細'!J2:J{det_end},\"{RULE_OVER_TOTAL}\")" if changes else 0, "兩倉合計 > 5 且誠品 > 合計"),
        ("未匹配到庫存表但誠品有庫存", f"=COUNTA('未匹配有庫存'!A2:A{um_end})" if unmatched_pos else 0, "請見「未匹配有庫存」工作表"),
        ("待審核數量 ≠ 0 筆數", f"=COUNTA('待審核提醒'!A2:A{pd_end})" if pending_items else 0, "請先確認避免重複申請"),
        ("品號含空白／Tab 字元筆數", len(whitespace_skus), ", ".join(whitespace_skus[:5]) if whitespace_skus else "無"),
    ]
    for r_idx, row in enumerate(summary_rows, start=4):
        for c_idx, val in enumerate(row, start=1):
            cell = ws_sum.cell(r_idx, c_idx, val)
            cell.border = border
            if r_idx == 4:
                cell.font = hdr_font
                cell.fill = hdr_fill
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.font = body_font
                if c_idx == 2:
                    cell.number_format = "#,##0"
                    cell.alignment = Alignment(horizontal="right")

    ws_sum.column_dimensions["A"].width = 40
    ws_sum.column_dimensions["B"].width = 14
    ws_sum.column_dimensions["C"].width = 44

    # Sheet 2: 異動明細
    ws_det = wb.create_sheet("異動明細")
    h_det = [
        "誠品商品碼(13碼)",
        "供應商貨號",
        "商品名稱",
        "本倉",
        "凱耀",
        "兩倉合計",
        "誠品原庫存",
        "調整後目標",
        "異動數量",
        "調整原因",
        "匹配方式",
    ]
    for c, h in enumerate(h_det, 1):
        cell = ws_det.cell(1, c, h)
        cell.font, cell.fill, cell.border = hdr_font, hdr_fill, border
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for r_idx, item in enumerate(changes, start=2):
        vals = [
            item["ecode"],
            item["vsku"],
            item["ename"],
            item["main"],
            item["ky"],
            f"=D{r_idx}+E{r_idx}",
            item["eqty"],
            item["target"],
            f"=H{r_idx}-G{r_idx}",
            item["reason"],
            item["mtype"],
        ]
        for c, v in enumerate(vals, 1):
            cell = ws_det.cell(r_idx, c, v)
            cell.font, cell.border = body_font, border
            if c in (1, 2):
                cell.number_format = "@"
            elif c in (4, 5, 6, 7, 8, 9):
                cell.number_format = "#,##0"
            if item["reason"] == RULE_3_TO_5:
                cell.fill = cap1_fill
            elif item["reason"] == RULE_OVER_TOTAL:
                cell.fill = over_fill

    if changes:
        tr = len(changes) + 2
        ws_det.cell(tr, 3, "合計").font = bold_font
        for col_i in (7, 8, 9):
            col_l = get_column_letter(col_i)
            cell = ws_det.cell(tr, col_i, f"=SUM({col_l}2:{col_l}{tr - 1})")
            cell.number_format = "#,##0"
            cell.font = bold_font
            cell.border = border
        ws_det.cell(tr, 3).border = border

    for i, w in enumerate([18, 18, 48, 8, 8, 10, 12, 12, 10, 28, 14], 1):
        ws_det.column_dimensions[get_column_letter(i)].width = w
    ws_det.freeze_panes = "A2"

    # Sheet 3: 未匹配有庫存
    ws_um = wb.create_sheet("未匹配有庫存")
    h_um = ["誠品商品碼(13碼)", "供應商貨號", "國際條碼(EAN)", "商品名稱", "誠品原庫存", "待審核數量"]
    for c, h in enumerate(h_um, 1):
        cell = ws_um.cell(1, c, h)
        cell.font, cell.fill, cell.border = hdr_font, hdr_fill, border
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for r_idx, item in enumerate(unmatched_pos, start=2):
        vals = [item["ecode"], item["vsku"], item["ean"], item["ename"], item["eqty"], item["epend"]]
        for c, v in enumerate(vals, 1):
            cell = ws_um.cell(r_idx, c, v)
            cell.font, cell.border = body_font, border
            if c in (1, 2, 3):
                cell.number_format = "@"
            elif c in (5, 6):
                cell.number_format = "#,##0"
    for i, w in enumerate([18, 18, 16, 52, 12, 12], 1):
        ws_um.column_dimensions[get_column_letter(i)].width = w
    ws_um.freeze_panes = "A2"

    # Sheet 4: 待審核提醒
    ws_pd = wb.create_sheet("待審核提醒")
    h_pd = ["誠品商品碼(13碼)", "供應商貨號", "商品名稱", "誠品原庫存", "待審核數量"]
    for c, h in enumerate(h_pd, 1):
        cell = ws_pd.cell(1, c, h)
        cell.font, cell.fill, cell.border = hdr_font, hdr_fill, border
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for r_idx, item in enumerate(pending_items, start=2):
        vals = [item["ecode"], item["vsku"], item["ename"], item["eqty"], item["epend"]]
        for c, v in enumerate(vals, 1):
            cell = ws_pd.cell(r_idx, c, v)
            cell.font, cell.border = body_font, border
            if c in (1, 2):
                cell.number_format = "@"
            elif c in (4, 5):
                cell.number_format = "#,##0"
    for i, w in enumerate([18, 18, 52, 12, 12], 1):
        ws_pd.column_dimensions[get_column_letter(i)].width = w
    ws_pd.freeze_panes = "A2"

    wb.save(out_path)


def main() -> None:
    parser = argparse.ArgumentParser(description="產出誠品轉單可銷售數異動申請表與核對明細")
    parser.add_argument("--inventory", required=True, help="公司每日庫存表 xlsx 路徑")
    parser.add_argument("--inventory-sheet", default="每日最新庫存", help="庫存工作表名稱（預設：每日最新庫存）")
    parser.add_argument("--eslite-json", required=True, help="自誠品 SCM 擷取的 JSON 檔案路徑")
    parser.add_argument("--template", required=True, help="誠品官方範本 template_inventory_apply.xlsx 路徑")
    parser.add_argument("--out-dir", required=True, help="輸出資料夾路徑")
    parser.add_argument("--date", default=date.today().isoformat(), help="輸出檔名日期（預設今天 YYYY-MM-DD）")
    args = parser.parse_args()

    inv_path = Path(args.inventory)
    eslite_path = Path(args.eslite_json)
    tpl_path = Path(args.template)
    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    eslite_raw = json.loads(eslite_path.read_text(encoding="utf-8"))
    eslite_rows = eslite_raw["rows"] if isinstance(eslite_raw, dict) and "rows" in eslite_raw else eslite_raw
    eslite_pos_count = sum(1 for r in eslite_rows if len(r) >= 8 and to_int(r[6], 0) > 0)

    by_sku, by_ean, whitespace_skus = load_company_inventory(inv_path, args.inventory_sheet)
    changes, unmatched_pos, pending_items = compute_adjustments(eslite_rows, by_sku, by_ean)

    apply_path = out_dir / f"轉單可銷售數異動申請表_{args.date}.xlsx"
    detail_path = out_dir / f"誠品庫存異動核對明細_{args.date}.xlsx"

    write_apply_workbook(tpl_path, apply_path, changes)
    write_detail_workbook(
        detail_path,
        args.date,
        len(eslite_rows),
        eslite_pos_count,
        changes,
        unmatched_pos,
        pending_items,
        whitespace_skus,
    )

    by_reason = Counter(x["reason"] for x in changes)
    sum_reason = Counter()
    for x in changes:
        sum_reason[x["reason"]] += x["delta"]
    ean_only = sum(1 for x in changes if x["mtype"] == "國際條碼匹配")

    print(f"誠品總商品數：{len(eslite_rows)}（目前庫存 > 0：{eslite_pos_count}）")
    print(f"異動筆數：{len(changes)}（合計異動：{sum(x['delta'] for x in changes)}）")
    for k in RULE_ORDER:
        print(f"  - {k}: {by_reason[k]} 筆，異動 {sum_reason[k]}")
    print(f"僅依國際條碼匹配（異動中）：{ean_only} 筆")
    print(f"未匹配但誠品有庫存：{len(unmatched_pos)} 筆")
    print(f"待審核數量 ≠ 0：{len(pending_items)} 筆")
    if whitespace_skus:
        print(f"品號含空白／Tab 字元：{len(whitespace_skus)} 筆 {whitespace_skus[:5]}")
    print(f"輸出上傳檔：{apply_path}")
    print(f"輸出明細檔：{detail_path}")


if __name__ == "__main__":
    main()
