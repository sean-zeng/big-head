#!/usr/bin/env python3
"""比對公司每日庫存表與博客來百貨轉單可供貨量資料，產出核對明細與任務清單。

使用方式：
    uv run --with openpyxl .agents/skills/books-stock-sync/scripts/plan_books_stock_sync.py \
        --inventory workspace/每日庫存表_含凱耀倉.xlsx \
        --books-json workspace/tmp/books_inventory_merged.json \
        --platform-total 294 \
        --out-dir workspace/outputs/2026-12-19_博客來庫存異動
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
RULE_3_TO_5 = "合計 3～5，博客來上限 1"
RULE_OVER_TOTAL = "博客來大於兩倉合計，下調至合計"
RULE_ORDER = {RULE_LT3: 0, RULE_3_TO_5: 1, RULE_OVER_TOTAL: 2}


def to_int(val: Any, default: int = 0) -> int:
    if val is None or isinstance(val, bool):
        return default
    if isinstance(val, (int, float)):
        return int(val)
    s = str(val).strip().replace(",", "")
    try:
        return int(float(s))
    except ValueError:
        return default


def load_company_inventory(
    path: Path, sheet_name: str
) -> tuple[dict[str, dict[str, Any]], dict[str, dict[str, Any]]]:
    wb = openpyxl.load_workbook(path, data_only=True)
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"找不到工作表 '{sheet_name}'，可用：{wb.sheetnames}")
    ws = wb[sheet_name]
    headers = [str(ws.cell(1, c).value or "").strip() for c in range(1, ws.max_column + 1)]
    for req in ("品號", "本倉", "凱耀"):
        if req not in headers:
            raise ValueError(f"缺少必要欄位 '{req}'，目前欄位：{headers}")

    c_sku = headers.index("品號")
    c_main = headers.index("本倉")
    c_ky = headers.index("凱耀")
    c_ean = headers.index("國際條碼") if "國際條碼" in headers else None
    c_name = headers.index("品名") if "品名" in headers else None

    by_sku: dict[str, dict[str, Any]] = {}
    by_ean: dict[str, dict[str, Any]] = {}
    for r in ws.iter_rows(min_row=2, values_only=True):
        raw_sku = r[c_sku]
        if raw_sku is None:
            continue
        sku = str(raw_sku).strip()
        if not sku:
            continue
        m = to_int(r[c_main], 0)
        k = to_int(r[c_ky], 0)
        ean = str(r[c_ean]).strip() if c_ean is not None and r[c_ean] is not None else ""
        name = str(r[c_name]).strip() if c_name is not None and r[c_name] is not None else ""
        rec = {"sku": sku, "name": name, "main": m, "ky": k, "total": m + k, "ean": ean}
        by_sku[sku] = rec
        by_sku[sku.upper()] = rec
        if ean:
            by_ean[ean] = rec
            by_ean[ean.lstrip("0")] = rec
    return by_sku, by_ean


def analyze(
    rows: list[list[Any]],
    by_sku: dict[str, dict[str, Any]],
    by_ean: dict[str, dict[str, Any]],
) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]]]:
    all_items: list[dict[str, Any]] = []
    changes: list[dict[str, Any]] = []
    unmatched_pos: list[dict[str, Any]] = []
    seen: set[str] = set()

    for r in rows:
        if len(r) < 6:
            continue
        cat, item_id, name, ean_c, vsku_c, bqty_raw = r[:6]
        item_id_s = str(item_id or "").strip()
        if not item_id_s or item_id_s in seen:
            continue
        seen.add(item_id_s)
        vsku_s = str(vsku_c or "").strip()
        ean_s = str(ean_c or "").strip()
        bqty = to_int(bqty_raw, 0)

        rec = None
        mtype = "未匹配"
        if vsku_s and (vsku_s in by_sku or vsku_s.upper() in by_sku):
            rec = by_sku.get(vsku_s) or by_sku.get(vsku_s.upper())
            mtype = "廠商貨號匹配"
        elif ean_s and (ean_s in by_ean or ean_s.lstrip("0") in by_ean):
            rec = by_ean.get(ean_s) or by_ean.get(ean_s.lstrip("0"))
            mtype = "條碼匹配"

        obj: dict[str, Any] = {
            "cat": str(cat or "").strip(),
            "item_id": item_id_s,
            "name": str(name or "").strip(),
            "barcode": ean_s,
            "vsku": vsku_s,
            "bqty": bqty,
            "mtype": mtype,
            "main": rec["main"] if rec else None,
            "ky": rec["ky"] if rec else None,
            "total": rec["total"] if rec else None,
            "target": None,
            "delta": 0,
            "reduce": 0,
            "reason": "",
        }
        if rec and bqty > 0:
            t = rec["total"]
            if t < 3:
                target, reason = 0, RULE_LT3
            elif t <= 5:
                target, reason = 1, RULE_3_TO_5
            else:
                target, reason = t, RULE_OVER_TOTAL
            if bqty > target:
                obj["target"] = target
                obj["delta"] = target - bqty
                obj["reduce"] = bqty - target
                obj["reason"] = reason
                changes.append(obj)
        elif not rec and bqty > 0:
            unmatched_pos.append(obj)
        all_items.append(obj)

    changes.sort(key=lambda x: (RULE_ORDER[x["reason"]], x["cat"], x["delta"], x["vsku"]))
    return all_items, changes, unmatched_pos


def write_report(
    out_path: Path,
    run_date: str,
    platform_total: int | None,
    all_items: list[dict[str, Any]],
    changes: list[dict[str, Any]],
    unmatched_pos: list[dict[str, Any]],
) -> None:
    wb = openpyxl.Workbook()
    hdr_font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    hdr_fill = PatternFill("solid", fgColor="3B6E3C")
    body_font = Font(name="Arial", size=10)
    bold_font = Font(name="Arial", size=10, bold=True)
    zero_fill = PatternFill("solid", fgColor="FCE4D6")
    cap1_fill = PatternFill("solid", fgColor="FFF2CC")
    over_fill = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(border_style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def style_header(ws, headers, widths):
        for c, h in enumerate(headers, 1):
            cell = ws.cell(1, c, h)
            cell.font, cell.fill, cell.border = hdr_font, hdr_fill, border
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A2"

    cat_cnt = Counter(x["cat"] for x in all_items)
    chg_end = max(len(changes) + 1, 2)
    um_end = max(len(unmatched_pos) + 1, 2)

    ws_sum = wb.active
    ws_sum.title = "總覽統計"
    ws_sum["A1"] = "博客來供應鏈平台 — 百貨轉單可供貨量異動核對總覽"
    ws_sum["A1"].font = Font(name="Arial", size=14, bold=True)
    ws_sum["A2"] = f"比對日期：{run_date} ｜ 尚未修改博客來後台"
    ws_sum["A2"].font = Font(name="Arial", size=10, color="666666")

    summary_rows = [
        ("統計項目", "數值", "說明"),
        ("博客來平台「總計」筆數", platform_total if platform_total is not None else len(all_items), "百貨轉單可供貨量異動（上架商品）"),
        ("實際擷取並比對獨特筆數", len(all_items), "依公司品號查詢＋預設第 1 頁去重合併"),
        ("業種分佈", ", ".join(f"{k}: {v}" for k, v in cat_cnt.most_common()), "含全部業種"),
        ("博客來目前可供貨量 > 0 筆數", sum(1 for x in all_items if x["bqty"] > 0), "僅針對 > 0 的商品檢查下調"),
        ("成功匹配公司庫存表筆數", sum(1 for x in all_items if x["mtype"] != "未匹配"), "廠商貨號精準匹配＋條碼備援"),
        ("本次建議需下調筆數", f"=COUNTA('需異動清單'!A2:A{chg_end})" if changes else 0, "依 <3調0、3~5上限1、>5不超過合計"),
        ("本次建議減少總數量", f"=SUM('需異動清單'!K2:K{chg_end})" if changes else 0, "填入「可賣數量減少多少數量」欄之正數"),
        (f"  - {RULE_LT3}", f"=COUNTIF('需異動清單'!L2:L{chg_end},\"{RULE_LT3}\")" if changes else 0, "兩倉合計 0～2"),
        (f"  - {RULE_3_TO_5}", f"=COUNTIF('需異動清單'!L2:L{chg_end},\"{RULE_3_TO_5}\")" if changes else 0, "兩倉合計 3～5，超過 1 下調至 1"),
        (f"  - {RULE_OVER_TOTAL}", f"=COUNTIF('需異動清單'!L2:L{chg_end},\"{RULE_OVER_TOTAL}\")" if changes else 0, "兩倉合計 > 5 且博客來 > 合計"),
        ("未匹配但博客來可供貨量 > 0", f"=COUNTA('未匹配有庫存'!A2:A{um_end})" if unmatched_pos else 0, "請見「未匹配有庫存」工作表"),
    ]
    for r_idx, row in enumerate(summary_rows, start=4):
        for c_idx, val in enumerate(row, start=1):
            cell = ws_sum.cell(r_idx, c_idx, val)
            cell.border = border
            if r_idx == 4:
                cell.font, cell.fill = hdr_font, hdr_fill
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.font = body_font
                if c_idx == 2:
                    cell.number_format = "#,##0"
                    cell.alignment = Alignment(horizontal="right")
    ws_sum.column_dimensions["A"].width = 40
    ws_sum.column_dimensions["B"].width = 24
    ws_sum.column_dimensions["C"].width = 46

    ws_chg = wb.create_sheet("需異動清單")
    style_header(
        ws_chg,
        ["業種", "店內碼", "廠商貨號(品號)", "商品名稱", "本倉", "凱耀", "兩倉合計", "博客來原量", "調整後目標", "異動差值", "填寫「減少多少數量」", "調整原因", "匹配方式"],
        [10, 14, 18, 44, 8, 8, 10, 12, 12, 10, 20, 28, 14],
    )
    for r_idx, x in enumerate(changes, 2):
        vals = [x["cat"], x["item_id"], x["vsku"], x["name"], x["main"], x["ky"], f"=E{r_idx}+F{r_idx}", x["bqty"], x["target"], f"=I{r_idx}-H{r_idx}", f"=H{r_idx}-I{r_idx}", x["reason"], x["mtype"]]
        for c, v in enumerate(vals, 1):
            cell = ws_chg.cell(r_idx, c, v)
            cell.font, cell.border = body_font, border
            if c in (2, 3):
                cell.number_format = "@"
            elif c in (5, 6, 7, 8, 9, 10, 11):
                cell.number_format = "#,##0"
            cell.fill = zero_fill if x["reason"] == RULE_LT3 else (cap1_fill if x["reason"] == RULE_3_TO_5 else over_fill)
    if changes:
        tr = len(changes) + 2
        ws_chg.cell(tr, 4, "合計").font = bold_font
        ws_chg.cell(tr, 4).border = border
        for col_i in (8, 9, 10, 11):
            col_l = get_column_letter(col_i)
            cell = ws_chg.cell(tr, col_i, f"=SUM({col_l}2:{col_l}{tr - 1})")
            cell.number_format = "#,##0"
            cell.font = bold_font
            cell.border = border

    ws_um = wb.create_sheet("未匹配有庫存")
    style_header(ws_um, ["業種", "店內碼", "廠商貨號", "條碼", "商品名稱", "博客來可供貨量"], [10, 14, 18, 16, 48, 14])
    for r_idx, x in enumerate(unmatched_pos, 2):
        for c, v in enumerate([x["cat"], x["item_id"], x["vsku"], x["barcode"], x["name"], x["bqty"]], 1):
            cell = ws_um.cell(r_idx, c, v)
            cell.font, cell.border = body_font, border
            if c in (2, 3, 4):
                cell.number_format = "@"
            elif c == 6:
                cell.number_format = "#,##0"

    ws_all = wb.create_sheet("全部比對明細")
    style_header(ws_all, ["業種", "店內碼", "廠商貨號(品號)", "商品名稱", "博客來原量", "本倉", "凱耀", "兩倉合計", "調整後目標", "異動差值", "調整原因", "匹配方式"], [10, 14, 18, 44, 12, 8, 8, 10, 12, 10, 28, 14])
    for r_idx, x in enumerate(all_items, 2):
        for c, v in enumerate([x["cat"], x["item_id"], x["vsku"], x["name"], x["bqty"], x["main"], x["ky"], x["total"], x["target"], x["delta"], x["reason"], x["mtype"]], 1):
            cell = ws_all.cell(r_idx, c, v)
            cell.font, cell.border = body_font, border
            if c in (2, 3):
                cell.number_format = "@"
            elif c in (5, 6, 7, 8, 9, 10):
                cell.number_format = "#,##0"
            if x["delta"] < 0:
                cell.fill = zero_fill

    wb.save(out_path)


def main() -> None:
    parser = argparse.ArgumentParser(description="產出博客來轉單可供貨量異動核對明細與任務清單")
    parser.add_argument("--inventory", required=True, help="公司每日庫存表 xlsx 路徑")
    parser.add_argument("--inventory-sheet", default="每日最新庫存", help="庫存工作表名稱")
    parser.add_argument("--books-json", required=True, help="自博客來擷取並去重後的 JSON 路徑")
    parser.add_argument("--platform-total", type=int, default=None, help="博客來頁面顯示的總計筆數")
    parser.add_argument("--out-dir", required=True, help="輸出資料夾路徑")
    parser.add_argument("--date", default=date.today().isoformat(), help="輸出檔名日期 YYYY-MM-DD")
    args = parser.parse_args()

    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    by_sku, by_ean = load_company_inventory(Path(args.inventory), args.inventory_sheet)
    raw = json.loads(Path(args.books_json).read_text(encoding="utf-8"))
    rows = raw["rows"] if isinstance(raw, dict) and "rows" in raw else raw

    all_items, changes, unmatched_pos = analyze(rows, by_sku, by_ean)
    xlsx_path = out_dir / f"博客來庫存異動核對明細_{args.date}.xlsx"
    json_path = out_dir / f"books_sync_plan_{args.date}.json"
    write_report(xlsx_path, args.date, args.platform_total, all_items, changes, unmatched_pos)

    payload = {
        "date": args.date,
        "adjustments": [
            {"item_id": x["item_id"], "vsku": x["vsku"], "cur": x["bqty"], "target": x["target"], "reduce": x["reduce"], "reason": x["reason"]}
            for x in changes
        ],
    }
    json_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"獨特筆數：{len(all_items)}（可供貨量 > 0：{sum(1 for x in all_items if x['bqty'] > 0)}）")
    print(f"需下調筆數：{len(changes)} 筆（減少總數量：{sum(x['reduce'] for x in changes)}）")
    by_r = Counter(x["reason"] for x in changes)
    for k in RULE_ORDER:
        print(f"  - {k}: {by_r[k]} 筆")
    print(f"未匹配但可供貨量 > 0：{len(unmatched_pos)} 筆")
    print(f"輸出核對檔：{xlsx_path}")
    print(f"輸出計畫檔：{json_path}")


if __name__ == "__main__":
    main()
