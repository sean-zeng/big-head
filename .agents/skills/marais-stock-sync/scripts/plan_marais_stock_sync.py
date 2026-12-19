#!/usr/bin/env python3
"""比對公司每日庫存表與 MARAIS（瑪黑）官方匯出 SKU 表（上架中 + 已下架），產出核對明細與任務清單。

使用方式：
    uv run --with openpyxl .agents/skills/marais-stock-sync/scripts/plan_marais_stock_sync.py \
        --inventory workspace/每日庫存表_含凱耀倉.xlsx \
        --on-shelf workspace/tmp/marais_sku_export.xlsx \
        --off-shelf workspace/tmp/marais_off_shelf_export.xlsx \
        --out-dir workspace/outputs/2026-12-19_MARAIS庫存異動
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
RULE_3_TO_5 = "合計 3～5，瑪黑上限 1"
RULE_OVER_TOTAL = "瑪黑大於兩倉合計，下調至合計"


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


def load_company_inventory(path: Path, sheet_name: str) -> dict[str, dict[str, Any]]:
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
    c_name = headers.index("品名") if "品名" in headers else None

    by_sku: dict[str, dict[str, Any]] = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        raw_sku = row[c_sku]
        if raw_sku is None:
            continue
        sku = str(raw_sku).strip()
        if not sku:
            continue
        main_q = to_int(row[c_main], 0)
        ky_q = to_int(row[c_ky], 0)
        name = str(row[c_name]).strip() if c_name is not None and row[c_name] is not None else ""
        rec = {"sku": sku, "name": name, "main": main_q, "ky": ky_q, "total": main_q + ky_q}
        by_sku[sku] = rec
        by_sku[sku.upper()] = rec
    return by_sku


def load_marais_export(path: Path, shelf: str, by_sku: dict[str, dict[str, Any]]) -> list[dict[str, Any]]:
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    rows: list[dict[str, Any]] = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        if len(r) < 6:
            continue
        m_name, m_sku, v_sku, _m_price, m_qty_raw, m_spec = r[:6]
        m_sku_s = str(m_sku or "").strip()
        v_sku_s = str(v_sku or "").strip()
        if not m_sku_s:
            continue
        rec = by_sku.get(v_sku_s) or by_sku.get(v_sku_s.upper()) if v_sku_s else None
        rows.append(
            {
                "shelf": shelf,
                "m_sku": m_sku_s,
                "v_sku": v_sku_s,
                "m_name": str(m_name or "").strip(),
                "m_spec": str(m_spec or "").strip(),
                "m_qty": to_int(m_qty_raw, 0),
                "rec": rec,
            }
        )
    return rows


def analyze(
    on_rows: list[dict[str, Any]],
    off_rows: list[dict[str, Any]],
) -> dict[str, Any]:
    on_down: list[dict[str, Any]] = []
    unmatched_pos: list[dict[str, Any]] = []
    for x in on_rows:
        rec = x["rec"]
        if not rec:
            if x["m_qty"] > 0:
                unmatched_pos.append(x)
            continue
        if x["m_qty"] <= 0:
            continue
        t = rec["total"]
        if t < 3:
            target, reason = 0, RULE_LT3
        elif t <= 5:
            target, reason = 1, RULE_3_TO_5
        else:
            target, reason = t, RULE_OVER_TOTAL
        if x["m_qty"] > target:
            on_down.append({**x, "target": target, "delta": target - x["m_qty"], "reason": reason})

    off_relist: list[dict[str, Any]] = []
    off_1_2: list[dict[str, Any]] = []
    off_zero: list[dict[str, Any]] = []
    for x in off_rows:
        rec = x["rec"]
        if not rec:
            if x["m_qty"] > 0:
                unmatched_pos.append(x)
            continue
        t = rec["total"]
        if t >= 3:
            target = 1 if t <= 5 else t
            note = "合計 3～5，建議上架設 1" if t <= 5 else f"合計 {t}，填滿兩倉合計"
            off_relist.append({**x, "target": target, "delta": target - x["m_qty"], "note": note})
        elif t > 0:
            off_1_2.append(x)
        else:
            off_zero.append(x)

    # 找出準備重上架的主商品下，公司庫存 < 3 且瑪黑原庫存 > 0 的子規格（必須先歸零避免誤賣）
    relist_parents = {x["m_name"] for x in off_relist}
    relist_sku_set = {x["m_sku"] for x in off_relist}
    zero_siblings: list[dict[str, Any]] = []
    for x in off_rows:
        if x["m_name"] in relist_parents and x["m_sku"] not in relist_sku_set:
            t = x["rec"]["total"] if x["rec"] else None
            if x["m_qty"] > 0 and (t is None or t < 3):
                zero_siblings.append({**x, "target": 0, "delta": -x["m_qty"]})

    # 偵測重複綁定同一個供應商SKU
    all_vskus = Counter(x["v_sku"] for x in on_rows + off_rows if x["v_sku"])
    dup_vskus = sorted(k for k, v in all_vskus.items() if v > 1)

    on_down.sort(key=lambda i: (i["reason"], i["delta"], i["m_sku"]))
    off_relist.sort(key=lambda i: (-i["rec"]["total"], i["m_sku"]))

    return {
        "on_down": on_down,
        "off_relist": off_relist,
        "zero_siblings": zero_siblings,
        "off_1_2": off_1_2,
        "off_zero": off_zero,
        "unmatched_pos": unmatched_pos,
        "dup_vskus": dup_vskus,
        "relist_parents": sorted(relist_parents),
    }


def write_report(
    out_path: Path,
    run_date: str,
    on_count: int,
    off_count: int,
    res: dict[str, Any],
) -> None:
    wb = openpyxl.Workbook()
    hdr_font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    hdr_fill = PatternFill("solid", fgColor="2C4D5E")
    body_font = Font(name="Arial", size=10)
    zero_fill = PatternFill("solid", fgColor="FCE4D6")
    cap1_fill = PatternFill("solid", fgColor="FFF2CC")
    green_fill = PatternFill("solid", fgColor="E2EFDA")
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

    # Sheet 1: 總覽統計
    ws_sum = wb.active
    ws_sum.title = "總覽統計"
    ws_sum["A1"] = "MARAIS（瑪黑）全商品庫存核對總覽"
    ws_sum["A1"].font = Font(name="Arial", size=14, bold=True)
    ws_sum["A2"] = f"比對日期：{run_date} ｜ 官方匯出檔（供應商SKU 精準比對）｜ 尚未修改瑪黑後台"
    ws_sum["A2"].font = Font(name="Arial", size=10, color="666666")

    on_end = max(len(res["on_down"]) + 1, 2)
    re_end = max(len(res["off_relist"]) + 1, 2)
    zs_end = max(len(res["zero_siblings"]) + 1, 2)
    summary_rows = [
        ("統計項目", "數值", "說明"),
        ("上架中 SKU 總數", on_count, "自「上架中」匯出"),
        ("上架中 — 建議需下調 SKU", f"=COUNTA('上架中_需下調'!A2:A{on_end})" if res["on_down"] else 0, "僅針對瑪黑目前庫存 > 目標庫存"),
        ("上架中 — 建議異動總數", f"=SUM('上架中_需下調'!J2:J{on_end})" if res["on_down"] else 0, "負數代表下調"),
        ("已下架 SKU 總數", off_count, "自「已下架」匯出"),
        ("已下架 — 建議重新上架 SKU（合計 ≥ 3）", f"=COUNTA('已下架_建議重上架'!A2:A{re_end})" if res["off_relist"] else 0, f"共 {len(res['relist_parents'])} 個主商品"),
        ("重上架前 — 需先歸零子規格", f"=COUNTA('重上架前_需歸零子規格'!A2:A{zs_end})" if res["zero_siblings"] else 0, "同主商品下庫存 < 3 且瑪黑 > 0 的子規格"),
        ("已下架 — 公司剩 1～2 件", len(res["off_1_2"]), "未達 ≥ 3 門檻，建議維持下架"),
        ("已下架 — 公司庫存 0 件", len(res["off_zero"]), "無需處理"),
        ("未匹配但瑪黑庫存 > 0", len(res["unmatched_pos"]), "請見「未匹配有庫存」工作表"),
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
    ws_sum.column_dimensions["B"].width = 14
    ws_sum.column_dimensions["C"].width = 44

    # Sheet 2: 上架中_需下調
    ws_on = wb.create_sheet("上架中_需下調")
    style_header(
        ws_on,
        ["瑪黑SKU", "供應商SKU(品號)", "瑪黑商品名稱", "規格", "本倉", "凱耀", "兩倉合計", "瑪黑目前庫存", "調整後目標", "建議異動數量", "調整原因"],
        [13, 18, 44, 20, 8, 8, 10, 13, 12, 13, 26],
    )
    for r_idx, x in enumerate(res["on_down"], 2):
        r = x["rec"]
        vals = [x["m_sku"], x["v_sku"], x["m_name"], x["m_spec"], r["main"], r["ky"], f"=E{r_idx}+F{r_idx}", x["m_qty"], x["target"], f"=I{r_idx}-H{r_idx}", x["reason"]]
        for c, v in enumerate(vals, 1):
            cell = ws_on.cell(r_idx, c, v)
            cell.font, cell.border = body_font, border
            if c in (1, 2):
                cell.number_format = "@"
            elif c in (5, 6, 7, 8, 9, 10):
                cell.number_format = "#,##0"
            cell.fill = zero_fill if x["reason"] == RULE_LT3 else cap1_fill

    # Sheet 3: 已下架_建議重上架
    ws_re = wb.create_sheet("已下架_建議重上架")
    style_header(
        ws_re,
        ["瑪黑SKU", "供應商SKU(品號)", "瑪黑商品名稱", "規格", "本倉", "凱耀", "兩倉合計", "瑪黑原庫存", "建議上架庫存", "異動差值", "說明"],
        [13, 18, 44, 20, 8, 8, 10, 12, 14, 12, 34],
    )
    for r_idx, x in enumerate(res["off_relist"], 2):
        r = x["rec"]
        vals = [x["m_sku"], x["v_sku"], x["m_name"], x["m_spec"], r["main"], r["ky"], f"=E{r_idx}+F{r_idx}", x["m_qty"], x["target"], f"=I{r_idx}-H{r_idx}", x["note"]]
        for c, v in enumerate(vals, 1):
            cell = ws_re.cell(r_idx, c, v)
            cell.font, cell.border = body_font, border
            if c in (1, 2):
                cell.number_format = "@"
            elif c in (5, 6, 7, 8, 9, 10):
                cell.number_format = "#,##0"
            cell.fill = green_fill if r["total"] > 5 else cap1_fill

    # Sheet 4: 重上架前_需歸零子規格
    ws_zs = wb.create_sheet("重上架前_需歸零子規格")
    style_header(
        ws_zs,
        ["瑪黑SKU", "供應商SKU(品號)", "瑪黑商品名稱", "規格", "公司總庫存", "瑪黑原庫存", "目標庫存"],
        [13, 18, 44, 20, 12, 12, 10],
    )
    for r_idx, x in enumerate(res["zero_siblings"], 2):
        t = x["rec"]["total"] if x["rec"] else "未匹配"
        vals = [x["m_sku"], x["v_sku"], x["m_name"], x["m_spec"], t, x["m_qty"], 0]
        for c, v in enumerate(vals, 1):
            cell = ws_zs.cell(r_idx, c, v)
            cell.font, cell.border = body_font, border
            if c in (1, 2):
                cell.number_format = "@"

    # Sheet 5: 已下架_剩1至2件
    ws_12 = wb.create_sheet("已下架_剩1至2件")
    style_header(
        ws_12,
        ["瑪黑SKU", "供應商SKU(品號)", "瑪黑商品名稱", "規格", "本倉", "凱耀", "兩倉合計", "瑪黑原庫存"],
        [13, 18, 44, 20, 8, 8, 10, 12],
    )
    for r_idx, x in enumerate(res["off_1_2"], 2):
        r = x["rec"]
        vals = [x["m_sku"], x["v_sku"], x["m_name"], x["m_spec"], r["main"], r["ky"], f"=E{r_idx}+F{r_idx}", x["m_qty"]]
        for c, v in enumerate(vals, 1):
            cell = ws_12.cell(r_idx, c, v)
            cell.font, cell.border = body_font, border
            if c in (1, 2):
                cell.number_format = "@"

    # Sheet 6: 未匹配有庫存
    ws_um = wb.create_sheet("未匹配有庫存")
    style_header(
        ws_um,
        ["分頁", "瑪黑SKU", "供應商SKU", "瑪黑商品名稱", "規格", "瑪黑庫存"],
        [10, 13, 18, 44, 20, 12],
    )
    for r_idx, x in enumerate(res["unmatched_pos"], 2):
        vals = [x["shelf"], x["m_sku"], x["v_sku"], x["m_name"], x["m_spec"], x["m_qty"]]
        for c, v in enumerate(vals, 1):
            cell = ws_um.cell(r_idx, c, v)
            cell.font, cell.border = body_font, border
            if c in (2, 3):
                cell.number_format = "@"

    wb.save(out_path)


def main() -> None:
    parser = argparse.ArgumentParser(description="產出 MARAIS（瑪黑）全商品庫存同步計畫與核對明細")
    parser.add_argument("--inventory", required=True, help="公司每日庫存表 xlsx 路徑")
    parser.add_argument("--inventory-sheet", default="每日最新庫存", help="庫存工作表名稱")
    parser.add_argument("--on-shelf", required=True, help="瑪黑上架中匯出 xlsx 路徑")
    parser.add_argument("--off-shelf", required=True, help="瑪黑已下架匯出 xlsx 路徑")
    parser.add_argument("--out-dir", required=True, help="輸出資料夾路徑")
    parser.add_argument("--date", default=date.today().isoformat(), help="輸出檔名日期 YYYY-MM-DD")
    args = parser.parse_args()

    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    by_sku = load_company_inventory(Path(args.inventory), args.inventory_sheet)
    on_rows = load_marais_export(Path(args.on_shelf), "上架中", by_sku)
    off_rows = load_marais_export(Path(args.off_shelf), "已下架", by_sku)
    res = analyze(on_rows, off_rows)

    xlsx_path = out_dir / f"MARAIS庫存異動核對明細_{args.date}.xlsx"
    json_path = out_dir / f"marais_sync_plan_{args.date}.json"
    write_report(xlsx_path, args.date, len(on_rows), len(off_rows), res)

    plan_payload = {
        "date": args.date,
        "on_shelf_down": [{"sku": x["m_sku"], "v_sku": x["v_sku"], "cur": x["m_qty"], "target": x["target"], "delta": x["delta"]} for x in res["on_down"]],
        "off_shelf_relist": [{"sku": x["m_sku"], "v_sku": x["v_sku"], "cur": x["m_qty"], "target": x["target"], "delta": x["delta"], "name": x["m_name"]} for x in res["off_relist"]],
        "zero_siblings_before_relist": [{"sku": x["m_sku"], "v_sku": x["v_sku"], "cur": x["m_qty"], "target": 0, "name": x["m_name"]} for x in res["zero_siblings"]],
        "relist_parents": res["relist_parents"],
    }
    json_path.write_text(json.dumps(plan_payload, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"上架中 SKU：{len(on_rows)}，需下調：{len(res['on_down'])} 筆（異動合計：{sum(x['delta'] for x in res['on_down'])}）")
    print(f"已下架 SKU：{len(off_rows)}，建議重上架：{len(res['off_relist'])} 筆（共 {len(res['relist_parents'])} 個主商品）")
    print(f"重上架前需先歸零子規格：{len(res['zero_siblings'])} 筆")
    print(f"已下架剩 1～2 件：{len(res['off_1_2'])} 筆，0 件：{len(res['off_zero'])} 筆")
    print(f"未匹配但瑪黑庫存 > 0：{len(res['unmatched_pos'])} 筆")
    print(f"重複供應商SKU 數量：{len(res['dup_vskus'])}")
    print(f"輸出核對檔：{xlsx_path}")
    print(f"輸出計畫檔：{json_path}")


if __name__ == "__main__":
    main()
