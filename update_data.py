#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
竞品短剧看板 · 数据一键更新脚本
================================

功能：把新导出的 Excel / CSV 放进本文件夹，运行本脚本即可自动识别两张表、
完成清洗与跨表关联，并覆盖生成 data.json。

用法：
    python3 update_data.py                          # 自动扫描当前目录中的新表
    python3 update_data.py --ranking 官网榜单.xlsx --buying 广大大.xlsx
    python3 update_data.py --from-raw               # 使用内置的飞书原始导出 JSON 重新生成

依赖：
    pip install openpyxl        # 仅在读取 .xlsx / .xls 时需要；CSV 不需要

识别规则：
    - 含「英文名 + 所属平台 + 榜单类型 + 上周期是否出现」→ 官网榜单表
    - 含「英文名 + 上线平台 + 消耗总额」            → 广大大买量表
    - 也支持直接读取本脚本自带的 raw_sheet1.json / raw_sheet2.json（飞书导出格式）
"""

import argparse
import csv
import datetime as dt
import io
import json
import os
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent

# ---------------------------------------------------------------- 清洗规则

PLATFORM_MAP = {
    "netshort": "NetShort",
    "reelshort": "ReelShort",
    "reel short": "ReelShort",
    "reelshorttv": "ReelShort",
    "dramabox": "DramaBox",
    "shortmax": "ShortMax",
    "goodshort": "GoodShort",
    "moboshort": "MoboShort",
    "moboreels": "MoboReels",
    "melolo": "Melolo",
    "vibeshort": "VibeShort",
    "flexshort": "FlexShort",
    "flickreel": "FlickReel",
    "kalos": "Kalos",
    "tiktok": "TikTok",
    "kwai": "Kwai",
}

GENRE_MAP = {
    "真人": "真人", "真人剧": "真人", "真人短剧": "真人", "live": "真人",
    "ai仿真人": "AI仿真人", "ai 仿真人": "AI仿真人", "aisimulated": "AI仿真人",
    "ai漫剧": "AI漫剧", "ai 漫剧": "AI漫剧", "aicomic": "AI漫剧",
}


def s(value) -> str:
    """统一转字符串并去掉首尾空白（含全角空格）。"""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).replace("\u3000", " ").strip()


def norm_name(value: str) -> str:
    """跨表关联键：忽略大小写与首尾空格。"""
    return s(value).lower()


def norm_platform(value) -> str:
    raw = s(value)
    key = re.sub(r"\s+", " ", raw.lower())
    if key in PLATFORM_MAP:
        return PLATFORM_MAP[key]
    # 未收录平台：按单词首字母大写兜底，保持展示一致性
    return re.sub(r"\b[a-z]", lambda m: m.group(0).upper(), key)


def norm_genre(value) -> str:
    raw = s(value)
    return GENRE_MAP.get(raw.lower(), raw)


def split_tags(value) -> list:
    """同时兼容英文逗号、中文顿号、中文逗号、分号拆分标签。"""
    raw = s(value)
    if not raw:
        return []
    parts = re.split(r"[,，、;；|]", raw)
    return [p.strip() for p in parts if p.strip()]


def parse_consumption(value) -> float:
    """275w -> 275.0（单位：万）；兼容千分位、万、加号、纯数字。"""
    raw = s(value).lower().replace(",", "").replace("，", "")
    raw = raw.replace("w", "").replace("万", "").replace("+", "").strip()
    if not raw:
        return 0.0
    m = re.search(r"-?\d+(?:\.\d+)?", raw)
    return float(m.group(0)) if m else 0.0


def parse_date(value) -> str:
    """26.11.14 / 2026.11.4 / 2026-11-04 / Excel 日期 → YYYY-MM-DD。"""
    if isinstance(value, (dt.datetime, dt.date)):
        return value.strftime("%Y-%m-%d")
    raw = s(value)
    if not raw:
        return ""
    m = re.match(r"^(\d{2,4})[.\-/年](\d{1,2})[.\-/月](\d{1,2})", raw)
    if not m:
        return raw
    year, month, day = (int(x) for x in m.groups())
    if year < 100:
        year += 2000
    try:
        return dt.date(year, month, day).isoformat()
    except ValueError:
        return raw


def parse_bool(value) -> bool:
    raw = s(value)
    return raw in {"是", "yes", "Yes", "YES", "true", "True", "TRUE", "1", "Y", "y"}


def parse_int(value):
    raw = s(value).replace(",", "")
    m = re.search(r"\d+", raw)
    return int(m.group(0)) if m else None


# ---------------------------------------------------------------- 读取输入

def rows_from_feishu_json(path: Path) -> list:
    """读取 lark-cli +csv-get --output-path 导出的 JSON。"""
    obj = json.loads(path.read_text(encoding="utf-8"))
    data = obj.get("data", obj)
    csv_text = data.get("annotated_csv", "")
    lines = [re.sub(r"^\[row=\d+\]\s?", "", line) for line in csv_text.splitlines()]
    lines = [line for line in lines if line.strip()]
    return list(csv.DictReader(io.StringIO("\n".join(lines))))


def rows_from_csv(path: Path) -> list:
    for enc in ("utf-8-sig", "gb18030", "utf-16"):
        try:
            with path.open("r", encoding=enc, newline="") as f:
                return list(csv.DictReader(f))
        except UnicodeDecodeError:
            continue
    raise ValueError(f"无法识别 CSV 编码：{path.name}")


def rows_from_excel(path: Path) -> list:
    try:
        from openpyxl import load_workbook
    except ImportError:
        raise RuntimeError("读取 Excel 需要 openpyxl，请先运行：pip install openpyxl")
    wb = load_workbook(path, read_only=True, data_only=True)
    for ws in wb.worksheets:
        raw = list(ws.iter_rows(values_only=True))
        if not raw:
            continue
        # 在前 10 行内寻找表头行
        for i, row in enumerate(raw[:10]):
            header = [s(v) for v in row]
            if "英文名" in header:
                records = []
                for values in raw[i + 1:]:
                    if not any(s(v) for v in values):
                        continue
                    records.append({header[j]: values[j] if j < len(values) else ""
                                    for j in range(len(header)) if header[j]})
                if records:
                    wb.close()
                    return records
        continue
    wb.close()
    raise ValueError(f"未在 {path.name} 中找到包含「英文名」的表头行")


def rows_from_any(path: Path) -> list:
    ext = path.suffix.lower()
    if ext == ".json":
        return rows_from_feishu_json(path)
    if ext == ".csv":
        return rows_from_csv(path)
    if ext in (".xlsx", ".xlsm", ".xltx", ".xls"):
        return rows_from_excel(path)
    raise ValueError(f"不支持的文件类型：{path.name}")


def table_type(rows: list) -> str:
    if not rows:
        return "unknown"
    keys = {s(k) for k in rows[0].keys()}
    if {"英文名", "所属平台", "榜单类型"} <= keys:
        return "ranking"
    if {"英文名", "上线平台", "消耗总额"} <= keys:
        return "buying"
    return "unknown"


def pick(headers: list, name: str, default=""):
    """兼容表头带空格/括号备注的写法。"""
    for h in headers:
        if s(h) == name:
            return s(h)
    for h in headers:
        if name in s(h):
            return s(h)
    return default


def get(row: dict, name: str, default=""):
    key = pick(list(row.keys()), name)
    return row.get(key, default) if key else default


# ---------------------------------------------------------------- 清洗 & 关联

def clean_ranking(rows: list) -> list:
    out = []
    for r in rows:
        if not s(get(r, "英文名")):
            continue
        out.append({
            "英文名": s(get(r, "英文名")),
            "所属平台": norm_platform(get(r, "所属平台")),
            "榜单类型": s(get(r, "榜单类型")),
            "国家/地区": s(get(r, "国家/地区")),
            "体裁类型": norm_genre(get(r, "体裁类型")),
            "男/女频": s(get(r, "男/女频")),
            "一级标签": s(get(r, "一级标签")),
            "二级标签": split_tags(get(r, "二级标签")),
            "上线状态": s(get(r, "上线状态")),
            "英文简介": s(get(r, "英文简介")),
            "集数": parse_int(get(r, "集数")),
            "付费集": s(get(r, "付费集")),
            "上周期是否出现": parse_bool(get(r, "上周期是否出现")),
            "上线日期": "",
            "主题材": s(get(r, "一级标签")),
            "核心高概念": "",
            "消耗总额": 0.0,
            "双高爆款": False,
        })
    return out


def clean_buying(rows: list) -> list:
    out = []
    for r in rows:
        if not s(get(r, "英文名")):
            continue
        out.append({
            "英文名": s(get(r, "英文名")),
            "上线平台": norm_platform(get(r, "上线平台")),
            "上线日期": parse_date(get(r, "上线日期")),
            "国家/地区": s(get(r, "国家/地区")),
            "体裁类型": norm_genre(get(r, "体裁类型")),
            "男/女频": s(get(r, "男/女频")),
            "简介": s(get(r, "简介")),
            "主题材": s(get(r, "主题材")),
            "二级标签": split_tags(get(r, "二级标签")),
            "核心高概念": s(get(r, "核心高概念")),
            "上线状态": s(get(r, "上线状态")),
            "消耗总额": parse_consumption(get(r, "消耗总额")),
            "热门筛选": s(get(r, "热门筛选")),
            "集数": None,
            "付费集": "",
            "一级标签": s(get(r, "主题材")),
            "上周期是否出现": False,
            "双高爆款": False,
        })
    return out


def build_data(ranking_rows: list, buying_rows: list, meta: dict) -> dict:
    ranking = clean_ranking(ranking_rows)
    buying = clean_buying(buying_rows)

    # 以「英文名」（忽略大小写与首尾空格）为键关联
    ranking_by_name = {}
    for item in ranking:
        ranking_by_name.setdefault(norm_name(item["英文名"]), []).append(item)
    buying_by_name = {}
    for item in buying:
        buying_by_name.setdefault(norm_name(item["英文名"]), []).append(item)

    overlaps = set(ranking_by_name) & set(buying_by_name)
    for name in overlaps:
        rank_items = ranking_by_name[name]
        buy_items = buying_by_name[name]
        total = sum(x["消耗总额"] for x in buy_items)
        first_rank = rank_items[0]
        for item in buy_items:
            item["双高爆款"] = True
            item["消耗总额"] = item["消耗总额"] or total
            item["集数"] = item["集数"] or first_rank["集数"]
            item["付费集"] = item["付费集"] or first_rank["付费集"]
            item["上周期是否出现"] = any(not x["上周期是否出现"] for x in rank_items)
        for item in rank_items:
            item["双高爆款"] = True
            item["消耗总额"] = total
            item["上线日期"] = buy_items[0]["上线日期"]

    payload = {
        "meta": {
            "generated_at": dt.datetime.now().astimezone().isoformat(timespec="seconds"),
            "consumption_unit": "万",
            "ranking_source": meta.get("ranking_source", ""),
            "buying_source": meta.get("buying_source", ""),
            "ranking_rows": len(ranking),
            "buying_rows": len(buying),
            "dual_hit_count": len(overlaps),
            "note": "双高爆款：同一英文名（忽略大小写与首尾空格）同时出现在官网榜单表与广大大买量表中。",
        },
        "ranking": ranking,
        "buying": buying,
    }
    return payload


# ---------------------------------------------------------------- 入口

def main():
    parser = argparse.ArgumentParser(description="清洗竞品短剧数据并生成 data.json")
    parser.add_argument("--ranking", help="官网榜单表文件（xlsx/csv/json）")
    parser.add_argument("--buying", help="广大大买量表文件（xlsx/csv/json）")
    parser.add_argument("--from-raw", action="store_true",
                        help="使用 raw_sheet1.json / raw_sheet2.json 重新生成")
    parser.add_argument("--output", default=str(HERE / "data.json"), help="输出路径")
    args = parser.parse_args()

    ranking_file = buying_file = None
    ranking_rows = buying_rows = None
    meta = {}

    if args.from_raw:
        ranking_file = HERE / "raw_sheet1.json"
        buying_file = HERE / "raw_sheet2.json"
        meta["ranking_source"] = "海外APP调研12.03"
        meta["buying_source"] = "广大大素材11.27-12.3"
    elif args.ranking and args.buying:
        ranking_file, buying_file = Path(args.ranking), Path(args.buying)
    else:
        candidates = [p for p in HERE.iterdir()
                      if p.suffix.lower() in (".xlsx", ".xlsm", ".xls", ".csv", ".json")
                      and p.name not in {"data.json"}]
        candidates.sort(key=lambda p: p.stat().st_mtime, reverse=True)
        for path in candidates:
            try:
                rows = rows_from_any(path)
            except Exception as exc:
                print(f"  跳过 {path.name}: {exc}", file=sys.stderr)
                continue
            kind = table_type(rows)
            if kind == "ranking" and ranking_rows is None:
                ranking_rows, ranking_file = rows, path
                meta["ranking_source"] = path.name
            elif kind == "buying" and buying_rows is None:
                buying_rows, buying_file = rows, path
                meta["buying_source"] = path.name
            if ranking_rows is not None and buying_rows is not None:
                break

    if ranking_rows is None and ranking_file:
        ranking_rows = rows_from_any(ranking_file)
        meta.setdefault("ranking_source", ranking_file.name)
    if buying_rows is None and buying_file:
        buying_rows = rows_from_any(buying_file)
        meta.setdefault("buying_source", buying_file.name)

    if ranking_rows is None or buying_rows is None:
        sys.exit("未找到两张表。请放入 Excel/CSV 后重试，或用 --ranking/--buying 指定文件。")

    payload = build_data(ranking_rows, buying_rows, meta)
    out = Path(args.output)
    out.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    m = payload["meta"]
    print(f"已生成 {out}")
    print(f"  官网榜单表：{m['ranking_source']} → {m['ranking_rows']} 条")
    print(f"  广大大买量表：{m['buying_source']} → {m['buying_rows']} 条")
    print(f"  双高爆款：{m['dual_hit_count']} 部")
    print(f"  消耗单位：万；日期格式：YYYY-MM-DD；平台名已统一")


if __name__ == "__main__":
    main()
