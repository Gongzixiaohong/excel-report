#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excel / CSV 数据清洗与经营报表生成工具
--------------------------------------
把门店或电商导出的“脏表”自动整理成可用的数据，并输出一份可直接发给老板的 HTML 报表。

用法：
    python clean_report.py                                  # 用自带示例数据跑一遍
    python clean_report.py --input data/销售流水_原始.csv
    python clean_report.py --input 我的表.xlsx --outdir 结果

产出（默认写到 output/ 目录）：
    1. 清洗后明细.xlsx    —— 干净明细 + 日汇总 + 品类汇总 + 商品排行
    2. 经营日报.html      —— 一页式可视化报表，浏览器直接打开
    3. 清洗日志.txt       —— 每一步改了什么、改了多少行，可追溯
"""
from __future__ import annotations

import argparse
import re
import sys
import time
from datetime import datetime
from pathlib import Path

import pandas as pd

# ---------------------------------------------------------------- 常量配置

COLUMN_ALIASES = {
    "订单号": ["订单号", "订单编号", "order_id", "单号"],
    "下单时间": ["下单时间", "时间", "日期", "order_time", "创建时间"],
    "门店": ["门店", "门店名称", "店铺", "store"],
    "品类": ["品类", "分类", "类目", "category"],
    "商品": ["商品", "商品名称", "名称", "sku"],
    "数量": ["数量", "件数", "qty", "num"],
    "单价": ["单价", "售价", "price"],
    "金额": ["金额", "实付金额", "小计", "amount", "total"],
    "支付方式": ["支付方式", "支付", "pay_type"],
    "备注": ["备注", "说明", "remark"],
}

CATEGORY_MAP = {
    "咖啡": "咖啡饮品", "咖啡饮品": "咖啡饮品", "coffee": "咖啡饮品", "饮品": "咖啡饮品",
    "烘焙": "烘焙轻食", "烘焙轻食": "烘焙轻食", "面包": "烘焙轻食", "甜点": "烘焙轻食",
    "零售": "零售豆子", "咖啡豆": "零售豆子", "零售豆子": "零售豆子",
    "周边": "其他", "其他": "其他",
}

STORE_MAP = {"城南店": "城南店", "城南": "城南店", "高新店": "高新店", "高新": "高新店"}


# ---------------------------------------------------------------- 工具函数

def find_column(df: pd.DataFrame, key: str) -> str | None:
    """按别名表在真实表头里找到对应列，避免客户表头写法不一致就报错。"""
    for alias in COLUMN_ALIASES[key]:
        for col in df.columns:
            if str(col).strip().lower() == alias.lower():
                return col
    return None


def parse_amount(value) -> float | None:
    """把 '¥1,280.00'、' 38 元 '、'(20)' 这类金额统一成 float。"""
    if pd.isna(value):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    if not text:
        return None
    negative = text.startswith("(") and text.endswith(")") or text.startswith("-")
    text = re.sub(r"[^\d.]", "", text)
    if not text or text.count(".") > 1:
        return None
    try:
        num = float(text)
    except ValueError:
        return None
    return -num if negative else num


def parse_date(value):
    """兼容 2026-11-03 / 2026/11/3 / 11/03/2026 / 2026年11月3日 / 带时分秒 等写法。"""
    if pd.isna(value):
        return pd.NaT
    text = str(value).strip()
    if not text:
        return pd.NaT
    text = text.replace("年", "-").replace("月", "-").replace("日", "").replace("/", "-")
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            return pd.to_datetime(text, format=fmt)
        except (ValueError, TypeError):
            continue
    return pd.to_datetime(text, errors="coerce")


def parse_quantity(value):
    """把 '2件'、' 3 '、'两' 之类统一成数字。"""
    if pd.isna(value):
        return None
    text = str(value).strip()
    if not text:
        return None
    if text in {"两", "二"}:
        return 2.0
    match = re.search(r"-?\d+(\.\d+)?", text)
    return float(match.group()) if match else None


def read_table(path: Path) -> pd.DataFrame:
    if path.suffix.lower() in {".xlsx", ".xls"}:
        return pd.read_excel(path, dtype=object)
    for encoding in ("utf-8-sig", "gbk", "utf-8"):
        try:
            return pd.read_csv(path, dtype=object, encoding=encoding)
        except UnicodeDecodeError:
            continue
    raise SystemExit(f"读取失败：{path} 的编码无法识别")


# ---------------------------------------------------------------- 清洗主流程

def clean(df: pd.DataFrame, log: list[str]) -> pd.DataFrame:
    raw_rows = len(df)
    log.append(f"原始数据：{raw_rows} 行 × {len(df.columns)} 列")

    # 1. 列名对齐
    rename = {}
    for key in COLUMN_ALIASES:
        col = find_column(df, key)
        if col:
            rename[col] = key
    df = df.rename(columns=rename)
    missing = [c for c in ("订单号", "下单时间", "商品", "金额") if c not in df.columns]
    if missing:
        raise SystemExit(f"缺少必要列：{'、'.join(missing)}，请检查表头")
    log.append(f"列名对齐：识别出 {len(rename)} 列")

    # 2. 文本去空格
    for col in ("门店", "品类", "商品", "支付方式", "备注", "订单号"):
        if col in df.columns:
            df[col] = df[col].astype(str).str.replace(r"\s+", " ", regex=True).str.strip()
            df[col] = df[col].replace({"nan": None, "None": None, "": None})

    # 3. 数值清洗
    df["金额"] = df["金额"].map(parse_amount)
    if "单价" in df.columns:
        df["单价"] = df["单价"].map(parse_amount)
    else:
        df["单价"] = float("nan")
    if "数量" in df.columns:
        df["数量"] = df["数量"].map(parse_quantity)
    else:
        df["数量"] = float("nan")

    # 金额缺失时用 单价 × 数量 补全，补不出来的直接剔除（不让脏数据进报表）
    fix_mask = df["金额"].isna() & df["单价"].notna() & df["数量"].notna()
    df.loc[fix_mask, "金额"] = (df.loc[fix_mask, "单价"] * df.loc[fix_mask, "数量"]).round(2)
    unfixable = int(df["金额"].isna().sum())
    df = df.dropna(subset=["金额"])
    log.append(f"金额清洗：{raw_rows - int(fix_mask.sum()) - unfixable} 行规范化（¥ / 元 / 空格 / 括号负数），"
               f"{int(fix_mask.sum())} 行按 单价×数量 补全，{unfixable} 行无法修复已剔除")

    # 数量缺失时用 金额 ÷ 单价 反推，再不行按 1 件
    qty_missing = int(df["数量"].isna().sum())
    df["数量"] = df["数量"].fillna((df["金额"].abs() / df["单价"]).round()).fillna(1)
    df.loc[df["数量"] <= 0, "数量"] = 1
    log.append(f"数量清洗：{qty_missing} 行缺失或写成“2件”这类文本，已按 金额÷单价 或 1 件推定")

    # 4. 日期清洗
    df["下单时间"] = df["下单时间"].map(parse_date)
    bad_date = df["下单时间"].isna().sum()
    df = df.dropna(subset=["下单时间"])
    log.append(f"日期清洗：{bad_date} 行日期无法解析已剔除，保留 {len(df)} 行")
    df["日期"] = df["下单时间"].dt.date

    # 5. 品类 / 门店标准化
    if "品类" in df.columns:
        df["品类"] = df["品类"].map(lambda x: CATEGORY_MAP.get(str(x).strip().lower(), CATEGORY_MAP.get(str(x).strip(), "其他")))
    else:
        df["品类"] = "其他"
    df["门店"] = df["门店"].map(lambda x: STORE_MAP.get(str(x).strip(), str(x).strip() if x else "未知门店"))
    log.append("品类 / 门店：已按标准字典归并（咖啡、coffee、饮品 → 咖啡饮品）")

    # 6. 去重
    before = len(df)
    df = df.drop_duplicates(subset=["订单号", "商品"], keep="first")
    log.append(f"去重：删除完全重复行 {before - len(df)} 条")

    # 7. 退货标记（负金额或备注含退款）
    note = df["备注"].fillna("") if "备注" in df.columns else pd.Series([""] * len(df), index=df.index)
    df["是否退货"] = (df["金额"] < 0) | note.astype(str).str.contains("退|退单|作废", regex=True)
    df["金额"] = df["金额"].abs()
    log.append(f"退货：标记 {int(df['是否退货'].sum())} 条（金额取绝对值单独统计）")

    # 8. 计算字段
    df["有效金额"] = df["金额"].where(~df["是否退货"], 0)
    df = df.sort_values("下单时间").reset_index(drop=True)

    log.append(f"清洗完成：{len(df)} 行可用数据，{df['日期'].nunique()} 个自然日，"
               f"{df['订单号'].nunique()} 个订单")
    return df


# ---------------------------------------------------------------- 汇总

def summarize(df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    daily = (df.groupby("日期")
               .agg(订单数=("订单号", "nunique"),
                    件数=("数量", "sum"),
                    营业额=("有效金额", "sum"))
               .reset_index())
    daily["客单价"] = (daily["营业额"] / daily["订单数"]).round(2)

    cat = (df[~df["是否退货"]]
           .groupby("品类")
           .agg(件数=("数量", "sum"), 营业额=("有效金额", "sum"))
           .reset_index()
           .sort_values("营业额", ascending=False))
    cat["占比"] = (cat["营业额"] / cat["营业额"].sum() * 100).round(1)

    top = (df[~df["是否退货"]]
           .groupby("商品")
           .agg(件数=("数量", "sum"), 营业额=("有效金额", "sum"))
           .reset_index()
           .sort_values("营业额", ascending=False)
           .head(10))

    store = (df[~df["是否退货"]]
             .groupby("门店")
             .agg(订单数=("订单号", "nunique"), 营业额=("有效金额", "sum"))
             .reset_index()
             .sort_values("营业额", ascending=False))
    return {"日汇总": daily, "品类汇总": cat, "商品Top10": top, "门店汇总": store}


# ---------------------------------------------------------------- 输出

def export_excel(df: pd.DataFrame, summ: dict[str, pd.DataFrame], path: Path) -> None:
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="清洗后明细", index=False)
        for name, table in summ.items():
            table.to_excel(writer, sheet_name=name, index=False)
        # 简单列宽美化
        for sheet in writer.sheets.values():
            for column_cells in sheet.columns:
                width = max(len(str(c.value)) for c in column_cells if c.value is not None)
                sheet.column_dimensions[column_cells[0].column_letter].width = min(max(width + 4, 12), 42)


def build_html(df: pd.DataFrame, summ: dict[str, pd.DataFrame], log: list[str], path: Path) -> None:
    daily, cat, top, store = summ["日汇总"], summ["品类汇总"], summ["商品Top10"], summ["门店汇总"]

    total = float(df.loc[~df["是否退货"], "有效金额"].sum())
    orders = int(df["订单号"].nunique())
    items = int(df.loc[~df["是否退货"], "数量"].sum())
    avg = total / orders if orders else 0
    peak = daily.loc[daily["营业额"].idxmax()]
    refunds = int(df["是否退货"].sum())

    max_daily = max(float(daily["营业额"].max()), 1)
    bars = ""
    for _, row in daily.iterrows():
        height = max(round(float(row["营业额"]) / max_daily * 100, 2), 3)
        label = row["日期"].strftime("%m-%d") if hasattr(row["日期"], "strftime") else str(row["日期"])
        bars += (
            f'<div class="col"><span class="v">{row["营业额"]:,.0f}</span>'
            f'<div class="bar" style="height:{height}%"></div>'
            f'<span class="l">{label}</span></div>'
        )

    max_cat = max(float(cat["营业额"].max()), 1)
    cat_rows = ""
    for _, row in cat.iterrows():
        width = round(float(row["营业额"]) / max_cat * 100, 1)
        cat_rows += (
            f'<div class="cat-row"><span class="cat-name">{row["品类"]}</span>'
            f'<div class="cat-track"><div class="cat-fill" style="width:{width}%"></div></div>'
            f'<span class="cat-val">¥{row["营业额"]:,.0f} · {row["占比"]}%</span></div>'
        )

    top_rows = ""
    for i, (_, row) in enumerate(top.iterrows(), 1):
        top_rows += (f'<tr><td class="rank">{i}</td><td>{row["商品"]}</td>'
                     f'<td class="num">{int(row["件数"])}</td>'
                     f'<td class="num">¥{row["营业额"]:,.0f}</td></tr>')

    store_rows = ""
    for _, row in store.iterrows():
        store_rows += (f'<tr><td>{row["门店"]}</td><td class="num">{int(row["订单数"])}</td>'
                       f'<td class="num">¥{row["营业额"]:,.0f}</td></tr>')

    log_items = "".join(f"<li>{line}</li>" for line in log)
    today = datetime.now().strftime("%Y-%m-%d %H:%M")

    path.write_text(f"""<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>经营日报 · {today}</title>
<style>
:root{{--ink:#1b2430;--ink2:#465463;--muted:#8a94a0;--line:#e6e9ee;--bg:#f5f7fa;--accent:#2f6fd0;--accent2:#7aa7ea}}
*{{margin:0;padding:0;box-sizing:border-box}}
body{{font-family:-apple-system,"PingFang SC","Microsoft YaHei",sans-serif;background:var(--bg);color:var(--ink);
padding:34px 20px 56px;line-height:1.6;-webkit-font-smoothing:antialiased}}
.wrap{{max-width:1020px;margin:0 auto}}
.head{{display:flex;justify-content:space-between;align-items:flex-end;flex-wrap:wrap;gap:12px;margin-bottom:22px}}
.head h1{{font-size:23px;letter-spacing:.01em}}
.head p{{font-size:12.5px;color:var(--muted);margin-top:4px}}
.kpis{{display:grid;grid-template-columns:repeat(4,1fr);gap:14px;margin-bottom:16px}}
.kpi{{background:#fff;border:1px solid var(--line);border-radius:12px;padding:18px 18px 16px}}
.kpi span{{font-size:12px;color:var(--muted)}}
.kpi b{{display:block;font-size:25px;font-weight:600;margin-top:6px;letter-spacing:-.01em;font-variant-numeric:tabular-nums}}
.kpi em{{font-style:normal;font-size:11.5px;color:var(--accent)}}
.panel{{background:#fff;border:1px solid var(--line);border-radius:12px;padding:20px 20px 16px;margin-bottom:16px}}
.panel h2{{font-size:14px;font-weight:600;margin-bottom:18px;display:flex;justify-content:space-between;align-items:center}}
.panel h2 small{{font-size:11.5px;color:var(--muted);font-weight:400}}
.chart{{display:flex;align-items:flex-end;gap:8px;height:200px;padding-top:16px}}
.col{{flex:1;height:100%;display:flex;flex-direction:column;justify-content:flex-end;align-items:center;gap:6px}}
.bar{{width:100%;max-width:46px;background:linear-gradient(180deg,var(--accent2),var(--accent));border-radius:5px 5px 2px 2px;min-height:3px}}
.v{{font-size:10px;color:var(--muted);font-variant-numeric:tabular-nums}}
.l{{font-size:10px;color:var(--muted);white-space:nowrap}}
.cat-row{{display:flex;align-items:center;gap:14px;margin-bottom:12px;font-size:13px}}
.cat-name{{width:76px;flex:0 0 auto;color:var(--ink2)}}
.cat-track{{flex:1;height:8px;background:#eef1f5;border-radius:99px;overflow:hidden}}
.cat-fill{{height:100%;background:linear-gradient(90deg,var(--accent2),var(--accent));border-radius:99px}}
.cat-val{{width:150px;flex:0 0 auto;text-align:right;color:var(--ink2);font-variant-numeric:tabular-nums;font-size:12.5px}}
.two{{display:grid;grid-template-columns:1.15fr 1fr;gap:16px}}
table{{width:100%;border-collapse:collapse;font-size:13px}}
th{{text-align:left;font-size:11.5px;font-weight:500;color:var(--muted);padding:0 8px 10px;border-bottom:1px solid var(--line);letter-spacing:.06em}}
td{{padding:9px 8px;border-bottom:1px solid #f1f3f6;color:var(--ink2)}}
tr:last-child td{{border-bottom:0}}
.num{{text-align:right;font-variant-numeric:tabular-nums;color:var(--ink)}}
.rank{{color:var(--muted);width:26px}}
.log{{list-style:none;font-size:12.5px;color:var(--ink2)}}
.log li{{padding:7px 0 7px 18px;border-bottom:1px dashed var(--line);position:relative}}
.log li:last-child{{border:0}}
.log li::before{{content:"";position:absolute;left:0;top:14px;width:6px;height:6px;border-radius:50%;background:var(--accent2)}}
.foot{{font-size:11.5px;color:var(--muted);text-align:center;margin-top:22px}}
@media(max-width:820px){{.kpis{{grid-template-columns:1fr 1fr}}.two{{grid-template-columns:1fr}}}}
</style></head>
<body><div class="wrap">
  <div class="head">
    <div><h1>门店经营日报</h1><p>数据范围：{daily["日期"].min()} 至 {daily["日期"].max()} · 共 {len(daily)} 天 · 生成于 {today}</p></div>
  </div>

  <div class="kpis">
    <div class="kpi"><span>总营业额</span><b>¥{total:,.0f}</b><em>剔除退货后</em></div>
    <div class="kpi"><span>订单数</span><b>{orders:,}</b><em>{items:,} 件商品</em></div>
    <div class="kpi"><span>客单价</span><b>¥{avg:,.1f}</b><em>营业额 ÷ 订单数</em></div>
    <div class="kpi"><span>最高单日</span><b>¥{float(peak["营业额"]):,.0f}</b><em>{peak["日期"]}</em></div>
  </div>

  <div class="panel">
    <h2>每日营业额趋势 <small>退货 {refunds} 条已单独标记，不计入营业额</small></h2>
    <div class="chart">{bars}</div>
  </div>

  <div class="two">
    <div class="panel"><h2>品类结构</h2>{cat_rows}</div>
    <div class="panel"><h2>门店对比</h2>
      <table><thead><tr><th>门店</th><th class="num">订单数</th><th class="num">营业额</th></tr></thead>
      <tbody>{store_rows}</tbody></table>
    </div>
  </div>

  <div class="panel">
    <h2>销售额 Top 10 商品</h2>
    <table><thead><tr><th>#</th><th>商品</th><th class="num">销量</th><th class="num">销售额</th></tr></thead>
    <tbody>{top_rows}</tbody></table>
  </div>

  <div class="panel">
    <h2>数据清洗过程（可追溯）</h2>
    <ul class="log">{log_items}</ul>
  </div>

  <p class="foot">本报表由 clean_report.py 自动生成 · 原始数据未经人工修改</p>
</div></body></html>""", encoding="utf-8")


# ---------------------------------------------------------------- 入口

def main() -> None:
    parser = argparse.ArgumentParser(description="数据清洗 + 经营报表生成")
    parser.add_argument("--input", default="data/销售流水_原始.csv", help="原始表路径（csv/xlsx）")
    parser.add_argument("--outdir", default="output", help="输出目录")
    args = parser.parse_args()

    start = time.perf_counter()
    src = Path(args.input)
    if not src.exists():
        sys.exit(f"找不到文件：{src}（先运行 python make_sample_data.py 生成示例数据）")

    outdir = Path(args.outdir)
    outdir.mkdir(parents=True, exist_ok=True)

    log: list[str] = [f"源文件：{src.name}（{src.stat().st_size / 1024:.0f} KB）"]
    df = read_table(src)
    clean_df = clean(df, log)
    summ = summarize(clean_df)

    excel_path = outdir / "清洗后明细.xlsx"
    html_path = outdir / "经营日报.html"
    log_path = outdir / "清洗日志.txt"

    export_excel(clean_df, summ, excel_path)
    build_html(clean_df, summ, log, html_path)
    elapsed = time.perf_counter() - start
    log.append(f"总耗时：{elapsed:.2f} 秒")

    log_path.write_text("\n".join(log), encoding="utf-8")

    print("\n".join(f"  · {line}" for line in log))
    print(f"\n已生成：\n  {excel_path}\n  {html_path}\n  {log_path}")


if __name__ == "__main__":
    main()
