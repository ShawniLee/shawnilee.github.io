#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
trade_monthly_stats.py
给定一个“交割单”文件路径，计算每月：胜率、盈亏比、交易次数、期望值。
支持：国金/同花顺等导出的 .xls(实际为tsv)、.csv、.txt、.xlsx
用法：
    python trade_monthly_stats.py /absolute/path/to/your_file.xls [-o output.csv]
"""

import argparse
import sys
from pathlib import Path
import pandas as pd

def read_broker_file(path: Path) -> pd.DataFrame:
    """
    读取国金/同花顺风格的交割单：优先尝试Excel；失败则回退为制表符/逗号分隔文本。
    返回DataFrame，要求包含字段：成交日期、成交时间、证券代码、操作、成交金额、成交数量
    """
    # 先尝试按Excel读取（xlsx/xls）
    try:
        df = pd.read_excel(path)
        # 有些“伪xls”为文本，read_excel会失败；若成功但列极少/只有一列，继续走文本解析
        if df.shape[1] >= 5 and set(["成交日期","证券代码","操作","成交金额","成交数量"]).issubset(df.columns):
            return df
    except Exception:
        pass

    # 文本解析：优先尝试制表符 + gb18030
    for sep in ["\t", ",", ";"]:
        for enc in ["gb18030", "utf-8", "utf-16"]:
            try:
                df = pd.read_csv(path, sep=sep, encoding=enc)
                if set(["成交日期","证券代码","操作","成交金额","成交数量"]).issubset(df.columns):
                    return df
            except Exception:
                continue

    raise RuntimeError("无法解析文件，请确认包含列：成交日期、成交时间、证券代码、操作、成交金额、成交数量。")

def normalize_and_filter(df: pd.DataFrame) -> pd.DataFrame:
    """只保留证券买卖记录，标准化日期、现金流方向。"""
    # 只保留证券买卖
    df = df[df["操作"].astype(str).str.contains("证券买入|证券卖出", na=False)].copy()

    # 日期
    # 兼容 20250925 / 2025-09-25 / 2025/09/25
    df["成交日期"] = df["成交日期"].astype(str).str.replace("/", "-").str.replace(".", "-")
    # 可能存在“YYYYMMDD”紧凑格式
    def parse_date(x: str):
        x = str(x)
        try:
            return pd.to_datetime(x, format="%Y%m%d", errors="raise")
        except Exception:
            return pd.to_datetime(x, errors="coerce")
    df["成交日期"] = df["成交日期"].apply(parse_date)

    # 若无成交时间也不强求，保持原始文件顺序

    # 金额/数量
    df["成交金额"] = pd.to_numeric(df["成交金额"], errors="coerce").fillna(0.0)
    df["成交数量"] = pd.to_numeric(df["成交数量"], errors="coerce").fillna(0.0)

    # 现金流（买入为负、卖出为正）
    is_buy = df["操作"].astype(str).str.contains("买入")
    df["cash_flow"] = df["成交金额"].where(~is_buy, -df["成交金额"])

    # 证券代码 → 统一字符串
    df["证券代码"] = df["证券代码"].astype(str).str.replace(r"\.0$", "", regex=True)

    # 排序：按代码+日期；同日内保留原始顺序
    df["_seq"] = df.reset_index().index  # 原始顺序
    df = df.sort_values(["证券代码", "成交日期", "_seq"]).reset_index(drop=True)

    return df

def extract_closed_trades(df: pd.DataFrame) -> pd.DataFrame:
    """
    根据“仓位归零”定义一笔清盘交易：同一证券的成交数量累计到0时，
    把从上一次归零后的现金流累计作为该笔交易的盈亏。
    返回列：证券代码、结束日期、盈亏
    """
    records = []
    for code, g in df.groupby("证券代码"):
        pos = 0.0
        cash = 0.0
        for _, row in g.iterrows():
            pos += row["成交数量"]
            cash += row["cash_flow"]
            if abs(pos) < 1e-9:  # 归零
                records.append({
                    "证券代码": code,
                    "结束日期": row["成交日期"],
                    "盈亏": cash
                })
                cash = 0.0  # 重置，进入下一笔
    closed = pd.DataFrame(records)
    return closed


def _peak_outlay_during_round(trades_rows):
    """
    计算一笔往返交易中资金实际占用：跟踪逐笔现金流的累计值，
    峰值占用 = -min(累计现金流)，若始终>=0则退化为买入金额绝对值之和。
    """
    cum = 0.0
    min_cum = 0.0
    buy_sum = 0.0
    for row in trades_rows:
        amt = float(row["cash_flow"])
        cum += amt
        if "买入" in str(row["操作"]):
            buy_sum += -amt  # 买入为负
        min_cum = min(min_cum, cum)
    peak_outlay = -min_cum
    if peak_outlay <= 1e-9:
        peak_outlay = buy_sum
    return peak_outlay

def extract_closed_trades_with_capital(df: pd.DataFrame) -> pd.DataFrame:
    """
    在 extract_closed_trades 的基础上，附带资金占用（投资金额）与 ROI 指标：
      - invested_capital: 峰值占用资金（见 _peak_outlay_during_round）
      - roi: 单笔收益率 = 盈亏 / invested_capital （若资本为0则设为NaN）
      - roi_per_10k: 每投资10000元的回报 = roi * 10000
    """
    records = []
    for code, g in df.groupby("证券代码"):
        pos = 0.0
        cash = 0.0
        bucket = []  # 存放本轮交易的逐笔记录
        for _, row in g.iterrows():
            pos += row["成交数量"]
            cash += row["cash_flow"]
            bucket.append(row)
            if abs(pos) < 1e-9:  # 清盘
                invested = _peak_outlay_during_round(bucket)
                roi = (cash / invested) if invested > 1e-9 else float("nan")
                records.append({
                    "证券代码": code,
                    "结束日期": row["成交日期"],
                    "盈亏": cash,
                    "invested_capital": invested,
                    "roi": roi,
                    "roi_per_10k": roi * 10000 if pd.notna(roi) else float("nan")
                })
                # 重置
                cash = 0.0
                bucket = []
    return pd.DataFrame(records)

def monthly_stats_with_position(df_closed: pd.DataFrame) -> pd.DataFrame:
    """
    在原统计基础上，新增：
      - 期望值_每1万未加权 = 平均(roi_per_10k)
      - 期望值_每1万资本加权 = 10000 * 总盈亏 / 总投入资本
      - 平均投入资本（单笔）
    """
    if df_closed.empty:
        return pd.DataFrame(columns=[
            "月份","胜率","盈亏比","交易次数","期望值",
            "期望值_每1万未加权","期望值_每1万资本加权","平均投入资本","总投入资本","总盈亏"
        ])

    df_closed["月份"] = df_closed["结束日期"].dt.to_period("M")
    out = []

    for mon, g in df_closed.groupby("月份"):
        wins = g[g["盈亏"] > 0]["盈亏"]
        losses = g[g["盈亏"] < 0]["盈亏"]

        total = len(g)
        p = len(wins) / total if total else 0.0
        avg_win = wins.mean() if len(wins) else float("nan")
        avg_loss = -losses.mean() if len(losses) else float("nan")
        wl_ratio = (avg_win / avg_loss) if (len(wins) and len(losses) and avg_loss != 0) else float("nan")
        expectation = (p * avg_win - (1 - p) * avg_loss) if (len(wins) and len(losses)) else float("nan")

        # 新增：按仓位归一
        mean_roi_per_10k = g["roi_per_10k"].mean() if "roi_per_10k" in g and len(g) else float("nan")
        total_capital = g["invested_capital"].sum() if "invested_capital" in g else float("nan")
        total_pnl = g["盈亏"].sum()
        weighted_per_10k = (10000.0 * total_pnl / total_capital) if total_capital and total_capital > 1e-9 else float("nan")

        out.append({
            "月份": str(mon),
            "胜率": round(p, 6),
            "盈亏比": None if pd.isna(wl_ratio) else round(wl_ratio, 6),
            "交易次数": int(total),
            "期望值": None if pd.isna(expectation) else round(expectation, 6),
            "期望值_每1万未加权": None if pd.isna(mean_roi_per_10k) else round(mean_roi_per_10k, 6),
            "期望值_每1万资本加权": None if pd.isna(weighted_per_10k) else round(weighted_per_10k, 6),
            "平均投入资本": None if pd.isna(g["invested_capital"].mean()) else round(g["invested_capital"].mean(), 6),
            "总投入资本": None if pd.isna(total_capital) else round(total_capital, 6),
            "总盈亏": round(total_pnl, 6),
        })

    return pd.DataFrame(out).sort_values("月份")


def monthly_stats(df_closed: pd.DataFrame) -> pd.DataFrame:
    """
    计算每月：胜率、盈亏比、交易次数、期望值
      - 胜率 = 盈利笔数 / 总笔数
      - 盈亏比 = 平均盈利 / 平均亏损（取绝对值）
      - 期望值 = p * 平均盈利 - (1-p) * 平均亏损
    """
    if df_closed.empty:
        return pd.DataFrame(columns=["月份","胜率","盈亏比","交易次数","期望值"])

    df_closed["月份"] = df_closed["结束日期"].dt.to_period("M")
    out = []

    for mon, g in df_closed.groupby("月份"):
        wins = g[g["盈亏"] > 0]["盈亏"]
        losses = g[g["盈亏"] < 0]["盈亏"]

        total = len(g)
        p = len(wins) / total if total else 0.0
        avg_win = wins.mean() if len(wins) else float("nan")
        avg_loss = -losses.mean() if len(losses) else float("nan")  # 取正数
        wl_ratio = (avg_win / avg_loss) if (len(wins) and len(losses) and avg_loss != 0) else float("nan")
        expectation = (p * avg_win - (1 - p) * avg_loss) if (len(wins) and len(losses)) else float("nan")

        out.append({
            "月份": str(mon),
            "胜率": round(p, 6),
            "盈亏比": None if pd.isna(wl_ratio) else round(wl_ratio, 6),
            "交易次数": int(total),
            "期望值": None if pd.isna(expectation) else round(expectation, 6),
            "平均盈利": None if pd.isna(avg_win) else round(avg_win, 6),
            "平均亏损": None if pd.isna(avg_loss) else round(avg_loss, 6),
            "总盈亏": round(g["盈亏"].sum(), 6)
        })

    return pd.DataFrame(out).sort_values("月份")


def _pretty_print_df(df: pd.DataFrame):
    """在terminal中按列宽逐行对齐输出（避免花屏/错列）。"""
    if df is None or df.empty:
        print("(空结果)")
        return
    # 将所有值转字符串
    str_df = df.copy()
    for c in str_df.columns:
        str_df[c] = str_df[c].astype(str)
    # 计算每列宽度：取列名与各单元格字符串的最大长度
    widths = []
    for c in str_df.columns:
        max_len = max(len(c), *(len(v) for v in str_df[c].tolist()))
        widths.append(max_len)
    # 打印表头
    header = "  ".join([name.ljust(w) for name, w in zip(str_df.columns, widths)])
    print(header)
    print("-" * len(header))
    # 逐行输出
    for _, row in str_df.iterrows():
        line = "  ".join([str(val).ljust(w) for val, w in zip(row.tolist(), widths)])
        print(line)


def main():
    parser = argparse.ArgumentParser(description="按月统计清盘交易胜率、盈亏比与期望值")
    parser.add_argument("path", type=str, help="交割单文件的绝对路径（支持 .xls/.xlsx/.csv/.txt 等）")
    parser.add_argument("-o", "--output", type=str, default=None, help="将结果保存为 CSV 文件路径")
    args = parser.parse_args()

    path = Path(args.path)
    if not path.exists():
        print(f"文件不存在：{path}", file=sys.stderr)
        sys.exit(1)

    df_raw = read_broker_file(path)
    df_norm = normalize_and_filter(df_raw)
    df_closed = extract_closed_trades_with_capital(df_norm)
    stats_basic = monthly_stats(df_closed)
    stats_pos = monthly_stats_with_position(df_closed)
    # 以月份为键合并
    stats = pd.merge(stats_basic, stats_pos, on=["月份","胜率","盈亏比","交易次数","期望值"], how="outer")

    # 打印到控制台
    pd.set_option("display.width", 160)
    pd.set_option("display.max_columns", None)
    _pretty_print_df(stats)

    # 保存
    if args.output:
        out_path = Path(args.output)
        stats.to_csv(out_path, index=False, encoding="utf-8-sig")
        print(f"\n已保存：{out_path}")

if __name__ == "__main__":
    main()
