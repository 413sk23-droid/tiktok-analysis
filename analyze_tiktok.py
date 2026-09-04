#!/usr/bin/env python3
"""TikTok 数据分析脚本。

功能：
1. 读取 Excel（GMV / CTR / CVR / 投稿时间）
2. 自动识别 CTR 低、CVR 低视频（分位数为主 + 固定阈值兜底）
3. 输出自然语言总结
4. 生成日报（Markdown）
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd


DEFAULT_COLUMN_MAP = {
    "video_id": "视频ID",
    "gmv": "GMV",
    "ctr": "CTR",
    "cvr": "CVR",
    "post_time": "投稿时间",
}


@dataclass
class ThresholdConfig:
    ctr_floor: float = 1.0  # 百分比，例如 1.0 == 1%
    cvr_floor: float = 0.8
    quantile: float = 0.25


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="TikTok 数据分析与日报生成")
    parser.add_argument("input", type=Path, help="输入 Excel 文件路径")
    parser.add_argument("--sheet", default=0, help="Sheet 名称或索引，默认第一个")
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path("outputs"),
        help="输出目录，默认 outputs",
    )
    parser.add_argument("--video-id-col", default=DEFAULT_COLUMN_MAP["video_id"])
    parser.add_argument("--gmv-col", default=DEFAULT_COLUMN_MAP["gmv"])
    parser.add_argument("--ctr-col", default=DEFAULT_COLUMN_MAP["ctr"])
    parser.add_argument("--cvr-col", default=DEFAULT_COLUMN_MAP["cvr"])
    parser.add_argument("--post-time-col", default=DEFAULT_COLUMN_MAP["post_time"])
    parser.add_argument(
        "--mode",
        choices=["hybrid", "quantile", "fixed"],
        default="hybrid",
        help="阈值模式：hybrid(推荐)/quantile/fixed",
    )
    parser.add_argument("--ctr-floor", type=float, default=1.0, help="CTR 固定阈值（百分比）")
    parser.add_argument("--cvr-floor", type=float, default=0.8, help="CVR 固定阈值（百分比）")
    parser.add_argument(
        "--quantile",
        type=float,
        default=0.25,
        help="分位数阈值，默认 0.25",
    )
    return parser.parse_args()


def to_percent_value(series: pd.Series) -> pd.Series:
    """把百分比字符串或小数统一转换为百分比数值。"""
    s = series.astype(str).str.strip().replace({"": pd.NA, "nan": pd.NA, "None": pd.NA})
    has_percent = s.str.contains("%", na=False)

    numeric = pd.to_numeric(s.str.replace("%", "", regex=False), errors="coerce")
    # 对于没有 % 且值 <= 1 的数据，默认认为是小数（如 0.031）并转为百分比 3.1
    decimal_mask = (~has_percent) & numeric.notna() & (numeric <= 1)
    numeric.loc[decimal_mask] = numeric.loc[decimal_mask] * 100
    return numeric


def load_and_prepare(args: argparse.Namespace) -> pd.DataFrame:
    df = pd.read_excel(args.input, sheet_name=args.sheet)

    required_cols = [
        args.video_id_col,
        args.gmv_col,
        args.ctr_col,
        args.cvr_col,
        args.post_time_col,
    ]
    missing = [c for c in required_cols if c not in df.columns]
    if missing:
        raise ValueError(f"缺少必要字段: {missing}")

    work = df[required_cols].copy()
    work.columns = ["video_id", "gmv", "ctr", "cvr", "post_time"]

    work["gmv"] = pd.to_numeric(
        work["gmv"].astype(str).str.replace(",", "", regex=False).str.replace("$", "", regex=False),
        errors="coerce",
    )
    work["ctr"] = to_percent_value(work["ctr"])
    work["cvr"] = to_percent_value(work["cvr"])
    work["post_time"] = pd.to_datetime(work["post_time"], errors="coerce")

    return work


def classify_low_performance(df: pd.DataFrame, mode: str, cfg: ThresholdConfig) -> tuple[pd.DataFrame, dict[str, Any]]:
    ctr_q = df["ctr"].quantile(cfg.quantile)
    cvr_q = df["cvr"].quantile(cfg.quantile)

    if mode == "quantile":
        low_ctr = df["ctr"] < ctr_q
        low_cvr = df["cvr"] < cvr_q
    elif mode == "fixed":
        low_ctr = df["ctr"] < cfg.ctr_floor
        low_cvr = df["cvr"] < cfg.cvr_floor
    else:  # hybrid
        low_ctr = (df["ctr"] < ctr_q) | (df["ctr"] < cfg.ctr_floor)
        low_cvr = (df["cvr"] < cvr_q) | (df["cvr"] < cfg.cvr_floor)

    analyzed = df.copy()
    analyzed["low_ctr"] = low_ctr.fillna(False)
    analyzed["low_cvr"] = low_cvr.fillna(False)
    analyzed["low_both"] = analyzed["low_ctr"] & analyzed["low_cvr"]

    threshold_meta = {
        "mode": mode,
        "ctr_quantile_value": round(float(ctr_q), 4) if pd.notna(ctr_q) else None,
        "cvr_quantile_value": round(float(cvr_q), 4) if pd.notna(cvr_q) else None,
        "ctr_floor": cfg.ctr_floor,
        "cvr_floor": cfg.cvr_floor,
        "quantile": cfg.quantile,
    }
    return analyzed, threshold_meta


def top_rows(df: pd.DataFrame, flag_col: str, value_col: str, n: int = 10) -> pd.DataFrame:
    out = df[df[flag_col]].copy()
    return out.sort_values(by=value_col, ascending=True).head(n)


def build_summary(df: pd.DataFrame, threshold_meta: dict[str, Any]) -> str:
    total = len(df)
    low_ctr_cnt = int(df["low_ctr"].sum())
    low_cvr_cnt = int(df["low_cvr"].sum())
    low_both_cnt = int(df["low_both"].sum())

    avg_ctr = df["ctr"].mean()
    avg_cvr = df["cvr"].mean()
    total_gmv = df["gmv"].sum(min_count=1)

    df_time = df.dropna(subset=["post_time"]).copy()
    time_tip = "投稿时间数据不足，无法分析时段表现。"
    if not df_time.empty:
        df_time["hour"] = df_time["post_time"].dt.hour
        hour_stat = df_time.groupby("hour")[["ctr", "cvr"]].mean()
        best_hour = hour_stat["cvr"].idxmax()
        worst_hour = hour_stat["cvr"].idxmin()
        time_tip = f"按CVR均值看，建议优先在 {best_hour}:00 附近发布；{worst_hour}:00 时段表现较弱。"

    def pct(x: int) -> str:
        return f"{(x / total * 100):.1f}%" if total else "0.0%"

    summary = (
        f"本次共分析 {total} 条视频数据，总GMV约 {total_gmv:,.2f}。"
        f"整体平均CTR为 {avg_ctr:.2f}%，平均CVR为 {avg_cvr:.2f}%。"
        f"判定模式为 {threshold_meta['mode']}（分位数={threshold_meta['quantile']}, "
        f"CTR分位阈值={threshold_meta['ctr_quantile_value']}%，CVR分位阈值={threshold_meta['cvr_quantile_value']}%，"
        f"固定底线CTR<{threshold_meta['ctr_floor']}%，CVR<{threshold_meta['cvr_floor']}%）。\n"
        f"低CTR视频 {low_ctr_cnt} 条（{pct(low_ctr_cnt)}），"
        f"低CVR视频 {low_cvr_cnt} 条（{pct(low_cvr_cnt)}），"
        f"CTR/CVR双低视频 {low_both_cnt} 条（{pct(low_both_cnt)}）。\n"
        f"建议优先处理双低视频，其次处理“CTR正常但CVR低”的视频（重点优化商品页与转化链路）。"
        f"{time_tip}"
    )
    return summary


def build_daily_report(df: pd.DataFrame, summary: str, report_date: str) -> str:
    low_ctr_top = top_rows(df, "low_ctr", "ctr", n=5)
    low_cvr_top = top_rows(df, "low_cvr", "cvr", n=5)
    high_cvr = df.sort_values(by=["cvr", "gmv"], ascending=[False, False]).head(5)

    def table_block(block: pd.DataFrame, cols: list[str], title: str) -> str:
        if block.empty:
            return f"### {title}\n无数据\n"
        view = block[cols].copy()
        view["post_time"] = view["post_time"].dt.strftime("%Y-%m-%d %H:%M").fillna("-")
        return f"### {title}\n\n{view.to_markdown(index=False)}\n"

    report = f"""# TikTok 数据分析日报（{report_date}）

## 今日摘要
{summary}

## 核心看板
- 总视频数：{len(df)}
- 总GMV：{df['gmv'].sum(min_count=1):,.2f}
- 平均CTR：{df['ctr'].mean():.2f}%
- 平均CVR：{df['cvr'].mean():.2f}%

{table_block(low_ctr_top, ['video_id', 'ctr', 'cvr', 'gmv', 'post_time'], '低CTR视频TOP5')}
{table_block(low_cvr_top, ['video_id', 'ctr', 'cvr', 'gmv', 'post_time'], '低CVR视频TOP5')}
{table_block(high_cvr, ['video_id', 'ctr', 'cvr', 'gmv', 'post_time'], '高转化候选TOP5')}

## 明日行动建议
1. 双低视频优先重做：封面、前3秒钩子、利益点表达。
2. CTR正常但CVR低：重点优化落地页一致性、价格力、评价与信任背书。
3. 复用高CVR视频结构：开场框架、卖点顺序、CTA表达做模板化。
"""
    return report


def main() -> None:
    args = parse_args()
    args.output_dir.mkdir(parents=True, exist_ok=True)

    cfg = ThresholdConfig(
        ctr_floor=args.ctr_floor,
        cvr_floor=args.cvr_floor,
        quantile=args.quantile,
    )

    df = load_and_prepare(args)
    analyzed, threshold_meta = classify_low_performance(df, args.mode, cfg)

    summary = build_summary(analyzed, threshold_meta)

    now_str = datetime.utcnow().strftime("%Y-%m-%d")
    report_text = build_daily_report(analyzed, summary, now_str)

    details_path = args.output_dir / f"analysis_details_{now_str}.csv"
    summary_path = args.output_dir / f"analysis_summary_{now_str}.txt"
    report_path = args.output_dir / f"tiktok_daily_report_{now_str}.md"

    analyzed.to_csv(details_path, index=False, encoding="utf-8-sig")
    summary_path.write_text(summary, encoding="utf-8")
    report_path.write_text(report_text, encoding="utf-8")

    print("分析完成，输出文件：")
    print(f"- 明细: {details_path}")
    print(f"- 总结: {summary_path}")
    print(f"- 日报: {report_path}")


if __name__ == "__main__":
    main()
