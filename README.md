# tiktok-analysis

一个用于 TikTok 数据自动分析的脚本项目。

## 功能
- 读取 Excel 数据（包含 GMV / CTR / CVR / 投稿时间）
- 自动识别低 CTR、低 CVR、双低视频
- 输出自然语言总结
- 生成 Markdown 日报

## 运行方式
```bash
python analyze_tiktok.py <Excel文件路径> --sheet 0
```

示例：
```bash
python analyze_tiktok.py ./data/tiktok.xlsx --mode hybrid --output-dir outputs
```

## 参数说明
- `--mode`: `hybrid`（推荐）/`quantile`/`fixed`
- `--ctr-floor`: 固定 CTR 底线（百分比，默认 `1.0`）
- `--cvr-floor`: 固定 CVR 底线（百分比，默认 `0.8`）
- `--quantile`: 分位数阈值（默认 `0.25`）
- `--video-id-col` / `--gmv-col` / `--ctr-col` / `--cvr-col` / `--post-time-col`: 自定义列名映射

## 输出文件
默认输出到 `outputs/`：
- `analysis_details_YYYY-MM-DD.csv`：逐条分析结果（含低 CTR/CVR 标记）
- `analysis_summary_YYYY-MM-DD.txt`：自然语言总结
- `tiktok_daily_report_YYYY-MM-DD.md`：简易日报
