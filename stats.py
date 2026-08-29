"""
工单台账统计的核心逻辑（Pandas 实现）
读取 Excel 台账 -> 清洗 -> 按类型/状态/地区/日期统计，并算系统缺陷数、闭环率。
兼容两种台账格式：普通模板（表头第1行）和带标题行的脱敏版（表头第2行）。
"""
import pandas as pd
from datetime import datetime

# 期望出现的关键列（用于自动识别表头在哪一行）
_EXPECTED_COLS = ["问题类型", "处理状态", "是否系统缺陷", "来源单位/地区", "日期"]


def load_and_clean(path: str) -> pd.DataFrame:
    """读取并清洗台账 Excel，返回 DataFrame。"""
    # 自动识别表头：先按默认(header=0)读，若关键列缺失则尝试(header=1)
    df = pd.read_excel(path, header=0)
    if not any(c in df.columns for c in _EXPECTED_COLS):
        df = pd.read_excel(path, header=1)

    # 清洗：缺失值填充（少删多留，避免丢数据）
    fill_map = {
        "处理状态": "未知",
        "问题描述": "",
        "来源单位/地区": "未记录",
        "问题类型": "其他",
        "是否系统缺陷": "否",
    }
    for col, val in fill_map.items():
        if col in df.columns:
            df[col] = df[col].fillna(val)

    # 去重辅助列（透视表计数用）
    df["_count"] = 1
    return df


def compute_stats(df: pd.DataFrame) -> dict:
    """计算所有统计维度，返回可序列化的 dict。"""
    stats = {}
    stats["total"] = int(len(df))

    # 1) 问题类型分布
    if "问题类型" in df.columns:
        stats["by_type"] = {str(k): int(v) for k, v in df["问题类型"].value_counts().items()}

    # 2) 处理状态分布
    if "处理状态" in df.columns:
        stats["by_status"] = {str(k): int(v) for k, v in df["处理状态"].value_counts().items()}

    # 3) 来源地区分布
    if "来源单位/地区" in df.columns:
        stats["by_region"] = {str(k): int(v) for k, v in df["来源单位/地区"].value_counts().items()}

    # 4) 系统缺陷数
    if "是否系统缺陷" in df.columns:
        stats["defect_count"] = int((df["是否系统缺陷"] == "是").sum())

    # 5) 闭环率（已解决 + 已闭环 算作闭环）
    if "处理状态" in df.columns:
        closed = df["处理状态"].isin(["已闭环", "已解决"]).sum()
        stats["closed_count"] = int(closed)
        stats["close_rate"] = round(closed / len(df) * 100, 1) if len(df) else 0.0

    # 6) 按日趋势
    if "日期" in df.columns:
        d = df.copy()
        d["日期"] = pd.to_datetime(d["日期"], errors="coerce")
        daily = d.dropna(subset=["日期"]).groupby(d["日期"].dt.date)["_count"].sum()
        stats["by_date"] = {str(k): int(v) for k, v in daily.items()}

    # 7) 类型 × 状态 透视表
    if "问题类型" in df.columns and "处理状态" in df.columns:
        pivot = pd.pivot_table(
            df, index="问题类型", columns="处理状态",
            values="_count", aggfunc="sum", fill_value=0,
        )
        # 转成 {类型: {状态: 数量}}，NaN 处理
        pivot_dict = {}
        for idx, row in pivot.iterrows():
            pivot_dict[str(idx)] = {str(c): int(v) for c, v in row.items()}
        stats["pivot"] = pivot_dict

    stats["generated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    return stats


def export_excel(df: pd.DataFrame, stats: dict, out_path: str):
    """把统计结果导出为多 sheet 的 Excel 报表。"""
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        # 原始数据
        df.drop(columns=["_count"], errors="ignore").to_excel(writer, sheet_name="原始台账", index=False)

        # 问题类型分布
        if "by_type" in stats:
            pd.DataFrame(list(stats["by_type"].items()), columns=["问题类型", "数量"]) \
                .to_excel(writer, sheet_name="按问题类型", index=False)

        # 处理状态分布
        if "by_status" in stats:
            pd.DataFrame(list(stats["by_status"].items()), columns=["处理状态", "数量"]) \
                .to_excel(writer, sheet_name="按处理状态", index=False)

        # 类型 × 状态 透视
        if "pivot" in stats:
            pivot_df = pd.DataFrame(stats["pivot"]).fillna(0).astype(int).T.reset_index().rename(columns={"index": "问题类型"})
            pivot_df.to_excel(writer, sheet_name="类型x状态透视", index=False)

        # 概览
        overview = {
            "总工单数": stats.get("total", 0),
            "系统缺陷数": stats.get("defect_count", 0),
            "已闭环数": stats.get("closed_count", 0),
            "闭环率(%)": stats.get("close_rate", 0),
            "生成时间": stats.get("generated_at", ""),
        }
        pd.DataFrame(list(overview.items()), columns=["指标", "数值"]) \
            .to_excel(writer, sheet_name="概览", index=False)
    return out_path


if __name__ == "__main__":
    import sys
    if len(sys.argv) > 1:
        d = load_and_clean(sys.argv[1])
        s = compute_stats(d)
        print("总工单:", s["total"])
        print("类型分布:", s.get("by_type"))
        print("状态分布:", s.get("by_status"))
        print("系统缺陷:", s.get("defect_count"))
        print("闭环率:", s.get("close_rate"))
