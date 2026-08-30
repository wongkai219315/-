#!/usr/bin/env python3
"""
CT 球管失效数据初步分析脚本
================================
用途：读取 CT_Tube_Failure_Database_v1.xlsx，输出描述性统计、
      失效模式分布、KM 生存曲线、Weibull 拟合、影响因素分析。

依赖安装：
    pip install pandas openpyxl matplotlib lifelines scipy

使用方法：
    cd ~/Desktop/CT球管博士论文开题包
    python3 05_数据分析脚本.py

输出目录：./analysis_output/
"""

from __future__ import annotations

import os
import warnings
from pathlib import Path

import matplotlib.pyplot as plt
import pandas as pd

warnings.filterwarnings("ignore")

# 中文字体（Linux 环境）
plt.rcParams["font.sans-serif"] = ["DejaVu Sans", "SimHei", "Arial Unicode MS"]
plt.rcParams["axes.unicode_minus"] = False

BASE_DIR = Path(__file__).resolve().parent
DATA_FILE = BASE_DIR / "CT_Tube_Failure_Database_v1.xlsx"
OUTPUT_DIR = BASE_DIR / "analysis_output"


def load_data() -> pd.DataFrame:
    """Load failure records from Excel."""
    df = pd.read_excel(DATA_FILE, sheet_name="Failure_Records")
    df["install_date"] = pd.to_datetime(df["install_date"], errors="coerce")
    df["failure_date"] = pd.to_datetime(df["failure_date"], errors="coerce")

    # Auto-compute service life if missing
    if "service_life_days" in df.columns:
        computed = (df["failure_date"] - df["install_date"]).dt.days
        df["service_life_days"] = df["service_life_days"].fillna(computed)
    else:
        df["service_life_days"] = (df["failure_date"] - df["install_date"]).dt.days

    df["service_life_months"] = df["service_life_days"] / 30.44
    return df


def basic_summary(df: pd.DataFrame) -> pd.DataFrame:
    """Generate basic descriptive statistics."""
    summary = {
        "total_records": len(df),
        "lmb_tubes": (df["is_lmb"] == "是").sum(),
        "lmb_related_failures": (df["is_lmb_related"] == "是").sum(),
        "median_life_days": df["service_life_days"].median(),
        "median_life_months": df["service_life_months"].median(),
        "brands": df["ct_brand"].nunique(),
        "data_sources": df["data_source"].nunique(),
    }
    result = pd.DataFrame([summary]).T
    result.columns = ["value"]
    return result


def failure_mode_stats(df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Count failure modes at L1 and L2."""
    l1 = df["failure_mode_l1"].value_counts().reset_index()
    l1.columns = ["failure_mode_l1", "count"]
    l1["pct"] = (l1["count"] / l1["count"].sum() * 100).round(2)

    l2 = df["failure_mode_l2"].value_counts().reset_index()
    l2.columns = ["failure_mode_l2", "count"]
    l2["pct"] = (l2["count"] / l2["count"].sum() * 100).round(2)
    return l1, l2


def plot_failure_modes(l1: pd.DataFrame, output_dir: Path) -> None:
    """Bar chart for L1 failure modes."""
    fig, ax = plt.subplots(figsize=(10, 6))
    ax.barh(l1["failure_mode_l1"], l1["count"], color="#4472C4")
    ax.set_xlabel("Count")
    ax.set_title("L1 Failure Mode Distribution")
    ax.invert_yaxis()
    for i, (cnt, pct) in enumerate(zip(l1["count"], l1["pct"])):
        ax.text(cnt + 0.1, i, f"{pct}%", va="center")
    plt.tight_layout()
    plt.savefig(output_dir / "fig01_failure_mode_l1.png", dpi=150)
    plt.close()


def plot_life_histogram(df: pd.DataFrame, output_dir: Path) -> None:
    """Histogram of service life in months."""
    fig, ax = plt.subplots(figsize=(8, 5))
    ax.hist(df["service_life_months"].dropna(), bins=15, color="#70AD47", edgecolor="white")
    ax.set_xlabel("Service Life (months)")
    ax.set_ylabel("Frequency")
    ax.set_title("Service Life Distribution")
    plt.tight_layout()
    plt.savefig(output_dir / "fig02_life_histogram.png", dpi=150)
    plt.close()


def survival_analysis(df: pd.DataFrame, output_dir: Path) -> pd.DataFrame | None:
    """Kaplan-Meier survival curve (requires lifelines)."""
    try:
        from lifelines import KaplanMeierFitter
    except ImportError:
        print("[SKIP] lifelines not installed. Run: pip install lifelines")
        return None

    km_df = df.dropna(subset=["service_life_months"]).copy()
    km_df["event"] = 1  # all records are failures

    kmf = KaplanMeierFitter()
    kmf.fit(km_df["service_life_months"], event_observed=km_df["event"])

    fig, ax = plt.subplots(figsize=(8, 5))
    kmf.plot_survival_function(ax=ax)
    ax.set_xlabel("Time (months)")
    ax.set_ylabel("Survival Probability")
    ax.set_title("Kaplan-Meier Survival Curve")
    plt.tight_layout()
    plt.savefig(output_dir / "fig03_km_survival.png", dpi=150)
    plt.close()

    median = kmf.median_survival_time_
    summary = pd.DataFrame({"metric": ["median_survival_months"], "value": [median]})
    return summary


def weibull_fit(df: pd.DataFrame, output_dir: Path) -> pd.DataFrame | None:
    """Weibull distribution fit (requires scipy)."""
    try:
        from scipy.stats import weibull_min
    except ImportError:
        print("[SKIP] scipy not installed.")
        return None

    life = df["service_life_months"].dropna()
    life = life[life > 0]
    if len(life) < 3:
        print("[SKIP] Weibull: need at least 3 records")
        return None

    shape, loc, scale = weibull_min.fit(life, floc=0)
    result = pd.DataFrame(
        {
            "parameter": ["beta (shape)", "eta (scale, months)"],
            "value": [round(shape, 4), round(scale, 4)],
        }
    )

    fig, ax = plt.subplots(figsize=(8, 5))
    ax.hist(life, bins=15, density=True, alpha=0.6, color="#FFC000", label="Observed")
    x = pd.Series(range(1, int(life.max()) + 1))
    ax.plot(x, weibull_min.pdf(x, shape, loc=0, scale=scale), "r-", lw=2, label="Weibull fit")
    ax.set_xlabel("Service Life (months)")
    ax.set_ylabel("Density")
    ax.set_title(f"Weibull Fit (beta={shape:.2f}, eta={scale:.1f})")
    ax.legend()
    plt.tight_layout()
    plt.savefig(output_dir / "fig04_weibull_fit.png", dpi=150)
    plt.close()
    return result


def group_comparison(df: pd.DataFrame, output_dir: Path) -> None:
    """Grouped KM curves by is_lmb_related (requires lifelines)."""
    try:
        from lifelines import KaplanMeierFitter
    except ImportError:
        return

    km_df = df.dropna(subset=["service_life_months", "is_lmb_related"]).copy()
    if km_df["is_lmb_related"].nunique() < 2:
        return

    fig, ax = plt.subplots(figsize=(8, 5))
    for group, sub in km_df.groupby("is_lmb_related"):
        kmf = KaplanMeierFitter()
        kmf.fit(sub["service_life_months"], event_observed=[1] * len(sub), label=str(group))
        kmf.plot_survival_function(ax=ax)
    ax.set_title("Survival by LMB Related Failure")
    plt.tight_layout()
    plt.savefig(output_dir / "fig05_km_by_lmb_related.png", dpi=150)
    plt.close()


def export_tables(
    summary: pd.DataFrame,
    l1: pd.DataFrame,
    l2: pd.DataFrame,
    km_summary: pd.DataFrame | None,
    weibull_result: pd.DataFrame | None,
    output_dir: Path,
) -> None:
    """Export all tables to CSV."""
    summary.to_csv(output_dir / "table01_basic_summary.csv")
    l1.to_csv(output_dir / "table02_failure_mode_l1.csv", index=False)
    l2.to_csv(output_dir / "table03_failure_mode_l2.csv", index=False)
    if km_summary is not None:
        km_summary.to_csv(output_dir / "table04_km_summary.csv", index=False)
    if weibull_result is not None:
        weibull_result.to_csv(output_dir / "table05_weibull_params.csv", index=False)


def main() -> None:
    OUTPUT_DIR.mkdir(exist_ok=True)

    print(f"Loading: {DATA_FILE}")
    df = load_data()
    print(f"Records loaded: {len(df)}")

    summary = basic_summary(df)
    l1, l2 = failure_mode_stats(df)

    print("\n=== Basic Summary ===")
    print(summary.to_string())

    print("\n=== L1 Failure Modes ===")
    print(l1.to_string(index=False))

    plot_failure_modes(l1, OUTPUT_DIR)
    plot_life_histogram(df, OUTPUT_DIR)
    km_summary = survival_analysis(df, OUTPUT_DIR)
    weibull_result = weibull_fit(df, OUTPUT_DIR)
    group_comparison(df, OUTPUT_DIR)

    export_tables(summary, l1, l2, km_summary, weibull_result, OUTPUT_DIR)

    print(f"\nDone! Outputs saved to: {OUTPUT_DIR}")
    print("Files:")
    for f in sorted(OUTPUT_DIR.iterdir()):
        print(f"  - {f.name}")


if __name__ == "__main__":
    main()
