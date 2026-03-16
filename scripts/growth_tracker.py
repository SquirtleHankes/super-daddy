#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
生长曲线分析器 - 超级奶爸 AI 育儿助手
读取宝宝生长数据 CSV，生成带有 WHO 标准百分位线的交互式 HTML 生长曲线报告。

依赖安装：无额外依赖（仅使用标准库 + 内嵌 Chart.js CDN）

用法：
    python growth_tracker.py --gender <性别> --data <CSV文件路径> [--output <输出路径>]

示例：
    python growth_tracker.py --gender 男 --data growth.csv
    python growth_tracker.py --gender 女 --data growth.csv --output ./output
"""

import argparse
import csv
import json
import math
import os
import sys
from datetime import datetime


# ============================================================
# WHO 标准生长数据（0-36月龄，关键百分位线）
# 数据来源：WHO Child Growth Standards
# 格式：{月龄: [P3, P15, P50, P85, P97]}
# ============================================================

# 男孩体重（kg）
WEIGHT_BOYS = {
    0: [2.5, 2.9, 3.3, 3.9, 4.3],
    1: [3.4, 3.9, 4.5, 5.1, 5.7],
    2: [4.3, 4.9, 5.6, 6.3, 7.0],
    3: [5.0, 5.7, 6.4, 7.2, 7.9],
    4: [5.6, 6.3, 7.0, 7.8, 8.6],
    5: [6.0, 6.7, 7.5, 8.4, 9.2],
    6: [6.4, 7.1, 7.9, 8.8, 9.7],
    7: [6.7, 7.4, 8.3, 9.2, 10.1],
    8: [6.9, 7.7, 8.6, 9.6, 10.5],
    9: [7.1, 7.9, 8.9, 9.9, 10.9],
    10: [7.4, 8.2, 9.2, 10.2, 11.2],
    11: [7.6, 8.4, 9.4, 10.5, 11.5],
    12: [7.7, 8.6, 9.6, 10.8, 11.8],
    15: [8.3, 9.2, 10.3, 11.5, 12.7],
    18: [8.8, 9.8, 10.9, 12.2, 13.5],
    21: [9.3, 10.3, 11.5, 12.9, 14.2],
    24: [9.7, 10.8, 12.2, 13.6, 15.0],
    27: [10.1, 11.3, 12.7, 14.2, 15.7],
    30: [10.5, 11.8, 13.3, 14.9, 16.5],
    33: [10.9, 12.3, 13.8, 15.5, 17.2],
    36: [11.3, 12.7, 14.3, 16.1, 17.8],
}

# 女孩体重（kg）
WEIGHT_GIRLS = {
    0: [2.4, 2.8, 3.2, 3.7, 4.0],
    1: [3.2, 3.6, 4.2, 4.8, 5.3],
    2: [3.9, 4.5, 5.1, 5.8, 6.5],
    3: [4.5, 5.1, 5.8, 6.6, 7.3],
    4: [5.0, 5.7, 6.4, 7.3, 8.0],
    5: [5.4, 6.1, 6.9, 7.8, 8.6],
    6: [5.7, 6.5, 7.3, 8.2, 9.1],
    7: [6.0, 6.8, 7.6, 8.6, 9.5],
    8: [6.3, 7.0, 7.9, 9.0, 9.9],
    9: [6.5, 7.3, 8.2, 9.3, 10.2],
    10: [6.7, 7.5, 8.5, 9.6, 10.5],
    11: [6.9, 7.7, 8.7, 9.9, 10.9],
    12: [7.0, 7.9, 8.9, 10.1, 11.2],
    15: [7.6, 8.5, 9.6, 10.9, 12.1],
    18: [8.1, 9.1, 10.2, 11.6, 12.9],
    21: [8.6, 9.6, 10.9, 12.4, 13.7],
    24: [9.0, 10.2, 11.5, 13.0, 14.5],
    27: [9.5, 10.7, 12.1, 13.7, 15.3],
    30: [9.9, 11.2, 12.7, 14.4, 16.0],
    33: [10.3, 11.6, 13.3, 15.0, 16.8],
    36: [10.8, 12.1, 13.9, 15.7, 17.5],
}

# 男孩身高（cm）
HEIGHT_BOYS = {
    0: [46.3, 48.0, 49.9, 51.8, 53.4],
    1: [50.8, 52.5, 54.7, 56.7, 58.4],
    2: [54.4, 56.2, 58.4, 60.6, 62.4],
    3: [57.3, 59.2, 61.4, 63.5, 65.5],
    4: [59.7, 61.6, 63.9, 66.0, 68.0],
    5: [61.7, 63.6, 65.9, 68.1, 70.1],
    6: [63.3, 65.3, 67.6, 69.8, 71.9],
    7: [64.8, 66.8, 69.2, 71.3, 73.5],
    8: [66.2, 68.2, 70.6, 72.8, 75.0],
    9: [67.5, 69.5, 72.0, 74.2, 76.5],
    10: [68.7, 70.7, 73.3, 75.6, 77.9],
    11: [69.9, 71.9, 74.5, 76.9, 79.2],
    12: [71.0, 73.0, 75.7, 78.1, 80.5],
    15: [74.1, 76.2, 79.1, 81.7, 84.2],
    18: [76.9, 79.1, 82.3, 85.0, 87.7],
    21: [79.4, 81.7, 85.1, 88.0, 90.9],
    24: [81.7, 84.1, 87.8, 90.9, 93.9],
    27: [83.4, 86.1, 89.6, 93.1, 96.1],
    30: [85.1, 87.9, 91.9, 95.3, 98.4],
    33: [86.8, 89.8, 94.0, 97.4, 100.6],
    36: [88.7, 91.6, 96.1, 99.5, 102.7],
}

# 女孩身高（cm）
HEIGHT_GIRLS = {
    0: [45.6, 47.2, 49.1, 51.0, 52.7],
    1: [49.8, 51.4, 53.7, 55.6, 57.4],
    2: [53.0, 54.7, 57.1, 59.1, 61.1],
    3: [55.6, 57.4, 59.8, 61.9, 63.9],
    4: [57.8, 59.7, 62.1, 64.3, 66.4],
    5: [59.6, 61.5, 64.0, 66.2, 68.5],
    6: [61.2, 63.2, 65.7, 68.0, 70.3],
    7: [62.7, 64.7, 67.3, 69.6, 72.0],
    8: [64.0, 66.1, 68.7, 71.1, 73.5],
    9: [65.3, 67.3, 70.1, 72.6, 75.0],
    10: [66.5, 68.5, 71.5, 73.9, 76.4],
    11: [67.7, 69.7, 72.8, 75.3, 77.8],
    12: [68.9, 70.9, 74.0, 76.6, 79.2],
    15: [72.0, 74.0, 77.5, 80.2, 83.0],
    18: [74.9, 77.0, 80.7, 83.6, 86.5],
    21: [77.5, 79.8, 83.7, 86.7, 89.8],
    24: [80.0, 82.5, 86.4, 89.6, 92.8],
    27: [81.6, 84.4, 88.3, 92.0, 95.2],
    30: [83.4, 86.3, 90.7, 94.3, 97.6],
    33: [85.3, 88.2, 92.9, 96.6, 100.0],
    36: [87.4, 90.2, 95.1, 98.8, 102.2],
}

# 男孩头围（cm）
HEAD_CIRC_BOYS = {
    0: [32.1, 33.1, 34.5, 35.8, 36.9],
    1: [35.1, 36.0, 37.3, 38.5, 39.5],
    2: [37.0, 37.9, 39.1, 40.3, 41.3],
    3: [38.3, 39.2, 40.5, 41.7, 42.7],
    4: [39.4, 40.2, 41.6, 42.8, 43.8],
    5: [40.3, 41.0, 42.6, 43.7, 44.7],
    6: [40.9, 41.7, 43.3, 44.4, 45.5],
    7: [41.5, 42.3, 43.9, 45.0, 46.1],
    8: [42.0, 42.8, 44.4, 45.5, 46.7],
    9: [42.4, 43.3, 44.8, 46.0, 47.1],
    10: [42.8, 43.7, 45.2, 46.4, 47.5],
    11: [43.2, 44.0, 45.6, 46.8, 47.9],
    12: [43.5, 44.3, 45.9, 47.1, 48.2],
    15: [44.2, 45.1, 46.7, 47.9, 49.1],
    18: [44.8, 45.7, 47.4, 48.6, 49.8],
    21: [45.3, 46.1, 47.8, 49.1, 50.3],
    24: [45.6, 46.5, 48.3, 49.6, 50.8],
    27: [45.9, 46.8, 48.6, 49.9, 51.1],
    30: [46.1, 47.1, 48.8, 50.2, 51.4],
    33: [46.4, 47.3, 49.1, 50.5, 51.7],
    36: [46.6, 47.5, 49.3, 50.7, 51.9],
}

# 女孩头围（cm）
HEAD_CIRC_GIRLS = {
    0: [31.5, 32.4, 33.9, 35.1, 36.1],
    1: [34.2, 35.1, 36.5, 37.8, 38.8],
    2: [35.8, 36.7, 38.3, 39.5, 40.6],
    3: [37.1, 38.0, 39.5, 40.8, 41.9],
    4: [38.1, 39.0, 40.6, 41.8, 42.9],
    5: [38.9, 39.8, 41.5, 42.7, 43.8],
    6: [39.6, 40.5, 42.2, 43.4, 44.6],
    7: [40.2, 41.0, 42.8, 44.1, 45.2],
    8: [40.7, 41.6, 43.4, 44.6, 45.8],
    9: [41.2, 42.0, 43.8, 45.1, 46.3],
    10: [41.5, 42.4, 44.2, 45.5, 46.7],
    11: [41.9, 42.8, 44.6, 45.9, 47.1],
    12: [42.2, 43.1, 44.9, 46.3, 47.5],
    15: [43.0, 43.9, 45.7, 47.1, 48.3],
    18: [43.5, 44.5, 46.2, 47.7, 48.9],
    21: [44.0, 45.0, 46.7, 48.2, 49.5],
    24: [44.4, 45.4, 47.2, 48.7, 50.0],
    27: [44.7, 45.7, 47.5, 49.0, 50.3],
    30: [44.9, 46.0, 47.8, 49.3, 50.6],
    33: [45.2, 46.2, 48.1, 49.6, 50.9],
    36: [45.4, 46.4, 48.3, 49.8, 51.1],
}


def interpolate_who_data(who_data, target_month):
    """
    线性插值获取任意月龄的 WHO 标准值
    """
    months = sorted(who_data.keys())
    if target_month <= months[0]:
        return who_data[months[0]]
    if target_month >= months[-1]:
        return who_data[months[-1]]

    # 找到前后两个已知月龄
    for i in range(len(months) - 1):
        if months[i] <= target_month <= months[i + 1]:
            m1, m2 = months[i], months[i + 1]
            ratio = (target_month - m1) / (m2 - m1)
            v1, v2 = who_data[m1], who_data[m2]
            return [round(v1[j] + (v2[j] - v1[j]) * ratio, 1) for j in range(5)]

    return who_data[months[-1]]


def get_who_datasets(gender):
    """获取对应性别的 WHO 数据集"""
    if gender == "男":
        return WEIGHT_BOYS, HEIGHT_BOYS, HEAD_CIRC_BOYS
    else:
        return WEIGHT_GIRLS, HEIGHT_GIRLS, HEAD_CIRC_GIRLS


def calculate_bmi(weight_kg, height_cm):
    """计算 BMI"""
    if height_cm and weight_kg and height_cm > 0:
        return round(weight_kg / ((height_cm / 100) ** 2), 1)
    return None


def evaluate_percentile(value, percentiles):
    """
    评估一个值在百分位线中的位置
    返回：(百分位描述, 评级)
    """
    if value is None:
        return "无数据", "neutral"

    p3, p15, p50, p85, p97 = percentiles

    if value < p3:
        return "< P3（偏低）", "warning"
    elif value < p15:
        return "P3-P15（中下）", "info"
    elif value < p50:
        return "P15-P50（中等偏下）", "normal"
    elif value < p85:
        return "P50-P85（中等偏上）", "normal"
    elif value < p97:
        return "P85-P97（中上）", "info"
    else:
        return "> P97（偏高）", "warning"


def generate_trend_analysis(data_rows, weight_data, height_data, head_data, gender):
    """生成趋势分析文字"""
    analyses = []

    if len(data_rows) < 2:
        analyses.append("📊 数据点较少，建议持续记录以获得更准确的趋势分析。")
        return analyses

    # 体重趋势分析
    weight_values = [(r["月龄"], r["体重kg"]) for r in data_rows if r.get("体重kg")]
    if len(weight_values) >= 2:
        last_month, last_weight = weight_values[-1]
        prev_month, prev_weight = weight_values[-2]
        if last_month > prev_month:
            monthly_gain = (last_weight - prev_weight) / (last_month - prev_month)
            who_percentiles = interpolate_who_data(weight_data, last_month)
            _, rating = evaluate_percentile(last_weight, who_percentiles)

            if rating == "warning" and last_weight > who_percentiles[4]:
                analyses.append(f"⚠️ 体重偏高（> P97），月均增长 {monthly_gain:.2f} kg。建议关注饮食结构，适当增加运动量。")
            elif rating == "warning" and last_weight < who_percentiles[0]:
                analyses.append(f"⚠️ 体重偏低（< P3），月均增长 {monthly_gain:.2f} kg。建议增加营养摄入，必要时咨询医生。")
            elif monthly_gain > 1.5 and last_month <= 6:
                analyses.append(f"📈 体重增长较快（月均 {monthly_gain:.2f} kg），目前在正常范围内，继续保持。")
            else:
                analyses.append(f"✅ 体重增长良好（月均 {monthly_gain:.2f} kg），处于正常范围。")

    # 身高趋势分析
    height_values = [(r["月龄"], r["身高cm"]) for r in data_rows if r.get("身高cm")]
    if len(height_values) >= 2:
        last_month, last_height = height_values[-1]
        prev_month, prev_height = height_values[-2]
        if last_month > prev_month:
            monthly_growth = (last_height - prev_height) / (last_month - prev_month)
            who_percentiles = interpolate_who_data(height_data, last_month)
            _, rating = evaluate_percentile(last_height, who_percentiles)

            if rating == "warning" and last_height < who_percentiles[0]:
                analyses.append(f"⚠️ 身高偏低（< P3），月均增长 {monthly_growth:.1f} cm。建议保证充足睡眠和营养，必要时咨询医生。")
            else:
                analyses.append(f"✅ 身高增长正常（月均 {monthly_growth:.1f} cm），继续保持良好的营养和作息。")

    # 头围分析
    head_values = [(r["月龄"], r["头围cm"]) for r in data_rows if r.get("头围cm")]
    if head_values:
        last_month, last_head = head_values[-1]
        who_percentiles = interpolate_who_data(head_data, last_month)
        desc, rating = evaluate_percentile(last_head, who_percentiles)
        if rating == "warning":
            analyses.append(f"⚠️ 头围 {desc}，建议在下次体检时重点关注，必要时咨询医生。")
        else:
            analyses.append(f"✅ 头围发育正常，处于 {desc}。")

    if not analyses:
        analyses.append("📊 数据不足以生成趋势分析，请补充更多测量记录。")

    return analyses


def read_csv_data(filepath):
    """
    读取 CSV 生长数据，支持多种分隔符和格式容错
    """
    data_rows = []

    with open(filepath, "r", encoding="utf-8-sig") as f:
        content = f.read().strip()

    if not content:
        print("错误：CSV 文件为空")
        sys.exit(1)

    # 自动检测分隔符
    first_line = content.split("\n")[0]
    if "\t" in first_line:
        delimiter = "\t"
    elif ";" in first_line:
        delimiter = ";"
    else:
        delimiter = ","

    reader = csv.DictReader(content.splitlines(), delimiter=delimiter)

    # 字段名标准化映射
    field_map = {
        "月龄": "月龄", "age": "月龄", "month": "月龄", "months": "月龄",
        "体重": "体重kg", "体重kg": "体重kg", "体重(kg)": "体重kg", "weight": "体重kg", "weight_kg": "体重kg",
        "身高": "身高cm", "身高cm": "身高cm", "身高(cm)": "身高cm", "height": "身高cm", "height_cm": "身高cm",
        "身长": "身高cm", "身长cm": "身高cm", "身长(cm)": "身高cm", "length": "身高cm",
        "头围": "头围cm", "头围cm": "头围cm", "头围(cm)": "头围cm", "head": "头围cm", "head_circumference": "头围cm",
    }

    for row_dict in reader:
        mapped = {}
        for key, value in row_dict.items():
            clean_key = key.strip().lower()
            for k, v in field_map.items():
                if clean_key == k.lower():
                    try:
                        mapped[v] = float(value.strip()) if value and value.strip() else None
                    except ValueError:
                        mapped[v] = None
                    break

        if "月龄" in mapped and mapped["月龄"] is not None:
            mapped["月龄"] = int(mapped["月龄"])
            data_rows.append(mapped)

    if not data_rows:
        print("错误：未能从 CSV 中解析出有效数据。请确保文件包含 '月龄' 列。")
        sys.exit(1)

    # 按月龄排序
    data_rows.sort(key=lambda x: x["月龄"])
    return data_rows


def generate_html_report(data_rows, gender, weight_data, height_data, head_data, analyses):
    """生成交互式 HTML 报告"""

    max_month = max(r["月龄"] for r in data_rows)
    # 生成 WHO 标准数据点（覆盖用户数据范围）
    who_months = sorted(set(list(range(0, min(max_month + 3, 37))) + [r["月龄"] for r in data_rows]))

    def make_who_series(who_data, months):
        """为 Chart.js 生成 WHO 百分位线数据"""
        lines = {f"P{p}": [] for p in [3, 15, 50, 85, 97]}
        labels = []
        for m in months:
            vals = interpolate_who_data(who_data, m)
            labels.append(m)
            for i, p in enumerate([3, 15, 50, 85, 97]):
                lines[f"P{p}"].append(vals[i])
        return labels, lines

    def make_user_series(data_rows, key):
        """为 Chart.js 生成用户数据系列"""
        points = []
        for r in data_rows:
            if r.get(key) is not None:
                points.append({"x": r["月龄"], "y": r[key]})
        return points

    # 生成 BMI 数据
    bmi_points = []
    for r in data_rows:
        bmi = calculate_bmi(r.get("体重kg"), r.get("身高cm"))
        if bmi:
            bmi_points.append({"x": r["月龄"], "y": bmi})

    # 生成各维度的数据评估表
    eval_rows = []
    for r in data_rows:
        month = r["月龄"]
        row_eval = {"月龄": month}

        if r.get("体重kg"):
            w_perc = interpolate_who_data(weight_data, month)
            desc, _ = evaluate_percentile(r["体重kg"], w_perc)
            row_eval["体重"] = f'{r["体重kg"]} kg ({desc})'
        else:
            row_eval["体重"] = "—"

        if r.get("身高cm"):
            h_perc = interpolate_who_data(height_data, month)
            desc, _ = evaluate_percentile(r["身高cm"], h_perc)
            row_eval["身高"] = f'{r["身高cm"]} cm ({desc})'
        else:
            row_eval["身高"] = "—"

        if r.get("头围cm"):
            hc_perc = interpolate_who_data(head_data, month)
            desc, _ = evaluate_percentile(r["头围cm"], hc_perc)
            row_eval["头围"] = f'{r["头围cm"]} cm ({desc})'
        else:
            row_eval["头围"] = "—"

        bmi = calculate_bmi(r.get("体重kg"), r.get("身高cm"))
        row_eval["BMI"] = f"{bmi}" if bmi else "—"

        eval_rows.append(row_eval)

    # 各图表数据
    w_labels, w_who = make_who_series(weight_data, who_months)
    h_labels, h_who = make_who_series(height_data, who_months)
    hc_labels, hc_who = make_who_series(head_data, who_months)

    w_user = make_user_series(data_rows, "体重kg")
    h_user = make_user_series(data_rows, "身高cm")
    hc_user = make_user_series(data_rows, "头围cm")

    gender_label = "男孩" if gender == "男" else "女孩"
    primary_color = "#4472C4" if gender == "男" else "#E91E8C"

    # 构建评估表 HTML
    eval_html = ""
    for er in eval_rows:
        eval_html += f"""<tr>
            <td>{er['月龄']}月</td>
            <td>{er['体重']}</td>
            <td>{er['身高']}</td>
            <td>{er['头围']}</td>
            <td>{er['BMI']}</td>
        </tr>"""

    analyses_html = ""
    for a in analyses:
        analyses_html += f"<li>{a}</li>"

    html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>宝宝生长曲线报告</title>
    <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.0/dist/chart.umd.min.js"></script>
    <style>
        * {{ margin: 0; padding: 0; box-sizing: border-box; }}
        body {{ font-family: 'PingFang SC', 'Microsoft YaHei', sans-serif; background: #f5f7fa; color: #333; }}
        .container {{ max-width: 1200px; margin: 0 auto; padding: 20px; }}
        .header {{ text-align: center; padding: 30px 0; background: linear-gradient(135deg, {primary_color}, #6C5CE7); color: white; border-radius: 16px; margin-bottom: 30px; }}
        .header h1 {{ font-size: 28px; margin-bottom: 10px; }}
        .header p {{ font-size: 14px; opacity: 0.9; }}
        .chart-grid {{ display: grid; grid-template-columns: 1fr 1fr; gap: 20px; margin-bottom: 30px; }}
        .chart-card {{ background: white; border-radius: 12px; padding: 20px; box-shadow: 0 2px 12px rgba(0,0,0,0.08); }}
        .chart-card h3 {{ margin-bottom: 15px; color: {primary_color}; font-size: 16px; }}
        .chart-card canvas {{ max-height: 300px; }}
        .section {{ background: white; border-radius: 12px; padding: 24px; box-shadow: 0 2px 12px rgba(0,0,0,0.08); margin-bottom: 20px; }}
        .section h2 {{ color: {primary_color}; font-size: 20px; margin-bottom: 16px; padding-bottom: 8px; border-bottom: 2px solid {primary_color}; }}
        table {{ width: 100%; border-collapse: collapse; font-size: 14px; }}
        th {{ background: {primary_color}; color: white; padding: 10px 8px; text-align: center; }}
        td {{ padding: 8px; text-align: center; border-bottom: 1px solid #eee; }}
        tr:hover {{ background: #f0f5ff; }}
        .analysis-list {{ list-style: none; padding: 0; }}
        .analysis-list li {{ padding: 10px 16px; margin: 8px 0; background: #f8f9fa; border-radius: 8px; line-height: 1.6; }}
        .footer {{ text-align: center; padding: 20px; color: #999; font-size: 12px; }}
        @media (max-width: 768px) {{
            .chart-grid {{ grid-template-columns: 1fr; }}
            .container {{ padding: 10px; }}
        }}
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>📈 宝宝生长曲线报告</h1>
            <p>{gender_label} · 数据范围：0-{max_month}月龄 · WHO 标准对照 · 生成日期：{datetime.now().strftime('%Y-%m-%d')}</p>
        </div>

        <div class="chart-grid">
            <div class="chart-card"><h3>📊 体重曲线（kg）</h3><canvas id="weightChart"></canvas></div>
            <div class="chart-card"><h3>📊 身高曲线（cm）</h3><canvas id="heightChart"></canvas></div>
            <div class="chart-card"><h3>📊 头围曲线（cm）</h3><canvas id="headChart"></canvas></div>
            <div class="chart-card"><h3>📊 BMI 曲线</h3><canvas id="bmiChart"></canvas></div>
        </div>

        <div class="section">
            <h2>📋 数据评估明细</h2>
            <table>
                <thead><tr><th>月龄</th><th>体重</th><th>身高</th><th>头围</th><th>BMI</th></tr></thead>
                <tbody>{eval_html}</tbody>
            </table>
        </div>

        <div class="section">
            <h2>📝 趋势分析与建议</h2>
            <ul class="analysis-list">{analyses_html}</ul>
        </div>

        <div class="footer">
            <p>⚠️ 本报告基于 WHO 儿童生长标准生成，仅供参考，不构成医疗建议。如有疑虑请咨询专业儿科医生。</p>
            <p>超级奶爸 AI 育儿助手 · {datetime.now().strftime('%Y-%m-%d %H:%M')}</p>
        </div>
    </div>

    <script>
        const whoColors = {{
            P3: 'rgba(200,200,200,0.5)',
            P15: 'rgba(150,180,220,0.5)',
            P50: 'rgba(100,150,200,0.8)',
            P85: 'rgba(150,180,220,0.5)',
            P97: 'rgba(200,200,200,0.5)',
        }};

        function createWHODatasets(labels, whoData) {{
            return [
                {{ label: 'P3', data: labels.map((l,i) => ({{x: l, y: whoData.P3[i]}})), borderColor: whoColors.P3, borderDash: [5,5], pointRadius: 0, borderWidth: 1, fill: false }},
                {{ label: 'P15', data: labels.map((l,i) => ({{x: l, y: whoData.P15[i]}})), borderColor: whoColors.P15, borderDash: [3,3], pointRadius: 0, borderWidth: 1, fill: false }},
                {{ label: 'P50', data: labels.map((l,i) => ({{x: l, y: whoData.P50[i]}})), borderColor: whoColors.P50, borderWidth: 2, pointRadius: 0, fill: false }},
                {{ label: 'P85', data: labels.map((l,i) => ({{x: l, y: whoData.P85[i]}})), borderColor: whoColors.P85, borderDash: [3,3], pointRadius: 0, borderWidth: 1, fill: false }},
                {{ label: 'P97', data: labels.map((l,i) => ({{x: l, y: whoData.P97[i]}})), borderColor: whoColors.P97, borderDash: [5,5], pointRadius: 0, borderWidth: 1, fill: false }},
            ];
        }}

        function createChart(canvasId, title, labels, whoData, userData, yLabel) {{
            const datasets = createWHODatasets(labels, whoData);
            datasets.push({{
                label: '宝宝数据',
                data: userData,
                borderColor: '{primary_color}',
                backgroundColor: '{primary_color}',
                pointRadius: 6,
                pointHoverRadius: 8,
                borderWidth: 3,
                fill: false,
                tension: 0.3,
            }});
            new Chart(document.getElementById(canvasId), {{
                type: 'line',
                data: {{ datasets }},
                options: {{
                    responsive: true,
                    plugins: {{ legend: {{ position: 'bottom', labels: {{ font: {{ size: 11 }} }} }} }},
                    scales: {{
                        x: {{ type: 'linear', title: {{ display: true, text: '月龄' }}, min: 0 }},
                        y: {{ title: {{ display: true, text: yLabel }} }},
                    }}
                }}
            }});
        }}

        // 体重图
        createChart('weightChart', '体重', {json.dumps(w_labels)}, {json.dumps(w_who)}, {json.dumps(w_user)}, '体重 (kg)');
        // 身高图
        createChart('heightChart', '身高', {json.dumps(h_labels)}, {json.dumps(h_who)}, {json.dumps(h_user)}, '身高 (cm)');
        // 头围图
        createChart('headChart', '头围', {json.dumps(hc_labels)}, {json.dumps(hc_who)}, {json.dumps(hc_user)}, '头围 (cm)');

        // BMI 图（简单散点线图，无WHO基准线）
        new Chart(document.getElementById('bmiChart'), {{
            type: 'line',
            data: {{
                datasets: [{{
                    label: 'BMI',
                    data: {json.dumps(bmi_points)},
                    borderColor: '{primary_color}',
                    backgroundColor: '{primary_color}',
                    pointRadius: 6,
                    pointHoverRadius: 8,
                    borderWidth: 3,
                    fill: false,
                    tension: 0.3,
                }}]
            }},
            options: {{
                responsive: true,
                plugins: {{ legend: {{ position: 'bottom' }} }},
                scales: {{
                    x: {{ type: 'linear', title: {{ display: true, text: '月龄' }}, min: 0 }},
                    y: {{ title: {{ display: true, text: 'BMI (kg/m²)' }} }},
                }}
            }}
        }});
    </script>
</body>
</html>"""

    return html


# ============================================================
# 主程序
# ============================================================

def main():
    parser = argparse.ArgumentParser(
        description="📈 生长曲线分析器 - 超级奶爸 AI 育儿助手",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument("--gender", type=str, required=True, choices=["男", "女"],
                        help="宝宝性别：男/女")
    parser.add_argument("--data", type=str, required=True,
                        help="CSV 数据文件路径")
    parser.add_argument("--output", type=str, default=".",
                        help="输出目录（默认当前目录）")

    args = parser.parse_args()

    # 检查文件是否存在
    if not os.path.isfile(args.data):
        print(f"错误：找不到数据文件 '{args.data}'")
        sys.exit(1)

    # 读取数据
    print(f"📋 正在读取生长数据: {args.data}")
    data_rows = read_csv_data(args.data)
    print(f"   读取到 {len(data_rows)} 条有效记录")

    # 获取 WHO 标准数据
    weight_data, height_data, head_data = get_who_datasets(args.gender)

    # 生成趋势分析
    analyses = generate_trend_analysis(data_rows, weight_data, height_data, head_data, args.gender)

    # 生成 HTML 报告
    print("📊 正在生成生长曲线报告...")
    html = generate_html_report(data_rows, args.gender, weight_data, height_data, head_data, analyses)

    # 保存文件
    os.makedirs(args.output, exist_ok=True)
    filepath = os.path.join(args.output, "生长曲线报告.html")
    with open(filepath, "w", encoding="utf-8") as f:
        f.write(html)

    print(f"\n✅ 生长曲线报告已生成：{filepath}")
    print("   请在浏览器中打开查看交互式图表")


if __name__ == "__main__":
    main()
