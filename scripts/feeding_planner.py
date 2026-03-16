#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
喂养计划生成器 - 超级奶爸 AI 育儿助手
根据宝宝月龄和喂养方式生成个性化喂养计划 Excel 文件。

依赖安装：pip install openpyxl

用法：
    python feeding_planner.py --age <月龄> --method <喂养方式> [--allergens <过敏原>] [--output <输出路径>]

示例：
    python feeding_planner.py --age 8 --method 混合
    python feeding_planner.py --age 12 --method 奶粉 --allergens 牛奶,鸡蛋 --output ./output
"""

import argparse
import os
import sys
from datetime import datetime

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("错误：缺少 openpyxl 库，请执行 pip install openpyxl 安装")
    sys.exit(1)


# ============================================================
# 数据定义
# ============================================================

# 分月龄奶量参考（基于 WHO / 中国营养学会指南）
MILK_PLAN = {
    # (每日次数, 每次奶量ml, 间隔小时, 备注)
    0: (8, 30,   2.5, "出生第一周按需喂养，每次 20-60ml，逐渐增加"),
    1: (7, 90,   3,   "按需喂养，每次 60-120ml"),
    2: (6, 120,  3,   "每次 100-150ml，可开始建立规律"),
    3: (6, 150,  3,   "每次 120-180ml，夜间可逐渐拉长间隔"),
    4: (5, 180,  3.5, "每次 150-210ml，部分宝宝夜间可断一次奶"),
    5: (5, 200,  3.5, "每次 180-220ml，为添加辅食做准备"),
    6: (4, 200,  4,   "开始添加辅食，奶量可适当减少"),
    7: (4, 200,  4,   "辅食 1-2 餐/天，奶量 600-800ml/天"),
    8: (3, 200,  4.5, "辅食 2-3 餐/天，奶量 600-800ml/天"),
    9: (3, 200,  4.5, "辅食 2-3 餐/天，奶量 600-800ml/天"),
    10: (3, 200, 5,   "辅食 3 餐/天，奶量 500-700ml/天"),
    11: (3, 200, 5,   "辅食 3 餐/天，奶量 500-700ml/天"),
    12: (3, 180, 5,   "以辅食为主，奶量 400-600ml/天"),
}

# 13-72月龄奶量简化参考
TODDLER_MILK = {
    (13, 18): (2, 200, "每日 2 次奶，约 400-500ml/天，辅食为主食"),
    (19, 24): (2, 200, "每日 2 次奶，约 400-500ml/天，逐渐过渡到幼儿饮食"),
    (25, 36): (2, 200, "每日 2 次奶，约 300-500ml/天，可选择鲜牛奶"),
    (37, 72): (1, 250, "每日 1-2 次奶，约 300-500ml/天，饮食已接近成人"),
}

def get_milk_plan(age):
    """根据月龄获取奶量计划"""
    if age <= 12:
        return MILK_PLAN.get(age, MILK_PLAN[12])
    for (low, high), plan in TODDLER_MILK.items():
        if low <= age <= high:
            return plan
    return TODDLER_MILK[(37, 72)]


# 辅食阶段数据
FOOD_STAGES = {
    (6, 7): {
        "阶段": "辅食初期",
        "性状": "泥糊状（细腻如酸奶）",
        "每日餐次": "1-2 餐",
        "食物种类": [
            "高铁米粉（强化铁婴儿米粉）",
            "蔬菜泥（胡萝卜、南瓜、土豆、西蓝花）",
            "水果泥（苹果、梨、香蕉、牛油果）",
            "蛋黄泥（从 1/4 个开始）",
        ],
        "一周食谱": [
            {"日": "周一", "上午": "高铁米粉", "下午": "胡萝卜泥"},
            {"日": "周二", "上午": "高铁米粉", "下午": "南瓜泥"},
            {"日": "周三", "上午": "高铁米粉 + 苹果泥", "下午": "土豆泥"},
            {"日": "周四", "上午": "高铁米粉 + 蛋黄泥(1/4)", "下午": "西蓝花泥"},
            {"日": "周五", "上午": "高铁米粉 + 梨泥", "下午": "胡萝卜泥"},
            {"日": "周六", "上午": "高铁米粉 + 香蕉泥", "下午": "南瓜泥"},
            {"日": "周日", "上午": "高铁米粉 + 牛油果泥", "下午": "土豆泥"},
        ],
    },
    (8, 9): {
        "阶段": "辅食中期",
        "性状": "碎末状（稠粥/细碎颗粒）",
        "每日餐次": "2-3 餐",
        "食物种类": [
            "稠粥/烂面条",
            "肉泥（猪肉、鸡肉、牛肉）",
            "鱼泥（三文鱼、鳕鱼，注意去刺）",
            "豆腐泥",
            "各类蔬菜碎（菠菜、小白菜、番茄）",
            "水果碎（草莓、蓝莓、猕猴桃）",
            "全蛋（如无过敏可尝试）",
        ],
        "一周食谱": [
            {"日": "周一", "上午": "鸡肉蔬菜粥", "中午": "米粉 + 南瓜碎", "下午": "苹果碎"},
            {"日": "周二", "上午": "猪肉碎面条", "中午": "蛋黄豆腐泥", "下午": "香蕉碎"},
            {"日": "周三", "上午": "三文鱼粥", "中午": "胡萝卜鸡肉泥", "下午": "梨碎"},
            {"日": "周四", "上午": "牛肉番茄粥", "中午": "菠菜豆腐碎", "下午": "蓝莓碎"},
            {"日": "周五", "上午": "鳕鱼蔬菜粥", "中午": "全蛋蒸糕", "下午": "猕猴桃碎"},
            {"日": "周六", "上午": "鸡肉小白菜面", "中午": "南瓜猪肉泥", "下午": "草莓碎"},
            {"日": "周日", "上午": "三文鱼土豆粥", "中午": "西蓝花蛋羹", "下午": "牛油果碎"},
        ],
    },
    (10, 12): {
        "阶段": "辅食后期",
        "性状": "小块/软丁状（手指食物）",
        "每日餐次": "3 餐 + 1-2 次点心",
        "食物种类": [
            "软饭/小馄饨/小饺子",
            "肉丁/肉丸（鸡、猪、牛、虾）",
            "蔬菜丁（煮软的胡萝卜条、西蓝花小朵）",
            "水果条/块（香蕉段、蒸苹果条）",
            "手指食物（蒸红薯条、面包条）",
            "酸奶（无糖/低糖）",
            "奶酪（低钠款）",
        ],
        "一周食谱": [
            {"日": "周一", "上午": "鸡肉蔬菜软饭", "中午": "肉丸番茄面", "下午": "蒸红薯条 + 酸奶"},
            {"日": "周二", "上午": "虾仁蛋炒饭（碎）", "中午": "猪肉馄饨", "下午": "香蕉段 + 奶酪"},
            {"日": "周三", "上午": "牛肉土豆软饭", "中午": "鳕鱼蔬菜面", "下午": "蒸苹果条 + 酸奶"},
            {"日": "周四", "上午": "鸡肉粥 + 西蓝花", "中午": "胡萝卜猪肉饺子", "下午": "面包条 + 牛油果"},
            {"日": "周五", "上午": "三文鱼软饭", "中午": "番茄鸡蛋面", "下午": "蒸南瓜块 + 酸奶"},
            {"日": "周六", "上午": "牛肉蔬菜粥", "中午": "虾仁小馄饨", "下午": "香蕉 + 奶酪条"},
            {"日": "周日", "上午": "鸡肉菌菇软饭", "中午": "猪肉蔬菜面", "下午": "蒸梨块 + 酸奶"},
        ],
    },
    (13, 24): {
        "阶段": "幼儿饮食过渡期",
        "性状": "小块状（逐渐接近成人饮食，少盐少糖）",
        "每日餐次": "3 正餐 + 2 次加餐",
        "食物种类": [
            "米饭/面条/馒头/面包",
            "各类肉类（鸡、鱼、虾、猪、牛）",
            "鸡蛋（每日 1 个）",
            "各类蔬菜（绿叶菜、根茎类、菌菇类）",
            "各类水果",
            "奶制品（牛奶/酸奶 400-500ml/天）",
            "豆制品",
        ],
        "一周食谱": [
            {"日": "周一", "上午": "鸡蛋面 + 青菜", "中午": "米饭 + 番茄牛肉 + 炒西蓝花", "下午": "水果 + 酸奶"},
            {"日": "周二", "上午": "小馒头 + 鸡蛋", "中午": "米饭 + 清蒸鱼 + 炒菠菜", "下午": "面包 + 牛奶"},
            {"日": "周三", "上午": "蔬菜粥 + 蛋饼", "中午": "面条 + 猪肉丸 + 胡萝卜", "下午": "水果 + 酸奶"},
            {"日": "周四", "上午": "三明治（鸡蛋+蔬菜）", "中午": "米饭 + 虾仁豆腐 + 炒青菜", "下午": "蒸红薯 + 牛奶"},
            {"日": "周五", "上午": "小面条 + 鸡肉", "中午": "米饭 + 鳕鱼 + 南瓜", "下午": "水果 + 酸奶"},
            {"日": "周六", "上午": "鸡蛋饼 + 豆浆", "中午": "饺子（猪肉蔬菜馅）", "下午": "面包 + 牛奶"},
            {"日": "周日", "上午": "蔬菜粥 + 肉松", "中午": "米饭 + 鸡腿 + 炒时蔬", "下午": "水果 + 酸奶"},
        ],
    },
    (25, 72): {
        "阶段": "幼儿正常饮食",
        "性状": "正常成人食物（少盐少糖少油，避免辛辣刺激）",
        "每日餐次": "3 正餐 + 2 次加餐",
        "食物种类": [
            "主食：米饭、面条、馒头、面包、杂粮粥",
            "蛋白质：肉、鱼、虾、蛋、豆腐",
            "蔬菜：每日 3-5 种，深色蔬菜占一半",
            "水果：每日 2-3 种",
            "奶制品：300-500ml/天",
            "坚果：磨碎或制成酱（< 3 岁避免整颗喂食，防窒息）",
        ],
        "一周食谱": [
            {"日": "周一", "上午": "牛奶 + 鸡蛋 + 全麦面包", "中午": "米饭 + 红烧排骨 + 炒时蔬 + 紫菜蛋汤", "下午": "水果 + 坚果碎"},
            {"日": "周二", "上午": "豆浆 + 蔬菜蛋饼", "中午": "面条 + 番茄虾仁 + 清炒菠菜", "下午": "酸奶 + 小饼干"},
            {"日": "周三", "上午": "牛奶 + 小馒头 + 蛋", "中午": "米饭 + 清蒸鱼 + 蒜蓉西蓝花 + 玉米汤", "下午": "水果 + 奶酪"},
            {"日": "周四", "上午": "杂粮粥 + 鸡蛋", "中午": "米饭 + 宫保鸡丁(少辣) + 炒豆角", "下午": "牛奶 + 蒸红薯"},
            {"日": "周五", "上午": "牛奶 + 三明治", "中午": "饺子(猪肉芹菜) + 紫菜蛋汤", "下午": "水果 + 酸奶"},
            {"日": "周六", "上午": "蔬菜粥 + 煎蛋", "中午": "米饭 + 糖醋里脊 + 炒青菜", "下午": "面包 + 牛奶"},
            {"日": "周日", "上午": "豆浆 + 鸡蛋灌饼", "中午": "米饭 + 红烧牛肉 + 胡萝卜玉米", "下午": "水果 + 坚果碎"},
        ],
    },
}

def get_food_stage(age):
    """根据月龄获取辅食阶段数据"""
    if age < 6:
        return None
    for (low, high), data in FOOD_STAGES.items():
        if low <= age <= high:
            return data
    return FOOD_STAGES[(25, 72)]


# 过敏原替代食物推荐
ALLERGEN_ALTERNATIVES = {
    "牛奶": {
        "风险食物": ["牛奶", "奶粉", "奶酪", "酸奶", "黄油", "奶油"],
        "替代建议": "深度水解/氨基酸配方奶粉；豆奶（≥1岁）；钙强化燕麦奶（≥2岁）",
        "营养补充": "需额外补充钙、维生素D",
    },
    "鸡蛋": {
        "风险食物": ["鸡蛋", "蛋糕", "蛋饼", "蛋羹", "含蛋制品"],
        "替代建议": "肉类、鱼类、豆腐可替代蛋白质来源",
        "营养补充": "铁、B12 可从肉类获取",
    },
    "小麦": {
        "风险食物": ["面条", "面包", "馒头", "饼干", "面粉制品"],
        "替代建议": "米饭、米粉、土豆、红薯、玉米、荞麦面",
        "营养补充": "B族维生素可从杂粮获取",
    },
    "花生": {
        "风险食物": ["花生", "花生酱", "含花生零食"],
        "替代建议": "其他坚果酱（如芝麻酱、杏仁酱），需确认无交叉过敏",
        "营养补充": "蛋白质、健康脂肪可从其他坚果/种子获取",
    },
    "大豆": {
        "风险食物": ["豆腐", "豆浆", "酱油", "豆制品"],
        "替代建议": "肉类、鱼类替代蛋白质；椰子氨基酸替代酱油",
        "营养补充": "蛋白质可从动物性食物获取",
    },
    "鱼": {
        "风险食物": ["各类鱼", "鱼松", "鱼罐头"],
        "替代建议": "肉类（猪、鸡、牛）替代蛋白质和脂肪来源",
        "营养补充": "DHA 可从藻油补充剂获取；Omega-3 可从亚麻籽获取",
    },
    "虾蟹": {
        "风险食物": ["虾", "蟹", "龙虾", "甲壳类海鲜"],
        "替代建议": "鱼类、肉类替代",
        "营养补充": "锌可从牛肉、牡蛎获取",
    },
}

# 关键营养素参考
NUTRITION_GUIDE = [
    {
        "营养素": "铁",
        "重要性": "预防缺铁性贫血，支持大脑发育。6月龄后储备铁耗尽，需从辅食补充。",
        "推荐食物": "高铁米粉、红肉（牛肉、猪肉）、动物肝脏、菠菜、木耳",
        "每日推荐量": "0-6月 0.27mg；7-12月 11mg；1-3岁 7mg",
        "注意事项": "搭配维生素C（如番茄、橙子）可促进铁吸收",
    },
    {
        "营养素": "钙",
        "重要性": "骨骼和牙齿发育的关键矿物质。",
        "推荐食物": "母乳/配方奶、酸奶、奶酪、豆腐、芝麻酱、小油菜",
        "每日推荐量": "0-6月 200mg；7-12月 260mg；1-3岁 700mg",
        "注意事项": "奶制品是最佳钙来源；维生素D有助于钙吸收",
    },
    {
        "营养素": "维生素D",
        "重要性": "促进钙吸收，预防佝偻病。",
        "推荐食物": "富含脂肪的鱼（三文鱼）、蛋黄、强化食品；主要靠日晒和补充剂",
        "每日推荐量": "0-12月 400IU；1-3岁 600IU",
        "注意事项": "建议从出生起每日补充维生素D 400IU，直至能从饮食中获取充足量",
    },
    {
        "营养素": "DHA",
        "重要性": "促进大脑和视网膜发育。",
        "推荐食物": "母乳、DHA强化配方奶、三文鱼、鳕鱼、藻油",
        "每日推荐量": "0-3岁建议 100mg/天",
        "注意事项": "如鱼类摄入不足，可考虑藻油DHA补充剂",
    },
    {
        "营养素": "锌",
        "重要性": "免疫功能和生长发育的重要微量元素。",
        "推荐食物": "红肉、牡蛎、南瓜子、全谷物、豆类",
        "每日推荐量": "0-6月 2mg；7-12月 3mg；1-3岁 3mg",
        "注意事项": "动物性食物中的锌吸收率高于植物性食物",
    },
    {
        "营养素": "维生素A",
        "重要性": "视力发育和免疫功能。",
        "推荐食物": "动物肝脏、胡萝卜、南瓜、红薯、菠菜、芒果",
        "每日推荐量": "0-6月 400μg；7-12月 500μg；1-3岁 300μg",
        "注意事项": "β-胡萝卜素（植物来源）在体内可转化为维生素A，且不会过量",
    },
]


# ============================================================
# Excel 样式定义
# ============================================================

HEADER_FONT = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
HEADER_FILL = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
TITLE_FONT = Font(name="微软雅黑", size=14, bold=True, color="2F5496")
NORMAL_FONT = Font(name="微软雅黑", size=10)
NOTE_FONT = Font(name="微软雅黑", size=9, italic=True, color="666666")
WARNING_FONT = Font(name="微软雅黑", size=10, bold=True, color="FF0000")
THIN_BORDER = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)
CENTER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT_ALIGN = Alignment(horizontal="left", vertical="center", wrap_text=True)


def style_header_row(ws, row, col_count):
    """为表头行设置样式"""
    for col in range(1, col_count + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER_ALIGN
        cell.border = THIN_BORDER


def style_data_cell(ws, row, col, align="center"):
    """为数据单元格设置样式"""
    cell = ws.cell(row=row, column=col)
    cell.font = NORMAL_FONT
    cell.alignment = CENTER_ALIGN if align == "center" else LEFT_ALIGN
    cell.border = THIN_BORDER
    return cell


def auto_column_width(ws):
    """自动调整列宽"""
    for col in ws.columns:
        max_length = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                # 中文字符宽度约为英文的 1.8 倍
                cell_len = sum(1.8 if ord(c) > 127 else 1 for c in str(cell.value))
                max_length = max(max_length, cell_len)
        ws.column_dimensions[col_letter].width = min(max_length + 4, 50)


# ============================================================
# Sheet 生成函数
# ============================================================

def create_milk_sheet(wb, age, method):
    """创建奶量计划 sheet"""
    ws = wb.active
    ws.title = "奶量计划"

    # 标题
    ws.merge_cells("A1:E1")
    title_cell = ws["A1"]
    title_cell.value = f"🍼 宝宝奶量计划（{age} 月龄 · {method}喂养）"
    title_cell.font = TITLE_FONT
    title_cell.alignment = CENTER_ALIGN
    ws.row_dimensions[1].height = 35

    # 生成日期
    ws.merge_cells("A2:E2")
    ws["A2"].value = f"生成日期：{datetime.now().strftime('%Y-%m-%d')}"
    ws["A2"].font = NOTE_FONT
    ws["A2"].alignment = CENTER_ALIGN

    # 表头
    headers = ["项目", "建议数值", "备注说明", "母乳特别说明", "奶粉特别说明"]
    for col, header in enumerate(headers, 1):
        ws.cell(row=4, column=col, value=header)
    style_header_row(ws, 4, len(headers))

    # 获取奶量数据
    plan = get_milk_plan(age)

    if age <= 12:
        times, amount, interval, note = plan
    else:
        times, amount, note = plan
        interval = "—"

    # 数据行
    data_rows = [
        ("每日喂奶次数", f"{times} 次/天", note,
         "按需喂养，次数为参考" if method in ["母乳", "混合"] else "—",
         f"建议固定喂奶时间间隔" if method in ["奶粉", "混合"] else "—"),
        ("每次奶量", f"{amount} ml",
         "实际奶量因个体差异可能 ±20%",
         "亲喂无法精确计量，以宝宝吃饱为准" if method in ["母乳", "混合"] else "—",
         f"按照奶粉包装比例冲调" if method in ["奶粉", "混合"] else "—"),
        ("喂奶间隔", f"{interval} 小时" if interval != "—" else "—",
         "夜间间隔可适当延长",
         "母乳消化快，间隔可能更短" if method in ["母乳", "混合"] else "—",
         "奶粉消化较慢，注意间隔" if method in ["奶粉", "混合"] else "—"),
        ("每日总奶量", f"约 {times * amount} ml",
         "以宝宝体重增长和精神状态为准",
         "亲喂总量仅供参考" if method in ["母乳", "混合"] else "—",
         "" if method in ["奶粉", "混合"] else "—"),
    ]

    for i, row_data in enumerate(data_rows, 5):
        for j, val in enumerate(row_data, 1):
            cell = style_data_cell(ws, i, j, "left" if j > 1 else "center")
            cell.value = val

    # 喂养方式说明
    row = len(data_rows) + 6
    ws.merge_cells(f"A{row}:E{row}")
    ws.cell(row=row, column=1).value = "💡 喂养方式说明"
    ws.cell(row=row, column=1).font = Font(name="微软雅黑", size=11, bold=True)

    tips = {
        "母乳": [
            "建议纯母乳喂养至 6 月龄，继续母乳至 2 岁或以上",
            "按需喂养，宝宝表现出饥饿信号时喂奶",
            "母乳妈妈注意营养均衡，多饮水",
        ],
        "奶粉": [
            "选择适合月龄的配方奶粉（1 段 0-6月，2 段 6-12月，3 段 12月+）",
            "严格按照包装说明冲调，不要私自调浓或调稀",
            "冲好的奶粉室温下 2 小时内喝完，冷藏不超过 24 小时",
        ],
        "混合": [
            "优先亲喂母乳，不足部分用配方奶补充",
            "可选择补授法（先母乳后奶粉）或代授法（交替喂）",
            "注意观察宝宝接受度，部分宝宝可能有乳头混淆",
        ],
    }

    for i, tip in enumerate(tips.get(method, []), row + 1):
        ws.merge_cells(f"A{i}:E{i}")
        ws.cell(row=i, column=1).value = f"  • {tip}"
        ws.cell(row=i, column=1).font = NORMAL_FONT

    auto_column_width(ws)


def create_food_sheet(wb, age, allergens):
    """创建辅食食谱 sheet（仅 ≥6 月龄）"""
    if age < 6:
        return

    ws = wb.create_sheet("辅食食谱")
    food = get_food_stage(age)

    # 标题
    ws.merge_cells("A1:D1")
    ws["A1"].value = f"🥣 辅食食谱（{age} 月龄 · {food['阶段']}）"
    ws["A1"].font = TITLE_FONT
    ws["A1"].alignment = CENTER_ALIGN
    ws.row_dimensions[1].height = 35

    # 阶段信息
    info_rows = [
        ("辅食阶段", food["阶段"]),
        ("食物性状", food["性状"]),
        ("每日餐次", food["每日餐次"]),
    ]

    for i, (label, val) in enumerate(info_rows, 3):
        ws.cell(row=i, column=1).value = label
        ws.cell(row=i, column=1).font = Font(name="微软雅黑", size=10, bold=True)
        ws.merge_cells(f"B{i}:D{i}")
        ws.cell(row=i, column=2).value = val
        ws.cell(row=i, column=2).font = NORMAL_FONT

    # 推荐食物种类
    row = len(info_rows) + 4
    ws.merge_cells(f"A{row}:D{row}")
    ws.cell(row=row, column=1).value = "📋 推荐食物种类"
    ws.cell(row=row, column=1).font = Font(name="微软雅黑", size=11, bold=True)

    for i, food_item in enumerate(food["食物种类"], row + 1):
        ws.merge_cells(f"A{i}:D{i}")
        text = f"  • {food_item}"
        # 过敏原标注
        if allergens:
            for allergen in allergens:
                alt = ALLERGEN_ALTERNATIVES.get(allergen)
                if alt:
                    for risk_food in alt["风险食物"]:
                        if risk_food in food_item:
                            text += f" ⚠️ 含过敏原【{allergen}】"
                            break
        ws.cell(row=i, column=1).value = text
        ws.cell(row=i, column=1).font = NORMAL_FONT
    row = row + len(food["食物种类"]) + 1

    # 一周食谱表
    row += 1
    ws.merge_cells(f"A{row}:D{row}")
    ws.cell(row=row, column=1).value = "📅 一周参考食谱"
    ws.cell(row=row, column=1).font = Font(name="微软雅黑", size=11, bold=True)

    row += 1
    # 判断食谱有几列
    sample = food["一周食谱"][0]
    meal_keys = [k for k in sample.keys() if k != "日"]
    food_headers = ["日期"] + meal_keys
    for col, header in enumerate(food_headers, 1):
        ws.cell(row=row, column=col, value=header)
    style_header_row(ws, row, len(food_headers))

    for i, recipe in enumerate(food["一周食谱"], row + 1):
        ws.cell(row=i, column=1).value = recipe["日"]
        style_data_cell(ws, i, 1)
        for j, key in enumerate(meal_keys, 2):
            text = recipe.get(key, "")
            # 过敏原标注
            if allergens:
                for allergen in allergens:
                    alt = ALLERGEN_ALTERNATIVES.get(allergen)
                    if alt:
                        for risk_food in alt["风险食物"]:
                            if risk_food in text:
                                text += f" ⚠️【{allergen}】"
                                break
            cell = style_data_cell(ws, i, j, "left")
            cell.value = text

    # 过敏原特别提醒
    if allergens:
        row = row + len(food["一周食谱"]) + 2
        ws.merge_cells(f"A{row}:D{row}")
        ws.cell(row=row, column=1).value = "⚠️ 过敏原特别提醒"
        ws.cell(row=row, column=1).font = Font(name="微软雅黑", size=11, bold=True, color="FF0000")

        for allergen in allergens:
            alt = ALLERGEN_ALTERNATIVES.get(allergen)
            if alt:
                row += 1
                ws.merge_cells(f"A{row}:D{row}")
                ws.cell(row=row, column=1).value = f"【{allergen}过敏】"
                ws.cell(row=row, column=1).font = WARNING_FONT

                row += 1
                ws.merge_cells(f"A{row}:D{row}")
                ws.cell(row=row, column=1).value = f"  避免食物：{', '.join(alt['风险食物'])}"
                ws.cell(row=row, column=1).font = NORMAL_FONT

                row += 1
                ws.merge_cells(f"A{row}:D{row}")
                ws.cell(row=row, column=1).value = f"  替代建议：{alt['替代建议']}"
                ws.cell(row=row, column=1).font = NORMAL_FONT

                row += 1
                ws.merge_cells(f"A{row}:D{row}")
                ws.cell(row=row, column=1).value = f"  营养补充：{alt['营养补充']}"
                ws.cell(row=row, column=1).font = NORMAL_FONT

    auto_column_width(ws)


def create_nutrition_sheet(wb, age):
    """创建营养建议 sheet"""
    ws = wb.create_sheet("营养建议")

    # 标题
    ws.merge_cells("A1:E1")
    ws["A1"].value = f"💊 关键营养素指南（{age} 月龄）"
    ws["A1"].font = TITLE_FONT
    ws["A1"].alignment = CENTER_ALIGN
    ws.row_dimensions[1].height = 35

    # 表头
    headers = ["营养素", "重要性", "推荐食物", "每日推荐量", "注意事项"]
    for col, header in enumerate(headers, 1):
        ws.cell(row=3, column=col, value=header)
    style_header_row(ws, 3, len(headers))

    # 数据
    for i, nutrient in enumerate(NUTRITION_GUIDE, 4):
        for j, key in enumerate(headers, 1):
            cell = style_data_cell(ws, i, j, "left" if j > 1 else "center")
            cell.value = nutrient[key]

    # 特别提醒
    row = len(NUTRITION_GUIDE) + 5
    ws.merge_cells(f"A{row}:E{row}")
    ws.cell(row=row, column=1).value = "💡 温馨提示"
    ws.cell(row=row, column=1).font = Font(name="微软雅黑", size=11, bold=True)

    tips = [
        "食物多样化是保证营养均衡的最佳策略，不要过度依赖单一食物",
        "维生素D 建议从出生起每日补充 400IU，直至能从饮食获取充足量",
        "< 1 岁不加盐，1-3 岁每日盐摄入 < 2g，尽量保持食物原味",
        "< 1 岁不喝蜂蜜（有肉毒杆菌风险），< 1 岁不喝牛奶（作为主要饮品）",
        "坚果类食物 < 3 岁必须磨碎或制成酱，整颗喂食有窒息风险",
    ]

    for i, tip in enumerate(tips, row + 1):
        ws.merge_cells(f"A{i}:E{i}")
        ws.cell(row=i, column=1).value = f"  • {tip}"
        ws.cell(row=i, column=1).font = NORMAL_FONT

    auto_column_width(ws)


# ============================================================
# 主程序
# ============================================================

def main():
    parser = argparse.ArgumentParser(
        description="🍼 喂养计划生成器 - 超级奶爸 AI 育儿助手",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument("--age", type=int, required=True, help="宝宝月龄（0-72）")
    parser.add_argument("--method", type=str, required=True, choices=["母乳", "奶粉", "混合"],
                        help="喂养方式：母乳/奶粉/混合")
    parser.add_argument("--allergens", type=str, default="",
                        help="过敏原，逗号分隔（如：牛奶,鸡蛋）")
    parser.add_argument("--output", type=str, default=".",
                        help="输出目录（默认当前目录）")

    args = parser.parse_args()

    # 参数校验
    if args.age < 0 or args.age > 72:
        print("错误：月龄范围为 0-72")
        sys.exit(1)

    # 解析过敏原
    allergens = [a.strip() for a in args.allergens.split(",") if a.strip()] if args.allergens else []

    # 验证过敏原
    valid_allergens = set(ALLERGEN_ALTERNATIVES.keys())
    for allergen in allergens:
        if allergen not in valid_allergens:
            print(f"警告：未识别的过敏原 '{allergen}'，已支持的过敏原：{', '.join(valid_allergens)}")

    # 确保输出目录存在
    os.makedirs(args.output, exist_ok=True)

    # 创建工作簿
    wb = Workbook()

    print(f"📋 正在生成喂养计划...")
    print(f"   月龄: {args.age} 个月")
    print(f"   喂养方式: {args.method}")
    if allergens:
        print(f"   过敏原: {', '.join(allergens)}")

    # 生成各 sheet
    create_milk_sheet(wb, args.age, args.method)
    create_food_sheet(wb, args.age, allergens)
    create_nutrition_sheet(wb, args.age)

    # 保存文件
    filename = f"喂养计划_{args.age}个月.xlsx"
    filepath = os.path.join(args.output, filename)
    wb.save(filepath)

    print(f"\n✅ 喂养计划已生成：{filepath}")
    if args.age >= 6:
        print("   包含：奶量计划 | 辅食食谱 | 营养建议")
    else:
        print("   包含：奶量计划 | 营养建议")
        print("   💡 宝宝满 6 月龄后可重新生成，将包含辅食食谱")


if __name__ == "__main__":
    main()
