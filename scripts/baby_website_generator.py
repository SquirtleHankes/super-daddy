#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
宝宝成长主页生成器 - 超级奶爸 AI 育儿助手
为宝宝生成精美的个人成长静态网站。

依赖安装：pip install jinja2 Pillow

用法：
    python baby_website_generator.py --name <名字> --birthday <出生日期> [选项]

示例：
    python baby_website_generator.py --name 小明 --birthday 2025-06-15
    python baby_website_generator.py --name 小红 --birthday 2025-03-01 --gender 女 --photos ./photos --milestones milestones.json
"""

import argparse
import base64
import json
import os
import sys
from datetime import datetime, date
from pathlib import Path

try:
    from jinja2 import Template
except ImportError:
    print("错误：缺少 jinja2 库，请执行 pip install jinja2 安装")
    sys.exit(1)

# Pillow 可选（用于读取 EXIF 日期）
try:
    from PIL import Image
    from PIL.ExifTags import TAGS
    HAS_PIL = True
except ImportError:
    HAS_PIL = False


# ============================================================
# 照片处理
# ============================================================

IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".gif", ".webp", ".bmp"}


def get_photo_date(filepath):
    """
    尝试从 EXIF 获取拍摄日期，否则使用文件修改时间
    """
    if HAS_PIL:
        try:
            img = Image.open(filepath)
            exif_data = img._getexif()
            if exif_data:
                for tag_id, value in exif_data.items():
                    tag_name = TAGS.get(tag_id, tag_id)
                    if tag_name == "DateTimeOriginal":
                        return datetime.strptime(value, "%Y:%m:%d %H:%M:%S")
        except Exception:
            pass

    # 回退到文件修改时间
    mtime = os.path.getmtime(filepath)
    return datetime.fromtimestamp(mtime)


def image_to_base64(filepath):
    """将图片转为 base64 data URI"""
    ext = Path(filepath).suffix.lower()
    mime_map = {
        ".jpg": "image/jpeg", ".jpeg": "image/jpeg",
        ".png": "image/png", ".gif": "image/gif",
        ".webp": "image/webp", ".bmp": "image/bmp",
    }
    mime = mime_map.get(ext, "image/jpeg")

    with open(filepath, "rb") as f:
        data = base64.b64encode(f.read()).decode("utf-8")

    return f"data:{mime};base64,{data}"


def scan_photos(photos_dir):
    """
    扫描照片目录，按月份分组
    返回：[{"label": "2025年6月", "photos": [{"src": "data:...", "alt": "filename"}]}]
    """
    if not photos_dir or not os.path.isdir(photos_dir):
        return []

    photos = []
    for fname in os.listdir(photos_dir):
        fpath = os.path.join(photos_dir, fname)
        if os.path.isfile(fpath) and Path(fname).suffix.lower() in IMAGE_EXTENSIONS:
            photo_date = get_photo_date(fpath)
            photos.append({
                "path": fpath,
                "filename": fname,
                "date": photo_date,
            })

    if not photos:
        return []

    # 按日期排序
    photos.sort(key=lambda x: x["date"])

    # 按月份分组
    groups = {}
    for photo in photos:
        key = photo["date"].strftime("%Y年%m月")
        if key not in groups:
            groups[key] = []
        groups[key].append(photo)

    result = []
    for label, group_photos in groups.items():
        photo_items = []
        for p in group_photos:
            print(f"   📷 处理照片: {p['filename']}")
            photo_items.append({
                "src": image_to_base64(p["path"]),
                "alt": p["filename"],
            })
        result.append({"label": label, "photos": photo_items})

    return result


# ============================================================
# 里程碑处理
# ============================================================

def load_milestones(milestones_path):
    """加载里程碑 JSON 文件"""
    if not milestones_path or not os.path.isfile(milestones_path):
        return []

    try:
        with open(milestones_path, "r", encoding="utf-8") as f:
            data = json.load(f)

        milestones = []
        for item in data:
            milestones.append({
                "date": item.get("date", ""),
                "title": item.get("title", ""),
                "description": item.get("description", ""),
            })

        # 按日期排序
        milestones.sort(key=lambda x: x["date"])
        return milestones

    except (json.JSONDecodeError, KeyError) as e:
        print(f"警告：里程碑文件解析失败 - {e}")
        return []


# ============================================================
# 模板渲染
# ============================================================

def render_website(template_html, context):
    """使用 Jinja2 渲染模板"""
    template = Template(template_html)
    return template.render(**context)


def calculate_age_text(birthday):
    """计算当前年龄的文字描述"""
    today = date.today()
    years = today.year - birthday.year
    months = today.month - birthday.month
    days = today.day - birthday.day

    if days < 0:
        months -= 1
        # 获取上个月的天数
        import calendar
        prev_month = today.month - 1 if today.month > 1 else 12
        prev_year = today.year if today.month > 1 else today.year - 1
        days += calendar.monthrange(prev_year, prev_month)[1]

    if months < 0:
        years -= 1
        months += 12

    parts = []
    if years > 0:
        parts.append(f"{years}岁")
    if months > 0:
        parts.append(f"{months}个月")
    parts.append(f"{days}天")

    return "".join(parts)


# ============================================================
# 主程序
# ============================================================

def main():
    parser = argparse.ArgumentParser(
        description="🌐 宝宝成长主页生成器 - 超级奶爸 AI 育儿助手",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument("--name", type=str, required=True, help="宝宝名字")
    parser.add_argument("--birthday", type=str, required=True,
                        help="出生日期 YYYY-MM-DD")
    parser.add_argument("--gender", type=str, choices=["男", "女"], default=None,
                        help="性别（影响主题色）")
    parser.add_argument("--photos", type=str, default=None,
                        help="照片目录路径")
    parser.add_argument("--milestones", type=str, default=None,
                        help="里程碑 JSON 文件路径")
    parser.add_argument("--output", type=str, default=".",
                        help="输出目录（默认当前目录）")

    args = parser.parse_args()

    # 解析出生日期
    try:
        birthday = datetime.strptime(args.birthday, "%Y-%m-%d").date()
    except ValueError:
        print("错误：出生日期格式应为 YYYY-MM-DD")
        sys.exit(1)

    print(f"🌐 正在生成 {args.name} 的成长主页...")

    # 加载模板
    template_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "assets", "website_template.html")
    if not os.path.isfile(template_path):
        print(f"错误：找不到模板文件 '{template_path}'")
        sys.exit(1)

    with open(template_path, "r", encoding="utf-8") as f:
        template_html = f.read()

    # 处理照片
    print("📷 扫描照片...")
    photo_groups = scan_photos(args.photos)
    print(f"   找到 {sum(len(g['photos']) for g in photo_groups)} 张照片")

    # 第一张照片作为头像
    avatar_src = None
    if photo_groups and photo_groups[0]["photos"]:
        avatar_src = photo_groups[0]["photos"][0]["src"]

    # 加载里程碑
    print("📅 加载里程碑数据...")
    milestones = load_milestones(args.milestones)
    print(f"   加载 {len(milestones)} 个里程碑")

    # 性别相关
    theme_class = ""
    gender_text = ""
    if args.gender == "女":
        theme_class = "theme-girl"
        gender_text = "👧 女孩"
    elif args.gender == "男":
        theme_class = ""
        gender_text = "👦 男孩"

    # 构建模板上下文
    context = {
        "baby_name": args.name,
        "birthday": birthday.strftime("%Y年%m月%d日"),
        "birthday_iso": birthday.isoformat(),
        "gender_text": gender_text,
        "theme_class": theme_class,
        "avatar_src": avatar_src,
        "birth_weight": None,
        "birth_height": None,
        "milestones": milestones,
        "photo_groups": photo_groups,
        "daily_records": [],  # 可后续扩展
        "growth_data": False,  # 可与 growth_tracker 联动
        "growth_data_json": "{}",
        "generated_date": datetime.now().strftime("%Y-%m-%d %H:%M"),
    }

    # 渲染模板
    print("🎨 渲染网页...")
    html = render_website(template_html, context)

    # 保存
    os.makedirs(args.output, exist_ok=True)
    filename = f"{args.name}的成长主页.html"
    filepath = os.path.join(args.output, filename)

    with open(filepath, "w", encoding="utf-8") as f:
        f.write(html)

    print(f"\n✅ 成长主页已生成：{filepath}")
    print("   请在浏览器中打开查看")
    print(f"   当前年龄：{calculate_age_text(birthday)}")


if __name__ == "__main__":
    main()
