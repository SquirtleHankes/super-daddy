#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
育儿资讯报告生成器 - 超级奶爸 AI 育儿助手
通过网络搜索获取最新育儿资讯，整合为美观的 HTML 报告。

依赖安装：pip install requests beautifulsoup4

用法：
    python news_report_generator.py --topic <主题> [--age-range <年龄段>] [--output <输出路径>]

示例：
    python news_report_generator.py --topic 营养
    python news_report_generator.py --topic 健康 --age-range 0-1岁 --output ./output
"""

import argparse
import json
import os
import re
import sys
import urllib.parse
from datetime import datetime

try:
    import requests
except ImportError:
    print("错误：缺少 requests 库，请执行 pip install requests 安装")
    sys.exit(1)

try:
    from bs4 import BeautifulSoup
except ImportError:
    print("错误：缺少 beautifulsoup4 库，请执行 pip install beautifulsoup4 安装")
    sys.exit(1)


# ============================================================
# 主题关键词配置
# ============================================================

TOPIC_KEYWORDS = {
    "营养": [
        "婴幼儿营养 辅食",
        "宝宝饮食搭配 科学喂养",
        "儿童营养均衡 食谱推荐",
        "婴幼儿辅食添加 最新指南",
    ],
    "健康": [
        "婴幼儿健康 常见疾病",
        "宝宝疫苗接种 注意事项",
        "儿童体检 发育评估",
        "婴幼儿护理 科学育儿",
    ],
    "教育": [
        "早教 亲子互动 游戏",
        "婴幼儿智力开发 早期教育",
        "绘本推荐 亲子阅读",
        "儿童感统训练 认知发展",
    ],
    "安全": [
        "婴幼儿安全 居家防护",
        "儿童意外伤害 预防急救",
        "婴儿睡眠安全 科学建议",
        "儿童食品安全 用品安全",
    ],
    "综合": [
        "科学育儿 最新研究",
        "新手父母 育儿经验",
        "育儿热点 亲子关系",
        "婴幼儿成长 育儿指南",
    ],
}

AGE_RANGE_MAP = {
    "0-1岁": "0-12月 婴儿",
    "1-3岁": "1-3岁 幼儿",
    "3-6岁": "3-6岁 学龄前",
}

# 请求头
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
}


# ============================================================
# 资讯获取
# ============================================================

def search_news(keyword, max_retries=3):
    """
    通过搜索引擎获取资讯
    返回：[{"title": str, "summary": str, "url": str, "source": str, "date": str}]
    """
    results = []

    # 使用 Bing 搜索
    search_url = f"https://cn.bing.com/search?q={urllib.parse.quote(keyword)}&count=10"

    for attempt in range(max_retries):
        try:
            resp = requests.get(search_url, headers=HEADERS, timeout=10)
            resp.raise_for_status()

            soup = BeautifulSoup(resp.text, "html.parser")

            # 解析 Bing 搜索结果
            for item in soup.select(".b_algo"):
                title_elem = item.select_one("h2 a")
                desc_elem = item.select_one(".b_caption p")

                if title_elem:
                    title = title_elem.get_text(strip=True)
                    url = title_elem.get("href", "")
                    summary = desc_elem.get_text(strip=True) if desc_elem else ""

                    # 提取来源域名
                    try:
                        source = urllib.parse.urlparse(url).netloc.replace("www.", "")
                    except Exception:
                        source = "未知来源"

                    # 尝试从摘要中提取日期
                    date_str = extract_date(summary)

                    results.append({
                        "title": title,
                        "summary": summary[:200] + "..." if len(summary) > 200 else summary,
                        "url": url,
                        "source": source,
                        "date": date_str or datetime.now().strftime("%Y-%m-%d"),
                    })

            if results:
                break

        except requests.RequestException as e:
            if attempt < max_retries - 1:
                print(f"   ⚠️ 搜索失败，正在重试 ({attempt + 1}/{max_retries})...")
                continue
            else:
                print(f"   ❌ 搜索 '{keyword}' 失败: {e}")

    return results


def extract_date(text):
    """尝试从文本中提取日期"""
    patterns = [
        r"(\d{4}[-/年]\d{1,2}[-/月]\d{1,2})",
        r"(\d{4}[-/年]\d{1,2}[-/月])",
    ]
    for pattern in patterns:
        match = re.search(pattern, text)
        if match:
            date_str = match.group(1)
            # 标准化格式
            date_str = date_str.replace("年", "-").replace("月", "-").replace("日", "").replace("/", "-")
            return date_str
    return None


def fetch_all_news(topic, age_range=None):
    """获取指定主题的所有资讯"""
    keywords = TOPIC_KEYWORDS.get(topic, TOPIC_KEYWORDS["综合"])
    all_results = []
    seen_urls = set()

    for keyword in keywords:
        # 加入年龄段关键词
        if age_range and age_range in AGE_RANGE_MAP:
            keyword = f"{keyword} {AGE_RANGE_MAP[age_range]}"

        print(f"   🔍 搜索: {keyword}")
        results = search_news(keyword)

        for r in results:
            if r["url"] not in seen_urls:
                seen_urls.add(r["url"])
                r["category"] = topic
                all_results.append(r)

    # 按日期排序（最新优先）
    all_results.sort(key=lambda x: x.get("date", ""), reverse=True)

    return all_results


# ============================================================
# HTML 报告生成
# ============================================================

def generate_html_report(news_items, topic, age_range=None):
    """生成美观的 HTML 资讯报告"""

    topic_emoji = {
        "营养": "🥗", "健康": "🏥", "教育": "📚", "安全": "🛡️", "综合": "📰",
    }

    subtitle = f"主题：{topic}"
    if age_range:
        subtitle += f" · 年龄段：{age_range}"
    subtitle += f" · 共 {len(news_items)} 条资讯 · 生成于 {datetime.now().strftime('%Y-%m-%d %H:%M')}"

    # 资讯卡片 HTML
    cards_html = ""
    if news_items:
        for i, item in enumerate(news_items):
            cards_html += f"""
            <div class="news-card" style="animation-delay: {i * 0.05}s">
                <div class="card-header">
                    <span class="card-source">{item['source']}</span>
                    <span class="card-date">{item['date']}</span>
                </div>
                <h3 class="card-title">
                    <a href="{item['url']}" target="_blank" rel="noopener">{item['title']}</a>
                </h3>
                <p class="card-summary">{item['summary']}</p>
                <a href="{item['url']}" target="_blank" rel="noopener" class="card-link">阅读原文 →</a>
            </div>"""
    else:
        cards_html = """
        <div class="empty-state">
            <p>😔 暂未获取到相关资讯</p>
            <p>可能原因：网络连接问题或搜索结果为空</p>
            <p>建议：请检查网络连接后重试</p>
        </div>"""

    html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>育儿资讯报告 - {topic}</title>
    <style>
        * {{ margin: 0; padding: 0; box-sizing: border-box; }}
        body {{
            font-family: 'PingFang SC', 'Microsoft YaHei', sans-serif;
            background: #f0f2f5;
            color: #333;
            line-height: 1.6;
        }}
        .header {{
            background: linear-gradient(135deg, #667eea, #764ba2);
            color: white;
            text-align: center;
            padding: 40px 20px;
        }}
        .header h1 {{
            font-size: 28px;
            margin-bottom: 10px;
        }}
        .header p {{
            font-size: 14px;
            opacity: 0.9;
        }}

        /* 分类标签导航 */
        .tags-nav {{
            display: flex;
            justify-content: center;
            gap: 12px;
            padding: 20px;
            flex-wrap: wrap;
            background: white;
            box-shadow: 0 2px 8px rgba(0,0,0,0.06);
            position: sticky;
            top: 0;
            z-index: 50;
        }}
        .tag-btn {{
            padding: 8px 20px;
            border-radius: 20px;
            border: 2px solid #667eea;
            background: white;
            color: #667eea;
            font-size: 14px;
            cursor: pointer;
            transition: all 0.3s;
            text-decoration: none;
        }}
        .tag-btn:hover, .tag-btn.active {{
            background: #667eea;
            color: white;
        }}

        .container {{
            max-width: 900px;
            margin: 0 auto;
            padding: 24px 16px;
        }}

        /* 资讯卡片 */
        .news-card {{
            background: white;
            border-radius: 12px;
            padding: 20px 24px;
            margin-bottom: 16px;
            box-shadow: 0 2px 12px rgba(0,0,0,0.06);
            transition: transform 0.3s, box-shadow 0.3s;
            animation: fadeInUp 0.5s ease-out both;
        }}
        .news-card:hover {{
            transform: translateY(-2px);
            box-shadow: 0 4px 20px rgba(0,0,0,0.12);
        }}
        @keyframes fadeInUp {{
            from {{ opacity: 0; transform: translateY(20px); }}
            to {{ opacity: 1; transform: translateY(0); }}
        }}
        .card-header {{
            display: flex;
            justify-content: space-between;
            align-items: center;
            margin-bottom: 8px;
        }}
        .card-source {{
            font-size: 12px;
            color: #667eea;
            background: #f0f2ff;
            padding: 2px 10px;
            border-radius: 10px;
        }}
        .card-date {{
            font-size: 12px;
            color: #999;
        }}
        .card-title {{
            font-size: 17px;
            margin-bottom: 8px;
        }}
        .card-title a {{
            color: #333;
            text-decoration: none;
        }}
        .card-title a:hover {{
            color: #667eea;
        }}
        .card-summary {{
            font-size: 14px;
            color: #666;
            margin-bottom: 10px;
        }}
        .card-link {{
            font-size: 13px;
            color: #667eea;
            text-decoration: none;
            font-weight: 500;
        }}
        .card-link:hover {{
            text-decoration: underline;
        }}

        .empty-state {{
            text-align: center;
            padding: 60px 20px;
            color: #999;
        }}
        .empty-state p {{
            margin: 8px 0;
        }}

        .footer {{
            text-align: center;
            padding: 30px 20px;
            color: #999;
            font-size: 12px;
        }}

        .stats {{
            display: flex;
            justify-content: center;
            gap: 30px;
            padding: 16px;
        }}
        .stat-item {{
            text-align: center;
        }}
        .stat-number {{
            font-size: 28px;
            font-weight: bold;
            color: white;
        }}
        .stat-label {{
            font-size: 13px;
            opacity: 0.8;
        }}

        @media (max-width: 768px) {{
            .header {{ padding: 30px 16px; }}
            .header h1 {{ font-size: 22px; }}
            .container {{ padding: 16px 12px; }}
            .news-card {{ padding: 16px; }}
            .tags-nav {{ gap: 8px; padding: 12px; }}
            .tag-btn {{ padding: 6px 14px; font-size: 13px; }}
        }}
    </style>
</head>
<body>
    <div class="header">
        <h1>{topic_emoji.get(topic, '📰')} 育儿资讯报告</h1>
        <p>{subtitle}</p>
        <div class="stats">
            <div class="stat-item">
                <div class="stat-number">{len(news_items)}</div>
                <div class="stat-label">资讯总数</div>
            </div>
            <div class="stat-item">
                <div class="stat-number">{len(set(item['source'] for item in news_items))}</div>
                <div class="stat-label">信息来源</div>
            </div>
        </div>
    </div>

    <nav class="tags-nav">
        <a class="tag-btn active" href="#" onclick="filterAll(event)">全部</a>
        <a class="tag-btn" href="#" onclick="filterByTopic(event, '营养')">🥗 营养</a>
        <a class="tag-btn" href="#" onclick="filterByTopic(event, '健康')">🏥 健康</a>
        <a class="tag-btn" href="#" onclick="filterByTopic(event, '教育')">📚 教育</a>
        <a class="tag-btn" href="#" onclick="filterByTopic(event, '安全')">🛡️ 安全</a>
    </nav>

    <div class="container" id="newsContainer">
        {cards_html}
    </div>

    <div class="footer">
        <p>⚠️ 资讯内容来源于网络搜索，仅供参考。请以权威医疗和教育机构的官方信息为准。</p>
        <p>超级奶爸 AI 育儿助手 · {datetime.now().strftime('%Y-%m-%d %H:%M')}</p>
    </div>

    <script>
        // 标签筛选（简单版 - 用于多主题扩展）
        function filterAll(e) {{
            e.preventDefault();
            document.querySelectorAll('.news-card').forEach(c => c.style.display = 'block');
            document.querySelectorAll('.tag-btn').forEach(b => b.classList.remove('active'));
            e.target.classList.add('active');
        }}

        function filterByTopic(e, topic) {{
            e.preventDefault();
            // 当前为单主题报告，标签导航预留给后续多主题扩展
            document.querySelectorAll('.tag-btn').forEach(b => b.classList.remove('active'));
            e.target.classList.add('active');
        }}
    </script>
</body>
</html>"""

    return html


# ============================================================
# 主程序
# ============================================================

def main():
    parser = argparse.ArgumentParser(
        description="📰 育儿资讯报告生成器 - 超级奶爸 AI 育儿助手",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument("--topic", type=str, required=True,
                        choices=["营养", "健康", "教育", "安全", "综合"],
                        help="主题分类：营养/健康/教育/安全/综合")
    parser.add_argument("--age-range", type=str, default=None,
                        choices=["0-1岁", "1-3岁", "3-6岁"],
                        help="目标年龄段（可选）")
    parser.add_argument("--output", type=str, default=".",
                        help="输出目录（默认当前目录）")

    args = parser.parse_args()

    print(f"📰 正在生成育儿资讯报告...")
    print(f"   主题: {args.topic}")
    if args.age_range:
        print(f"   年龄段: {args.age_range}")

    # 获取资讯
    print("\n🌐 正在搜索资讯...")
    try:
        news_items = fetch_all_news(args.topic, args.age_range)
    except Exception as e:
        print(f"\n❌ 资讯获取失败: {e}")
        print("   请检查网络连接后重试。")
        # 即使失败也生成空报告
        news_items = []

    print(f"\n📊 共获取 {len(news_items)} 条资讯")

    # 生成报告
    print("📝 正在生成报告...")
    html = generate_html_report(news_items, args.topic, args.age_range)

    # 保存
    os.makedirs(args.output, exist_ok=True)
    filename = f"育儿资讯报告_{args.topic}.html"
    filepath = os.path.join(args.output, filename)

    with open(filepath, "w", encoding="utf-8") as f:
        f.write(html)

    print(f"\n✅ 资讯报告已生成：{filepath}")
    if news_items:
        print("   请在浏览器中打开查看")
    else:
        print("   ⚠️ 未获取到资讯，报告中显示为空。请检查网络连接后重试。")


if __name__ == "__main__":
    main()
