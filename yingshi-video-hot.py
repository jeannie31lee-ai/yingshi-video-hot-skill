#!/usr/bin/env python3
"""
抖音热点宝 - 影视类热门视频数据获取工具
支持多个垂类链接，自动生成Excel报告

使用方法:
    python yingshi-video-hot.py [url1] [url2] ...

示例:
    python yingshi-video-hot.py
    python yingshi-video-hot.py "https://douhot.douyin.com/..."
"""

import asyncio
import json
import sys
from datetime import datetime
from pathlib import Path
from playwright.async_api import async_playwright
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


# 默认的影视类热点宝URL
DEFAULT_URLS = [
    {
        "name": "电影/电视剧/短剧",
        "url": "https://douhot.douyin.com/square/hotspot?active_tab=hotspot_video&date_window=168&first_tag=604&second_tag=60405x60407&sub_type=1001"
    },
    {
        "name": "电视剧/综艺/短剧",
        "url": "https://douhot.douyin.com/square/hotspot?active_tab=hotspot_video&date_window=168&first_tag=605&second_tag=60508&sub_type=1001"
    }
]


async def fetch_douyin_data(page, url, name):
    """从单个URL获取数据"""
    print(f"\n{'='*80}")
    print(f"正在获取: {name}")
    print(f"{'='*80}")

    response = await page.goto(url, wait_until='domcontentloaded')
    print(f"页面状态: {response.status if response else 'Unknown'}")

    await asyncio.sleep(5)

    current_url = page.url

    # 检查是否需要登录
    if 'open.douyin.com' in current_url or 'oauth' in current_url:
        print(f"\n{'='*80}")
        print("需要登录！")
        print(f"{'='*80}")
        print("\n请使用抖音 APP 扫描页面上的二维码完成授权。")
        print("\n等待登录完成...")

        try:
            await page.wait_for_url(
                lambda url: 'douhot.douyin.com' in url and 'hotspot' in url,
                timeout=120000
            )
            print("\n登录成功！")
        except Exception as e:
            print(f"\n登录超时，请手动完成登录后按回车键继续...")
            input()

    # 等待页面加载
    print("\n等待页面数据加载...")
    await asyncio.sleep(10)

    # 滚动页面加载更多数据
    print("滚动页面加载数据...")
    for i in range(3):
        await page.evaluate('window.scrollBy(0, 500)')
        await asyncio.sleep(2)

    # 提取数据
    print("\n正在提取数据...")

    data = await page.evaluate('''() => {
        const result = [];
        const rows = document.querySelectorAll('tr[class*="table-row"], tr[data-row-key]');
        console.log(`Found ${rows.length} rows`);

        rows.forEach((row, index) => {
            const reactKey = Object.keys(row).find(k => k.startsWith('__reactFiber'));
            if (!reactKey) return;

            let fiber = row[reactKey];
            let depth = 0;

            while (fiber && depth < 25) {
                const props = fiber.memoizedProps || fiber.pendingProps;
                if (props && props.record && props.record.item_id) {
                    const r = props.record;
                    result.push({
                        rank: index + 1,
                        item_id: r.item_id,
                        title: r.item_title || '',
                        score: r.score || 0,
                        play_cnt: r.play_cnt || 0,
                        like_cnt: r.like_cnt || 0,
                        like_rate: r.like_rate || 0,
                        nick_name: r.nick_name || '',
                        fans_cnt: r.fans_cnt || 0,
                        publish_time: r.publish_time || '',
                        duration: r.item_duration || ''
                    });
                    break;
                }
                fiber = fiber.return;
                depth++;
            }
        });

        return result;
    }''')

    print(f"成功提取 {len(data)} 条数据")
    return data


def generate_excel(all_data, output_path):
    """生成Excel报告"""
    wb = Workbook()

    # 定义样式
    header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    header_font = Font(bold=True, color='FFFFFF')
    title_font = Font(size=14, bold=True)
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    for idx, (name, data) in enumerate(all_data.items()):
        if idx == 0:
            ws = wb.active
            ws.title = name[:31]  # Excel工作表名称最多31个字符
        else:
            ws = wb.create_sheet(title=name[:31])

        # 设置标题
        ws['A1'] = f'抖音热点宝 - {name}'
        ws.merge_cells('A1:H1')
        ws['A1'].font = title_font
        ws['A1'].alignment = Alignment(horizontal='center')

        # 设置表头
        headers = ['排名', '视频标题', '账号', '热度值', '新增播放量', '新增点赞量', '点赞率', '视频源链接']
        ws.append(headers)

        # 表头样式
        for col_num, header in enumerate(headers, 1):
            cell = ws.cell(row=2, column=col_num)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center')

        # 添加数据
        for item in data:
            row = [
                item['rank'],
                item['title'],
                item['nick_name'],
                f"{item['score']/10000:.1f}万" if item['score'] else '0',
                f"{item['play_cnt']/10000:.1f}万" if item['play_cnt'] else '0',
                f"{item['like_cnt']/10000:.1f}万" if item['like_cnt'] else '0',
                f"{item['like_rate']*100:.1f}%" if item['like_rate'] else '0%',
                f"https://www.douyin.com/video/{item['item_id']}"
            ]
            ws.append(row)

        # 设置列宽
        ws.column_dimensions['A'].width = 8
        ws.column_dimensions['B'].width = 55
        ws.column_dimensions['C'].width = 18
        ws.column_dimensions['D'].width = 12
        ws.column_dimensions['E'].width = 14
        ws.column_dimensions['F'].width = 14
        ws.column_dimensions['G'].width = 10
        ws.column_dimensions['H'].width = 35

        # 设置边框和对齐
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=8):
            for cell in row:
                cell.border = thin_border
                cell.alignment = Alignment(vertical='center', wrap_text=True)

        # 排名列居中
        for row in range(3, ws.max_row + 1):
            ws.cell(row=row, column=1).alignment = Alignment(horizontal='center', vertical='center')

    wb.save(output_path)
    print(f"\nExcel 文件已保存: {output_path}")


def print_summary(all_data):
    """打印数据摘要"""
    print(f"\n{'='*100}")
    print("数据获取完成！")
    print(f"{'='*100}")

    for name, data in all_data.items():
        print(f"\n{name}: {len(data)} 条数据")
        if data:
            print(f"\nTOP 5:")
            print(f"{'排名':<4} {'视频标题':<50} {'热度值':<10}")
            print("-" * 70)
            for item in data[:5]:
                title = item['title'][:47] + '...' if len(item['title']) > 50 else item['title']
                score = f"{item['score']/10000:.1f}万" if item['score'] else '0'
                print(f"{item['rank']:<4} {title:<50} {score:<10}")


async def main():
    """主函数"""
    # 解析命令行参数
    if len(sys.argv) > 1:
        # 使用用户提供的URL
        urls = []
        for i, url in enumerate(sys.argv[1:], 1):
            urls.append({"name": f"自定义链接{i}", "url": url})
    else:
        # 使用默认URL
        urls = DEFAULT_URLS

    print("="*80)
    print("抖音热点宝 - 影视类热门视频数据获取工具")
    print("="*80)

    # 创建输出目录
    output_dir = Path.home() / "Documents" / "抖音热点宝数据"
    output_dir.mkdir(parents=True, exist_ok=True)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=False,
            args=['--disable-blink-features=AutomationControlled']
        )

        context = await browser.new_context(
            viewport={'width': 1400, 'height': 900},
            user_agent='Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
        )

        page = await context.new_page()

        all_data = {}

        # 获取每个URL的数据
        for item in urls:
            data = await fetch_douyin_data(page, item['url'], item['name'])
            all_data[item['name']] = data

        await browser.close()

    # 保存JSON数据
    json_path = output_dir / f"douyin_hot_data_{timestamp}.json"
    with open(json_path, 'w', encoding='utf-8') as f:
        json.dump(all_data, f, ensure_ascii=False, indent=2)
    print(f"\nJSON 数据已保存: {json_path}")

    # 生成Excel报告
    excel_path = output_dir / f"影视抖音热榜_{timestamp}.xlsx"
    generate_excel(all_data, excel_path)

    # 打印摘要
    print_summary(all_data)

    print(f"\n{'='*100}")
    print("所有文件保存位置:")
    print(f"  - JSON: {json_path}")
    print(f"  - Excel: {excel_path}")
    print(f"{'='*100}")


if __name__ == '__main__':
    asyncio.run(main())
