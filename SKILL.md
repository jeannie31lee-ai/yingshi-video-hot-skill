---
name: yingshi-video-hot
description: 从抖音热点宝获取影视类热门视频排行榜数据，支持多个垂类链接，自动生成Excel报告。当用户说"影视抖音热榜"、"获取影视抖音数据"时执行任务。
---

# 影视热门视频数据获取

自动从抖音热点宝获取影视类热门视频排行榜数据，支持电影、电视剧、短剧等多个垂类，自动生成包含视频标题、热度值、播放量、点赞量等数据的Excel报告。

## 触发条件

- 用户提到"影视抖音热榜"
- 用户提到"获取影视抖音数据"
- 用户提供了抖音热点宝的具体URL

## 支持的垂类链接

### 电影/电视剧/短剧综合
```
https://douhot.douyin.com/square/hotspot?active_tab=hotspot_video&date_window=168&first_tag=604&second_tag=60405x60407&sub_type=1001
```

### 电视剧/综艺/短剧
```
https://douhot.douyin.com/square/hotspot?active_tab=hotspot_video&date_window=168&first_tag=605&second_tag=60508&sub_type=1001
```

### 其他影视相关垂类
- `first_tag=604` - 电影/电视剧/短剧
- `first_tag=605` - 电视剧/综艺/短剧
- `first_tag=638` - 电影/电视剧

URL 参数说明：
- `date_window=168`：近7天（小时），可改为 `1`(近1小时)/`24`(近1天)/`72`(近3天)
- `sub_type=1001`：视频总榜，可改为 `1002`(低粉爆款)/`1003`(高完播率)/`1004`(高涨粉率)/`1005`(高点赞率)

## 执行步骤

### Step 1: 使用 Playwright 打开页面并登录

使用 Python + Playwright 自动化脚本执行以下操作：

```python
# 启动浏览器（非无头模式，方便扫码登录）
browser = await p.chromium.launch(headless=False)
page = await browser.new_page()

# 访问目标URL
url = "https://douhot.douyin.com/square/hotspot?active_tab=hotspot_video&date_window=168&first_tag=604&second_tag=60405x60407&sub_type=1001"
await page.goto(url, wait_until='domcontentloaded')
```

页面会跳转到 `open.douyin.com` OAuth 授权页，显示二维码。
提示用户：打开抖音APP → 扫一扫 → 确认授权「生活服务热点中心」。
等待用户扫码完成登录。

### Step 2: 等待页面数据加载

```python
# 等待页面加载
await asyncio.sleep(10)

# 等待表格元素出现
try:
    await page.wait_for_selector('table, tr[class*="table"]', timeout=30000)
except:
    pass

# 滚动页面加载更多数据
for i in range(3):
    await page.evaluate('window.scrollBy(0, 500)')
    await asyncio.sleep(2)
```

### Step 3: 通过 React Fiber 提取结构化数据

页面使用 Arco Design 表格组件，数据存储在 React Fiber 的 `props.record` 中。

```python
data = await page.evaluate('''() => {
    const result = [];
    const rows = document.querySelectorAll('tr[class*="table-row"], tr[data-row-key]');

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
```

### Step 4: 生成 Excel 报告

使用 openpyxl 生成格式化的 Excel 文件：

```python
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

wb = Workbook()
ws = wb.active
ws.title = "影视抖音热榜"

# 设置表头
headers = ['排名', '视频标题', '账号', '热度值', '新增播放量', '新增点赞量', '点赞率', '视频源链接']
ws.append(headers)

# 添加数据（数值转换为"万"单位）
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

wb.save('影视抖音热榜.xlsx')
```

## Record 字段映射

| record 字段 | 表格列名 | 单位转换 |
|-------------|---------|---------|
| item_title | 视频标题 | 原样 |
| item_id | 视频源链接 | 拼接为 https://www.douyin.com/video/{id} |
| score | 热度值 | / 10000 → 万，保留1位小数 |
| play_cnt | 新增播放量 | / 10000 → 万，保留1位小数 |
| like_cnt | 新增点赞量 | / 10000 → 万，保留1位小数 |
| like_rate | 点赞率 | × 100 → %，保留1位小数 |
| nick_name | 账号 | 原样 |
| fans_cnt | 粉丝数 | 原样 |
| publish_time | 发布时间 | 原样 |
| duration | 视频时长 | 原样 |

## 输出规范

- 视频源链接必须输出**完整URL**（不使用 markdown 链接语法）
- 数值使用「万」为单位，保留小数点后1位
- 表格按热度值降序排列
- Excel 文件包含表头样式（蓝色背景、白色粗体文字）
- 所有单元格添加边框
- 视频标题列自动换行

## 依赖安装

```bash
pip install playwright openpyxl
playwright install chromium
```

## 注意事项

1. **登录要求**：抖音热点宝需要登录才能访问数据，首次运行需要用户扫码授权
2. **垂类选择**：登录后页面会保留上次选择的垂类，如需切换垂类需手动在页面上操作
3. **数据量**：每次获取约 24-50 条数据，取决于页面实际加载数量
4. **稳定性**：如页面加载失败，可适当增加等待时间或重试
