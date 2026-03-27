# 抖音热点宝 - 影视类热门视频数据获取工具

自动从抖音热点宝获取影视类热门视频排行榜数据，支持电影、电视剧、短剧等多个垂类，自动生成包含视频标题、热度值、播放量、点赞量等数据的 Excel 报告。

## 功能特点

- 支持多个垂类链接批量获取
- 自动处理抖音 OAuth 登录
- 通过 React Fiber 提取结构化数据
- 自动生成格式化的 Excel 报告
- 支持自定义 URL

## 安装依赖

```bash
pip install playwright openpyxl
playwright install chromium
```

## 使用方法

### 使用默认链接

```bash
python yingshi-video-hot.py
```

### 使用自定义链接

```bash
python yingshi-video-hot.py "https://douhot.douyin.com/square/hotspot?..."
```

### 使用多个链接

```bash
python yingshi-video-hot.py "url1" "url2" "url3"
```

## 支持的垂类

### 电影/电视剧/短剧
```
https://douhot.douyin.com/square/hotspot?active_tab=hotspot_video&date_window=168&first_tag=604&second_tag=60405x60407&sub_type=1001
```

### 电视剧/综艺/短剧
```
https://douhot.douyin.com/square/hotspot?active_tab=hotspot_video&date_window=168&first_tag=605&second_tag=60508&sub_type=1001
```

## URL 参数说明

- `date_window`: 时间窗口
  - `1` - 近1小时
  - `24` - 近1天
  - `72` - 近3天
  - `168` - 近7天

- `sub_type`: 榜单类型
  - `1001` - 视频总榜
  - `1002` - 低粉爆款
  - `1003` - 高完播率
  - `1004` - 高涨粉率
  - `1005` - 高点赞率

## 输出字段

| 字段 | 说明 | 单位 |
|------|------|------|
| 排名 | 视频排名 | - |
| 视频标题 | 视频标题 | 原样 |
| 账号 | 发布者昵称 | 原样 |
| 热度值 | 视频热度 | 万 |
| 新增播放量 | 新增播放次数 | 万 |
| 新增点赞量 | 新增点赞数 | 万 |
| 点赞率 | 点赞率 | % |
| 视频源链接 | 抖音视频链接 | 完整URL |

## 输出文件

- **JSON 文件**: `douyin_hot_data_YYYYMMDD_HHMMSS.json`
- **Excel 文件**: `影视抖音热榜_YYYYMMDD_HHMMSS.xlsx`

文件默认保存在 `~/Documents/抖音热点宝数据/` 目录下。

## 注意事项

1. **登录要求**: 首次运行需要抖音 APP 扫码授权
2. **垂类选择**: 登录后页面会保留上次选择的垂类
3. **数据量**: 每次获取约 24-50 条数据
4. **稳定性**: 如页面加载失败，可适当增加等待时间

## 技术原理

该工具使用 Playwright 模拟浏览器行为，通过以下步骤获取数据：

1. 启动 Chromium 浏览器并访问目标 URL
2. 处理抖音 OAuth 登录流程（扫码授权）
3. 等待页面数据加载完成
4. 通过 React Fiber 提取表格数据
5. 生成格式化的 Excel 报告

## 许可证

MIT License
