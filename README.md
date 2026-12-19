# 每日开奖网页（纯静态版）

无需后端服务器：页面是纯静态 `index.html` + `data.json`，由定时任务每天抓取官方数据、累积历史并重新导出 `data.json`。浏览器打开页面读取同源 JSON 渲染，前区红色圆圈白字、后区蓝色圆圈白字。

## 页面结构（从上到下）

1. 主标题「开奖公告」（无底色、微软雅黑、文字颜色与前区红球一致，响应式字号不溢出屏幕）
2. 时间 + 星期 + 日期选择器（仅可选择有数据的日期，无数据日期自动回退）
3. 中国体育彩票 / 中国福利彩票分组标题（官方品牌 LOGO 宽度取卡片宽度的 75%、上限 220px，高度按比例自适应，宽屏不过度拉伸、窄屏不溢出）
4. 彩种卡片（强制单列，每行一张，不随屏宽变两列）：彩种名前为官方彩种 LOGO、名称后为开奖频次，期号显示为「第 X 期」，均置于号码上方；前后区号码之间用两个空格分隔（去掉原竖线 `|`）；号码区宽度按快乐8 一行 10 个球设定，手机端严格 10+10、电脑端球径固定 33px；点击卡片查看开奖详情弹窗
5. 开奖详情弹窗：标题彩种名后以括号标注开奖频次；快乐8 中奖情况按「选十~选一」拆为 10 个选项卡，一次只显示一组，避免长表格撑高页面

## 官方 LOGO 与主标题

- 10 个彩种 LOGO 取自福彩官网（www.cwl.gov.cn）、体彩官网（www.lottery.gov.cn）、浙江体彩网官网图标，统一处理为 96×96 透明底 PNG，存于 `logos/`。
- 福彩 / 体彩品牌 LOGO 取自资料库「图片素材」里的 `logo-tc.png` / `logo-fc.png`（源自各自官网），宽度设为卡片宽度的 75%、上限 220px，高度按比例自适应，存于 `logos/`。
- 主标题「开奖公告」无底色，采用微软雅黑（`Microsoft YaHei`），文字颜色与前区红球 `var(--red)` 一致，字号用 `clamp()` 响应式，不直接贴图片、不溢出窄屏。
- `build.py` 每次构建把 `logos/` 下图片编码为 data URI 写入 `logos-embed.js`，页面同步加载，离线（`file://`）也能显示真实 LOGO，不依赖外部网络。

## 目录结构

```
lottery_static/
├── index.html           # 纯静态页面（JS 读取 data.json 渲染）
├── data.json            # 页面数据源（由 build.py 生成，含全部历史）
├── data-embed.js        # 同一份数据的内嵌版（file:// 直接打开 index.html 时兜底加载）
├── logos-embed.js       # 官方 LOGO 的 base64 内嵌版（build.py 生成，离线可用）
├── logos/               # 官方彩种 LOGO + 福彩/体彩品牌 LOGO 素材（PNG）
├── build.py             # 每日更新入口：抓取 -> 入库 SQLite -> 导出 data.json / logos-embed.js
├── db.py                # SQLite 数据层（按彩种+期号去重、保留历史）
├── data/lottery.db      # 历史开奖数据库
├── vendor/              # 官方接口抓取模块
└── .github/workflows/daily.yml
```

## 打开方式

- 通过 HTTP 托管访问时，页面用 fetch 读取同源 `data.json`，LOGO 由 `logos-embed.js` 提供。
- 直接双击 `index.html`（`file://`）时，浏览器禁止读取本地 JSON，页面会自动加载 `data-embed.js`（`build.py` 每次同步生成的同一份数据）兜底；LOGO 通过 `<script>` 同步加载 `logos-embed.js`，离线也能显示真实官方图标，均不需要服务器。
