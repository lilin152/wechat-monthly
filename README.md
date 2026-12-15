# WeChat Monthly · 微信公众号月报助手

从微信后台导出文件生成单页 Excel 中间表和年度总表手填提示。适合按月统计推文、原创和期刊论文的编辑部。所有处理在本机完成，年度总表无需提供。

## 开始使用

Windows 用户可从 Releases 下载 WeChatMonthly.exe，双击选择月份文件夹和文章列表，点击生成。已有输出时请先备份并移走旧文件。目录示例

```text
数据/
  2027文章列表.xlsx
  2027.03/
    原始数据/
      tendency_示例.xls
      user_analysis.xls
```

在月份目录内得到 `2027.03.xls` 和 `2027.03_总表填写建议.txt`。也支持不补零的月份和“原始文件”子目录。程序使用三块横向排列的旧版趋势 XLS、UTF-8 HTML 格式的用户增长 XLS，以及活动工作表第一行为表头的文章列表。必需列为推送时间、栏目、标题、是否原创、制作。文章列表自动匹配同年文件，存在多个版本时请手选。

## 安装 Skill 与运行源码

复制整个 [wechat-monthly](skills/wechat-monthly) 文件夹到 ~/.codex/skills/ 下，安装 uv 后即可请求「用 $wechat-monthly 整理指定目录的月报」。技能和桌面软件使用同一个入口。首次安装依赖需要联网。

从仓库根目录运行

```sh
cd skills/wechat-monthly/scripts
uv sync --locked --python 3.13
uv run python main.py --input-dir "/data/2027.03" --article-list "/data/2027文章列表.xlsx"
uv run python -m unittest discover -s ../../../tests
```

不传参数打开图形界面，需要 Tk。Windows 在上述 scripts 目录运行以下命令，在 dist 中获得单文件程序。

```sh
uv run pyinstaller --onefile --windowed --name WeChatMonthly main.py
```

## 怎样理解结果

|总表字段|取值|
|---|---|
|净增、累计|每日净增求和，累计取月末|
|推文、原创|发表篇数求和，逐日比对文章列表，只有明确标记“原创”才计数|
|阅读次数、人数|沿用旧表估算，分别取每日全部渠道阅读人数之和、来源排行全部渠道前十条人数之和。不足十条按实际条数，包含旧文|
|两个篇均值|分别除以本月发文数，零发文时留待核对|
|论文|制作栏有“论文选编：√”，依据标题 YYYY.No.X 区分当年和跨年。跨年备注需核对作者|

阅读指标不能代表真实浏览次数或全月去重人数。文章按日期、栏目、标题、原创、制作与备注组合去重。日期错位时暂缓给出文章分类统计。未提供文章列表时可以单独生成阅读表。输入格式变化时先核对原始表头。

示例和自动测试均使用虚构数据。请勿提交实际后台网页、报表或账户信息。MIT 许可适用于本项目代码，第三方依赖保留各自许可。
