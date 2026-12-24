# Consulting Skills

为中文咨询报告设计封面、内页和图表。输出可编辑的 Word 和同源 PDF。

**供 Codex 或具备生图能力的模型使用。** 作者测试模型为 **GPT-6.3 Astra Ultra**。制作新封面需要生图工具，已有图片可以直接排版；生成 Word 和 PDF 需要脚本执行能力或等效的文档工具。

**源码公开，个人非商业免费使用。** 本项目采用[个人非商业使用许可](LICENSE)（并非开源协议），允许个人学习、交本人作业和展示本人成品。

[德勤风竖版报告](#deloitte) · [安装技能](#安装技能) · [复现一份报告](#复现一份报告) · [关注与更新](#关注与更新) · [使用范围](#使用范围)

<a id="deloitte"></a>

## 德勤风竖版报告

**`$deloitte-editorial-design`**　[技能入口](skills/deloitte-editorial-design/SKILL.md) · [瑞幸样张](examples/deloitte-editorial-design/luckin/) · [可运行示例](examples/deloitte-editorial-design/report/)

### 先选封面

Skill 会先生成多款封面，排上报告题名，让你并排挑选。默认每轮四款，可以按需要指定数量，也可以换一批。下面是《瑞幸咖啡 2025 财报拆解》入选的三款。

<table>
<tr>
<td width="33%"><a href="examples/deloitte-editorial-design/luckin/cover-cups.jpg"><img width="100%" src="examples/deloitte-editorial-design/luckin/cover-cups.jpg" alt="咖啡杯阵列，俯拍成排咖啡杯，绿色杯套突出一杯咖啡"></a></td>
<td width="33%"><a href="examples/deloitte-editorial-design/luckin/cover-store.jpg"><img width="100%" src="examples/deloitte-editorial-design/luckin/cover-store.jpg" alt="街角门店，街角咖啡门店与街道场景"></a></td>
<td width="33%"><a href="examples/deloitte-editorial-design/luckin/cover-delivery.jpg"><img width="100%" src="examples/deloitte-editorial-design/luckin/cover-delivery.jpg" alt="配送街区，从上方观察街区内的咖啡配送场景"></a></td>
</tr>
<tr><td align="center">咖啡杯阵列</td><td align="center">街角门店</td><td align="center">配送街区</td></tr>
</table>

### 报告内页

同一组利润率数据，想看全年和第四季度哪个降得更多，用成对横条；想看过去三年怎么变，用折线。最后两张内页展示了这两种排法。点击任意图片可放大查看。

<table>
<tr>
<td width="33%"><a href="examples/deloitte-editorial-design/luckin/growth.png"><img width="100%" src="examples/deloitte-editorial-design/luckin/growth.png" alt="收入与利润增长，双栏章首与收入、营业利润、净利润增速对比"></a></td>
<td width="33%"><a href="examples/deloitte-editorial-design/luckin/price-volume.png"><img width="100%" src="examples/deloitte-editorial-design/luckin/price-volume.png" alt="饮品量价拆解，现制饮品销量和单件净收入对收入增长的贡献"></a></td>
<td width="33%"><a href="examples/deloitte-editorial-design/luckin/delivery-margin.png"><img width="100%" src="examples/deloitte-editorial-design/luckin/delivery-margin.png" alt="配送成本与营业利润率，用同一条零线比较费用率变化对营业利润率的影响"></a></td>
</tr>
<tr><td align="center">收入与利润增长</td><td align="center">饮品量价拆解</td><td align="center">配送成本与营业利润率</td></tr>
<tr>
<td width="33%"><a href="examples/deloitte-editorial-design/luckin/net-profit.png"><img width="100%" src="examples/deloitte-editorial-design/luckin/net-profit.png" alt="从税前利润到净利润，用瀑布图说明税前利润与所得税费用的变化如何影响净利润"></a></td>
<td width="33%"><a href="examples/deloitte-editorial-design/luckin/margin-comparison.png"><img width="100%" src="examples/deloitte-editorial-design/luckin/margin-comparison.png" alt="全年与第四季度降幅，新版成对横条，比较两项利润率的同比降幅"></a></td>
<td width="33%"><a href="examples/deloitte-editorial-design/luckin/margin-trend.png"><img width="100%" src="examples/deloitte-editorial-design/luckin/margin-trend.png" alt="三年利润率走势，新版趋势折线，比较门店经营利润率与合并营业利润率"></a></td>
</tr>
<tr><td align="center">从税前利润到净利润</td><td align="center">全年与第四季度降幅</td><td align="center">三年利润率走势</td></tr>
</table>

前四张取自报告正文，后两张为新版校样。封面为 AI 概念图，样稿依据瑞幸咖啡公开财报独立制作，与德勤、瑞幸咖啡均无隶属、授权或背书关系。

## 安装技能

可以下载 ZIP 并解压，或用 Git 克隆本仓库。以下命令适用于 macOS 和 Linux；若已解压，从仓库根目录执行第二段即可。

```sh
git clone https://github.com/shy7890/Consulting-Skills.git
cd Consulting-Skills
```

```sh
name=deloitte-editorial-design
dest="$HOME/.agents/skills/$name"
if [ -e "$dest" ] || [ -L "$dest" ]; then
  echo "已安装，请先核对本地版本。"
else
  mkdir -p "$HOME/.agents/skills" && cp -R "skills/$name" "$dest"
fi
```

也可以手动将 [skills/deloitte-editorial-design/](skills/deloitte-editorial-design/) 整个文件夹复制到个人的 `.agents/skills/`。在 Codex 中输入 `$` 选择技能；若看不到，请重启客户端。其他位置已安装同名技能时，保留一个入口即可。详见 [Codex 技能目录说明](https://developers.openai.com/codex/skills/)。

### 在对话中试用

> 用 $deloitte-editorial-design 把附件排成竖版研究报告。先做四款封面，排上真实题名并排给我选。内页保留原始数据和出处，比较幅度用横条，展示走势用折线，最后给我 Word 和同源 PDF。

技能负责视觉呈现，请提供稿件和数据，或单独交代需要研究的范围。新封面生图需要宿主支持图像生成，已有图片也可以直接使用。

## 复现一份报告

只看样张或阅读排版指引无需安装依赖。要在本地生成文件，建议使用 Python 3.11 或 3.12，并在仓库根目录运行下列命令。下方命令使用[单车调度模拟数据](examples/deloitte-editorial-design/report/)复现 11 页报告。瑞幸案例供查看成稿效果。脚本不会覆盖已有输出。

```sh
python3 -m venv .venv-deloitte
. .venv-deloitte/bin/activate
skill=skills/deloitte-editorial-design
python -m pip install -r "$skill/requirements.txt"
python "$skill/scripts/report.py" examples/deloitte-editorial-design/report/report.json build/mobility.docx
python "$skill/scripts/audit.py" build/mobility.docx --require-books --require-toc --strict
```

用 Word 打开检查，或通过已安装的 LibreOffice 导出。下面的导出命令会自动检查页数、大面积灰底、栏线和常见缺字问题。

```sh
python "$skill/scripts/export_pdf.py" build/mobility.docx build/print --pages 11
```

若只需按原 PDF 页序单独导出某一页（第 3 至 10 页，例如第 4、6、8 页），可在命令后加上 `--page`：

```sh
python "$skill/scripts/report.py" examples/deloitte-editorial-design/report/report.json build/page-8.docx --page 8
python "$skill/scripts/export_pdf.py" build/page-8.docx build/page-8-print --pages 1
```

也可以用同一个脚本生成独立的 2 页跨题示例（[市民服务中心等候时间](examples/deloitte-editorial-design/report/service.json)）：

```sh
python "$skill/scripts/report.py" examples/deloitte-editorial-design/report/service.json build/service.docx
python "$skill/scripts/export_pdf.py" build/service.docx build/service-print --pages 2
```

默认中文字体为冬青黑体简体中文（Hiragino Sans GB）。换机后可在示例 JSON 顶层添加 `"font": "Noto Sans CJK SC"` 或 `"font": "Microsoft YaHei"`，英文字体可用 `latin` 指定。先确认电脑和导出工具都能读取所选字体。文本、表格和图表的标签会随字体重新换行，最终需要逐页校样。

| 要做的事 | 工具与范围 |
| --- | --- |
| [Word 排版](skills/deloitte-editorial-design/references/report-api.md) | python-docx、lxml。原生折线用 XlsxWriter。表格、段落和图注不会随工作簿自动更新 |
| [PDF 校样](skills/deloitte-editorial-design/references/verify.md) | Word 或 LibreOffice 负责导出。pypdf 和 pdfplumber 检查真实文件 |
| [补充图表](skills/deloitte-editorial-design/references/report-api.md#图片与静态图源) | 可选的 SVG 绘图脚本使用 Node.js，无需安装 npm 包 |
| [封面比选](skills/deloitte-editorial-design/references/board-api.md) | Python 标准库生成离线校样板。默认四款，支持按实际图片数量自动排版 |

## 关注与更新

<table>
<tr>
<td width="92" align="center" valign="middle"><a href="https://www.xiaohongshu.com/user/profile/625191c8000000000d0329f9"><img src="assets/xiaohongshu-avatar.png" width="72" height="72" alt="小红书头像：觊觎天空的鱼"></a></td>
<td valign="middle"><strong>小红书：<a href="https://www.xiaohongshu.com/user/profile/625191c8000000000d0329f9">觊觎天空的鱼🐟</a></strong>　小红书号：<code>2881123321</code><br>持续分享咨询风排版 Skill、实测案例与系列更新，欢迎关注交流。</td>
</tr>
</table>

## 使用范围

**源码公开，个人免费使用。** 采用[个人非商业使用许可](LICENSE)。你可以免费下载、学习、交本人作业，或在个人作品集与非商业账号中展示本人制作的成品截图。公司使用、接单、转卖、转发技能包或封装成服务均需另获书面许可。第三方工具及字体沿用各自许可。
