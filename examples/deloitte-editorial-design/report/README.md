# 澄川城市单车早高峰调度复盘

早上八点，河岸站只剩四辆单车，地铁口却停了二十六辆。调度车有八个车位，第一趟该什么时候出发，又该把车送到哪里？

[文稿与数据](report.json) · [无字封面](bicycles.png) · [连续内页](../../../skills/deloitte-editorial-design/references/plates/print-sequence.png)

所有站点、日期和记录均为模拟材料。不同班次用于说明不同问题。封面为 AI 生成的概念图。数值与文字仅用于演示版式和复核方法。

| PDF 页序 | 内容 | 在 JSON 中查找 |
|---|---|---|
| [03](../../../skills/deloitte-editorial-design/references/plates/print-03.png) | 从两站的可借车数看出行方向 | `pages[0].chart` |
| [05](../../../skills/deloitte-editorial-design/references/plates/print-05.png) | 早班回送的四个时点 | `pages[2].process` |
| [06](../../../skills/deloitte-editorial-design/references/plates/print-06.png) | 每站分配几辆车 | `pages[3].table` |
| [07](../../../skills/deloitte-editorial-design/references/plates/print-07.png) | 分解回送量与单价对总支出的影响 | `pages[4].bridge` |
| [08](../../../skills/deloitte-editorial-design/references/plates/print-08.png) | 比较两周逐日空站时长，正文核对投入 | `pages[5].main_chart` |
| [09](../../../skills/deloitte-editorial-design/references/plates/print-09.png) | 检查调出站有没有新增缺口 | `pages[6].comparison` |

照[仓库首页](../../../README.md#复现一份报告)生成。示例在冬青黑体简体中文环境下共 11 页，含封面、目录、8 页正文和资料页。目录的标题与页码共 18 个链接，指向 9 个位置。共有 3 张折线图，每张都有自己的工作簿。第 8 页的折线名称随排版定位，改数或更名后需重建。费用瀑布图与正负变化条由可编辑的 Word 单元格排成，改数后从 JSON 重建。

修改示例时，把 JSON 和封面一起复制到新目录。改动数据后还要核对正文、图题、短表、数轴范围与资料页。字段详见 [Word 接口](../../../skills/deloitte-editorial-design/references/report-api.md)。

## 单独生成一页

在仓库根目录按原 PDF 页序选择正文页，编号可填 3 至 10。下面取第 8 页的折线分析，换成 4 或 6 可查看正文续页和分配表。每次选择新的输出文件名及目录。

```sh
skill=skills/deloitte-editorial-design
python "$skill/scripts/report.py" examples/deloitte-editorial-design/report/report.json build/page-8.docx --page 8
python "$skill/scripts/export_pdf.py" build/page-8.docx build/page-8-print --pages 1
```

页题和所引文献的原编号会保留，页脚从 1 开始。长文或较多引用可能需要重排。只设置 `front: false` 仍会附整份文献页。

## 换一个题材

[市民服务中心等候时间](service.json)是独立的两页模拟例稿。用同一个生成命令，将输入换成 `service.json` 并指定新文件名。第一页用[成对横条](../../../skills/deloitte-editorial-design/references/plates/print-pairs.png)比较常规窗口的工作日和周末，第二页用[趋势折线](../../../skills/deloitte-editorial-design/references/plates/print-trend.png)追踪试点窗口的月均时长。两条线在 6 月相交于同一数值，末端名称分别标在上下两行。两套数据来自不同窗口。导出此例时用 `--pages 2`，不检查目录。
