# Euclid 科研项目

最终交付只有三项：

| 目录 | 交付内容 |
|---|---|
| `data/` | 已收集并分类的数据源、论文、网页、媒体、Q1/Q2 样例及索引 |
| `报告/` | `Euclid巡天研究报告.tex`、PDF 和编译配图 |
| `展览Demo/` | 与报告中展览方案一一对应的演示原型 |

`support/` 仅保存复现脚本、研究底稿、前期记录和运行日志，不属于最终交付。

## 快速入口

- 数据源说明：`data/README.md`
- 研究报告：`报告/Euclid巡天研究报告.pdf`
- 展览原型：`展览Demo/`

## 复现

```powershell
python support/scripts/verify_euclid_data.py
python support/scripts/analyze_euclid_samples.py
python support/scripts/make_euclid_quicklooks.py
```
