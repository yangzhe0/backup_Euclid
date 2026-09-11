# 手动下载与后续扩展

## Q1：IRSA

- 概览与数据量：<https://irsa.ipac.caltech.edu/data/Euclid/docs/overview_q1.html>
- 目录根：<https://irsa.ipac.caltech.edu/ibe/data/euclid/q1/>
- 图形检索：<https://irsa.ipac.caltech.edu/applications/Euclid/>

Q1 全量约 35 TB，不建议整库复制。先在 `../00_索引/q1_remote_root_inventory.json`
和 `q1_catalog_inventory.json` 中筛选产品，再用浏览器、`curl -C -`、Astroquery 或
项目根目录的 `download_q1_samples.py` 下载。脚本中的 `FIXED` 可追加确切相对路径，
`MAX_TOTAL` 和 `MAX_CATALOG_FILE` 可按磁盘空间调整。

## Q2：ESA SFTP / Datalabs

- SFTP 主机：`ftp-bdt.cosmos.esa.int`
- 用户：`anonymous`
- 密码：空
- 根目录：`/pub/EUC_Q2/egbs-v1`
- ESA 页面：<https://www.cosmos.esa.int/web/euclid/q2-data>

可在 WinSCP、FileZilla 或命令行 SFTP 中手动连接。完整远端文件和字节数已保存为
`../00_索引/q2_full_remote_inventory.json`。项目脚本 `download_q2_samples.py`
默认只下载 `EuclidExtractor` 和 `PSFEx_model`；若确实需要更多数据，可在脚本的
`DOWNLOAD_TREES` 中追加远端顶层目录后重跑。

ESA Datalabs 注册代码为 `EUCLIDQ2`，平台内数据路径为
`/data/euclid_q2/egbs-v1`。适合直接在云端筛选和计算，避免把数 TB 文件全部搬到本机。

## 后续数据发布

发布节奏应以 <https://euclid.caltech.edu/page/data-release-timeline> 为准。新增发布后：

1. 先更新时间线和数据说明网页；
2. 保存远端目录清单和产品文档；
3. 根据具体科学问题选择样本，而不是默认整库下载；
4. 把来源、许可、下载时间、字节数与 SHA-256 写入 `00_索引`。

## 展项素材许可

ESA 多媒体页面会标明对应素材的许可，常见为 ESA Standard Licence 或
CC BY-SA 3.0 IGO。正式公开展示前，应逐个依据本地清单中的来源页复核署名格式、
改编标注和第三方权利；科研资料“可下载”不等于可以无署名公开传播。

