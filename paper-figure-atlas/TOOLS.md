# 工具用法

在隔离工作目录运行，以个人技能目录中的 scripts 为脚本位置。使用 Python 3.11 或更新版本；Word 工具需要 python-docx。命令中的 python 代表已确认的解释器。数据清单用 UTF-8 JSON。辅助工具只读正式库，所有新文件先进入全新的暂存目录。

## 查重与排序

`python plan_library.py inventory.json`

输入包含 groups（论文类别顺序）、existing（已有记录）和 incoming（候选记录）。以下是最小的有新增记录示例：

```json
{
  "groups": ["水深方法"],
  "existing": [],
  "incoming": [{
    "path": "incoming/paper.pdf",
    "work_id": "yang-csmamba",
    "doi": "10.5194/isprs-annals-XI-3-2026-493-2026",
    "title": "Flood Depth Mapping from SAR Imagery Using CS-Mamba with DEM Sensitivity Analysis",
    "group": "水深方法",
    "venue": "ISPRS-Annals",
    "accepted_year": 2026,
    "identity_verified": true
  }]
}
```

已有记录另加 old_number。path 相对于 JSON 所在目录，也可用绝对路径。work_id 跨版本稳定；只有核实题名、作者、原文标识或出版关系后才声明 identity_verified。没有 DOI 用空字符串。对相似题名须人工核实，确属两篇独立论文时可在候选记录的 distinct_from 数组写入已核实的另一篇 work_id；同一作品使用同一 work_id。仅凭文件内容或 DOI 已能命中时，候选可只给 path 或 path 和 doi。没有完整身份资料的未匹配文件会进入待核实。

结果 unchanged 表示直接结束；review 表示先解决身份问题；update 含新增列表、跳过记录及全库 papers，其中含旧号、新号、原路径、修改时间和目标名。只在 update 时将结果保存为工作区 plan.json。编号映射用于文档标题和所有来源引用。检查完整路径长度、权限和同名文件后再正式发布。

## 准备 V1 和 PDF

`python stage_update.py plan.json sources.json stage`

sources.json 例：`{"base":"已有V1.docx","title":"洪水研究图表素材库","additions":{"yang-csmamba":"新增论文小节.docx"}}`。初建时省略 base。每个新增论文小节由 Codex 对照原 PDF 制作，包含一个以 [1]- 开头的完整引用二级标题、三级标签、内嵌图及续图说明。输入沿用目标 V1 样式；用既有 V1 或指定模板制作。stage 是全新目录。程序复制并核验每份 PDF，按排序重组 V1，对旧论文按身份对应的旧号取块，不重新截图。

`stage_update.py` 适用于约定的标准段落结构和文内嵌图。带浮动文本框、正文表格、特殊模板和脚注的项目先检查其结构，保留版面后再执行等价步骤。已有 V1 的出版信息不要用文件名中的年份覆盖。明确换版时单独以新版本重做相关论文小节，核验图号及逐图对应后再走迁移。

## 按用途汇编与核对

给每个 V1 条目分配一个去向，routing.json 的键是有序章节名，值是若干 [最新论文编号, 完整原标签]。例如 `{"总体技术路线":[[1,"【图1 模型输入、特征提取与解码流程】"]]}`。实际运行须完整覆盖 V1；增量更新按原论文身份继承已有章节，转换为新编号。标签沿用原文档的空格和全角符号。

`python atlas_docs.py build stage/V1.docx routing.json docs-stage`

如果有与新编号一致的 V2 工作稿，追加 `--work 工作稿.docx`；工具检查双标签、完整引文和截图后，按实际选区迁移。只有最终索引时使用 V1，勿将索引当工作稿。若已有工作稿编号尚未同步，先按同一映射在暂存副本调整，保持工作稿选区内容。build 返回最终索引 V2.docx 和主题库 V3.docx，文档名在发布时采用项目约定。程序按 V1 遍历顺序组织章内条目。

`python atlas_docs.py audit 正式V1.docx 索引V2.docx 主题V3.docx`

核对 V2 标题层级、每篇的标签顺序、V3 原标签与完整引用、续图说明、每张图片的内容与排列。只对已经精简的 V2 使用 audit。文内章节和分类的科学合理性仍需逐项查看。源 V1 的各项截图说明写在相应标签之后，适用于整篇的预印本说明放在论文引用之后、首个图表标签之前。

