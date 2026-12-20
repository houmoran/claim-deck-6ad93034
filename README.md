# Claim Deck 2.0 | ppt-6ad93034

从 Evidence Folio 扩展而来。新增两条路径：只改既有文字时见 revision.md；生成或迁移原生图时使用下面的证据绑定。每页可写 role，顶层写 audience。页级示例（另需按下文提供 refs）：

```json
{"chart":{"categories":["上午","下午"],"series":{"水温 (°C)":[18,21]}},"bindings":{"水温 (°C)":[[1,"上午 18 °C","°C"],[1,"下午 21 °C","°C"]]}}
```

bindings 按系列名和类别顺序逐点填入 [从 1 开始的本页 ref 编号, 原文短片段, 单位]。短片段须在验证过的引文内，形式为类别、可选分隔符、数字、单位；无量纲用空串。须在系列名或图注显示单位。表头另列、别名、换算、缺测及复杂格式不自动认证，保留 partial 并列出逐格人工复核依据。多系列还需人工核对应属列。不会猜测图像中的数值。

供研究组将有来源的内容计划套入自己的模板。运行环境 Python 3.10+，PyPI：`pip install python-pptx==1.0.2 pypdf==6.21.4 Pillow python-docx`。导出优先 PATH 上的 LibreOffice 7+，可选 Poppler pdftoppm；Windows 可用本机 PowerPoint。先确认模板中英文字体可用（Linux 用 fc-match），同环境复跑。仅处理可信、无宏、未加密文件。脚本不访问网络。

最小示例（全部为虚构教学数据，在包外生成）：`python selftest.py demo`，或用 `python run.py --case demo/case.json --plan demo/plan.json --out demo/replay`。示意输出：talk.pptx、talk.pdf、plan.json、audit.json 和 result.json。无导出器时保留部分结果。以实际输出而非示意为准。

计划使用绝对文件路径。template 必填，start 可选；count、seconds、audience 对应约束；slides 按播放顺序，每页 title、claim、points 字符串数组、notes、source 短引、seconds、refs 数组。ref 用 file、index（PDF 页、文本行、PPT 页、DOCX 段落后接表格行，从 1 起）、quote 逐字短引。origin 为起始页号，change 为原因，reuse=true 仅用于原样复用非标题文本。master/layout 从 0 起。每页至多一项 image（PNG/JPEG 原比例）、table（含列名的矩阵）、chart（categories 与 series 名称到数列的映射）；配 caption。outputs 可放自定义契约字段，@evidence 引用逐页记录，@rendering 引用实际导出；复杂契约需 Agent 再适配。保留源文件与 SHA256，复跑时换新输出目录。

限制：模板只继承母版和版式，不复制样张局部装饰；重排不是原地编辑。无 OCR，不能自动判定因果、图像内容、字体替代是否可接受。自动检测仅提示，无法替代目测。维护时固定依赖，升级后重跑自测并比较逐页语义，勿用 ZIP 时间戳判断一致。
