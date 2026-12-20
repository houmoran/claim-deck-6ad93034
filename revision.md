# 原位文本修订

仅用于不换母版的定点修改。先用 python-pptx 列出目标页 shape_id 与各段 run.text。准备 edits.json 数组，例如：

`[{"page":5,"id":2,"old":"一次观察的边界","new":"单日观测的边界","source":"观测记录 L5","reason":"说明观测时长"}]`

`python revise.py original.pptx edits.json fresh-directory`。页码从 1 开始，id 用原稿实值。旧值须唯一匹配普通形状中的完整文本 run；过期、歧义或空操作停止，换新目录重试。仅适用未签名、无宏文件，不改图表、字段、备注或跨 run 文本。revision.json 记录前后哈希、变更部件和定位，回滚直接复用匹配 original 哈希的原稿。重新导出后逐页比较未改页、字形、换行、备注与正文；导出失败使用平台渲染器。

此工具不会代写契约。按 case.json 在输出目录另建 result.json，逐页从原文复核保留内容与新文字，填上 case_id、main_result、sources、evidence、change_log、rendering、uncertainty、status 和其余规定字段，用 run.validate 核对类型。未完成检查须标 partial。
