# 示例：将合成观测按旧稿重排

```bash
python selftest.py demo --wide
python run.py --scan demo --out index
python benchmark.py demo
```

示例输入片段：`{"title":"同一支探头", "claim":"按先后采样", "points":[], "source":"记录 L2", "notes":"对比时保持仪器一致。", "refs":[{"file":"source.txt","index":2,"quote":"同一支探头"}]}`。完整计划由第一条命令生成。示意输出：`{"case_id":"demo","main_result":{"pptx":"talk.pptx","slides":5,"pdf":"talk.pdf"}}`（节选）。第三条命令模拟改错数据、漏备注等情形，比较仅开档计页与逐页核对的结果。
