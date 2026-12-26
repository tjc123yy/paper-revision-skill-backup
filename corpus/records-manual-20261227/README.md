# corpus/records —— 修改任务语料与经验记录

> 2026-12-25 技能库清空时，历史 records 全部丢失；此目录为重建骨架。
> 之后每次改论文/改报告收尾都用 `scripts/record_task.py` 记一条（原名可另跑 `evolve.py` 汇总）。

## 每条 record 的格式（JSON 文件，文件名 `YYYY-MM-DD_<slug>.json`）

```json
{
  "date": "2026-12-27",
  "name": "任务短名（如：王寅鑫 保险管理系统论文）",
  "category": "毕业论文 | 开题报告 | 任务书 | 社会实践 | 实习报告 | 课程报告 | 评审表 | 技能维护 …",
  "tags": ["表格", "TOC", "上标", "WordCOM", "keepNext"],
  "findings": [
    "一句话经验 1（现象 → 原因 → 处理）",
    "一句话经验 2"
  ],
  "artifacts": ["交付文件名（可选）"],
  "notes": "可选补充",
  "recorded_at": "2026-12-27T01:20:00"
}
```

## 用法

```bash
python scripts/record_task.py --name "王寅鑫 保险管理系统论文" --category 毕业论文 \
    --tags "表格,TOC,上标" --findings "表题放到了表格下方" "参考文献编号 [11]→[14] 跳号"
python scripts/evolve.py            # 生成 corpus/stats.json 与 corpus/learned-patterns.md
```
