<!-- 派生文件：由 scripts/sync_from_source.py 从真源 SKILL.md 自动切分，不要直接编辑。
     要改内容请改真源：C:\Users\Tang\Desktop\论文修改\paper-revision
     本文件对应真源第 57–86 行；真源 SKILL.md 最后修改：2026-12-04 17:42:38 -->

# 核心工作流

> 以下是真源 SKILL.md 对应章节的原样切分（第 57–86 行）。

## 核心工作流

1. **定位文件**：在用户指定的文件夹（如论文修改目录下的学生子目录）确认目标 docx。
2. **探查批注与基线**：跑 `inspect_docx.py`，得到全部批注文本、批注锚点计数、样式号映射、参考文献区间与条数、表格清单、字体分布、图片字节。**先完整列出批注清单再动手。**
   - **批注锚点是逐字依据，不是"语义参考"**：跑 `dump_comments.py <带批注原稿> --out comments.json`  
     把每条 `commentRangeStart..commentRangeEnd` 的**原文**、`para_start/para_end`、  
     孤立 `commentReference` 的 `kind` 一次导出（脚注类任务再用 `check_footnotes.py --comments` 复核）。  
     "要按批注补脚注"这类意见，定位串必须取自**批注圈定的那句话**（见陷阱四十五）。
   - 从这一步起就按"批注 id → 落点段落 pid"记账：编辑引擎每改一处就记  
     `sub p85 结果章标题`，收尾导出 `edits_log.json` 给 `check_comment_coverage.py` 做逐条覆盖率自检（见陷阱一百零一）。
   - 顺手扫三类批注不会提的硬伤：整段误抄、跨章数字/结论矛盾、图表重号（见陷阱三十九、三十）。
3. **备份**：复制原文件为备份，防止写坏。
4. **生成 task.json**：用探查结果的 `suggestedConfig` 作为验收基准（记录"改前"事实，改后再对照"改后"期望）。
5. **内容修改**：按批注逐条重写对应段落（摘要、综述、研究现状、小结、结论、致谢等）。新内容写入脚本，脚本运行时操作 XML，统一调用 `docxlib.py`。
6. **格式处理**：两级标题去加粗、分节页码、settings.xml 加 updateFields、删除批注文件与标记。
7. **参考文献替换**：全部替换为近5年真实文献，逐条核验真实性（见 references/reference-verification.md），正文插入上标引用，编号与文后列表一一对应。  
   **拿条目最快的方法**：找一篇同主题的新近期刊论文，抓它 `*.cbpt.cnki.net` 门户页里的参考文献表——  
   一次得到一批带页码的规范条目。拿不到页码时**留缺并明确告知用户**，绝不编造。
8. **插图/字体**：替换图（zip 方式替换 word/media 下的图片字节）、设置字体（rFonts eastAsia）。
9. **验证**：`verify_revision.py --config task.json` 逐项验收，退出码必须为 0；  
   `check_footnotes.py` 核对脚注落点与 id 连续性；有目录/图表则跑 `check_toc.py`、`check_captions.py`、`check_figures.py`（图文引用顺序）；**转 PDF 目视复核**关键页（脚注落在被引用的那一页）。  
   有目录/页码域的稿子，最后过一遍 Word 刷新域（见"脚本执行顺序"里的 Word COM 段），**Word 另存后重测全部计数基线**（陷阱九十九），并逐页核对页脚页码是不是完整两位数（陷阱九十八）。  
   交付前跑 `check_comment_coverage.py`：每条批注都要有编辑动作或书面结论（陷阱一百零一）。  
   修改链路可复现（脚本从备份重新生成）。
10. **交付**：通过 present 交付修改后的 docx，附修改对照说明与参考文献清单。
11. **记录与归纳（不可跳过）**：把本次任务写成语料，再重算派生文档——  
    `record_task.py <论文> --opinions <意见目录> --student X --major Y --verify-exit 0`，  
    **然后** `evolve.py`。最后跑 `scripts/check_skill_updated.py` 自检并看到退出码 0。  
    不执行这一步，技能就永远停在原地；详见「维护与进化」。
