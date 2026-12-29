<!-- 派生文件：由 scripts/sync_from_source.py 从真源 SKILL.md 自动切分，不要直接编辑。
     要改内容请改真源：C:\Users\Tang\Desktop\论文修改\paper-revision
     本文件对应真源第 127–158 行；真源 SKILL.md 最后修改：2026-12-04 17:42:38 -->

# 解释器解析

> 以下是真源 SKILL.md 对应章节的原样切分（第 127–158 行）。

## 解释器解析（本环境 python 不在 PATH 上）

本机 `python.exe` 只有 WindowsApps 的 Store 别名；带 lxml 的解释器藏在独立运行时里：

| 位置                                                                                         | 版本    | lxml                    |
| ------------------------------------------------------------------------------------------ | ----- | ----------------------- |
| `%USERPROFILE%\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe`       | cp312 | 自带（首选）                  |
| `%USERPROFILE%\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe` | cp312 | 自带（旧路径，2026-10 起多半已不存在） |
| `%USERPROFILE%\.workbuddy\binaries\python\envs\default\Scripts\python.exe`                 | cp313 | 自带                      |
| `%APPDATA%\uv\python\cpython-3.12.13-.../python.exe`                                       | cp312 | 需 PYTHONPATH            |

`scripts/run.ps1` 按候选列表逐个探测，校验的是 **`from lxml import etree`**（不是 `import lxml`），选定后执行目标脚本；可用环境变量 `DSH_PAPER_PYTHON` 强制指定。**优先用 `run.ps1` 而不是裸 `python`。**

> **探测必须打到 C 扩展**（2026-10-26 实测）：`import lxml` 在 ABI 不匹配时照样成功，只是加载了纯 Python 外壳；随后 `from lxml import etree` 才报  
> `ImportError: cannot import name 'etree' from 'lxml'`。当时候选链把 uv 的 cp314 与 workbuddy 的 cp313 `site-packages` 拼在一起，弱探测放行，整条流水线在第 0 步就崩。规则：**任何解释器探测都 import `etree` 并读一次 `LXML_VERSION`；PYTHONPATH 只能挂同小版本（cp313↔cp313）的 site-packages。**

两个已知限制（都踩过）：

1. **`.ps1` 文件必须保持纯 ASCII**。Windows PowerShell 5.1 对**无 BOM** 的 `.ps1` 按系统 ANSI 代码页（中文 Windows 是 GBK）解码，文件里的中文注释会让 GBK 把后续的引号当成双字节字符吞掉，报  
   `The string is missing the terminator` / `MissingEndCurlyBrace`。  
   所以 `run.ps1` 内注释与提示全用英文，中文说明一律放在本文件里。若你必须写中文，请存成 **UTF-8 with BOM**。
2. **沙箱可能禁止执行 `.ps1`**。本环境默认策略下 `& script.ps1`、`. script.ps1`、`powershell -File` 都可能报  
   `AuthorizationManager check failed` 或 `Access is denied`；这是策略/沙箱限制，不是脚本语法错误。  
   此时用绝对路径直接调用解释器：

```powershell
$py = Join-Path $env:USERPROFILE '.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe'
& $py -X utf8 paper-revision\scripts\verify_revision.py "论文.docx" --config task.json
```

**参数化有效性已交叉验证**：对工作区 12 个学生目录下全部 24 个 docx 跑 `inspect_docx.py`，24 通过 / 0 失败（覆盖无批注、32 条批注、无参考文献标题、标题无 pStyle、1–7 个 sectPr、0–53 张图、0–23 张表等差异）。
