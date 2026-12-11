# word2md

将 Word 文档（`.docx`）转换为 Markdown：自动完成 MathType 公式转 TeX，并修复转换后的 LaTeX 公式写法。

## 功能

- 使用 Word 自动化（`pywin32`）批量把 MathType OLE 公式转换为 TeX 文本，替代原 VBA 宏；
- 反向模式 `--latex2mathtype`：把文档中的 `\[ ... \]`、`$ ... $` LaTeX 文本公式批量转换为 MathType 公式，直接原地修改源文件；文档已在 Word 中打开时可直接附加转换，无需关闭；
- Markdown 转换时先把输入文档复制为当前目录下的 `tmp_<文件名>` 副本再处理，不修改原始文档；默认保留副本，加 `-d/--delete` 时在结束后删除；
- 基于 [MarkItDown](https://github.com/microsoft/markitdown) 完成 `.docx` → Markdown 转换；
- 公式规范化：
  - `$$$...$` → `$...$`（修复多余 `$`）；
  - `\[ ... \]` 块级公式保留 `\[ ... \]` 写法并独立成块，便于后续用 `--latex2mathtype` 还原；
  - 单行 `$$...$$` → 独立的 `$$ ... $$` 公式块；
  - 行内 `$...$` 去除 `\_`、`\{`、`\}` 等多余转义；
  - 清理 MathType 注释残留，压缩多余空行；
- 安装后提供 `word2md` 命令，也支持 `python -m word2md` 与 Python API 调用。

## 环境要求

- Python >= 3.10（`markitdown` 0.1.0 起要求 Python 3.10+）；
- 注意：PyPI 上的 `markitdown 0.0.1a1` 是不含实现的占位包，请确认安装的是 `>=0.1.0` 版本；
- MathType 公式转换需要 Windows + Microsoft Word + MathType 插件（`pywin32` 会自动安装）；
- 在其他系统或已转换过公式时，可加 `--skip-mathtype` 跳过该步骤。

> !tips 注意：VS Code 的原生 Markdown 预览本身无法识别\\[...\\] 块级公式，可以VS Code 扩展市场搜索并安装 Markdown+Math 插件，安装后，它通常开箱即用，因为默认配置可能已经包含了对方括号的支持。如果公式仍未渲染，只需在 VS Code 设置中搜索 mdmath，找到定界符（Delimiters）相关选项，确保其被设置为 brackets 即可。

## 安装

```powershell
git clone <仓库地址> word2md
cd word2md
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install .
```

开发模式（包含 pytest）：

```powershell
pip install -e ".[dev]"
```

也可以先用 `pip install -r requirements.txt` 安装运行依赖，再执行 `pip install .` 安装命令行工具。

安装完成后验证：

```powershell
word2md --version
```

## 使用

### 转换流程

执行 `word2md 论文.docx` 时会依次：

1. 把输入文件复制到当前目录下的 `tmp_论文.docx`；
2. 在 `tmp_` 副本上用 Word 自动化把 MathType 公式批量转为 TeX（不修改原文件）；
3. 用 MarkItDown 把副本转成 Markdown，并修复 LaTeX 公式；
4. 默认保留 `tmp_论文.docx` 副本；加 `-d/--delete` 时删除（转换失败时同样删除）。

> MathType 步骤失败时会给出警告并继续后续转换。

### 命令

```powershell
word2md 论文.docx                  # 输出 论文_final.md（与原脚本默认一致）
word2md 论文.docx -o out/论文.md   # 指定输出路径（目录不存在会自动创建）
word2md 论文.docx --skip-mathtype  # 跳过 MathType 转换（非 Windows 或已转换过公式）
word2md 论文.docx -d               # 转换结束后删除 tmp_ 副本
word2md 论文.docx -q               # 静默模式
python -m word2md 论文.docx        # 未加入 PATH 时也可用模块方式运行
python word2md.py 论文.docx        # 兼容原脚本的调用方式
```

| 参数 | 说明 |
| --- | --- |
| `input` | 待转换的 Word 文档路径 |
| `-o, --output FILE` | Markdown 输出路径，默认 `<输入文件名>_final.md`；反向模式不支持 |
| `-l, --latex2mathtype` | 反向模式：把 LaTeX 文本公式原地转为 MathType 公式（修改源文件） |
| `--skip-mathtype` | 跳过 MathType 公式转换 |
| `-d, --delete` | 转换结束后删除 `tmp_` 中间文件（默认保留） |
| `-q, --quiet` | 不输出进度信息 |
| `-V, --version` | 显示版本号 |

### LaTeX 转 MathType（反向模式）

文档中的公式还是 `\[ ... \]` 或 `$ ... $` 文本时，可反向批量转换为 MathType 公式：

```powershell
word2md 论文.docx -l                        # 原地修改 论文.docx
```

反向模式直接处理源文件，不生成 `tmp_` 副本或 `_mathtype.docx` 输出，因此不支持 `-o/--output`。由于是原地修改，首次使用前建议自行备份原文件。配合正向转换输出的 `\[ ... \]`，可以在 Markdown 与 Word/MathType 之间往返。

文档正在 Word 中打开时也可以直接执行：程序会通过 Running Object Table 找到已打开的文档并直接附加，不会重新从磁盘打开，因此不受 `~$` 锁文件影响，也不会关闭文档或退出 Word。转换完成后会保存文档（连同你尚未保存的其他编辑），并恢复原来的光标位置；如果文档以只读方式打开，则会给出错误提示。

#### 性能说明

- 相邻且中间没有已有公式、内嵌对象或 OMML 公式的 LaTeX 公式会合并为一次 MathType 调用，避免逐个公式反复调用 `MTCommand_TeXToggle`；
- 单次批量选区控制在约 5000 字符、40 个公式以内，因为 MathType 对超长选区会静默失效，且选区越大转换越慢；
- 如果文档已经在 Word 中打开，直接附加转换最快，可省去启动 Word、打开和退出文档的开销；
- 批量转换只查找 TeX 文本公式，不会把文档中已有的 MathType 公式反向转成 TeX。

### Python API

```python
from word2md import (
    convert_docx,
    convert_latex_to_mathtype,
    convert_mathtype,
    fix_math,
)

convert_latex_to_mathtype("论文.docx")      # 返回 (匹配, 成功, 失败) 数量，原地保存
convert_mathtype("论文.docx")               # 返回 (成功, 失败) 数量，原地保存
convert_docx("tmp_论文.docx", "论文.md")

text = fix_math(r"$a\_b$")  # "$a_b$"
```

## 项目结构

```text
word2md/
├── word2md/
│   ├── __init__.py     # 包入口，导出 convert_docx / convert_latex_to_mathtype / convert_mathtype / fix_math
│   ├── __main__.py     # 支持 python -m word2md
│   ├── cli.py          # 命令行参数解析与入口（复制 tmp_ 副本、调度各步骤、清理副本）
│   ├── mathtype.py     # Word 自动化双向转换（LaTeX 文本 ↔ MathType 公式）
│   ├── converter.py    # MarkItDown 转换流程
│   └── mathfix.py      # LaTeX 公式修复（与原脚本逻辑一致）
├── word2md.py          # 兼容入口，等价于 word2md 命令
├── tests/
│   ├── test_cli.py
│   ├── test_latex.py
│   └── test_mathfix.py
├── pyproject.toml
├── requirements.txt
├── VBA_script.md       # 旧的 VBA 宏方案，保留作备选
└── README.md
```

## 开发与测试

```powershell
pip install -e ".[dev]"
pytest
```
