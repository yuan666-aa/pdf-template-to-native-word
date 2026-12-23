# PDF 模板原样转 Word

面向 Codex 的可复用 Skill，用于将 PDF 实验报告册、带固定方框的表单等原版模板重建为可编辑的 Word 文档，并将指定教材或实验指导书中的图文填入对应位置。

**也支持多份 PDF 合并为一份可汇报的 Word 报告。** 可以把实验指导书、研究资料、项目成果、图表等多份 PDF，按指定报告章节和顺序提取、整合，并形成版式统一、图文清晰、可继续编辑的 Word 文档。

## 支持的工作

- 保留原模板的封面、标题、字体、页面尺寸、满页方框及评分栏。
- 使用 Word 原生段落、表格和分节页边框，避免编辑正文时模板背景淡化。
- 将复杂公式、原有校徽和电路图等保留为高清源图，普通正文可继续编辑。
- 自动识别图形和公式的候选区域，去除多余白边，限制插入宽高，并在安全留白处拆分过大的截图。
- 检查分页、方框、文字和图片位置，以及后续填写数据和粘贴图片的效果。

## 版本

- [v1.0.0](https://github.com/yuan666-aa/pdf-template-to-native-word/tree/v1.0.0) — 原始稳定版。
- [v1.1.0](https://github.com/yuan666-aa/pdf-template-to-native-word/tree/v1.1.0) — 图片自动裁剪、宽高限制、安全拆分、分页和超框验证改进版。

## 安装

在本仓库页面点击 **Code → Download ZIP**，解压后将包含 SKILL.md 的整个目录重命名为 pdf-template-to-native-word，复制到 Codex 用户技能目录（默认 ~/.codex/skills/）。

Windows 默认路径为 %USERPROFILE%\.codex\skills\pdf-template-to-native-word。

也可以使用 Git 下载：

    git clone https://github.com/yuan666-aa/pdf-template-to-native-word.git

将下载得到的 pdf-template-to-native-word 目录放入 Codex 技能目录。

在 Codex 中开启会话并输入：

    使用 $pdf-template-to-native-word，将实验指导书对应内容插入我的原实验报告模板，保留原模板格式。

## 配套 Python 工具

如果独立运行脚本，准备 Python 并安装所需依赖：

    pip install pdfplumber pypdfium2 python-docx Pillow

读取指定页面的 PDF 版式数据，可用于对照原件和 DOCX 的打印预览：

    python scripts/inspect_pdf.py "模板.pdf" --pages 1-5 --output layout.json --render-dir preview

从测量后的 PDF 正文区域提取独立公式和图片（示例尺寸，单位 pt；请根据实际源文件和报告模板重新测量）：

    python scripts/extract_pdf_regions.py "指导书.pdf" --pages 6-8 --body 45 65 555 775 --max-width 415 --max-height 660 --output-dir crops

裁剪后检查 manifest.json 中的 ready / review、图片源坐标、推荐插入尺寸及文字覆盖。过大的不可分割图、疑似剪切或夹带多段正文的图片会被标记待复核。最终从 Word 导出的临时 PDF 可以通过 inspect_pdf.py 的 --image-bounds 参数检测超出正文范围的图片。

对于多份 PDF，分别提取每份文件中的选定内容，按指定目录合并到同一份 Word 汇报模板。

scripts/native_word_layout.py 提供原生页边框、表格和等比图片插入辅助函数。详细使用请阅读 [版式重建参考](references/native-layout.md) 及 [内容提取与验收](references/content-and-verification.md)。

开发者可运行回归测试，验证白边裁剪、安全分割、比例缩放和超框检测：

    python -m unittest discover -s tests -v

## 文件结构

    SKILL.md
    agents/openai.yaml
    references/native-layout.md
    references/content-and-verification.md
    scripts/inspect_pdf.py
    scripts/extract_pdf_regions.py
    scripts/native_word_layout.py
    tests/test_image_regions.py

这是通用技能和示例代码。使用时请提供你有权处理的 PDF、Word 模板及指导材料；实际版式参数以原件测量为准。


