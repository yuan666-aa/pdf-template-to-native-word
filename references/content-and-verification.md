# 指导书内容提取与排版校验

## 文件清点

不要凭文件名或页数猜测。用原版模板 PDF、指导书 PDF、同学 Word 或用户其他文件分别核实版式和内容。用户要求实验报告四个实验时，依据模板和参考 Word 找到指导书对应的四个实验，不把指导书其余章节、同学姓名学号或自拟实验数据加进去。

脚本 inspect_pdf.py 可以运行如下（使用有 pdfplumber 的 Python；需要渲染时还需 pypdfium2）：

    python scripts/inspect_pdf.py "实验报告模板.pdf" --pages 1-5 --output "layout.json" --render-dir "template-preview"

--pages 使用 1 起算的页号和区间，省略时检查全部页面。输出包含页面尺寸、每个文字行的包围盒与字体、矩形和图像坐标。需要了解某处实际字间距时用 --characters 输出字符级布局。创建临时工作目录存放 JSON、裁剪图和渲染图。

## 指导书混排

使用 pdfplumber 的 page.extract_text_lines(return_chars=True) 获取普通文字与包围盒，检查源文件的阅读顺序。PDF 一行不一定是段落；若前行接近右边且下一行是同段续行，合并为完整原生段落再让 Word 换行。对标题、列表、新段、图注分别处理。

复杂公式和电路图尤其容易被文本提取弄乱。使用 [../scripts/extract_pdf_regions.py](../scripts/extract_pdf_regions.py) 获取坐标及高清小块图像。工具根据 PDF 图形、公式字体、重叠的上下标文字生成候选区域，排除白色遮罩和不可见几何，并根据实际可见像素收紧边缘。普通正文仍应保留为 Word 原生文字。

### 1. 先量出两个范围

用 inspect_pdf.py 检查源 PDF 的正文范围（略宽于图片最外缘，排除页眉、页脚），以及目标 Word 模板的正文内宽、完整续页可供图片使用的高度。目标高度需先扣除必要的图注、段落间距和内边距。下面只是某份 A4 实验报告的实测示例，每个项目均需重新测量。

    python scripts/extract_pdf_regions.py "指导书.pdf" --pages 6-8 --body 45 65 555 775 --max-width 415 --max-height 660 --remaining-height 180 --block-height 220 --output-dir "crop-run-01"

参数均使用 PDF pt 左上角坐标。--pages 是 1 起算的页号，--body 为 x0 y0 x1 y1，--max-width 和 --max-height 是目标图片可用宽高，--remaining-height 可选，为当前页已经扣除图注的剩余空间。--block-height 是优先拆分长图的参考高度；没有安全分割点的独立线路图可保持完整。默认渲染倍率 4（约 288 dpi）、留白 2 pt、最小比例 0.75，可按需求调整。

### 2. 核对裁剪清单

工具输出独立 PNG 和 manifest.json。每个候选包含源页号、裁剪坐标、source_size_pt、覆盖的源 text line ID、status 和原因；ready 候选还有 insert_width_pt、insert_height_pt、scale 及 placement。退出码 2 表示已有待复核项，清单和图片仍可检查；这不代表所有候选都可直接使用。

- 宽度、高度都受目标区域约束，保持比例，不放大原图。比例小于 min-scale、边缘存在可见笔画、夹带多段普通正文或疑似切断源文字时，标记 review，且不给出可直接插入尺寸。
- 超高图块只在渲染图的全宽白色间隙内拆分，并确保间隙不会穿过原 PDF 图形或文字包围盒。无安全分割点时保留完整候选或要求复核，避免截断曲线、线路或公式。
- 按源页和坐标核对图注、公式及图形是否齐全。text_lines 中 covered_by 为空的普通文字继续编入原生 Word 段落；有覆盖关系的文字避免再次复制。复核 ambiguous_coverage_ids、uncovered_formula_ids 和全部 review 项，确保没有丢字或重复。普通图注可单独做成可编辑段落，紧随对应图片。
- 发现自动候选遗漏内容、夹带过多正文或源文件结构复杂时，可依据实测坐标生成一份显式区域 JSON，逐个精确选择图形和必要公式，而不依靠整页截图。示例结构：

      {"regions": [{"page": 6, "bbox": [210, 338, 318, 400]}, {"page": 7, "bbox": [110, 185, 490, 236]}]}

  使用 --regions regions.json 代替 --pages；显式区域可以只选择部分图形，其他未选内容仍需按报告要求处理。使用新的输出目录重新提取并确认各区域完整。可通过 inspect_pdf.py 的 --render-dir 查看原页对照，直到所有需要插入的候选通过检查或得到明确的人工复核结论。

参考 Word 可帮助加快排版，但若它从 PDF 转换而来，留意乱序的框图文字、公式的符号丢失、浮动对象重叠和重复段落。以指导书实际渲染画面校正。

### 3. 插入尺寸与分页

调用 native_word_layout.py 的 add_fitted_picture，在普通流动正文中的专用空段落内插入图片：

    add_fitted_picture(paragraph, image_path, region["source_size_pt"],
                       max_width=415, max_height=660,
                       remaining_height=180, min_scale=0.75)

该函数使用单倍行距，返回嵌入型 Word 图片；当前空间不够时在完整续页上排版。固定首页或评分表内空间不足时，应移至原有续页分节。不要用固定行距裁图片、削小方框或压缩多张图片强行凑页数。Word 实际分页以最终渲染结果为准。

## 打印和编辑验证

最终保存的 DOCX 需要实际排版验证。适用时使用 documents 技能的渲染工具及 bundled runtime；如果本机 Windows Microsoft Word 可以通过 COM 自动化使用，可在授权范围内隐藏打开最终文档、重新分页及导出临时 PDF，读取页数。例如 PowerShell：

    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    try {
        $doc = $word.Documents.Open($inputPath, $false, $true)
        try {
            $doc.Repaginate()
            $doc.ComputeStatistics(2)
            $doc.ExportAsFixedFormat($temporaryPdf, 17)
        } finally {
            $doc.Close(0)
        }
    } finally {
        $word.Quit()
    }

使用 COM 的沙箱权限受当前环境控制；若不可用，采用已配置的文档渲染器或其他允许的方式验证。没有在 Microsoft Word 中打开时，不声称 Word 专门验证通过。

验收项目：

1. 确认页面尺寸、节数和页数。在每种模板页型上，对照原 PDF 测量标题、外框、评分格。黑色原生边线应表现为单根 0.5 磅左右的矢量线（以源模板为依据），比较原件与最终 PDF 的 rect/line 坐标可发现预览图不易辨别的小偏移。
2. 逐页渲染检查，确保每个报告内容页的左右、上、下线完整，图片、公式、图注和文字均处于合理区域。首尾页和封面、规则、评分页应按模板的原定布局出现。
3. 对照实验指导书范围，检查所有应插内容留下；无未经要求的额外记录表、结论、分析标题或编造数据。核对正常 Word 正文及原生表格确实可以编辑，固定模板未整页藏于页眉导致编辑区淡化。
4. 用户后续粘贴实验图时，在临时副本中填入示例文字及较大嵌入型图片，重新分页再检查。图片若在固定行距段落中被裁剪或坐标越界，将可填写段落改为 at least 或单倍行距，并重新测试。
5. 所有变更完成后对最终版本重新渲染。清理本任务的中间预览、图片和测试副本；保留源文件和最终交付。按用户选定的格式交付，若只要 DOCX 不需要额外提供 PDF。

### 图片超框自动校验

最终 Word 导出临时 PDF 后，用 inspect_pdf.py 配合实际各页型的图像可用矩形检查。配置文件示例（坐标重新测量；明确排除不适用的封面/规则页，或为封面校徽提供独立矩形）：

    {"default": [90, 78, 505, 752], "pages": {"3": [90, 220, 505, 752], "10": [90, 78, 505, 625]}, "skip_pages": [1, 2]}

    python scripts/inspect_pdf.py "final-preview.pdf" --image-bounds page-boxes.json --output check.json

返回码 2 且 image_fit.violations 列出超框图片及目标矩形。校验的是实际 Word 打印渲染中的图片坐标，能发现固定行距导致的异常位置。每页图像位置检查通过后仍须查看源图是否完整、是否可读及正文是否衔接。

