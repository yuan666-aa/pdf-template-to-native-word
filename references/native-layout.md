# 原生 Word 模板的精确重建

当原件是有固定边框的 PDF 表单或实验报告，而用户希望在 Word 的正常编辑视图中看见黑色、可编辑的模板元素时，使用下面的组合。原模板已有可编辑 DOCX 时，优先保留已有合格原生结构。

## 页型、测量与定位

从 PDF 读取页面宽高、字符字体/字号、文本包围盒、细矩形或线段、图像包围盒。坐标统一为 pt，原点为左上角；1 pt = 20 twips。PDF 的文字包围盒和 Word 段落行高是两个不同概念，最终以 Word 实际排版测量为准。

例如一份 A4 原版实验报告的测量值如下。这些值只是一个经过验证的案例，每个新文档都应重新测量。

| 项目 | 原 PDF 测量值（pt） |
|---|---|
| 页面 | 595.32 × 841.92 |
| 续页框中心坐标 | x=84.60/510.72，y=72.24/757.44 |
| 报告首页方框顶部 | y=122.94 |
| 实验名称与时间行高 | 约 31.68 / 31.74 |
| 评分表顶部/分隔线/底部 | y=72.24 / 632.88 / 751.38 |
| 来源线条宽度 | 0.48，Word 设置 0.5 磅 |
| 报告标题 | 华文行楷 22 pt，字间距约半个字宽 |

Word 原生边框的实际位置可能受线宽、twip 取整和 Word 版本影响。用输出 PDF 的几何坐标校准后再给用户。

## 续页原生页边框

使用一个续页分节，普通正文流入续页分节即可；该分节的每页均具有同样的外框。若首页标题在框外、评分页有专用格，分别使用它们自己的分节和表格。

在 Word 界面中可以通过「布局 → 分隔符 → 下一页分节符」和「设计 → 页面边框 → 方框」设置；选项的测量基准设为文字，应用于本节。

用 python-docx 操作的 OOXML 位于 w:sectPr，而不是正文段落边框：

    <w:pgBorders w:offsetFrom="text">
      <w:top w:val="single" w:sz="4" w:space="5" w:color="000000"/>
      <w:left w:val="single" w:sz="4" w:space="5" w:color="000000"/>
      <w:bottom w:val="single" w:sz="4" w:space="5" w:color="000000"/>
      <w:right w:val="single" w:sz="4" w:space="5" w:color="000000"/>
    </w:pgBorders>

w:sz 单位为 1/8 磅，因此 0.5 pt = 4；w:space 单位为整 pt。可根据实测边框中心推出页边距的初值：

    text margin = distance from page edge to border center + clearance + half border width

使用 [../scripts/native_word_layout.py](../scripts/native_word_layout.py) 的 configure_page_frame 设置。示例：

    from docx import Document
    from native_word_layout import configure_page_frame

    doc = Document()
    configure_page_frame(
        doc.sections[0],
        page_size=(595.32, 841.92),
        bounds=(84.60, 72.24, 510.72, 757.44),
        clearances=(5, 5, 5, 5),
        width_pt=0.5,
        color="000000",
    )

这是一种起点；实际 Word 渲染后可对页边距做小幅校准。新增分节时 python-docx 会复制上一节的属性；给不需要页边框的首页或评分页移除继承的 w:pgBorders。

## 标题与表格

- 报告标题根据原 PDF 字体和实测字间距重建。当原文是华文行楷字间等宽半字间距时，使用 en space（U+2002）比普通 ASCII 空格更容易精确匹配。字体不同时重新测量。
- 第一页标题用正文段落；标题下用真实 Word 表格安排实验名称、实验时间和正文。表格下方大正文单元格与原框连成一体，可以使用合并单元格和最小行高。标题段落自身的精确行高与另一个小空白段落可以独立校准标题基线和表格顶部。
- 用原版评分栏的列宽、下方各行高度和合并关系重建。上方书写区保留可增长的最小行高，评分字段使用原生单元格。
- 设置 table.autofit = False、固定 tblW 与 tblGrid 宽度，明确居中方式、单元格内边距、线宽与颜色。使用 [../scripts/native_word_layout.py](../scripts/native_word_layout.py) 的 configure_table_grid。
- 不要为了清除间距额外插入显式的 w:tblCellSpacing=0；在一次真实 Word 渲染中这会令表格外边和格线重叠，产生两条错位的边界，视觉厚度加倍且改变行高。对无间距的普通合并边框表格移除该元素再验证。
- 给用户填写的表格行用 WD_ROW_HEIGHT_RULE.AT_LEAST。只为模板固定的小标签行使用 EXACTLY；正文不能为了外框尺寸设置会剪掉内容的行高。
- 页码用 Word PAGE 域置于原来页脚位置。若页面左右页边距不对称，仍按原页码位置校准居中。

## 封面和规则

- 根据原 PDF 的文字 x/y 包围盒，以正文原生段落、少量间距段落、原生表格和真实字体重新定位。源 PDF 校徽使用原始彩图或高分辨率无损裁剪，作为正文嵌入型图片，按原尺寸定位。
- 带下划线的学号、姓名和课程信息可以用无外边框的两列表格，值列单元格仅设底边框，以保留可编辑的空格。根据原表单的字号、坐标、行距定制行高和内边距；标签宽度较短时用 tab stop 保证“班 级”等不会折行。
- 原版规则页需要高度匹配时逐行读取位置，固定合理文字行高，利用段后间距实现不同段之间的竖直距离；原生字符间距可以按源 PDF 的字宽微调。正文内容仍应易于编辑。
- 用户若报告 Word 编辑画面固定文字偏淡，检查它们究竟是页眉、页脚、水印还是正文。Word 编辑主体时淡化页眉/页脚很常见；在普通打印预览中可能正常，但用户要求正文看见原色时，将固定模板改为正文表格、原生段落或分节页边框。仅页码等确实属于页脚的内容可继续使用页脚。

## 中文字体及图片

同时设置 run.font.name 和 rFonts/@w:eastAsia。按实际源 PDF 确定宋体、黑体、华文行楷或其他字体，以及字重和颜色。纯黑源线及字使用 000000；源校徽颜色保留原样。使用原生文字避免栅格化造成细字发虚。

图片放在正文嵌入型（inline）段落，调用 native_word_layout.py 的 add_fitted_picture，传入裁剪清单中的实际 source_size_pt 与报告可用宽高。函数按比例同时限制宽、高，当前页空间不足时移到续页；过度缩小会触发复核。让可扩展段落使用单倍或 at least 行距；固定的 EXACTLY 行距很容易让后来插入的嵌入型图像超框或裁切。实际验证插图的 y0/y1 都应落在可书写区域内。具体裁剪、剩余空间计算和超框检查见 [content-and-verification.md](content-and-verification.md)。

