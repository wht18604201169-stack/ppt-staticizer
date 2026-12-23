# PPT Staticizer | PPT 静态化工具

Turn a presentation into a separate, image-only PowerPoint file, one picture per slide. This is useful for classroom or conference computers that have different fonts, office versions or animation support.

将 PPT 或 PDF 转成静态图片版 PPTX，原始文件不修改。适合带到教室、会议室播放，尽量减少字体、排版与动画的兼容性问题。

## Quick start / 使用

Python 3.10+; install dependencies:

```sh
python -m pip install -r requirements.txt
python flatten_ppt.py presentation.pdf
python flatten_ppt.py presentation.pptx -o classroom.pptx --dpi 180
```

PPT/PPTX/ODP inputs require LibreOffice (install it and make soffice available in PATH). If exact PowerPoint rendering matters, export a PDF from PowerPoint first and feed that PDF into this tool; no LibreOffice is needed for PDF input. The source remains unchanged, and existing output is protected unless you explicitly pass --overwrite.

PPT/PPTX/ODP 需要安装 LibreOffice。若想最大限度保持 PowerPoint 的原始排版，推荐先在 PowerPoint 中导出 PDF，再用本工具转换。生成的 PPTX 默认手动翻页；不包含原动画、音频、视频、超链接、讲者备注，文字无法单独编辑或搜索。隐藏幻灯片取决于 PDF 导出设置。不同尺寸 PDF 页面会按第一页尺寸等比例居中。输出兼容性仍需在目标设备上实际验证。

`--dpi` accepts 72–300. High DPI is clearer but increases file size and memory usage.

## Tests

```sh
python -m unittest discover -s tests -v
```

This is a small, newly released utility. Bug reports, feature requests, and contributions are welcome. Do not include sensitive presentation content in issues.

License: MIT.
