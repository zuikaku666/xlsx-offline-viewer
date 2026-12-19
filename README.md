# Excel to Interactive HTML

在本机将可信工作簿转成一个 HTML，支持工作表切换、按列搜索、排序和分页。无需联网或安装浏览器插件。仓库不附工作簿或生成页面。

使用 Python 3.10 以上版本。运行 `python -m pip install -r requirements.txt`，再运行 `python xlsx2html.py 输入路径 输出路径`。输出扩展名须为 .html。使用 `python -m unittest` 验证。

默认不覆盖文件，不收录隐藏表、行、列。首个非空行作为表头。公式仅读取缓存，未缓存的单元格为空。通过可重复的 `--skip-col` 按原始列号（从 1 开始）排除列。单表输出最多五百万个单元格。

HTML 中包含所有导出值，搜索和分页不会删除数据。分享前检查公式缓存和导出内容。请勿将工作簿或导出文件提交到仓库。

MIT 许可。
