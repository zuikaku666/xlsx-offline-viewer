import unittest
from xlsx2html import render


class RenderTests(unittest.TestCase):
    def test_cell_cannot_close_script(self):
        marker = "</script><b>示例</b>"
        text = render([{"name": marker, "columns": [marker], "rows": [[marker]]}], marker)
        self.assertNotIn(marker, text)
        self.assertEqual(text.count(r"\u003c/script>"), 4)
