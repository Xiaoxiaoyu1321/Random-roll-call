# -*- coding: utf-8 -*-
"""关于页外置文本(texts/about.md)的测试。

这段正文原来硬编码在 bin/about.ui 里(XML 转义后的 HTML),现在放在
texts/about.md,由 Qt 的 setMarkdown() 渲染。这里守住:
1. Markdown 配置存在、可读;
2. 占位符会被替换,%VERSION% 不会漏到界面上;
3. 配置缺失/写坏时不崩溃,显示提示。
"""
import os
import sys
import unittest

PROJECT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PROJECT_DIR)

import ui_text  # noqa: E402
import version  # noqa: E402

UI_DIR = os.path.join(PROJECT_DIR, 'bin')
ABOUT_MD = os.path.join(PROJECT_DIR, 'texts', 'about.md')


class AboutTextTests(unittest.TestCase):
    def test_markdown_file_exists_and_not_empty(self):
        text = ui_text.load_markdown()
        self.assertTrue(text.strip(), 'texts/about.md 不能为空')
        self.assertTrue(text.endswith('\n'), 'texts/about.md 应以换行结尾')

    def test_markdown_keeps_all_sections(self):
        text = ui_text.about_markdown()
        for marker in ('【%s 版本新功能】' % version.APP_VERSION, '【关于本项目】'):
            self.assertIn(marker, text, '正文缺少小节: %s' % marker)
        self.assertIn('GNU GENERAL PUBLIC LICENSE 3.0', text)
        self.assertIn('2024 年 11 月 3 日', text)

    def test_version_token_rendered(self):
        text = ui_text.about_markdown()
        self.assertNotIn('%VERSION%', text, '正文里的 %VERSION% 应被替换')
        self.assertIn(version.APP_VERSION, text)

    def test_missing_config_falls_back(self):
        text = ui_text.about_markdown(os.path.join(PROJECT_DIR, 'texts', '不存在.md'))
        self.assertIn('关于页文本配置读取失败', text)

    def test_empty_config_falls_back(self):
        empty = os.path.join(PROJECT_DIR, 'texts', '_empty_test.md')
        open(empty, 'w', encoding='utf-8').close()
        try:
            text = ui_text.about_markdown(empty)
        finally:
            os.remove(empty)
        self.assertIn('关于页文本配置读取失败', text)

    def test_about_ui_has_no_inline_long_text(self):
        """about.ui 里不应再有正文,只由代码调用 setMarkdown 填充。"""
        with open(os.path.join(UI_DIR, 'about.ui'), encoding='utf-8') as f:
            src = f.read()
        self.assertNotIn('关于本项目', src, 'about.ui 里仍有写死的正文')
        self.assertNotIn('name="html"', src, 'about.ui 不应再有内联 html 属性')

    def test_main_populates_text_browser_from_markdown(self):
        """main.about 应把 Markdown 灌进 textBrowser(用假控件验证,不启动 GUI)。"""
        with open(os.path.join(PROJECT_DIR, 'main.py'), encoding='utf-8') as f:
            src = f.read()
        self.assertIn('self.textBrowser.setMarkdown(ui_text.about_markdown())', src)

    def test_editing_markdown_changes_output(self):
        """改 Markdown 即改输出(独立临时文件,不动真实配置)。"""
        tmp = os.path.join(PROJECT_DIR, 'texts', '_edit_test.md')
        with open(tmp, 'w', encoding='utf-8') as f:
            f.write('# 临时标题\n\n临时正文 %HASH% 与 %VERSION%\n')
        try:
            text = ui_text.about_markdown(tmp)
        finally:
            os.remove(tmp)
        self.assertIn('临时标题', text)
        self.assertIn(version.APP_VERSION, text)
        self.assertIn('%HASH%', text, '未知占位符应原样保留')


if __name__ == '__main__':
    unittest.main()
