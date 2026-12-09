# -*- coding: utf-8 -*-
"""关于页外置文本(texts/about.json)的测试。

这段正文原来硬编码在 bin/about.ui 里(XML 转义后的 HTML),现在放在
texts/about.json,由 ui_text 渲染并转义。这里守住三件事:
1. 配置文件结构合法、可渲染;
2. 渲染结果转义后能安全地塞回 .ui(整份 .ui 仍是合法 XML);
3. 配置缺失/写坏时不能让程序起不来。
"""
import json
import os
import sys
import unittest
import xml.etree.ElementTree as ET

PROJECT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PROJECT_DIR)

import ui_text  # noqa: E402
import version  # noqa: E402

UI_DIR = os.path.join(PROJECT_DIR, 'bin')
VALID_TYPES = {'line', 'paragraph', 'blank'}


class AboutTextTests(unittest.TestCase):
    def setUp(self):
        self.blocks = ui_text.load_blocks()

    def test_config_schema(self):
        self.assertTrue(self.blocks, 'texts/about.json 的 blocks 不能为空')
        for index, block in enumerate(self.blocks):
            self.assertIsInstance(block, dict, '第 %d 块不是对象' % (index + 1))
            kind = block.get('type', 'paragraph')
            self.assertIn(kind, VALID_TYPES, '第 %d 块 type 非法: %s' % (index + 1, kind))
            if kind != 'blank':
                self.assertIsInstance(block.get('text'), str,
                                      '第 %d 块缺少字符串 text' % (index + 1))

    def test_render_keeps_every_paragraph(self):
        html = ui_text.render_blocks(self.blocks)
        self.assertTrue(html.startswith('<html>'))
        self.assertTrue(html.endswith('</html>'))
        for block in self.blocks:
            text = block.get('text')
            if text:
                self.assertIn(text, html, '渲染结果丢失了文本: %s' % text[:20])
        # 段落数量应与配置块一一对应
        self.assertEqual(html.count('<p '), len(self.blocks))

    def test_body_is_xml_safe(self):
        """转义之后的正文放回 .ui,整份 .ui 应仍是合法 XML。"""
        with open(os.path.join(UI_DIR, 'about.ui'), encoding='utf-8') as f:
            xml = version.apply_tokens(f.read(), ui_text.token_map())
        root = ET.fromstring(xml.encode('utf-8'))
        self.assertIsNotNone(root)
        self.assertNotIn('%ABOUT_BODY%', xml)

    def test_version_token_rendered(self):
        body = ui_text.about_body()
        self.assertNotIn('%VERSION%', body, '正文里的 %VERSION% 应被替换')
        self.assertIn(version.APP_VERSION, body)

    def test_missing_config_falls_back(self):
        body = ui_text.about_body(os.path.join(PROJECT_DIR, 'texts', '不存在.json'))
        self.assertIn('关于页文本配置读取失败', body)
        ET.fromstring(('<x>%s</x>' % body).encode('utf-8'))

    def test_broken_config_falls_back(self):
        broken = os.path.join(PROJECT_DIR, 'texts', '_broken_test.json')
        with open(broken, 'w', encoding='utf-8') as f:
            f.write('{ not json')
        try:
            body = ui_text.about_body(broken)
        finally:
            os.remove(broken)
        self.assertIn('关于页文本配置读取失败', body)

    def test_about_ui_has_no_inline_long_text(self):
        """about.ui 里不应再出现正文段落,只留占位符。"""
        with open(os.path.join(UI_DIR, 'about.ui'), encoding='utf-8') as f:
            src = f.read()
        first_paragraph = next(b['text'] for b in self.blocks if b.get('text'))
        self.assertNotIn(first_paragraph, src, 'about.ui 里仍有写死的正文,应放到 texts/about.json')

    def test_editing_config_changes_output(self):
        """改配置即改输出(独立临时文件,不动真实配置)。"""
        data = {'blocks': [{'type': 'line', 'text': '临时改名验证'}]}
        tmp = os.path.join(PROJECT_DIR, 'texts', '_edit_test.json')
        with open(tmp, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False)
        try:
            body = ui_text.about_body(tmp)
        finally:
            os.remove(tmp)
        self.assertIn('临时改名验证', body)


if __name__ == '__main__':
    unittest.main()
