# -*- coding: utf-8 -*-
"""版本号单一来源的守护测试。

背景:版本号曾散落在 bin/*.ui(关于页、主界面标题)和 Installer/*.aip 里,
发版时漏改会导致界面版本与安装包版本不一致(例如安装包停在 2.2.4)。
现在唯一来源是 version.py,这里把"不许再出现硬编码"钉成断言。
"""
import os
import re
import sys
import unittest

PROJECT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, PROJECT_DIR)

import version  # noqa: E402
import ui_text  # noqa: E402

ABOUT_TEXT = os.path.join(PROJECT_DIR, 'texts', 'about.json')

UI_DIR = os.path.join(PROJECT_DIR, 'bin')
INSTALLER_DIR = os.path.join(PROJECT_DIR, 'Installer')

# 三段式版本号形状;.ui 里的 ui version="4.0"、HTML 4.0 只有两段,不会误报
TRIPLE_VERSION = re.compile(r'\d+\.\d+\.\d+')
PRODUCT_VERSION = re.compile(r'Property="ProductVersion"\s+Value="([^"]+)"')


def read_text(path):
    with open(path, encoding='utf-8') as f:
        return f.read()


class VersionSourceTests(unittest.TestCase):
    def test_app_version_shape(self):
        self.assertRegex(version.APP_VERSION, r'^\d+\.\d+\.\d+$')

    def test_build_date_shape(self):
        self.assertRegex(version.BUILD_DATE, r'^\d{4}\.\d{2}\.\d{2}$|^未知$')

    def test_ui_files_have_no_hardcoded_version(self):
        for name in ('main.ui', 'about.ui', 'settings.ui'):
            xml = read_text(os.path.join(UI_DIR, name))
            found = TRIPLE_VERSION.findall(xml)
            self.assertEqual(
                found, [],
                '%s 里出现硬编码版本号 %s,应改用 %%VERSION%% 占位符' % (name, found),
            )

    def test_ui_files_use_tokens(self):
        # 关于页正文已外置到 texts/about.json,版本号占位符在那边
        about = read_text(os.path.join(UI_DIR, 'about.ui'))
        self.assertIn('%ABOUT_BODY%', about, '关于页正文应使用 %ABOUT_BODY% 占位符')
        self.assertIn('%VERSION%', read_text(ABOUT_TEXT), 'about.json 的更新日志标题应使用 %VERSION%')
        main = read_text(os.path.join(UI_DIR, 'main.ui'))
        self.assertIn('%VERSION%', main, '主界面标题应使用 %VERSION% 占位符')
        self.assertIn('%BUILD_DATE%', main, '主界面标题应使用 %BUILD_DATE% 占位符')

    def test_tokens_are_replaced(self):
        rendered = version.apply_tokens('随机点名-V%VERSION%(编译日期 %BUILD_DATE%)')
        self.assertIn(version.APP_VERSION, rendered)
        self.assertIn(version.BUILD_DATE, rendered)
        self.assertNotIn('%VERSION%', rendered)
        self.assertNotIn('%BUILD_DATE%', rendered)

    def test_rendered_ui_matches_version(self):
        """真实 .ui 替换后应出现当前版本号,且一个占位符都不剩。"""
        for name in ('main.ui', 'about.ui'):
            rendered = version.apply_tokens(
                read_text(os.path.join(UI_DIR, name)), ui_text.token_map())
            self.assertNotIn('%VERSION%', rendered, f'{name} 仍残留 %VERSION%')
            self.assertNotIn('%BUILD_DATE%', rendered, f'{name} 仍残留 %BUILD_DATE%')
            self.assertNotIn('%ABOUT_BODY%', rendered, f'{name} 仍残留 %ABOUT_BODY%')
            if name == 'about.ui':
                self.assertIn('版本：' + version.APP_VERSION, rendered)

    def test_installer_version_matches(self):
        aips = [f for f in os.listdir(INSTALLER_DIR) if f.endswith('.aip')]
        self.assertTrue(aips, 'Installer/ 下找不到 .aip 安装包工程')
        for name in aips:
            text = read_text(os.path.join(INSTALLER_DIR, name))
            match = PRODUCT_VERSION.search(text)
            self.assertIsNotNone(match, '%s 里找不到 ProductVersion' % name)
            self.assertEqual(
                match.group(1), version.APP_VERSION,
                '安装包版本 %s 与 APP_VERSION %s 不一致' % (match.group(1), version.APP_VERSION),
            )


if __name__ == '__main__':
    unittest.main()
