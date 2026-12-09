# -*- coding: utf-8 -*-
"""应用版本号的唯一来源。

发版时只需要改这里的 APP_VERSION:
- 界面上的版本文字来自 bin/*.ui 里的 %VERSION% / %BUILD_DATE% 占位符,
  在加载 .ui 时由 apply_tokens() 替换,因此 .ui 里不再出现硬编码版本号。
- 安装包版本(Installer/随机点名.aip 的 ProductVersion)由 tests/test_version.py
  校验必须与本文件一致。

编译日期不需要手工维护:
- 默认取程序自身的文件修改时间(打包后是 exe,开发时是本文件);
- CI 可用环境变量 ROLLCALL_BUILD_DATE 注入固定日期,保证同一版本多次构建结果稳定。
"""
import os
import sys
import datetime

#: 软件版本号(界面与安装包都以它为唯一来源)
APP_VERSION = "2.3.0"


def _build_date():
    """返回编译日期字符串(YYYY.MM.DD)。"""
    injected = os.environ.get("ROLLCALL_BUILD_DATE", "").strip()
    if injected:
        return injected
    target = sys.executable if getattr(sys, "frozen", False) else os.path.abspath(__file__)
    try:
        timestamp = os.path.getmtime(target)
    except OSError:
        return "未知"
    return datetime.datetime.fromtimestamp(timestamp).strftime("%Y.%m.%d")


BUILD_DATE = _build_date()

#: .ui 文件里可用的占位符
TOKENS = {"%VERSION%": APP_VERSION, "%BUILD_DATE%": BUILD_DATE}


def apply_tokens(text, extra=None):
    """把 .ui 文本里的版本占位符替换成实际值。

    extra 用于追加其它占位符(如 %ABOUT_BODY%),默认不传。
    """
    tokens = TOKENS if not extra else dict(TOKENS, **extra)
    for token, value in tokens.items():
        text = text.replace(token, value)
    return text
