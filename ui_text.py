# -*- coding: utf-8 -*-
"""界面长文本:关于页正文放在 texts/about.md,用 Markdown 手写。

为什么用 Markdown:
- 改字/加段落不需要转义(&lt; &quot; 之类),直接写字;
- 粗体、行内代码、有序列表、小标题都能用;
- 渲染交给 Qt 自带的 QTextBrowser.setMarkdown()(Qt 5.14+),不引入第三方依赖。

正文里可以使用 %VERSION% / %BUILD_DATE% 占位符,加载时会被替换。
"""
import os

from version import apply_tokens

TEXT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'texts')
ABOUT_MD_PATH = os.path.join(TEXT_DIR, 'about.md')

#: 配置缺失/写坏时的兜底内容,保证程序仍能启动并提示原因
_FALLBACK = (
    '**关于页文本配置读取失败**\n\n'
    '`%s`\n\n'
    '请检查 texts/about.md 是否存在、编码是否为 UTF-8。'
)


def load_markdown(path=ABOUT_MD_PATH):
    """读取 Markdown 文本;文件缺失或为空时抛异常,由调用方兜底。"""
    with open(path, encoding='utf-8') as f:
        text = f.read()
    if not text.strip():
        raise ValueError('texts/about.md 内容为空')
    return text


def about_markdown(path=ABOUT_MD_PATH):
    """返回关于页正文(Markdown),占位符已替换;出错时返回提示文本。"""
    try:
        text = load_markdown(path)
    except Exception as exc:  # 打包后配置丢失/损坏也不应崩溃
        text = _FALLBACK % exc
    return apply_tokens(text)
