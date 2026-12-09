# -*- coding: utf-8 -*-
"""界面长文本。

关于页那段很长的富文本原来直接写死在 bin/about.ui 里(XML 转义后的 HTML),
改一句话要动一大坨转义字符。现在正文放在 texts/about.json,按块编辑,
这里负责:读配置 -> 渲染成 QTextBrowser 的 HTML -> 转义成 .ui 能用的 XML 文本。

配置格式见 texts/about.json,块类型:
- line      紧凑单行(无段间距),适合标题、列表项
- paragraph 带段间距的段落(上下各 12px)
- blank     空行

文本里可以使用 HTML 标签,也可以用 %VERSION% / %BUILD_DATE% 占位符。
"""
import json
import os
import xml.sax.saxutils as saxutils

from version import apply_tokens

TEXT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'texts')
ABOUT_CONFIG_PATH = os.path.join(TEXT_DIR, 'about.json')

#: QTextBrowser 正文外观,与原 about.ui 中内联样式保持一致
_BODY_HEAD = (
    '<html><head><meta name="qrichtext" content="1" /><style type="text/css">\n'
    'p, li { white-space: pre-wrap; }\n'
    '</style></head>'
    '<body style=" font-family:\'SimSun\'; font-size:16pt; font-weight:400; font-style:normal;">'
)
_BODY_TAIL = '</body></html>'

_STYLES = {
    'line': 'margin-top:0px; margin-bottom:0px; margin-left:0px; margin-right:0px;'
            ' -qt-block-indent:0; text-indent:0px;',
    'paragraph': 'margin-top:12px; margin-bottom:12px; margin-left:0px; margin-right:0px;'
                 ' -qt-block-indent:0; text-indent:0px;',
    'blank': '-qt-paragraph-type:empty; margin-top:12px; margin-bottom:12px;'
             ' margin-left:0px; margin-right:0px; -qt-block-indent:0; text-indent:0px;',
}


def load_blocks(path=ABOUT_CONFIG_PATH):
    """读取配置里的文本块列表。"""
    with open(path, encoding='utf-8') as f:
        data = json.load(f)
    blocks = data.get('blocks')
    if not isinstance(blocks, list) or not blocks:
        raise ValueError('texts/about.json 缺少非空的 "blocks" 列表')
    return blocks


def render_blocks(blocks):
    """把文本块渲染成 QTextBrowser 的 HTML。"""
    paragraphs = []
    for block in blocks:
        kind = block.get('type', 'paragraph')
        style = _STYLES.get(kind, _STYLES['paragraph'])
        if kind == 'blank':
            paragraphs.append('<p style="%s"><br /></p>' % style)
        else:
            paragraphs.append('<p style="%s">%s</p>' % (style, block.get('text', '')))
    return _BODY_HEAD + '\n' + '\n'.join(paragraphs) + _BODY_TAIL


def _fallback_html(reason):
    """配置缺失/写坏时的兜底内容:宁可显示提示,也不能让程序起不来。"""
    return (
        '<html><body>'
        '<p>关于页文本配置读取失败:%s</p>'
        '<p>请检查 texts/about.json 是否存在、JSON 格式是否正确。</p>'
        '</body></html>' % saxutils.escape(str(reason))
    )


def about_body(path=ABOUT_CONFIG_PATH):
    """返回可直接替换进 .ui 的 HTML 文本(XML 转义后)。"""
    try:
        html = render_blocks(load_blocks(path))
    except Exception as exc:  # 打包后配置丢失/损坏也不应崩溃
        html = _fallback_html(exc)
    return saxutils.escape(apply_tokens(html))


def token_map(path=ABOUT_CONFIG_PATH):
    """供 main.load_ui() 使用的占位符映射。"""
    return {'%ABOUT_BODY%': about_body(path)}
