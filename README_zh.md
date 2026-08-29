# zotero-docx

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![Tests](https://img.shields.io/badge/tests-67%20passing-brightgreen.svg)](skills/zotero-docx/test_zotero_docx.py)

> 批量改写 `.docx` 正文，保住里面的 Zotero 引用。改完仍能在 Word 里刷新、换参考文献样式、重新生成参考文献表。

[English README](README.md)

---

## 要解决的问题

用 python-docx 打开论文，给 `paragraph.text` 赋值，保存。这一段里的 Zotero 引用就变成死文本了。不报错，文件照常打开，但 Zotero 点刷新已经没有东西可刷。多数人是在投稿前要换引用格式时才发现。

这类故障不报错，所以这个库默认拒绝：13 类结构风险直接挡掉，改写后的域清单和改写前对不上就丢弃产出，不写文件。

## 用法

```python
from zotero_docx import process, precheck, Refused

def rewrite(text):            # 只会拿到引用域之外的正文文本
    if len(text) < 4:         # 太短的片段多半是标点
        return None
    return text.replace('旧说法', '新说法')

# 一 先体检。不合格抛 Refused，不猜
rep = precheck('论文.docx')
print(rep['fields'], '个引用域', rep['bibl'], '个文献表', rep['style'])

# 二 干跑，报告每一处改动，不写文件
r = process('论文.docx', '输出.docx', fn=rewrite, dry_run=True)
for part, old, new in r['changes'][:10]:
    print(repr(old), '->', repr(new))

# 三 真改。校验不过就丢弃产出
r = process('论文.docx', '输出.docx', fn=rewrite)
print(r['citations'], '个引用保住了')
```

换参考文献样式。改完还得用户在 Word 里点 Zotero 刷新才会重排：

```python
process('论文.docx', '输出.docx',
        new_style='http://www.zotero.org/styles/china-national-standard-gb-t-7714-2015-numeric')
```

三个默认关闭的开关：`allow_revisions=True` 用于带未处理修订标记的文档，`allow_heavy_rewrite=True` 用于改动超过正文一半的场景，`overwrite=True` 用于目标文件已存在。

`fn` 收到的是跨 run 拼好的文本，拿到的是整句而不是碎片。返回 `None` 表示这段不改。

## Zotero 怎么存引用

存成 OOXML 的 complex field，一串 run 组成，既不是纯文本也不是书签：

```
fldChar(begin) → instrText(域代码，内含整条文献的 CSL JSON) → fldChar(separate) → 显示文本 → fldChar(end)
```

整条文献记录（作者、期刊、摘要、DOI）都在域代码里，所以每条引用自带完整数据。

参考文献样式不在正文里，而在 `docProps/custom.xml`，以 `ZOTERO_PREF_1`、`ZOTERO_PREF_2` 这样的自定义属性存放。Word 单个自定义属性上限 255 字符，Zotero 把偏好数据按 255 切片摊在编号属性里。读要按序号拼接，写要重新切片并重排 `pid`。

## 什么情况下会坏

下面的数字来自同一篇论文：37 个引用域、1 个参考文献表、带修订标记。

**`paragraph.text = "..."` 会毁掉域。** python-docx 的 setter 先调 `clear()`，把整段的 run 清空再重建，域跟着没了。

| 操作 | 引用域 | fldChar |
|---|---|---|
| 原始 | 37 | 114 |
| 只打开再保存 | 37 | 114 |
| 改 `run.text`（39 处，跳过域内） | 37 | 114 |
| `p.text = "..."`（1 段） | **33** | **102** |

一段废掉 4 个引用。

**遍历 `paragraph.runs` 会漏 run。** 带修订标记时，run 会被 `w:ins`、`w:del` 或 `w:hyperlink` 包住，而 python-docx 只返回直接子节点。这个文件有 1461 个 `w:r`，其中 76 个 API 不返回，里面有 3 个是 fldChar。所以这里按 XML 文档顺序走 `root.iter(w:r)`。

**修订删除态的域代码用另一个标签。** 被删除标记包着的域，域代码存在 `w:delInstrText` 而不是 `w:instrText`。这个文件 37 个 `ZOTERO_ITEM` 里有 1 个在那儿。

域状态也是按 part 维护而不是按段落重置，因为域理论上可以跨段落；正文之外，`footnotes.xml`、`endnotes.xml`、页眉页脚都可能有引用。

## 它挡掉了什么

| 情况 | 原因 |
|---|---|
| Zotero 用 Bookmark 模式存引用 | 只扫域会报「0 个引用」，然后放手改 |
| 书签名带 `ZOTERO_` / `CSL_` 前缀 | 同上 |
| strict OOXML 格式 | 只在 transitional 上验证过 |
| 域的 begin/separate/end 不配对 | 文件已经损坏 |
| 没有引用域 | 「扫不到」不等于「安全」 |
| 含 altChunk | 扫描范围覆盖不到 |
| 未知的 `fldCharType` | 伪造的标记能藏住真实的域边界 |
| 源文件和目标文件是同一个 | 不做原地覆盖 |
| 样式 id 含引号等非法字符 | 会损坏偏好数据 |
| 目标文件已存在 | 除非 `overwrite=True` |
| 改动字符数超过正文一半 | 除非 `allow_heavy_rewrite=True` |
| 单个片段改写后超过原文 3 倍 | 逐片段判断，不汇总，一段膨胀不会被另一段抵消 |
| 带未处理的修订标记 | 除非 `allow_revisions=True` |
| 带数字签名 | 重写包会让签名失效，且无法重新签名 |
| 改完域清单对不上 | 丢弃产出，不写文件 |

写文件走临时文件。zip 完整性、每个 XML 能否解析、域清单逐条比对，全过了才原子替换。

域清单对每个域记四样再算哈希：完整域代码、`separate` 之后的显示文本、有没有 `separate` 标记、外层的修订包装链（`w:ins`、`w:del`、`w:moveFrom`、`w:moveTo`）。记包装链是因为两个域可以内部逐字节相同，但一个裸着、一个被 `w:moveFrom` 包着——接受修订后，被包住的那个连引用一起消失。

## 硬边界

下面这些结构不会被跨过去合并文本。文字一旦搬走，这些标记会框住空区间，导致书签失效、批注错位。

- **run 之间的标记**：书签、批注范围、拼写检查标记、编辑权限范围、移动范围
- **包住 run 的结构**：超链接、修订标记、内容控件、smartTag、移动块
- **run 内的非文本元素**：`w:rPr` 和 `w:t` 之外的任何直接子元素，包括脚注引用、图片、符号、tab、换行、软连字符、分页标记

最后一条写成排除法，不维护「哪些算锚点」的白名单。白名单要把所有情况都列对，没列进去的就会被跨过去合并：`w:lastRenderedPageBreak` 不在白名单里时，两侧文字会被合并，标记被搬到 run 末尾。

## 已知边界

- 只处理 `word/` 下的 document、footnotes、endnotes、comments、页眉页脚
- 图表里的文字（DrawingML）不处理
- 换样式只改文件里记的样式 id，重排要用户在 Word 里点刷新
- 缺 `docProps/custom.xml` 时，改正文没问题，换样式会报错

## 验证

```bash
python3 test_zotero_docx.py                              # 67 项自测（无真实样本时 64 项）
python3 verify_external.py 输出.docx --compare 原始.docx   # LibreOffice + python-docx 交叉验证
```

自测多数跑在刻意构造的坏文件上：Bookmark 模式、strict 格式、域缺 end、域缺 separate、真实的 altChunk、书签跨界、批注范围、含锚点的 run 会不会被搬移、文本框嵌套段落会不会被改两次、单片段膨胀会不会被别的片段抵消。

外部验证用两个独立实现读产出文件——自测只能证明自己的假设成立，证明不了别的程序认这个文件。带 `--compare` 时会把两边都转成 PDF 比页数和体积：

```
通过 LibreOffice   能完整解析（199635 字节，30 页）
通过 python-docx   读到 173 段、60158 字符
通过 页数对照      原始 30 页 / 改写后 30 页
```

LibreOffice 如果转任何文件都失败，连纯文本都报 `Error: source file could not be loaded`，那是缺组件而不是版本问题。有些环境只装了 `libreoffice-core`、`-draw`、`-impress`，而打开文本类文件靠的是 Writer。

```bash
dpkg -l | grep -c libreoffice-writer     # 0 就是没装
sudo apt install libreoffice-writer
```

## 不要做的事

不要过 Pandoc 往返。它的 docx reader 会把引用转成 Pandoc 原生的 citation 对象，这不是透明的 round-trip。

不要用 LibreOffice 打开再存。Zotero 官方明确警告过：Word 用 Fields 存引用，LibreOffice 默认用 ReferenceMarks，两个方向的转换都丢数据。

不要让脚本重写域的显示文本或重建参考文献表，交给 Zotero 刷新。

## 自己渲染引用

CSL JSON 就在文件里，所以做得到，但不适合当主路。`citeproc-py` 官方文档列出 year-suffix 消歧、collapse、后续作者替换都还没实现。`citeproc-js` 说明 `makeCitationCluster()` 不可用于生产，正确做法是用 `processCitationCluster()` 并维护全文 registry，因为排序、消歧、ibid 都跟位置有关。

Zotero 也没有官方 CLI 能对未打开的 docx 做无头批量刷新，Word 端的 `ZoteroRefresh` 宏只对当前活动文档生效。

## 装成 agent skill

```bash
clawhub install zotero-docx
```

或者把 agent 指向 `skills/zotero-docx/SKILL.md`。

## 致谢

这里记录的 OOXML 行为、代码和测试，由 [Claude](https://claude.ai)（Anthropic）完成。

域清单里 `w:moveFrom` 那个缺口是 [Codex](https://openai.com/codex) 在一轮对抗性审查中发现的，同一轮还查出临时文件路径上的文件描述符泄漏，以及域代码被拆到多个 `instrText` 时会漏检的情况。

## 许可

MIT
