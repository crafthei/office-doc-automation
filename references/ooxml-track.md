# 直接改包

不起应用的第二级手段。适用于只改值、字体、边框、底纹、数字格式这类
"不需要应用理解语义"的操作。

## 边界

能用：

- 单元格的值、字体、字号、颜色、加粗、倾斜、下划线
- 数字格式
- 边框、底纹、行高列宽
- 段落对齐、行距、缩进
- Word run 的字体、字号、颜色

不要用：

- 需要重算的公式（没有计算引擎）
- 合并单元格的几何重排（涉及 ``mergeCells`` 与 ``tblGrid`` 联动）
- 样式继承链（改一个 ``basedOn`` 会波及一批）
- 图表、SmartArt、OLE

判断依据：**改完之后，应用需要重新计算才能得到正确结果吗？** 需要就起 COM。

## 为什么不用高层库

```python
import openpyxl
wb = openpyxl.load_workbook(path)
wb.worksheets[0]["A1"] = "x"
wb.save(path)
```

保存后：

| 项 | 保存前 | 保存后 |
|---|---|---|
| 部件数 | 11 | **10** |
| ``xl/sharedStrings.xml`` | 存在 | **消失** |
| 字符串形式 | ``t="s"`` 共享 | ``inlineStr`` 内联 |

检查器按共享字符串解析，于是每一项都报"无作答"，而文件内容完全正确。

这是最贵的一类失败：现象是"内容对但 0 分"，而证据是一个**不存在的部件**，
不是某个错值。从现象反推几乎不可能。

同类风险还有：重排部件顺序、重写关系 id、增删样式记录。这些都超出任务要求
的范围。

## 做法：原地改，按原序重打包

```python
import ooxml

names, parts = ooxml.read_parts(path)          # 保序

styles = ooxml.parse(parts, "xl/styles.xml")
font = ooxml.add_xlsx_font(styles, name="微软雅黑", size=18, bold=True,
                           colour="0070C0")
xf = ooxml.add_xlsx_xf(styles, font)
parts["xl/styles.xml"] = ooxml.serialise(styles)

sheet = ooxml.parse(parts, "xl/worksheets/sheet1.xml")
ooxml.set_xlsx_cell_style(sheet, "A1", xf)
parts["xl/worksheets/sheet1.xml"] = ooxml.serialise(sheet)

ooxml.write_parts(path, names, parts)          # 原序重打包
```

要点：

- 只改目标部件，其他部件原样写回。
- 部件列表与顺序保持不变（第一个条目惯例上是 ``[Content_Types].xml``）。
- 追加字体与 `cellXfs` 时同步更新 `count` 属性。某些解析器按 `count` 分配，
  不更新会截断。

## 命名空间陷阱

**这是这一级唯一的致命细节。**

| 格式 | 元素 | 属性 |
|---|---|---|
| xlsx（SpreadsheetML） | 带命名空间 | **不带**（``val``、``rgb``） |
| docx（WordprocessingML） | 带命名空间 | **带**（``w:val``、`w:eastAsia``） |

对 xlsx 属性也套命名空间时，lxml 序列化成：

```xml
<sz xmlns:ns0="http://.../spreadsheetml/2006/main" ns0:val="18"/>
```

**结构合法、XML 可解析、Office 静默忽略。**

实测后果：openpyxl 回读 ``size=None``、``color='00000000'``，而
``val="18"`` 明明就在文件里。这是最难反推的一类失败——文件看起来是对的。

正确写法：

```python
etree.SubElement(font, ooxml.sml("sz")).set("val", "18")      # xlsx：无前缀
fonts.set(ooxml.wml("eastAsia"), "黑体")                       # docx：有前缀
```

### 断言

```python
ooxml.assert_no_stray_prefix(blob, "xl/styles.xml")
```

任何 ``ns0:``/``ns1:`` 自动前缀都抛 ``SurgeryError```。写盘前必须跑。

这条断言零成本，但挡住的是最难诊断的失败。它必须被真正触发过——自测
``selftest_ooxml.py`` 里专门构造了错误写法来确认它会抛。

## Word 的段末标记

改 run 的字体时，要同步设段末标记：

```python
ooxml.set_docx_run_font(run, east_asian="黑体", ascii_font="Times New Roman")
ooxml.set_docx_paragraph_mark_font(paragraph, east_asian="黑体",
                                   ascii_font="Times New Roman")
```

不设的话，段末标记继承文档默认字体，整段范围字体不一致，范围级回读返回空。
**Word 恰好容忍，WPS 不容忍**——同一个文件在两个引擎上验证结论相反。

## 验证

改完必须用引擎打开回读一次，不能只信自己的解析器：

```bash
python scripts/ooxml.py "<FILE>"       # 先看部件表
```

再用 ``verify.py`` 或引擎直接读。理由：自测能证明"我写的字节符合我的理解"，
不能证明"应用能读懂"。这两件事之间的差距，就是上面那个命名空间陷阱。

## 结构断言清单

每次改完至少确认三件事：

1. 部件列表与改前一致（不多不少）。
2. 关键部件仍在（xlsx 的 ``xl/sharedStrings.xml``、docx 的
   ``word/styles.xml``）。
3. 序列化结果里没有 ``ns\d+:``。

前两条防"库重写包"，第三条防"属性加错命名空间"。
