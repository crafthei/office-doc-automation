---
name: office-doc-automation
description: 在 Sandboxie 沙盒内自动化完成 Office 文档训练题（exercise）：把 docx/xlsx/pptx 改成规则包要求的样子，改完在本地逐条断言，再交给练习平台检查。面向反复练手用的训练题，不用于有监考、成绩认定或资格效力的测评。一套引擎层同时驱动 Microsoft Office 与 WPS Office，另有直接改 OOXML 的兜底路径。Use when a docx/xlsx/pptx training exercise inside a Sandboxie box has to be completed without hand-repeating the same mechanical steps, when a document looks right but the exercise platform reports an item unanswered, when deciding whether an edit needs the application at all, or when the same code has to work on both Office and WPS.
---

# 沙盒内 Office Exercise 的自动化完成

## 一句话

**先把训练题的期望值变成可断言的 spec，再改文件，再自己验证，最后交给平台检查。**

顺序反过来的代价是：改一次、点一次平台检查、看一次结果，每次往返几分钟，
而且失败信号只有"这一项 0 分"。

## 用途边界

这个仓库面向**训练题**：为了掌握操作而反复练的题。它省掉的是"同一套机械
操作再手打一遍"，不是"理解题目要什么"。

| | 训练题 | 测评 |
|---|---|---|
| 目的 | 学会怎么做 | 认定你会不会 |
| 重复操作 | 是负担，可以自动化 | 是被测对象，不能代劳 |
| 本仓库 | 适用 | **不适用** |

判断标准一句话：**这道题的结果会被用来认定你的能力吗**——成绩、证书、录用、
监考下的考核。是，就不要用。

### 为什么这不算绕过

自动化的前提是**先把要求写成 spec**，而写 spec 本身就是理解题目：

- 题目说"跨列居中"，你得先知道规则包里带合并范围字段才是真合并；
- 题目说"浅绿，着色 6"，你得先知道那是主题位而不是 RGB；
- 这些判断写不出来，脚本就跑不对，报错还会指错方向。

所以它要求理解，只是不必把理解的结果再用手打十遍。省下的是手指的时间，
不是脑子。

### 操作路径

```
手工做一遍           弄清题意、规则包字段、平台检查的口径
把重复部分写成 spec   这一步就是理解的形式化
本地断言自证         反向确认：我理解的和文件里的一致吗
平台检查            最后确认
同类题目复用         只改 spec，不重写脚本
```

真正沉淀下来的是"怎么把一段要求拆成可验证的断言"——这个能力比记住某个
对话框在哪更有用，也更难被替代。

## 先做判断

按顺序回答四个问题：

1. **期望值从哪来？** 训练题的规则包，不是题目文字描述。题目说"标准色
   浅蓝"，规则包给一个具体的八位色值；题目说"浅绿，着色 6"，规则包给主题位
   ``accent6``。按文字描述猜必错。
2. **需要应用参与吗？** 只是改格式和值 → 直接改 OOXML，不起应用。
   需要重算、需要应用原生语义 → 起 COM。
3. **用哪个引擎？** 盒内有 Microsoft Office 就用它，它是功能超集。只有 WPS
   时用 WPS，代价见下面的差异表。
4. **怎么证明做对了？** 本地断言。平台的检查是最后一道确认，不是发现问题
   的手段。

## 三级手段

| 级别 | 手段 | 何时用 | 代价 |
|---|---|---|---|
| 1 | COM（Office 或 WPS） | 需要语义：重算、样式继承、保存结构 | 起应用 1–3 秒 |
| 2 | 直接改 OOXML | 只改值、字体、边框、底纹 | 无进程，但要自己保结构 |
| 3 | 界面操作 | 前两级都做不到 | 慢且脆 |

**第 1 级不是默认。** 改一个单元格的字体不需要启动 Excel。判断依据是"改的
东西是否需要应用理解语义"——合并单元格、公式重算、样式继承需要；写死一个
字号不需要。

## 一套实现，两组 ProgID

WPS 注册的 COM 服务是 Microsoft Office 对象模型的克隆：

| 组件 | Microsoft | WPS |
|---|---|---|
| 表格 | ``Excel.Application`` | ``KET.Application`` |
| 文字 | ``Word.Application`` | ``KWPS.Application``
| 演示 | ``PowerPoint.Application`` | ``KWPP.Application`` |

本仓库的每一次调用在两者上都能跑，所以只有一个引擎层加一张 ProgID 表。
**不要写第二套 WPS 实现**——它会在一周内分叉，而分叉出的差异里有一半是误判。

### 引擎识别只能看 Path

```
WPS 报:  Name = "Microsoft Excel"   Version = "12.0"
MS  报:  Name = "Microsoft Excel"   Version = "16.0"
```

WPS 把 ``Name`` 报成 Microsoft 的产品名，``Version`` 报成 12.0。用
``Version >= 16`` 判 Office 2019+ 会把一台完全可用的 WPS 判成 Office 2007
而拒绝掉。

```bash
python scripts/engine.py
# excel:
#    ms   ok   C:\Program Files\Microsoft Office\Root\Office16
#    wps  no   无效的类字符串
```

判据只有 ``app.Path`` 含 `Kingsoft`。

### ProgID 必须显式

沙盒里两套都注册时，``Word.Application`` 解析到**宿主的** Microsoft Word
（CLSID `{000209FF-0000-0000-C000-000000000046}`），而 ``KWPS.Application``
才是 WPS（CLSID `{000209FF-0000-4b30-A977-D214852036FF}`）。靠默认 ProgID
碰运气会静默用错程序。

## 引擎差异（实测）

真正的差异只有两处，其余都是被误判成 WPS 缺陷的：

| 差异 | 说明 |
|---|---|
| ``Range.Subtotal`` | WPS 抛 ``RPC_E_SERVERFAULT``，Excel 正常 |
| PowerPoint 保存 | MS 不能 ``Save()``，须 SaveAs 到同后缀临时名再移回；WPS 直接 ``Save()`` 成功 |

**不是差异的（两个引擎一样，别再归因给 WPS）：**

| 现象 | 真相 |
|---|---|
| PPT `AddChart` 失败 | MS PowerPoint 同样失败，是 COM 缺口 |
| PPT 下划线全变单线 | 两个引擎都写 ``u="sng"``，逐值存盘拆 XML 验证过 |
| ``0.00_`` 被拒 | 两个引擎都拒，补空格成 ``0.00_ `` 后都接受 |
| ``-4107`` 报错 | 两个引擎都拒，只是文案不同（WPS「值不在预期范围」，Excel「不能设置属性」） |

这些曾被写成"WPS 功能少"，实际是 COM 层限制，换成 Office 也救不回来。

## 五步工作流

### 1. 解规则包

```bash
python scripts/decode.py "<PACKAGE>" --out spec.json --pretty
```

字段号随平台和组件变化，用 ``--field-map`` 注入命名，不要改脚本里的默认表。

### 2. 改文件

```bash
python scripts/patch_xlsx.py spec.json "<WORKBOOK>" --qid <QID>
python scripts/patch_docx.py spec.json "<DOCUMENT>" --qid <QID>
python scripts/patch_pptx.py spec.json "<DECK>"    --qid <QID>
```

加 ``--engine wps`` 强制走 WPS，``--dry-run` 只走一遍不保存。

### 3. 本地自证

```bash
python scripts/verify.py spec.json "<FILE>" --qid <QID> --component excel
```

全过再往下走。这一步把平台检查从"试错手段"降级为"最后一道确认"。

### 4. 只有需要时才起应用

不起应用的路径：

```bash
python scripts/ooxml.py "<FILE>"    # 先看部件，确认 sharedStrings 在不在
```

### 5. 收尾

改前把原件复制到工作区。不在练习平台目录留脚本、日志、备份。点"提交"
由人确认——检查可以重跑，提交不可逆。

## 硬规则

1. **不要用会重写包结构的库保存作答文件。** ``openpyxl`` 保存会删掉
   ``xl/sharedStrings.xml``（部件 11 → 10）并把字符串改成内联，平台解析
   失败后每一项都报"无作答"，而文件内容是对的。判断方法：拆 zip 看部件表。
2. **跨列居中 ≠ 合并居中。** 以规则包有无合并范围字段为准。只对齐不合并，
   平台会同时报"合并单元格列表"和"水平对齐"两项未作答，而屏幕上文字是
   居中的。
3. **主题色写主题引用，不反推 RGB。** 同一主题名在不同配色方案下解析出不同
   色值，平台比的是主题位。
4. **十六进制颜色与 base64 会互相误判。** 八位十六进制串同时是合法 base64，
   颜色和字体名可以字节完全相同，必须结合字段号判断。
5. **COM 用晚绑定。** ``gencache.EnsureDispatch`` 生成的 Excel 存根签名有误，
   ``HorizontalAlignment`` 任何赋值都失败。
6. **COM 实例用完必释放。** 泄漏会持有文件句柄，下次运行报共享冲突。
7. **Word 样式用内置索引查，不用名字。** 中文版和英文版装的样式名不同，
   ``Styles("Title")`` 和 ``Styles("标题")`` 各自在一半机器上失败，两个引擎
   都是。负值索引（`-1` 正文、`-2` 标题 1、`-63` 标题）处处一致。
8. **Word/PPT 的中文字体要单独设。** 只设 ``Font.Name`` 时中文保持原字体，
   而对话框显示新字体，屏幕上看不出来。
9. **PPT 字号传磅值。** COM 已做百分之一磅换算，再乘 100 会写出
   ``sz="280000"``。
10. **COM 覆盖不到的类型如实报 ``UNSUPPORTED``。** 不要静默成功，也不要
    用近似值蒙过去。
11. **直接改 OOXML 时，属性命名空间两种格式相反。** xlsx 的属性不带命名空间
    （``val``），docx 的带（``w:val``）。搞反会生成 ``ns0:val``——XML 合法、
    能解析、Office 静默忽略。写盘前必须跑前缀断言。
12. **不修改无关文件；不代替人点提交。**

## 资源

| 文件 | 用途 | 读取时机 |
|---|---|---|
| ``references/engine-differences.md`` | 三组件差异表、常量、保存时序、能力缺口 | 写补丁前 |
| ``references/ooxml-track.md`` | 直接改包的边界、命名空间陷阱、结构断言 | 不起应用时 |
| ``references/spec-and-verify.md`` | spec 形状、断言写法、假阴性排查 | 定义期望值时 |
| ``scripts/engine.py`` | 会话、引擎识别、常量、保存时序 | 被其他脚本引用 |
| ``scripts/spec.py`` | 字段映射、范围展开、哨兵归一 | 被其他脚本引用 |
| ``scripts/decode.py`` | 规则包 → spec | 拿到规则包后 |
| ``scripts/patch_*.py`` | spec → 文档 | 落值 |
| ``scripts/verify.py`` | spec 逐条回读 | 落值后 |
| ``scripts/ooxml.py`` | 直接改包，含前缀断言 | 不起应用时 |
| ``scripts/selftest.py`` | COM 轨端到端自测 | 改动引擎层后 |
| ``scripts/selftest_ooxml.py`` | 直接改包轨自测 | 改动 ooxml.py 后 |

## 快速命令

```bash
# 看本机有哪个引擎
python scripts/engine.py

# 解包
python scripts/decode.py "<PACKAGE>" --out spec.json --pretty

# 改 + 自证
python scripts/patch_xlsx.py spec.json "<WORKBOOK>" --qid <QID>
python scripts/verify.py     spec.json "<WORKBOOK>" --qid <QID> --component excel

# 自测
python scripts/selftest.py
python scripts/selftest_ooxml.py
```
