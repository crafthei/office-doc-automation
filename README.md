# office-doc-automation

在 Sandboxie 沙盒内自动化完成 Office 文档**训练题**：把 docx / xlsx / pptx
改成规则包要求的样子，改完在本地逐条断言，再交给练习平台检查。

## 用途边界

面向**训练题**——为了掌握操作而反复练的题。省掉的是"同一套机械操作再手打
一遍"，不是"理解题目要什么"。

| | 训练题 | 测评 |
|---|---|---|
| 目的 | 学会怎么做 | 认定你会不会 |
| 重复操作 | 是负担，可以自动化 | 是被测对象，不能代劳 |
| 本仓库 | 适用 | **不适用** |

判断标准一句话：**这道题的结果会被用来认定你的能力吗**——成绩、证书、录用、
监考下的考核。是，就不要用。

这不是一句免责声明，而是设计约束：自动化的前提是先把要求写成 spec，而写
spec 要求你理解题目。见下面的[操作路径](#操作路径)。

## 这个仓库解决什么

这类训练题的难点不在"怎么改一个单元格的字体"，而在两件事：

1. **期望值是什么。** 题目说"标准色浅蓝"，平台要的是一个具体的八位色值；
   题目说"浅绿，着色 6"，平台要的是主题位 ``accent6``。按题目文字猜必错。
2. **改完之后怎么知道做对了。** 点平台检查等反馈，回来的只有"这一项 0 分"。

本仓库把这两件事都提前：规则包解成 spec，改完在本地逐条断言。平台检查从
"发现 bug 的手段"降级为"最后一道确认"。

## 操作路径

```
手工做一遍           弄清题意、规则包字段、平台检查的口径
把重复部分写成 spec   这一步就是理解的形式化
本地断言自证         反向确认：我理解的和文件里的一致吗
平台检查            最后确认
同类题目复用         只改 spec，不重写脚本
```

第一遍手工做是必要的：不知道平台按什么口径判定，spec 写出来也是错的。

**为什么这不算绕过。** 写 spec 本身就是理解：题目说"跨列居中"，你得先知道
规则包里带合并范围字段才是真合并；题目说"浅绿，着色 6"，你得先知道那是主题
位而不是 RGB。这些判断写不出来，脚本就跑不对，而且报错会指错方向。省下的
是手指的时间，不是脑子。

真正沉淀下来的是"怎么把一段要求拆成可验证的断言"——这个能力比记住某个对话框
在哪更有用，也更难被替代。

## 一套实现，两组 ProgID

WPS 注册的 COM 服务是 Microsoft Office 对象模型的克隆：

| 组件 | Microsoft | WPS |
|---|---|---|
| 表格 | ``Excel.Application`` | ``KET.Application`` |
| 文字 | ``Word.Application`` | ``KWPS.Application`` |
| 演示 | ``PowerPoint.Application`` | ``KWPP.Application`` |

把 ``engine.py`` 里的 ProgID 表换一组，其余代码一行不改就能跑 WPS——这是
实测的，不是推断的。

所以这里**没有** ``wps_engine.py``。写第二套实现会在一周内分叉，而分叉出的
差异里有一半是误判。真正的差异只有两处（``Subtotal``、PPT 保存时序），
用能力开关表达。

## 三级手段

| 级别 | 手段 | 何时用 | 代价 |
|---|---|---|---|
| 1 | COM（Office 或 WPS） | 需要重算、样式继承、原生保存 | 起应用 1–3 秒 |
| 2 | 直接改 OOXML | 只改值、字体、边框、底纹 | 无进程 |
| 3 | 界面操作 | 前两级都做不到 | 慢且脆 |

**第 1 级不是默认。** 改一个字号不需要启动 Excel。判断依据是"改完之后应用
是否需要重新计算才能得到正确结果"。

## 引擎识别只能看 Path

```
WPS 报:  Name = "Microsoft Excel"   Version = "12.0"
MS  报:  Name = "Microsoft Excel"   Version = "16.0"
```

WPS 把 ``Name`` 报成 Microsoft 的产品名，``Version`` 报成 12.0。用
``Version >= 16`` 判 Office 2019+，会把一台完全可用的 WPS 判成 Office 2007
而拒绝掉。

```bash
python scripts/engine.py
# excel:
#    ms   ok   C:\Program Files\Microsoft Office\Root\Office16
#    wps  no   无效的类字符串
```

## 用法

```bash
# 1. 看本机有哪个引擎
python scripts/engine.py

# 2. 解规则包
python scripts/decode.py "<PACKAGE>" --out spec.json --pretty

# 3. 改文件
python scripts/patch_xlsx.py spec.json "<WORKBOOK>" --qid <QID>
python scripts/patch_docx.py spec.json "<DOCUMENT>" --qid <QID>
python scripts/patch_pptx.py spec.json "<DECK>"     --qid <QID>

# 4. 本地自证
python scripts/verify.py spec.json "<FILE>" --qid <QID> --component excel
```

加 ``--engine wps`` 强制走 WPS，``--dry-run` 只走一遍不保存。

## 设计取舍

**为什么不做统一的"文档对象模型"。** 三个组件的对象模型差异不是噪音，是任务
本身：Word 的中英文字体是两个槽、PPT 的字号是百分之一磅、Excel 的跨列居中
不是合并。抽象掉这些差异，等于把最容易丢分的地方藏起来。所以三个
``patch_*.py`` 各自独立，共享的只有引擎层和 spec 层。

**为什么字段表只有一份。** 旧做法是补丁和验证各抄一份，注释写"靠共享的 spec
保持同步"。那不是机制，是愿望：某天一份加了字段，另一份静默地验证错误的东西
并报成功。现在 ``spec.py`` 一份，两边 import。

**为什么自测要生成 fixture 而不是放进训练题原件。** 一个专门讲"怎么改文档"
的仓库不该积累别人的题目文件。运行时生成，顺带把"依赖一个能用的引擎"这件事
摆到明面上。

**为什么自测必须有反向对照。** 一个永远通过的断言等于没有断言。自测里故意改坏
一个值，确认验证器报错；这一条不过，前面所有绿色结果都不可信。

## 已知限制

- Windows 专用（COM 与 Sandboxie 均如此）。
- PowerPoint 下划线和图表在**两个引擎上都**设不了，如实报 ``UNSUPPORTED``。
- Excel ``Subtotal`` 在 WPS 上抛 ``RPC_E_SERVERFAULT``，需绕开或换引擎。
- 直接改包只覆盖值、字体、边框、底纹、对齐；几何重排与公式重算要走 COM。

## 与沙盒的关系

若文档在 Sandboxie 盒内、而 WPS 只在盒内注册，宿主 ``Dispatch` 会报"无效的
类字符串"。这不是权限问题，是注册位置问题——需要把执行送进盒内。

那件事属于另一层，见 [`sandbox-passthrough`](../sandbox-passthrough/)。两者正交配合：

```
定位真实路径（sandbox-passthrough）
        ↓
按格式改文件（本仓库）
        ↓
需要盒内引擎时，把脚本送进盒内执行（sandbox-passthrough）
```

## 依赖

| 依赖 | 用途 | 缺失时 |
|---|---|---|
| Python 3.10+ | 全部脚本 | — |
| `pywin32` | COM 轨 | `engine.py` 明确报错并给安装命令 |
| `lxml` | 直接改包轨 | 只有 `ooxml.py` 需要 |
| Microsoft Office 或 WPS Office | COM 轨 | 直接改包轨仍然可用 |
| 7-Zip / NanaZip | 解 CAB 规则包 | 目录形态的规则包不需要 |

```bash
python -m pip install pywin32 lxml
```

## 自测

```bash
python scripts/selftest.py          # COM 轨：建 fixture → 改 → 验 → 查部件
python scripts/selftest_ooxml.py    # 直接改包轨：改 → 查结构 → 确认断言会抛
```

两个都应以 ``FAIL 0`` 结束。它们都不依赖任何预置文件。

## License

Apache License 2.0. See [LICENSE](LICENSE).

Copyright 2026 The office-doc-automation Authors.
