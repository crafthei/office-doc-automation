# 引擎差异

实测环境：Microsoft 365 16.0.20625.20174；WPS Office 教育版 12.1.0.16250；
Python 3.13 + pywin32。三组件全部实测。

## 为什么主轨是 Microsoft Office

不是因为 WPS 功能少——下面会看到，多数"WPS 功能少"是误判。理由只有两条：

1. 它是 WPS 的功能超集。有些功能 WPS 新版本已移除，Office 还能做；Office
   产出的文件 WPS 平台的检查照样能读。
2. 保存的结构是原生的。``xl/sharedStrings.xml`` 完整保留。

代价是起应用 1–3 秒，由 ``engine.session()` 摊到整批文件上。

## 绑定方式：必须晚绑定

```python
app = win32.Dispatch("Excel.Application")                 # 对
app = win32.gencache.EnsureDispatch("Excel.Application")  # 错
```

``EnsureDispatch`` 生成的类型库缓存里，Excel 存根把
``HorizontalAlignment`` 的签名声明错了，导致**任何**赋值都抛"不能设置类
Range 的 HorizontalAlignment 属性"。清 ``gen_py`` 缓存也救不回来，因为它会
重新生成同样的错存根。

这里也不需要早绑定：常量都在 ``engine.py`` 的表里。

## 三个组件的差异

### 字号

| 组件 | 传值 | 落盘 |
|---|---|---|
| Excel | 磅值 `18` | ``<sz val="18"/>`` |
| Word | 磅值 `16` | ``w:sz val="32"``（半磅，COM 已换算） |
| PowerPoint | 磅值 `18` | ``sz="1800"``（百分之一磅，COM 已换算） |

**一律传磅值。** COM 层已经做了各自的换算。给 PowerPoint 再乘 100 会写出
``sz="280000"``，实测渲染成天文数字。

Word 的规则包用半磅计数（``F8="28"`` 表示 14pt），所以 ``patch_docx.py``
里有一次显式 ``/2``。这是规则包的约定，不是 COM 的。

### 颜色

编码一致：``B*65536 + G*256 + R``。传 ``"0070C0"`` 要变成 ``0xC07000``。

```python
rgb_int("0070C0")        # -> 0xC07000
hex_from_int(0xC07000)   # -> "0070C0"
```

访问路径不同：

| 组件 | 写法 |
|---|---|
| Excel | ``Range.Font.Color = v`` |
| Word | ``Range.Font.Color = v`` |
| PowerPoint | ``Range.Font.Color.RGB = v`` |

PowerPoint 少了 ``.RGB`` 会静默失败或抛错，取决于版本。

### 中文字体

| 组件 | 写法 |
|---|---|
| Excel | ``Font.Name = "微软雅黑"``，一个属性够 |
| Word | ``Font.NameFarEast`` + ``Font.NameAscii``，两个都要设 |
| PowerPoint | ``Font.NameFarEast`` + ``Font.NameAscii``，同上 |

Word/PPT 只设 ``Name`` 时，中文保持原字体而对话框显示新字体——屏幕上看不
出来，拆 XML 看 ``w:eastAsia`` 才露馅。回读 ``Font.Name`` 也验证不到。

### 对齐常量

Excel 水平对齐（``XlHAlign``）：

| 名称 | 值 |
|---|---|
| left | -4131 |
| center | -4108 |
| right | -4152 |
| **centerContinuous** | **7** |
| justify | -4130 |

**`centerContinuous` 是 7，不是 -4107。** `-4107` 是 `xlVAlignBottom`，赋给
``HorizontalAlignment`` 会被拒。这个坑值得单独记：两个数字都在枚举表里，
看起来都像"居中"，错用时报的是范围错误而不是取值范围错误。

Excel 垂直对齐：top -4160、center -4108、bottom -4107。

Word 对齐：left/center/right/justify = 0/1/2/3。
PPT 对齐：1/2/3/4。三者不通用。

### 数字格式

Excel 用 ``NumberFormat``，但规则包里的格式码可能不合法：

- ``0.00_`` —— 末尾下划线是填充符，必须跟一个填充字符。两个引擎都拒收，
  WPS 抛 ``0x8FE30006``，Excel 报"不能设置 NumberFormat"。补一个空格即可
  （``0.00_ ``），语义不变。
- 其余照抄。``0.000%``、``yyyy-mm-dd``、``0.00E+00``、会计格式都直接用。

### 合并与跨列居中

最容易混的一对：

| 题目文字 | 规则包 | 做法 |
|---|---|---|
| 跨列居中 | 无合并范围，对齐=`centerContinuous` | 每个单元格设 ``HorizontalAlignment = 7``，**不合并** |
| 合并居中 | 有合并范围 `A1:K1` | ``Range("A1:K1").Merge()`` + 对齐 |

有合并范围时只做对齐不合并，平台会同时报"合并单元格列表"和"水平对齐"两项
未作答——屏幕上文字是居中的，所以这个错误很难靠肉眼发现。

对合并区域内的单个单元格设对齐会抛错，必须对整段区域一次性设。

### Word 样式查找

| 查找方式 | MS Word | WPS Writer |
|---|---|---|
| ``Styles("Title")`` | 失败 | 失败 |
| ``Styles("Normal")`` | 失败 | 失败 |
| ``Styles("标题")`` | 成功 | 成功 |
| ``Styles(-63)`` | 成功 → 标题 | 成功 → 标题 |
| ``Styles(-1)`` | 成功 → 正文 | 成功 → 正文 |

英文名在两个引擎上都失败，因为中文版装的是本地化样式名。**负值内置索引处处
一致且与语言无关**，应作首选。

内置索引对照：

| 索引 | 样式 |
|---|---|
| -1 | 正文 / Normal |
| -2 | 标题 1 / Heading 1 |
| -3 | 标题 2 / Heading 2 |
| -35 | 题注 / Caption |
| -63 | 标题 / Title |
| -74 | 信息标题 / Subtitle |

### PowerPoint 的两个限制

**下划线样式设不了。** ``Font.Underline`` 接受 1–5 任意值，**一律写
``u="sng"``。逐值单独保存后拆 XML 验证，五个值全是单线。**MS PowerPoint
行为完全相同**，不是 WPS 的问题。所以 ``patch_pptx.py`` 报
``UNSUPPORTED``，而不是把单线当双线蒙过去。

**图表插不了。** ``Shapes.AddChart`` 和 ``AddChart2`` 在两个引擎上都
`E_FAIL`，新演示文稿和已有文件都一样。图表得从别处来。

### PowerPoint 的保存

| 引擎 | 方式 |
|---|---|
| MS PowerPoint | 打开的文件不能 ``Save()``，报"正在使用中"。须 SaveAs 到保留 ``.pptx`` 后缀的临时名 → Close → 移回 |
| WPS Presentation | ``Save()`` 直接成功 |

临时名换成 `.saving` 会被 MS 拒收——它不认这个扩展名。

## 字体回读的假阴性

**现象**：XML 里每个 run 都是 `黑体`，但
``Paragraphs(1).Range.Font.NameFarEast`` 回读空字符串。

**归因**：段末标记的字体是独立的，存在 ``w:pPr/w:rPr``。没有它时该标记继承
文档默认字体，于是整段范围字体不一致，范围级聚合返回空。

| 文件 | WPS 范围级 | Word 范围级 |
|---|---|---|
| 只改正文 run | 空 | `黑体` |
| 正文 run + `pPr/rPr` | `黑体` | `黑体` |

**后果**：用范围级回读做断言，Word 恰好容忍、WPS 不容忍，同一个断言在两轨上
结论不同，而文件其实都对。

**做法**：验证时逐 run 读，或写入时同步设段末标记。不能只信范围级回读。

## 进程管理

```python
with engine.session("excel") as app:        # 一次实例
    for path in paths:                      # 服务整批文件
        with engine.document("excel", path, app=app) as wb:
            ...
# finally 里必 Quit + 释放
```

- 泄漏的实例会一直持有文件句柄，下一次运行报共享冲突，看起来像权限问题。
- 不要在用户已打开的共享实例上调 ``Quit()``。
- Word 打开后从未编辑时 ``Save()`` 是空操作，保存前先置 ``Saved = False``。
- 一个挂起的 COM 调用会堵死整个线程。

## 覆盖不到的部分

以下用 COM 做不稳，需要界面操作或接受不完美：

- SmartArt（``AddSmartArt`` 不报错但什么都不加）
- 3D 模型、OLE 嵌入对象
- Word 脚注插入的编号格式（``decimalEnclosedCircleChinese``）
- 水印的文字效果（纹理、字体、版式）
- PowerPoint 下划线样式（两引擎均不可设）
- PowerPoint 图表插入（两引擎均失败）
- 精确到"段前 0.5 行"这类以行为单位的间距（COM 用磅）
- Excel ``Subtotal`` 在 WPS 上（`RPC_E_SERVERFAULT`）

判断方法：先按 spec 跑，看 ``UNSUPPORTED`` 计数和失败清单，集中在上表就转
人工补。
