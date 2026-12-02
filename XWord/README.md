# XWord

用数据填充 Word（docx）模板的小型模板引擎，纯托管实现，不依赖 Office / COM / Interop，
可以在服务端、Windows 服务或 Linux（netstandard2.0）上跑。

- 目标框架：`net452`、`netstandard2.0`
- 语言版本：C# 7.3
- 依赖：`DocumentFormat.OpenXml` 3.5.1
- 命名空间：`XAll.XWord`
- 入口：`WordTemplate`

## 快速开始

```csharp
using XAll.XWord;

var data = new
{
    Title = "2026 年度报告",
    User = new { Name = "张三" },
    Amount = 1234.5m,
    Date = new DateTime(2026, 12, 2),
    Photo = new XWordPicture(@"D:\logo.png"),
    Items = new[]
    {
        new { Name = "苹果", Qty = 3 },
        new { Name = "香蕉", Qty = 5 }
    }
};

// 直接得到字节（适合 Web 接口返回文件流）
byte[] docx = WordTemplate.Render(File.ReadAllBytes("template.docx"), data);

// 或者写文件
WordTemplate.SaveAsByTemplate("out.docx", "template.docx", data);
```

## 标签语法

### 1. 文本标签

```
{{Title}}
{{User.Name}}
```

- 键名大小写不敏感。
- 多级键用 `.` 连接，字典和 POCO / 匿名对象的属性、字段都能取。
- Word 经常把一个 `{{Title}}` 拆到多个 `<w:r>/<w:t>` 里（编辑过、拼写检查后尤其常见），
  引擎会先把整段文字拼起来再定位标签，只合并标签命中的那几个 run，
  标签之外的加粗、字号、颜色、字体都保持不变。

### 2. 格式后缀

```
{{Amount:N2}}          -> 1,234.50
{{Date:yyyy/MM/dd}}    -> 2026/12/02
{{Count:#,0}}          -> 1,235
```

冒号后面是标准的 .NET 格式字符串，走当前区域性（`CultureInfo.CurrentCulture`）。
值本身是字符串时原样输出，不会二次格式化。

### 3. 表格行循环

在表格的一行里写列表字段：

| 名称 | 数量 |
| --- | --- |
| `{{Items.Name}}` | `{{Items.Qty}}` |

数据里给 `Items` 一个列表，这一行会按列表长度复制，每份用当前元素填充：

- 行高、单元格底纹、边框、字体等由 `CloneNode(true)` 整行复制，样式原样保留。
- 列表为空时模板行会被删掉，成品里不会残留 `{{...}}`。
- `Items` 是单个对象（不是列表）时，不复制行，直接填这一行。
- 行内标签也可以带格式后缀，例如 `{{Items.Amount:N2}}`。

### 4. 图片

模板里单独放一个段落，内容只有 `{{Photo}}`：

```
{{Photo}}
```

数据里给 `XWordPicture`，渲染时整段文字会被换成一张内联图片（Inline Drawing），
段落自身的对齐、缩进（`w:pPr`）保留。

```csharp
new XWordPicture(@"D:\logo.png");              // 从文件读
new XWordPicture(byteArray);                   // 从字节读（Bytes 优先）
new XWordPicture(bytes) { WidthEmu = 1828800, HeightEmu = 1371600 };  // 可选尺寸
```

默认显示尺寸 2in × 1.5in（1828800 × 1371600 EMU），1 英寸 = 914400 EMU。
图片类型按文件头识别（PNG / JPEG / GIF / BMP），识别不了按 JPEG 处理。

注意：只有「段落文字去掉首尾空格后正好是一个标签」时才会替换成图片；
`{{Photo}}` 前后还有别的文字就按普通文本处理。

### 5. 页眉 / 页脚

页眉、页脚是独立的 part，引擎会单独扫一遍，文本标签、表格循环、图片都同样生效。

### 6. 取值规则

| 数据 | `{{X}}` 输出 |
| --- | --- |
| `null` | 空字符串 |
| `bool` | `true` / `false` |
| `DateTime`（无格式） | `yyyy-MM-dd HH:mm:ss` |
| `IFormattable`（无格式） | 默认 `ToString(null, CurrentCulture)` |
| 其他 | `Convert.ToString(value, CurrentCulture)` |

标签取不到值时输出空字符串，标签本身会被清掉；分辨率较低的写法（如 `{{User}}` 直接输出对象）
不在支持范围内，请把路径写到最终标量。

## API

```csharp
public static class WordTemplate
{
    byte[] Render(byte[] template, object data);
    byte[] Render(byte[] template, IDictionary<string, object> data);
    void SaveAsByTemplate(string outputPath, string templatePath, object data);
}
```

辅助类型：

- `XWordPicture`：图片值，`Path` / `Bytes` 二选一，可选 `WidthEmu` / `HeightEmu`。
- `ValueResolver`：取值与作用域派生（表格行用），可单独用来做标签解析。
- `TagFormat`：`key:format` 的拆分与格式化。

## 处理顺序

每个 part 内固定按这个顺序处理：

1. 图片占位（会整段替换掉文字）
2. 表格行循环（复制行）
3. 文本标签（兜底扫全篇）

## 限制

- 不支持条件判断（`{{#if}}`）、公式、循环嵌套（一个表格行里混多个列表键只会取第一个）。
- 不支持嵌套表格的行循环：嵌套表格的行由其自己的 `Table` 处理，外层行复制时会整体带走。
- 值里的 `\n` 不会变成 Word 换行，需要换行请在模板里拆成多个段落。
- 不处理内容控件（`w:sdt`）里跨多个段落的标签、文本框之间的标签。
- 不会清理悬空图片部件；模板里被替换掉的占位文字不会留下空 run 的格式问题，但中间 run 会被清成空串
  （保留空 run 是为了不丢失格式定义，Word 会忽略它）。
- 保留标签以外的格式，但不做「标签内部分加粗」这类富文本解析。
- 输出不做 schema 修复，只做填充；测试里有 `OpenXmlValidator` 校验用例兜底。

## 目录结构

```
XWord/
  XWord.sln
  LICENSE
  README.md
  src/XWord/
    XWord.csproj
    WordTemplate.cs      # 入口
    ValueResolver.cs     # 取值 / 作用域 / 格式
    TextFiller.cs        # 段落文本（跨 run）
    TableFiller.cs       # 表格行循环
    PictureFiller.cs     # 图片（Inline Drawing）
    XWordPicture.cs      # 图片值
  tests/XWord.Tests/
    XWord.Tests.csproj
    Program.cs           # 测试运行器（[PASS]/[FAIL]，返回退出码）
    DocxBuilder.cs       # 测试用 docx 生成/读取
    Tests.cs             # 各项断言
    ValidationTests.cs   # OpenXmlValidator 校验
```

## 构建与测试

```powershell
cd D:\develop\XALL\XWord
dotnet build XWord.sln -v q --nologo
& "D:\develop\XALL\XWord\tests\XWord.Tests\bin\Debug\net452\XWord.Tests.exe"
```

退出码 0 表示全部通过。

## License

MIT，见 [LICENSE](LICENSE)。
