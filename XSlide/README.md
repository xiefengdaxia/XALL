# XSlide

> .NET 的 PowerPoint（pptx）模板引擎，**不依赖 Office / COM / Interop**，可在 Windows / Linux / Mac 上跑。
> 目标框架：`net452`（.NET Framework 4.5.2）与 `netstandard2.0`。

实现思路参考 MiniWord：模板就是最终稿，只在 Open XML 包上做「XML 手术」，不重排版面，所以样式 100% 保留、速度在毫秒级。

## 安装

```bash
dotnet add package XSlide
```

或直接把 `src/XSlide` 加到解决方案里引用。

## 快速开始

```csharp
using XAll.XSlide;

var data = new
{
    Title = "2026 年度经营报告",
    User = new { Name = "张三" },
    Amount = 1234567.89m,
    Date = new DateTime(2026, 12, 2),
    Items = new[]
    {
        new { Name = "华东", Qty = 120 },
        new { Name = "华南", Qty = 98 }
    },
    Photo = new XSlidePicture(@"logo.png")
};

SlideTemplate.SaveAsByTemplate("out.pptx", "template.pptx", data);
```

也可以拿到字节，直接返回给 HTTP：

```csharp
byte[] pptx = SlideTemplate.Render(File.ReadAllBytes("template.pptx"), data);
```

## 模板语法

| 写法 | 作用 |
|---|---|
| `{{Title}}` | 文本替换；标签被 PowerPoint 拆到多个 run 也能拼回来 |
| `{{User.Name}}` | 多级路径，支持 `IDictionary`、POCO、匿名对象 |
| `{{Amount:N2}}` | 任意 `IFormattable` 格式 |
| `{{Date:yyyy/MM/dd}}` | 日期格式（默认 `yyyy-MM-dd HH:mm:ss`） |
| `{{Items.Name}}`（表格行内） | 行循环：按 `Items` 列表复制整行，保留行/单元格格式 |
| `{{Photo}}`（一个形状里只有这个标签） | 把该形状换成图片（同位置、同尺寸） |

### 按数据复制幻灯片

模板里第 2 页是「一页一条数据」的版式，里面写 `{{item.Name}}`、`{{item.Qty}}`：

```csharp
var options = new SlideRenderOptions
{
    RepeatSlideIndex = 2,   // 从 1 开始
    RepeatKey = "items"     // 数据里的列表键
};

SlideTemplate.SaveAsByTemplate("out.pptx", "template.pptx", new
{
    Title = "月报",
    items = new[] { new { Name = "一月", Qty = 10 }, new { Name = "二月", Qty = 20 } }
}, options);
```

渲染时会复制该页 N 次、分别填充，然后删掉模板页本身（`RemoveTemplateSlide = false` 可保留）。
列表元素是字典/POCO 时，字段也会平铺到根上，所以 `{{Name}}` 同样能用。

## 数据值类型

| 类型 | 行为 |
|---|---|
| `string` / 基础类型 | `ToString()` |
| `DateTime` | 默认 `yyyy-MM-dd HH:mm:ss` |
| `XSlidePicture` | 形状换成图片（PNG/JPEG/GIF/BMP 自动识别） |
| `IEnumerable`（表格里） | 行循环 |
| `null` | 输出空串 |

## 已知限制

- **不做版式计算**：只填充模板里已有的内容，不生成新图表/SmartArt/动画。
- 图片替换要求该形状的文字**只有**一个 `{{...}}` 标签。
- 表格行循环里，同一行最多识别两个不同前缀的列表（与 MiniWord 一致）。
- 模板必须是 PowerPoint 正常保存的 pptx；测试项目里的最小模板只用于单元测试。
- 复制幻灯片会带上图片关系；图表（chart part）暂不复制。

## 测试

```bash
dotnet build XSlide.sln
& "tests\XSlide.Tests\bin\Debug\net452\XSlide.Tests.exe"
```

覆盖：跨 run 文本、嵌套键、格式化、POCO、表格行循环、空列表、图片替换、幻灯片复制、文件输出。

## 示例：生成一个真正的 pptx

`samples/templates/template.pptx` 是用 PowerPoint 做的真模板（4 页：封面 / 表格 / 图片 / 复制页），
`samples/make-template.ps1` 是作者侧重做模板的脚本（需要本机装 PowerPoint，运行时不依赖 Office）。

```powershell
dotnet build XSlide.sln -v q
& "samples\XSlide.Samples\bin\Debug\net452\XSlide.Samples.exe"
```

产物：`samples/output/report.pptx`，6 页（封面 + 表格 3 行 + 图片页 + 复制页 3 页），
可直接用 PowerPoint 打开；`samples/output/preview/*.PNG` 是导出的预览图。

> 单元测试里的模板是用 Open XML SDK 现场搭的最小包（只为断言结构），不是给 PowerPoint 打开的。

## License

MIT
