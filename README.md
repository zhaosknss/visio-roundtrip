# Visio Roundtrip

[English](README.en.md) · [MIT](LICENSE)

把新版 Visio 图纸批量另存为旧版 `.vsd`，自动重新打开，比较页数、文字、形状和逐页预览。发现差异时保留对照文件，方便定位哪一页出了问题。全部在本机运行，原图和输出分开保存。

| 想做什么 | 运行环境 | 能检查什么 |
| --- | --- | --- |
| 检查 VSDX 文件结构 | Python 3.10+ | 压缩包、XML、内容类型、文档关系、页面引用 |
| 将简单 VSDX 重建为 VDX | Python 3.10+ | 形状 ID、文字内容和几何节数量 |
| 批量另存为 VSD 或 VSDX | Windows PowerShell 5.1 和桌面 Visio | 另存后重开，核对对象结构和每页 PNG |
| 先重建 VDX，再转 VSD 或 VSDX | 上述两套环境 | 从中间 VDX 开始做原生对比 |

**没有安装 Visio 也能运行前两项。** VDX 是 XML 图纸。需要二进制 VSD 时，必须走桌面 Visio 转存。

## 一分钟试用

下载仓库并解压，在根目录打开终端。Python 部分只用标准库。下面三条命令生成一张有两个中英文文本框的示例图，检查结构，另存为 VDX。

```sh
python examples/make_sample.py
python scripts/visio_checks.py sample.vsdx
python scripts/visio_rebuild_vdx.py sample.vsdx sample.vdx
```

看到 `1 linked page(s)` 和 `Saved sample.vdx (XML checks only)` 即完成。只想检查文件时，第二条命令可以接多个文件名。结构检查不会启动 Visio，不能证明图纸在特定版本中显示正确。

## 用 Visio 批量转旧版

先启动桌面 Visio，完成启动提示，保持空窗口。使用 **Windows PowerShell 5.1**（`powershell.exe`），在仓库根目录运行。每次输出到新目录。请只处理可信的本地文件，转换期间不要打开其他图纸。

```powershell
# 单张
.\scripts\export_visio.ps1 -Source .\drawing.vsdx -OutputDir .\out\legacy -Format vsd

# 一个文件夹里的多张图
$files = (Get-ChildItem -LiteralPath .\input -File -Filter '*.vsdx').FullName
.\scripts\export_visio.ps1 -Source $files -OutputDir .\out\batch -Format vsd

# 旧版转新版
.\scripts\export_visio.ps1 -Source .\old.vsd -OutputDir .\out\modern -Format vsdx
```

输入支持 `.vsd`、`.vdx`、`.vsdx`。批量输入的文件主名必须互不相同。已有输出目录会被拒绝。发生错误时查看输出目录下的 `_check`，不要将其中的临时图纸当成已验证结果。

### 转换后怎么核对

以 `drawing.vsdx` 转旧版为例，全部输入通过检查后，输出目录顶层才会出现 `drawing.vsd`。

| 文件 | 用途 |
| --- | --- |
| `_check/drawing-p1-before.png` | 另存前第一页的渲染 |
| `_check/drawing-p1.png` | 重新打开后第一页的渲染 |
| `_check/drawing.json` | 输入、输出的 SHA-256，原生转换另记版本、页数、对象数和渲染结果 |

脚本逐页比较页面名称与尺寸、分组层级、形状类型、文字、位置、宽高与角度。两次 PNG 的文件字节必须一致，渲染环境变化也可能触发差异。检查不覆盖所有公式、行为或旧版兼容性。需要支持特定版本时，请在目标版本中实际打开、改字并保存副本。

## 简单矢量图打不开时

若绘图程序生成的单页 VSDX 无法直接打开，可选用 `-RebuildXml` 先重建 VDX。

```powershell
.\scripts\export_visio.ps1 -Source .\drawing.vsdx -OutputDir .\out\rebuilt -Format vsd -RebuildXml
```

重建适合直接写明样式和几何的线段、多边形、椭圆、分组和普通文字。母版、多页、连接关系、嵌入物、复杂曲线与主题继承不在支持范围内。部分输入会直接拒绝，部分属性可能丢失。**重建后要再与原始参考图对照**，原生检查只比较 VDX 和另存结果。

批量只输出 XML 时可以用 `-Format vdx`。可用 `-Python` 指定解释器。此时报告中 `check` 为 `xml-only`，不会生成原生渲染。

## 测试

```sh
python -B -m unittest discover -s tests -v
```

测试使用合成文件。安装 PowerShell 时同时测试批量脚本的离线路径。桌面 Visio 的原生回开验证在实际转换时执行。
