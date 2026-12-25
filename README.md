# Office Picture Zoom · Office 图片放大

[English](README.en.md) · [下载 Windows x64 安装包](https://github.com/kong220855-cmyk/OfficePictureZoom/releases/download/v1.2.1/OfficePictureZoom.Setup.exe) · [版本说明](https://github.com/kong220855-cmyk/OfficePictureZoom/releases/tag/v1.2.1) · [使用手册](package/使用说明.md)

**双击 Word 里的图片，在独立窗口查看细节。** 比如阅读一份多栏报告时，可以把一张图放大到原始像素查看标注，同时留在原来的页码和文档缩放比例上。按 `Esc` 即可关闭预览。

## 快速开始

1. 确认使用 Windows 上的 **64 位桌面版 Microsoft Office** 和 .NET Framework 4.8。已在 Windows 11 x64 与 Office 2024 x64 上验证 Word。运行插件无需 Rust 或管理员权限。
2. 保存工作并关闭准备启用插件的 Office 应用。从 [Releases](https://github.com/kong220855-cmyk/OfficePictureZoom/releases) 下载并运行 `OfficePictureZoom.Setup.exe`。安装包未经代码签名，可按发布页提供的 SHA-256 核对文件。
3. 保持默认的 **Word** 勾选，点击 **应用设置**。重新打开 Word，双击一张插入文档的普通 PNG 或 JPEG 图片。
4. 想使用 Word 原有的双击操作时，按住 `Shift` 再双击图片。

升级时运行新版安装程序，并保留需要启用的应用。卸载时关闭相关应用与预览窗口，再运行同一程序选择 **全部卸载**。

## 查看图片

| 操作 | 效果 |
| --- | --- |
| 滚动鼠标滚轮 | 以指针所在位置为中心缩放 |
| 放大后按住左键拖动 | 移动画面，查看局部 |
| 双击预览图 | 切换适应窗口与原大 |
| `0` / `1` | 适应窗口 / 按原始像素查看 |
| `+` / `−` | 放大 / 缩小 |
| `Esc` | 关闭当前窗口 |

**Word** 支持单张普通内嵌图和浮动图，包括单独占一段的图片。支持常规裁剪、旋转和翻转。公式、MathType 等 OLE 对象、图表、组合对象、外链图和带超链接的图片留给 Word 处理。

**Excel 和 PowerPoint 可选装**。Excel 支持工作表上的普通浮动图片，保留 Excel 的原双击操作。PowerPoint 支持编辑视图中的普通图片。两个选装组件均验证过取图，完整双击流程尚未验证。

<details>
<summary>图片没有打开，或看起来与 Word 不同？</summary>

- 先在空白文档中插入一张本地 PNG 测试。在 Word 的「文件 → 选项 → 加载项 → 管理 COM 加载项 → 转到」中检查「图片放大 (Office Picture Zoom)」。
- 受保护视图、权限受限的文档、无法唯一匹配的图片会被跳过。请保留现有的 Office 安全设置。
- 支持 PNG、JPEG、BMP、TIFF、静态 GIF 预览和兼容的 EMF、WMF。Word 中 GIF 只看首帧，SVG 依赖文档中的兼容预览图。单图传输上限为 80 MiB，位图最多 1 亿像素，单边最多 65,535 像素。
- 预览使用文档中保留的数据，无法恢复已被 Office 压缩掉的细节。复杂蒙版、艺术效果和非等比拉伸可能与 Word 不同。

</details>

## 运行方式与数据

- [C# 加载项](src/Connect.cs) 接收 Office 事件。对于已保存且未改动的本地 DOCX / DOCM 正文图片，先按标识匹配嵌入资源，再[分块传输](src/WordPackage.cs)。文档有未保存的修改时，读取 Word 当前内容。
- [Rust 预览器](viewer/src/window.rs) 在独立进程中使用 Win32 和 Windows 图像解码器。它先显示整图，滚动停止后再补充可见区域的高分辨率细节。关闭窗口即退出该进程。
- 图片在本地处理。加载项通过管道向预览器传递单张图片和显示参数，无需上传文档或使用剪贴板。PowerPoint 选装组件会临时导出 PNG，读取后尝试删除。
- 插件仅为当前 Windows 账户注册，不写入文档宏，不替换 `Normal.dotm`，无全局鼠标钩子和常驻服务。

## 性能实测

在同一台 Windows 11 x64 电脑上，用一张 8200 × 5600 的合成 PNG 在 1440 × 900 的离屏画布上测试。

| 指标 | v1.1 | v1.2.1 |
| --- | ---: | ---: |
| 首次读取、解码和绘制 | 678.74 ms | 235.53 ms |
| 连续缩放重绘中位数 | 325.31 ms | 6.23 ms |
| 测试进程峰值工作集 | 438.1 MiB | 63.5 MiB |

这些数值只覆盖预览器测试进程。Word 响应、进程启动和传输时间未计入。[完整结果与复测方法](package/性能测试.md)

## 从源码构建

需要 Windows x64、64 位 .NET Framework C# 编译器、Office 主互操作程序集、`Extensibility.dll` 和带链接器的 x64 Rust 工具链。首次编译时 Cargo 按 `Cargo.lock` 下载依赖。在仓库根目录打开 PowerShell。

```powershell
.\Build.ps1           # 生成 package\OfficePictureZoom.Setup.exe
.\Build.ps1 -Check    # 同时运行 Rust 单元测试和独立 Word 实例中的集成检查
.\tests\Measure.ps1   # 使用合成图片复测预览器
```

插件与安装器的版本为 1.2.1，沿用 1.2.0 版 Rust 预览器。构建不会自动注册加载项。详见[构建说明](package/使用说明.md)、[更新记录](CHANGELOG.md)和[第三方组件声明](package/ThirdPartyNotices.txt)。

遇到问题可在 [Issues](https://github.com/kong220855-cmyk/OfficePictureZoom/issues) 提供 Office 版本和位数、文档格式、图片类型与复现步骤。请用可分享的示例文件复现，避免附上私人文档。
