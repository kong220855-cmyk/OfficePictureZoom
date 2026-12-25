# Office Picture Zoom

[简体中文](README.md) · [Download for Windows x64](https://github.com/kong220855-cmyk/OfficePictureZoom/releases/download/v1.2.1/OfficePictureZoom.Setup.exe) · [Release notes](https://github.com/kong220855-cmyk/OfficePictureZoom/releases/tag/v1.2.1)

Double-click a picture in Word to inspect it in a separate window. You can zoom in on a chart label or pan across a screenshot while keeping the page at its original scale. Hold **Shift** while double-clicking to use Word’s usual action.

## Install and use

1. Use 64-bit desktop Microsoft Office on Windows with .NET Framework 4.8. Word was tested on Windows 11 x64 with Office 2024 x64. No Rust installation or administrator access is required.
2. Save your work and close the Office apps you plan to enable. Download the unsigned `OfficePictureZoom.Setup.exe` from [Releases](https://github.com/kong220855-cmyk/OfficePictureZoom/releases). The release includes a SHA-256 checksum.
3. Run the installer, leave **Word** selected and click **应用设置** (Apply settings). Reopen Word and double-click an embedded picture.
4. To remove the add-in, close all affected apps and preview windows, run the installer again and select **全部卸载** (Uninstall all).

| Action | Result |
| --- | --- |
| Mouse wheel | Zoom around the pointer |
| Left-drag | Pan the enlarged image |
| Double-click the preview | Toggle fit and actual size |
| `0` / `1` | Fit / actual pixels |
| `+` / `−` | Zoom in / out |
| `Esc` | Close the preview |

## Compatibility

Word supports single inline and floating pictures, including conventional cropping, rotation and flips. Linked pictures, hyperlinks, equations, OLE objects, grouped shapes, protected views and ambiguous selections are skipped. GIFs show the first frame. SVGs require an embedded fallback image. A preview accepts up to 80 MiB of encoded data, with a bitmap limit of 100 million pixels and 65,535 pixels per side.

Excel and PowerPoint are optional. Excel handles ordinary floating pictures above cells and preserves the default double-click action. PowerPoint supports pictures in editing views. Image extraction was tested in both optional hosts. End-to-end double-click tests covered Word only.

## Architecture and privacy

The [C# add-in](src/Connect.cs) receives Office events. It can read a matching media part from a saved local Word document and [stream it](src/Preview.cs) to a separate [Rust and Win32 viewer](viewer/src/window.rs). The viewer renders an overview first, decodes visible detail once motion settles, and exits when the window closes.

Processing is local. The add-in uses no clipboard, global mouse hook, document macro or background service. PowerPoint exports a temporary PNG and attempts to remove it after reading. Registration applies to the current Windows account.

## Build and test

Use a Windows x64 Rust toolchain with Cargo and a linker, the 64-bit .NET Framework C# compiler, the Office primary interop assemblies and `Extensibility.dll`. Run from the repository root in PowerShell.

```powershell
.\Build.ps1
.\Build.ps1 -Check
.\tests\Measure.ps1
```

The installer is written to `package\OfficePictureZoom.Setup.exe`. The checks use a separate Word instance and temporary documents. The benchmark uses synthetic PNGs. On a single 8200 × 5600 test image, median off-screen zoom redraw time fell from 325.31 ms to 6.23 ms and peak viewer working set from 438.1 MiB to 63.5 MiB. These figures exclude Office, process startup and transport. See the [benchmark report in Chinese](package/性能测试.md).

[Third-party notices](package/ThirdPartyNotices.txt) · [Report an issue](https://github.com/kong220855-cmyk/OfficePictureZoom/issues)
