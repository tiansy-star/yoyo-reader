![yoyo reader · 在文档旁，留一页给自己。WPS 文字与 Microsoft Office 桌面侧栏阅读器，作者 Mike T](assets/banner.png)

**yoyo reader** 把电子书放在文档右边。左边写周报，右边读一本书。合上侧栏，下次打开同一份书，就能从上次读到的段落继续。

## 下载 · 1.4.3 联合测试版 03

按电脑系统选一行。只用 WPS 也可以安装，无需另外安装 Office。

| 系统 | 安装包 | 第一次用 | 详细手册 |
| --- | --- | --- | --- |
| Windows 10 / 11 | **[下载 Windows 版 · 5.3 MB](https://github.com/tiansy-star/yoyo-reader/releases/download/v1.4.3-preview.03/yoyo-reader-1.4.3-preview.03-Windows.zip)** | [一张图上手](docs/Windows.jpg) | [PDF · 8 页](docs/Windows.pdf) |
| Mac | **[下载 Mac 版 · 7.5 MB](https://github.com/tiansy-star/yoyo-reader/releases/download/v1.4.3-preview.03/yoyo-reader-1.4.3-preview.03-Mac.zip)** | [一张图上手](docs/Mac.jpg) | [PDF · 9 页](docs/Mac.pdf) |

> **测试范围**　Mac 已验证 WPS 文字和 Office 侧栏预览间的续读。Windows 经过模拟测试，Windows 真机与实际 Microsoft Office 加载仍待验证。请在允许安装加载项的设备上试用。

[下载 32 秒宣传片 · MP4](https://github.com/tiansy-star/yoyo-reader/releases/download/v1.4.3-preview.03/yoyo-reader-03.mp4)　 ·　 [查看本版更新](https://github.com/tiansy-star/yoyo-reader/releases/tag/v1.4.3-preview.03)　 ·　 [文件校验值](https://github.com/tiansy-star/yoyo-reader/releases/download/v1.4.3-preview.03/SHA256SUMS.txt)

## 在侧栏里读一本书

| 操作演示 | 书签与续读 | 自定义排版 |
| :---: | :---: | :---: |
| [![演示动图，点击下载完整宣传片](assets/preview.gif)](https://github.com/tiansy-star/yoyo-reader/releases/download/v1.4.3-preview.03/yoyo-reader-03.mp4) | ![试读书第二章、第三章的两枚书签及本机共享状态](assets/marks.png) | ![隐蔽模式，上下是笔记，中间墨绿色是小说](assets/full.png) |

- **打开自己的书**　支持 EPUB、TXT、DOCX、Markdown 和文字版 PDF，单个文件最大 150 MB。点「目录」选章节，也能搜正文。
- **让文字适应侧栏**　拖宽侧栏或调整字号，内容自动重新分页。点进侧栏后，用 ← → 翻页，按 Esc 收起。
- **换软件继续读**　同一台电脑、同一用户，在已接入的两款软件里选同一份书，进度与书签可以共享。两边都开着时，点「书签 → 刷新进度」。
- **让小说嵌在两段笔记中**　点「··· → 排版设置」，粘贴工作文字。默认自动拆分，也可以指定插入位置、调整文字区高度和小说占比，换成深蓝、墨绿或深灰。

## 第一次安装

先保存工作，退出要接入的办公软件。完整解压下载的 ZIP。Windows 版未签名，Mac 版未经 Apple 公证。如遇系统或单位策略拦截，请保留安全设置并联系管理员。

### Windows

1. 双击 `YoyoSetup.exe`，勾选 WPS 文字、Microsoft Office 桌面版，或同时勾选两项。
2. 点「安装或更新」。若提示 WPS 仍在运行，先保存文件，关掉 WPS 打开的 PDF，再从任务栏右下角退出 WPS。安装器每 3 秒自动复查。
3. 打开已接入的软件，新建文档，点 **参考资料 → 打开侧栏 → 打开文件**。

适用于 Windows 10 / 11 x86、x64 和 .NET Framework 4.8。Office 组件面向 Word、Excel、PowerPoint 桌面版 16.x，需要 WebView2 和 COM 加载项权限。暂不支持网页版和原生 ARM64 Office。

### Mac

1. 按 ⌘Q 退出 WPS。打开 `yoyo reader.app`，点「接入 WPS」。
2. 选中 `jsaddons` 文件夹，点「安装或更新」。找不到时，在文件夹选择框按 ⇧⌘G，粘贴下方路径。
3. 重开 WPS 文字，打开随包的周报样稿，点 **参考资料 → 打开侧栏 → 打开文件**。

```text
~/Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons
```

只用 WPS，接入后可以退出 yoyo reader。需要跨软件续读时，请保持 yoyo reader 运行，按 ⌘3 开启本机共享。没有 Office 可以按 ⌘2 体验预览。独立试读窗口不参与共享。

**接入 Mac 版 Office 属于可选技术试用。** 需要 macOS 15 或更高版本、本机 HTTPS 服务和证书配置。请先看包内的《Office接入说明.txt》。仅用 WPS 或预览无需装证书。

## 用《末班船》试一试

打开随包的 `03-试读-末班船.txt`，点「目录 → 第二章　铁盒」，再点「加书签」。关闭后重开同一份文件，检查是否回到 **36.1%**。如果两端都已接入，也可以在另一款软件里打开它，查看刚才的书签。

<details>
<summary><strong>从旧版升级，怎么保留进度？</strong></summary>

直接选择「安装或更新」，无需先卸载或清缓存。03 版将 WPS 注册名统一为 yoyo reader，更新前会备份旧登记和已有共享记录。先在原来使用的软件里打开原文件，再到另一端打开。同一本书能读取的旧书签会合并，不同的旧位置会保留为书签。

</details>

<details>
<summary><strong>哪些信息会共享？</strong></summary>

本机共享记录包含文件指纹、位置、时间和书签变更，不包含书的正文。修改内容或转换格式会被视为另一本书。字号、排版、工作文字各自保存，临时粘贴的阅读内容不参与共享。勾选记住工作文字会在本机明文保存，建议避免粘贴敏感信息。

</details>

<details>
<summary><strong>快捷键粘贴没反应，或显示「仅本地」怎么办？</strong></summary>

- 在「工作文字」框内点击后再用 Ctrl+V 或 ⌘V。如果粘贴到了文档，请先撤销，再用「粘贴」、右键菜单或「弹窗编辑」。WPS 可能临时借用空白文稿读取剪贴板，随即关闭且不保存。
- 如果显示「仅本地」，请保留侧栏。Mac 先开启本机共享，Windows 先确认两个组件都已安装。回到「书签」点「刷新进度」。

</details>

## 使用与反馈

[反馈问题](https://github.com/tiansy-star/yoyo-reader/issues/new) 时，请写明系统版本、办公软件版本和出错步骤。上传截图前请遮住私人信息，无需上传书籍或工作文档。

© 2026 Mike T · [个人非商业使用许可](LICENSE.txt)。允许免费转发完整、未经修改的原版 ZIP。禁止商用和修改后分发。请勿分享已安装的目录、本机证书或个人记录。第三方组件遵循随包许可。
