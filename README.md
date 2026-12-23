# PowerfulPoint

PowerfulPoint 是 Windows 桌面版 PowerPoint 的中文设计工具侧栏。你可以在同一处对齐形状、统一尺寸、拆合文字和调整文本框边距。

![三个矩形底对齐并水平分布后，两处间距均为 71 pt。右侧标出了对应的工具按钮。](docs/alignment.webp)

## 快速上手

1. 在 Windows PowerShell 中运行 `.\build.ps1 -Msi`，退出 PowerPoint 后安装 `artifacts` 目录下生成的 MSI。
2. 打开演示文稿，点击 **PowerfulPoint → 设计工具**。
3. 选中三个形状，将参照设为 **选中对象**，依次点击 **底对齐** 和 **水平分布**，即可得到图中的效果。

多选时，展开对象顺序下拉框，悬停在任一行即可在幻灯片上看到对应对象的高亮外框和编号。

[BSD 3-Clause 许可证](LICENSE) · [第三方声明](PowerfulPoint/ThirdPartyNotices.txt)
