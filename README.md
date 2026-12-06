# Desktop Shortcut Groups · 桌面快捷方式分组

把游戏、办公软件或远程工具收进桌面上的一个图标。双击这个图标就会弹出分组面板，单击里面的快捷方式即可启动软件。

![Windows 分组面板，内含五个快捷方式](assets/panel-preview.png)

**[下载 Windows 版 DesktopShortcutGroups.exe](https://github.com/lidq111/desktop-shortcut-groups/releases/latest/download/DesktopShortcutGroups.exe)**

适用于装有 .NET Framework 4.8 或 4.8.1 的 Windows 10 和 Windows 11。

## 新建分组

1. 运行 `DesktopShortcutGroups.exe`，输入分组名称，例如「游戏」。
2. 把桌面或资源管理器中的快捷方式拖入列表，也可以用「添加快捷方式」多选文件。支持 `.lnk` 和 `.url`，包括 Steam 创建的游戏快捷方式。
3. 可以用 PNG、JPG 或 ICO 自定义分组图标。设置窗口会预览统一尺寸后的效果。带透明留白的图案会去掉多余留白并保持比例，不透明的长方形图片会居中裁成方形。点击「创建桌面图标」完成。

在设置窗口点「添加右键菜单」后，也可以通过**桌面空白处右击 → 显示更多选项 → 新建桌面分组**进入。再次打开设置窗口，可移除这个入口。

## 整理分组

- **拖入**。把快捷方式拖到桌面分组图标上，或直接拖进打开的面板。从个人桌面或公共桌面拖入会移动快捷方式，从其他普通文件夹拖入会复制一份。公共桌面上的图标由同一台电脑上的 Windows 账户共享。
- **拖出**。把面板中的快捷方式拖回桌面空白处或资源管理器中的文件夹。
- **右键**。面板里的快捷方式支持 Windows 经典右键菜单，包含打开、复制、重命名和属性等系统命令。
- 删除、拖出和拖入后，面板会保持打开并刷新。点右上角的 **×** 或按 **Esc** 收起。

程序和分组保存在 `%LOCALAPPDATA%\RemoteShortcutPanel`。如果要卸载，先把需要保留的快捷方式拖回桌面，再移除分组图标、右键菜单入口和这个目录。

## 从源码构建

在 Windows 上，用 PowerShell 在仓库目录运行以下命令。

```powershell
.\build.ps1
```

脚本使用 Windows 的 .NET Framework C# 编译器，输出 `dist\DesktopShortcutGroups.exe`。

GitHub 公开版本与程序集的产品版本一致。Windows 文件版本用于判断本地安装是否需要更新。

## 许可证

[MIT](LICENSE)
