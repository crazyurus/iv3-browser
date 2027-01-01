# Cr4zy Uru5 浏览器

基于 VB6、`IV3.ocx / ucTabWeb` 与 Internet Explorer 内核开发的多标签浏览器，界面与交互尽量贴近 IE6/IE8。

- 版本：1.3.0
- 作者：Cr4zy Uru5

## 目录结构

```text
Cr4zyUru5Browser.vbp     VB6 工程入口
Forms/
  FrmMain.frm            主窗体、菜单、工具栏、地址栏与标签交互
  FrmCloseConfirm.frm    多标签关闭确认对话框
Modules/
  modIE.bas              IE 主页、系统关于框等封装
  modFavorites.bas       收藏夹读取、级联菜单、收藏与整理对话框
  modDialogs.bas         通用文件对话框、AutoComplete、窗口居中、系统图标
Assets/Icons/            高清工具栏图标源文件
Tools/                   图标提取等辅助脚本
Bin/                     编译产物、manifest、运行期图标和依赖
```

所有 `.frm`、`.bas`、`.vbp` 均按 GBK/CRLF 保存，以兼容 VB6 IDE 与命令行编译器。

## 编译

```powershell
# 如 EXE 正在运行，先结束进程
Get-Process Cr4zyUru5Browser -ErrorAction SilentlyContinue | Stop-Process -Force

& "C:\Program Files (x86)\VB6Mini\bin\VB6.EXE" `
  /make "C:\Users\crazy\Downloads\IV3Demo\Cr4zyUru5Browser.vbp" `
  /out "C:\Users\crazy\Downloads\IV3Demo\build.log"
```

产物为：

```text
Bin\Cr4zyUru5Browser.exe
Bin\Cr4zyUru5Browser.exe.manifest
```

运行前需确保：

1. `IV3.ocx` 已注册，或与 EXE 放在同一目录并通过工程引用加载。
2. `C:\Windows\SysWOW64\COMCTL32.OCX` 可用；VB5 Common Controls 类型库为 `ComctlLib 1.3`。
3. `Bin\Icons` 中保留 `ie-*.ico` 工具栏图标；缺失时工具栏仍会以文字按钮运行。

## 已实现能力

- 多标签新建、关闭、切换、右键菜单与误关恢复（`Ctrl+Shift+T`）。
- 后退、前进、停止、刷新、主页、搜索等标准工具栏操作。
- 地址栏回车导航、URL 规范化、IE 历史/MRU/Tab 自动补全。
- 读取当前 IE 主页；调用系统收藏、整理收藏夹、打开本地文件、打印、打印预览、页面设置、另存为、查找和查看源文件。
- 收藏夹按目录递归生成级联菜单。
- 多标签关闭确认，并记忆“始终提示”选项。
- 系统关于对话框与 XP/Common Controls 6 manifest。

## 快捷键

| 快捷键 | 功能 |
| --- | --- |
| `Alt+Left` / `Alt+Right` | 后退 / 前进 |
| `Alt+Home` | 打开主页 |
| `F5` / `Esc` | 刷新 / 停止 |
| `Ctrl+T` | 新建标签 |
| `Ctrl+W` | 关闭当前标签 |
| `Ctrl+Shift+T` | 恢复最近关闭的标签 |
