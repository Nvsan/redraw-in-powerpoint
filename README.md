# 图片重绘为可编辑 PPT

这是一个 Codex Skill 安装包。它把图片重绘 Skill 安装到当前 Windows 用户的 Codex 技能目录，并可检查 Python 依赖、验证 PowerPoint COM 接口，以及调用桌面版 PowerPoint 绘制测试文件。

## 能做什么

Skill 用于把流程图、装置图、科研机制图和其他插图重绘为 PowerPoint 原生可编辑对象。默认交付包括重绘页、拆件页和组件索引 CSV。具体工作流程和编辑要求由安装器内嵌的 Skill 文件定义。

## 系统要求

- Windows
- Python 3.10 或更新版本，建议 Python 3.12
- 桌面版 Microsoft PowerPoint
- 安装依赖时需要可用的网络连接

PowerPoint 自动化使用 Windows COM 接口。`--files-only` 模式不调用 PowerPoint，也不创建 Python 虚拟环境或安装依赖。

## 安装与测试

下载仓库文件后，在 PowerShell 中切换到文件所在目录并运行：

```powershell
py -3 install-ppt-redraw.py --test-ppt
```

安装器会把 Skill 安装到：

```text
%USERPROFILE%\.agents\skills\redraw-in-powerpoint
```

Python 虚拟环境和运行数据放在：

```text
%LOCALAPPDATA%\CodexPptRedraw
```

测试模式会安装所需依赖，检查绘图与对比脚本，并用桌面版 PowerPoint 创建和导出临时测试演示文稿。已有 Skill 更新前会先备份旧目录。

只安装 Skill 文件：

```powershell
py -3 install-ppt-redraw.py --files-only
```

此模式不会检查依赖或 PowerPoint，也不会执行 PPT 测试。

## 在 Codex 中使用

安装完成后，在 Codex 对话中调用：

```text
$redraw-in-powerpoint
```

也可以把 [指令直接发Codex.txt](指令直接发Codex.txt) 中的内容发给 Codex，让它运行完整安装和测试流程。

## 仓库文件

- `install-ppt-redraw.py`：自包含安装器，内含 Skill 文档、脚本、示例场景和依赖清单。
- `指令直接发Codex.txt`：交给 Codex 的安装与测试指令。

## 许可

当前仓库尚未指定项目许可证。使用、修改和再发布本项目时，请先与作者确认适用许可。
