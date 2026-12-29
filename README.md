# 图片重绘为可编辑 PPT

这是一个 Codex Skill，使用本机 Microsoft PowerPoint 将图片中的图表、流程图、装置图和插图拆分重绘为可编辑的 PowerPoint 对象，并生成组件索引 CSV。

## 仓库内容

- `SKILL.md`：Skill 主说明
- `scripts/`：基础绘图、轮廓提取、局部对比脚本
- `references/`：绘制说明、场景示例和高细节处理指南
- `install-ppt-redraw.py`：将完整 Skill 安装到当前用户目录的安装器
- `INSTALL-PROMPT.txt`：可直接交给 Codex 的安装与测试指令

## 安装

需要 Windows、Python 3.10 或更新版本，以及桌面版 Microsoft PowerPoint。建议使用 Python 3.12。

在 PowerShell 中运行：

```powershell
py -3 install-ppt-redraw.py --test-ppt
```

安装器会在 `~/.agents/skills/redraw-in-powerpoint` 安装 Skill，在 `%LOCALAPPDATA%/CodexPptRedraw` 创建独立 Python 环境并安装依赖，然后调用 PowerPoint 绘制临时测试文件。

只安装 Skill 文件、不安装依赖或运行 PowerPoint：

```powershell
py -3 install-ppt-redraw.py --files-only
```

安装完成后，在 Codex 中使用 `$redraw-in-powerpoint` 调用。

## 许可

本项目按 MIT License 发布。运行依赖各自遵循其上游许可。
