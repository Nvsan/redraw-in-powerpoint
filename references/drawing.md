# 绘制说明

## Windows 桌面版 PowerPoint

将下列变量替换为本次实际路径。使用同一解释器检查依赖。安装了 pywin32 时无需 python-pptx。若需要补依赖且可安装，优先用本次任务的虚拟环境，勿改变系统策略。

```powershell
$draw = Join-Path $skillDir 'scripts\redraw.py'
$scene = Join-Path $workDir 'scene.json'
$out = Join-Path $workDir '原图名_可编辑.pptx'
[Type]::GetTypeFromProgID('PowerPoint.Application')
python -c "import win32com.client"
python $draw $scene $out --check
python $draw $scene $out
```

无 Python 启动命令时检查 py -3。COM 程序标识不可用时，核实所在会话是否为用户电脑、是否有桌面 Office，勿将安装 pywin32 当作安装 Office。使用 PowerShell 直接控制时，用 New-Object -ComObject PowerPoint.Application，设 Visible 为 -1，新建演示文稿并用 Slides.Add(1,12) 加空白页。参考脚本 com_draw 函数按相同顺序绘制。只关闭自己新建的文稿，不调用应用的 Quit。

默认脚本保存 PPTX 后在 PowerPoint 中只读重开，逐页检查并导出预览 PNG，再检查压缩包中的原生对象和文字，写出 CSV。它不会分析原图。场景修改后使用新输出名。--no-parts 仅生成还原页。仅在需要离线替代时加 --portable，使用 python-pptx 1.x，需另行渲染检查，可用 LibreOffice 无界面转 PDF 后逐页查看。不要把本机绘制失败静默改成离线成功。

## 场景格式

参考 example.json。canvas 为原图宽高 [W,H]，background 是整页纯色，默认白色。变化的背景色块单独绘制为对象。objects 依从底至顶的顺序排列。以左上角为原点，向右和向下为正。坐标、字号、线宽都用原图像素，脚本统一等比转换为 pt。颜色为 #RRGGBB。每个对象需要唯一 name 和 kind。省略 fill 或 stroke 代表不填充或无描边。opacity 取 0 到 1，仅作用于填充。weight 默认 1，rotation 为顺时针角度。

| kind | 数据 |
| --- | --- |
| rect、roundRect、ellipse、triangle、diamond、hexagon、arrow、cylinder、parallelogram | box 为 [左,上,宽,高]，使用旋转前的边界。arrow 是块箭头 |
| line | points 为 [[起点x,起点y],[终点x,终点y]]，必须有 stroke，head 为 true 时在终点加箭头 |
| path | points 从 [x,y] 开始，后续每段用 [x,y] 表示直线，或 [控制1x,控制1y,控制2x,控制2y,终点x,终点y] 表示三次贝塞尔曲线。closed 为 true 可闭合填色。开放路径需要 stroke |
| text | box、text、size 必填，font 默认 Microsoft YaHei，color 默认黑，bold 为布尔值，align 可取 left、center、right。垂直居中、无内边距、显式换行 |

逐个复制重复对象并改位置和名称。脚本将对象按等比缩放排进灰底拆件页，复制原尺寸请从还原页选取。若灰底与部件同色，调整拆件页背景并重做预览。需要保留同一装置的整组副本时，可额外做素材页，对该组使用 Shapes.Range(...).Group，保留内部名称与可解组性。

## 超出脚本支持时

在工作目录扩展脚本副本或编写补充脚本，保留安装目录不变。用 Shape.Fill.TwoColorGradient 或 GradientStops 复原渐变，用 TextRange.Characters 分段设置上标、下标或字形。为需要跟随对象移动的流程连线使用 AddConnector 与 ConnectorFormat.BeginConnect / EndConnect。按需通过 Shape.Export 导出单个组件，以用户需要的分辨率检查输出。不要把导出的 PNG 再贴回还原页。

有原始数值且需要编辑数据时使用原生图表并核实系列和单位。仅有图片时保留可编辑的轴、刻度、曲线和图例，说明无法恢复原始数据。曲线按可辨走势用少量控制点拟合。保留原始照片、原生图表或分组时，默认脚本的纯形状检查不适用，请单独递归核验组合内对象、图表和用户允许的图片，列出例外，不得直接删掉检查以冒充通过。

桌面编辑验证可用 Presentations.Open(输出路径, 0, -1, 0) 打开未命名副本，按名称修改 Shape.Left、Fill.ForeColor.RGB、TextFrame.TextRange.Text 和线条样式，保存到临时新路径后重开检查，关闭该副本。离线可用 python-pptx 对副本执行相同测试。确保最终交付文件未包含测试修改。
