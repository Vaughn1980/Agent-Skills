# image-ppt

**作者 · 抖音 萌猪过河**

把科研示意图、机理图和流程图重绘到 **微软 PowerPoint、WPS 演示或 Adobe Illustrator**。上传参考图后，当前对话中的多模态模型负责读图，本机编辑器负责创建对象。你可以在画面上逐步看到绘制过程，完成后单独修改文字、移动箭头或调整轮廓节点。使用时无需另配识图 API 或密钥。

## 快速开始

安装技能后，把参考图附在新对话中，并指定希望使用的软件。以下三条示例任选一条。

**微软 PowerPoint**

```text
$image-ppt 请在微软 PowerPoint 里重绘这张图，实时显示绘制过程。保留可编辑的图形和文字，完成后由我手动保存。
```

**WPS 演示**

```text
$image-ppt 用 WPS PPT 重绘这张机理图。让我看着图形逐步出现，箭头和文字都要能单独编辑。
```

**Adobe Illustrator**

```text
$image-ppt 在 Adobe Illustrator 中把这张图片重绘为可编辑矢量图，实时显示绘制过程，完成后交付 AI 文件、SVG 源稿和 PNG 预览。
```

如果只提出“转换为可编辑矢量图”，智能体会请你在三种软件中选择。如果指定要做 PPTX，会在 PowerPoint 和 WPS 演示中选择。已经点名软件的请求会直接使用该软件。

## 各编辑器的绘制与保存

| 编辑器 | 你会看到什么 | 如何继续编辑或保存 |
| --- | --- | --- |
| 微软 PowerPoint | 新演示文稿中逐步出现原生形状、曲线路径和文本框。 | 实时模式默认将文稿留在软件中。按 **Ctrl+S** 保存，也可在请求中明确要求自动保存。 |
| WPS 演示（WPS PPT） | 在 WPS 中逐步绘制。曲线使用精细的可编辑折线节点，支持带孔轮廓。 | 与 PowerPoint 相同。保存后可在 PPTX 中继续改文字、颜色和节点。 |
| Adobe Illustrator | 智能体先完成 SVG 源稿，Illustrator 再在新文稿中分批创建路径和文字，可用直接选择工具或文字工具编辑。 | Illustrator 原生绘制流程交付 `design.ai`、`master.svg` 和由 Illustrator 导出的 `preview.png`。 |

希望直接得到可编辑 PPTX 文件时，可以在请求中写“直接生成 PPTX 文件”。文件模式直接写入 PPTX，适用于 macOS、Linux 或未安装桌面演示软件的电脑。要在已有 PPTX 上添加内容，也可使用文件模式输出副本。

## 安装

实时绘制需要 Windows 桌面、已安装且能正常启动的目标编辑器，以及能看图、读取本地文件并运行脚本的智能体。使用 Illustrator 时请先完成软件激活。本地安装记录覆盖 PowerPoint 16、WPS Office 12.1.0.28043 和 Adobe Illustrator 30.1.0。

1. 下载并解压 [image-ppt 技能包](https://github.com/fatdog-pro/image-ppt/raw/refs/heads/main/image-ppt.zip)。把含有 `SKILL.md` 的文件夹命名为 `image-ppt`，放入智能体的技能目录。以 Windows 上的 Codex 为例，可放在 `%USERPROFILE%\.agents\skills\image-ppt`，已有安装使用 `%USERPROFILE%\.codex\skills` 时也可沿用。
2. 在这个文件夹中打开 PowerShell，用本机 Python 创建环境、安装依赖并生成运行配置。

   ```powershell
   python -m venv .venv
   .\.venv\Scripts\python.exe -m pip install -r .\requirements-runtime.txt
   .\.venv\Scripts\python.exe .\scripts\configure_runtime.py --output .\runtime-profile.json --json
   ```

3. 打开能加载该技能的智能体会话，附图并输入上面的示例。安装到另一台电脑时，在新电脑重新执行第 2 步，确保 `runtime-profile.json` 指向该机的解释器。

## 如何核对成图

对照原图检查文字、对象位置、前后遮挡和轮廓，在编辑器中试着改一个标签、移动一条箭头。字体缺失、原图分辨率较低或轮廓非常细密时，重绘结果可能与原图略有差别。对于显微照片、SEM 图像及实测热图，应保留原始图像数据，单独编辑比例尺、文字、箭头等标注。

## 脚本和文档

以下路径相对于解压后的技能目录。

| 路径 | 用途 |
| --- | --- |
| `SKILL.md`、`agents/openai.yaml` | 智能体使用的工作流程和技能入口 |
| `scripts/configure_runtime.py`、`requirements-runtime.txt` | 生成本机运行配置、安装 Python 依赖 |
| `scripts/live_session.py` | 在 PowerPoint 或 WPS 中打开空白文稿、追加新的矢量片段并结束实时绘制 |
| `scripts/run_image_ppt.py` | 将已有 SVG 生成 PPTX，或在选定的演示软件中逐步绘制 |
| `scripts/illustrator_bridge.py` | 核对 Illustrator 窗口，执行原生绘制并查询任务状态 |
| `references/` | SVG 几何约定、文字处理、WPS 曲线兼容、实时绘制和 Illustrator 接入说明 |

已有符合 `references/workflow.md` 约定的 `master.svg` 时，可以从技能目录运行以下命令直接生成 PPTX。请将输入文件和输出目录替换为自己的路径。

```powershell
.\.venv\Scripts\python.exe .\scripts\run_image_ppt.py --input-svg .\master.svg --output-root .\output --mode file
```

Illustrator 桥接支持实色路径和文字。带渐变、滤镜或蒙版的 SVG 需要先将这些效果整理为桥接支持的可编辑几何，再交给它绘制。可执行下面的命令检查当前软件连接。`inspect` 只查看现有实例，`connect` 可以启动 Illustrator 并核对窗口。绘制参数和产物位置见 `references/illustrator-authoring.md`。

```powershell
'{}' | .\.venv\Scripts\python.exe .\scripts\illustrator_bridge.py inspect
```

## 常见问题

- **返回 `needs_host_selection`。** 这是演示软件选择提示。选择微软 PowerPoint 或 WPS 演示后继续。
- **返回 `needs_codex_vision`。** 当前只有原图。请让对话中的智能体读取参考图、建立几何图稿，再交给本地脚本绘制。
- **画完了，在哪里找 PPTX？** PowerPoint 和 WPS 的实时模式默认手动保存。到已打开的新演示文稿按 **Ctrl+S**，即可选择文件位置。
- **Illustrator 能打开，但连接检查失败。** 先确认已完成激活、窗口可以交互，并且当前只有一个 Illustrator 应用实例，然后重新连接。多个文稿可以位于同一实例中。

## 许可证

本项目采用 MIT 许可证。分发时请保留技能包内 `LICENSE` 的版权及许可声明。
