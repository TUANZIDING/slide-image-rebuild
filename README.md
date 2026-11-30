# slide-image-rebuild

用于将幻灯片截图还原为可编辑 PowerPoint 的 Codex skill。保留原图布局，把可辨认的标题、正文重建为文本框，并把卡片、图标等拆分成可移动组件。原图与 OCR 均可在本机处理。

## 在 Codex 中使用

将仓库克隆到技能目录：

```bash
git clone https://github.com/TUANZIDING/slide-image-rebuild.git ~/.codex/skills/slide-image-rebuild
```

在新对话中输入：

> 用 $slide-image-rebuild 把这个文件夹里的课件截图按文件名排序，保持原排版转成可编辑 PPT。标题和正文需要能改字，卡片需要能整体移动。

运行脚本需要 Python 3.10+ 和 [requirements.txt](requirements.txt) 中的三个包。自动 OCR 需要 macOS、Swift 编译器和 Vision；其他平台可使用手动清单或接入自己的 OCR。图片内复杂插画和设备截图可保留为图像。字体替换、纹理背景和密集小字需要在导出后对照检查。

有关命令、清单格式和校订方法，请见 [SKILL.md](SKILL.md)。
