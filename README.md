# pptzeroflash

轻量版使用本机 PowerPoint 批量制作可编辑的 PPTX，支持复用样页、填充模板、添加讲稿与批量预览。

技能作者 **ask** · [另一版本 pptzero](https://github.com/ask-alter/pptzero)

## 让智能体安装

复制下面一句发给支持安装本地技能的智能体。

> 请从 GitHub 仓库 https://github.com/ask-alter/pptzeroflash 安装 pptzeroflash 技能。使用 main 分支的仓库根目录，目录名为 pptzeroflash，检查 SKILL.md 和运行依赖，安装后验证技能能否加载。

## 手动安装

[下载 ZIP](https://github.com/ask-alter/pptzeroflash/archive/refs/heads/main.zip)，解压并将 pptzeroflash-main 文件夹改名为 pptzeroflash，放到智能体的 skills 目录。确保路径为 `skills/pptzeroflash/SKILL.md`，再刷新技能列表或重启智能体。

需要 Windows、桌面版 PowerPoint 和 Python 3.10 或更高版本。安装依赖用 `python -m pip install pywin32 Pillow`。读取文本型 PDF 时另装 `pymupdf`。

## 使用示例

> 使用 pptzeroflash，根据附件里的讲稿和 PowerPoint 模板制作 15 页可编辑的中文演示文稿，将讲稿放入备注，完成后检查排版。

## 来源与许可

本版本由 ask 整理发布，使用了 PPT Master 的模板资源。原项目版权归 Hugo He 所有，详见 [MIT 许可证](LICENSE)。
