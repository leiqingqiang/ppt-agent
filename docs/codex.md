# 在 Codex 中使用 PPT Agent

这是 Fork 提供的独立适配。由当前 Codex 按顺序完成四种角色的工作，不需要安装 Claude Code。原工作流和 `skills/_shared` 保持不变；安装时从同一份检出复制提示、风格和模板。**不能只下载 codex/ppt-agent 子目录**。

## 安装

需要 Git、uv 或 Python 3.10+（推荐 3.12）、Chrome 或 Edge 和中文字体。Linux 可使用 Noto Sans CJK SC，并需具备 Chromium 系统依赖。首次安装需联网获取 Python 包。先阅读安装脚本，在普通用户终端运行：

```sh
git clone --branch codex --single-branch https://github.com/leiqingqiang/ppt-agent.git
cd ppt-agent
# macOS / Linux
./install-codex.sh
```

Windows PowerShell 在克隆、进入目录后改用 `./install-codex.ps1`，或 `py -3 codex/install.py`。无 Chrome / Edge 时可给安装命令追加 `--chromium` 下载浏览器，或将 `PPT_AGENT_BROWSER` 设置为浏览器可执行文件绝对路径。`PPT_AGENT_FONT` 可指定已安装的中文字体名。Windows 和 Linux 入口尚待真机验证。

安装器在 `~/.local/share/ppt-agent/runtime-*` 建立独立环境，用两页中文样例检查导出后才将 Skill 放入 `~/.agents/skills/ppt-agent`。不会改变项目的 Python 环境。通过 `--home 临时目录` 可以隔离测试。默认拒绝覆盖已有安装；确认更新时运行 `git pull --ff-only`，再给原安装命令加 `--replace`。旧目录保存在输出所示的 `backup-*`，旧运行环境不自动清除。回滚时先移出当前 Skill，将备份移回原位并保留对应运行环境。不要跨电脑拷贝 runtime.json。

## 使用

默认运行 `scripts/run.py 工作目录` 会先生成高保真输出，再生成 `native.pptx` 和对象报告。`--fidelity` 只做高保真渲染；`--editable` 保留旧的高保真加文字版组合。原生转换失败时返回非零状态，已生成的高保真稿仍可用。重新导出原生版前已有原生文件会移入工作目录 `previous-exports/`。

新开 Codex 会话，输入：

```text
$ppt-agent --style=tech --pages=6 为智能家电语音交互方案制作中文演示，先确认大纲，再导出带备注的 PPTX 和 PDF。
```

生成逻辑由 Codex 执行；导出器只处理已经制作好的 SVG。每个工作目录放连续的 `slide-01.svg` 等文件，备注放同名 `.txt`。画布为 1280×720。重新导出：

```sh
python3 ~/.agents/skills/ppt-agent/scripts/run.py /path/to/deck --editable
```

`export/` 下有整页图片版 PPTX、PNG、PDF、自包含 HTML 和备注。`--editable` 额外生成文字可编辑的 PPTX，要求文字是直接位于 SVG 根下的单行 text，使用六位十六进制填充色，无嵌套、变换或 CSS。背景图形不拆分，字体替换可能影响排版。复杂 SVG 请去掉此参数。重新导出可能替换同名文件，请为每份演示单独建目录。

本地导出不调用 Gemini。外部审查是可选步骤，须先获用户许可。上游同步时先审查共享文件和工作流变化，再运行安装器的隔离测试，不要直接覆盖已安装的文件。

## 默认交付原生可编辑版与高保真版

```sh
python3 ~/.agents/skills/ppt-agent/scripts/run.py /path/to/deck --native
```

仅指定 `--native` 时独立生成 `export/native.pptx` 与 `export/native-report.json`，保留已有的高保真稿和文字版。纯色背景、基础形状、文字与分组可在 PowerPoint 中编辑。仅支持受限 SVG，不保证复杂样式一致。`--native` 与 `--editable` 分开运行。图表和表格的数据格式与限制见 [原生导出说明](../codex/ppt-agent/references/native.md)。
