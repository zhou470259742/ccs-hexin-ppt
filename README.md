# ccs-hexin-ppt

中通服和信科技有限公司（China Comservice HeXin）官方母版与公司级 PPT 制作技能包，**纯自包含、跨 Agent 通用**（支持 Antigravity、Hermes、Claude Code、Codex、Cursor、OpenCode 等）。

## 内置资产
- **官方母版**：`resources/ccs_hexin_template.pptx`（16:9，含红条封面、目录页、正文页眉页脚、矢量红城剪影尾页）
- **矢量图示库**：`resources/diagram_library.pptx` ＋ `resources/diagram_index.json`（29 套原生可编辑矢量图示）
- **独立图标库**：`resources/icons/tabler_icons.zip`（6,193 枚 MIT 许可 Tabler 图标）
- **工具脚本**：`scripts/ppt_kit.py`（核心构建库＋13 种 `add_container()` 封装卡片）、`scripts/audit_text.py`（三关文案/口径/几何卫生检查）、`scripts/verify_deck.py`（一键构建→审查→LibreOffice 导 PDF→字体校验→150 DPI 抽帧拼图）

## 多平台安装

将本仓库克隆到你所用 Agent 的技能目录即可：

```bash
# Antigravity
git clone https://github.com/zhou470259742/ccs-hexin-ppt.git ~/.gemini/config/skills/ccs-hexin-ppt

# Hermes
git clone https://github.com/zhou470259742/ccs-hexin-ppt.git ~/.hermes/skills/productivity/ccs-hexin-ppt

# Claude Code
git clone https://github.com/zhou470259742/ccs-hexin-ppt.git ~/.claude/skills/ccs-hexin-ppt

# Codex
git clone https://github.com/zhou470259742/ccs-hexin-ppt.git ~/.codex/skills/ccs-hexin-ppt
```

更新：进入对应目录执行 `git pull`。

## 运行依赖

- **必需**：Python 3、`python-pptx`
- **推荐（用于图标渲染、自动导 PDF 与抽帧视觉验收）**：`Pillow`、`lxml`、**LibreOffice**（`soffice`）、**Poppler**（`pdftoppm` / `pdffonts`），以及**微软雅黑**字体
- **可选**：`pptx-preview` MCP 插件仅在 Antigravity 中用于右侧交互式修订预览；**其他 Agent 无需安装**，直接使用宿主预览窗或生成的 `.pdf` 与 `preview/contact_sheet.png` 验收即可。

## 说明

所有脚本与资产均通过相对路径动态解析，不含任何硬编码个人目录、联网调用或外部数据上传逻辑。
