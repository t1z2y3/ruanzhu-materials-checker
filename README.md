# software-copyright-materials

一个用于生成与校验**中国计算机软件著作权登记材料**的 Agent Skill。

软著申请要交三份材料——功能特点、用户手册、源代码——它们必须是**同一套功能模块**的三种表达。这个 skill 把「三份材料互相对得上」「页数实测而不是估算」「字段字数卡官方口径」这些容易翻车的地方，固化成了可执行的判定脚本。

## 它解决什么问题

| 常见翻车点 | 后果 | 本 skill 的做法 |
|---|---|---|
| 页数靠行距推算 | 申报页数与实际不符，补正 | 真实渲染（LibreOffice → Word COM → 估算）实测页数 |
| 主要功能写太短 | 297 字不符 500–1300 字口径 | `check_fields.py` 按去空白字符数校验 |
| 手册有模块、代码里没有 | 自证材料不实 | 数量 / 名称 / 实体实现 / 分组标题四轮核对 |
| 只有增删改查 | 以「通用度高」驳回 | `check_originality.py` 查重复度与算法占比 |
| PDF 是旧版 | 提交件与申报页数对不上 | `verify_pdf_sync.py` 逐段比对 DOCX 与 PDF 内容 |

## 安装

把整个目录放进你的 skills 目录，`SKILL.md` 的 `name` 字段（`software-copyright-materials`）要与目录名一致。

```bash
git clone https://github.com/t1z2y3/software-copyright.git
mv software-copyright ~/.agents/skills/software-copyright-materials
```

常见 skills 目录：

- `~/.agents/skills/` — 跨 runtime 通用别名（Codex / Copilot CLI / Gemini CLI / DSH 等）
- `~/.claude/skills/` — Claude Code
- 部分 runtime 也支持项目内 `.skills/` 或 `.claude/skills/`

Windows 下对应 `C:\Users\<你>\.agents\skills\`。

## 依赖

- Python 3.9+
- `python-docx` — 读写 DOCX
- `pypdf` — 校验 PDF 与 DOCX 同版
- 测页数需要 **LibreOffice** 或 **Microsoft Word** 二者之一（都没有会退化为行距估算，估算值不能用于申报）

```bash
pip install python-docx pypdf
```

## 用法

skill 里的七个脚本都是**判定器**，不是参考文档。生成完文档立刻跑，跑不过就改。

```bash
python scripts/check_fields.py 功能特点.docx                    # 字段字数
python scripts/check_style.py 用户手册.docx --kind manual        # 样式与硬指标
python scripts/check_consistency.py --features a.docx --manual b.docx --source c.docx --mapping m.json
python scripts/check_module_entities.py --features a.docx --manual b.docx --source c.docx \
    --code-root <ets 目录> --mapping m.json                     # 模块实体实现三方核对
python scripts/check_originality.py <ets 目录>                   # 通用度与重复度
python scripts/render_pages.py 用户手册.docx                     # 真实渲染页数
python scripts/verify_pdf_sync.py a.docx a.pdf --expect-pages N  # PDF 是否为最新版
```

`--kind` 取 `features` / `manual` / `source`。

## 目录结构

```
.
├── SKILL.md                        # 主文件：原则、流程、失败模式
├── references/
│   ├── field-limits.md             # 各字段字数与写法示例
│   ├── manual-template.md          # 用户手册排版模板与套话黑名单
│   └── mapping-example.json        # 一致性映射表样例
└── scripts/
    ├── check_fields.py
    ├── check_style.py
    ├── check_consistency.py
    ├── check_module_entities.py
    ├── check_originality.py
    ├── render_pages.py
    ├── verify_pdf_sync.py
    └── regression_history.py       # 用历史材料跑回归，验证脚本没退化
```

## 适用范围与免责

内容依据 2026-03-15 起施行的新版申请表口径与中国版权保护中心公开要求整理，登记规则可能调整，**提交前请以官方最新公告为准**。

本仓库只提供文档生成与自检方法，不代写申请材料，也不构成法律意见。

## License

未声明许可证。如需复用，请先联系作者。
