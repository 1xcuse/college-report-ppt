# college-report-ppt

> 给本科生和研究生的汇报 PPT 生成器：把论文讲成人话，自动套校徽模板、生成讲稿。

组会要讲论文、课程要交汇报、开题中期和毕业答辩要讲清工作——时间大多花在「怎么把内容讲成人话」和「怎么排得不那么像模板」上。college-report-ppt 主要解决这两件事：

- **内容说人话**：从论文或材料提炼分条列点；词句层 + 页面骨架层检查 AI 腔（数字对仗、同构标签、跨页复句、导语复述等）；数字、术语、图注回查原文，论文没写的参数标「论文没有写」，不替作者补。
- **汇报能直接用**：匹配 1416 所本科院校的校徽 / 校色模板，生成 15–25 页汇报版式、页面转场与入场动画、逐页可直接念的讲稿 `.docx`。

**适合谁**：本科生（课程汇报、毕业答辩）· 研究生（组会文献汇报、开题中期、论文答辩）· 项目竞赛与项目汇报。不做通用商务 / 营销模板。

## 特色（和常见 PPT 生成器的区别）

| 常见做法 | 这个项目 |
|---|---|
| 套模板填空，字号配色对齐就算完成 | 先把论文提炼成 4–5 条要点，再决定页型和版式 |
| 文案靠 prompt 润色，AI 味重 | 词句层 + 页面骨架层结构化检查，专治数字对仗、同构标签、跨页复读、导语复述 |
| 数字随手写，讲不清出处 | 数字 / 术语 / 图注逐条回查论文原文；论文没写的参数标「论文没有写」 |
| 只给 PPT，讲稿自己写 | 配逐页讲稿 `.docx`：背景补充、术语表、预设问答、口头提示 |
| 通用商务模板，谁都能用 | 只服务本科生 / 研究生的组会、课程、开题、答辩场景；15–25 页的汇报密度 |

一句话：**不是「套模板生成 PPT」，而是「把论文讲成人话」**——先保证内容和数字站得住，再谈排版好看。


## 功能

- **学校模板库**：1416 所本科院校（教育部口径），双一流 147 所有配色/校徽/校训品牌包，其他学校自动降级为文字标识 + 中性配色；支持自带校徽、院徽并自动取色。
- **开始前向导**：本地离线网页，选学校/学院/姓名/身份/目的/时长/皮肤/动画，上传校徽院徽，输出 `profile.json`。
- **论文提炼 + 回查**：PDF 抽正文、抽图、生成论文卡；`verify_claims.py` 把数字/术语/图注回查原文，不编数据。
- **分条列点排版**：19 种页型、4 套皮肤（学术/校园/现代/撞色），结论式标题、每页 4–5 条要点、留白优先。
- **公式与图表**：`render_formula.py` 用 matplotlib 渲染 LaTeX 公式成图，编号统一右对齐；论文图自动拆 a/b 子图。
- **动画**：页面转场 + 元素入场（依赖 PPT 工具链；本地兜底导出补转场）。
- **演讲稿 .docx**：逐页讲稿 + 背景补充 + 术语表 + 预设问答 + 口头提示，20 分钟约 4000–4500 字。
- **防 AI 味**：词句层 + 页面骨架层两层检查（数字对仗、同构标签、跨页复句、导语复述、页内重复等），可自动生成改写建议。

## 最新更新（v2.2.1）

- 新增 `bullets.layout: statement` 破格页：整页只放一句结论，用来打断「页页都是要点行」的节奏（全篇 1–2 页）。
- 收束句 `takeaway` 若与本页要点字面重合，生成器自动省略并告警，不再复读。
- 新增 6 条结构检查：口语判词全篇复用、导语计数与要点条数不符、每页要点条数太匀、说明句长度太齐、元标签（「一句话 / 代价 / 收益」）复用、近义复读。
- 要点条数改为 2–5 条弹性分布，不再要求页页同一密度。

## 安装

```bash
cp -R college-report-ppt ~/.dsh/skills/
```

（把本仓库根目录放进 `~/.dsh/skills/` 下、命名 `college-report-ppt` 亦可。）装完重开会话，技能列表里会出现 `college-report-ppt`。

依赖：Python 3.9+；`pyyaml`、`python-pptx`、`Pillow`、`python-docx`；可选 `PyMuPDF`（PDF 提图/预览）、`matplotlib`（公式渲染）。模式 A 直接生成 `.pptx` 需要 `dsh-ppt-maker` 插件，模式 B（先写 PPTD 工程）不需要。

## 快速开始

```bash
# 1) 向导：生成 profile.json（不弹窗也可 --plain / --answers）
python3 scripts/profile_wizard.py --out profile.json

# 2) 内容：参考 assets/example_content.json 写 content.json

# 3) 一条命令：构建 → 导出 pptx → 讲稿 → 回查 → 说人话检查
python3 scripts/make_deck.py \
  --content content.json --profile profile.json --out deck_project \
  --media-dir media --pptx 汇报.pptx --speech 讲稿.docx \
  --verify --paper 论文.md --figures-json media/figures.json --humanize

# 只检查文案：
python3 scripts/build_deck.py --content content.json --check-only
python3 scripts/humanize_lint.py --content content.json
```

## 目录

```
college-report-ppt/
├── SKILL.md              # 技能入口（完整工作流）
├── 安装说明.md
├── requirements.txt
├── scripts/              # 构建/讲稿/检查/向导/公式/提图等
├── references/           # 格式契约、品牌 schema、设计语言、论文提取、讲稿指南、humanizer 规则
├── assets/
│   ├── example_content.json
│   ├── wizard/
│   └── schools/
│       ├── schools.json      # 1416 所本科院校
│       ├── brand_packs.json  # 147 个学校品牌包
│       └── crests/           # 145 个校徽 PNG
```

## 设计约定（摘要）

- 标题默认平实学术式，金句只留给章节过渡页和核心页；导语覆盖率 ≤40%。
- 正文页只保留标题下一条细线；过渡页无花纹、无大数字水印。
- 页面骨架检查：同页 ≥4 个同构标签、单页 ≥3 个计数词、≥3 个同后缀标题、同一句跨页复读、导语复述要点、≥4 页「小结：」等。
- 数字以论文原文为准；论文没写的参数标「论文没有写」，不替作者补。

## License

MIT
