# AGENTS.md — 专利汇报专区接手指南

本仓库是中山大学集成电路学院《学术专利规范》课程 **Group 30**（组员：曾庆鸿、曾政豪、曾婷、张彬；主讲：张彬）针对中国授权发明专利 **`CN114169286B`** 的 5 分钟以内汇报工程与自动化生成脚本集合。

## 1. 仓库结构

```text
.
├── AGENTS.md                                      # 供后续用户与 AI Agent 阅读的维护说明（本文件）
├── README.md                                      # 仓库简介、专利信息与快速复现步骤
├── .gitignore                                     # 忽略临时 build/、Office 锁文件与敏感文档
├── requirements.txt                               # Python 依赖（python-pptx, Pillow）
├── assets/
│   └── sysu_template.pptx                         # 纯净中山大学 7 页空白母版（已清除冗余媒体与旧内容）
├── scripts/
│   ├── extract_patent_figures.py                  # 从专利 PDF 按 300 DPI 提取裁剪 7 张说明书附图
│   ├── build_patent_deck.py                       # 生成 7 页汇报 PPT（含备注）与独立演讲稿 Markdown
│   └── build_interleaved_pdf.py                   # 生成 14 页“一页 PPT + 一页演讲稿”交替版 PDF
├── CN114169286A_晶圆缺陷的溯源方法_长鑫存储.pdf     # 国家知识产权局公开说明书 PDF（19 页原件）
├── CN114169286B_授权公告全文与A-B权利要求对比.md   # 2026-02-13 授权全文、A→B 实审对比与公式核对记录
├── CN114169286B_晶圆缺陷溯源_Group30.pptx          # 成品：7 页汇报 PPT（含演讲者备注）
├── CN114169286B_演讲稿_Group30_张彬.md             # 成品：5 分钟以内演讲稿（不含 Q&A）
├── CN114169286B_Group30_张彬_PPT与演讲稿交替版.pdf  # 成品：14 页交替排版 PDF
└── 附图提取/                                      # 7 张 300 DPI 裁剪高清附图（图 4 已顺时针摆正）
```

## 2. 专利核心事实（修改内容时请保持准确）

- **专利名称**：晶圆缺陷的溯源方法、装置、电子设备及计算机可读介质
- **专利号**：`CN114169286B`（公开号 `CN114169286A`，申请号 `CN202010953000.9`）
- **专利权人 / 发明人**：长鑫存储技术有限公司 / 陈予郎
- **关键日期**：`2020-09-11` 申请 → `2022-03-11` 公开 → `2026-02-13` 授权（Active）
- **IPC 分类号**：`G06F 30/398`（EDA 物理验证）；`H01L 21/66`（半导体测试/检测）
- **海外同族**：`PCT/CN2021/103716`、`US17/475,628`
- **A → B 实审修改核心**：公开文本（10 权）→ 授权文本（9 权）；原从权 2 的 **“缺陷影响区域（DAR）面积归一化（DA% / FBc%）”** 被并入方法独权 1 与装置独权 7。
- **原件校对注意**：
  - 说明书 `[0056]` 段阈值公式为 $\tau < \frac{\text{FBC}}{2}\%$（已核对 PDF 第 8 页原图）；
  - 原文存在两处轻微笔误：`[0056]` 段将图 2 误写为“图 1”、`FBc%>0` 漏印 `0`，图 5 步骤 S514 拼写为 `data_piont`。

## 3. 环境依赖与一键复现命令

所有脚本均使用基于 `Path(__file__).resolve().parent.parent` 的**纯相对路径**，克隆仓库后即可直接运行：

```powershell
# 1. 安装 Python 依赖
pip install -r requirements.txt

# 2. （可选）从官方 PDF 重新提取 300 DPI 附图（需要 Poppler / pdftoppm）
python scripts/extract_patent_figures.py

# 3. 修改文案/排版/演讲稿后，重新生成 7 页 PPT 与 Markdown 演讲稿
python scripts/build_patent_deck.py

# 4. 重新导出 14 页“一页 PPT + 一页演讲稿”交替版 PDF
#    依赖：Windows + Microsoft PowerPoint（COM 自动化）
python scripts/build_interleaved_pdf.py
```

## 4. 修改与协作约定

1. **单一数据源（Single Source of Truth）**：
   - PPT 内容、排版与每页演讲词统一维护在 `scripts/build_patent_deck.py` 中的 `SCRIPTS` 列表与 `build()` 函数内；
   - 每次修改后务必顺序运行 `build_patent_deck.py` → `build_interleaved_pdf.py`，确保 **PPT 备注栏、Markdown 讲稿、14 页交替版 PDF** 三者一字不差同步。
2. **演讲时长与内容约束**：
   - 汇报总时长要求 **严格控制在 5 分钟以内**（当前约 1,078 字符，正常语速约 4:10–4:35）；
   - **不需要**老师 Q&A 环节；
   - 署名固定为 **`Group 30`**，组员 **`曾庆鸿、曾政豪、曾婷、张彬`**，主讲人 **`张彬`**。
3. **视觉QA要求（给 Agent）**：
   - 每次改动 PPT 布局或字号后，建议用 `pdftoppm -png -r 120 <pdf> build/qa/page` 渲染检查，重点核查：文字无溢出卡片底边、无组件遮挡、无句号/逗号孤立换行。
4. **模板与媒体卫生**：
   - 若基于 `assets/sysu_template.pptx` 替换或删减图片，务必确认不把外部版权论文图片、旧备注或个人隐私元数据混入 `.pptx` ZIP 内部（`ppt/media/`）。
5. **非 Windows 环境说明**：
   - `build_patent_deck.py` 跨平台可运行；`build_interleaved_pdf.py` 依赖 Windows PowerPoint COM 导出高保真 PNG 与 PDF。若在 Linux/macOS 上运行，请改用 LibreOffice (`soffice --headless --convert-to pdf`) 并补充字体 `微软雅黑` 或等价中文字体，且注意核查版式偏移。

## 5. 安全与合规红线

- **严禁提交**任何个人敏感证件或证明材料（如学籍报告、身份证、验证码、密钥、`.env` 等）；
- **严禁提交**受版权限制的 IEEE/ACM/Elsevier 等付费期刊原文 PDF；
- 临时渲染产物一律放入 `build/`（已被 `.gitignore` 忽略），不要污染仓库根目录。
