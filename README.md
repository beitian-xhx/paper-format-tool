# 论文格式一键排版助手

纯本地工具：把一篇**格式混乱的毕业论文草稿**按**学校模板**的格式要求自动重排。
无网络、无云服务、**只改格式不动内容**——内置内容不变性校验自证安全。

## 安全设计（重要）

- **内容不变性校验（默认严格）**：每次排版前后自动提取正文、表格、脚注/尾注/批注全部文本逐段对比。任何硬差异（正文/表格/脚注被改）**默认拒绝输出**（退出码 2）；确认差异是预期行为才用 `--force` 放行。
- **绝不覆盖原稿**：输出路径与输入相同会被拒绝。
- **默认不删除任何原文**：原目录占位段默认保留，只插入目录域（`--replace-toc-placeholder` 才删除，且会触发硬差异 → 需 `--force`）。
- **页脚保护**：页脚已有内容（作者/页码等）时不清空，页码追加到新段落。
- **页眉保护**：页眉已有内容时跳过覆盖并说明；文本相同也不重建（保护原域）。
- **输入体检（按魔数精确识别）**：真 docx / 加密 docx / 老式 .doc / HTML 假 docx / RTF / PDF / 损坏文件逐一定位，给出可操作的提示——不再笼统报"不是有效 docx"
- **多格式草稿识别适配**：.docx 直接解析；.txt/.md/.markdown、HTML（网页另存产物）、RTF 原生提取正文后排版；老式 .doc 用本机 Word/WPS 自动转换（无 Office 时引导另存）；支持 UTF-8 / GBK / UTF-16 编码

## 它能做什么

- **从学校模板提取规则**：页面设置、标题样式、正文样式（`--template`）
- **多格式草稿**：.docx / .txt / .md / .html / .rtf / .doc 均可（能原生读的原生读，仅 .doc 借助本机 Word/WPS 自动转换）
- **结构识别**：封面 / 摘要 / 目录 / 正文章节 / 参考文献 / 致谢
- **正文归一化**：字体字号、行距、首行缩进 2 字符（Word 字符单位 `firstLineChars`，随字号自适应）
- **标题样式化**：1-3 级标题按模板样式应用 + 大纲级别（Word 导航可用）
- **页面设置**：A4、页边距（取模板值；仅作用于第一节，不破坏多节差异设计）
- **页码**：多节文档的正文节页码从 1 重计；单节文档**自动在正文前插入分节符**并重计，无需手动处理
- **表格/图题注**：表题（黑体居中）、图题（宋体居中）自动样式化，表格与图正文内容零改动
- **公式编号**：识别行尾 `(N-N)`/`（N.N）` 编号的公式段并居中处理（含数学符号启发式防误判）
- **目录**：插入 TOC 域，Word 里右键"更新域"一键生成
- **修改报告**：`--report` 输出每处修改 + 提醒，明明白白

## 两种使用方式

### 方式一：图形界面（推荐给普通用户）

```bash
python webui/server.py          # 启动本地 Web UI，自动打开浏览器
# 或直接运行打包好的 exe（双击即可）
dist/paper-format.exe
```

浏览器操作三步：上传草稿 → 选模板（可选，自动预览从模板提取到的正文/标题/页面规则）→ 一键排版下载。全程本地处理，不上传任何服务器。

Web UI 还支持**批量排版**：一次多选最多 20 篇草稿，实时进度条显示逐篇处理状态，完成后下载 zip（每篇排版结果 + 逐篇修改报告 + 汇总报告）。

### 方式二：命令行（高级/批量）

```bash
pip install -r requirements.txt
python -m src.main 草稿.docx --template 学校模板.docx -o 排版后.docx -r 报告.md
python -m src.main 草稿.docx -o 排版后.docx        # 无模板，用通用国标默认值
```

### 打包 exe（含 Web UI）

```bash
pip install pyinstaller
pyinstaller --onefile --name paper-format --paths . \
    --add-data "webui/static;webui/static" --clean --noconfirm paper_format_cli.py
# 产物：dist/paper-format.exe
#   双击 → 打开浏览器 Web UI（普通用户）
#   带参数 → CLI 排版（高级用法）
```

## 试跑与回归测试

```bash
python samples/make_samples.py    # 生成示例草稿和模板
python -m src.main samples/draft_sample.docx --template samples/template_sample.docx \
    -o samples/out.docx -r samples/report.md

python tests/run_checks.py        # 边界场景回归测试（53 项断言，含 txt/md/html 适配与类型嗅探）
python tests/real_template_test.py # 真实高校模板端到端测试（6 模板 18 项断言）
python tests/real_draft_test.py    # 真实乱格式草稿恢复测试（6 项断言）
python tests/webapi_test.py        # Web API 集成测试（25 项断言，含真实 .doc 自动转换，本地起真实服务）
```

## 真实模板适配（已实测）

`samples/real_templates/` 收录 6 个从高校官网下载的真实论文模板，端到端测试全部通过（提取规则 → 排版 → 内容零改动）：

| 模板 | 来源（高校官网，可靠） |
|---|---|
| 东南大学本科毕业设计参考模板 | jwc.seu.edu.cn（2025年3月修订） |
| 南航本科毕业设计撰写规范×2 | aao.nuaa.edu.cn（2026年3月修订） |
| 上海交大电院开题答辩评审表 | sais.sjtu.edu.cn |
| 常州大学毕业论文撰写规范×2 | jwc.cczu.edu.cn（2025修订） |

下载方式：高校官网"毕业论文模板"页面 → 右键 docx 链接另存。可自行添加更多学校模板到该目录后重跑测试。

辅助脚本 `scripts/download_templates.py` 列出已知高校模板清单与本地检查情况：

```bash
python scripts/download_templates.py --list    # 列出约 60 所高校模板与下载方式
python scripts/download_templates.py --check   # 检查 samples/real_templates/ 已有模板
python scripts/download_templates.py --auto    # 自动下载已知直链的模板（其余需手动）
```

## 命令行参数

| 参数 | 说明 |
|---|---|
| `draft` | 草稿路径（.docx / .txt / .md，老式 .doc 请先另存为 .docx；必填） |
| `-t, --template` | 学校格式模板 docx |
| `-o, --out` | 输出路径（默认 `草稿_已排版.docx`） |
| `-r, --report` | 修改报告 md 路径 |
| `--no-toc` | 不生成目录 |
| `--replace-toc-placeholder` | 删除原目录占位段（触发硬差异，需配 `--force`） |
| `--strict` | 兼容保留（默认已是严格模式） |
| `--force` | 内容校验不通过仍强制输出（高风险，慎用） |

## 已知限制

- 摘要区域正文保持原格式不动（安全优先）；封面在无结构标记时靠"开头居中段"启发式识别
- 表格/图题注、公式编号识别依赖固定模式（`表 N-N`/`图 N-N` 题注行、行尾编号公式段）；无编号题注暂不处理
- **老式 .doc 与加密 docx** 按魔数识别并引导"另存为 .docx"，不自动转换（避免损坏原文件）
- TOC 域需要用户在 Word 中手动"更新域"
- 结构识别支持：摘要/目录/参考文献/致谢 关键词 + 第X章/第1章/一、/N 概述/（一）/1.1 式编号 + Heading/标题 样式名
