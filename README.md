# monthly-report — 月报制作技能

一个用于 **WorkBuddy / Claude Code 等支持 Agent Skills 的平台** 的技能包：把每月重复的「验收单报表」制作流程固化成一条命令跑完的流水线。

对 `验收单报表.xlsx` 执行 **步骤 1-17** 的标准清洗与加工，全程无需人工干预。

## 功能

| 步骤 | 动作 |
|---|---|
| 1 | 物料编码列转数字（文本型数字、全角、空格自动归一化） |
| 2 | 按「验收单创建人」白名单（19 人）筛选，删除其余行 |
| 3 | 新建「验收单编号去重」表：A 列去重编号，B1=去重数、B2=数据行数 |
| 4 | 物料编码移到第 1 列 |
| 5 | 在「物资类别」左侧新建「验收物资类别」列 |
| 6-7 | 读查表文件**自算三级分类**（不写外部公式） |
| 8 | 供应商名称剪切到「验收物资类别」左侧 |
| 9 | 物料描述剪切到「验收物资类别」左侧 |
| 10-12 | 「验收物资类别」落成为唯一一列静态值 |
| 13 | 指定供应商 → `备品备件-生产辅助车辆备件` |
| 14 | 指定供应商 → `日常材料-常规油脂` |
| 15 | 物料描述含钢材关键字 **且** 供应商在名单内 → `日常材料-通用钢材` |
| 16 | 仍为 `#N/A` **且** 供应商在名单内 → `日常材料-杂项材料` |
| 17 | 在去重表 D/E 列汇总各分类数量 |

最终输出 **30 列**，列序：

```
A 物料编码 | B 公司 | C SAP订单号 | D 供应商名称 | E 物料描述 | F 验收物资类别
| G 物资类别 | H 合同/订货函编号 | …（其余保持原相对顺序）
```

## 设计要点：为什么用脚本而不是 Excel 公式

传统做法是在 Excel 里写入**跨工作簿 VLOOKUP**：

```
=VLOOKUP(A2,'D:\...\[验收物资类别.xlsx]Sheet2'!$B$2:$G$17870,6,0)
```

这会带来两个必须人工介入的问题：

1. 文件含外部链接 → 每次打开都弹「**此工作簿已引用其他表格数据，是否更新…**」，必须手动点「更新」。
2. 未点更新时公式缓存是 `#REF!`，导致后续「粘贴为数值」取不到值。

本技能改为**脚本直读查表文件、自建索引匹配**，把结果作为**静态值**写入：

- 已用真实数据 6001 行与 Excel 的 VLOOKUP 逐一比对，**完全一致（0 偏差，含 1314 个 `#N/A`）**
- 产物**不含任何外部链接、不含任何公式**，打开不再弹窗
- **步骤 1-17 可一次跑完，零人工干预**

代价：没有公式列可回溯。若需留带公式的副本，可另行导出，但那份打开时仍会弹更新提示——两者不可兼得。

## 安装

### 方式一：下载 ZIP（推荐）

**[⬇ monthly-report-skill.zip](https://github.com/springxian163/monthly-report-skill/releases/latest/download/monthly-report-skill.zip)**（约 22 KB）

上面这个链接**始终指向最新版**。也可以从 [Releases 页面](https://github.com/springxian163/monthly-report-skill/releases) 或仓库内
[`monthly-report-skill.zip`](monthly-report-skill.zip) 下载。

1. 解压得到 `monthly-report/` 目录
2. 把整个 `monthly-report` 目录放进平台的 skills 目录：

   | 平台 | 技能目录 |
   |---|---|
   | WorkBuddy | `~/.workbuddy/skills/`（Windows：`C:\Users\<你>\.workbuddy\skills\`） |
   | Claude Code | `~/.claude/skills/` |

   最终结构应为：

   ```
   ~/.workbuddy/skills/monthly-report/
   ├── SKILL.md
   ├── README.md
   ├── LICENSE
   └── scripts/
       ├── build_monthly_report.py
       ├── validate_monthly_report.py
       └── fix_formula_equals.py
   ```

3. 重启或新开一个对话，说「运行月报技能」即可触发。

### 方式二：克隆

```bash
git clone https://github.com/springxian163/monthly-report-skill.git
cp -r monthly-report-skill ~/.workbuddy/skills/monthly-report
```

### 方式三：只取需要的文件

技能其实只需要两个文件，可直接右键另存：

- [`SKILL.md`](SKILL.md)
- [`scripts/build_monthly_report.py`](scripts/build_monthly_report.py)

按上面的目录结构放好即可（`scripts/` 是子目录名，不能改）。

## 使用

脚本只用 Python 标准库，**Python 3.8+ 均可**，无需安装任何依赖。

```bash
python scripts/build_monthly_report.py --report "D:/仲泰/仲泰2026/11月/月报/验收单报表.xlsx"
```

| 参数 | 说明 | 默认 |
|---|---|---|
| `--report` | **必填**，原始验收单报表路径 | — |
| `--lookup` | 查表文件路径 | `D:/仲泰/仲泰2025/验收物资类别.xlsx` |
| `--lookup-sheet` | 查表工作表名 | `Sheet2` |
| `--main-sheet` | 数据工作表名 | `0` |
| `--out` | 输出路径 | `<报告同目录>/<原名>.new.xlsx` |
| `--dry-run` | 只统计不写文件 | 关 |

脚本**绝不改动源文件**，只写 `<原名>.new.xlsx`，并在标准输出打印 JSON 统计。

**建议流程**：先 `--dry-run` 核对统计 → 正式生成 → 逐格校验 → 备份 → 替换原文件。

## 配置

所有名单与规则集中在 `scripts/build_monthly_report.py` 顶部的「配置区」：

| 变量 | 用途 |
|---|---|
| `CREATOR_WHITELIST` | 步骤 2 的 19 人白名单 |
| `S13` / `CAT13` | 步骤 13 供应商与分类 |
| `S14` / `CAT14` | 步骤 14 供应商与分类 |
| `S15` / `CAT15` / `STEEL_KEYWORDS` | 步骤 15 供应商、分类与钢材关键字 |
| `S16` / `CAT16` | 步骤 16 供应商与分类 |
| `SUMMARY_CATS` | 步骤 17 要汇总的分类（顺序即 D1:D4 写入顺序） |
| `DEFAULT_LOOKUP` / `DEFAULT_LOOKUP_SHEET` | 查表文件与工作表 |

## 环境适配

本技能默认的路径与名单来自某个具体业务场景，移植时请修改：

- `DEFAULT_LOOKUP` 指向你自己的查表文件
- `CREATOR_WHITELIST` 以及 `S13`/`S14`/`S15`/`S16` 改为你的实际名单
- 查表列含义默认为：A=供应商名称、**B=物料编码**、C=物料描述、D=单位、E=一级分类、F=二级分类、**G=三级分类**（返回 G 列）
- 数据工作表名默认为 `0`，可用 `--main-sheet` 指定

查表区间的末行由脚本自动探测，无需手工维护。

## 目录结构

```
.
├── SKILL.md                          # 技能定义（触发条件、流程、注意事项）
├── scripts/
│   ├── build_monthly_report.py       # 一键流水线：步骤 1-17
│   ├── validate_monthly_report.py    # 产物严格校验（含行号完整性）
│   └── fix_formula_equals.py         # 工具：修正公式「多半等号」bug（手工补公式时才用）
├── LICENSE
└── README.md
```

## 兼容性说明

脚本同时兼容两种输入文件：

- **真实原始文件**（29 列，无「验收物资类别」列）→ 自动新建该列与去重表
- **中间态文件**（已含同名列）→ 沿用其位置并覆盖值

已有辅助工作表（如用户自建的名单表）会被保留不动。

单元格文本格式亦全部兼容，无需预处理：

| 格式 | 说明 |
|---|---|
| 共享字符串 `t="s"` | Excel 常规导出 |
| 内联字符串 `t="inlineStr"` | **WPS 另存/导出**常见；文本可能是 `&#20844;` 这类数字字符引用，脚本用 `html.unescape` 正确解码 |

## 更新日志

- **v1.0.2　2026-10-14**　**修复「数据丢失」**：步骤 2 删行后只重编了单元格行号、未重写 `<row>` 的 `r` 属性，WPS 按行的 `r` 定位数据，行号错位导致后面的行互相覆盖（2529 行只显示 737 行）。新增 `fix_row_attrs()` 重写连续行号，并把「行号完整性」纳入校验清单。**强烈建议升级。**
- **v1.0.1　2026-10-14**　兼容 WPS 导出的 `inlineStr` 文件：修复此前「表头读取为空」直接报错的问题（`cell_value` 支持 `t="inlineStr"`、文本解码改用 `html.unescape`、步骤 1 把 `inlineStr` 一并按文本型转数字）
- **v1.0.0　2026-10-14**　首版：步骤 1-17 一键流水线、脚本自算查表（不写外部公式）

## 校验（强烈建议）

改完数据一定要**独立校验**，不能只看脚本自己打印的统计——内容对了行号仍可能错。

```bash
python scripts/validate_monthly_report.py <源文件> <产物文件>
```

退出码 `0` 表示全部通过。检查 9 项，其中最关键的是**行号完整性**：每个 `<row>` 的 `r`
必须是连续行号 `1..N`，且每个 `<c>` 的行号等于其所属 `<row>` 的 `r`
（WPS/Excel 按行的 `r` 属性定位，这项不一致会直接表现为「数据丢了」）。

## License

[MIT](LICENSE)
