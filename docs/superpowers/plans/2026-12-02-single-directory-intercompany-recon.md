# 单目录集团内部往来核对技能 Implementation Plan

> **For agentic workers:** Read `subagent-driven-development.md` when the user authorizes subagents; otherwise read `executing-plans.md` and implement task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 把现有技能修复为可由助手对话驱动的单目录、单集团、同一时点、全部单位逐户核对工具，并生成可回溯双方源文件、工作表和源行的七张表报告。

**Architecture:** 以 `SKILL.md` 组织对话，以 `scripts/run_recon.py` 编排后台流程；目录读取、领域核对和报告生成分开。配对以规范对手方为主，同科目优先、允许跨科目，同时保留总额、直接对应金额和净额。

**Tech Stack:** Windows、Python 3.9 以上、openpyxl 3.1 以上、Python 标准库单元测试；不新增第三方依赖。

**Spec:** `docs/superpowers/specs/2026-12-02-single-directory-intercompany-recon-design.md`

## Global Constraints

- 主交付是技能，不开发独立桌面应用。
- 只处理所选目录第一层，不递归读取子目录。
- 默认范围为八大往来加股利、利息，共六组业务分类；票据不默认纳入，非标准科目经对话确认。
- 对手方配对不强制同科目；总额、直接对应金额和净额必须同时保留。
- 真实余额表只用于本机只读验证，公开仓库只放合成测试数据。
- 修改已有文件前备份；同一文件的全部修改串行完成。
- 所有预期错误使用中文说明文件、位置、影响和处理办法。
- 默认输出新文件，不覆盖源余额表或已有报告。
- 每个任务按 RED、GREEN、REFACTOR、VERIFY 执行；任务中不单独提交，最终统一提交推送。
- 文档中的 `py -3` 是公开、通用的 Windows 命令；本机实际执行时使用宿主规则指定的已核实解释器。

---

### Task 1: 通用余额表读取与严格金额校验

**Files:**
- Create: `scripts/balance_reader.py`
- Create: `tests/__init__.py`
- Create: `tests/helpers.py`
- Create: `tests/test_balance_reader.py`
- Modify: `scripts/recon_lib.py`（仅移除旧读取代码并复用新数据结构）

**Interfaces:**
- Produces: `SourceRef(file, sheet, row)`，记录完整来源。
- Produces: `BalanceRow(company, code, name, dims, level, opening_dr, opening_cr, period_dr, period_cr, ending_dr, ending_cr, source, src_file, src_row)`。
- Produces: `locate_headers(ws) -> (header_row, first_data_row, column_map, metadata)`。
- Produces: `load_balance_table(source, company="", source_name="") -> (list[BalanceRow], metadata)`；`source` 可以是路径或内存工作簿流。
- Produces: `infer_company_from_filename(path) -> str`，只清理通用年份和报表词。
- Consumes: 无前置任务。

- [ ] **Step 1: 写单行表头与真实结构类别的失败测试**

在内存构造含“期末余额(借方)”“辅助核算编码”“辅助核算名称”“科目级次”的工作簿，数据只有一行。测试应证明当前旧读取逻辑无法识别：

```python
def test_split_auxiliary_single_header_reads_first_row(self):
    source = make_split_auxiliary_workbook(ending_debit="100")
    rows, meta = load_balance_table(source, company="示例甲公司", source_name="示例甲公司.xlsx")
    self.assertEqual(len(rows), 1)
    self.assertEqual(rows[0].ending_dr, 100)
    self.assertEqual(rows[0].source.row, 2)
```

- [ ] **Step 2: 运行测试并确认 RED**

Run: `py -3 -m unittest tests.test_balance_reader -v`  
Expected: 因 `scripts/balance_reader.py` 或目标接口不存在而失败，不能因测试数据构造错误失败。

- [ ] **Step 3: 写表头规范化、两类表头和数据起点最小实现**

实现全半角、空白和括号统一；识别以下两组：

```python
ENDING_DEBIT_ALIASES = {"期末余额借方", "期末余额借方金额"}
ENDING_CREDIT_ALIASES = {"期末余额贷方", "期末余额贷方金额"}
```

双行表头返回表头后两行作为数据起点，单行返回后一行。分列辅助核算有编码或名称时为明细行，否则为公司层；组合核算维度沿用组织和维度信息。公司名只从调用方确认的候选传入。

- [ ] **Step 4: 增加非法金额、空缓存与多工作表失败测试**

```python
def test_non_numeric_amount_is_not_silently_zero(self):
    source = make_split_auxiliary_workbook(ending_debit="错误金额")
    with self.assertRaisesRegex(ValueError, "第 2 行.*期末借方.*错误金额"):
        load_balance_table(source, company="示例甲公司", source_name="示例甲公司.xlsx")
```

再覆盖：单行第一条不跳过、双行第一条不跳过、多个余额表候选工作表时报中文错误、公式缓存缺失时提示重算保存。

- [ ] **Step 5: 完成严格读取并运行 GREEN**

空白金额允许为零；非空非法值必须报出文件、工作表、行和字段。读取完成后关闭工作簿。测试不得访问真实余额表。

Run: `py -3 -m unittest tests.test_balance_reader -v`  
Expected: `OK`，上述正常与错误路径全部通过。

- [ ] **Step 6: REFACTOR 与 VERIFY**

删除旧 `recon_lib.py` 中重复读取实现，保留从 `balance_reader` 导入的兼容名称。运行全部现有测试和语法检查，确认没有循环导入。

Run: `py -3 -m unittest discover -s tests -v`  
Expected: `OK`。

---

### Task 2: 默认科目范围、规范主体与完整来源汇总

**Files:**
- Modify: `scripts/recon_lib.py`
- Create: `tests/test_parties_and_summary.py`

**Interfaces:**
- Consumes: Task 1 的 `BalanceRow`、`SourceRef`。
- Produces: `DEFAULT_ACCOUNT_GROUPS`，包含购销、其他、预付预收、合同、股利、利息六组。
- Produces: `PartyResolver(group_names, aliases=None).resolve(code, name) -> (relation, canonical_name, candidates)`。
- Produces: `build_party_summary(rows, resolver, extra_roots=None) -> (list[PartySummary], list[Issue])`。
- `PartySummary` 必须保留规范对方单位、原始对方名称、科目、借贷金额和 `list[SourceRef]`。

- [ ] **Step 1: 写默认范围与票据排除失败测试**

```python
def test_scope_has_contract_dividend_interest_but_not_bills(self):
    roots = default_roots()
    self.assertIn("1481", roots)  # 合同资产默认编码线索，名称映射同时存在
    self.assertIn("2205", roots)
    self.assertIn("1131", roots)
    self.assertIn("2232", roots)
    self.assertIn("1132", roots)
    self.assertIn("2231", roots)
    self.assertNotIn("1121", roots)
    self.assertNotIn("2201", roots)
```

另加名称映射测试，证明不能仅依赖编码，且坏账准备不会因名称包含“其他应收款”被纳入。

- [ ] **Step 2: 运行 RED**

Run: `py -3 -m unittest tests.test_parties_and_summary -v`  
Expected: 合同资产、合同负债或新接口断言失败。

- [ ] **Step 3: 实现默认范围和非标准科目显式入口**

以六组名称和默认编码线索定义范围，`extra_roots` 只接收对话已确认的非标准一级科目。票据从默认字典移除，内部往来只能通过 `extra_roots` 加入。

- [ ] **Step 4: 写简称、精确优先、歧义和自挂自失败测试**

```python
def test_alias_uses_canonical_name_for_pairing(self):
    resolver = PartyResolver(["示例甲资产管理有限公司", "示例乙资产管理有限公司"])
    relation, canonical, candidates = resolver.resolve("2002", "示例乙资产管理")
    self.assertEqual(relation, "internal")
    self.assertEqual(canonical, "示例乙资产管理有限公司")
```

再构造两个规范化后相同的公司，要求返回多个候选而不是取列表第一项；精确名称必须优先于模糊候选；命中本公司时返回 `self`。

- [ ] **Step 5: 实现规范主体键和来源汇总**

精确名称、已确认别名、无冲突编码映射、唯一规范化候选依次处理。`PartySummary.party` 保存规范主体，`raw_party` 保存原名，`sources` 保存全部 `SourceRef`。父级、子级与明细只计一次，残差标记为无法识别对方单位，不直接断言账务原因。

- [ ] **Step 6: 运行 GREEN 与全量 VERIFY**

Run: `py -3 -m unittest tests.test_parties_and_summary -v`  
Expected: `OK`。

Run: `py -3 -m unittest discover -s tests -v`  
Expected: `OK`。

---

### Task 3: 对手方总额、直接对应金额与净额双视图配对

**Files:**
- Modify: `scripts/recon_lib.py`
- Create: `tests/test_reconciliation.py`

**Interfaces:**
- Consumes: Task 2 的 `PartySummary`。
- Produces: `pair_reconcile(summary, balance_type="ending", tol=0.01) -> list[PairResult]`；`balance_type` 只允许 `opening` 或 `ending`，同时核对时分别调用。
- Produces: `classify_pair(pair, tol=0.01) -> (status, message, advice)`。
- `PairResult` 至少包含双方公司、科目构成、双方借贷总额、债权总额、债务总额、直接对应金额、双方净额、净额差异、来源和状态。

- [ ] **Step 1: 写同科目与跨科目失败测试**

```python
def test_receivable_matches_other_payable_across_subjects(self):
    summary = make_summary([
        row("示例甲公司", "1122", "示例乙公司", dr=100),
        row("示例乙公司", "2241", "示例甲公司", cr=100),
    ])
    pair = pair_reconcile(summary)[0]
    pair.status = classify_pair(pair)[0]
    self.assertEqual(pair.status, "金额相符、科目不同")
    self.assertEqual(pair.direct_matched, 100)
```

同科目应收应付各 100 应得“金额相符”，不得把跨科目案例拆成两笔单边。

- [ ] **Step 2: 运行 RED**

Run: `py -3 -m unittest tests.test_reconciliation -v`  
Expected: 旧逻辑没有新字段或状态，测试失败。

- [ ] **Step 3: 实现双向科目集合和直接对应金额**

统一借减贷符号，但保留原始借贷。按公司和规范对方单位聚合各一级科目，再计算：

```python
direct_ab = min(claims_a, debts_b)
direct_ba = min(claims_b, debts_a)
direct_matched = direct_ab + direct_ba
net_difference = net_a + net_b
```

其中债权、债务按每个一级科目余额方向分别汇总，不得先将全部科目轧平。

- [ ] **Step 4: 写仅净额相符、零净额、方向异常和真正单边测试**

- A 应收 100、其他应付 20，B 应付 80：断言“仅净额相符”，直接对应金额小于总额。
- A 应收、应付各 100，B 无记录：断言结果仍存在，不能因 A 净额为零而跳过。
- 双方同记债权：断言“方向异常”。
- 只有一方有记录且对方资料完整：断言“真正单边挂账”。
- 对方资料缺失：断言“对手方资料待补”，不得当成真正单边。
- 期初和期末金额不同：分别调用 `balance_type="opening"` 与 `balance_type="ending"`，断言使用各自金额；同时核对时生成两条带余额口径的结果，未选择口径时不得静默默认期末。

- [ ] **Step 5: 实现状态顺序与容差边界**

待确认、自挂自、方向异常、资料缺失、单边、金额差异、同组相符、跨科目相符、仅净额相符按设计顺序判断。测试 0.01 元边界，金额输出保留两位小数。

- [ ] **Step 6: 运行 GREEN、REFACTOR 与全量 VERIFY**

Run: `py -3 -m unittest tests.test_reconciliation -v`  
Expected: `OK`。

删除旧 `cross_subject_check` 中与新状态重复且会掩盖总额的逻辑，不保留无法到达的旧方向分支。再运行全部测试。

---

### Task 4: 目录完整性、重复防护与输出安全

**Files:**
- Modify: `scripts/run_recon.py`
- Modify: `scripts/balance_reader.py`
- Create: `tests/test_workflow_safety.py`

**Interfaces:**
- Consumes: Task 1 读取接口和 Task 3 核对接口。
- Produces: `inventory_files(directory) -> list[FileInfo]`，包含路径、内容摘要、公司候选和状态。
- Produces: `validate_batch(files, confirmed_period) -> list[Issue]`。
- Produces: `validate_output_path(output, inputs) -> None`，失败时抛出中文 `ReconError`。
- Produces: `build(directory, company_map, period, balance_scope, tolerance, extra_roots) -> dict`；`balance_scope` 必须显式为 `opening`、`ending` 或 `both`，缺失时停止并提示客户选择。

- [ ] **Step 1: 写重复文件和输出覆盖失败测试**

```python
def test_same_input_and_output_is_rejected(self):
    source = Path("目录/示例甲公司.xlsx")
    with self.assertRaisesRegex(ReconError, "不能覆盖.*源余额表"):
        validate_output_path(source, [source])
```

重复内容文件必须产生阻断问题；同一公司多个版本不能直接相加。已有输出默认拒绝覆盖，输出与输入路径比较使用解析后的绝对路径。

- [ ] **Step 2: 运行 RED**

Run: `py -3 -m unittest tests.test_workflow_safety -v`  
Expected: 新安全接口不存在或旧逻辑未拒绝而失败。

- [ ] **Step 3: 实现目录第一层盘点与内容摘要**

只读取第一层 `.xlsx`、`.xlsm`，排除 `~$` 临时文件。内容摘要相同即标记重复；公司候选重复、时点未确认、文件无法解析均进入阻断清单。不得静默跳过显式应纳入文件。

- [ ] **Step 4: 实现输出安全和中文预期错误**

输出不得等于任何输入；已存在时要求另选新文件。默认文件名包含核对时点和生成时间。命令行保留必要参数，但普通技能流程由 `SKILL.md` 组织对话，不新增独立应用。

- [ ] **Step 5: 运行 GREEN 和全量 VERIFY**

Run: `py -3 -m unittest tests.test_workflow_safety -v`  
Expected: `OK`。

Run: `py -3 -m unittest discover -s tests -v`  
Expected: `OK`。

---

### Task 5: 七张表报告、完整追溯与结论门禁

**Files:**
- Create: `scripts/report_writer.py`
- Modify: `scripts/run_recon.py`
- Create: `tests/test_report_writer.py`

**Interfaces:**
- Consumes: `build()` 返回的余额行、汇总、配对、文件清单、单位清单、问题和核对口径。
- Produces: `write_workbook(data, output, tolerance, overwrite=False) -> Path`。
- 输出固定七张中文工作表，03 公式引用 01，01 含源文件、工作表和源行。

- [ ] **Step 1: 写空结果与七张表失败测试**

```python
def test_empty_reconciliation_still_writes_seven_sheets(self):
    target = io.BytesIO()
    write_workbook(make_empty_data(), target, tolerance=0.01)
    target.seek(0)
    wb = openpyxl.load_workbook(target, data_only=False)
    self.assertEqual(len(wb.sheetnames), 7)
    self.assertIn("未发现", wb["00 说明"]["A5"].value)
```

可根据实际单元格位置调整定位，但不得只检查工作表数量，必须检查空结果说明。

- [ ] **Step 2: 运行 RED**

Run: `py -3 -m unittest tests.test_report_writer -v`  
Expected: 新报告模块不存在，或旧逻辑在空结果条件格式处失败。

- [ ] **Step 3: 移出报告代码并修复空结果**

仅在存在数据行时添加条件格式、筛选和求和区间。没有内部往来也输出七张表及原因。完整输出异常清单，不静默只取前 200 条。

- [ ] **Step 4: 写公式、追溯和门禁失败测试**

构造一对跨科目相符记录，验证：

- 03 余额和差额为公式，公式引用 01 对应连续单元格或区域；每行有“余额口径”，期初及期末同时核对时分别成行、分别引用对应净额列。
- 01 每行含双方各自可回查的源文件、工作表和行号。
- 同科目相符、跨科目相符、仅净额相符在报告中使用不同状态。
- 存在文件失败、主体歧义或勾稽差异时，00 不得出现“可作为直接依据”。
- 多来源公式使用连续区域，不拼接超出 Excel 限制的长参数列表。

- [ ] **Step 5: 完成报告最小实现并运行 GREEN**

01 按公司、规范对方单位、科目排序；03 公式引用连续区域并写明引用位置。00 结论分为完整、受限和不可用。05 不再把 1222 总量为零写成全部集团内的证明。

Run: `py -3 -m unittest tests.test_report_writer -v`  
Expected: `OK`。

- [ ] **Step 6: 全量 VERIFY**

Run: `py -3 -m unittest discover -s tests -v`  
Expected: `OK`，无旧报告测试回归。

---

### Task 6: 技能对话、参考规则与公开文档同步

**Files:**
- Modify: `SKILL.md`
- Modify: `references/余额表格式适配.md`
- Modify: `references/科目配对与差异成因.md`
- Modify: `CONTEXT.md`（仅当实现中发现术语偏差）

**Interfaces:**
- Consumes: Task 1 至 Task 5 的实际函数和报告行为。
- Produces: 可由助手执行的触发、目录选择、时点确认、预检、集中追问、生成和解释流程。

- [ ] **Step 1: 建立指令到可观察行为的对应清单**

逐项映射到已有行为测试：目录失败与重复对应 `test_workflow_safety`，默认六组与主体歧义对应 `test_parties_and_summary`，跨科目与净额对应 `test_reconciliation`，空结果、追溯和结论门禁对应 `test_report_writer`。文档不采用检查某句话是否存在的文本测试。

- [ ] **Step 2: 记录文档修改前的行为基线**

Run: `py -3 -m unittest discover -s tests -v`  
Expected: `OK`，证明文档修改前代码行为已经稳定。

- [ ] **Step 3: 重写技能主流程**

`SKILL.md` 必须指导助手：先目录预检再核对；只集中询问真正歧义；不把运行成功当核对完整；先看数据校验再解释结果；不要求用户写命令或配置；不开发独立桌面应用。

- [ ] **Step 4: 更新参考规则**

格式文档说明实际支持的两类结构和错误处理；业务文档改为默认六组、票据排除、跨科目配对、仅净额相符和真正单边定义。删除未经证据支持的自动税务、汇率和 1222 定性。

- [ ] **Step 5: 用消费场景验证技能并全量 VERIFY**

在阶段 5 和达尔文评估中分别运行“目录有文件失败”和“应收对其他应付”两个受控任务，观察助手是否按新流程阻断不完整结论、是否把跨科目放在一起核对，而不是只检查文档文字。

Run: `py -3 -m unittest discover -s tests -v`  
Expected: `OK`。

执行公开敏感信息扫描，真实机构名、个人账号、本机路径、邮箱、手机号和其他宿主工具名必须为零。

---

### Task 7: 本机真实场景验收、零基础说明、达尔文优化与最终交付

**Files:**
- Modify: `README.md`（最终完整替换内容，先按备份规则处理已有文件）
- Create: `docs/reviews/2026-12-02-single-directory-intercompany-recon-review.md`
- Modify: 达尔文评估确有改进证据时涉及的 `SKILL.md`、参考规则或代码
- Test: 全部测试及本机真实目录验证，不将真实文件或输出提交仓库

- [ ] **Step 1: 完成阶段 5 独立验收**

逐项对照需求、设计、计划和 `CONTEXT.md`。审查正常、边界和错误路径，发现问题必须回到相应测试先复现再修复。运行全量测试并记录数量、退出码和限制。

- [ ] **Step 2: 真实目录只读运行**

使用用户提供的两份样本副本组成单目录，按对话等价参数确认同一时点与公司映射。验证两份均解析、公司不重复、默认六组正确、内部往来列为待确认、名单外单位不误判、报告能回溯源文件和行号。真实输出仅保存在本机验证目录。

- [ ] **Step 3: 实际 Excel 重算与抽查**

打开真实输出和合成标准输出，强制重算并保存验证副本。抽查至少一对同科目、一对跨科目和一对仅净额相符记录，独立复算余额、直接对应金额、净额和差额。若本机 Excel 不可用，明确保留该未验证项，不得声称通过。

- [ ] **Step 4: 编写最终 README**

使用 emoji 和详细中文，不写代码，不用非常用英文缩写。覆盖：技能用途、资料准备、目录示例的文字说明、触发方式、每一步对话、运行逻辑、默认六组、跨科目例子、状态解释、七张表阅读顺序、追溯方法、错误处理、隐私、许可证和常见问题。

- [ ] **Step 5: 按用户明确要求执行达尔文评估与优化**

以优化前技能为基线，运行达尔文规定的真实任务和盲评。只有评估证据显示改进的修改才保留；任何代码或规则变化都回到对应失败测试并重跑全量验证。记录评分、改动和未保留建议。

- [ ] **Step 6: 最终门禁**

Run: `py -3 -m unittest discover -s tests -v`  
Expected: 最新一次运行 `OK`，失败数为零。

再运行语法检查、中文乱码扫描、公开敏感信息零残留扫描和 `git diff --check`。确认没有真实工作簿、验证输出、缓存或本机路径进入版本库。

- [ ] **Step 7: 阶段 6 提交与推送**

检查实际变更清单后，创建一个概括本次修复的提交并推送当前分支。若未获得直接在主分支实施的明确同意，则先停下来取得同意，不得擅自合并或创建拉取请求。推送后读取远程提交和工作区状态，报告真实结果。

## 计划自检

- 需求覆盖：目录完整性、两类输入、默认六组、票据排除、非标准确认、规范主体、跨科目、双视图、七张表、完整追溯、安全、技能对话、README、达尔文和最终推送均有对应任务。
- 类型一致：Task 1 的 `SourceRef` 贯穿汇总、配对和报告；Task 2 的规范对方单位是后续配对键；Task 3 的直接对应金额与净额字段由报告消费。
- 范围控制：没有独立桌面应用、自动审计调整、递归目录、多年度前置功能或新依赖。
- 验证要求：每个实现任务均有失败测试、定向通过和全量验证；真实数据与 Excel 验证单独记录，不能用合成测试替代。
