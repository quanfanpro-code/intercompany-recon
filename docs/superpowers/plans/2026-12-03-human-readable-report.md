# 人类可读的内部往来核对报告 Implementation Plan

> **For agentic workers:** Read `subagent-driven-development.md` when the user authorizes subagents; otherwise read `executing-plans.md` and implement task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 在不改变核对算法的前提下，将报告重排为前两张直接展示结论与处理动作、后五张负责解释与追溯的七张表。

**Architecture:** 保留 `build()` 和配对结果，仅在 `report_writer.py` 增加统一处理分类、信息分层和内部链接。05 继续承担技术计算，06 分开金额汇总与完整来源明细，避免另一套计算和来源重复计数。

**Tech Stack:** Windows、Python 3.9 以上、openpyxl 3.1 以上、Python 标准库单元测试、Microsoft Excel 重算与查看；不新增依赖。

**Spec:** `docs/superpowers/specs/2026-12-03-human-readable-report-design.md`

## Global Constraints

- 不改变科目范围、主体识别、配对算法和期初期末口径。
- 保留全部逐户记录、异常和来源，不靠删减制造简洁。
- 00 第一屏回答结果，01 回答下一步动作，02 不超过 10 列。
- 金额只在 06 的汇总金额行参与计算，来源明细行不参与金额汇总。
- 不新增依赖、独立应用或额外输出文件。
- 修改已有文件前备份，最终同步更新 README、技能说明、参考规则与测试。
- 使用测试驱动：先确认新版测试因旧结构失败，再做最小实现并全量验证。
- 当前在 main 工作，最终统一提交并推送，不创建中途混合提交。

---

### Task 1: 建立统一的处理分类与总体结论

**Files:**
- Modify: `scripts/report_writer.py`
- Create: `tests/test_report_layout.py`

**Interfaces:**
- Produces: `build_action_items(data) -> list[dict]`。
- Produces: `summarize_report(data) -> dict`，含总对数、纯金额相符、科目关注、需要处理、资料问题和总体结论。
- 每个处理事项包含：分类、优先级、余额口径、双方、净额差异、涉及总额、双方科目、建议、关联逐户记录和关联问题。

- [ ] **Step 1: 写分类失败测试**

构造纯相符、跨科目、仅净额相符、金额差异、自挂自、资料待补和名称歧义：

```python
def test_action_items_exclude_pure_matches_and_keep_categories(self):
    items = build_action_items(make_mixed_data())
    self.assertNotIn("金额相符", {item["category"] for item in items})
    self.assertIn("需要处理", {item["category"] for item in items})
    self.assertIn("科目关注", {item["category"] for item in items})
    self.assertIn("资料问题", {item["category"] for item in items})
```

另断言纯相符不计入待处理、跨科目不冒充差异、资料待补不冒充错账、00 结论在资料受限时仍显示限制。

- [ ] **Step 2: 运行 RED**

Run: `py -3 -m unittest tests.test_report_layout -v`  
Expected: 新接口不存在而失败。

- [ ] **Step 3: 实现最小分类与结论**

按设计将需要处理、科目关注、资料问题和纯金额相符分开。需要处理按差额绝对值降序，资料问题不进入需要处理数量。

- [ ] **Step 4: 运行 GREEN 与全量验证**

Run: `py -3 -m unittest tests.test_report_layout -v`  
Expected: `OK`。

Run: `py -3 -m unittest discover -s tests -v`  
Expected: 除尚未修改的旧工作表名称测试外，其余测试通过；记录旧名称失败的预期原因。

---

### Task 2: 重排结论总览、待处理清单与逐户核对

**Files:**
- Modify: `scripts/report_writer.py`
- Modify: `tests/test_report_layout.py`
- Modify: `tests/test_report_writer.py`（新版名称与定位，不改业务预期）

**Interfaces:**
- Consumes: Task 1 的分类和结论。
- Produces: 00、01、02 的单元格、公式、分区和内部链接。
- Produces: `pair_positions[id(pair)] = (sheet, row)` 与 `calc_positions[id(pair)] = (sheet, row)`。

- [ ] **Step 1: 写前两张表失败测试**

```python
def test_front_sheets_answer_result_and_next_action(self):
    wb = save_and_load(make_mixed_data())
    self.assertEqual(wb.sheetnames[:2], ["00 结论总览", "01 待处理清单"])
    overview = wb["00 结论总览"]
    self.assertIn("需要处理", overview["A5"].value)
    self.assertLessEqual(wb["02 逐户核对"].max_column, 10)
```

再核对 00 的总对数与分类数量、01 无纯金额相符、02 全部逐户记录和分区、无事项空状态、期初期末分行、挂账与差额为公式、定位链接目标存在。

- [ ] **Step 2: 运行 RED**

Run: `py -3 -m unittest tests.test_report_layout -v`  
Expected: 旧表名、19 列或缺少分类与链接导致失败。

- [ ] **Step 3: 实现 00、01、02**

00 显示关键数字和下一步；01 固定 10 列并分三段；02 固定 9 列，挂账用“债权｜债务”公式引用 05，按需要处理、科目关注、金额相符分区。链接指向真实存在行，不生成假链接。

- [ ] **Step 4: 运行 GREEN 与全量验证**

Run: `py -3 -m unittest tests.test_report_layout -v`  
Expected: `OK`。

Run: `py -3 -m unittest discover -s tests -v`  
Expected: 新版布局测试通过；旧测试只保留业务行为并按新表名同步。

---

### Task 3: 重排科目构成、数据校验、计算明细与来源追溯

**Files:**
- Modify: `scripts/report_writer.py`
- Modify: `tests/test_report_layout.py`

**Interfaces:**
- Produces: 03 仅含需要进一步查看科目明细的记录。
- Produces: 04 中文状态及到 06 的定位。
- Produces: 05 的已验证计算公式。
- Produces: 06 汇总金额行、完整来源明细行和公司层控制数，以及各来源链接目标。

- [ ] **Step 1: 写来源拆分失败测试**

为一个汇总记录构造 1,500 条不同来源行：

```python
def test_many_sources_are_complete_without_giant_cells_or_duplicate_amounts(self):
    wb = save_and_load(make_many_sources_data(1500))
    self.assertLess(max_cell_text_length(wb["06 来源追溯"]), 1000)
    self.assertEqual(count_source_detail_rows(wb["06 来源追溯"]), 1500)
    self.assertEqual(count_amount_rows(wb["06 来源追溯"]), 1)
```

再检查 03 无纯相符、04 无 pending、05 仍按一级科目求净额、所有内部链接目标存在、来源行不包含金额。

- [ ] **Step 2: 运行 RED**

Run: `py -3 -m unittest tests.test_report_layout -v`  
Expected: 旧来源拼接、英文状态或缺少分区导致失败。

- [ ] **Step 3: 实现后四张表与来源索引**

03 只解释需要关注记录；04 使用中文状态；05 保留已验证计算；06 将金额行与每个来源明细分开，目录路径集中显示，文件名与工作表在明细中列出。

- [ ] **Step 4: 运行 GREEN 与全量验证**

Run: `py -3 -m unittest tests.test_report_layout -v`  
Expected: `OK`。

Run: `py -3 -m unittest discover -s tests -v`  
Expected: 全部测试通过，失败数为零。

---

### Task 4: 文档同步、真实验收与交付

**Files:**
- Modify: `SKILL.md`
- Modify: `README.md`
- Modify: `references/科目配对与差异成因.md`
- Create: `docs/reviews/2026-12-03-human-readable-report-review.md`

**Interfaces:**
- Consumes: 新版七张表及全部测试。
- Produces: 一致的阅读顺序、处理清单说明、来源追溯说明和验收证据。

- [ ] **Step 1: 更新技能与说明文档**

`SKILL.md` 改为先读 00、01，再看 02，最后按需查看 03 至 06。README 保持表情符号、无代码和通俗说明，解释第一屏数字、待处理分类、逐户分区、表内跳转与来源明细。清理旧工作表名称和旧阅读顺序。

- [ ] **Step 2: 真实样本端到端生成**

用真实目录分别生成期初及期末报告，检查七张表、记录数量、来源数量、无超长单元格、中文状态和空状态。真实文件只读，公开仓库不加入真实报告。

- [ ] **Step 3: Microsoft Excel 重算与公式复核**

完整重算合成和真实报告，逐格比较双方债权、债务、直接对应金额、净额和差额与 Python 独立计算，确认来源拆行没有造成重复或遗漏。

- [ ] **Step 4: 实际查看前两张表**

在 Excel 中打开 00 和 01，确认第一屏可直接读出结论、数量与下一步；检查列宽、换行、空值、错误值、链接文本和阅读顺序。必要时回到布局任务调整，并重新运行测试。

- [ ] **Step 5: 写验收报告并做最终门禁**

记录改动、测试数量、真实 Excel 证据、视觉检查和剩余限制。运行全部测试、语法检查、`git diff --check`、README 约束检查和公开脱敏零残留扫描。

- [ ] **Step 6: 提交与推送**

检查变更清单，创建一个“优化内部往来核对报告阅读层级”的提交并推送 main。核对远程提交号和工作区状态，不创建拉取请求，不清理历史文件。

## 计划自检

- 需求覆盖：前两张、后五张、链接、空状态、来源拆分、README、真实 Excel 和推送均有任务。
- 接口一致：Task 1 的分类供 00 和 01，Task 2 的逐户位置供 01 和 03，Task 3 的计算与来源位置供全部链接。
- 业务不变：只修改报告生成与说明，不修改读取、配对和期初期末算法。
- 验证完整：正常、空结果、异常、期初期末、多来源、真实 Excel 和公开脱敏均包含。
