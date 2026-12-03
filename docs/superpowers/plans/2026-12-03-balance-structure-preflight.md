# 余额表结构识别前置流程 Implementation Plan

> **For agentic workers:** Read `subagent-driven-development.md` when the user authorizes subagents; otherwise read `executing-plans.md` and implement task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 在现有读取层增加独立结构识别器，使所有余额表先确认结构，再转换统一余额行并计算，同时在预检和 04 中展示简明结构摘要。

**Architecture:** `analyze_balance_structure()` 负责结构证据和冲突，`locate_headers()` 复用已确认结构并兼容原接口。预检与 04 只展示关键结构信息，后续配对和报告七张表保持不变。

**Tech Stack:** Windows、Python 3.9 以上、openpyxl 3.1 以上、Python 标准库单元测试、Microsoft Excel 重算；不新增依赖。

**Spec:** `docs/superpowers/specs/2026-12-03-balance-structure-preflight-design.md`

## Global Constraints

- 先结构识别，再标准化，最后计算，不得为跑通而跳过。
- 合并覆盖格是结构空白，不是独立数据；重复表头只在字段、列序和层级完全一致时才能作为续表跳过。
- 局部结构变化、独立多表或歧义未消除时，必须停止，不自动拼接或猜测。
- 保留原 `locate_headers()` 返回接口、现有业务算法和七张表布局。
- 不新增第三方依赖，不把识别规则扩张成任意表格支持。
- 修改前备份，先写失败测试再实现，最终统一提交推送 main。

---

### Task 1: 结构识别器与合并、续表、冲突测试

**Files:**
- Modify: `scripts/balance_reader.py`
- Create: `tests/test_balance_structure.py`
- Create: `references/余额表结构识别.md`

**Interfaces:**
- Produces: `analyze_balance_structure(ws) -> dict`，含边界、表头、数据起点、合并范围、续表行、警告和冲突。
- Produces: `locate_headers(ws)` 的原四元组，内部复用结构识别结果。
- Produces: 自包含的识别规则说明。

- [ ] **Step 1: 写合并单元格失败测试**

构造金额分组横向合并、基础表头纵向合并的双行表头：

```python
def test_merged_headers_keep_spans_and_amounts_are_read(self):
    ws = make_double_header_with_merges()
    structure = analyze_balance_structure(ws)
    self.assertIn("G3:H3", structure["merged_ranges"])
    rows, meta = load_balance_table(as_stream(ws), company="示例甲公司")
    self.assertEqual(rows[0].ending_dr, 100)
    self.assertEqual(meta["structure"]["first_data_row"], 5)
```

检查锚点、跨度、覆盖空白和数据起点，不能只测数值。

- [ ] **Step 2: 运行 RED**

Run: `py -3 -m unittest tests.test_balance_structure -v`  
Expected: `analyze_balance_structure` 不存在或合并元数据缺失。

- [ ] **Step 3: 写续表和局部冲突失败测试**

完全相同的续表表头必须被跳过且不参与金额汇总；表头字段、列序或层级改变时必须报出冲突行：

```python
def test_changed_repeated_header_stops_calculation(self):
    with self.assertRaisesRegex(ValueError, "结构冲突.*第 10 行"):
        load_balance_table(make_changed_repeated_header())
```

- [ ] **Step 4: 实现结构识别器**

记录候选表头、原始单元格、合并范围、续表行、警告和冲突。`locate_headers()` 复用该结果并返回原接口；`load_balance_table()` 跳过已确认续表行。保持现有两类表头、严格金额和公式缓存行为。

- [ ] **Step 5: 运行 GREEN 和全量验证**

Run: `py -3 -m unittest tests.test_balance_structure -v`  
Expected: `OK`。

Run: `py -3 -m unittest discover -s tests -v`  
Expected: 全部测试通过，失败数为零。

---

### Task 2: 预检和 04 结构摘要及说明同步

**Files:**
- Modify: `scripts/run_recon.py`
- Modify: `scripts/report_writer.py`
- Modify: `SKILL.md`
- Modify: `README.md`
- Modify: `references/余额表格式适配.md`
- Modify: `references/余额表结构识别.md`

**Interfaces:**
- Consumes: Task 1 的结构元数据。
- Produces: 预检每份文件的 `structure` 字段及 04 的“结构识别摘要”。

- [ ] **Step 1: 写预检摘要失败测试**

断言预检返回表头类型、数据起点、合并范围和续表位置；04 包含“结构识别摘要”和中文警告，但不堆放全部单元格证据。

- [ ] **Step 2: 运行 RED**

Run: `py -3 -m unittest tests.test_balance_structure -v`  
Expected: 缺少预检结构字段或 04 摘要。

- [ ] **Step 3: 接入预检与 04**

预检展示表头类型、数据起点、合并范围、续表位置、警告和冲突。04 只展示简明摘要，不改变前两张表的阅读层级。

- [ ] **Step 4: 更新自包含规则和使用说明**

`references/余额表结构识别.md` 记录原始结构、合并空白、续表比较、冲突和停止条件。`SKILL.md` 与 README 明确先识别结构再计算，并说明可继续和需停止的情形。

- [ ] **Step 5: 运行 GREEN 和全量验证**

Run: `py -3 -m unittest discover -s tests -v`  
Expected: 全部测试通过，中文无乱码，公开脱敏无新增残留。

---

### Task 3: 真实验收与最终交付

**Files:**
- Create: `docs/reviews/2026-12-03-balance-structure-preflight-review.md`
- Update: `docs/reviews/2026-12-03-human-readable-report-review.md`

- [ ] **Step 1: 真实样本结构验证**

对真实样本先输出结构摘要，再读取全部余额行。检查表头类型、数据起点、合并范围和续表是否与原始文件一致。

- [ ] **Step 2: Excel 重算与公式复核**

重新生成真实报告并完整重算，逐格比较 05、06、02 与 Python 独立计算，确认结构前置没有造成漏数、重复或公式错误。

- [ ] **Step 3: 最终门禁**

运行全部测试、语法检查、`git diff --check`、README 约束检查和公开脱敏扫描。更新验收报告，记录新增证据和剩余结构限制。

- [ ] **Step 4: 提交并推送**

检查实际变更清单，创建“增加余额表结构识别前置流程”的提交并推送 main，核对远程提交号与工作区状态，不创建拉取请求。

## 计划自检

- 结构识别、合并空白、续表、冲突、预检、04、README、真实 Excel 和最终推送均有任务。
- `locate_headers()` 接口保持兼容，后续计算与报告信息层级不变。
- 不把结构识别扩张为通用表格平台，不用人工筛选或猜测替代结构证据。
