# V5 连续预算更新：Rebase 检查（只读试验版）

**当前阶段仅生成核对报告，不清除、不归档任何有效修改。** 用于公司每次上传、重新下载预算后，判断上一轮预算修改是否已反映为新 `Budget_Data` 的 Current。用户已经确认源表行号、机种、H40、月份总体稳定，但仍应对每次更新核验。

## 为什么需要 Rebase

- `Budget_Data` 是**最新重新下载的预算基准**。
- `Edit_Plan` 是以前在 `Budget_Detail` 输入的参数调整，仍可能处于启用状态。
- `Budget_Overview!E:P` 是当前机种月度 Set QTY 计划，生成 Trial 时会覆盖新下载的 Set QTY。
- 如果已上传的旧修改现在体现在新基准中，而旧 Edit_Plan 仍应用，导出的数据可能重复覆盖新基准或呈现过时的“待修改”状态。
- **不能简单清空整个 Edit_Plan：** 有的参数已经落实，有的月份还未落实，有的仍是本轮待提交调整。

## 安装（只在开发/测试副本）

1. 保存并备份已有大量编辑记录的 `.xlsm`，不要触碰稳定版本。
2. 下载 [BudgetOptimizer_V5_RebaseAudit.bas](../src/BudgetOptimizer_V5_RebaseAudit.bas) → Alt+F11 → File → Import File。
3. Debug → Compile VBAProject。
4. Alt+F8 运行 `AuditBudgetV5NewBaseline`。
5. 查看新增的 `Rebase_Audit` Sheet；**无须重新运行 SetupBudgetOptimizerV4，也不需要重新生成季节性 Set QTY**。

## 报表结构与含义

按两类核对生成结果：

1. **EDIT**：读取启用的 `Edit_Plan`，对每条记录实际填写的 Pcs/Set、S/P、Share、Comp Ratio 四类参数逐项、逐月份比较。使用 Edit_Plan 里的原行号、H40 和起止月份。
2. **SET_QTY**：按 Overview S 列机种键和 E:P 的 12 个月月度 Set QTY，逐一与 `Budget_Data` 中对应机种的**全部 H40 有效行**比较。

状态：
- `ALL_CURRENT`：新基准里，所有受影响月份的当前值均等于此前计划值。仅表示数值一致，不等于有上传成功的业务证明。
- `PART_CURRENT`：部分月份已经一致，其他月份不同。
- `NONE_CURRENT`：生效月份全部不一致，可能尚未落实，也可能公司端后来再次修改。
- `NO_MONTH`：最新源文件的滚动月份与原计划范围没有交集。
- `INVALID`：原行号、H40、机种、数据类型等存在不一致或异常，需要优先检查。

**注意：** 有时上传的某行原数值刚好与计划值相同，也会显示 `ALL_CURRENT`；并不能反推出其真正的修改历史。检查结果只用于辅助人工决策。

## 什么没有改变

- 不修改 `Budget_Data`、`Edit_Plan`、`Budget_Trial` 或 `Budget_Overview` 的任何原有单元格。
- 不修改四张 H40 目标表和 26F 基准输入。
- 不调用导出宏。
- 不删除已录入一半的修改，也不把旧计划自动归档。
- 只新建或清空并重写 `Rebase_Audit` 本身（再次运行会覆盖**上一份报告**，如需历史请另存报告）。

## 首轮验收建议

1. 找一条 **Pcs/Set / S/P** 已在最新 `Budget_Data` 落实的修改，核对报告应显示 `ALL_CURRENT`。
2. 找一条尚未上传落实的修改，核对报告应显示 `NONE_CURRENT`。
3. 找一条新旧月份有一部分相同、一部分不同的修改，核对 `PART_CURRENT`。
4. 对照 Set QTY，检查同一机种不同 H40 行是否保持一致。
5. 确认实际预算 Trial、Export 仍原样，并且 Edit_Plan 完整。

本模块仅提交到 GitHub，**没有在公司 Excel 实机验证**。不要在公开仓上传包含真实客户预算的 `.xlsm` 或报告。
