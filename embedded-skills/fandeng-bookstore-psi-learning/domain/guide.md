# 樊登书店（书野）月度收入与进耗存发财务报表套件（fandeng-bookstore-psi）

专为**樊登书店（书野）**设计的两阶段人机协作与独立自增长 ASC 2.0 套件。详见 [两阶段人机协作闭环规范](okf/fandeng-hitl-workflow.md) 与 [金蝶采购两层分类与自增长演进](okf/kingdee-two-layer-rules.md)。

## AI-Native 一键单目录运行（推荐 · 同级目录自动产出）

门店人员只需把当月 POS 销售统计、POS 库存入库表、金蝶采购入库单（以及人工修改后的月报底稿）放入同一个目录，执行一条命令即可自动识别阶段并在同级 `<输入目录名>_产出` 输出对应成果：

```bash
# 自动识别阶段（首次生成 Stage 1 底稿；同目录放入修改后的复核底稿后再次运行 Stage 2）
node "<suite>/run-folder.mjs" "<当月输入目录>"

# 或显式指定阶段
node "<suite>/run-folder.mjs" "<当月输入目录>" --stage stage1-draft
node "<suite>/run-folder.mjs" "<当月输入目录>" --stage stage2-finalize
```

- **Stage 1 输出**（`<输入目录名>_产出/阶段1_人工复核底稿/`）：同步原表多行表头的《人工复核工作底稿.xlsx》（自动去重跨表 POS 重复单、金蝶两层分类，并将疑似 100%/0% 错价标黄）及疑似错项清单。
- **Stage 2 输出**（`<输入目录名>_产出/阶段2_发财务定稿/`）：100% 复刻原核心 9 表表头与 11+4 页签顺序、黑白极简打印样式、全动态 `SUMIF` 活公式的《收入与进耗存发财务.xlsx》、核对报告，以及自动对比 POS 与人工修改生成的 **`asc-rules-proposal.json`**。
- **确认后自增长**：Agent 在对话中向店员汇报本次新学到的 SKU 错价纠偏与出版社采购折扣，获确认后一键写入本机 `rules.json` 与 OKF，下月 Stage 1 自动回填、越用人工改得越少：

```bash
node "<suite>/evolve.mjs" --proposal "<输出目录>/asc-rules-proposal.json" --harness "<Harness>" --model "<Model>"
```

## 独立自增长规则键（`rules.json`）

- `skuCostOverrides`：`{"<条形码或商品名>": <真实成本单价>}`，自动沉淀店员修正的 POS 错价
- `bookDiscountByPublisher` / `bookDiscountBySource`：出版社与货源默认采购折扣
- `kingdeePrimaryOverrides`：`{"<金蝶编码>": "饮品" | "日耗"}`
- `dailySubcategoryOverrides`：`{"<金蝶编码>": "拼豆与手作" | "可售衍生/活动耗材" | "书籍与绘本采购" | "文创与陈列采购" | "门店日常运营耗材"}`
- `preferExcelOverPdf`（默认 `true`）、`kingdeeDateBasis`（默认 `all`）
