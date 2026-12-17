const { createApp, workbook, runSuite, XLSX, Core } = require('./app-fixture.js');
const Exp = require('../expense-core.js');

function erpTwoRowJournal(dataRows) {
  const header = [
    [],
    [],
    [],
    ['序时账'],
    ['期间: 2026.01-2026.12', '币种: 所有币种', '账簿格式: 金额式', '主体账簿: 001-示例科技有限公司企业会计准则账簿'],
    ['年', null, '凭证号', '分录号', '摘要', '科目编码', '科目名称', '辅助项', '币种', '借方', null, '贷方', null, '来源模块'],
    ['月', '日', null, null, null, null, null, null, null, '原币', '本币', '原币', '本币', null]
  ];
  const footer = [
    [null, null, null, null, '总计', null, null, null, null, null, 999, null, 999, null],
    ['单位: 示例科技有限公司', '操作员: 测试员', '打印日期: 2026-12-15']
  ];
  return workbook({ 新的工作表: [...header, ...dataRows, ...footer] });
}

function erpFlatJournal(dataRows) {
  const header = [
    ['月', '日', '凭证号', '分录号', '摘要', '科目编码', '科目名称', '辅助项', '币种', '原币', '本币', '原币', '本币', '来源模块']
  ];
  return workbook({
    Sheet1: [[], [], ['科目名称', '月', '求和项:原币', '求和项:原币2'], ['财务费用\\手续费用', null, 50, 50]],
    新的工作表: [...header, ...dataRows]
  });
}

function makeHeTemplate() {
  const wb = XLSX.utils.book_new();
  const toc = XLSX.utils.aoa_to_sheet([
    ['目录'],
    ['被审计单位：', null, null, '索引号：', null, 'HE'],
    ['项目：', null, '管理费用', '财务报表截止日/期间：', null, null],
    ['编制人：', null, null, '复核人：', null, null],
    ['日期：', null, null, '日期：', null, null]
  ]);
  const audit = XLSX.utils.aoa_to_sheet([
    [null, '管理费用审定表'],
    [], [],
    [null, '项目名称', '本期发生额', null, null, null, null, '上期发生额'],
    [null, null, '本期未审数', '审计调整', '重分类调整', '本期审定数', '结构比', '上期审定数'],
    [null, '业务招待费'],
    [null, '办公费'],
    [null, '……'],
    [null, '其他'],
    [null, '合计']
  ]);
  audit.F6 = { t: 'n', f: 'SUM(C6:E6)' };
  audit.F7 = { t: 'n', f: 'SUM(C7:E7)' };
  audit.F8 = { t: 'n', f: 'SUM(C8:E8)' };
  audit.F9 = { t: 'n', f: 'SUM(C9:E9)' };
  audit.C10 = { t: 'n', f: 'ROUND(SUM(C6:C9),2)' };

  const monthly = XLSX.utils.aoa_to_sheet([
    [null, '管理费用月明细表'],
    [], [], [],
    [null, '项目名称', '1月', '2月', '3月', '4月', '5月', '6月', '7月', '8月', '9月', '10月', '11月', '12月', '本期合计'],
    [null, null],
    [null, null],
    [null, null],
    [null, null],
    [null, '合计'],
    [null, '各月比例'],
    [null, '上年未审及审定数']
  ]);
  monthly.B6 = { t: 's', f: '管理费用审定表!B6', v: '业务招待费' };
  monthly.B7 = { t: 's', f: '管理费用审定表!B7', v: '办公费' };
  monthly.B8 = { t: 's', f: '管理费用审定表!B8', v: '……' };
  monthly.B9 = { t: 's', f: '管理费用审定表!B9', v: '其他' };
  monthly.O7 = { t: 'n', f: 'ROUND(SUM(C7:N7),2)' };

  XLSX.utils.book_append_sheet(wb, toc, '目录');
  XLSX.utils.book_append_sheet(wb, audit, '管理费用审定表');
  XLSX.utils.book_append_sheet(wb, monthly, '管理费用月明细表');
  return wb;
}

function makeHfTemplate() {
  const wb = XLSX.utils.book_new();
  const toc = XLSX.utils.aoa_to_sheet([
    ['目录表'],
    ['被审计单位：', null, null, '索引号：', null, 'HF'],
    ['项目：', null, '财务费用', '财务报表截止日/期间：', null, null]
  ]);
  const audit = XLSX.utils.aoa_to_sheet([
    [null, '财务费用审定表'],
    [], [],
    [null, '项目名称', '本期发生额', null, null, null, null, '上期发生额'],
    [null, null, '未审数', '审计调整', '重分类调整', '审定数', '结构比', '审定数'],
    [null, '利息支出'],
    [null, '减：利息收入'],
    [null, '汇兑损失'],
    [null, '减：汇兑收益'],
    [null, '银行手续费'],
    [null, '其他'],
    [null, '合计']
  ]);
  audit.C12 = { t: 'n', f: 'ROUND(C6-C7+C8-C9+SUM(C10:C11),2)' };

  const monthly = XLSX.utils.aoa_to_sheet([
    ['财务费用月明细表'],
    [], [],
    ['月份', '合计', '利息支出', '利息收入', '利息净支出', '汇兑损失', '汇兑收益', '汇兑净损失', '银行手续费', '其他'],
    [null, '①', '②', '③', '④', '⑤', '⑥', '⑦', '⑧', '⑨'],
    ['1月'], ['2月'], ['3月'], ['4月'], ['5月'], ['6月'],
    ['7月'], ['8月'], ['9月'], ['10月'], ['11月'], ['12月'],
    ['合计'],
    ['上期数']
  ]);
  for (let r = 6; r <= 19; r++) {
    monthly['B' + r] = { t: 'n', f: `ROUND(E${r}+H${r}+I${r}+J${r},2)` };
    monthly['E' + r] = { t: 'n', f: `ROUND(C${r}-D${r},2)` };
    monthly['H' + r] = { t: 'n', f: `ROUND(F${r}-G${r},2)` };
  }
  XLSX.utils.book_append_sheet(wb, toc, '目录');
  XLSX.utils.book_append_sheet(wb, audit, '审定表');
  XLSX.utils.book_append_sheet(wb, monthly, '财务费用月明细表');
  return wb;
}

function makeHjTemplate() {
  const wb = XLSX.utils.book_new();
  const audit = XLSX.utils.aoa_to_sheet([
    [null, '营业外收入审定表'],
    [], [],
    [null, '项目', null, '本期发生额', null, null, null, null, '上期发生额'],
    ['映射号', null, null, '本期未审数', '审计调整', '重分类调整', '本期审定数', '结构比', '上期审定数'],
    [null, '与企业日常活动无关的政府补助'],
    [null, '出售无偿取得的碳排放配额'],
    ['——', '合计']
  ]);
  audit.D8 = { t: 'n', f: 'ROUND(SUM(D6:D7),2)' };

  const detail = XLSX.utils.aoa_to_sheet([
    ['营业外收入明细表'],
    [], [], [],
    ['项目名称', '1月', '2月', '3月', '4月', '5月', '6月', '7月', '8月', '9月', '10月', '11月', '12月', '本期合计'],
    [], [], [],
    ['合计'],
    ['各月比例'],
    ['上年同期未审数及审定数']
  ]);
  detail.N6 = { t: 'n', f: 'ROUND(SUM(B6:M6),2)' };

  XLSX.utils.book_append_sheet(wb, audit, '审定表');
  XLSX.utils.book_append_sheet(wb, detail, '明细表');
  return wb;
}

function makeHkTemplate() {
  const wb = XLSX.utils.book_new();
  const audit = XLSX.utils.aoa_to_sheet([
    [null, '营业外支出审定表'],
    [], [],
    [null, '项目', null, '本期发生额', null, null, null, null, '上期发生额'],
    ['科目编号', null, null, '本期未审数', '审计调整', '重分类调整', '本期审定数', '结构比', '上期审定数'],
    [null, '对外捐赠'],
    [null, '非常损失'],
    [null, '其他'],
    ['——', '合计']
  ]);
  audit.D9 = { t: 'n', f: 'ROUND(SUM(D6:D8),2)' };

  const detail = XLSX.utils.aoa_to_sheet([
    ['营业外支出月度明细表'],
    [], [], [],
    ['项目名称', '1月', '2月', '3月', '4月', '5月', '6月', '7月', '8月', '9月', '10月', '11月', '12月', '本期合计'],
    [], [],
    ['合计'],
    ['各月比例'],
    ['上年未审及审定数']
  ]);
  XLSX.utils.book_append_sheet(wb, audit, '审定表');
  XLSX.utils.book_append_sheet(wb, detail, '月度明细表');
  return wb;
}

runSuite('损益与序时账优化', {
  'core.js 兼容附件 1 双行表头、附件 2 单行表头及科目辅助余额表': check => {
    const wb1 = erpTwoRowJournal([
      ['01', '15', '记账-0001', 1, '收到往来款', 122101.0, '其他应收款\\内部往来', '【客商辅助核算：示例甲公司】', '人民币', null, null, 500, 500, '总账'],
      ['02', '10', '记账-0002', 1, '付暂估款', 220203.0, '应付账款\\暂估', '【客商辅助核算：示例乙公司】【资产包辅助核算：示例包】', '人民币', 200, 200, null, null, '总账']
    ]);
    const rows1 = XLSX.utils.sheet_to_json(wb1.Sheets['新的工作表'], { header: 1, defval: null });
    const h1 = Core.detectJournal(rows1);
    check.ok(h1, '识别双行报告式表头');
    check.equal(h1.cols.debit, 10, '定位借方本币列');
    check.equal(h1.cols.credit, 12, '定位贷方本币列');
    check.ok(h1.cols.date >= 0, '双行表头用月列满足日期校验');
    const r1 = Core.readJournal(rows1, h1);
    check.equal(r1.records.length, 2, '跳过表尾总计和打印信息行');
    check.equal(r1.records[0].code, '122101', '去掉科目编码浮点后缀');
    check.equal(Core.cleanParty(r1.records[0].party), '示例甲公司', '从辅助项提取客商名');
    check.equal(Core.cleanParty(r1.records[1].party), '示例乙公司', '多辅助项优先提取客商名');

    const wb2 = erpFlatJournal([
      ['03', '01', '记账-0001', 1, '付往来', '122101', '其他应收款\\内部往来', '【客商辅助核算：示例甲公司】', '人民币', 300, 300, null, null, '总账']
    ]);
    const rows2 = XLSX.utils.sheet_to_json(wb2.Sheets['新的工作表'], { header: 1, defval: null });
    const h2 = Core.detectJournal(rows2);
    check.ok(h2, '识别附件 2 单行原币/本币表头');
    const r2 = Core.readJournal(rows2, h2);
    check.equal(r2.records.length, 1, '读取附件 2 记录');
    check.equal(r2.records[0].debit, 30000, '借方金额为分');

    const balRows = [
      ['科目辅助余额表'],
      ['科目编码', '科目名称', '辅助核算', '币种', '期初余额', null, '本期借方', '本期贷方', '期末余额', null],
      [null, null, null, null, '借方', '贷方', null, null, '借方', '贷方'],
      [1221.0, '1221\\其他应收款', null, '人民币', 1000, null, 0, 500, 500, null],
      [122101.0, '122101\\其他应收款\\内部往来', '【客商辅助核算：示例甲公司】', '人民币', 1000, null, 0, 500, 500, null],
      ['122101\\其他应收款\\内部往来科目合计', null, null, '人民币', 1000, null, 0, 500, 500, null]
    ];
    const bal = Core.readBalance(balRows);
    check.ok(bal, '识别科目辅助余额表');
    check.equal(bal.records.length, 2, '自动跳过科目合计行');
    const prep = Core.prepareBatchAccount(r1.records, bal.records, '1221', 1, '');
    check.ok(!prep.error, '往来批量核对通过：' + (prep.error || ''));
    check.equal(prep.openCents['示例甲公司'], 100000, '客户期初准确提取');
  },

  '科目名称第 2 段拆解与损益归集（剔除结转 + 方向规则）': check => {
    check.deepEqual(Exp.extractItem('66020608\\管理费用\\办公费\\其他'), {
      top: '管理费用', item: '办公费', sub: '其他', fullPath: '管理费用\\办公费\\其他'
    });
    check.deepEqual(Exp.extractItem('财务费用\\手续费用'), {
      top: '财务费用', item: '手续费用', sub: '', fullPath: '财务费用\\手续费用'
    });

    const wb = erpTwoRowJournal([
      ['03', '10', '记-1', 1, '报销办公费', '66020608', '66020608\\管理费用\\办公费\\其他', '', '人民币', 160, 160, null, null, '总账'],
      ['03', '31', '记-2', 1, '期间损益结转', '66020608', '66020608\\管理费用\\办公费\\其他', '', '人民币', null, null, 160, 160, '转账'],
      ['03', '21', '记-3', 1, '结息', '660302', '财务费用\\利息收入', '', '人民币', -25.6, -25.6, null, null, '总账'],
      ['03', '31', '记-4', 1, '期间损益结转', '660302', '财务费用\\利息收入', '', '人民币', null, null, -25.6, -25.6, '转账'],
      ['04', '01', '记-5', 1, '网银手续费', '660301', '财务费用\\手续费用', '', '人民币', 29, 29, null, null, '总账'],
      ['06', '01', '记-6', 1, '测试费收入', '630101', '营业外收入\\其他', '', '人民币', null, null, 0.75, 0.75, '总账'],
      ['06', '30', '记-7', 1, '期间损益结转', '630101', '营业外收入\\其他', '', '人民币', 0.75, 0.75, null, null, '转账'],
      ['08', '05', '记-8', 1, '税务罚金', '671101', '营业外支出\\其他', '', '人民币', 50, 50, null, null, '总账']
    ]);
    const picked = Exp.pickJournalSheet(wb, XLSX);
    check.equal(picked.layout.meta.company, '示例科技有限公司', '提取主体账簿公司名');
    check.equal(picked.layout.meta.year, 2026, '提取会计年度');

    const agg6602 = Exp.aggregateByItem(picked.parsed.records, '6602');
    check.equal(agg6602.totalCents, 16000, '6602 剔除结转后为 160.00');
    check.equal(agg6602.closingSkipped, 1, '记录剔除结转条数');
    check.equal(agg6602.months[3], 16000, '3 月归集 160.00');

    const agg6603 = Exp.aggregateByItem(picked.parsed.records, '6603');
    const map6603 = Exp.mapAggregatedItems(agg6603, null, '6603');
    check.equal(map6603.byLabel['减：利息收入'].curTotal, -2560, 'HF 利息收入保留负号');
    check.equal(map6603.byLabel['银行手续费'].curTotal, 2900, 'HF 手续费映射为银行手续费');

    const agg6301 = Exp.aggregateByItem(picked.parsed.records, '6301');
    check.equal(agg6301.totalCents, 75, '6301 贷-借为正数 0.75');

    const agg6711 = Exp.aggregateByItem(picked.parsed.records, '6711');
    const map6711 = Exp.mapAggregatedItems(agg6711, null, '6711');
    check.equal(map6711.mappingRows[0].confidence, 'low', '6711 含税务罚金摘要标为待确认');

    const map6711Override = Exp.mapAggregatedItems(agg6711, null, '6711', { '6711|其他|': '非常损失' });
    check.equal(map6711Override.byLabel['非常损失'].curTotal, 5000, '人工覆盖归入非常损失');
  },

  'HE/HF/HJ/HK 模板识别、占位改名、插行、公式保护与幂等': check => {
    const heWb = makeHeTemplate();
    const hfWb = makeHfTemplate();
    const hjWb = makeHjTemplate();
    const hkWb = makeHkTemplate();

    check.equal(Exp.identifyExpenseTemplate(heWb, XLSX), '6602', '按表名识别 HE');
    check.equal(Exp.identifyExpenseTemplate(hfWb, XLSX), '6603', '按表名识别 HF');
    check.equal(Exp.identifyExpenseTemplate(hjWb, XLSX), '6301', '按表名识别 HJ');
    check.equal(Exp.identifyExpenseTemplate(hkWb, XLSX), '6711', '按表名识别 HK');

    const curWb = erpTwoRowJournal([
      ['05', '10', '记-1', 1, '办公费', '660206', '管理费用\\办公费\\其他', '', '人民币', 100, 100, null, null, '总账'],
      ['06', '10', '记-2', 1, '法务费', '660299', '管理费用\\法律服务费\\法务费', '', '人民币', 25000, 25000, null, null, '总账'],
      ['03', '21', '记-3', 1, '结息', '660302', '财务费用\\利息收入', '', '人民币', -10.5, -10.5, null, null, '总账'],
      ['04', '15', '记-4', 1, '手续费', '660301', '财务费用\\手续费用', '', '人民币', 30, 30, null, null, '总账'],
      ['06', '15', '记-5', 1, '零星收入', '630101', '营业外收入\\其他', '', '人民币', null, null, 0.34, 0.34, '总账'],
      ['07', '15', '记-6', 1, '零星支出', '671101', '营业外支出\\其他', '', '人民币', 120, 120, null, null, '总账']
    ]);
    const priorWb = erpFlatJournal([
      ['06', '12', '记-1', 1, '上年法务费', '660299', '管理费用\\法律服务费\\法务费', '', '人民币', 15000, 15000, null, null, '总账'],
      ['03', '21', '记-2', 1, '上年结息', '660302', '财务费用\\利息收入', '', '人民币', -100, -100, null, null, '总账']
    ]);
    const curRecs = Exp.pickJournalSheet(curWb, XLSX).parsed.records;
    const priorRecs = Exp.pickJournalSheet(priorWb, XLSX).parsed.records;

    // HE：占位行 …… 改名为 法律费用，并解析月明细表公式引用
    const hePlan = Exp.buildExpenseWritePlan(heWb, XLSX, '6602',
      Exp.aggregateByItem(curRecs, '6602'),
      Exp.aggregateByItem(priorRecs, '6602'),
      { toc: { company: '示例科技有限公司', periodEnd: '2026/12/31', preparer: '测试员' } }
    );
    check.ok(hePlan.checks.every(c => c.ok), 'HE 本期/上期自检全部通过');
    const heAuditJob = hePlan.jobs.find(j => j.sheet === '管理费用审定表');
    const renameWrite = heAuditJob.plan.find(p => p.row === 7).cells.find(c => c.col === 1);
    check.equal(renameWrite.value, '法律费用', 'HE 占位行改名为法律费用');
    check.equal(renameWrite.previous, '……', 'HE 改名携带 previous 安全替换');
    const heMonthJob = hePlan.jobs.find(j => j.sheet === '管理费用月明细表');
    check.ok(heMonthJob.plan.some(p => p.row === 7 && p.cells.some(c => c.col === 7 && c.value === 25000)), 'HE 月明细表 6 月写入法律费用 25000');
    check.ok(heMonthJob.plan.some(p => p.row === 11 && p.cells.some(c => c.col === 7 && c.value === 15000)), 'HE 月明细表上年行写入上期 6 月 15000');

    // HF：转置月明细表 + 负号利息收入 + 绝不写公式列 B/E/H
    const hfPlan = Exp.buildExpenseWritePlan(hfWb, XLSX, '6603',
      Exp.aggregateByItem(curRecs, '6603'),
      Exp.aggregateByItem(priorRecs, '6603')
    );
    check.ok(hfPlan.checks.every(c => c.ok), 'HF 自检全部通过');
    const hfMonthJob = hfPlan.jobs.find(j => j.sheet === '财务费用月明细表');
    const hfWrittenCols = hfMonthJob.plan.flatMap(p => p.cells.map(c => c.col));
    check.ok(!hfWrittenCols.includes(1) && !hfWrittenCols.includes(4) && !hfWrittenCols.includes(7), 'HF 不写公式列 B/E/H');
    check.ok(hfMonthJob.plan.some(p => p.row === 18 && p.cells.some(c => c.col === 3 && c.value === -100)), 'HF 上期数行写入利息收入 -100');

    // HJ：合计前自动插行新增「其他」
    const hjPlan = Exp.buildExpenseWritePlan(hjWb, XLSX, '6301',
      Exp.aggregateByItem(curRecs, '6301'), null
    );
    const hjAuditJob = hjPlan.jobs.find(j => j.sheet === '审定表');
    check.equal(hjAuditJob.insertCount, 1, 'HJ 审定表自动插 1 行');
    check.equal(hjAuditJob.insertRow, 7, 'HJ 插在合计行前一行（原第 7 行）');
    check.ok(hjPlan.checks.every(c => c.ok), 'HJ 自检通过');

    // 幂等性：已写入相同值的格不会再次生成写入计划
    hkWb.Sheets['审定表'].D8 = { t: 'n', v: 120 };
    hkWb.Sheets['月度明细表'].A6 = { t: 's', v: '其他' };
    hkWb.Sheets['月度明细表'].H6 = { t: 'n', v: 120 };
    const hkIdem = Exp.buildExpenseWritePlan(hkWb, XLSX, '6711',
      Exp.aggregateByItem(curRecs, '6711'), null
    );
    check.equal(hkIdem.jobs.length, 0, 'HK 相同值幂等跳过，0 个写入作业');
  },

  '附件 1 → 附件 2 序时账优化转换（双行表头扁平化 + 透视汇总）': check => {
    const rawWb = erpTwoRowJournal([
      ['01', '03', '记账-0001', 1, '手续费', '660301', '财务费用\\手续费用', '', '人民币', 200, 200, null, null, '总账'],
      ['01', '03', '记账-0001', 2, '手续费', '100201', '银行存款\\人民币', '【银行账户设置辅助核算：示例行】', '人民币', null, null, 200, 200, '总账'],
      ['01', '31', '记账-0002', 1, '期间损益结转', '660301', '财务费用\\手续费用', '', '人民币', null, null, 200, 200, '转账'],
      ['01', '31', '记账-0002', 2, '期间损益结转', '4103', '本年利润', '', '人民币', 200, 200, null, null, '转账']
    ]);
    const job = Exp.buildOptimizeExcelJob(rawWb, XLSX, { headerStyle: 'clear' });
    check.equal(job.headerRow, 6, '识别原表头第 6 行');
    check.equal(job.subRow, 7, '识别副表头第 7 行');
    check.equal(job.lastDataRow, 11, '透视数据范围不含总计和单位行');
    check.equal(job.headers[0], '月', '扁平表头第 1 列为月');
    check.equal(job.headers[10], '借方本币', '清晰模式列名：借方本币');
    check.equal(job.headers[12], '贷方本币', '清晰模式列名：贷方本币');

    const legacyJob = Exp.buildOptimizeExcelJob(rawWb, XLSX, { headerStyle: 'legacy' });
    check.equal(legacyJob.headers[9], '原币', '附件 2 兼容模式列名：原币');
    check.deepEqual(legacyJob.pivotDataFields, ['原币', '原币2'], '附件 2 兼容模式透视字段');

    const built = Exp.buildOptimizedWorkbookFallback(rawWb, XLSX, { headerStyle: 'clear', filterPrefixes: ['6603'], excludeClosing: true });
    check.deepEqual(built.wb.SheetNames, ['Sheet1', '新的工作表'], '输出两张表：Sheet1 + 新的工作表');
    const cleanRows = XLSX.utils.sheet_to_json(built.wb.Sheets['新的工作表'], { header: 1 });
    check.equal(cleanRows[0][0], '月', '清洗表第 1 行为单行表头');
    check.equal(cleanRows.length, 3, '剔除 2 条结转后剩 1 行表头 + 2 条分录');
    const pivotRows = XLSX.utils.sheet_to_json(built.wb.Sheets['Sheet1'], { header: 1 });
    check.equal(pivotRows[2][0], '科目名称', 'Sheet1 第 3 行为透视表头');
    check.equal(built.summary.grandDebit, 20000, '仅筛选 6603 且剔除结转后借方合计 200.00');
  },

  '界面冒烟：序时账优化器与损益底稿预览正常交互': async check => {
    const app = createApp();
    const rawWb = erpTwoRowJournal([
      ['02', '15', '记账-0001', 1, '支付手续费', '660301', '财务费用\\手续费用', '', '人民币', 50, 50, null, null, '总账'],
      ['02', '28', '记账-0002', 1, '期间损益结转', '660301', '财务费用\\手续费用', '', '人民币', null, null, 50, 50, '转账']
    ]);
    const buf = XLSX.write(rawWb, { type: 'buffer', bookType: 'xlsx' });
    const { File } = require('node:buffer');

    // 1. 测试序时账优化器 UI
    app.el('optFiles').files = [new File([buf], '2026序时账.xlsx')];
    app.fire('optFiles', 'change');
    await new Promise(setImmediate);
    check.equal(app.el('genOpt').disabled, false, '加载原始序时账后启用转换按钮');
    app.fire('genOpt', 'click');
    await new Promise(setImmediate);
    const out = await app.readDownload('xlsx');
    check.ok(out, '纯浏览器模式点击输出优化版序时账成功下载 xlsx');
    check.equal(out.name, '优化版_2026序时账.xlsx', '输出文件名加优化版前缀');
    const outWb = XLSX.read(out.bytes, { type: 'buffer' });
    check.deepEqual(outWb.SheetNames, ['Sheet1', '新的工作表'], '下载的优化版包含 Sheet1 和新的工作表');

    // 2. 测试损益类底稿 UI
    app.el('expCurJournal').files = [new File([buf], '2026序时账.xlsx')];
    app.fire('expCurJournal', 'change');
    await new Promise(setImmediate);
    check.equal(app.el('expCompany').value, '示例科技有限公司', '界面自动带出主体账簿公司名');

    const hfBuf = XLSX.write(makeHfTemplate(), { type: 'buffer', bookType: 'xlsx' });
    app.el('expTemplates').files = [new File([hfBuf], '财务费用.xlsx')];
    app.fire('expTemplates', 'change');
    await new Promise(setImmediate);
    check.equal(app.el('genExpense').disabled, false, '识别不规范文件名模板并启用生成按钮');
    app.fire('genExpense', 'click');
    check.match(app.el('expSummary').textContent, /Start-Excel-Mode\.cmd/, '未开启 Excel 模式时提示通过 Start-Excel-Mode.cmd 启动');
  },

  '用友 U8/T+ 兼容：客户/供应商双列并存、凭证字拼接与制单日期拆月': check => {
    const u8Rows = [
      ['制单日期', '凭证类别', '凭证号', '摘要', '科目编码', '科目名称', '客户', '供应商', '借方金额', '贷方金额'],
      ['2026-03-15', '记', '0001', '销售收款', '1122', '应收账款', '示例客户甲', '', 1000, 0],
      ['2026-03-15', '记', '0001', '采购入库', '2202', '应付账款', '', '示例供应商乙', 0, 1000],
      ['2026-04-20', '记', '0002', '支付印花税', '640301', '税金及附加\\印花税', '', '', 88.5, 0]
    ];
    const h = Core.detectJournal(u8Rows);
    check.ok(h && h.cols.partyCols.length === 2, '同时识别客户和供应商两列');
    const r = Core.readJournal(u8Rows, h);
    check.equal(r.records[0].party, '示例客户甲', '应收行取客户列');
    check.equal(r.records[1].party, '示例供应商乙', '应付行自动取供应商列');

    const expRead = Exp.readJournal(u8Rows);
    check.equal(expRead.records[0].voucher, '记-0001', '自动拼接凭证类别与凭证号');
    check.equal(expRead.records[2].month, 4, '从制单日期自动解析月份');
    check.equal(expRead.records[2].year, 2026, '从制单日期自动解析年份');
  },

  '对方科目自动推导（含多借多贷同额配对、红蓝对冲与借贷不平校验）': check => {
    const wb = erpTwoRowJournal([
      // 1v1
      ['01', '10', '记账-0001', 1, '付房租', '660205', '管理费用\\租赁费', '', '人民币', 500, 500, null, null, '总账'],
      ['01', '10', '记账-0001', 2, '付房租', '100201', '银行存款\\人民币', '', '人民币', null, null, 500, 500, '总账'],
      // 多借多贷（同额精确配对：利息 1000 ↔ 银行 1000，手续费 15 ↔ 银行 15）
      ['01', '15', '记账-0002', 1, '付利息', '660304', '财务费用\\利息费用', '', '人民币', 1000, 1000, null, null, '总账'],
      ['01', '15', '记账-0002', 2, '付利息', '100201', '银行存款\\人民币', '', '人民币', null, null, 1000, 1000, '总账'],
      ['01', '15', '记账-0002', 3, '付手续费', '660301', '财务费用\\手续费用', '', '人民币', 15, 15, null, null, '总账'],
      ['01', '15', '记账-0002', 4, '付手续费', '100201', '银行存款\\人民币', '', '人民币', null, null, 15, 15, '总账'],
      // 同方向红蓝对冲（结息）
      ['03', '21', '记账-0003', 1, '结息', '100201', '银行存款\\人民币', '', '人民币', 25.6, 25.6, null, null, '总账'],
      ['03', '21', '记账-0003', 2, '结息', '660302', '财务费用\\利息收入', '', '人民币', -25.6, -25.6, null, null, '总账'],
      // 借贷不平凭证
      ['04', '01', '记账-0004', 1, '异常凭证', '660206', '管理费用\\办公费', '', '人民币', 99, 99, null, null, '总账']
    ]);
    const info = Exp.inspectJournalForOptimize(wb, XLSX);
    check.equal(info.voucherCount, 4, '共识别 4 张凭证');
    check.equal(info.unbalancedCount, 1, '检出 1 张借贷不平凭证');
    const cp = info.counterparts.byRowIndex;
    check.equal(cp[info.records[0].rowIndex].matchType, '一借一贷', '1v1 匹配类型正确');
    check.equal(cp[info.records[0].rowIndex].counterpart, '银行存款\\人民币', '1v1 对方科目正确');
    check.equal(cp[info.records[2].rowIndex].matchType, '多借多贷(同额配对)', '多借多贷同额精确配对');
    check.equal(cp[info.records[3].rowIndex].counterpart, '财务费用\\利息费用', '银行 1000 精确配对利息费用而非手续费');
    check.equal(cp[info.records[5].rowIndex].counterpart, '财务费用\\手续费用', '银行 15 精确配对手续费用');
    check.equal(cp[info.records[7].rowIndex].matchType, '同方向红蓝对冲', '识别银行结息红蓝同方向对冲');
    check.equal(cp[info.records[8].rowIndex].matchType, '借贷不平', '标记借贷不平分录');

    const fb = Exp.buildOptimizedWorkbookFallback(wb, XLSX, { includeCounterpart: true });
    const cleanRows = XLSX.utils.sheet_to_json(fb.wb.Sheets['新的工作表'], { header: 1 });
    check.ok(cleanRows[0].includes('对方科目') && cleanRows[0].includes('匹配类型'), '优化版追加对方科目和匹配类型列');
  },

  'HC 税金及附加、HD 销售费用、HI 投资收益模板识别与写入计划': check => {
    const hcWb = XLSX.utils.book_new();
    const hcAudit = XLSX.utils.aoa_to_sheet([
      [null, '税金及附加审定表'], [], [],
      [null, '项目名称', '本期未审数', '审计调整', '重分类调整', '本期审定数', null, '上期审定数'],
      [null, null, null, null, null, '金额', '结构比', '金额', '结构比'],
      [null, '印花税'],
      [null, '……'],
      [null, '合计']
    ]);
    XLSX.utils.book_append_sheet(hcWb, hcAudit, '审定表');

    const hiWb = XLSX.utils.book_new();
    const hiAudit = XLSX.utils.aoa_to_sheet([
      [null, '投资收益审定表'], [], [], [],
      [null, '项目名称', null, '本期未审数', '审计调整', '重分类调整', '本期审定数', '结构比', '占比', '上期同期审定数'],
      [null, '权益法核算的长期股权投资收益'],
      [null, null],
      [null, '其他投资收益'],
      [null, '合计']
    ]);
    XLSX.utils.book_append_sheet(hiWb, hiAudit, '投资收益审定表');

    check.equal(Exp.identifyExpenseTemplate(hcWb, XLSX), '6403', '识别 HC 税金及附加模板');
    check.equal(Exp.identifyExpenseTemplate(hiWb, XLSX), '6111', '识别 HI 投资收益模板');

    const curWb = erpTwoRowJournal([
      ['05', '10', '记-1', 1, '印花税', '640301', '税金及附加\\印花税', '', '人民币', 120, 120, null, null, '总账'],
      ['05', '11', '记-2', 1, '地方教育附加', '640302', '税金及附加\\地方教育附加', '', '人民币', 30, 30, null, null, '总账'],
      ['06', '15', '记-3', 1, '理财收益', '611101', '投资收益\\其他', '', '人民币', null, null, 5000, 5000, '总账']
    ]);
    const recs = Exp.pickJournalSheet(curWb, XLSX).parsed.records;
    const hcPlan = Exp.buildExpenseWritePlan(hcWb, XLSX, '6403', Exp.aggregateByItem(recs, '6403'), null);
    check.ok(hcPlan.checks.every(c => c.ok), 'HC 无月明细表时审定表自检通过');
    check.ok(hcPlan.preview.some(p => p.addr === 'B7' && p.value === '地方教育附加'), 'HC 占位行自动改名为地方教育附加');

    const hiPlan = Exp.buildExpenseWritePlan(hiWb, XLSX, '6111', Exp.aggregateByItem(recs, '6111'), null);
    check.ok(hiPlan.checks.every(c => c.ok), 'HI 贷方方向自检通过');
    check.ok(hiPlan.preview.some(p => p.addr === 'D8' && p.value === 5000), 'HI 其他投资收益写入 5000');
  },

  '往来账龄 FIFO 试算（跨年分桶、早于起期未覆盖、反向余额提示）': check => {
    const journalRecs = [
      { year: 2025, month: 6, day: 1, code: '122101', partyRaw: '【客商辅助核算：示例甲】', debit: 40000, credit: 0, isClosing: false },
      { year: 2026, month: 8, day: 1, code: '122101', partyRaw: '【客商辅助核算：示例甲】', debit: 30000, credit: 0, isClosing: false },
      { year: 2026, month: 10, day: 1, code: '122101', partyRaw: '【客商辅助核算：示例乙】', debit: 10000, credit: 0, isClosing: false }
    ];
    const parties = [
      { party: '示例甲', close: 80000 },   // 300(1年内) + 400(1-2年) + 100(早于序时账起期)
      { party: '示例乙', close: -5000 }    // 反向余额
    ];
    const aging = Exp.computeAgingFIFO(parties, journalRecs, { subjectCode: '1221', sign: 1, cutoffDate: '2026-12-31' });
    check.equal(aging.rows.length, 2, '输出 2 户账龄');
    check.equal(aging.rows[0].b0_1, 30000, 'FIFO 1 年以内 300.00');
    check.equal(aging.rows[0].b1_2, 40000, 'FIFO 1-2 年 400.00');
    check.equal(aging.rows[0].uncovered, 10000, '早于序时账起期 100.00 显式单列');
    check.match(aging.rows[1].note, /反向余额/, '负数余额标注建议核对重分类');
    const wb = Exp.buildAgingWorkbook(aging, XLSX);
    check.deepEqual(wb.SheetNames, ['账龄试算表'], '导出账龄试算表工作簿');
  }
});
