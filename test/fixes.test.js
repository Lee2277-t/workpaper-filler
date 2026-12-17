const { createApp, workbook, detailRows, journal, runSuite, XLSX } = require('./app-fixture');
const Audit = require('../audit');
const SapEd = require('../sap-ed');

const data = journal([['2026-01-05', '1221', '其他应收款', '合成甲', 100, 5]]);

async function prepareDetail(template, source = data, subject = '1221') {
  const app = createApp();
  await app.loadTemplate(template);
  await app.loadData(source);
  app.setSubject(subject);
  return app;
}

async function exportDetail(app) {
  app.fire('genXlsx', 'click');
  const bytes = (await app.readDownload('xlsx')).bytes;
  return XLSX.read(bytes, { type: 'buffer', cellStyles: true }).Sheets.明细;
}

async function exportMacro(app) {
  app.fire('genVba', 'click');
  return (await app.readDownload('bas')).bytes.toString('utf8');
}

runSuite('缺陷回归', {
  'SAP ED 三方勾稽，按客户分组和过账日计龄，期初来源不明时留待核'(check) {
    const control = ['公司代码','单位名称','会计科目','币种','期初余额方向-本币','期初余额-本币',
      '累计借方-本币','累计贷方-本币','期末余额方向-本币','期末余额-本币'];
    const customer = ['公司代码','公司名称','会计科目','科目描述','客户编号','客户名称',
      '本币币别','期初余额-本币','本年累计借方-本币','本年累计贷方-本币','累计余额-本币'];
    const journal = ['公司代码','公司代码描述','会计年度','公司货币','科目','客户','凭证编号','凭证行号','过账日期','借方','贷方'];
    const balance = (id,name,kind,values) => ['S1','合成企业','112201',kind,id,name,'CNY',...values];
    const entry = (id,no,date,d,c) => ['S1','合成企业',2025,'CNY','00112201',id,no,'1',date,d,c];
    const ledger = [journal,entry('001','01','2025-02-01',40,0),entry('001','02','2025-03-01',0,30),
      entry('001','03','2025-12-15',10,0),entry('001','04','2025-12-16',-10,0),entry('002','05','2025-12-01',0,5)];
    const groups = [['客户编号','关联方分类'],['002','合并范围外']];
    const inputs = {controls:[[control,['S1','合成企业','112201','CNY','借',50,40,35,'借',55]]],
      customers:[[customer,balance('001','合成客户甲','合并范围内',[20,40,30,30]),
        balance('002','合成客户乙','项目未说明',[30,0,5,25])]],ledger:[ledger],groups:[groups]};
    const result = SapEd.sourceData(inputs,'S1','2025');
    check.deepEqual(result.totals,[5000,4000,3500,5500]);
    check.deepEqual(result.parties.map(p=>[p.id,p.group,p.age]),[
      ['1',0,[1000,0,0,0,2000,0,0,0,0,0]],['2',1,null]
    ]);
    const error = (data,year) => {
      try { SapEd.sourceData(data,'S1',year); }
      catch (e) { return e.message; }
      return '';
    };
    check.match(error({...inputs,groups:null},'2025'),/补充客户 2 的分类/);
    check.match(error(inputs,'2024'),/与序时账发生额不符/);
    ledger[2] = entry('001','02','2025-03-01',0,29);
    check.match(error(inputs,'2025'),/客户 1 的余额表与序时账发生额不符/);
  },
  '应收细节测试匹配指定凭证并保留冲销、对应科目和核对状态'(check) {
    const cols = ['公司代码描述','会计年度','凭证编号','凭证行号','过账日期','科目','科目描述','借方','贷方','客户描述','行文本'];
    const rows = [
      cols,
      ['合成企业',2025,'000123','001','2025-12-31','0011220301','应收账款',-15,0,'合成甲','红字'],
      ['合成企业',2025,'000123','002','2025-12-31','6001','主营业务收入',0,-15,'','红字'],
      ['合成企业',2025,'000124','001','2025-12-31','6001','主营业务收入',0,20,'','无应收'],
      ['另一企业',2025,'000123','001','2025-12-31','11220301','应收账款',999,0,'合成乙','其他账套'],
    ];
    const vouchers = Audit.matchVouchers(rows,'合成企业','2025/12/31','000123,123,000124,999');
    check.deepEqual([vouchers.matched,vouchers.other,vouchers.missing,vouchers.rows.length],[1,1,1,1]);
    check.deepEqual([vouchers.rows[0].id,vouchers.rows[0].debit,vouchers.rows[0].counterpart],['000123',-1500,'6001 主营业务收入']);
    const cover = XLSX.utils.aoa_to_sheet([[],['','','合成企业'],['','','','','','2025/12/31'],['编制人：','','原值','复核人：']]);
    const plan = Audit.supplement({Sheets:{目录:cover}},null,{preparer:'新值',prepared:'2026-04-05'});
    check.deepEqual(plan.jobs[0].plan, [
      {row:3,cells:[{col:2,value:'新值',text:true,previous:'原值'}]},
      {row:4,cells:[{col:2,value:'2026/4/5',text:true}]},
    ]);
  },
  '复合凭证按唯一客户和分录金额核对收入、税额与红字，不串入其他交易'(check) {
    const cols = ['公司代码描述','会计年度','凭证编号','凭证行号','过账日期','科目','科目描述','借方','贷方','客户描述','行文本','客户','反记账标识'];
    const row = (n,code,name,d,c,summary,customer,red) =>
      ['合成企业',2025,'000123',String(n),'2025-12-31',code,name,d,c,'',summary,customer,red];
    const data = [cols,
      row(1,'11220301','应收账款',-106,0,'冲销V810服务费','V810','X'),
      row(2,'11220301','应收账款',50,0,'确认V220服务费','V220',''),
      row(3,'6001','主营业务收入',0,-100,'V810;V220服务费','V810','X'),
      row(4,'2221','销项税额',0,-6,'V810销售税金','','X'),
      row(5,'5201','劳务成本转出',0,50,'劳务成本','','')
    ];
    const result = Audit.matchVouchers(data,'合成企业','2025/12/31','000123').rows;
    check.equal(result[0].counterpart,'2221 销项税额\n6001 主营业务收入');
    check.equal(result[0].counterpartLabel,'主营业务收入、销项税额');
    check.deepEqual(result[0].counterpartLines,['3','4']);
    check.equal(result[0].reversal,true);
    check.equal(result[1].counterpart,'待核对');
    check.equal(result[1].counterpartLabel,'待核对');
  },
  '审计状态引用证据并隐藏真正的空表，保留公式带出实质数据的工作表'(check) {
    const cover = {A4:{v:'编制人：'},D4:{v:'复核人：'}};
    const program = {G12:{v:'执行人'},H12:{v:'审计结论'},B14:{v:'明细复核'},B17:{v:'测试'}};
    const main = {C28:{v:'账面余额总计'}, D32:{v:'审计说明：'},D33:{v:'报表数与账面数核对一致。'}};
    const details = {A20:{v:'测试金额小计'},B6:{v:'000123'},A30:{v:'审计结论'},
      B30:{v:'▲通过查验大额的经济业务会计凭证，未发现异常业务。'}};
    const workbook = {SheetNames:['目录','实际执行程序表','应收账款明细表','应收账款细节测试','待填表','生成表'],
      Sheets:{目录:cover,实际执行程序表:program,应收账款明细表:main,应收账款细节测试:details,
        待填表:{B7:{v:0,f:'1-1'}},生成表:{B7:{v:10,f:'应收账款明细表!K28'}}}};
    const baseline = {SheetNames:workbook.SheetNames,Sheets:Object.assign({},workbook.Sheets,
      {生成表:{B7:{f:'应收账款明细表!K23',v:0}}})};
    const result = Audit.supplement(workbook,null,{finalize:true,baseline});
    check.deepEqual(result.hide,['待填表']);
    const programPlan = result.jobs.find(x=>x.sheet==='实际执行程序表').plan.map(x=>x.cells[0].formula);
    check.ok(programPlan.some(f=>f.includes('目录!$C$4')));
    check.ok(programPlan.some(f=>f.includes('待核凭证')&&f.includes('H6:P19')));
    const detailPlan = result.jobs.find(x=>x.sheet==='应收账款细节测试').plan[0].cells[0];
    check.equal(detailPlan.formula,'=实际执行程序表!H17');
    check.match(detailPlan.previous,/未发现异常业务/);
  },
  '审定表独立汇总未分类客户，说明删行保留人工内容和含公式的行'(check) {
    const summary = {B6:{v:'一、账面余额合计'},C7:{f:'SUMIF(应收账款明细表!$G$6:$G$27,应收账款明细表!$F62,应收账款明细表!$H$6:$H$27)'},
      B23:{v:'净值与明细表核对'},B26:{v:'期初核对：'},C30:{v:'(2)会计政策变更追溯调整说明：XXXXXXX'},
      C35:{v:'a：对各明细核算反映的主要内容进行总体描述；'},D35:{f:'1+1'},
      C38:{v:'注意：'},D38:{v:'人工备注'}};
    const sheets = {目录:{A4:{v:'编制人：'},D4:{v:'复核人：'}},应收账款审定表:summary,
      应收账款明细表:{C8:{v:1},D8:{v:'合成客户'},C28:{v:'账面余额总计'}},参数表:{}};
    const book = {Sheets:sheets,SheetNames:Object.keys(sheets),Workbook:{Sheets:[{name:'参数表',Hidden:2}]}};
    const result = Audit.supplement(book,null,{finalize:true,visibleSheets:['应收账款审定表','参数表']});
    const task = result.jobs.find(job=>job.sheet==='应收账款审定表');
    check.deepEqual(task.deleteRows,[31]);
    check.equal(task.insertRow,8);
    check.match(task.plan[0].cells.find(c=>c.col===3).formula,/MATCH\('应收账款明细表'!G6:G27,'应收账款明细表'!\$F\$62:\$F\$67,0\).*I6:I27/);
    check.match(task.plan[0].cells.find(c=>c.col===11).formula,/MATCH\('应收账款明细表'!F6:F27/);
    check.deepEqual(result.show,['应收账款审定表']);
    check.deepEqual(result.hide,['目录','应收账款明细表']);
    summary.B23.v = '三、账面价值合计';
    check.equal(Audit.supplement(book,null,{finalize:true}).jobs.length,0);
  },
  '大额凭证优先且达到一半停止，覆盖率按完整总体和整张凭证计算'(check) {
    const cols = ['公司代码描述','会计年度','凭证编号','凭证行号','过账日期','科目','科目描述','借方','贷方','客户描述','行文本'];
    const rows = [cols].concat([35, 40, 25].map((amount,i) =>
      ['合成企业',2025,'00'+(i+1),'001','2025-12-31','11220301','应收账款',amount,0,'合成甲','']));
    const cover = XLSX.utils.aoa_to_sheet([[],['','','合成企业'],['','','','','','2025/12/31'],['编制人：','','','复核人：']]);
    const detail = { A4:{v:'记账日期'},B4:{v:'凭证编号'},A13:{v:'测试金额小计'},F13:{f:'SUM(F6:F12)'},D19:{v:100},E19:{v:0} };
    const book = {Sheets:{目录:cover,应收账款细节测试:detail}};
    const result = Audit.supplement(book,rows,{});
    check.deepEqual(result.sample.rows.map(r=>r.id),['002','001']);
    check.deepEqual(result.sample.coverage,['75.00%','']);
    const first = result.jobs[0].plan[0].cells;
    check.equal(first.find(c=>c.col===4).value,'合成甲');
    const remark = first.find(c=>c.col===17);
    check.equal(remark.value,'第1行');
    check.match(remark.note,/凭证行号 001.*应收分录 11220301.*对方分录金额待核/s);
    check.ok(!first.some(c=>c.col===16));
  },
  async '1 合计变体截断明细，账龄分析的空行不纳入'(check) {
    for (const total of ['本项目小计', '合计：', '合  计', '小计：']) {
      const rows = detailRows(2);
      rows[4][1] = total;
      rows.push([], ['', '账龄分析'], ['', '账龄区间甲'], [], ['', '账龄区间乙'], ['', '合计']);
      const template = workbook({ 明细: rows });
      for (const col of ['C', 'D', 'E', 'F']) {
        template.Sheets.明细[col + '5'] = { t: 'n', f: `SUM(${col}3:${col}4)`, v: 0 };
      }
      const app = await prepareDetail(template, journal([
        ['2026-01-05', '1221', '其他应收款', '合成甲', 100, 0],
        ['2026-01-06', '1221', '其他应收款', '合成乙', 200, 0]
      ]));
      check.match(app.el('infoBox').innerHTML, /可填空行 2 行（第 3 行起）/, total);
      const out = await exportDetail(app);
      check.deepEqual([out.B3?.v, out.B4?.v, out.B6, out.B9], ['合成甲', '合成乙', undefined, undefined]);
      check.equal(out.F5?.f, 'SUM(F3:F4)');
    }
  },
  async '多段 SUM 的后续范围也能填，段间空行保留'(check) {
    const customers = ['合成甲', '合成乙', '合成丙', '合成丁', '合成戊'];
    const source = journal(customers.map((name, i) =>
      ['2026-01-05', '1221', '其他应收款', name, (i + 1) * 100, 0]
    ));
    for (const formula of ['SUM(F3:F4,F6:F8)', 'ROUND(SuM($F$3:$F$4, MAX(0,0), $F$6:$F$8), 2)']) {
      const template = workbook({ 明细: detailRows(6) });
      template.Sheets.明细.F9 = { t: 'n', f: formula, v: 0 };
      const app = await prepareDetail(template, source);
      check.match(app.el('infoBox').innerHTML, /可填空行 5 行（第 3 行起）/, formula);
      check.match(app.el('infoBox').innerHTML, /第 5–5 行（共 1 行）是空的，但不在/, '只提示段间第 5 行');
      const out = await exportDetail(app);
      check.deepEqual([3, 4, 5, 6, 7, 8].map(row => out['B' + row]?.v),
        ['合成甲', '合成乙', undefined, '合成丙', '合成丁', '合成戊'], '两段按行填，跳过第 5 行');
      check.equal(out.F9?.f, formula, '导出保留原合计公式');
    }
  },
  async '批量用余额表回填期初，按科目导出两份原模板并报告待处理'(check) {
    const app = createApp();
    const template = workbook({ 明细: detailRows(2), 附表: [['合成附表']] });
    template.Sheets.明细.F3 = { t: 'n', f: 'C3+D3-E3', v: 0 };
    template.Sheets.明细.F5 = { t: 'n', f: 'SUM(F3:F4)', v: 0 };
    const payable = workbook({ 明细: detailRows(1) });
    payable.Sheets.明细.F4 = { t: 'n', f: 'SUM(F3:F3)', v: 0 };
    const balance = workbook({ 余额表: [
      ['合成科目余额表'],
      ['科目编码', '科目名称', '客户名称', '期初余额', null, '本期发生额', null],
      [null, null, null, '借方', '贷方', '借方', '贷方'],
      ['1221', '其他应收款', null, 25, 0, 100, 5],
      ['1221', '其他应收款', '合成甲', 20, 0, 100, 5],
      ['1221', '其他应收款', '合成乙', 5, 0, 0, 0],
      ['2203', '预收款项', null, 0, 30, 2, 80],
      ['2203', '预收款项', '合成丙', 0, 30, 2, 80],
    ] });
    await app.loadBatchTemplates([['其他应收款底稿.xlsx', template], ['2203 预收款项.xlsx', payable], ['含宏模板.xlsm', template]]);
    await app.loadBatchBalance(balance);
    await app.loadBatchJournal(journal([
      ['2026-01-05', '122101', '其他应收款', '合成甲', 100, 5],
      ['2026-01-05', '2203', '预收款项', '合成丙', 2, 80],
    ]));
    check.match(app.el('batchSummary').textContent, /2 份可生成，1 份待处理/);
    app.fire('genBatch', 'click');
    const download = await app.readDownload('zip');
    check.equal(download.name, '已填充底稿.zip');
    const archive = XLSX.CFB.read(download.bytes, { type: 'buffer' });
    const readBook = name => XLSX.read(XLSX.CFB.find(archive, name).content, { type: 'array' });
    const receivable = readBook('1-1221.xlsx');
    const r = receivable.Sheets.明细;
    check.deepEqual([r.B3.v, r.C3.v, r.D3.v, r.E3.v, r.F3.f, r.F5.f],
      ['合成甲', 20, 100, 5, 'C3+D3-E3', 'SUM(F3:F4)']);
    check.deepEqual([r.B4.v, r.C4.v, r.D4.v, r.F4.v], ['合成乙', 5, 0, 5], '纯期初户也进底稿');
    check.equal(receivable.Sheets.附表.A1.v, '合成附表');
    const p = readBook('2-2203.xlsx').Sheets.明细;
    check.deepEqual([p.B3.v, p.C3.v, p.D3.v, p.E3.v, p.F3.v], ['合成丙', 30, 2, 80, 108]);
    const manifest = readBook('index.xlsx').Sheets.生成清单;
    check.deepEqual([manifest.A2.v, manifest.E2.v, manifest.F2.v], ['其他应收款底稿.xlsx', '1-1221.xlsx', '已生成 · 2 户']);
    check.match(manifest.F4.v, /保留 VBA/);
    check.equal(XLSX.CFB.find(archive, '3-.xlsx'), null);
  },
  async '批量待补客户期初可补录，发生额不一致不导出'(check) {
    const app = createApp();
    const template = workbook({ 明细: detailRows(2) });
    template.Sheets.明细.F5 = { t: 'n', f: 'SUM(F3:F4)', v: 0 };
    const balance = workbook({ 余额表: [
      ['科目代码', '科目名称', '期初余额', '本期借方发生额', '本期贷方发生额'],
      ['1221', '其他应收款', 30, 100, 5],
    ] });
    await app.loadBatchBalance(balance);
    await app.loadBatchJournal(data);
    await app.loadBatchTemplates([['待补期初.xlsx', template]]);
    const cells = app.el('batchRows').children[0].children;
    check.match(cells[4].textContent, /客户期初合计 0\.00，科目期初 30\.00/);
    check.equal(app.el('genBatch').disabled, true);
    cells[3].children[0].value = '合成甲\t30';
    cells[3].children[0].dispatchEvent({ type: 'input' });
    check.match(cells[4].textContent, /可生成 · 1 户/);
    check.equal(app.el('genBatch').disabled, false);
    await app.loadBatchJournal(journal([['2026-01-05', '1221', '其他应收款', '合成甲', 101, 5]]));
    check.match(cells[4].textContent, /借方发生额不一致：序时账 101\.00，余额表 100\.00/);
    check.equal(app.el('genBatch').disabled, true);
  },
  async '批量期初借贷抵消时仍须补齐两边的客户明细'(check) {
    const app = createApp();
    const template = workbook({ 明细: detailRows(2) });
    template.Sheets.明细.F5 = { t: 'n', f: 'SUM(F3:F4)', v: 0 };
    await app.loadBatchBalance(workbook({ 余额表: [
      ['科目代码', '科目名称', '期初借方余额', '期初贷方余额'],
      ['1221', '其他应收款', 50, 50],
    ] }));
    await app.loadBatchJournal(data);
    await app.loadBatchTemplates([['其他应收款.xlsx', template]]);
    const cells = app.el('batchRows').children[0].children;
    check.match(cells[4].textContent, /科目期初借方 50\.00、贷方 50\.00/);
    check.equal(app.el('genBatch').disabled, true);
    cells[3].children[0].value = '合成甲\t50\n合成乙\t-50';
    cells[3].children[0].dispatchEvent({ type: 'input' });
    check.match(cells[4].textContent, /可生成 · 2 户/);
  },
  async '双层账户汇总表读取辅助期初和期间发生额，模板已有同名客户时拦截'(check) {
    const app = createApp();
    const balance = workbook({ 账户汇总: [
      ['账户代码', null, '账户名称', null, '期初余额', null, null, null, '期间发生额', null, '累计发生额', null],
      ['账户代码1', '账户代码2', '账户名称1', '账户名称2', '方向', '金额', '借方金额', '贷方金额',
        '借方金额', '贷方金额', '借方金额', '贷方金额'],
      ['1221', null, '其他应收款', null, '借', 30, 30, null, 100, 5, 900, 40],
      ['1221', 'C1', '其他应收款', '合成甲', '借', 30, 30, null, 100, 5, 900, 40],
    ] });
    const rows = detailRows(2);
    rows[2][1] = '合成甲';
    const existing = workbook({ 明细: rows });
    existing.Sheets.明细.F5 = { t: 'n', f: 'SUM(F3:F4)', v: 0 };
    const blank = workbook({ 明细: detailRows(2) });
    blank.Sheets.明细.F5 = { t: 'n', f: 'SUM(F3:F4)', v: 0 };
    await app.loadBatchBalance(balance);
    await app.loadBatchJournal(data);
    await app.loadBatchTemplates([['其他应收款已填.xlsx', existing], ['其他应收款空白.xlsx', blank]]);
    const results = app.el('batchRows').children.map(row => row.children[4].textContent);
    check.match(results[0], /已有同名客户/);
    check.match(results[1], /可生成 · 1 户/);
    app.fire('genBatch', 'click');
    const zip = XLSX.CFB.read((await app.readDownload('zip')).bytes, { type: 'buffer' });
    const out = XLSX.read(XLSX.CFB.find(zip, '2-1221.xlsx').content, { type: 'array' }).Sheets.明细;
    check.deepEqual([out.B3.v, out.C3.v, out.D3.v, out.E3.v], ['合成甲', 30, 100, 5]);
    check.equal(XLSX.CFB.find(zip, '1-1221.xlsx'), null, '已有同名客户的底稿不重复生成');
  },
  async '2 合并标题行不写；金额列被合并盖住时整行不填并提示'(check) {
    const rows = detailRows(6);
    rows[3] = ['一、合并范围内关联方'];
    rows[8][1] = '本项目小计';
    const template = workbook({ 明细: rows });
    template.Sheets.明细['!merges'] = ['A4:F4', 'C5:D5'].map(XLSX.utils.decode_range);
    const app = await prepareDetail(template, journal([
      ['2026-01-05', '1221', '其他应收款', '合成甲', 100, 0],
      ['2026-01-06', '1221', '其他应收款', '合成乙', 200, 0],
      ['2026-01-07', '1221', '其他应收款', '合成丙', 300, 0]
    ]));
    // 第 5 行的期初和借方被合并成一格：写进去会丢，期末却按期初算 → 整行不填
    check.match(app.el('infoBox').innerHTML, /被合并单元格挡住/);
    const out = await exportDetail(app);
    check.equal(out.B5?.v, undefined, '被合并盖住的行不写客户名');
    check.equal(out.D5, undefined, '合并从属格不写');
    check.equal(out.B6?.v, '合成乙', '下一户顺延到下一行');
    check.equal(out.B7?.v, '合成丙', '再下一户继续');
    check.equal(out.A4?.v, '一、合并范围内关联方', '合并标题行原样保留');
    check.deepEqual(out['!merges'].map(XLSX.utils.encode_range), ['A4:F4', 'C5:D5']);
    const vba = await exportMacro(app);
    check.doesNotMatch(vba, /ws\.Range\("(?:[B-F]4|B5|D5)"\)\.Value =/);
    check.match(vba, /MergeCells .*MergeArea\.Cells\(1\)\.Address Then GoTo MergeFound/);
  },
  async '3 默认选明细分组，分组标题以前的空行排在最后'(check) {
    const rows = detailRows(8);
    rows[3] = ['', '一、合并范围内关联方'];
    rows[6] = ['', '小计'];
    rows[7] = ['', '二、合并范围外关联方'];
    rows[9] = ['', '小计'];
    const app = await prepareDetail(workbook({ 明细: rows }));
    const selector = app.el('groupSel');
    check.match(selector.children[Number(selector.value)].textContent, /^一、合并范围内关联方/);
    check.match(selector.children[1].textContent, /^二、合并范围外关联方/);
    check.match(selector.children.at(-1).textContent, /^（分组标题以上）/);
    const out = await exportDetail(app);
    check.equal(out.B3, undefined);
    check.equal(out.B5?.v, '合成甲');
  },
  async '4 隐藏的空行原样保留，客户写到下一可见行'(check) {
    const template = workbook({ 明细: detailRows(2) });
    template.Sheets.明细['!rows'] = [];
    template.Sheets.明细['!rows'][2] = { hidden: true };
    const app = await prepareDetail(template);
    const out = await exportDetail(app);
    check.equal(out.B3, undefined);
    check.equal(out.B4?.v, '合成甲');
    check.equal(out['!rows'][2].hidden, true);
  },
  async '5 客户名称的换行生成单行 VBA 赋值'(check) {
    const app = await prepareDetail(workbook({ 明细: detailRows(1) }), journal([
      ['2026-01-05', '1221', '其他应收款', '北京\n华远公司', 100, 0]
    ]));
    check.match(await exportMacro(app), /^    ws\.Range\("B3"\)\.Value = "北京" & Chr\(10\) & "华远公司"$/m);
    check.equal((await exportDetail(app)).B3?.v, '北京\n华远公司');
  },
  async '6 科目 1221 汇总 122101，但排除 12210'(check) {
    const app = await prepareDetail(workbook({ 明细: detailRows(1) }), journal([
      ['2026-01-05', '1221', '其他应收款', '合成甲', 1000, 0],
      ['2026-01-06', '12210', '其他应收款', '合成甲', 500, 0],
      ['2026-01-07', '122101', '其他应收款', '合成甲', 200, 0]
    ]));
    check.equal((await exportDetail(app)).D3?.v, 1200);
    check.match(await exportMacro(app), /^    ws\.Range\("D3"\)\.Value = 1200\.00$/m);
  },
  async '7 插在合计范围内时 Excel 自己扩，问都不用问'(check) {
    const rows = detailRows(2);
    rows[2] = ['', '已有客户', 0, 50, 0, 50];
    const template = workbook({ 明细: rows });
    template.Sheets.明细.F5 = { t: 'n', f: 'SUM(F3:F4)', v: 50 };
    const app = await prepareDetail(template, journal([100, 200, 300, 400].map((amount, i) =>
      ['2026-01-05', '1221', '其他应收款', '合成客户' + (i + 1), amount, 0]
    )));
    const vba = await exportMacro(app);
    // 插在最后一个空行的位置上，落在 SUM(F3:F4) 之内 → Excel 自动撑开
    check.match(vba, /ws\.Rows\("4:6"\)\.Insert Shift:=xlDown/);
    check.match(vba, /ConfirmTotalExpansion\(ws, 4, 3, totalChanges\)/);
    // 范围内的情况不进提示分支
    check.match(vba, /If sumRange\.Row \+ sumRange\.Rows\.Count - 1 >= lastDetailRow Then GoTo NextFormula/);
    for (const [row, amount] of [[4, 100], [5, 200], [6, 300], [7, 400]]) {
      check.match(vba, new RegExp(`^    ws\\.Range\\("F${row}"\\)\\.Value = ${amount}\\.00$`, 'm'));
    }
    check.match(vba, /新行插在合计公式的范围内，Excel 已自动把它算进去/);
    check.match(vba, /个合计公式的范围没动，它们会漏掉新增行/);
    check.match(vba, /扩了 .* 个合计公式的范围，合计已含新增行/);
  },
  async '7b 合计范围止于插入点之前时才提示，默认不扩'(check) {
    const rows = detailRows(2);
    rows[2] = ['', '已有客户', 0, 50, 0, 50];
    const template = workbook({ 明细: rows });
    // 合计只到 F3，插在 F4 之下 → 落在范围之外，必须问
    template.Sheets.明细.F5 = { t: 'n', f: 'SUM(F3:F3)', v: 50 };
    const app = await prepareDetail(template, journal([100, 200, 300, 400].map((amount, i) =>
      ['2026-01-05', '1221', '其他应收款', '合成客户' + (i + 1), amount, 0]
    )));
    const vba = await exportMacro(app);
    check.match(vba, /vbYesNo \+ vbDefaultButton2/);
  },
  async '起始范围在 C3 的模板仍使用实际单元格坐标'(check) {
    const template = workbook({ 明细: [[], [], [null, null, '合成底稿'],
      [null, null, '序号', '项目名称', '期初金额', '本期借方', '本期贷方', '期末金额'],
      [], [null, null, null, '合计']] });
    template.Sheets.明细.H6 = { t: 'n', f: 'H5', v: 0 };
    template.Sheets.明细['!ref'] = 'C3:H6';
    const bytes = XLSX.write(template, { type: 'buffer', bookType: 'xlsx' });
    check.equal(XLSX.read(bytes, { type: 'buffer' }).Sheets.明细['!ref'], 'C3:H6', '夹具从 C3 起');
    const app = createApp();
    await app.loadTemplate(template);
    await app.loadData(data);
    app.setSubject('1221');
    check.match(app.el('infoBox').innerHTML, /表头第 4 行.*第 5 行起/);
    app.fire('genVba', 'click');
    check.match((await app.readDownload('bas')).bytes.toString('utf8'), /ws\.Range\("D5"\)\.Value = "合成甲"/);
    app.fire('genXlsx', 'click');
    const out = XLSX.read((await app.readDownload('xlsx')).bytes, { type: 'buffer' }).Sheets.明细;
    check.equal(out.D5?.v, '合成甲');
    check.equal(out.F5?.v, 100);
    check.equal(out.H5?.v, 95);
    check.equal(out.H6?.f, 'H5');
    check.equal(out.B3, undefined);
  },
  async '名称列的空字符串公式和数组公式从属格都保留'(check) {
    const template = workbook({ 明细: detailRows(5) });
    const sheet = template.Sheets.明细;
    sheet.B3 = { t: 's', f: 'IF(TRUE,"","已有客户")', v: '' };
    XLSX.utils.sheet_set_array_formula(sheet, 'D4:D6', 'ROW(D4:D6)');
    sheet.D4.v = 4;
    sheet.D5.v = 5;
    delete sheet.D6; // 数组范围引用仍包括 D6，文件里没有单独的 D6 节点
    const app = createApp();
    await app.loadTemplate(template);
    await app.loadData(data);
    app.setSubject('1221');
    app.fire('genXlsx', 'click');
    const out = XLSX.read((await app.readDownload('xlsx')).bytes, { type: 'buffer' }).Sheets.明细;
    check.equal(out.B3?.f, 'IF(TRUE,"","已有客户")');
    check.equal(out.B3?.v, '');
    check.equal(out.D4?.f, 'ROW(D4:D6)');
    check.equal(out.D4?.F, 'D4:D6');
    check.equal(out.D5?.F, 'D4:D6');
    check.equal(out.D5?.v, 5);
    check.equal(out.B5, undefined);
    check.equal(out.B6, undefined);
    check.equal(out.D6, undefined);
    check.equal(out.B7?.v, '合成甲');
    check.equal(out.D7?.v, 100);
  },
  async '直接导出后改科目，下一份只填新科目'(check) {
    const app = createApp();
    await app.loadTemplate(workbook({ 明细: detailRows(2) }));
    await app.loadData(journal([
      ['2026-01-05', '1221', '其他应收款', '合成甲', 100, 5],
      ['2026-01-06', '1221', '其他应收款', '合成乙', 200, 4],
      ['2026-01-07', '2203', '预收款项', '合成丙', 50, 1]
    ]));
    app.setSubject('1221');
    app.fire('genXlsx', 'click');
    const first = XLSX.read((await app.readDownload('xlsx')).bytes, { type: 'buffer' }).Sheets.明细;
    check.equal(first.B3?.v, '合成甲');
    check.equal(first.B4?.v, '合成乙');

    app.setSubject('2203');
    app.fire('genXlsx', 'click');
    const second = XLSX.read((await app.readDownload('xlsx')).bytes, { type: 'buffer' }).Sheets.明细;
    check.equal(second.B3?.v, '合成丙');
    check.equal(second.D3?.v, 50);
    check.equal(second.B4, undefined, '上次导出的客户不能残留');
    check.equal(second.D4, undefined, '上次导出的金额不能残留');
  },
  async '宏运行前检查全部目标公式，发现任意公式就停止'(check) {
    const app = createApp();
    await app.loadTemplate(workbook({ 明细: detailRows(1) }));
    await app.loadData(data);
    app.setSubject('1221');
    app.fire('genVba', 'click');
    const lines = (await app.readDownload('bas')).bytes.toString('utf8').split('\r\n');
    // 守卫语句现在排在备份之后，取到第一句写入之前就行
    const firstWrite = lines.findIndex(line => /^    ws\\.Range\\('[A-Z]+\\d+'\\)\\.Value = /.test(line));
    const beforeWrite = lines.slice(0, firstWrite);
    const guards = beforeWrite.flatMap(line => {
      const match = line.match(/^    If ws\.Range\("([A-Z]+\d+)"\)\.HasFormula Or ws\.Range\("\1"\)\.HasArray Then GoTo FormulaFound$/);
      return match ? [match[1]] : [];
    });
    check.deepEqual(guards, ['B3', 'C3', 'D3', 'E3', 'F3']);
    check.match(lines.join('\n'), /Exit Sub\nFormulaFound:\n    Say ".*公式.*没有写入/);
    check.match(lines.join('\n'), /Private Const QUIET As Boolean = False/);
  },

  async '12 逐格相加的合计要被指出，完成消息不能说「已自动算进去」'(check) {
    const rows = detailRows(2);
    const template = workbook({ 明细: rows });
    template.Sheets.明细.F5 = { t: 'n', f: 'D3+D4', v: 0 };
    const app = await prepareDetail(template, journal([100, 200, 300].map((amount, i) =>
      ['2026-01-05', '1221', '其他应收款', '合成客户' + (i + 1), amount, 0]
    )));
    const vba = await exportMacro(app);
    // 裸的 =D3+D4 以数字结尾，也必须在 SUM 判断之前被计数
    const sumIdx = vba.indexOf('If Left$(UCase$(formula), 5) <> "=SUM(" Then');
    const rightIdx = vba.indexOf('If Right$(formula, 1) <> ")" Then GoTo NextFormula');
    check.ok(sumIdx >= 0 && rightIdx > sumIdx, '先判 SUM 再判右括号');
    check.match(vba, /Private plainTotals As Long/);
    // 模块级变量在同一会话里会留着上次的值，跑宏前必须归零
    check.match(vba, /Sub 填充底稿明细\(\)\r\n    plainTotals = 0/);
    // VBE 实测：模块级变量放在 End Sub 后面会报「在 End Sub 后面只能出现注释」
    const firstProc = vba.indexOf('Private Sub Say');
    check.ok(vba.indexOf('Private plainTotals As Long') < firstProc, '模块级变量必须写在过程之前');
    check.match(vba, /个合计是逐格相加写的/);
    check.match(vba, /插行后 Excel 不会把它们扩到新行，合计会漏/);
    // 「自动算进去」那句只能留在最后的兜底分支里，逐格相加要先被拦住
    const plainIdx = vba.indexOf('个合计是逐格相加写的');
    const autoIdx = vba.indexOf('Excel 已自动把它算进去');
    check.ok(plainIdx >= 0 && autoIdx > plainIdx, '逐格相加的分支排在「自动算进去」前面');
  },
  async '13 QUIET 打开时自动扩合计，不能静默少计'(check) {
    const rows = detailRows(2);
    rows[2] = ['', '已有客户', 0, 50, 0, 50];
    const template = workbook({ 明细: rows });
    template.Sheets.明细.F5 = { t: 'n', f: 'SUM(F3:F3)', v: 50 };
    const app = await prepareDetail(template, journal([100, 200, 300].map((amount, i) =>
      ['2026-01-05', '1221', '其他应收款', '合成客户' + (i + 1), amount, 0]
    )));
    const vba = await exportMacro(app);
    check.match(vba, /If QUIET Then ConfirmTotalExpansion = True: Exit Function/);
  },
  async '14 期末列不是公式时按科目性质定方向'(check) {
    const rows = detailRows(3);
    const template = workbook({ 明细: rows });
    const app = await prepareDetail(template, journal([
      ['2026-01-05', '2203', '预收款项', '合成甲', 0, 300],
      ['2026-01-06', '2203', '预收款项', '合成乙', 0, 500]
    ]), '2203');
    check.match(app.el('statBox').innerHTML, /期初 − 借 \+ 贷/);
    const out = await exportDetail(app);
    check.equal(out.F3?.v, 300, '预收：期末 = 0 - 0 + 300 = 300（负债方向）');
  },

  async '15 明细区有纵向合并时提示「一户两行」版式'(check) {
    const rows = detailRows(5);
    const template = workbook({ 明细: rows });
    template.Sheets.明细['!merges'] = ['B4:B5', 'B6:B7'].map(XLSX.utils.decode_range);
    const app = await prepareDetail(template, journal([
      ['2026-01-05', '1221', '其他应收款', '合成甲', 100, 0],
      ['2026-01-06', '1221', '其他应收款', '合成乙', 200, 0]
    ]));
    check.match(app.el('infoBox').innerHTML, /上下合并的单元格/);
    check.match(app.el('infoBox').innerHTML, /一户一行填/);
  },
});
