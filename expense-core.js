/**
 * 底稿填充助手 · 损益类底稿与序时账优化核心（ES5 + UMD，无 DOM）
 *
 * 覆盖能力：
 *   1. 兼容双行报告式表头（附件 1）与单行优化版表头（附件 2）的序时账解析
 *   2. 损益类科目（6602 HE / 6603 HF / 6301 HJ / 6711 HK）按「项目 × 月份」归集
 *      - 自动剔除摘要含「结转」的期间损益结转行
 *      - 项目取科目名称去编码后的第 2 段
 *      - 6602/6603/6711 取 借−贷，6301 取 贷−借；HF「减：利息收入」保留负号
 *   3. 自动识别原始底稿模板（按工作表名，不依赖文件名）并生成 excel-local.ps1 写计划
 *      - 只写目录 6 格 + 审定表未审/上期列 + 月明细表月份；永不覆盖公式格
 *      - 支持 HE 占位改名（…… → 法律费用）与 HJ 合计前插行（其他）
 *      - 支持科目余额表交叉核对与幂等校验
 *   4. 序时账优化转换（附件 1 → 附件 2）：表头扁平化 + 透视汇总数据与 Excel COM 作业生成
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.ExpenseCore = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  /* ---------------- 基础工具 ---------------- */

  function str(v) {
    if (v === null || v === undefined) return '';
    return String(v);
  }

  function trim(v) {
    return str(v).replace(/^[\s\u00a0\u3000]+|[\s\u00a0\u3000]+$/g, '');
  }

  function norm(v) {
    return str(v).replace(/[\s\u00a0\u3000]/g, '').replace(/[（(][^）)]*[）)]/g, '').replace(/[：:]/g, '').toLowerCase();
  }

  function toCents(v) {
    if (v === null || v === undefined || v === '') return 0;
    if (typeof v === 'number') return isFinite(v) ? Math.round(v * 100) : 0;
    var s = trim(v).replace(/[¥￥$,，\s]/g, '');
    if (!s || !/^-?\d+(\.\d+)?$/.test(s)) return 0;
    return Math.round(parseFloat(s) * 100);
  }

  function centsToYuan(c) {
    return Math.round(c) / 100;
  }

  function moneyText(c) {
    if (c === null || c === undefined) return '';
    var n = c < 0, a = Math.abs(Math.round(c));
    var y = Math.floor(a / 100), f = a % 100;
    var s = String(y).replace(/\B(?=(\d{3})+(?!\d))/g, ',') + '.' + (f < 10 ? '0' + f : f);
    return (n ? '-' : '') + s;
  }

  function colLetter(c) {
    var s = '';
    c = c + 1;
    while (c > 0) {
      var m = (c - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      c = Math.floor((c - 1) / 26);
    }
    return s;
  }

  function cleanCode(v) {
    return trim(v).replace(/^(\d+)\.0+$/, '$1');
  }

  /* ---------------- 科目注册表 ---------------- */

  var SUBJECTS = {
    '6403': {
      code: '6403',
      name: '税金及附加',
      file: 'HC',
      dir: 'debit',
      auditSheet: '审定表',
      monthlySheet: '',
      monthlyLayout: 'none',
      standardLabels: [
        '消费税', '城市维护建设税', '教育费附加', '地方教育附加', '资源税',
        '房产税', '土地使用税', '车船使用税', '印花税', '环境保护税', '其他'
      ]
    },
    '6601': {
      code: '6601',
      name: '销售费用',
      file: 'HD',
      dir: 'debit',
      auditSheet: '审定表',
      monthlySheet: '月度明细表',
      monthlyLayout: 'blank-projects',
      standardLabels: [
        '包装费', '运输装卸费', '职工薪酬', '售后服务费', '预计产品质量保证损失',
        '销售折扣与折让', '佣金', '销售代理费', '保险费', '租赁费', '展览费',
        '广告策划费', '业务宣传费', '业务招待费', '折旧费', '差旅费', '办公费用',
        '物料消耗', '其他'
      ]
    },
    '6602': {
      code: '6602',
      name: '管理费用',
      file: 'HE',
      dir: 'debit',
      auditSheet: '管理费用审定表',
      monthlySheet: '管理费用月明细表',
      monthlyLayout: 'row-projects',
      standardLabels: [
        '业务招待费', '职工薪酬', '修理费', '开办费', '税费', '固定资产折旧',
        '无形资产摊销', '技术转让及服务', '保险费', '租赁费', '物料消耗', '办公费',
        '差旅费', '董事会费', '中介机构费用', '咨询顾问费', '诉讼费', '排污费',
        '物业管理费', '停工损失', '环境保护费', '绿化费', '党建工作经费', '法律费用', '其他'
      ]
    },
    '6603': {
      code: '6603',
      name: '财务费用',
      file: 'HF',
      dir: 'debit',
      auditSheet: '审定表',
      monthlySheet: '财务费用月明细表',
      monthlyLayout: 'col-projects',
      standardLabels: [
        '利息支出', '减：利息收入', '汇兑损失', '减：汇兑收益', '银行手续费', '其他'
      ]
    },
    '6111': {
      code: '6111',
      name: '投资收益',
      file: 'HI',
      dir: 'credit',
      auditSheet: '投资收益审定表',
      monthlySheet: '',
      monthlyLayout: 'none',
      standardLabels: [
        '权益法核算的长期股权投资收益', '成本法核算的长期股权投资收益',
        '处置长期股权投资产生的投资收益', '交易性金融资产在持有期间的投资收益',
        '处置交易性金融资产取得的投资收益', '其他债权投资在持有期间取得的利息收入',
        '其他投资收益'
      ]
    },
    '6301': {
      code: '6301',
      name: '营业外收入',
      file: 'HJ',
      dir: 'credit',
      auditSheet: '审定表',
      monthlySheet: '明细表',
      monthlyLayout: 'blank-projects',
      standardLabels: [
        '与企业日常活动无关的政府补助', '接受捐赠', '盘盈利得', '违约赔偿收入',
        '久悬未决收入', '非流动资产毁损报废利得', '出售购入的碳排放配额',
        '出售无偿取得的碳排放配额', '其他'
      ]
    },
    '6711': {
      code: '6711',
      name: '营业外支出',
      file: 'HK',
      dir: 'debit',
      auditSheet: '审定表',
      monthlySheet: '月度明细表',
      monthlyLayout: 'blank-projects',
      standardLabels: [
        '对外捐赠', '盘亏损失', '非常损失', '出售购入的碳排放配额',
        '注销购入的碳排放配额', '非流动资产毁损报废损失', '其他'
      ]
    }
  };

  var SUBJECT_ORDER = ['6403', '6601', '6602', '6603', '6111', '6301', '6711'];

  /* ---------------- 序时账解析 ---------------- */

  function sheetToRows(wb, name, XLSX) {
    var ws = wb.Sheets[name];
    if (!ws || !ws['!ref']) return { rows: [], firstRow: 0, range: null };
    var range = XLSX.utils.decode_range(ws['!ref']);
    range.s.c = 0;
    var rows = XLSX.utils.sheet_to_json(ws, { header: 1, range: range, raw: true, defval: null, blankrows: true });
    return { rows: new Array(range.s.r).concat(rows), firstRow: range.s.r, range: range };
  }

  /** 提取表头上方和表尾的元信息（期间、年份、主体账簿/单位） */
  function extractJournalMeta(rows, headerRow) {
    var meta = { period: '', year: null, company: '' };
    var scanEnd = Math.min(rows.length, headerRow > 0 ? headerRow : 8);
    var r, c, text, m;
    for (r = 0; r < scanEnd; r++) {
      var row = rows[r] || [];
      for (c = 0; c < row.length; c++) {
        text = trim(row[c]);
        if (!text) continue;
        if (!meta.period) {
          m = text.match(/期间\s*[:：]\s*([0-9.\-~\s]+)/);
          if (m) {
            meta.period = trim(m[1]);
            var ym = meta.period.match(/(20\d{2})/);
            if (ym) meta.year = parseInt(ym[1], 10);
          }
        }
        if (!meta.company) {
          m = text.match(/主体账簿\s*[:：]\s*(.+)$/);
          if (m) {
            var comp = trim(m[1]);
            comp = comp.replace(/^[\d\-_]+/, '').replace(/(集团)?企业会计准则账簿.*$/, '').replace(/账簿.*$/, '');
            if (comp) meta.company = trim(comp);
          }
        }
      }
    }
    // 也扫末尾 5 行的「单位: XXX」
    if (!meta.company && rows.length > 0) {
      for (r = Math.max(0, rows.length - 5); r < rows.length; r++) {
        var frow = rows[r] || [];
        for (c = 0; c < frow.length; c++) {
          text = trim(frow[c]);
          m = text.match(/^单位\s*[:：]\s*(.+)$/);
          if (m) { meta.company = trim(m[1]); break; }
        }
        if (meta.company) break;
      }
    }
    return meta;
  }

  /**
   * 识别序时账表头布局：
   *   - 双行表头（附件 1）：上行含 摘要 + 科目编码 + 借方 + 贷方，下行含 月/日/原币/本币
   *   - 单行优化版（附件 2）：单行含 摘要 + 科目编码 + 原币/本币/原币/本币（或 借方本币/贷方本币）
   *   - 通用单行序时账：单行含 科目代码/编码 + 借方 + 贷方
   */
  function detectJournalLayout(rows, firstRow) {
    var start = firstRow || 0;
    var limit = Math.min(rows.length, start + 20);
    for (var i = start; i < limit; i++) {
      var row = rows[i] || [];
      var vals = [];
      var colMap = Object.create(null);
      for (var j = 0; j < row.length; j++) {
        var t = trim(row[j]);
        if (t) {
          vals.push(t);
          if (colMap[t] === undefined) colMap[t] = j;
        }
      }
      if (!vals.length) continue;
      var hasCode = colMap['科目编码'] !== undefined || colMap['科目代码'] !== undefined || colMap['科目编号'] !== undefined;
      var hasSummary = colMap['摘要'] !== undefined || colMap['说明'] !== undefined;
      if (!hasCode) continue;
      if (!hasSummary && colMap['科目名称'] === undefined) continue;

      var nxt = rows[i + 1] || [];
      var nxtVals = [];
      for (var nj = 0; nj < nxt.length; nj++) {
        var nt = trim(nxt[nj]);
        if (nt) nxtVals.push(nt);
      }
      var isTwoRow = nxtVals.length > 0 && (
        nxtVals[0] === '月' || nxtVals[0] === '日' ||
        nxtVals.indexOf('原币') >= 0 || nxtVals.indexOf('本币') >= 0
      );
      var subRow = isTwoRow ? i + 1 : -1;
      var sub = isTwoRow ? nxt : [];

      var cols = {
        year: -1, month: -1, day: -1, date: -1,
        voucherType: -1, voucher: -1, entry: -1, summary: -1,
        code: -1, name: -1, aux: -1, partyCols: [], currency: -1,
        debitOrig: -1, debit: -1, creditOrig: -1, credit: -1
      };

      for (var c = 0; c < row.length; c++) {
        var h = trim(row[c]);
        var n = norm(h);
        if (!h) continue;
        if (n === '年' && cols.year < 0) cols.year = c;
        else if (n === '月' && cols.month < 0) cols.month = c;
        else if (n === '日' && cols.day < 0) cols.day = c;
        else if (/日期|date/.test(n) && cols.date < 0) cols.date = c;
        else if (/^(凭证类别|凭证字)$/.test(n) && cols.voucherType < 0) cols.voucherType = c;
        else if (/凭证号|凭证编号|凭证字号/.test(n) && cols.voucher < 0) cols.voucher = c;
        else if (/分录号/.test(n) && cols.entry < 0) cols.entry = c;
        else if (/^(摘要|说明|事由)$/.test(n) && cols.summary < 0) cols.summary = c;
        else if (/^(会计)?科目(编码|代码|编号)$/.test(n) && cols.code < 0) cols.code = c;
        else if (/^(会计)?科目(名称|全称)$/.test(n) && cols.name < 0) cols.name = c;
        else if (/^(辅助项|辅助核算|核算项目)$/.test(n)) {
          if (cols.aux < 0) cols.aux = c;
          cols.partyCols.push(c);
        }
        else if (/^(客户|供应商|往来单位|往来|客商|客户名称|供应商名称|往来单位名称|单位名称)$/.test(n)) {
          cols.partyCols.push(c);
        }
        else if (/^(币种|币别)$/.test(n) && cols.currency < 0) cols.currency = c;
      }

      if (isTwoRow) {
        for (var sc = 0; sc < sub.length; sc++) {
          var sh = trim(sub[sc]);
          if (sh === '月' && cols.month < 0) cols.month = sc;
          if (sh === '日' && cols.day < 0) cols.day = sc;
        }
        // 查找借方/贷方分组下的原币与本币列
        var group = '';
        for (var gc = 0; gc < Math.max(row.length, sub.length); gc++) {
          var gh = trim(row[gc]);
          if (gh) group = gh;
          var gs = trim(sub[gc]);
          if (group === '借方' || /借方/.test(group)) {
            if (gs === '原币' && cols.debitOrig < 0) cols.debitOrig = gc;
            else if (gs === '本币' && cols.debit < 0) cols.debit = gc;
            else if (!gs && cols.debit < 0 && gc === colMap[group]) cols.debit = gc;
          } else if (group === '贷方' || /贷方/.test(group)) {
            if (gs === '原币' && cols.creditOrig < 0) cols.creditOrig = gc;
            else if (gs === '本币' && cols.credit < 0) cols.credit = gc;
            else if (!gs && cols.credit < 0 && gc === colMap[group]) cols.credit = gc;
          }
        }
        if (cols.debit < 0 && cols.debitOrig >= 0) cols.debit = cols.debitOrig;
        if (cols.credit < 0 && cols.creditOrig >= 0) cols.credit = cols.creditOrig;
      } else {
        // 单行表头：先找显式「借方本币/借方原币/借方」「贷方本币/贷方原币/贷方」
        for (var oc = 0; oc < row.length; oc++) {
          var oh = trim(row[oc]);
          var on = norm(oh);
          if (/借方/.test(on)) {
            if (/原币/.test(on)) cols.debitOrig = oc;
            else if (/本币/.test(on) || cols.debit < 0) cols.debit = oc;
          } else if (/贷方/.test(on)) {
            if (/原币/.test(on)) cols.creditOrig = oc;
            else if (/本币/.test(on) || cols.credit < 0) cols.credit = oc;
          }
        }
        // 附件 2 格式：「原币 | 本币 | 原币 | 本币」
        if (cols.debit < 0 || cols.credit < 0) {
          var origIdx = [], localIdx = [];
          for (var pc = 0; pc < row.length; pc++) {
            var ph = trim(row[pc]);
            if (ph === '原币' || ph === '原币2') origIdx.push(pc);
            if (ph === '本币' || ph === '本币2') localIdx.push(pc);
          }
          if (localIdx.length >= 2) {
            cols.debit = localIdx[0];
            cols.credit = localIdx[1];
            if (origIdx.length >= 2) {
              cols.debitOrig = origIdx[0];
              cols.creditOrig = origIdx[1];
            }
          } else if (origIdx.length >= 2) {
            cols.debitOrig = origIdx[0];
            cols.debit = origIdx[0];
            cols.creditOrig = origIdx[1];
            cols.credit = origIdx[1];
          }
        }
      }

      if (cols.debit < 0 || cols.credit < 0) continue;

      return {
        headerRow: i,
        subRow: subRow,
        dataStart: isTwoRow ? i + 2 : i + 1,
        isTwoRow: isTwoRow,
        cols: cols,
        meta: extractJournalMeta(rows, i)
      };
    }
    return null;
  }

  /**
   * 科目名称拆段：
   *   "66020608\管理费用\办公费\其他" → { top:"管理费用", item:"办公费", sub:"其他" }
   *   "管理费用\办公费\其他"         → { top:"管理费用", item:"办公费", sub:"其他" }
   *   "财务费用\手续费用"            → { top:"财务费用", item:"手续费用", sub:"" }
   */
  function extractItem(name) {
    var raw = trim(name);
    if (!raw) return { top: '', item: '', sub: '', fullPath: '' };
    var parts = raw.split(/[\\/]+/).map(trim).filter(Boolean);
    if (parts.length && /^\d+(\.0+)?$/.test(parts[0])) {
      parts = parts.slice(1);
    }
    var top = parts[0] || '';
    var item = parts.length >= 2 ? parts[1] : top;
    var sub = parts.length >= 3 ? parts.slice(2).join('\\') : '';
    return { top: top, item: item, sub: sub, fullPath: parts.join('\\') };
  }

  function parseDateMonth(val) {
    if (val === null || val === undefined || val === '') return { year: null, month: 0, day: 0 };
    if (typeof val === 'number' && val > 20000 && val < 80000) {
      // Excel serial date
      var d = new Date(Math.round((val - 25569) * 86400 * 1000));
      return { year: d.getUTCFullYear(), month: d.getUTCMonth() + 1, day: d.getUTCDate() };
    }
    var s = trim(val);
    var m = s.match(/(\d{4})[\/\-.](\d{1,2})[\/\-.](\d{1,2})/);
    if (m) return { year: parseInt(m[1], 10), month: parseInt(m[2], 10), day: parseInt(m[3], 10) };
    return { year: null, month: 0, day: 0 };
  }

  /** 读取序时账记录（金额统一为整数分） */
  function readJournal(rows, opts) {
    opts = opts || {};
    var layout = opts.layout || detectJournalLayout(rows, opts.firstRow || 0);
    if (!layout) return { layout: null, records: [], lastDataRow: -1, footerRows: [], warnings: ['未识别到序时账表头'] };
    var c = layout.cols;
    var recs = [];
    var footerRows = [];
    var lastDataRow = layout.dataStart - 1;
    var warnings = [];

    for (var r = layout.dataStart; r < rows.length; r++) {
      var row = rows[r] || [];
      var emptyHead = true;
      for (var k = 0; k < Math.min(row.length, 9); k++) {
        if (trim(row[k]) !== '') { emptyHead = false; break; }
      }
      if (emptyHead) continue;

      var summary = c.summary >= 0 ? trim(row[c.summary]) : '';
      var codeRaw = c.code >= 0 ? cleanCode(row[c.code]) : '';
      var firstText = trim(row[0]);

      // 识别表尾总计/打印信息行
      if ((!codeRaw && /^(总计|合计|小计)$/.test(summary)) || /^单位\s*[:：]/.test(firstText)) {
        footerRows.push(r);
        continue;
      }
      if (!codeRaw || !/^\d{4,}/.test(codeRaw)) continue;

      var name = c.name >= 0 ? trim(row[c.name]) : '';
      var parsed = extractItem(name);
      var year = layout.meta.year || null;
      var month = 0, day = 0;

      if (c.month >= 0 && row[c.month] !== null && row[c.month] !== undefined && trim(row[c.month]) !== '') {
        var mv = parseInt(trim(row[c.month]), 10);
        if (mv >= 1 && mv <= 12) month = mv;
      }
      if (c.day >= 0 && row[c.day] !== null && row[c.day] !== undefined && trim(row[c.day]) !== '') {
        var dv = parseInt(trim(row[c.day]), 10);
        if (dv >= 1 && dv <= 31) day = dv;
      }
      if (c.year >= 0 && row[c.year] !== null && row[c.year] !== undefined && trim(row[c.year]) !== '') {
        var yv = parseInt(trim(row[c.year]), 10);
        if (yv >= 1990 && yv <= 2100) year = yv;
      }
      if (!month && c.date >= 0) {
        var dm = parseDateMonth(row[c.date]);
        if (dm.month) month = dm.month;
        if (dm.day) day = dm.day;
        if (dm.year && !year) year = dm.year;
      }

      var debit = toCents(row[c.debit]);
      var credit = toCents(row[c.credit]);
      var isClosing = /结转/.test(summary);
      var voucherRaw = c.voucher >= 0 ? trim(row[c.voucher]) : '';
      var voucherType = c.voucherType >= 0 ? trim(row[c.voucherType]) : '';
      var voucher = (voucherType && voucherRaw && voucherRaw.indexOf(voucherType) !== 0)
        ? (voucherType + '-' + voucherRaw)
        : voucherRaw;
      var entry = c.entry >= 0 ? cleanCode(row[c.entry]) : '';
      var aux = c.aux >= 0 ? trim(row[c.aux]) : '';
      var partyRaw = '';
      if (c.partyCols && c.partyCols.length) {
        for (var pc = 0; pc < c.partyCols.length; pc++) {
          var pv = trim(row[c.partyCols[pc]]);
          if (pv) { partyRaw = pv; break; }
        }
      }
      if (!partyRaw) partyRaw = aux;

      lastDataRow = r;
      recs.push({
        rowIndex: r,
        year: year,
        month: month,
        day: day,
        voucher: voucher,
        entry: entry,
        summary: summary,
        code: codeRaw,
        name: name,
        top: parsed.top,
        item: parsed.item,
        sub: parsed.sub,
        aux: aux,
        partyRaw: partyRaw,
        debit: debit,
        credit: credit,
        isClosing: isClosing
      });
    }

    return {
      layout: layout,
      records: recs,
      lastDataRow: lastDataRow,
      footerRows: footerRows,
      warnings: warnings
    };
  }

  /** 从整个工作簿中挑出真正的序时账工作表（排除 Sheet1 透视表，行数最多者优先） */
  function pickJournalSheet(wb, XLSX) {
    var best = null;
    for (var i = 0; i < wb.SheetNames.length; i++) {
      var sn = wb.SheetNames[i];
      var grid = sheetToRows(wb, sn, XLSX);
      var layout = detectJournalLayout(grid.rows, grid.firstRow);
      if (!layout) continue;
      var parsed = readJournal(grid.rows, { layout: layout, firstRow: grid.firstRow });
      if (!best || parsed.records.length > best.parsed.records.length) {
        best = { name: sn, grid: grid, layout: layout, parsed: parsed };
      }
    }
    return best;
  }

  /* ---------------- 损益归集与映射 ---------------- */

  function mappingKey(prefix, item, sub) {
    return prefix + '|' + (item || '') + '|' + (sub || '');
  }

  /**
   * 科目项目 → 底稿项目映射（数据规则 + 人工覆盖）
   * 返回 { label, confidence: 'high'|'medium'|'low', reason, sign }
   */
  function labelFor(prefix, item, sub, rows, overrides) {
    var subj = SUBJECTS[prefix];
    var it = trim(item);
    var sb = trim(sub);
    var keyFull = mappingKey(prefix, it, sb);
    var keyItem = mappingKey(prefix, it, '');

    if (overrides) {
      if (overrides[keyFull]) {
        return { label: overrides[keyFull], confidence: 'high', reason: '人工指定', sign: 1, overridden: true };
      }
      if (overrides[keyItem]) {
        return { label: overrides[keyItem], confidence: 'high', reason: '人工指定', sign: 1, overridden: true };
      }
    }

    if (prefix === '6403') {
      if (/城建|城市维护建设/.test(it)) return { label: '城市维护建设税', confidence: 'high', reason: '', sign: 1 };
      if (/地方教育/.test(it)) return { label: '地方教育附加', confidence: 'high', reason: '占位行改名或标准归类', sign: 1 };
      if (/教育费附加/.test(it)) return { label: '教育费附加', confidence: 'high', reason: '', sign: 1 };
      if (/印花/.test(it)) return { label: '印花税', confidence: 'high', reason: '', sign: 1 };
      if (/房产/.test(it)) return { label: '房产税', confidence: 'high', reason: '', sign: 1 };
      if (/土地使用/.test(it)) return { label: '土地使用税', confidence: 'high', reason: '', sign: 1 };
      if (/车船/.test(it)) return { label: '车船使用税', confidence: 'high', reason: '', sign: 1 };
      if (/消费税/.test(it)) return { label: '消费税', confidence: 'high', reason: '', sign: 1 };
      if (/资源税/.test(it)) return { label: '资源税', confidence: 'high', reason: '', sign: 1 };
      if (subj && subj.standardLabels.indexOf(it) >= 0) return { label: it, confidence: 'high', reason: '', sign: 1 };
      return { label: it || '其他', confidence: 'low', reason: '未命中税金及附加标准税种，请确认（可自动填入占位行）', sign: 1 };
    }

    if (prefix === '6601') {
      if (it === '办公费' || it === '办公费用') return { label: '办公费用', confidence: 'high', reason: '', sign: 1 };
      if (/运费|运输|装卸/.test(it)) return { label: '运输装卸费', confidence: 'high', reason: '', sign: 1 };
      if (/广告/.test(it)) return { label: '广告策划费', confidence: 'high', reason: '', sign: 1 };
      if (/宣传/.test(it)) return { label: '业务宣传费', confidence: 'high', reason: '', sign: 1 };
      if (/折旧/.test(it)) return { label: '折旧费', confidence: 'high', reason: '', sign: 1 };
      if (subj && subj.standardLabels.indexOf(it) >= 0) return { label: it, confidence: 'high', reason: '', sign: 1 };
      return { label: it || '其他', confidence: 'low', reason: '未命中销售费用标准项目，请人工确认归属', sign: 1 };
    }

    if (prefix === '6111') {
      if (/权益法/.test(it)) return { label: '权益法核算的长期股权投资收益', confidence: 'high', reason: '', sign: 1 };
      if (/成本法/.test(it)) return { label: '成本法核算的长期股权投资收益', confidence: 'high', reason: '', sign: 1 };
      if (/其他/.test(it) || !it) return { label: '其他投资收益', confidence: 'medium', reason: '', sign: 1 };
      return { label: it, confidence: 'low', reason: '投资收益明细请确认对应披露行', sign: 1 };
    }

    if (prefix === '6602') {
      if (it === '办公费') return { label: '办公费', confidence: 'high', reason: '', sign: 1 };
      if (it === '法律服务费' || it === '法律费用') return { label: '法律费用', confidence: 'high', reason: '占位行改名或标准归类', sign: 1 };
      if (it === '其他费用' && /律师|法务|法律/.test(sb)) {
        return { label: '法律费用', confidence: 'low', reason: '子目为「' + sb + '」，建议归入法律费用，请确认', sign: 1 };
      }
      if (it === '其他' || it === '其他费用') {
        return { label: '其他', confidence: 'medium', reason: '「' + it + (sb ? '\\' + sb : '') + '」默认归其他，请核对业务实质', sign: 1 };
      }
      if (subj && subj.standardLabels.indexOf(it) >= 0) {
        return { label: it, confidence: 'high', reason: '', sign: 1 };
      }
      return { label: it || '其他', confidence: 'low', reason: '未命中管理费用标准项目，请人工确认归属', sign: 1 };
    }

    if (prefix === '6603') {
      if (/手续费/.test(it)) return { label: '银行手续费', confidence: 'high', reason: '', sign: 1 };
      if (/利息收入/.test(it)) return { label: '减：利息收入', confidence: 'high', reason: '按序时账借−贷保留负号列示', sign: -1 };
      if (/利息费用|利息支出/.test(it)) return { label: '利息支出', confidence: 'high', reason: '', sign: 1 };
      if (/汇兑损失/.test(it)) return { label: '汇兑损失', confidence: 'high', reason: '', sign: 1 };
      if (/汇兑收益/.test(it)) return { label: '减：汇兑收益', confidence: 'high', reason: '', sign: -1 };
      if (it === '其他') return { label: '其他', confidence: 'medium', reason: '', sign: 1 };
      return { label: '其他', confidence: 'low', reason: '未命中财务费用标准项目，默认归其他，请确认', sign: 1 };
    }

    if (prefix === '6301') {
      if (/政府补助/.test(it)) return { label: '与企业日常活动无关的政府补助', confidence: 'high', reason: '', sign: 1 };
      if (/接受捐赠|捐赠/.test(it)) return { label: '接受捐赠', confidence: 'high', reason: '', sign: 1 };
      if (/盘盈/.test(it)) return { label: '盘盈利得', confidence: 'high', reason: '', sign: 1 };
      if (/违约|赔偿/.test(it)) return { label: '违约赔偿收入', confidence: 'high', reason: '', sign: 1 };
      if (/久悬/.test(it)) return { label: '久悬未决收入', confidence: 'high', reason: '', sign: 1 };
      if (/毁损|报废/.test(it)) return { label: '非流动资产毁损报废利得', confidence: 'high', reason: '', sign: 1 };
      if (/其他/.test(it) || !it) return { label: '其他', confidence: 'high', reason: '审定表合计前插行或匹配其他', sign: 1 };
      return { label: '其他', confidence: 'low', reason: '未命中营业外收入标准项目，请确认', sign: 1 };
    }

    if (prefix === '6711') {
      if (/捐赠/.test(it)) return { label: '对外捐赠', confidence: 'high', reason: '', sign: 1 };
      if (/盘亏/.test(it)) return { label: '盘亏损失', confidence: 'high', reason: '', sign: 1 };
      if (/非常损失/.test(it)) return { label: '非常损失', confidence: 'high', reason: '', sign: 1 };
      if (/毁损|报废/.test(it)) return { label: '非流动资产毁损报废损失', confidence: 'high', reason: '', sign: 1 };
      // 检查摘要是否含罚金/罚款/滞纳金/捐赠等需关注归类的业务
      var flaggedSummary = '';
      if (rows && rows.length) {
        for (var i = 0; i < rows.length; i++) {
          if (/罚金|罚款|滞纳金|违约金|捐赠/.test(rows[i].summary || '')) {
            flaggedSummary = rows[i].summary;
            break;
          }
        }
      }
      if (flaggedSummary) {
        return {
          label: '其他',
          confidence: 'low',
          reason: '摘要含「' + flaggedSummary + '」，部分底稿归入「非常损失」，请人工确认',
          sign: 1
        };
      }
      if (/其他/.test(it) || !it) return { label: '其他', confidence: 'high', reason: '', sign: 1 };
      return { label: '其他', confidence: 'low', reason: '未命中营业外支出标准项目，请确认', sign: 1 };
    }

    return { label: it || '其他', confidence: 'low', reason: '未登记科目', sign: 1 };
  }

  /**
   * 按科目前缀归集序时账记录（自动剔除摘要含「结转」的行）
   * 返回：
   *   {
   *     prefix, subject, closingSkipped, recordCount,
   *     totalCents, months[1..12],
   *     grossDebit, grossCredit, allDebit, allCredit,
   *     groups: { groupKey: { item, sub, months[0..12], total, rows[] } }
   *   }
   */
  function aggregateByItem(records, prefix, opts) {
    opts = opts || {};
    var subj = SUBJECTS[prefix] || { code: prefix, name: prefix, dir: 'debit' };
    var groups = Object.create(null);
    var groupOrder = [];
    var monthsTotal = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0];
    var totalCents = 0;
    var closingSkipped = 0;
    var recordCount = 0;
    var grossDebit = 0, grossCredit = 0;
    var allDebit = 0, allCredit = 0;

    for (var i = 0; i < records.length; i++) {
      var rec = records[i];
      if (!rec.code || rec.code.indexOf(prefix) !== 0) continue;
      allDebit += rec.debit;
      allCredit += rec.credit;
      if (rec.isClosing && opts.includeClosing !== true) {
        closingSkipped++;
        continue;
      }
      recordCount++;
      grossDebit += rec.debit;
      grossCredit += rec.credit;

      var net = subj.dir === 'credit' ? (rec.credit - rec.debit) : (rec.debit - rec.credit);
      // 保留 (item, sub) 分组以便「其他费用\律师费」能单独映射；同 item 无特殊子目的自然合并
      var subKey = (prefix === '6602' && rec.item === '其他费用' && rec.sub) ? rec.sub : '';
      var gKey = mappingKey(prefix, rec.item, subKey);
      if (!groups[gKey]) {
        groups[gKey] = {
          key: gKey,
          prefix: prefix,
          item: rec.item,
          sub: subKey,
          subs: [],
          months: [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0],
          total: 0,
          debit: 0,
          credit: 0,
          rows: []
        };
        groupOrder.push(gKey);
      }
      var g = groups[gKey];
      var m = (rec.month >= 1 && rec.month <= 12) ? rec.month : 0;
      g.months[m] += net;
      g.total += net;
      g.debit += rec.debit;
      g.credit += rec.credit;
      g.rows.push(rec);
      if (rec.sub && g.subs.indexOf(rec.sub) < 0) g.subs.push(rec.sub);
      monthsTotal[m] += net;
      totalCents += net;
    }

    var list = groupOrder.map(function (k) { return groups[k]; });
    return {
      prefix: prefix,
      subject: subj,
      closingSkipped: closingSkipped,
      recordCount: recordCount,
      totalCents: totalCents,
      months: monthsTotal,
      grossDebit: grossDebit,
      grossCredit: grossCredit,
      allDebit: allDebit,
      allCredit: allCredit,
      groups: groups,
      list: list
    };
  }

  /** 将归集组按映射规则合并为底稿目标项目维度 */
  function mapAggregatedItems(curAgg, priorAgg, prefix, overrides) {
    var byLabel = Object.create(null);
    var labelOrder = [];
    var mappingRows = [];
    var seenKeys = Object.create(null);

    function ensureLabel(label) {
      if (!byLabel[label]) {
        byLabel[label] = {
          label: label,
          curTotal: 0,
          priorTotal: 0,
          curMonths: [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0],
          priorMonths: [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0],
          sources: []
        };
        labelOrder.push(label);
      }
      return byLabel[label];
    }

    function collectKeys(agg) {
      if (!agg || !agg.list) return;
      for (var i = 0; i < agg.list.length; i++) {
        var g = agg.list[i];
        if (!seenKeys[g.key]) {
          seenKeys[g.key] = { key: g.key, item: g.item, sub: g.sub, cur: null, prior: null };
        }
      }
    }
    collectKeys(curAgg);
    collectKeys(priorAgg);

    var keys = Object.keys(seenKeys);
    for (var i = 0; i < keys.length; i++) {
      var k = keys[i];
      var cg = curAgg && curAgg.groups[k] ? curAgg.groups[k] : null;
      var pg = priorAgg && priorAgg.groups[k] ? priorAgg.groups[k] : null;
      var allRows = (cg ? cg.rows : []).concat(pg ? pg.rows : []);
      var info = labelFor(prefix, seenKeys[k].item, seenKeys[k].sub, allRows, overrides);
      var bucket = ensureLabel(info.label);
      var m;
      if (cg) {
        bucket.curTotal += cg.total;
        for (m = 0; m <= 12; m++) bucket.curMonths[m] += cg.months[m];
      }
      if (pg) {
        bucket.priorTotal += pg.total;
        for (m = 0; m <= 12; m++) bucket.priorMonths[m] += pg.months[m];
      }
      bucket.sources.push({ key: k, item: seenKeys[k].item, sub: seenKeys[k].sub });
      mappingRows.push({
        key: k,
        prefix: prefix,
        item: seenKeys[k].item,
        sub: seenKeys[k].sub,
        subs: (cg ? cg.subs : []).concat(pg ? pg.subs : []).filter(function (v, idx, arr) { return arr.indexOf(v) === idx; }),
        curTotal: cg ? cg.total : 0,
        priorTotal: pg ? pg.total : 0,
        label: info.label,
        confidence: info.confidence,
        reason: info.reason,
        overridden: !!info.overridden,
        sampleSummary: allRows.length ? allRows[0].summary : ''
      });
    }

    return {
      byLabel: byLabel,
      labels: labelOrder,
      mappingRows: mappingRows
    };
  }

  /* ---------------- 余额表交叉核对 ---------------- */

  /**
   * 用科目辅助余额表核对损益类科目发生额（不改变写数口径，仅输出核对结论与告警）
   */
  function crossCheckBalance(curAgg, balanceRecords, prefix) {
    if (!balanceRecords || !balanceRecords.length) {
      return { checked: false, ok: true, message: '未上传科目余额表（可选）' };
    }
    var subj = SUBJECTS[prefix] || { name: prefix, dir: 'debit' };
    var matched = balanceRecords.filter(function (r) {
      if (r.party) return false;
      return r.code === prefix;
    });
    if (!matched.length) {
      // 回退：找该前缀下的顶层子科目汇总
      var subs = balanceRecords.filter(function (r) {
        return !r.party && r.code.indexOf(prefix) === 0;
      });
      if (!subs.length) {
        if (!curAgg || curAgg.totalCents === 0) {
          return { checked: true, ok: true, message: '余额表与序时账均无 ' + prefix + ' 发生额' };
        }
        return { checked: true, ok: false, message: '余额表未找到科目 ' + prefix + '，但序时账净额 ' + moneyText(curAgg.totalCents) };
      }
      // 只取最短编码层级
      var minLen = subs.reduce(function (m, r) { return Math.min(m, r.code.length); }, 99);
      matched = subs.filter(function (r) { return r.code.length === minLen; });
    }
    var balDebit = 0, balCredit = 0;
    for (var i = 0; i < matched.length; i++) {
      balDebit += matched[i].debit || 0;
      balCredit += matched[i].credit || 0;
    }
    var jDebit = curAgg ? curAgg.allDebit : 0;
    var jCredit = curAgg ? curAgg.allCredit : 0;
    var jNet = curAgg ? curAgg.totalCents : 0;
    var balDirAmt = subj.dir === 'credit' ? balCredit : balDebit;

    if (balDebit === jDebit && balCredit === jCredit) {
      return {
        checked: true,
        ok: true,
        message: '余额表核对一致（借方 ' + moneyText(balDebit) + '，贷方 ' + moneyText(balCredit) + '）'
      };
    }
    if (balDirAmt === jNet) {
      return {
        checked: true,
        ok: true,
        message: '余额表本期发生额与序时账净额一致（' + moneyText(jNet) + '）'
      };
    }
    return {
      checked: true,
      ok: false,
      message: '余额表与序时账存在差异：余额表借/贷 ' + moneyText(balDebit) + '/' + moneyText(balCredit) +
        '，序时账含结转借/贷 ' + moneyText(jDebit) + '/' + moneyText(jCredit) + '（净额 ' + moneyText(jNet) + '）'
    };
  }

  /* ---------------- 模板识别与写入计划 ---------------- */

  /** 按工作表名与标题识别原始模板科目（不依赖文件名，覆盖 HC/HD/HE/HF/HI/HJ/HK） */
  function identifyExpenseTemplate(wb, XLSX) {
    var names = wb.SheetNames || [];
    if (names.indexOf('管理费用审定表') >= 0 && names.indexOf('管理费用月明细表') >= 0) return '6602';
    if (names.indexOf('财务费用月明细表') >= 0) return '6603';
    if (names.indexOf('投资收益审定表') >= 0) return '6111';
    if (names.indexOf('审定表') >= 0) {
      var title = '';
      var ws = wb.Sheets['审定表'];
      if (ws) {
        var b1 = ws.B1 && ws.B1.v ? str(ws.B1.v) : '';
        var a1 = ws.A1 && ws.A1.v ? str(ws.A1.v) : '';
        title = b1 + ' ' + a1;
      }
      if (/税金及附加/.test(title)) return '6403';
      if (/销售费用/.test(title) || names.indexOf('销售费用细节测试表') >= 0) return '6601';
      if (/营业外收入/.test(title) || names.indexOf('政府补助检查表') >= 0) return '6301';
      if (/营业外支出/.test(title) || names.indexOf('月度明细表') >= 0) return '6711';
      if (/财务费用/.test(title)) return '6603';
      if (/管理费用/.test(title)) return '6602';
      if (/投资收益/.test(title)) return '6111';
    }
    // 兜底：查目录页 C3
    var toc = wb.Sheets['目录'];
    if (toc && toc.C3 && toc.C3.v) {
      var proj = trim(toc.C3.v);
      if (proj === '税金及附加') return '6403';
      if (proj === '销售费用') return '6601';
      if (proj === '管理费用') return '6602';
      if (proj === '财务费用') return '6603';
      if (proj === '投资收益') return '6111';
      if (proj === '营业外收入') return '6301';
      if (proj === '营业外支出') return '6711';
    }
    return null;
  }

  function cellInfo(ws, r, c, XLSX) {
    var addr = XLSX.utils.encode_cell({ r: r, c: c });
    var cell = ws[addr];
    if (!cell) return { exists: false, hasFormula: false, formula: '', value: null, addr: addr };
    return {
      exists: true,
      hasFormula: !!(cell.f || cell.F),
      formula: cell.f ? String(cell.f) : '',
      value: cell.v !== undefined ? cell.v : null,
      addr: addr
    };
  }

  function isMergedSub(ws, r, c) {
    var merges = ws['!merges'] || [];
    for (var i = 0; i < merges.length; i++) {
      var rg = merges[i];
      if (r >= rg.s.r && r <= rg.e.r && c >= rg.s.c && c <= rg.e.c) {
        if (rg.s.r !== r || rg.s.c !== c) return true;
      }
    }
    return false;
  }

  /** 安全规划单格写入：保护公式、跳过同值（幂等）、冲突时记录告警 */
  function planCellWrite(ws, r, c, value, isText, XLSX, sheetName, warnings, preview, opts) {
    opts = opts || {};
    var info = cellInfo(ws, r, c, XLSX);
    if (info.hasFormula) {
      warnings.push(sheetName + '!' + info.addr + ' 为公式格（=' + info.formula + '），已跳过保护');
      return null;
    }
    if (isMergedSub(ws, r, c)) {
      warnings.push(sheetName + '!' + info.addr + ' 为合并从属格，已跳过');
      return null;
    }
    var hasPrev = info.value !== null && info.value !== undefined && trim(info.value) !== '';
    if (isText) {
      var wantText = str(value);
      if (hasPrev) {
        if (str(info.value) === wantText) return null; // 幂等跳过
        if (!opts.allowReplace) {
          warnings.push(sheetName + '!' + info.addr + ' 已有内容「' + info.value + '」，未覆盖');
          return null;
        }
        preview.push({ sheet: sheetName, addr: info.addr, value: wantText, prev: str(info.value) });
        return { col: c, value: wantText, text: true, previous: str(info.value) };
      }
      preview.push({ sheet: sheetName, addr: info.addr, value: wantText, prev: '' });
      return { col: c, value: wantText, text: true };
    } else {
      var wantNum = Number(value);
      if (hasPrev) {
        var prevNum = typeof info.value === 'number' ? info.value : parseFloat(String(info.value).replace(/,/g, ''));
        if (isFinite(prevNum) && Math.abs(prevNum - wantNum) < 0.005) return null; // 幂等跳过
        if (!opts.allowReplace) {
          warnings.push(sheetName + '!' + info.addr + ' 已有数值「' + info.value + '」与待写值 ' + wantNum + ' 不一致，已跳过');
          return null;
        }
        preview.push({ sheet: sheetName, addr: info.addr, value: wantNum, prev: str(info.value) });
        return { col: c, value: wantNum, previous: str(info.value) };
      }
      preview.push({ sheet: sheetName, addr: info.addr, value: wantNum, prev: '' });
      return { col: c, value: wantNum };
    }
  }

  function groupPlanRows(writes) {
    var byRow = Object.create(null);
    var order = [];
    for (var i = 0; i < writes.length; i++) {
      var w = writes[i];
      if (!byRow[w.row]) { byRow[w.row] = []; order.push(w.row); }
      byRow[w.row].push(w.cell);
    }
    order.sort(function (a, b) { return a - b; });
    return order.map(function (r) { return { row: r, cells: byRow[r] }; });
  }

  /** 动态识别审定表结构：标签列、本期未审列、上期审定列、数据行与合计行（兼容单行/双行表头及空白项目槽） */
  function scanAuditSheet(ws, rows, XLSX) {
    var headerRow = -1, subRow = -1;
    var labelCol = -1, curCol = -1, priorCol = -1;
    for (var r = 0; r < Math.min(rows.length, 15); r++) {
      var row = rows[r] || [];
      var next = rows[r + 1] || [];
      for (var c = 0; c < row.length; c++) {
        var h = norm(row[c]);
        if (/^(项目名称|项目)$/.test(h) && labelCol < 0) labelCol = c;
      }
      if (labelCol >= 0) {
        headerRow = r;
        var period = '';
        var nextHasSub = false;
        for (var c2 = 0; c2 < Math.max(row.length, next.length); c2++) {
          var h1 = norm(row[c2]);
          var h2 = norm(next[c2]);
          if (h1) period = h1;
          // 单行表头直接带「本期未审数」和「上期审定数/上年同期审定额/上期同期审定数」（如 HC/HD/HI）
          if (/未审数/.test(h1) && curCol < 0) curCol = c2;
          if (/^(上期|上年).*审定/.test(h1) && priorCol < 0) priorCol = c2;
          // 双行表头在下一行带「未审数 / 审定数 / 金额 / 结构比」（如 HE/HF/HJ/HK/HC/HD）
          if (/未审数/.test(h2) && curCol < 0) { curCol = c2; nextHasSub = true; }
          if (/上期|上年/.test(period) && (/审定数/.test(h2) || /^金额$/.test(h2)) && priorCol < 0) {
            priorCol = c2;
            nextHasSub = true;
          }
          if (/^(金额|结构比|审计调整|重分类调整|映射号|科目编号)$/.test(h2)) nextHasSub = true;
        }
        if (nextHasSub) subRow = r + 1;
        if (curCol >= 0) break;
        labelCol = -1;
        priorCol = -1;
        subRow = -1;
      }
    }
    if (headerRow < 0 || curCol < 0) return null;
    var dataStart = (subRow >= 0 ? subRow : headerRow) + 1;
    var totalRow = -1;
    var labelRows = Object.create(null);
    var placeholders = [];
    var lastItemRow = dataStart;

    for (var rr = dataStart; rr < rows.length; rr++) {
      var rdata = rows[rr] || [];
      var lbl = trim(rdata[labelCol]);
      if (/^(合计|总计)$/.test(norm(lbl))) { totalRow = rr; break; }
      if (!lbl) {
        // 如 HI 投资收益审定表第 8-11 行为空白可填项目行（带公式列但标签空）
        placeholders.push({ row: rr, text: '' });
      } else if (/^[…\.·\-—]+$/.test(lbl)) {
        placeholders.push({ row: rr, text: lbl });
      } else {
        labelRows[lbl] = rr;
      }
      lastItemRow = rr;
    }
    return {
      headerRow: headerRow,
      subRow: subRow,
      dataStart: dataStart,
      totalRow: totalRow,
      lastItemRow: lastItemRow,
      labelCol: labelCol,
      curCol: curCol,
      priorCol: priorCol,
      labelRows: labelRows,
      placeholders: placeholders
    };
  }

  /** 解析管理费用月明细表里「=管理费用审定表!B<r>」的引用，结合已计划的占位改名 */
  function resolveMonthlyLabel(ws, r, labelCol, auditSheetName, auditRows, auditRenames, XLSX) {
    var info = cellInfo(ws, r, labelCol, XLSX);
    if (info.hasFormula) {
      var m = info.formula.match(/!?\s*\$?([A-Z]{1,3})\$?(\d+)$/i);
      if (m) {
        var refRow = parseInt(m[2], 10) - 1;
        var refCol = XLSX.utils.decode_col(m[1].toUpperCase());
        if (auditRenames[refRow]) return auditRenames[refRow];
        var arow = auditRows[refRow] || [];
        return trim(arow[refCol]);
      }
    }
    return trim(info.value);
  }

  /**
   * 为单份损益底稿模板构建 excel-local.ps1 兼容的写入计划
   */
  function buildExpenseWritePlan(wb, XLSX, subjectCode, curAgg, priorAgg, opts) {
    opts = opts || {};
    var subj = SUBJECTS[subjectCode];
    if (!subj) return { error: '不支持的损益科目代码：' + subjectCode };

    var warnings = [];
    var preview = [];
    var jobs = [];
    var checks = [];
    var mapped = mapAggregatedItems(curAgg, priorAgg, subjectCode, opts.overrides);

    // 1. 目录 6 格
    var tocInfo = opts.toc || {};
    if (wb.Sheets['目录']) {
      var tocWs = wb.Sheets['目录'];
      var tocWrites = [];
      var tocFields = [
        { key: 'company', row: 1, col: 2, label: '被审计单位' },      // C2
        { key: 'periodEnd', row: 2, col: 5, label: '截止日/期间' },   // F3
        { key: 'preparer', row: 3, col: 2, label: '编制人' },         // C4
        { key: 'reviewer', row: 3, col: 5, label: '复核人' },         // F4
        { key: 'preparedDate', row: 4, col: 2, label: '编制日期' },   // C5
        { key: 'reviewedDate', row: 4, col: 5, label: '复核日期' }    // F5
      ];
      for (var tf = 0; tf < tocFields.length; tf++) {
        var field = tocFields[tf];
        var val = trim(tocInfo[field.key]);
        if (!val) continue;
        // 检测旧被审计单位不一致并提示
        var existingToc = cellInfo(tocWs, field.row, field.col, XLSX);
        if (field.key === 'company' && existingToc.value && trim(existingToc.value) !== val) {
          warnings.push('目录!C2 原公司名「' + trim(existingToc.value) + '」将更新为「' + val + '」');
        }
        var cellPlan = planCellWrite(tocWs, field.row, field.col, val, true, XLSX, '目录', warnings, preview, { allowReplace: true });
        if (cellPlan) tocWrites.push({ row: field.row, cell: cellPlan });
      }
      if (tocWrites.length) {
        jobs.push({ sheet: '目录', plan: groupPlanRows(tocWrites) });
      }
    }

    // 2. 审定表
    var auditName = wb.Sheets[subj.auditSheet] ? subj.auditSheet : (wb.Sheets['审定表'] ? '审定表' : '');
    if (!auditName) return { error: '模板缺少审定表（期望：' + subj.auditSheet + '）' };
    var auditWs = wb.Sheets[auditName];
    var auditGrid = sheetToRows(wb, auditName, XLSX);
    var auditScan = scanAuditSheet(auditWs, auditGrid.rows, XLSX);
    if (!auditScan) return { error: '无法识别审定表「' + auditName + '」的表头结构' };

    var auditWrites = [];
    var auditRenames = Object.create(null); // row -> newLabel
    var insertLabels = [];
    var placeholderCursor = 0;
    var activeLabels = mapped.labels.filter(function (lbl) {
      var b = mapped.byLabel[lbl];
      return b.curTotal !== 0 || b.priorTotal !== 0;
    });

    // 先决定每个有数项目落在哪一行（匹配已有行 / 占位改名 / 计划插行）
    var labelTargetRow = Object.create(null);
    for (var li = 0; li < activeLabels.length; li++) {
      var lbl = activeLabels[li];
      if (auditScan.labelRows[lbl] !== undefined) {
        labelTargetRow[lbl] = auditScan.labelRows[lbl];
      } else if (placeholderCursor < auditScan.placeholders.length) {
        var ph = auditScan.placeholders[placeholderCursor++];
        labelTargetRow[lbl] = ph.row;
        auditRenames[ph.row] = lbl;
        warnings.push(auditName + '!' + colLetter(auditScan.labelCol) + (ph.row + 1) +
          ' 占位行「' + ph.text + '」改名为「' + lbl + '」');
        var renameCell = planCellWrite(auditWs, ph.row, auditScan.labelCol, lbl, true, XLSX, auditName, warnings, preview, { allowReplace: true });
        if (renameCell) auditWrites.push({ row: ph.row, cell: renameCell });
      } else {
        insertLabels.push(lbl);
      }
    }

    var auditInsertCount = insertLabels.length;
    var auditInsertRow1Based = 0; // 1-based for excel-local.ps1
    if (auditInsertCount > 0) {
      if (auditScan.totalRow < 0) {
        warnings.push(auditName + ' 找不到合计行，无法为「' + insertLabels.join('、') + '」插行');
        auditInsertCount = 0;
      } else {
        // 插在合计行上一行（lastItemRow）的位置，这样处于 SUM(D6:D13) 范围内，Excel 会自动扩 SUM 范围，
        // 且复制 lastItemRow（移到 lastItemRow + insertCount）的公式与合并格到新行！
        var insRow0 = auditScan.lastItemRow;
        auditInsertRow1Based = insRow0 + 1;
        var copiedLabel = trim((auditGrid.rows[insRow0] || [])[auditScan.labelCol]);
        // 已有行中 row >= insRow0 的行号因插行会下移
        Object.keys(labelTargetRow).forEach(function (k) {
          if (labelTargetRow[k] >= insRow0) labelTargetRow[k] += auditInsertCount;
        });
        for (var ii = 0; ii < insertLabels.length; ii++) {
          var ilbl = insertLabels[ii];
          var newRow0 = insRow0 + ii;
          labelTargetRow[ilbl] = newRow0;
          warnings.push(auditName + ' 第 ' + (newRow0 + 1) + ' 行自动插入新项目「' + ilbl + '」（位于合计行前）');
          // 新行复制自 lastItemRow，所以标签格原有内容等于 copiedLabel，传 previous 让 excel-local.ps1 安全替换
          var lblWrite = { col: auditScan.labelCol, value: ilbl, text: true };
          if (copiedLabel) lblWrite.previous = copiedLabel;
          preview.push({ sheet: auditName, addr: colLetter(auditScan.labelCol) + (newRow0 + 1), value: ilbl, prev: copiedLabel + ' (插行)' });
          auditWrites.push({ row: newRow0, cell: lblWrite });
        }
      }
    }

    // 写审定表金额（本期未审数 + 上期审定数）
    var auditCurSum = 0, auditPriorSum = 0;
    for (var ai = 0; ai < activeLabels.length; ai++) {
      var albl = activeLabels[ai];
      var bucket = mapped.byLabel[albl];
      var targetRow0 = labelTargetRow[albl];
      if (targetRow0 === undefined) continue;
      var isInserted = insertLabels.indexOf(albl) >= 0;

      if (bucket.curTotal !== 0) {
        auditCurSum += bucket.curTotal;
        var curVal = centsToYuan(bucket.curTotal);
        if (isInserted) {
          preview.push({ sheet: auditName, addr: colLetter(auditScan.curCol) + (targetRow0 + 1), value: curVal, prev: '' });
          auditWrites.push({ row: targetRow0, cell: { col: auditScan.curCol, value: curVal } });
        } else {
          var cw = planCellWrite(auditWs, targetRow0, auditScan.curCol, curVal, false, XLSX, auditName, warnings, preview, opts);
          if (cw) auditWrites.push({ row: targetRow0, cell: cw });
        }
      }
      if (bucket.priorTotal !== 0 && auditScan.priorCol >= 0) {
        auditPriorSum += bucket.priorTotal;
        var priorVal = centsToYuan(bucket.priorTotal);
        if (isInserted) {
          preview.push({ sheet: auditName, addr: colLetter(auditScan.priorCol) + (targetRow0 + 1), value: priorVal, prev: '' });
          auditWrites.push({ row: targetRow0, cell: { col: auditScan.priorCol, value: priorVal } });
        } else {
          var pw = planCellWrite(auditWs, targetRow0, auditScan.priorCol, priorVal, false, XLSX, auditName, warnings, preview, opts);
          if (pw) auditWrites.push({ row: targetRow0, cell: pw });
        }
      }
    }

    if (auditWrites.length || auditInsertCount > 0) {
      var auditJob = { sheet: auditName, plan: groupPlanRows(auditWrites) };
      if (auditInsertCount > 0) {
        auditJob.insertCount = auditInsertCount;
        auditJob.insertRow = auditInsertRow1Based;
      }
      jobs.push(auditJob);
    }

    // 3. 月明细表
    var monthlyName = wb.Sheets[subj.monthlySheet] ? subj.monthlySheet : '';
    var monthlyCurSum = 0, monthlyPriorSum = 0;
    if (monthlyName) {
      var mWs = wb.Sheets[monthlyName];
      var mGrid = sheetToRows(wb, monthlyName, XLSX);
      var mRows = mGrid.rows;
      var mWrites = [];

      if (subj.monthlyLayout === 'row-projects') {
        // HE 管理费用月明细表：行=项目，列=1月..12月，下方有「上年...」行按月填上期
        var mHeaderRow = -1, mLabelCol = -1, monthCols = {};
        for (var mr = 0; mr < Math.min(mRows.length, 12); mr++) {
          var mrow = mRows[mr] || [];
          var found1 = -1;
          for (var mc = 0; mc < mrow.length; mc++) {
            var mh = norm(mrow[mc]);
            if (/^项目名称$|^项目$/.test(mh)) mLabelCol = mc;
            var mm = mh.match(/^(\d{1,2})月$/);
            if (mm) {
              var mn = parseInt(mm[1], 10);
              if (mn >= 1 && mn <= 12) { monthCols[mn] = mc; if (mn === 1) found1 = mc; }
            }
          }
          if (found1 >= 0) { mHeaderRow = mr; break; }
          monthCols = {}; mLabelCol = -1;
        }
        if (mHeaderRow >= 0 && mLabelCol >= 0) {
          var mLabelRowMap = Object.create(null);
          var mPriorRow = -1;
          for (var rr2 = mHeaderRow + 1; rr2 < mRows.length; rr2++) {
            var rLbl = resolveMonthlyLabel(mWs, rr2, mLabelCol, auditName, auditGrid.rows, auditRenames, XLSX);
            if (!rLbl) continue;
            if (/上年/.test(rLbl) && mPriorRow < 0) { mPriorRow = rr2; break; }
            if (/^(合计|总计|各月比例)/.test(norm(rLbl))) continue;
            if (mLabelRowMap[rLbl] === undefined) mLabelRowMap[rLbl] = rr2;
          }
          for (var ml = 0; ml < activeLabels.length; ml++) {
            var mlbl = activeLabels[ml];
            var mb = mapped.byLabel[mlbl];
            var targetMR = mLabelRowMap[mlbl];
            if (mb.curTotal !== 0) {
              if (targetMR === undefined) {
                warnings.push(monthlyName + ' 未找到项目行「' + mlbl + '」，该项月明细未写入');
              } else {
                for (var mo = 1; mo <= 12; mo++) {
                  if (!mb.curMonths[mo] || monthCols[mo] === undefined) continue;
                  monthlyCurSum += mb.curMonths[mo];
                  var mw = planCellWrite(mWs, targetMR, monthCols[mo], centsToYuan(mb.curMonths[mo]), false, XLSX, monthlyName, warnings, preview, opts);
                  if (mw) mWrites.push({ row: targetMR, cell: mw });
                }
              }
            }
          }
          if (priorAgg && priorAgg.totalCents !== 0 && mPriorRow >= 0) {
            for (var pmo = 1; pmo <= 12; pmo++) {
              if (!priorAgg.months[pmo] || monthCols[pmo] === undefined) continue;
              monthlyPriorSum += priorAgg.months[pmo];
              var pmw = planCellWrite(mWs, mPriorRow, monthCols[pmo], centsToYuan(priorAgg.months[pmo]), false, XLSX, monthlyName, warnings, preview, opts);
              if (pmw) mWrites.push({ row: mPriorRow, cell: pmw });
            }
          }
        } else {
          warnings.push('未能识别 ' + monthlyName + ' 的月份表头');
        }
      } else if (subj.monthlyLayout === 'col-projects') {
        // HF 财务费用月明细表：行=1月..12月 + 上期数，列=各费用项目
        var hfHeaderRow = -1, hfMonthCol = 0, hfProjectCols = Object.create(null);
        for (var hr = 0; hr < Math.min(mRows.length, 10); hr++) {
          var hrow = mRows[hr] || [];
          var hasInterest = false;
          for (var hc = 0; hc < hrow.length; hc++) {
            var hh = trim(hrow[hc]);
            if (!hh) continue;
            if (norm(hh) === '月份') hfMonthCol = hc;
            if (/利息支出|利息收入|汇兑损失|汇兑收益|银行手续费|其他/.test(hh)) {
              hfProjectCols[hh] = hc;
              hasInterest = true;
            }
          }
          if (hasInterest) { hfHeaderRow = hr; break; }
          hfProjectCols = Object.create(null);
        }
        // 审定表标签「减：利息收入」→ 月明细表列「利息收入」
        var hfLabelToCol = function (label) {
          if (hfProjectCols[label] !== undefined) return hfProjectCols[label];
          var stripped = label.replace(/^减[：:]/, '');
          if (hfProjectCols[stripped] !== undefined) return hfProjectCols[stripped];
          return -1;
        };
        if (hfHeaderRow >= 0) {
          var monthRowMap = {};
          var hfPriorRow = -1;
          for (var r3 = hfHeaderRow + 1; r3 < mRows.length; r3++) {
            var mtxt = norm((mRows[r3] || [])[hfMonthCol]);
            var mMatch = mtxt.match(/^(\d{1,2})月$/);
            if (mMatch) {
              var mNum = parseInt(mMatch[1], 10);
              if (mNum >= 1 && mNum <= 12 && monthRowMap[mNum] === undefined) monthRowMap[mNum] = r3;
            } else if (/^上期/.test(mtxt) && hfPriorRow < 0) {
              hfPriorRow = r3;
            }
          }
          for (var fl = 0; fl < activeLabels.length; fl++) {
            var flbl = activeLabels[fl];
            var fb = mapped.byLabel[flbl];
            var pCol = hfLabelToCol(flbl);
            if (pCol < 0) {
              warnings.push(monthlyName + ' 未找到列「' + flbl + '」');
              continue;
            }
            for (var fmo = 1; fmo <= 12; fmo++) {
              if (!fb.curMonths[fmo] || monthRowMap[fmo] === undefined) continue;
              monthlyCurSum += fb.curMonths[fmo];
              var fmw = planCellWrite(mWs, monthRowMap[fmo], pCol, centsToYuan(fb.curMonths[fmo]), false, XLSX, monthlyName, warnings, preview, opts);
              if (fmw) mWrites.push({ row: monthRowMap[fmo], cell: fmw });
            }
            if (fb.priorTotal !== 0 && hfPriorRow >= 0) {
              monthlyPriorSum += fb.priorTotal;
              var fpw = planCellWrite(mWs, hfPriorRow, pCol, centsToYuan(fb.priorTotal), false, XLSX, monthlyName, warnings, preview, opts);
              if (fpw) mWrites.push({ row: hfPriorRow, cell: fpw });
            }
          }
        } else {
          warnings.push('未能识别 ' + monthlyName + ' 的项目表头');
        }
      } else if (subj.monthlyLayout === 'blank-projects') {
        // HJ 明细表 / HK 月度明细表：A 列空白待填项目名，B..M = 1月..12月，下方「上年...」行按月填上期
        var bHeaderRow = -1, bLabelCol = 0, bMonthCols = {};
        for (var br = 0; br < Math.min(mRows.length, 12); br++) {
          var brow = mRows[br] || [];
          var bFound1 = -1;
          for (var bc = 0; bc < brow.length; bc++) {
            var bh = norm(brow[bc]);
            if (/^项目名称$|^项目$/.test(bh)) bLabelCol = bc;
            var bm = bh.match(/^(\d{1,2})月$/);
            if (bm) {
              var bmn = parseInt(bm[1], 10);
              if (bmn >= 1 && bmn <= 12) { bMonthCols[bmn] = bc; if (bmn === 1) bFound1 = bc; }
            }
          }
          if (bFound1 >= 0) { bHeaderRow = br; break; }
          bMonthCols = {};
        }
        if (bHeaderRow >= 0) {
          var existingLabels = Object.create(null);
          var blankRows = [];
          var bPriorRow = -1;
          var reachedTotal = false;
          for (var r4 = bHeaderRow + 1; r4 < mRows.length; r4++) {
            var txt4 = trim((mRows[r4] || [])[bLabelCol]);
            if (/^(合计|总计)$/.test(norm(txt4))) { reachedTotal = true; continue; }
            if (reachedTotal) {
              if (/上年/.test(txt4) && bPriorRow < 0) { bPriorRow = r4; break; }
              continue;
            }
            if (!txt4 || /^[…\.·\-—]+$/.test(txt4)) blankRows.push({ row: r4, prev: txt4 });
            else existingLabels[txt4] = r4;
          }
          var blankCursor = 0;
          for (var bl = 0; bl < activeLabels.length; bl++) {
            var blbl = activeLabels[bl];
            var bb = mapped.byLabel[blbl];
            if (bb.curTotal === 0) continue;
            var destR = existingLabels[blbl];
            if (destR === undefined) {
              if (blankCursor >= blankRows.length) {
                warnings.push(monthlyName + ' 空行不足，项目「' + blbl + '」未能写入月明细');
                continue;
              }
              var slot = blankRows[blankCursor++];
              destR = slot.row;
              var nameW = planCellWrite(mWs, destR, bLabelCol, blbl, true, XLSX, monthlyName, warnings, preview, { allowReplace: !!slot.prev });
              if (nameW) mWrites.push({ row: destR, cell: nameW });
            }
            for (var bmo = 1; bmo <= 12; bmo++) {
              if (!bb.curMonths[bmo] || bMonthCols[bmo] === undefined) continue;
              monthlyCurSum += bb.curMonths[bmo];
              var bmw = planCellWrite(mWs, destR, bMonthCols[bmo], centsToYuan(bb.curMonths[bmo]), false, XLSX, monthlyName, warnings, preview, opts);
              if (bmw) mWrites.push({ row: destR, cell: bmw });
            }
          }
          if (priorAgg && priorAgg.totalCents !== 0 && bPriorRow >= 0) {
            for (var bpmo = 1; bpmo <= 12; bpmo++) {
              if (!priorAgg.months[bpmo] || bMonthCols[bpmo] === undefined) continue;
              monthlyPriorSum += priorAgg.months[bpmo];
              var bpmw = planCellWrite(mWs, bPriorRow, bMonthCols[bpmo], centsToYuan(priorAgg.months[bpmo]), false, XLSX, monthlyName, warnings, preview, opts);
              if (bpmw) mWrites.push({ row: bPriorRow, cell: bpmw });
            }
          }
        } else {
          warnings.push('未能识别 ' + monthlyName + ' 的月份表头');
        }
      }

      if (mWrites.length) {
        jobs.push({ sheet: monthlyName, plan: groupPlanRows(mWrites) });
      }
    }

    // 4. 自检：序时账净额 == 审定表合计（有月明细表时同时核对月明细表合计）
    var curJournalTotal = curAgg ? curAgg.totalCents : 0;
    var priorJournalTotal = priorAgg ? priorAgg.totalCents : 0;
    var hasMonthly = !!monthlyName;
    checks.push({
      label: '本期净额核对',
      ok: curJournalTotal === auditCurSum && (!hasMonthly || curJournalTotal === monthlyCurSum),
      detail: '序时账 ' + moneyText(curJournalTotal) + ' / 审定表 ' + moneyText(auditCurSum) +
        (hasMonthly ? ' / 月明细 ' + moneyText(monthlyCurSum) : '')
    });
    if (priorAgg) {
      checks.push({
        label: '上期净额核对',
        ok: priorJournalTotal === auditPriorSum && (!hasMonthly || priorJournalTotal === monthlyPriorSum),
        detail: '上期序时账 ' + moneyText(priorJournalTotal) + ' / 审定表 ' + moneyText(auditPriorSum) +
          (hasMonthly ? ' / 月明细 ' + moneyText(monthlyPriorSum) : '')
      });
    }
    if (opts.balanceRecords && opts.balanceRecords.length) {
      var balCheck = crossCheckBalance(curAgg, opts.balanceRecords, subjectCode);
      if (balCheck.checked) {
        checks.push({ label: '余额表交叉核对', ok: balCheck.ok, detail: balCheck.message });
        if (!balCheck.ok) warnings.push(balCheck.message);
      }
    }

    // 标记待人工确认项
    for (var mi = 0; mi < mapped.mappingRows.length; mi++) {
      var mrItem = mapped.mappingRows[mi];
      if (mrItem.confidence === 'low') {
        warnings.push('待确认归属：' + subj.name + '\\' + mrItem.item +
          (mrItem.sub ? '\\' + mrItem.sub : '') + ' → 「' + mrItem.label + '」（' + mrItem.reason + '）');
      }
    }

    var showSheets = ['目录', auditName];
    if (monthlyName) showSheets.push(monthlyName);

    return {
      subjectCode: subjectCode,
      subjectName: subj.name,
      fileCode: subj.file,
      auditSheet: auditName,
      monthlySheet: monthlyName,
      jobs: jobs,
      show: opts.show || showSheets,
      hide: opts.hide || [],
      preview: preview,
      checks: checks,
      warnings: warnings,
      mapping: mapped.mappingRows,
      closingSkippedCur: curAgg ? curAgg.closingSkipped : 0,
      closingSkippedPrior: priorAgg ? priorAgg.closingSkipped : 0
    };
  }

  /* ---------------- 对方科目推导与借贷平衡核验 ---------------- */

  function uniqueList(arr) {
    var out = [], seen = Object.create(null);
    for (var i = 0; i < arr.length; i++) {
      var v = arr[i];
      if (v && !seen[v]) { seen[v] = true; out.push(v); }
    }
    return out;
  }

  /**
   * 吸收自开源序时账对方科目推导思路：
   *   1. 按「年-月-日-凭证号」分组还原整张凭证
   *   2. 校验每张凭证借贷是否平衡，收集借贷不平凭证清单
   *   3. 一借一贷 / 一借多贷 / 多借一贷精确匹配对方科目
   *   4. 多借多贷优先执行同额精确配对（如银行利息与手续费同凭证分录），剩余项列示对侧科目并标「多借多贷(待核)」
   */
  function inferCounterparts(records) {
    var groups = Object.create(null);
    var order = [];
    var byRowIndex = Object.create(null);
    var unbalancedVouchers = [];
    var exactCount = 0, multiCount = 0;

    for (var i = 0; i < records.length; i++) {
      var rec = records[i];
      if (!rec.voucher) {
        byRowIndex[rec.rowIndex] = { counterpart: '', matchType: '无凭证号' };
        continue;
      }
      var vKey = (rec.year || '') + '|' + rec.month + '|' + rec.day + '|' + rec.voucher;
      if (!groups[vKey]) {
        groups[vKey] = { key: vKey, label: (rec.month ? rec.month + '月' : '') + (rec.day ? rec.day + '日 ' : ' ') + rec.voucher, rows: [] };
        order.push(vKey);
      }
      groups[vKey].rows.push(rec);
    }

    for (var g = 0; g < order.length; g++) {
      var grp = groups[order[g]];
      var rows = grp.rows;
      var sumD = 0, sumC = 0;
      var debits = [], credits = [];
      for (var r = 0; r < rows.length; r++) {
        var row = rows[r];
        sumD += row.debit;
        sumC += row.credit;
        if (row.debit !== 0 && row.credit === 0) debits.push(row);
        else if (row.credit !== 0 && row.debit === 0) credits.push(row);
        else if (row.debit !== 0 && row.credit !== 0) { debits.push(row); credits.push(row); }
      }
      var balanced = sumD === sumC;
      if (!balanced) {
        unbalancedVouchers.push({ voucher: grp.label, debit: sumD, credit: sumC, diff: sumD - sumC });
      }
      var debitNames = uniqueList(debits.map(function (x) { return x.name || x.code; }));
      var creditNames = uniqueList(credits.map(function (x) { return x.name || x.code; }));

      // 情形 1：红字单边同方向冲抵（如结息：借 银行存款 25.60，借 财务费用\利息收入 -25.60）
      if (debits.length >= 2 && credits.length === 0 && sumD === 0) {
        for (var d0 = 0; d0 < debits.length; d0++) {
          var others0 = uniqueList(debits.filter(function (x) { return x !== debits[d0]; }).map(function (x) { return x.name || x.code; }));
          byRowIndex[debits[d0].rowIndex] = { counterpart: others0.join('；'), matchType: '同方向红蓝对冲' };
          exactCount++;
        }
        continue;
      }
      if (credits.length >= 2 && debits.length === 0 && sumC === 0) {
        for (var c0 = 0; c0 < credits.length; c0++) {
          var others1 = uniqueList(credits.filter(function (x) { return x !== credits[c0]; }).map(function (x) { return x.name || x.code; }));
          byRowIndex[credits[c0].rowIndex] = { counterpart: others1.join('；'), matchType: '同方向红蓝对冲' };
          exactCount++;
        }
        continue;
      }

      if (!balanced) {
        for (var u = 0; u < rows.length; u++) {
          var ur = rows[u];
          var opp = ur.debit !== 0 ? creditNames : debitNames;
          byRowIndex[ur.rowIndex] = { counterpart: opp.join('；'), matchType: '借贷不平' };
        }
        continue;
      }

      // 情形 2：一借一贷 / 一借多贷 / 多借一贷
      if (debits.length === 1 && credits.length === 1) {
        byRowIndex[debits[0].rowIndex] = { counterpart: creditNames.join('；'), matchType: '一借一贷' };
        byRowIndex[credits[0].rowIndex] = { counterpart: debitNames.join('；'), matchType: '一借一贷' };
        exactCount += 2;
        continue;
      }
      if (debits.length === 1 && credits.length > 1) {
        byRowIndex[debits[0].rowIndex] = { counterpart: creditNames.join('；'), matchType: '一借多贷' };
        for (var cm = 0; cm < credits.length; cm++) {
          byRowIndex[credits[cm].rowIndex] = { counterpart: debitNames.join('；'), matchType: '一借多贷' };
        }
        exactCount += 1 + credits.length;
        continue;
      }
      if (debits.length > 1 && credits.length === 1) {
        for (var dm = 0; dm < debits.length; dm++) {
          byRowIndex[debits[dm].rowIndex] = { counterpart: creditNames.join('；'), matchType: '多借一贷' };
        }
        byRowIndex[credits[0].rowIndex] = { counterpart: debitNames.join('；'), matchType: '多借一贷' };
        exactCount += debits.length + 1;
        continue;
      }

      // 情形 3：多借多贷 → 先按精确同额一对一配对，再对剩余行给对侧汇总
      var usedD = Object.create(null);
      var usedC = Object.create(null);
      for (var di = 0; di < debits.length; di++) {
        if (usedD[di]) continue;
        var dRec = debits[di];
        var matchCi = -1, matchCount = 0;
        for (var ci = 0; ci < credits.length; ci++) {
          if (usedC[ci]) continue;
          if (credits[ci].credit === dRec.debit) {
            matchCi = ci;
            matchCount++;
          }
        }
        // 同金额且唯一对应（或同一金额对应同科目）时精确配对
        if (matchCi >= 0 && (matchCount === 1 || uniqueList(credits.filter(function (x, idx) { return !usedC[idx] && x.credit === dRec.debit; }).map(function (x) { return x.name || x.code; })).length === 1)) {
          usedD[di] = true;
          usedC[matchCi] = true;
          byRowIndex[dRec.rowIndex] = { counterpart: credits[matchCi].name || credits[matchCi].code, matchType: '多借多贷(同额配对)' };
          byRowIndex[credits[matchCi].rowIndex] = { counterpart: dRec.name || dRec.code, matchType: '多借多贷(同额配对)' };
          exactCount += 2;
        }
      }
      var remD = debits.filter(function (_, idx) { return !usedD[idx]; });
      var remC = credits.filter(function (_, idx) { return !usedC[idx]; });
      var remDNames = uniqueList(remD.map(function (x) { return x.name || x.code; }));
      var remCNames = uniqueList(remC.map(function (x) { return x.name || x.code; }));
      var remType = (remD.length === 1 && remC.length >= 1) ? '多借多贷(余项一借多贷)'
        : ((remC.length === 1 && remD.length >= 1) ? '多借多贷(余项多借一贷)' : '多借多贷(待核)');
      for (var rd = 0; rd < remD.length; rd++) {
        byRowIndex[remD[rd].rowIndex] = { counterpart: (remCNames.length ? remCNames : creditNames).join('；'), matchType: remType };
        multiCount++;
      }
      for (var rc = 0; rc < remC.length; rc++) {
        byRowIndex[remC[rc].rowIndex] = { counterpart: (remDNames.length ? remDNames : debitNames).join('；'), matchType: remType };
        multiCount++;
      }
    }

    return {
      byRowIndex: byRowIndex,
      unbalancedVouchers: unbalancedVouchers,
      voucherCount: order.length,
      exactCount: exactCount,
      multiCount: multiCount
    };
  }

  /* ---------------- 往来账龄 FIFO 试算 ---------------- */

  function cleanAuxParty(raw) {
    var s = trim(raw);
    if (!s) return '';
    if (s.indexOf('【') >= 0 && s.indexOf('】') >= 0) {
      var re = /【([^】]+)】/g, m, firstVal = '';
      while ((m = re.exec(s))) {
        var body = m[1];
        var sep = body.indexOf('：') >= 0 ? '：' : (body.indexOf(':') >= 0 ? ':' : '');
        if (!sep) continue;
        var label = trim(body.slice(0, body.indexOf(sep)));
        var val = trim(body.slice(body.indexOf(sep) + 1));
        if (!val) continue;
        if (/客商|客户|供应商|往来/.test(label)) return val;
        if (!firstVal) firstVal = val;
      }
      if (firstVal) return firstVal;
    }
    return s.replace(/^客户档案\s*[－\-—–]\s*/, '').replace(/^客商\s*[－\-—–]\s*/, '').trim();
  }

  function accountMatchesPrefix(parent, code) {
    if (!parent) return true;
    var p = cleanCode(parent), c = cleanCode(code);
    if (p === c) return true;
    if (c.indexOf(p) !== 0) return false;
    var rest = c.slice(p.length);
    return /^[.\-_/]|^(?:\d{2})+$/.test(rest);
  }

  function toUtcMs(y, m, d) {
    return Date.UTC(y, (m || 1) - 1, d || 1);
  }

  function parseCutoffMs(cutoffStr) {
    var m = trim(cutoffStr).match(/^(\d{4})[\/\-.](\d{1,2})[\/\-.](\d{1,2})$/);
    if (!m) return null;
    return toUtcMs(parseInt(m[1], 10), parseInt(m[2], 10), parseInt(m[3], 10));
  }

  /**
   * 先进先出（FIFO）往来账龄试算：
   *   parties: [{ party, open, debit, credit, close }]（整数分，close 按科目正常方向）
   *   journalRecords: ExpenseCore.readJournal 输出的记录（支持合并多年序时账）
   *   opts: { subjectCode, sign (+1 资产 / -1 负债), cutoffDate ('2026-12-31'), fallbackYear }
   */
  function computeAgingFIFO(parties, journalRecords, opts) {
    opts = opts || {};
    var cutoffMs = parseCutoffMs(opts.cutoffDate || '2026-12-31');
    if (cutoffMs === null) return { error: '截止日期格式不正确，请使用 YYYY-MM-DD（如 2026-12-31）。' };
    var sign = opts.sign === -1 ? -1 : 1;
    var subj = opts.subjectCode || '';
    var fallbackYear = opts.fallbackYear || new Date(cutoffMs).getUTCFullYear();

    // 按客商收集增加方向的发生额明细（资产类看借方，负债类看贷方）
    var txByParty = Object.create(null);
    var earliestMs = null;
    for (var i = 0; i < journalRecords.length; i++) {
      var rec = journalRecords[i];
      if (subj && !accountMatchesPrefix(subj, rec.code)) continue;
      if (rec.isClosing) continue;
      var party = cleanAuxParty(rec.partyRaw || rec.aux || rec.party || '');
      if (!party) continue;
      var y = rec.year || fallbackYear;
      var m = rec.month || 1;
      var d = rec.day || 1;
      var ms = toUtcMs(y, m, d);
      if (ms > cutoffMs) continue;
      if (earliestMs === null || ms < earliestMs) earliestMs = ms;
      var inc = sign === 1 ? rec.debit : rec.credit;
      if (inc <= 0) continue;
      if (!txByParty[party]) txByParty[party] = [];
      txByParty[party].push({ ms: ms, amount: inc });
    }

    var rows = [];
    var totals = { close: 0, b0_1: 0, b1_2: 0, b2_3: 0, b3_plus: 0, uncovered: 0, negative: 0 };
    var DAY_MS = 86400000;

    for (var p = 0; p < parties.length; p++) {
      var item = parties[p];
      var name = item.party;
      var close = item.close || 0;
      if (close === 0) continue;
      var row = {
        party: name,
        close: close,
        b0_1: 0,
        b1_2: 0,
        b2_3: 0,
        b3_plus: 0,
        uncovered: 0,
        note: ''
      };
      if (close < 0) {
        row.note = '反向余额（建议核对是否需重分类）';
        totals.negative += close;
        totals.close += close;
        rows.push(row);
        continue;
      }
      var list = (txByParty[name] || []).slice().sort(function (a, b) { return b.ms - a.ms; });
      var rem = close;
      for (var t = 0; t < list.length && rem > 0; t++) {
        var take = Math.min(rem, list[t].amount);
        var days = Math.floor((cutoffMs - list[t].ms) / DAY_MS);
        if (days <= 365) row.b0_1 += take;
        else if (days <= 730) row.b1_2 += take;
        else if (days <= 1095) row.b2_3 += take;
        else row.b3_plus += take;
        rem -= take;
      }
      if (rem > 0) {
        row.uncovered = rem;
        row.note = '有 ' + moneyText(rem) + ' 早于已上传序时账起期，请结合上期账龄确认';
      }
      totals.close += row.close;
      totals.b0_1 += row.b0_1;
      totals.b1_2 += row.b1_2;
      totals.b2_3 += row.b2_3;
      totals.b3_plus += row.b3_plus;
      totals.uncovered += row.uncovered;
      rows.push(row);
    }

    return {
      cutoffDate: opts.cutoffDate || '2026-12-31',
      subjectCode: subj,
      rows: rows,
      totals: totals,
      earliestDate: earliestMs ? new Date(earliestMs).toISOString().slice(0, 10) : ''
    };
  }

  function buildAgingWorkbook(aging, XLSX) {
    var aoa = [
      ['往来账龄试算表（先进先出 FIFO）'],
      ['科目：' + (aging.subjectCode || '全部'), '截止日：' + aging.cutoffDate, '序时账最早日期：' + (aging.earliestDate || '无')],
      ['往来单位', '期末余额', '1年以内', '1-2年', '2-3年', '3年以上', '早于序时账起期（待核）', '说明']
    ];
    for (var i = 0; i < aging.rows.length; i++) {
      var r = aging.rows[i];
      aoa.push([
        r.party,
        centsToYuan(r.close),
        r.b0_1 ? centsToYuan(r.b0_1) : null,
        r.b1_2 ? centsToYuan(r.b1_2) : null,
        r.b2_3 ? centsToYuan(r.b2_3) : null,
        r.b3_plus ? centsToYuan(r.b3_plus) : null,
        r.uncovered ? centsToYuan(r.uncovered) : null,
        r.note
      ]);
    }
    var t = aging.totals;
    aoa.push([
      '合计',
      centsToYuan(t.close),
      centsToYuan(t.b0_1),
      centsToYuan(t.b1_2),
      centsToYuan(t.b2_3),
      centsToYuan(t.b3_plus),
      centsToYuan(t.uncovered),
      t.negative ? ('含反向余额合计 ' + moneyText(t.negative)) : ''
    ]);
    var wb = XLSX.utils.book_new();
    var ws = XLSX.utils.aoa_to_sheet(aoa);
    ws['!cols'] = [{ wch: 32 }, { wch: 15 }, { wch: 14 }, { wch: 14 }, { wch: 14 }, { wch: 14 }, { wch: 20 }, { wch: 30 }];
    XLSX.utils.book_append_sheet(wb, ws, '账龄试算表');
    return wb;
  }

  /* ---------------- 序时账优化转换（附件 1 → 附件 2） ---------------- */

  /** 检查序时账工作簿，提取优化转换所需的布局与统计（含借贷平衡校验） */
  function inspectJournalForOptimize(wb, XLSX) {
    var picked = pickJournalSheet(wb, XLSX);
    if (!picked) return { ok: false, error: '未识别到序时账表头（需包含科目编码、摘要和借贷金额列）' };
    var layout = picked.layout;
    var parsed = picked.parsed;
    var rows = picked.grid.rows;
    var maxCol = 0;
    var headerRowArr = rows[layout.headerRow] || [];
    var subRowArr = layout.subRow >= 0 ? (rows[layout.subRow] || []) : [];
    maxCol = Math.max(headerRowArr.length, subRowArr.length);
    for (var i = 0; i < parsed.records.length && i < 20; i++) {
      var dr = rows[parsed.records[i].rowIndex] || [];
      if (dr.length > maxCol) maxCol = dr.length;
    }
    var totalDebit = 0, totalCredit = 0, closingCount = 0;
    var subjects = Object.create(null);
    for (var r = 0; r < parsed.records.length; r++) {
      var rec = parsed.records[r];
      totalDebit += rec.debit;
      totalCredit += rec.credit;
      if (rec.isClosing) closingCount++;
      if (rec.name) subjects[rec.name] = true;
    }
    var cp = inferCounterparts(parsed.records);
    return {
      ok: true,
      sheetName: picked.name,
      layout: layout,
      records: parsed.records,
      lastDataRow: parsed.lastDataRow,
      footerRows: parsed.footerRows,
      colCount: maxCol,
      totalDebit: totalDebit,
      totalCredit: totalCredit,
      closingCount: closingCount,
      subjectCount: Object.keys(subjects).length,
      voucherCount: cp.voucherCount,
      unbalancedCount: cp.unbalancedVouchers.length,
      unbalancedVouchers: cp.unbalancedVouchers,
      counterparts: cp,
      meta: layout.meta
    };
  }

  /**
   * 生成扁平化后的单行表头数组：
   *   - headerStyle === 'clear'（默认）：借方原币 / 借方本币 / 贷方原币 / 贷方本币（清晰且兼容所有工具）
   *   - headerStyle === 'legacy'（完全沿用附件 2）：原币 / 本币 / 原币 / 本币
   */
  function buildOptimizedHeaders(rows, layout, opts) {
    opts = opts || {};
    var legacy = opts.headerStyle === 'legacy';
    var hRow = rows[layout.headerRow] || [];
    var sRow = layout.subRow >= 0 ? (rows[layout.subRow] || []) : [];
    var len = Math.max(hRow.length, sRow.length);
    var out = [];
    var c = layout.cols;

    for (var j = 0; j < len; j++) {
      var top = trim(hRow[j]);
      var sub = trim(sRow[j]);
      var name = '';
      if (j === c.month) name = '月';
      else if (j === c.day) name = '日';
      else if (j === c.debitOrig && c.debitOrig !== c.debit) name = legacy ? '原币' : '借方原币';
      else if (j === c.debit) name = legacy ? (c.debitOrig === c.debit ? '原币' : '本币') : '借方本币';
      else if (j === c.creditOrig && c.creditOrig !== c.credit) name = legacy ? '原币' : '贷方原币';
      else if (j === c.credit) name = legacy ? (c.creditOrig === c.credit ? '原币' : '本币') : '贷方本币';
      else name = sub || top || ('列' + (j + 1));
      out.push(name);
    }
    return out;
  }

  /** 按「科目名称 × 月」生成透视汇总表行（用于预览及纯浏览器降级导出） */
  function buildPivotSummaryRows(records, opts) {
    opts = opts || {};
    var excludeClosing = !!opts.excludeClosing;
    var prefixes = opts.filterPrefixes && opts.filterPrefixes.length ? opts.filterPrefixes : null;
    var legacy = opts.headerStyle === 'legacy';
    var debitTitle = legacy ? '求和项:原币' : '求和项:借方本币';
    var creditTitle = legacy ? '求和项:原币2' : '求和项:贷方本币';

    var map = Object.create(null);
    var grandDebit = 0, grandCredit = 0;

    for (var i = 0; i < records.length; i++) {
      var rec = records[i];
      if (excludeClosing && rec.isClosing) continue;
      if (prefixes) {
        var hit = false;
        for (var p = 0; p < prefixes.length; p++) {
          if (rec.code.indexOf(prefixes[p]) === 0) { hit = true; break; }
        }
        if (!hit) continue;
      }
      var sName = rec.name || rec.code;
      var mKey = rec.month ? (rec.month < 10 ? '0' + rec.month : String(rec.month)) : '';
      if (!map[sName]) map[sName] = { debit: 0, credit: 0, months: Object.create(null) };
      var entry = map[sName];
      entry.debit += rec.debit;
      entry.credit += rec.credit;
      if (!entry.months[mKey]) entry.months[mKey] = { debit: 0, credit: 0 };
      entry.months[mKey].debit += rec.debit;
      entry.months[mKey].credit += rec.credit;
      grandDebit += rec.debit;
      grandCredit += rec.credit;
    }

    var aoa = [
      [],
      [],
      ['科目名称', '月', debitTitle, creditTitle]
    ];
    var subjNames = Object.keys(map).sort();
    for (var si = 0; si < subjNames.length; si++) {
      var sn = subjNames[si];
      var sObj = map[sn];
      aoa.push([sn, null, sObj.debit ? centsToYuan(sObj.debit) : null, sObj.credit ? centsToYuan(sObj.credit) : null]);
      var mKeys = Object.keys(sObj.months).sort();
      for (var mi = 0; mi < mKeys.length; mi++) {
        var mk = mKeys[mi];
        var mObj = sObj.months[mk];
        aoa.push([null, mk, mObj.debit ? centsToYuan(mObj.debit) : null, mObj.credit ? centsToYuan(mObj.credit) : null]);
      }
    }
    aoa.push(['总计', null, centsToYuan(grandDebit), centsToYuan(grandCredit)]);
    return {
      rows: aoa,
      subjectCount: subjNames.length,
      grandDebit: grandDebit,
      grandCredit: grandCredit
    };
  }

  /** 生成 excel-local.ps1 `/excel/optimize-journal` 作业参数 */
  function buildOptimizeExcelJob(wb, XLSX, opts) {
    opts = opts || {};
    var info = inspectJournalForOptimize(wb, XLSX);
    if (!info.ok) return { error: info.error };
    var rows = sheetToRows(wb, info.sheetName, XLSX).rows;
    var headers = buildOptimizedHeaders(rows, info.layout, opts);
    var legacy = opts.headerStyle === 'legacy';
    var c = info.layout.cols;

    // 透视表引用的字段名（Excel 对重名字段自动加 2 后缀：原币 → 原币2）
    var debitPivotField = legacy ? '原币' : '借方本币';
    var creditPivotField = legacy ? '原币2' : '贷方本币';
    var includeSubjects = null;
    if (opts.filterPrefixes && opts.filterPrefixes.length) {
      var set = Object.create(null);
      for (var i = 0; i < info.records.length; i++) {
        var rec = info.records[i];
        for (var p = 0; p < opts.filterPrefixes.length; p++) {
          if (rec.code.indexOf(opts.filterPrefixes[p]) === 0) {
            if (rec.name) set[rec.name] = true;
            break;
          }
        }
      }
      includeSubjects = Object.keys(set).sort();
    }

    var deleteRowIndices = [];
    if (opts.excludeClosing) {
      for (var ri = 0; ri < info.records.length; ri++) {
        if (info.records[ri].isClosing) deleteRowIndices.push(info.records[ri].rowIndex + 1);
      }
    }

    // 可选追加「对方科目」「匹配类型」两列（同时支持无「月」列时用日期派生「月」列）
    var extraColumns = [];
    var pivotRowMonthField = c.month >= 0 ? headers[c.month] : '';
    var keptRecords = info.records.filter(function (rec) { return !(opts.excludeClosing && rec.isClosing); });
    if (!pivotRowMonthField) {
      pivotRowMonthField = '月';
      extraColumns.push({
        header: '月',
        values: keptRecords.map(function (rec) { return rec.month ? (rec.month < 10 ? '0' + rec.month : String(rec.month)) : ''; })
      });
    }
    if (opts.includeCounterpart) {
      var cpMap = info.counterparts.byRowIndex;
      extraColumns.push({
        header: '对方科目',
        values: keptRecords.map(function (rec) { return cpMap[rec.rowIndex] ? cpMap[rec.rowIndex].counterpart : ''; })
      });
      extraColumns.push({
        header: '匹配类型',
        values: keptRecords.map(function (rec) { return cpMap[rec.rowIndex] ? cpMap[rec.rowIndex].matchType : ''; })
      });
    }

    var totalCols = headers.length + extraColumns.length;
    var pivotColCount = extraColumns.length ? totalCols : Math.max(c.credit + 1, c.name + 1, c.month + 1, 13);

    return {
      sheetName: info.sheetName,
      headerRow: info.layout.headerRow + 1,
      subRow: info.layout.subRow >= 0 ? info.layout.subRow + 1 : 0,
      dataStartRow: info.layout.dataStart + 1,
      lastDataRow: info.lastDataRow + 1,
      colCount: headers.length,
      headers: headers,
      extraColumns: extraColumns,
      pivotColCount: pivotColCount,
      pivotRowFields: [
        c.name >= 0 ? headers[c.name] : '科目名称',
        pivotRowMonthField
      ],
      pivotDataFields: [debitPivotField, creditPivotField],
      includeSubjects: includeSubjects,
      deleteRows: deleteRowIndices,
      summary: {
        recordCount: info.records.length,
        closingCount: info.closingCount,
        subjectCount: info.subjectCount,
        voucherCount: info.voucherCount,
        unbalancedCount: info.unbalancedCount,
        totalDebit: info.totalDebit,
        totalCredit: info.totalCredit
      }
    };
  }

  /** 纯浏览器降级导出：生成含 Sheet1（透视样式汇总）+ 新的工作表（单行表头清洗版）的 Workbook */
  function buildOptimizedWorkbookFallback(wb, XLSX, opts) {
    opts = opts || {};
    var info = inspectJournalForOptimize(wb, XLSX);
    if (!info.ok) return { error: info.error };
    var grid = sheetToRows(wb, info.sheetName, XLSX);
    var rows = grid.rows;
    var headers = buildOptimizedHeaders(rows, info.layout, opts);
    var outHeaders = headers.slice();
    var addMonthCol = info.layout.cols.month < 0;
    if (addMonthCol) outHeaders.push('月');
    if (opts.includeCounterpart) {
      outHeaders.push('对方科目');
      outHeaders.push('匹配类型');
    }

    var cpMap = info.counterparts.byRowIndex;
    var cleanAoa = [outHeaders];
    var keptRecords = [];
    for (var i = 0; i < info.records.length; i++) {
      var rec = info.records[i];
      if (opts.excludeClosing && rec.isClosing) continue;
      keptRecords.push(rec);
      var srcRow = rows[rec.rowIndex] || [];
      var outRow = [];
      for (var c = 0; c < headers.length; c++) {
        outRow.push(srcRow[c] !== undefined ? srcRow[c] : null);
      }
      if (addMonthCol) outRow.push(rec.month ? (rec.month < 10 ? '0' + rec.month : String(rec.month)) : '');
      if (opts.includeCounterpart) {
        var cp = cpMap[rec.rowIndex] || { counterpart: '', matchType: '' };
        outRow.push(cp.counterpart);
        outRow.push(cp.matchType);
      }
      cleanAoa.push(outRow);
    }
    if (!opts.excludeClosing && info.footerRows.length) {
      for (var fi = 0; fi < info.footerRows.length; fi++) {
        var fRow = rows[info.footerRows[fi]] || [];
        var fOut = [];
        for (var fc = 0; fc < headers.length; fc++) fOut.push(fRow[fc] !== undefined ? fRow[fc] : null);
        cleanAoa.push(fOut);
      }
    }

    var pivotData = buildPivotSummaryRows(keptRecords, opts);
    var outWb = XLSX.utils.book_new();
    var wsPivot = XLSX.utils.aoa_to_sheet(pivotData.rows);
    var prange = XLSX.utils.decode_range(wsPivot['!ref'] || 'A1:D4');
    for (var pr = 3; pr <= prange.e.r; pr++) {
      for (var pc = 2; pc <= 3; pc++) {
        var paddr = XLSX.utils.encode_cell({ r: pr, c: pc });
        if (wsPivot[paddr] && typeof wsPivot[paddr].v === 'number') {
          wsPivot[paddr].z = '#,##0.00';
        }
      }
    }
    wsPivot['!cols'] = [{ wch: 36 }, { wch: 8 }, { wch: 16 }, { wch: 16 }];
    XLSX.utils.book_append_sheet(outWb, wsPivot, 'Sheet1');

    var wsClean = XLSX.utils.aoa_to_sheet(cleanAoa);
    var crange = XLSX.utils.decode_range(wsClean['!ref'] || 'A1:M2');
    var moneyCols = [info.layout.cols.debitOrig, info.layout.cols.debit, info.layout.cols.creditOrig, info.layout.cols.credit]
      .filter(function (x) { return x >= 0; });
    for (var cr = 1; cr <= crange.e.r; cr++) {
      for (var mi = 0; mi < moneyCols.length; mi++) {
        var caddr = XLSX.utils.encode_cell({ r: cr, c: moneyCols[mi] });
        if (wsClean[caddr] && typeof wsClean[caddr].v === 'number') {
          wsClean[caddr].z = '#,##0.00';
        }
      }
    }
    wsClean['!autofilter'] = { ref: 'A1:' + colLetter(outHeaders.length - 1) + (keptRecords.length + 1) };
    XLSX.utils.book_append_sheet(outWb, wsClean, info.sheetName || '新的工作表');

    return {
      wb: outWb,
      summary: {
        recordCount: keptRecords.length,
        subjectCount: pivotData.subjectCount,
        grandDebit: pivotData.grandDebit,
        grandCredit: pivotData.grandCredit,
        unbalancedCount: info.unbalancedCount
      }
    };
  }

  return {
    SUBJECTS: SUBJECTS,
    SUBJECT_ORDER: SUBJECT_ORDER,
    str: str,
    trim: trim,
    norm: norm,
    toCents: toCents,
    centsToYuan: centsToYuan,
    moneyText: moneyText,
    colLetter: colLetter,
    extractItem: extractItem,
    detectJournalLayout: detectJournalLayout,
    readJournal: readJournal,
    pickJournalSheet: pickJournalSheet,
    aggregateByItem: aggregateByItem,
    mappingKey: mappingKey,
    labelFor: labelFor,
    mapAggregatedItems: mapAggregatedItems,
    crossCheckBalance: crossCheckBalance,
    identifyExpenseTemplate: identifyExpenseTemplate,
    buildExpenseWritePlan: buildExpenseWritePlan,
    inferCounterparts: inferCounterparts,
    computeAgingFIFO: computeAgingFIFO,
    buildAgingWorkbook: buildAgingWorkbook,
    inspectJournalForOptimize: inspectJournalForOptimize,
    buildOptimizedHeaders: buildOptimizedHeaders,
    buildPivotSummaryRows: buildPivotSummaryRows,
    buildOptimizeExcelJob: buildOptimizeExcelJob,
    buildOptimizedWorkbookFallback: buildOptimizedWorkbookFallback
  };
});
