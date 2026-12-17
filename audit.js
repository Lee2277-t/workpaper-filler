(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./core.js'));
  else root.WpAudit = factory(root.WpCore);
})(typeof self !== 'undefined' ? self : this, function (Core) {
  'use strict';

  function value(sheet, address) {
    var cell = sheet && sheet[address];
    return cell && cell.t !== 'e' && cell.v !== undefined ? cell.v : '';
  }

  function digits(value) {
    return String(value || '').trim().replace(/^0+(?=\d)/, '');
  }

  function identity(value) {
    return String(value || '').replace(/\s/g, '').replace(/（/g, '(').replace(/）/g, ')');
  }

  function checkedDate(raw) {
    var bits = String(raw || '').trim().match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
    if (!bits) return '';
    var year = Number(bits[1]), month = Number(bits[2]), day = Number(bits[3]);
    var date = new Date(Date.UTC(year, month - 1, day));
    if (date.getUTCFullYear() !== year || date.getUTCMonth() + 1 !== month || date.getUTCDate() !== day) return '';
    return bits[1] + '/' + month + '/' + day;
  }

  function uniqueCustomerCode(text, known) {
    var tokens = (text.toUpperCase().match(/[A-Z0-9]+/g) || []);
    var hits = Object.create(null);
    tokens.forEach(function (token) { if (known[token]) hits[token] = true; });
    var matches = Object.keys(hits);
    return matches.length === 1 ? matches[0] : '';
  }

  function resolveCounterpart(group, detail, row, known) {
    var net = row.debit - row.credit;
    var opposite = group.filter(function (other) {
      return !/^1122/.test(other.code) && net * (other.debit - other.credit) < 0;
    });
    var candidates;
    if (group.length === 2 && detail.length === 1 && opposite.length === 1) {
      candidates = opposite;
    } else if (row.customer && detail.filter(function (entry) { return entry.customer === row.customer; }).length === 1) {
      candidates = opposite.filter(function (other) {
        return (other.customer || uniqueCustomerCode(other.summary, known)) === row.customer;
      });
    } else candidates = [];
    if (!candidates.length || candidates.reduce(function (sum, x) { return sum + x.debit - x.credit; }, 0) !== -net) {
      return { accounts: '待核对', lines: [] };
    }
    var accounts = Object.create(null);
    candidates.sort(function (a, b) { return Number(a.line) - Number(b.line); }).forEach(function (other) {
      if (other.code) accounts[other.code] = other.subject;
    });
    var codes = Object.keys(accounts);
    if (!codes.length || candidates.some(function (entry) { return !entry.code; })) return { accounts: '待核对', lines: [] };
    var labels = codes.filter(function (code) { return !/^2221/.test(code); })
      .concat(codes.filter(function (code) { return /^2221/.test(code); }))
      .map(function (code) {
        var parts = Core.str(accounts[code]).split(/\s*[-－—]\s*/).filter(Boolean);
        var tax = /^2221/.test(code) && parts.find(function (part) { return /^(销项税额|进项税额)$/.test(part); });
        return tax || parts[0] || code;
      });
    return {
      accounts: codes.map(function (code) { return code + (accounts[code] ? ' ' + accounts[code] : ''); }).join('\n'),
      label: Array.from(new Set(labels)).join('、'),
      lines: candidates.map(function (other) { return other.line; })
    };
  }

  function matchVouchers(rows, company, period, list) {
    var ids = [], seen = Object.create(null);
    String(list || '').split(/[\s,，、;；]+/).filter(Boolean).forEach(function (id) {
      if (!/^\d+$/.test(id)) throw new Error('凭证清单请粘贴凭证编号，编号可按行或用逗号分隔。');
      var key = digits(id);
      if (!seen[key]) { ids.push(key); seen[key] = true; }
    });
    if (!ids.length && !rows) return { rows: [], matched: 0, missing: 0, other: 0 };
    if (!rows || !identity(company) || !checkedDate(period)) throw new Error('匹配需要序时账以及目录中的公司和报告截止日。');
    var headers = ['公司代码描述', '会计年度', '凭证编号', '凭证行号', '过账日期', '科目', '科目描述',
      '借方', '贷方', '客户描述', '行文本'];
    var headerRow = rows.slice(0, 12).findIndex(function (row) {
      return row && headers.every(function (h) { return row.indexOf(h) >= 0; });
    });
    if (headerRow < 0) throw new Error('未识别序时账。需要带公司、凭证编号和行号、过账日期、科目、客户及借贷金额的明细表。');
    var columns = headers.map(function (h) { return rows[headerRow].indexOf(h); });
    var customerColumn = rows[headerRow].indexOf('客户');
    if (customerColumn < 0) customerColumn = rows[headerRow].indexOf('客户编号');
    var reversalColumn = rows[headerRow].indexOf('反记账标识');
    var end = new Date(checkedDate(period)).getTime(), year = String(period).slice(0, 4);
    var groups = Object.create(null), companySeen = false;
    var debit = 0, credit = 0;
    rows.slice(headerRow + 1).forEach(function (row) {
      if (!row || identity(row[columns[0]]) !== identity(company) || String(row[columns[1]]) !== year) return;
      companySeen = true;
      var id = digits(row[columns[2]]);
      var date = checkedDate(row[columns[4]]);
      if (!date || new Date(date).getTime() > end) return;
      var code = digits(row[columns[5]]), receivable = /^1122/.test(code);
      if (ids.length && !seen[id] && !receivable) return;
      var dr = Core.toCents(row[columns[7]]), cr = Core.toCents(row[columns[8]]);
      if ((dr === null && Core.str(row[columns[7]]).trim()) || (cr === null && Core.str(row[columns[8]]).trim())) {
        throw new Error('凭证 ' + row[columns[2]] + ' 有无法读取的借贷金额。');
      }
      if (receivable) { debit += dr || 0; credit += cr || 0; }
      if (ids.length && !seen[id]) return;
      if (!groups[id]) groups[id] = [];
      groups[id].push({ id: String(row[columns[2]]), line: String(row[columns[3]] || ''), date: date,
        code: code, subject: Core.str(row[columns[6]]), debit: dr || 0, credit: cr || 0,
        party: Core.str(row[columns[9]]), summary: Core.str(row[columns[10]]),
        customer: Core.str(row[customerColumn]).trim().toUpperCase(),
        reversal: /^X$/i.test(Core.str(row[reversalColumn]).trim()) || dr < 0 || cr < 0 });
    });
    if (!companySeen) throw new Error('序时账没有与目录公司及会计年度一致的记录。');
    var results = { rows: [], matched: 0, missing: 0, other: 0, debit: debit, credit: credit };
    (ids.length ? ids : Object.keys(groups)).forEach(function (id) {
      var group = groups[id];
      if (!group) { results.missing++; return; }
      var detail = group.filter(function (r) { return /^1122/.test(r.code); });
      if (!detail.length) { if (ids.length) results.other++; return; }
      var lineIds = Object.create(null);
      group.forEach(function (r) {
        if (!r.line || lineIds[r.line] || r.date !== group[0].date) throw new Error('凭证 ' + r.id + ' 的行号重复或记账日不一致，请核对。');
        lineIds[r.line] = true;
      });
      results.matched++;
      var known = Object.create(null);
      detail.forEach(function (r) { if (/^[A-Z0-9]+$/.test(r.customer)) known[r.customer] = true; });
      detail.sort(function (a, b) { return Number(a.line) - Number(b.line); }).forEach(function (r) {
        var match = resolveCounterpart(group,detail,r,known);
        r.counterpart = match.accounts;
        r.counterpartLabel = match.label || match.accounts;
        r.counterpartLines = match.lines;
        results.rows.push(r);
      });
    });
    return results;
  }

  function chooseSamples(matches, details) {
    var totals = [matches.debit, matches.credit];
    if (Core.toCents(value(details,'D19')) !== totals[0] || Core.toCents(value(details,'E19')) !== totals[1]) {
      throw new Error('序时账借贷发生额与细节测试表本期发生额不一致，无法核定抽凭覆盖率。');
    }
    if (totals.some(function (amount) { return amount < 0; }) || !totals.some(function (amount) { return amount > 0; })) {
      throw new Error('未找到可用于计算覆盖率的正向本期发生额。');
    }
    var grouped = Object.create(null);
    matches.rows.forEach(function (r) {
      if (!grouped[r.id]) grouped[r.id] = { rows: [], debit: 0, credit: 0 };
      var group = grouped[r.id];
      group.debit += r.debit;
      group.credit += r.credit;
      group.rows.push(r);
    });
    var order = Object.keys(grouped).sort(function (a, b) {
      var first = grouped[a], second = grouped[b];
      return (second.debit + second.credit) - (first.debit + first.credit);
    });
    var sums = [0, 0], selected = [], count = 0;
    var covered = function () {
      return totals.every(function (amount, i) { return !amount || sums[i] * 2 >= amount; });
    };
    order.some(function (id) {
      var group = grouped[id];
      sums[0] += group.debit;
      sums[1] += group.credit;
      selected = selected.concat(group.rows);
      count++;
      return covered();
    });
    if (!covered()) throw new Error('指定凭证未达到 50% 覆盖率。可补充编号，或清空编号使用全量序时账选样。');
    return { count: count, rows: selected, sums: sums, coverage: totals.map(function (amount,i) {
      return amount ? (100 * sums[i] / amount).toFixed(2) + '%' : '';
    }) };
  }

  function findLabel(sheet, pattern, column) {
    return sheet && Object.keys(sheet).filter(function (a) {
      return new RegExp('^' + column + '\\d+$').test(a) && pattern.test(Core.str(value(sheet,a)).trim());
    }).map(function (a) { return Number(a.slice(column.length)); })[0];
  }

  function putFormula(sheets, jobs, sheet, column, colIndex, row, formula, placeholder, originalRow) {
    if (!row || !sheets[sheet]) return;
    var addr = column + (originalRow || row), old = sheets[sheet][addr];
    var prior = value(sheets[sheet],addr);
    if ((old && old.f) || (prior !== '' && (!placeholder || !placeholder.test(Core.str(prior))))) return;
    var job = jobs.find(function (item) { return item.sheet === sheet; });
    if (!job) { job = { sheet:sheet, plan:[] }; jobs.push(job); }
    var cell = { col:colIndex, formula:formula };
    if (prior !== '') cell.previous = String(prior);
    job.plan.push({ row:row-1, cells:[cell] });
  }

  function auditSummary(sheets, jobs, sapAging) {
    var name = '应收账款审定表', detail = '应收账款明细表';
    var sheet = sheets[name], lines = sheets[detail];
    var total = findLabel(lines,/^账面余额总计$/,'C');
    var criterion = Core.str(sheet && sheet.C7 && sheet.C7.f).match(/!\$F(\d+),/);
    if (!total || !criterion || value(sheet,'B6') !== '一、账面余额合计' ||
        value(sheet,'B23') !== '净值与明细表核对' || value(sheet,'B26') !== '期初核对：') return false;
    if (!Object.keys(lines).some(function (addr) {
      var row = Number(addr.slice(1));
      return /^C\d+$/.test(addr) && row >= 6 && row < total && value(lines,addr) > 0 && value(lines,'D'+row);
    })) return false;
    var source = "'" + detail + "'!";
    var range = function (col) { return source + col + '6:' + col + (total-1); };
    var key = Number(criterion[1]);
    var keys = source + '$F$' + key + ':$F$' + (key+5);
    var recorded = '(' + range('C') + '>0)*(' + range('D') + '<>"")';
    var unmatched = function (col) { return 'ISNA(MATCH(' + range(col) + ',' + keys + ',0))'; };
    var current = unmatched('G'), opening = unmatched('F');
    var pending = 'SUMPRODUCT(' + recorded + '*--((' + current + '+' + opening +
      '*--((ABS(' + range('H') + ')+ABS(' + range('Q') + ')+ABS(' + range('S') + '))>0))>0))';
    var bookRow = [];
    bookRow.push({col:1,value:'尚未归类（待确认）',text:true});
    ['H','I','J','L','N','O','Q','S'].forEach(function (col,i) {
      bookRow.push({col:[2,3,4,6,8,9,11,13][i],formula:'=ROUND(SUMPRODUCT(' + recorded +
        '*--(' + (i >= 6 ? opening : current) + '),' + range(col) + '),2)'});
    });
    [[5,'ROUND(C8+D8-E8,2)'],[7,'ROUND(F8+G8,2)'],[10,'ROUND(H8+I8+J8,2)'],
      [12,'ROUND(L8-C8,2)'],[14,'C8+N8'],[15,'K8-O8'],
      [16,'IF(AND(O8=0,K8=0),0,IF(O8<=0,"不适用",P8/O8))'],
      [17,'IF(' + pending + '=0,"",' + pending + '&" 户待确认减值分类")']
    ].forEach(function (entry) { bookRow.push({col:entry[0],formula:'='+entry[1]}); });
    var job = {sheet:name, plan:[{row:7,cells:bookRow}], insertRow:8, insertCount:1, insertWidth:'S', insertBlank:true};
    jobs.push(job);

    var controls = 'AND(C24="S",F24="S",G24="S",H24="S",I24="S",J24="S",K24="S",L24="S",O24="S")';
    var money = function (ref) { return 'TEXT(' + ref + ',"#,##0.00")'; };
    var put = function (row, formula, placeholder) {
      putFormula(sheets,jobs,name,'C',2,row+1,formula,placeholder,row);
    };
    put(25,'="' + (sapAging ? '导入时已核对科目余额表、客户往来余额表及序时账。' : '已编制审定明细表。') +
      '期末账面净值 "&' + money('F23') + '&" 元，"&IF(' + controls +
      ',"审定表与明细表勾稽一致。","审定表勾稽有差异，待核对。")',
      /^编制审定明细表，复核加计是否正确，并与总账数、报表数据核对是否相符；$/);
    put(28,'="本期期初账面净值 "&' + money('C23') +
      '&" 元。"&IF(COUNT(G28)=0,"待取得上期审定报表复核。",IF(ROUND(H28,2)=0,"与已录入的上期审定数据一致。","与已录入的上期审定数据有差异，待核。"))',
      /^\(1\)未审报表上年发生额与上年审定数相符。$/);
    put(34,'="账面净值较期初变动 "&' + money('F23-C23') + '&" 元。本期借方发生 "&' + money('D6') +
      '&" 元，贷方发生 "&' + money('E6') + '&" 元。关联方期末账面余额 "&' + money(source+'K6') +
      '&" 元。变动原因待核交易支持资料。"',/^构成项目变动分析撰写要求：$/);
    put(43,'=IF(' + controls + ',"审定表与明细表勾稽一致。","勾稽有差异，待核对。")&IF(R8="","","减值分类待确认。")&"总账、报表及上期审定依据按项目资料复核。"',
      /^经审计调整后，该项目未发现重大异常。调整事项详见“调整分录汇总”$/);
    if (job.plan.some(function (item) { return item.row === 34; })) job.plainNote = 'C35';

    var examples = [
      [29,'(1)未审报表上年发生额与上年审定数不符，调整后与上年审定数相符。上年审计调整企业未调整事项详见本期审计调整事项说明XXXX号调整分录（或详见上期审计调整分录汇总表XXX号调整分录）'],
      [30,'(2)会计政策变更追溯调整说明：XXXXXXX'],
      [31,'(3)在本期审计过程中，发现前期重大会计差错，需要追溯调整期初报表，具体调整原因及相关分录详见本期审计调整事项说明（XX）'],
      [35,'a：对各明细核算反映的主要内容进行总体描述；'],
      [36,'b：对主要构成明细的变动进行说明，分析说明时请先列明该明细变化系主要由于什么性质构成，然后说明哪个项目的变化所构成，需要具体说明项目名称；'],
      [37,'c：最后如果需要可以补充说明我们取得可以支持该变化的重要资料的名称。'],
      [38,'注意：'],
      [39,'*分析时一定要将变化的实质性原因进行说明，而不仅仅只分析到是哪个项目的变动。'],
      [40,'***如两个期间的数据变动幅度达30%以上，或占公司报表日资产总额5%或报告期利润总额10%以上的，需要对变动原因做重点说明'],
      [41,'***分析的详细程度请达到各科目变动金额的90％，如剩余10％大于XXXX万元（该项数据由审计负责人确定），则需要继续进行说明，直至剩余未分析金额小于XXXX万元；']
    ];
    job.deleteRows = examples.filter(function (entry) {
      var row = entry[0], addr = 'C'+row;
      return value(sheet,addr) === entry[1] && !(sheet['!merges'] || []).some(function (merge) {
        return merge.s.r <= row-1 && row-1 <= merge.e.r;
      }) && Object.keys(sheet).every(function (a) {
        return a === addr ? !sheet[a].f : !new RegExp('^[A-Z]+'+row+'$').test(a) ||
          (!sheet[a].f && value(sheet,a) === '' && !sheet[a].c && !sheet[a].l);
      });
    }).map(function (entry) { return entry[0]+1; }).reverse();
    return true;
  }

  function auditNotes(sheets, jobs, sample, sapAging) {
    var program = '实际执行程序表', main = '应收账款明细表', age = '应收账款账龄分析表（1）';
    var age2 = '应收账款账龄分析表（2）', detail = '应收账款细节测试';
    if (value(sheets[program],'G12') !== '执行人' || value(sheets[program],'H12') !== '审计结论') return;
    if ([16,26,53,43].some(function (referenceRow, i) {
      var note = Core.str(value(sheets[program],'N'+(14+i)));
      return note && note.indexOf('参考表第 ' + referenceRow + ' 行') !== 0;
    })) return;
    if (!value(sheets[program],'B14') && !jobs.some(function (job) { return job.sheet === program; })) return;
    function put(sheet, column, colIndex, row, formula, placeholder, originalRow) {
      putFormula(sheets,jobs,sheet,column,colIndex,row,formula,placeholder,originalRow);
    }
    var total = findLabel(sheets[main],/^账面余额总计$/,'C');
    var ageTotal = total && sheets[age] && sheets[age]['O'+total] && sheets[age]['O'+total].f ? total : 0;
    var subtotal = findLabel(sheets[detail],/^测试金额小计$/,'A');
    if (sample) subtotal = 13 + Math.max(0,sample.rows.length-7);
    var source = "'" + main + "'!";
    var count = total ? 'COUNTIFS(' + source + 'D8:D' + (total-1) + ',"<>",' + source + 'C8:C' + (total-1) + ',">0")' : '0';
    var checkMain = total ? '=IFERROR(IF(' + count + '=0,"待编制",IF(ROUND(' + source + 'H'+total+'+'+
      source+'I'+total+'-'+source+'J'+total+'-'+source+'K'+total+',2)=0,"已执行，无异常","已执行，勾稽有差异")),"待核对")' : '="待编制"';
    var ageStatus = '"已执行，无异常"';
    if (sapAging && ageTotal) {
      var end = total - 1;
      var covered = 'SUMPRODUCT(--('+source+'C8:C'+end+'>0),--('+source+'D8:D'+end+'<>""),--ISNUMBER(\''+age+'\'!P8:P'+end+'))';
      ageStatus = 'IF('+covered+'='+count+',"已计算账龄，凭证待核","部分账龄待核")';
    }
    var checkAge = ageTotal ? '=IFERROR(IF(' + count + '=0,"待编制",IF(ROUND(\''+age+'\'!O'+ageTotal+
      '-'+source+'K'+total+',2)=0,'+ageStatus+',"已执行，勾稽有差异")),"待核对")' : '="待编制"';
    var testStatus = '="待选样"';
    if (subtotal > 6) {
      var checked = "'"+detail+"'!H6:P"+(subtotal-1), ids = "'"+detail+"'!B6:B"+(subtotal-1);
      testStatus = '=IF(COUNTA('+ids+')=0,"待选样",IF(COUNTIF('+checked+',"异常")+COUNTIF('+checked+',"×")+COUNTIF('+checked+',"不符")>0,'+
        '"已执行，有异常",IF(COUNTIF('+checked+',"√")=9*COUNTA('+ids+'),"已执行，无异常","已选样，待核凭证")))';
    }
    [checkMain,checkAge,'="待核支持性文件"',testStatus].forEach(function (formula,i) {
      var row = 14+i;
      var pending = jobs.some(function (job) { return job.sheet === program && job.plan.some(function (item) {
        return item.row === row-1 && item.cells.some(function (c) { return c.col === 1; });
      }); });
      if (pending || value(sheets[program],'B'+row)) {
        put(program,'G',6,row,'=IF(目录!$C$4="","待填编制人",目录!$C$4)');
        put(program,'H',7,row,formula);
      }
    });
    if (total) {
      var mainNote = findLabel(sheets[main],/^审计说明[:：]$/,'D');
      put(main,'D',3,mainNote && mainNote+1,'="明细勾稽："&实际执行程序表!H14&"；期末余额 "&TEXT(K'+total+',"#,##0.00")',
        /^报表数与账面数核对一致。$/);
      put(main,'F',5,mainNote && mainNote+1,'="2、期后回款资料及原始凭证待核。"',
        /^2、已在应收账款明细表上标出至审计时已收回/);
      put(main,'F',5,mainNote && mainNote+3,'="；关联方交易支持性文件待核（见 ED9）。"',
        /^，并对关联方交易进行检查/);
      put(main,'E',4,findLabel(sheets[main],/^审计结论[:：]$/,'D'),
        '="明细勾稽："&实际执行程序表!H14&"；审定调整待核。"',/^经审计调整后，该项目未发现重大异常/);
      var mainAgeNote = findLabel(sheets[age],/^审计说明[:：]$/,'C');
      if (ageTotal) {
        put(age,'D',3,mainAgeNote && mainAgeNote+1,'="账龄汇总："&实际执行程序表!H15&"；期末余额 "&TEXT(O'+ageTotal+',"#,##0.00")',
          /^1、将合计数与应收账款审定数相比较/);
        put(age,'D',3,mainAgeNote && mainAgeNote+3,sapAging ?
          '="3、按过账日 FIFO 估算期末账龄。借方红字冲减最早余额。期初来源不足时分档留待复核，期末待核金额见账龄分析表（2）。"' :
          '="3、账龄汇总与明细期末余额勾稽；账龄划分待凭证复核。"',
          /^3、检查本年账龄划分正确/);
        put(age,'D',3,findLabel(sheets[age],/^审计结论[:：]$/,'C'),
          '="账龄汇总："&实际执行程序表!H15&"；原始账龄证据待查。"',/^未见异常可以确认$/);
      }
      var agesNote = findLabel(sheets[age2],/^1\.样本量确定说明/,'C');
      if (sheets[age2] && sheets[age2]['O'+total] && sheets[age2]['O'+total].f) {
        put(age2,'C',2,agesNote && agesNote+1,sapAging ?
          '="账面余额 "&TEXT(O'+total+',"#,##0.00")&" 元，已分档 "&TEXT(D'+total+',"#,##0.00")&" 元，待核 "&TEXT(O'+total+'-D'+total+',"#,##0.00")&" 元。样本检查待记录。"' :
          '="期末余额已联动："&TEXT(O'+total+',"#,##0.00")&"；样本检查待记录。"');
      }
    }
    if (subtotal > 6 && (sample || value(sheets[detail],'B6'))) {
      var shift = sample ? Math.max(0,sample.rows.length-7) : 0;
      var current = findLabel(sheets[detail],/^本期发生额（不含坏账准备）$/,'C');
      var other = findLabel(sheets[detail],/^3\.\s*其他事项说明$/,'B');
      var result = findLabel(sheets[detail],/^审计结论$/,'A');
      put(detail,'B',1,other && other+1+shift,'="选样借方 "&TEXT(F'+subtotal+',"#,##0.00")&"；覆盖 "&TEXT(F'+
        (current+shift)+',"0.00%")&"。"',/^…+$/,other && other+1);
      put(detail,'B',1,result && result+shift,'=实际执行程序表!H17',/^▲通过查验大额的经济业务会计凭证，未发现异常业务。$/,result);
    }
    var disclosure = sheets['披露4'];
    if (value(disclosure,'A15') === '与披露1-1中账面价值核对' &&
        (value(disclosure,'B14') || value(disclosure,'C14'))) {
      put('披露4','A',0,16,'=IFERROR(IF(AND(B15=TRUE,C15=TRUE),"已执行，无异常","披露勾稽有差异，待核披露1-1"),"披露勾稽待核")');
    }
  }

  function emptySheets(wb, baseline, jobs) {
    if (!baseline.SheetNames || baseline.SheetNames.join('\n') !== wb.SheetNames.join('\n')) {
      throw new Error('用于隐藏空表的原始模板与待处理工作簿的工作表不一致。');
    }
    var protectedNames = ['目录','可供参考程序表','实际执行程序表','应收账款审定表'];
    var controlTotals = {
      '应收账款函证结果汇总表': ['C23'],
      '余额及交易额前10名重点测试汇总表': ['F30'],
      '应收账款借贷方月度分析表': ['C20','T20']
    };
    return wb.SheetNames.filter(function (name) {
      var old = baseline.Sheets[name], current = wb.Sheets[name];
      if (!old || protectedNames.indexOf(name) >= 0 || old['!ref'] !== current['!ref'] ||
          jobs.some(function (job) { return job.sheet === name; })) return false;
      if (wb.Workbook && wb.Workbook.Sheets && wb.Workbook.Sheets.some(function (sheet) {
        return sheet.name === name && sheet.Hidden;
      })) return false;
      return Object.keys(Object.assign({},old,current)).every(function (a) {
        if (!/^[A-Z]+\d+$/.test(a)) return true;
        var before = old[a], now = current[a];
        if (!(before && before.f) || !(now && now.f)) {
          return !(before && before.f) && !(now && now.f) && value(old,a) === value(current,a);
        }
        if (Number(a.match(/\d+$/)[0]) < 6 || now.t === 'e') return true;
        var v = value(current,a);
        if ((controlTotals[name] || []).indexOf(a) >= 0 ||
            (name === '预期信用损失会计估计检查（新准则适用）' && /^\d{4}(?:年|\/|-\d{4}$)/.test(v))) return true;
        return !v || v === value(old,a);
      });
    });
  }

  function supplement(wb, ledgerRows, settings) {
    var sheets = wb.Sheets, cover = sheets['目录'];
    if (value(cover, 'A4') !== '编制人：' || value(cover, 'D4') !== '复核人：') {
      throw new Error('没有识别到格式匹配的目录页。');
    }
    var jobs = [];
    var info = [];
    var write = function (plan, row, col, v) {
      if (v === '' || v == null) return;
      var item = plan[plan.length - 1];
      if (!item || item.row !== row - 1) { item = { row: row - 1, cells: [] }; plan.push(item); }
      item.cells.push({ col: col, value: v, text: typeof v === 'string' });
    };
    var coverPlan = [];
    var meta = [settings.preparer, settings.prepared, settings.reviewer, settings.reviewed].map(function (v) { return Core.str(v).trim(); });
    [1, 3].forEach(function (i) {
      if (meta[i] && !(meta[i] = checkedDate(meta[i]))) throw new Error('编制／复核日期请填写有效的日期。');
    });
    [['C4',4,2],['C5',5,2],['F4',4,5],['F5',5,5]].forEach(function (a, i) {
      if (!meta[i] || identity(value(cover,a[0])) === identity(meta[i])) return;
      write(coverPlan,a[1],a[2],meta[i]);
      var cells = coverPlan[coverPlan.length - 1].cells;
      if (value(cover,a[0]) !== '') cells[cells.length - 1].previous = String(value(cover,a[0]));
    });
    if (coverPlan.length) { jobs.push({ sheet: '目录', plan: coverPlan }); info.push('目录信息已准备应用'); }

    var matches = matchVouchers(ledgerRows, value(cover,'C2'), value(cover,'F3'), settings.vouchers);
    var details = sheets['应收账款细节测试'];
    var sample = null;
    if (matches.rows.length) {
      if (value(details,'A4') !== '记账日期' || value(details,'B4') !== '凭证编号' ||
          value(details,'A13') !== '测试金额小计' || !details.F13 || details.F13.f !== 'SUM(F6:F12)') {
        throw new Error('未识别到本版应收账款细节测试表。');
      }
      sample = chooseSamples(matches,details);
      var testPlan = [];
      sample.rows.forEach(function (r, i) {
        var party = [r.customer,r.party].filter(Boolean).join(' ');
        var subject = r.code + (r.subject ? ' ' + r.subject : '') + (party ? '\n' + party : '');
        var remark = '第' + digits(r.line) + '行' + (r.reversal ? '，红字' : '');
        [r.date,r.id,r.summary,r.counterpartLabel,Core.str(r.party).trim() || r.customer || r.subject,
          r.debit/100,r.credit/100,remark].forEach(function (v, c) {
          write(testPlan, 6+i, c === 7 ? 17 : c, v);
        });
        var written = testPlan[testPlan.length-1].cells;
        written[written.length-1].note = [
          '凭证行号 ' + r.line, '应收分录 ' + subject, '对应科目 ' + r.counterpart,
          r.counterpartLines.length ? '对方行号 ' + r.counterpartLines.join('、') : '对方分录金额待核'
        ].join('\n');
      });
      var missing = Math.max(0, sample.rows.length - 7);
      var sides = [sample.coverage[0] ? '借方 ' + sample.coverage[0] : '', sample.coverage[1] ? '贷方 ' + sample.coverage[1] : ''].filter(Boolean).join('、');
      write(testPlan,16+missing,1,'按凭证金额择大选取，' + sides + '。原始凭证待核。');
      jobs.push({ sheet: '应收账款细节测试', plan: testPlan, insertCount: missing, insertRow: 12,
        insertWidth: 'S', sampleEnd: 5 + sample.rows.length });
      info.push('选取 ' + sample.count + ' 张应收账款凭证、' + sample.rows.length + ' 行，' + sides);
    } else if (ledgerRows || Core.str(settings.vouchers).trim()) {
      throw new Error('未匹配到应收账款凭证，无法达到 50% 覆盖率。');
    }
    if (matches.other || matches.missing) info.push(matches.other + ' 张无应收账款分录，' + matches.missing + ' 张未找到');

    if (settings.procedures) {
      var reference = sheets['可供参考程序表'], procedures = sheets['实际执行程序表'], program = [];
      if (value(reference,'B14') !== '可供参考的实质性程序' || value(procedures,'B12') !== '计划实施的实质性程序') {
        throw new Error('未识别到对应的程序参考表和实际执行程序表。');
      }
      var data = sheets['应收账款明细表'];
      var aging = sheets['应收账款账龄分析表（1）'];
      var rollup = '';
      if (data) Object.keys(data).some(function (addr) {
        if (/^C\d+$/.test(addr) && value(data,addr) === '账面余额总计') { rollup = addr.slice(1); return true; }
        return false;
      });
      var closing = rollup && value(data,'K'+rollup);
      var age = rollup && value(aging,'O'+rollup);
      var tasks = [
        [16, '编制应收账款明细表，复核发生额及期末余额。', rollup && closing ? '已编制明细，金额见 ED1-2。' : '计划，待核对。'],
        [26, '编制账龄分析表，并与应收账款明细核对。', settings.sapAging ? '已按过账日计算账龄，详见账龄分析表。' :
          (age && age === closing ? '账龄表与明细期末余额一致。' : '计划，待核对。')],
        [53, '核查关联方应收款及交易支持性文件。', '计划，待核支持性文件。'],
        [43, '按金额优先选取凭证，执行应收账款细节测试。', sample ? '已匹配序时账，待核原始凭证。' : '计划，待匹配凭证。']
      ];
      tasks.forEach(function (task, i) {
        var r = i + 14, src = task[0];
        if (!value(reference,'B'+src)) throw new Error('参考程序表与本版模板不符。');
        write(program,r,0,i+1);
        write(program,r,1,task[1]);
        write(program,r,5,Core.str(value(reference,'F'+src)).trim());
        'IJKLM'.split('').forEach(function (letter, j) {
          write(program,r,8+j,Core.str(value(reference,letter+src)).trim());
        });
        write(program,r,13,'参考表第 ' + src + ' 行。' + task[2]);
      });
      jobs.push({ sheet: '实际执行程序表', plan: program });
      info.push('整理了 ' + tasks.length + ' 项实质性程序');
    }
    if (settings.finalize) {
      auditNotes(sheets,jobs,sample,settings.sapAging);
      if (auditSummary(sheets,jobs,settings.sapAging)) info.push('已补充审定表汇总及审计说明');
      info.push('已处理审计说明和程序状态');
    }
    var hide = [], show = [];
    if (settings.visibleSheets) {
      var tabs = wb.SheetNames.filter(function (name) {
        return !(wb.Workbook && wb.Workbook.Sheets || []).some(function (tab) { return tab.name === name && tab.Hidden === 2; });
      });
      show = tabs.filter(function (name) { return settings.visibleSheets.indexOf(name) >= 0; });
      if (!show.length) throw new Error('请至少勾选一张工作表。');
      hide = tabs.filter(function (name) { return show.indexOf(name) < 0; });
      info.push('导出时显示 ' + show.length + ' 张工作表');
    } else if (settings.baseline) {
      hide = emptySheets(wb,settings.baseline,jobs);
      if (hide.length) info.push('已隐藏 ' + hide.length + ' 张空白表');
    }
    return { jobs: jobs, hide: hide, show: show, summary: info.join('。'), matches: matches, sample: sample };
  }
  return { supplement: supplement, matchVouchers: matchVouchers };
});
