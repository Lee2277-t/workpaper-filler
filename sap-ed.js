(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./core.js'));
  else root.WpSapEd = factory(root.WpCore);
})(typeof self !== 'undefined' ? self : this, function (Core) {
  'use strict';

  var detailName = '应收账款明细表', ageName = '应收账款账龄分析表（1）', agingDetail = '应收账款账龄分析表（2）';
  var groups = [[8,11,'合并范围内'],[13,15,'合并范围外'],[17,22,'非关联方']];
  var controlHeaders = ['公司代码','单位名称','会计科目','币种','期初余额方向-本币','期初余额-本币',
    '累计借方-本币','累计贷方-本币','期末余额方向-本币','期末余额-本币'];
  var customerHeaders = ['公司代码','公司名称','会计科目','科目描述','客户编号','客户名称',
    '本币币别','期初余额-本币','本年累计借方-本币','本年累计贷方-本币','累计余额-本币'];
  var journalHeaders = ['公司代码','公司代码描述','会计年度','公司货币','科目','客户','凭证编号','凭证行号','过账日期','借方','贷方'];
  var mapHeaders = ['客户编号','关联方分类'];
  var day = 86400000;

  function get(sheet, addr) { return sheet && sheet[addr] && sheet[addr].v; }
  function trim(v) { return Core.str(v).trim(); }
  function code(v) { return trim(v).toUpperCase().replace(/^0+(?=\d+$)/,''); }
  function identity(v) { return trim(v).replace(/\s/g,'').replace(/（/g,'(').replace(/）/g,')'); }
  function receivable(v) { return /^1122\d*$/.test(code(v)); }
  function amounts() { return [0,0,0,0]; }
  function add(a,b) { b.forEach(function (v,i) { a[i] += v; }); return a; }
  function equal(a,b) { return a.every(function (v,i) { return v === b[i]; }); }

  function table(sheets, headers, caption) {
    var found = [];
    sheets.forEach(function (rows) {
      rows.slice(0,12).some(function (row, i) {
        var names = (row || []).map(trim);
        if (!headers.every(function (h) { return names.indexOf(h) >= 0; })) return false;
        if (headers.some(function (h) { return names.indexOf(h) !== names.lastIndexOf(h); })) {
          throw new Error(caption + '有重复的列名，请核对。');
        }
        var indexes = headers.map(function (h) { return names.indexOf(h); });
        found.push({ header:rows[i], rows:rows.slice(i+1), indexes:indexes });
        return true;
      });
    });
    if (found.length !== 1) throw new Error('请提供只有一张匹配明细页的' + caption + '。');
    return found[0];
  }

  function money(v, label) {
    var result = trim(v) ? Core.toCents(v) : 0;
    if (!Number.isSafeInteger(result)) throw new Error(label + '有无法读取的金额。');
    return result;
  }

  function signed(v, direction, label) {
    var amount = money(v,label), tag = trim(direction);
    if (!amount && (!tag || tag === '平')) return 0;
    if (/^借方?$/.test(tag) && amount >= 0) return amount;
    if (/^贷方?$/.test(tag)) return -Math.abs(amount);
    throw new Error(label + '的余额方向异常。');
  }

  function groupOf(v) {
    var name = trim(v).replace(/\s/g,'');
    if (/非关联方|非关联客户/.test(name)) return 2;
    if (/合并范围外|非合并范围内/.test(name)) return 1;
    if (/合并范围内/.test(name)) return 0;
    return -1;
  }

  function dateValue(raw) {
    if (Number.isInteger(raw) && raw > 60 && raw < 100000) return Date.UTC(1899,11,30) + raw * day;
    var parts = trim(raw).match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
    if (!parts) return NaN;
    var date = new Date(Date.UTC(+parts[1],parts[2]-1,+parts[3]));
    return date.getUTCMonth()+1 === +parts[2] && date.getUTCDate() === +parts[3] ? +date : NaN;
  }

  function bucket(date, cutoff) {
    var days = (cutoff-date)/day, limits = [30,60,90,180];
    var short = limits.findIndex(function (limit) { return days <= limit; });
    if (short >= 0) return short;
    var start = new Date(date), month = start.getUTCMonth();
    for (var y = 1; y <= 5; y++) {
      var year = start.getUTCFullYear()+y;
      var last = new Date(Date.UTC(year,month+1,0)).getUTCDate();
      if (cutoff <= Date.UTC(year,month,Math.min(last,start.getUTCDate()))) return 3+y;
    }
    return 9;
  }

  function fifo(opening, entries, cutoff, closing) {
    var layers = opening > 0 ? [{amount:opening,date:null}] : [];
    var first = 0, advance = Math.max(0,-opening);
    function increase(amount, date) {
      var used = Math.min(amount,advance);
      advance -= used;
      if (amount > used) layers.push({amount:amount-used,date:date});
    }
    function reduce(amount) {
      while (amount && first < layers.length) {
        var layer = layers[first], used = Math.min(amount,layer.amount);
        amount -= used;
        layer.amount -= used;
        if (!layer.amount) first++;
      }
      advance += amount;
    }
    entries.slice().sort(function (a,b) { return a.date-b.date || a.row-b.row; }).forEach(function (entry) {
      if (entry.debit > 0) increase(entry.debit,entry.date);
      if (entry.debit < 0) reduce(-entry.debit);
      if (entry.credit > 0) reduce(entry.credit);
      if (entry.credit < 0) increase(-entry.credit,null);
    });
    var residual = layers.slice(first);
    if (residual.reduce(function (sum, layer) { return sum+layer.amount; },-advance) !== closing) {
      throw new Error('账龄计算与客户期末余额不符，请核对序时账。');
    }
    if (advance || residual.some(function (layer) { return layer.date === null; })) return null;
    var result = [0,0,0,0,0,0,0,0,0,0];
    residual.forEach(function (layer) { result[bucket(layer.date,cutoff)] += layer.amount; });
    return result;
  }

  function sourceData(inputs, company, year) {
    company = code(company);
    year = trim(year);
    if (!company || !/^20\d\d$/.test(year)) throw new Error('请填写 SAP 公司代码和四位会计年度。');
    var controls = table(inputs.controls,controlHeaders,'SAP 科目余额表');
    var customers = table(inputs.customers,customerHeaders,'SAP 客户往来余额表');
    var journal = table(inputs.ledger,journalHeaders,'SAP 序时账');
    var overrides = new Map();
    if (inputs.groups) {
      var mapping = table(inputs.groups,mapHeaders,'关联方名单');
      mapping.rows.forEach(function (row) {
        var id = code(row[mapping.indexes[0]]), type = trim(row[mapping.indexes[1]]);
        if (!id && !type) return;
        var group = groupOf(type);
        if (!id || group < 0 || (overrides.has(id) && overrides.get(id) !== group)) {
          throw new Error('关联方名单有缺少客户编号、分类不明确或重复冲突的记录。');
        }
        overrides.set(id,group);
      });
    }
    var entity = '', currency = '', byAccount = new Map(), parties = new Map();
    var cutoff = Date.UTC(+year,11,31), start = Date.UTC(+year,0,1);
    function checkEntity(name) {
      if (!name || (entity && identity(name) !== identity(entity))) throw new Error('公司代码对应的单位名称不一致。');
      if (!entity) entity = trim(name);
    }
    customers.rows.forEach(function (row) {
      var fields = customers.indexes.map(function (i) { return row[i]; });
      if (code(fields[0]) !== company || !receivable(fields[2])) return;
      var account = code(fields[2]), id = code(fields[4]), name = trim(fields[5]), local = code(fields[6]);
      var label = '客户余额表 ' + (id || account);
      var values = fields.slice(7).map(function (v) { return money(v,label); });
      if (equal(values,amounts())) return;
      checkEntity(fields[1]);
      if (!local || (currency && currency !== local)) throw new Error('客户余额表出现不同本币，请拆分后导入。');
      currency = local;
      if (!id || !name) throw new Error('客户往来余额表有记录缺客户编号或名称，请补齐。');
      if (values[0]+values[1]-values[2] !== values[3]) throw new Error(label + '的期初、发生额和期末不相符。');
      var group = overrides.has(id) ? overrides.get(id) : groupOf(fields[3]);
      if (group < 0) throw new Error('请在关联方名单中补充客户 ' + id + ' 的分类。');
      var party = parties.get(id);
      if (!party) { party = {id:id,name:name,group:group,values:amounts(),entries:[]}; parties.set(id,party); }
      if (identity(party.name) !== identity(name) || party.group !== group) throw new Error('客户 ' + id + ' 的名称或关联方分类冲突。');
      add(party.values,values);
      var accounts = byAccount.get(account);
      if (!accounts) { accounts = new Map(); byAccount.set(account,accounts); }
      var balance = accounts.get(id);
      if (!balance) { balance = {values:amounts(), journal:[0,0]}; accounts.set(id,balance); }
      add(balance.values,values);
    });
    if (!parties.size) throw new Error('客户往来余额表没有该公司的应收款记录，请检查公司代码。');
    var totals = new Map();
    controls.rows.forEach(function (row) {
      var fields = controls.indexes.map(function (i) { return row[i]; });
      if (code(fields[0]) !== company || !receivable(fields[2]) || code(fields[3]) !== currency) return;
      checkEntity(fields[1]);
      var account = code(fields[2]), label = '科目余额表 ' + account;
      var values = [signed(fields[5],fields[4],label),money(fields[6],label),money(fields[7],label),signed(fields[9],fields[8],label)];
      if (values[0]+values[1]-values[2] !== values[3]) throw new Error(label + '的期初、发生额和期末不相符。');
      if (!totals.has(account)) totals.set(account,amounts());
      add(totals.get(account),values);
    });
    var ledger = [journal.header], seen = new Set();
    journal.rows.forEach(function (row,index) {
      var i = journal.indexes;
      if (code(row[i[0]]) !== company || trim(row[i[2]]) !== year) return;
      if (code(row[i[3]]) === currency) ledger.push(row);
      if (!receivable(row[i[4]])) return;
      checkEntity(row[i[1]]);
      if (code(row[i[3]]) !== currency) throw new Error('应收序时账本币与客户余额表不一致。');
      var voucher = trim(row[i[6]]), line = trim(row[i[7]]), key = voucher + '/' + line;
      if (!voucher || !line || seen.has(key)) throw new Error('应收序时账有凭证编号或行号缺失或重复，请核对。');
      seen.add(key);
      var date = dateValue(row[i[8]]);
      if (!(date >= start && date <= cutoff)) throw new Error('凭证 ' + voucher + ' 的过账日期与所选年度不符。');
      var account = code(row[i[4]]), id = code(row[i[5]]);
      var debit = money(row[i[9]],'序时账凭证 '+voucher), credit = money(row[i[10]],'序时账凭证 '+voucher);
      if (!debit && !credit) return;
      var balance = byAccount.get(account) && byAccount.get(account).get(id);
      if (!balance) throw new Error('序时账应收凭证 ' + voucher + ' 未在客户余额表找到对应科目和客户。');
      balance.journal[0] += debit;
      balance.journal[1] += credit;
      parties.get(id).entries.push({date:date,debit:debit,credit:credit,row:index});
    });
    var grand = amounts();
    byAccount.forEach(function (accounts, account) {
      var subtotal = amounts();
      accounts.forEach(function (balance,id) {
        if (!equal(balance.journal,balance.values.slice(1,3))) throw new Error('客户 ' + id + ' 的余额表与序时账发生额不符。');
        add(subtotal,balance.values);
      });
      if (!totals.has(account) || !equal(subtotal,totals.get(account))) throw new Error('科目 ' + account + ' 的科余与分户金额不符。');
      add(grand,subtotal);
    });
    totals.forEach(function (values,account) {
      if (!byAccount.has(account) && !equal(values,amounts())) throw new Error('科目 ' + account + ' 缺少客户往来余额。');
    });
    if (ledger.length === 1 && journal.rows.some(function (row) { return code(row[journal.indexes[0]]); })) {
      throw new Error('序时账没有所选公司和年度。');
    }
    var names = new Set();
    parties.forEach(function (party) {
      var name = identity(party.name);
      if (names.has(name)) throw new Error('有不同客户编号使用同一名称，请先核对客户主数据。');
      names.add(name);
      party.age = fifo(party.values[0],party.entries,cutoff,party.values[3]);
    });
    return {entity:entity, period:year+'/12/31', currency:currency, parties:Array.from(parties.values()), totals:grand, ledger:ledger};
  }

  function plan(wb, data) {
    var sheets = wb.Sheets, cover = sheets['目录'], detail = sheets[detailName], age = sheets[ageName], rows = sheets[agingDetail];
    if (get(cover,'A2') !== '被审计单位：' || get(detail,'D4') !== '项目名称' || get(detail,'C23') !== '账面余额总计' ||
        get(age,'E4') !== '期初审定数' || get(rows,'E5') !== '1天至30天' ||
        (get(cover,'C2') && identity(get(cover,'C2')) !== identity(data.entity)) ||
        (get(cover,'F3') && dateValue(get(cover,'F3')) !== dateValue(data.period))) {
      throw new Error('请选择本版空白 ED 应收账款模板，并核对目录中的公司和期间。');
    }
    var jobs = [], inserts = [], detailPlan = [], ageOnePlan = [], ageTwoPlan = [], offset = 0, locations = [];
    // Excel handles structural edits to the two linked schedules before the source sheet.
    var tabs = [[agingDetail,'R'],[ageName,'X'],[detailName,'Y']];
    function cell(col,value,previous) {
      var result = {col:col,value:value,text:typeof value === 'string'};
      if (previous !== undefined) result.previous = String(previous);
      return result;
    }
    function put(plan,row,cells) { if (cells.length) plan.push({row:row-1,cells:cells}); }
    groups.forEach(function (limits,group) {
      var first = limits[0], last = limits[1], capacity = last-first+1;
      for (var x = first; x <= last; x++) {
        if (['D','H','I','J'].some(function (col) { return get(detail,col+x) != null || (detail[col+x] && detail[col+x].f); }) ||
            !detail['K'+x] || !detail['K'+x].f || !age['C'+x] || !age['C'+x].f ||
            !rows['O'+x] || !rows['O'+x].f ||
            'EFGHIJKLMN'.split('').some(function (col) { return get(rows,col+x) != null || (rows[col+x] && rows[col+x].f); })) {
          throw new Error('ED 模板客户区已有数据或结构不匹配，请选用空白模板。');
        }
      }
      var people = data.parties.filter(function (p) { return p.group === group; });
      var extra = Math.max(0,people.length-capacity);
      if (extra) inserts.unshift({row:last,count:extra});
      var size = capacity+extra;
      for (var index = 0; index < size; index++) {
        var row = first+offset+index, former = Math.min(first+index,last);
        var party = people[index], detailWrites = [], a1 = [], a2 = [];
        if (extra && index >= capacity-1) {
          [detail,age,rows].forEach(function (sheet,i) {
            var col = i === 0 ? 'C' : 'B', old = get(sheet,col+former);
            if (old !== index+1) (i === 0 ? detailWrites : i === 1 ? a1 : a2).push(cell(i === 0 ? 2 : 1,index+1,old));
          });
        }
        if (party) {
          locations.push({row:row, party:party});
          detailWrites.push(cell(3,party.name));
          party.values.slice(0,3).forEach(function (v,i) { detailWrites.push(cell(i+7,v/100)); });
          if (party.age) party.age.forEach(function (v,i) { a2.push(cell(i+4,v/100)); });
          else a2.push(cell(17,'账龄待核：期初来源日期、红字贷方或反向余额需补充依据。'));
        }
        put(detailPlan,row,detailWrites);
        put(ageOnePlan,row,a1);
        put(ageTwoPlan,row,a2);
      }
      offset += extra;
    });
    tabs.forEach(function (tab) {
      inserts.forEach(function (insert) {
        jobs.push({sheet:tab[0], plan:[], insertRow:insert.row, insertCount:insert.count, insertWidth:tab[1]});
      });
    });
    var coverPlan = [];
    if (!get(cover,'C2')) put(coverPlan,2,[cell(2,data.entity)]);
    if (!get(cover,'F3')) put(coverPlan,3,[cell(5,data.period)]);
    jobs.push({sheet:'目录',plan:coverPlan},{sheet:detailName,plan:detailPlan},
      {sheet:ageName,plan:ageOnePlan},{sheet:agingDetail,plan:ageTwoPlan});
    return {jobs:jobs, locations:locations, total:23+offset};
  }

  function verify(sheet, cols, row, values) {
    return equal(cols.map(function (col) { return Core.toCents(get(sheet,col+row)); }),values);
  }

  function finish(wb, data, setup) {
    var main = wb.Sheets[detailName], age = wb.Sheets[ageName], byDate = wb.Sheets[agingDetail], total = setup.total;
    var plan = [], detailPlan = [];
    var ref = "'" + agingDetail + "'!";
    function update(row,colIndex,addr,formula,pattern,sheet,output) {
      var target = sheet || age;
      var prior = target[addr] && target[addr].f;
      if (!prior || !pattern.test(prior)) throw new Error('Excel 账龄模板原公式未匹配：'+addr+'。');
      (output || plan).push({row:row-1,cells:[{col:colIndex,formula:formula,previousFormula:'='+prior}]});
    }
    function link(sheet, output, row, col, colIndex, statement) {
      var addr = col+row, original = sheet[addr] && sheet[addr].f;
      var pattern = new RegExp('(' + detailName + "'?!" + statement + ')\\d+','g');
      if (!original || !pattern.test(original)) throw new Error('账龄明细关联公式未找到：'+addr+'。');
      var fixed = original.replace(pattern,function (_, prefix) { return prefix+row; });
      if (fixed !== original) update(row,colIndex,addr,'='+fixed,/应收账款明细表/,sheet,output);
    }
    if (!verify(main,['H','I','J','K'],total,data.totals)) {
      throw new Error('Excel 回算金额与原始数据不符，请核对模板。');
    }
    setup.locations.forEach(function (item) {
      var row = item.row, party = item.party;
      if (get(main,'D'+row) !== party.name || !verify(main,['H','I','J','K'],row,party.values) ||
          (party.age && !verify(byDate,'EFGHIJKLMN'.split(''),row,party.age))) {
        throw new Error('Excel 回算未通过客户 ' + party.id + ' 的明细或账龄金额核对。');
      }
      link(age,plan,row,'C',2,'D');
      link(byDate,detailPlan,row,'C',2,'D');
      link(byDate,detailPlan,row,'O',14,'P');
      var old = age['E'+row] && age['E'+row].f;
      if (!old) throw new Error('未找到期初审定数公式。');
      update(row,4,'E'+row,'='+old.replace(/,18,FALSE\)\)$/i,',17,FALSE))'),/,18,FALSE\)\)$/i);
      var opening = age['F'+row] && age['F'+row].f;
      update(row,5,'F'+row,'=IF(E'+row+'=0,0,IF(COUNT(G'+row+':K'+row+')=5,'+opening+',""))',/^E\d+-G\d+-H\d+-I\d+-J\d+-K\d+$/i);
      var ready = 'AND('+ref+'P'+row+'="OK",COUNT('+ref+'E'+row+':N'+row+')=10)';
      ['P','Q','R','S','T','U'].forEach(function (col,i) {
        var input = i ? ref+'JKLMN'[i-1]+row : 'ROUND(SUM('+ref+'E'+row+':I'+row+'),2)';
        update(row,15+i,col+row,'=IF('+ready+','+input+',"")',i === 5 ? /^O\d+-P\d+/i : /^IF\(O\d+/i);
      });
    });
    Object.keys(age).forEach(function (addr) {
      var match = addr.match(/^([FH])(\d+)$/);
      var formula = age[addr].f, division = formula && formula.match(/^[EG]\d+\/(\$[EG]\$\d+)$/);
      if (match && +match[2] > total && division) {
        update(+match[2],match[1] === 'F' ? 5 : 7,addr,'=IF('+division[1]+'=0,"",'+formula+')',/^[EG]\d+\//);
      }
    });
    return [{sheet:agingDetail,plan:detailPlan},{sheet:ageName,plan:plan}];
  }

  function checkExport(wb, data, setup, finalized) {
    var main = wb.Sheets[detailName], age = wb.Sheets[ageName], byDate = wb.Sheets[agingDetail];
    if (!verify(main,['H','I','J','K'],setup.total,data.totals) ||
        !verify(age,['O'],setup.total,[data.totals[3]]) || !verify(byDate,['O'],setup.total,[data.totals[3]])) {
      throw new Error('Excel 保存后的明细与账龄期末合计不一致。');
    }
    setup.locations.forEach(function (item) {
      var r = item.row, party = item.party;
      if (get(age,'C'+r) !== party.name || get(byDate,'C'+r) !== party.name ||
          !verify(age,['O'],r,[party.values[3]]) || !verify(byDate,['O'],r,[party.values[3]]) ||
          (party.age && get(byDate,'P'+r) !== 'OK')) {
        throw new Error('Excel 保存后未通过客户 ' + party.id + ' 的账龄核对。');
      }
    });
    if (finalized) {
      var summary = wb.Sheets['应收账款审定表'];
      if ('CFGHIJKLO'.split('').some(function (col) { return get(summary,col+'24') !== 'S'; })) {
        throw new Error('Excel 保存后审定表出现勾稽差异，请核对。');
      }
    }
  }

  return { sourceData:sourceData, plan:plan, finish:finish, checkExport:checkExport };
});
