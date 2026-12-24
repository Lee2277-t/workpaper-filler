/* 底稿填充助手 · 界面层 */
(function () {
  'use strict';

  var Core = window.WpCore;
  var XLSX = window.XLSX;

  var state = {
    tplName: '', tplWb: null,
    dataName: '', dataWb: null,
    sheetName: '', detail: null, rows: null,
    parties: [], blanks: [], plan: [],
    problems: [], error: ''
  };

  function $(id) { return document.getElementById(id); }
  function esc(s) {
    return String(s === null || s === undefined ? '' : s).replace(/[&<>"]/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c];
    });
  }
  function money(c) { return Core.moneyText(c); }

  function sheetRows(wb, name) {
    var ws = wb.Sheets[name];
    if (!ws || !ws['!ref']) return { rows: [], firstRow: 0 };
    var range = XLSX.utils.decode_range(ws['!ref']);
    // 输出使用实际工作表坐标，表头搜索仍从表的有效范围开始。
    range.s.c = 0;
    var rows = XLSX.utils.sheet_to_json(ws, { header: 1, range: range, raw: true, defval: null, blankrows: true });
    return { rows: new Array(range.s.r).concat(rows), firstRow: range.s.r };
  }

  /**
   * 明细区的硬判据：某一行只要被某个金额列的 SUM/SUBTOTAL 覆盖，就属于明细区。
   * 账龄区、说明区不在任何明细合计范围内，自然被排除。
   * 支持同一列的多个范围参数，例如 SUM($F$4:$F$8,F10:F12)。
   */
  function totalRanges(ws, singleCellRefs) {
    var out = [];
    Object.keys(ws).forEach(function (k) {
      if (k.charAt(0) === '!') return;
      var cell = ws[k];
      if (!cell || !cell.f) return;
      var f = String(cell.f);
      var tokens = /"(?:[^"]|"")*"|'(?:[^']|'')*'|\[[^\]]*\]|(\bSUM\s*\(|\bSUBTOTAL\s*\(\s*9\s*,)|([(),{}])/gi;
      var rangeArg = /^\s*(\$?[A-Z]{1,3}\$?\d+)\s*(?::\s*(\$?[A-Z]{1,3}\$?\d+))?\s*$/i;
      // 每层括号单独跟踪参数，避免把嵌套函数或数组里的逗号当作 SUM 参数分隔符。
      var argStarts = [];
      var m;
      while ((m = tokens.exec(f))) {
        var token = m[2];
        if (m[1]) {
          argStarts.push(tokens.lastIndex);
        } else if (token === '(' || token === '{') {
          argStarts.push(null);
        } else if (token && argStarts.length) {
          var depth = argStarts.length - 1;
          var start = argStarts[depth];
          if (start !== null) {
            var ref = rangeArg.exec(f.slice(start, m.index));
            if (ref && (ref[2] || singleCellRefs)) {
              var a = XLSX.utils.decode_cell(ref[1].replace(/\$/g, '').toUpperCase());
              var b = ref[2] ? XLSX.utils.decode_cell(ref[2].replace(/\$/g, '').toUpperCase()) : a;
              if (a.c === b.c) out.push({ c: a.c, top: Math.min(a.r, b.r), bottom: Math.max(a.r, b.r),
                addr: k, first: ref[1], last: ref[2], reversed: a.r > b.r });
            }
          }
          if (token !== ',') argStarts.pop();
          else if (start !== null) argStarts[depth] = tokens.lastIndex;
        }
      }
    });
    return out;
  }

  function mergeRanges(ws) {
    return (ws["!merges"] || []).map(function (m) { return { s: m.s, e: m.e }; });
  }
  function isMergedAnchor(ranges, r, c) {
    return ranges.some(function (rg) { return rg.s.r === r && rg.s.c === c; });
  }
  /** 合并区里但不是我这一格（即从属格）→ 写进去 Excel 会丢 */
  function isMergedSubordinate(ranges, r, c) {
    return ranges.some(function (rg) {
      var inside = r >= rg.s.r && r <= rg.e.r && c >= rg.s.c && c <= rg.e.c;
      var anchor = rg.s.r === r && rg.s.c === c;
      return inside && !anchor;
    });
  }

  function arrayRanges(ws) {
    return Object.keys(ws).filter(function (addr) {
      return ws[addr].f && ws[addr].F;
    }).map(function (addr) { return XLSX.utils.decode_range(ws[addr].F); });
  }
  function inArray(ranges, r, c) {
    return ranges.some(function (rg) {
      return r >= rg.s.r && r <= rg.e.r && c >= rg.s.c && c <= rg.e.c;
    });
  }

  function formulaChecker(ws) {
    var arrays = Object.keys(ws).filter(function (addr) {
      return ws[addr].f && ws[addr].F;
    }).map(function (addr) {
      return XLSX.utils.decode_range(ws[addr].F);
    });
    return function (r, c) {
      var cell = ws[XLSX.utils.encode_cell({ r: r, c: c })];
      if (cell && (cell.f || cell.F)) return true;
      // Some members of an array formula have no stored cell of their own.
      return arrays.some(function (range) {
        return r >= range.s.r && r <= range.e.r && c >= range.s.c && c <= range.e.c;
      });
    };
  }
  function decodeCsv(buf) {
    var u8 = new Uint8Array(buf);
    if (u8.length > 3 && u8[0] === 0xEF && u8[1] === 0xBB && u8[2] === 0xBF) {
      return new TextDecoder('utf-8').decode(u8.subarray(3));
    }
    try { return new TextDecoder('utf-8', { fatal: true }).decode(u8); }
    catch (e) { try { return new TextDecoder('gbk').decode(u8); } catch (e2) { return new TextDecoder('utf-8').decode(u8); } }
  }
  function readWorkbook(file, keepStyles) {
    return new Promise(function (resolve) {
      var reader = new FileReader();
      var isCsv = /\.csv$/i.test(file.name || '');
      reader.onload = function () {
        try {
          var wb = isCsv
            ? XLSX.read(decodeCsv(reader.result), { type: 'string', cellFormula: true })
            : XLSX.read(new Uint8Array(reader.result), { type: 'array', cellFormula: true, cellStyles: keepStyles !== false });
          resolve({ ok: true, wb: wb, fileName: file.name });
        } catch (e) { resolve({ ok: false, error: e.message }); }
      };
      reader.onerror = function () { resolve({ ok: false, error: '文件读不了' }); };
      reader.readAsArrayBuffer(file);
    });
  }

  /* ---------------- 底稿 ---------------- */

  /** 这一格已经有金额了（不是公式、也不是空） */
  function cellHasValue(ws, r, c) {
    var cell = ws[XLSX.utils.encode_cell({ r: r, c: c })];
    if (!cell || cell.f || cell.F) return false;
    return cell.v !== undefined && cell.v !== null && cell.v !== '';
  }
  function rowOccupied(ws, ranges, r, detail) {
    return [detail.cols.open, detail.cols.debit, detail.cols.credit, detail.cols.close].some(function (c) {
      return c >= 0 && (cellHasValue(ws, r, c) || inArray(ranges, r, c));
    });
  }
  function useRowHasValue_REMOVE(ws, r, detail) {
    return [detail.cols.open, detail.cols.debit, detail.cols.credit, detail.cols.close].some(function (c) {
      return c >= 0 && cellHasValue(ws, r, c);
    });
  }

  function listDetailSheets(wb, problems) {
    var out = [];
    wb.SheetNames.forEach(function (name) {
      var grid = sheetRows(wb, name);
      var det = Core.detectDetail(grid.rows, grid.firstRow);
      if (det.usable) out.push({ name: name, det: det, rows: grid.rows });
      if (det.error && problems) problems.push('「' + name + '」' + det.error);
    });
    return out;
  }

  /* ---------------- 数据源 ---------------- */

  function listJournalSheets(wb) {
    var sheets = [];
    wb.SheetNames.forEach(function (name) {
      var grid = sheetRows(wb, name);
      var jh = Core.detectJournal(grid.rows, grid.firstRow);
      if (!jh) return;
      var parsed = Core.readJournal(grid.rows, jh);
      var withParty = parsed.records.filter(function (r) { return r.party; }).length;
      sheets.push({ name: name, header: jh, parsed: parsed, withParty: withParty });
    });
    return sheets;
  }

  function pickJournalSheet(wb) {
    return listJournalSheets(wb).reduce(function (best, sheet) {
      return !best || sheet.withParty > best.withParty ? sheet : best;
    }, null);
  }

  /* ---------------- 计算 ---------------- */

  /**
   * 期末方向：模板自己的公式最可信。
   * 预收款项 H7 = ROUND(E7-F7+G7,2)   → 期初 − 借 + 贷（负债，sign = -1）
   * 应收账款 K8 = ROUND(H8+I8-J8,2)   → 期初 + 借 − 贷（资产，sign = +1）
   * 认不出公式就看科目代码：2 负债 / 3 权益 → -1
   */
  function inferCloseSign(ws, detail, subject) {
    var col = detail.cols.close, dbt = detail.cols.debit, crd = detail.cols.credit, opn = detail.cols.open;
    if (ws && col >= 0 && dbt >= 0) {
      // 表头下面几行里，跳过合计/SUMIF 之类的汇总公式，找到第一个方向公式
      for (var k = 1; k <= 10; k++) {
        var cell = ws[XLSX.utils.encode_cell({ r: detail.headerRow + k, c: col })];
        if (!cell || !cell.f) continue;
        var f = String(cell.f).replace(/^=?\s*ROUND\s*\(/i, '').replace(/,\s*[-\d.]+\s*\)\s*$/i, '');
        if (/^SUM(IF|IFS)?\s*\(/i.test(f)) continue;          // 汇总公式不是方向公式
        // IF 包着的方向公式：=IF(B3="",0,ROUND(D3-E3+F3,2))
        // 条件里的引用（B3）不是金额，不能算进三列，否则整条被判掉、退回默认方向
        var body = f;
        var mRound = body.match(/ROUND\s*\(([^()]*)\)/i);
        if (mRound) body = mRound[1];
        else if (/^IF\s*\(/i.test(body)) body = body.replace(/^IF\s*\([^,]*,\s*[^,]*,\s*/i, '').replace(/\)\s*$/, '');
        var re = /([+-]?)\s*\$?([A-Z]{1,3})\$?(\d+)/g, m, cbt = 0, seen = [], ok = true;
        while ((m = re.exec(body))) {
          var ci = XLSX.utils.decode_col(m[2]);
          seen.push(ci);
          if (ci === dbt) cbt += m[1] === '-' ? -1 : 1;
        }
        // 方向公式只该由 期初/借方/贷方 三格组成，各出现一次；
        // =D4+D10、=D3+D4 这类跨行加总是合计，不是方向
        var want = [opn, dbt, crd].filter(function (x) { return x >= 0; }).sort().join(',');
        var got = seen.slice().sort().join(',');
        if (seen.length !== 3 || got !== want) ok = false;
        if (ok && cbt !== 0) return { sign: cbt > 0 ? 1 : -1, from: 'template' };
      }
    }
    // 认不出公式：按科目代码 1/5 借、2/4 贷；6 开头看名字；3 共同类不猜
    var s = String(subject || '').trim();
    var code = (s.match(/^\d+/) || [''])[0].charAt(0);
    if (code === '1' || code === '5') return { sign: 1, from: 'code' };
    if (code === '2' || code === '4') return { sign: -1, from: 'code' };
    if (code === '6') return { sign: /收入|收益/.test(s) ? -1 : 1, from: 'code' };
    if (code === '3') return { sign: 1, from: 'unknown' };     // 共同类，借贷都可能
    if (/预收|应付|应交|合同负债|递延收益|预计负债|短期借款|长期借款|实收资本|盈余公积/.test(s)) {
      return { sign: -1, from: 'code' };
    }
    return { sign: 1, from: 'default' };
  }

  function inspectDetail(ws, detail, rows, singleRowTotals) {
    var isF = formulaChecker(ws);
    var ranges = arrayRanges(ws);
    var merges = mergeRanges(ws);
    var moneyCols = [detail.cols.open, detail.cols.debit,
      detail.cols.credit, detail.cols.close].filter(function (c) { return c >= 0; });
    var tRanges = totalRanges(ws, singleRowTotals).filter(function (x) {
      return moneyCols.indexOf(x.c) >= 0 && (singleRowTotals || x.bottom > x.top);
    });
    var inTotalRange = tRanges.length ? function (r) {
      for (var i = 0; i < tRanges.length; i++) {
        if (r >= tRanges[i].top && r <= tRanges[i].bottom) return true;
      }
      return false;
    } : null;
    // 块标题：带合计/小计字样，且某个金额列的 SUM **正好从下一行开始**
    // （1、合并范围内小计 =SUM(H8:H11)）。用已解析出的范围判断，
    // 这样 $H$8、SUBTOTAL(9,…) 也能认。
    var blockHeaderCache = {};
    var isBlockHeader = function (r) {
      if (blockHeaderCache[r] !== undefined) return blockHeaderCache[r];
      blockHeaderCache[r] = false;
      var row = rows[r] || [];
      var hasLabel = false;
      for (var c1 = 0; c1 < row.length; c1++) {
        var v = row[c1];
        if (v === null || v === undefined) continue;
        var t = String(v).trim();
        if (t && /合计|小计|总计|共计|累计/.test(t.replace(/[\s（）()：:]/g, ''))) { hasLabel = true; break; }
      }
      if (!hasLabel) return false;
      var below = tRanges.some(function (x) { return x.top === r + 1 && XLSX.utils.decode_cell(x.addr).r === r; });
      blockHeaderCache[r] = below;
      return below;
    };
    var groups = Core.listGroups(rows, detail, isF, {
      inTotalRange: inTotalRange,
      isBlockHeader: isBlockHeader,
      isOccupied: function (r, c) { return cellHasValue(ws, r, c) || inArray(ranges, r, c); },
      isMergedSubordinate: function (r, c) { return isMergedSubordinate(merges, r, c); },
      isHidden: function (r) { var info = (ws["!rows"] || [])[r]; return !!(info && info.hidden); }
    });
    return { isFormula: isF, ranges: ranges, merges: merges, inTotalRange: inTotalRange, groups: groups, totals: tRanges };
  }

  function recompute() {
    state.error = '';
    state.problems = [];
    state.plan = [];
    state.parties = [];
    state.blanks = [];
    if (!state.tplWb || !state.detail) {
      renderAll();
      return;
    }
    var subject = String($('subject').value || '').trim();
    if (!subject) {
      state.error = '请填科目代码或名称（比如 1221 或 其他应收款）。工具只按这个科目汇总，不会全表乱填。';
      renderAll();
      return;
    }
    if (!state.dataWb) {
      state.error = '还没传数据源（科目余额表、序时账那个文件）。';
      renderAll();
      return;
    }
    var js = pickJournalSheet(state.dataWb);
    if (!js) {
      state.error = '数据源里找不到序时账（需要「日期 + 科目代码 + 借方 + 贷方」几列）。';
      renderAll();
      return;
    }
    state.journal = js;
    var issue = Core.findJournalAmountIssue(js.parsed.records, subject);
    if (issue) {
      state.error = '序时账「' + js.name + '」' + issue.amountError + '，请核对后重新上传。';
      renderAll();
      return;
    }
    var parties = Core.summarizeByParty(js.parsed.records, subject);
    if (!parties.length) {
      state.error = '科目「' + subject + '」在序时账里没有带客户档案的记录。' +
        '如果是这个科目本来就没有往来明细，那是正常的；否则请确认科目代码填对了。';
      renderAll();
      return;
    }
    state.parties = parties;
    var ws = state.tplWb.Sheets[state.sheetName];
    var detailScan = inspectDetail(ws, state.detail, state.rows);
    var isF = detailScan.isFormula, ranges = detailScan.ranges, merges = detailScan.merges;
    var inTotalRange = detailScan.inTotalRange;
    state.groups = detailScan.groups;

    var gi = Number($('groupSel').value || 0);
    if (!state.groups[gi] || !state.groups[gi].blanks.length) {
      // 默认选第一个真的有空行的组：账龄区那种 0 空行的组不该抢默认
      var firstWithBlanks = -1;
      state.groups.forEach(function (g, ix) {
        if (firstWithBlanks < 0 && g.blanks.length) firstWithBlanks = ix;
      });
      gi = firstWithBlanks >= 0 ? firstWithBlanks : 0;
    }
    state.groupIndex = gi;
    var group = state.groups[gi];
    state.blanks = (group ? group.blanks : []).filter(function (r) {
      return !rowOccupied(ws, ranges, r, state.detail);
    });
    // 只有用户**真的改过**行号，才走手填范围这条路。
    // 框里的数字是程序回填的建议值时，仍按自动判断走。
    var manualFrom = Number($('rowFrom').value || 0);
    var manualTo = Number($('rowTo').value || 0);
    var useManual = false;
    state.manualRange = null;
    if (state.rangeDirty) {
      // 校验不过就只提示、**不动用户填的数字**：改回去会让「没授权却被当授权」
      if (!(manualFrom >= 1) || !(manualTo >= 1)) {
        state.problems.push('填写范围还没填完整（起止行都要有数），这一轮先按自动判断走。');
      } else if (manualFrom !== Math.floor(manualFrom) || manualTo !== Math.floor(manualTo)) {
        state.problems.push('行号要填整数（现在是 ' + manualFrom + '–' + manualTo + '），这一轮先按自动判断走。');
      } else if (manualTo < manualFrom) {
        state.problems.push('范围填反了（第 ' + manualFrom + ' 行 > 第 ' + manualTo + ' 行），这一轮先按自动判断走。');
      } else if (manualFrom <= state.detail.headerRow + 1) {
        state.problems.push('第 ' + manualFrom + ' 行还在表头里（表头在第 ' + (state.detail.headerRow + 1) +
          ' 行），这一轮先按自动判断走。');
      } else {
        useManual = true;
      }
    }
    if (useManual) {
      state.manualRange = { from: manualFrom - 1, to: manualTo - 1 };
      var beforeAuto = state.blanks;
      state.blanks = Core.rowsInRange(state.rows, state.detail, isF, manualFrom - 1, manualTo - 1, {
        isOccupied: function (r, c) { return cellHasValue(ws, r, c) || inArray(ranges, r, c); },
        isMergedSubordinate: function (r, c) { return isMergedSubordinate(merges, r, c); },
        isHidden: function (r) { var info = (ws['!rows'] || [])[r]; return !!(info && info.hidden); }
      });
      if (!state.blanks.length) {
        var why = '';
        var hitRow = -1;
        for (var q = manualFrom - 1; q < manualTo && q < state.rows.length; q++) {
          var qr = state.rows[q] || [];
          if (Core.isRowBoundary(qr, state.detail, String(qr[state.detail.cols.name] || '').trim())) { hitRow = q; break; }
        }
        if (hitRow >= 0) {
          why = '第 ' + (hitRow + 1) + ' 行是合计/小计行，扫到那就停了。';
        }
        state.problems.push('你指定的范围（第 ' + manualFrom + '–' + manualTo + ' 行）里没有能填的空行：' +
          (why || '要么已经填了客户，要么是公式格/合并格/隐藏行。') + '换个范围试试。');
      } else if (state.blanks[0] > manualFrom - 1) {
        state.problems.push('第 ' + manualFrom + '–' + state.blanks[0] + ' 行不能填（合计/小计/已填/公式/合并），' +
          '实际从第 ' + (state.blanks[0] + 1) + ' 行开始。');
      }
      // 手填的范围如果跑到合计公式之外，钱写进去合计不算——要说清楚，但照填
      state.outsideNote = '';
      if (inTotalRange && state.blanks.length) {
        var outside = state.blanks.filter(function (r) { return !inTotalRange(r); });
        if (outside.length) {
          var oFirst = outside[0] + 1, oLast = outside[outside.length - 1] + 1;
          var oText = '其中第 ' + oFirst + (oLast > oFirst ? '–' + oLast : '') + ' 行（共 ' +
            outside.length + ' 行）不在合计公式范围内，合计不会算上它们。';
          state.problems.push('注意：你指定的范围里，第 ' + oFirst + (oLast > oFirst ? '–' + oLast : '') +
            ' 行（共 ' + outside.length + ' 行）不在任何合计公式范围内。填进去合计不会算上这几行，请自己确认这样对不对。');
          // 把这句话带进宏和导出，别只留在浏览器里
          state.outsideNote = oText;
        }
      }
      // 手填时提一句「自动判断本来会给哪几行」，方便对照
      if (beforeAuto && beforeAuto.length) {
        state.problems.push('（自动判断会给第 ' + beforeAuto.map(function (r) { return r + 1; }).join('、') + ' 行）');
      }
    } else if (!state.rangeDirty && $('rowFrom') && $('rowTo')) {
      // 自动判断：把结果回填到框里当建议。用户改过就不覆盖，免得打字被吞
      $('rowFrom').value = state.blanks.length ? state.blanks[0] + 1 : '';
      $('rowTo').value = state.blanks.length ? state.blanks[state.blanks.length - 1] + 1 : '';
    }
    if (!useManual && group && group.title && group.title !== '（未分组）') {
      state.problems.push('往「' + group.title + '」这一组填（第 ' + (group.startRow + 1) + '–' + group.endRow +
        ' 行），一组填完不会串到下一组。要填别的组请在上面切换。');
    }
    if (group && group.uncovered && group.uncovered.length) {
      var uu = group.uncovered;
      state.problems.push('第 ' + (uu[0] + 1) + '–' + (uu[uu.length - 1] + 1) + ' 行（共 ' + uu.length +
        ' 行）是空的，但不在这个科目的合计公式范围内——填进去合计也不会算上。' +
        '要填这几行，请先在底稿里把合计公式的范围扩到它们。');
    }
    var opening = Core.parseOpening($('openBox') ? $('openBox').value : '');
    state.opening = opening.map;
    if (opening.bad.length) {
      state.problems.push('期初里有 ' + opening.bad.length + ' 行读不出（第 ' +
        opening.bad.map(function (b) { return b.line; }).join('、') +
        ' 行），应该是「客户名 + 金额」两列。');
    }
    var wsNow = state.tplWb.Sheets[state.sheetName];
    var signInfo = inferCloseSign(wsNow, state.detail, $('subject').value);
    state.closeSign = signInfo.sign;
    state.closeSignFrom = signInfo.from;
    var res = Core.planWrites(parties, state.blanks, state.detail, {
      noInsert: !!state.manualRange,
      closeSign: signInfo.sign,
      openCents: Object.keys(opening.map).length ? opening.map : null,
      canWrite: function (r, c) { return !isF(r, c); },
      isMergedSubordinate: function (r, c) { return isMergedSubordinate(merges, r, c); }
    });
    state.plan = res.plan;
    state.missing = res.missing || 0;
    state.insertAfter = res.insertAfter;
    state.problems = state.problems.concat(res.problems);
    // 两行一户的模板（明细区里有上下合并）：工具按一户一行填，填完得自己看第二行
    var tallMerge = merges.filter(function (m) {
      return m.e.r > m.s.r && m.e.r >= (state.blanks[0] === undefined ? 0 : state.blanks[0]);
    })[0];
    if (tallMerge && res.plan.length) {
      state.problems.push('明细区里有上下合并的单元格（第 ' + (tallMerge.s.r + 1) + '–' + (tallMerge.e.r + 1) +
        ' 行那种，通常是「一户占两行」的版式）。工具按一户一行填，填完请核对第二行是不是空的。');
    }
    renderAll();
  }

  /* ---------------- 渲染 ---------------- */

  function renderGroups() {
    var sel = $('groupSel');
    if (!sel) return;
    var groups = state.groups || [];
    sel.innerHTML = '';
    groups.forEach(function (g, i) {
      var opt = document.createElement('option');
      opt.value = String(i);
      opt.textContent = g.title + '（空 ' + g.blanks.length + ' 行）';
      sel.appendChild(opt);
    });
    sel.value = String(state.groupIndex || 0);
    sel.disabled = groups.length <= 1;
  }

  function renderStats() {
    if (!state.parties.length) { $('statBox').innerHTML = ''; return; }
    var debit = state.parties.reduce(function (s, p) { return s + p.debit; }, 0);
    var credit = state.parties.reduce(function (s, p) { return s + p.credit; }, 0);
    var html = '';
    html += '<div class="stat"><span class="k">科目</span><span class="v">' + esc($('subject').value) + '</span></div>';
    html += '<div class="stat"><span class="k">客户户数</span><span class="v">' + state.parties.length + ' 户</span></div>';
    html += '<div class="stat"><span class="k">借方合计</span><span class="v">' + money(debit) + '</span></div>';
    html += '<div class="stat"><span class="k">贷方合计</span><span class="v">' + money(credit) + '</span></div>';
    var dir = state.closeSign === -1 ? '期初 − 借 + 贷' : '期初 + 借 − 贷';
    var from = state.closeSignFrom === 'template' ? '照模板公式'
      : (state.closeSignFrom === 'code' ? '按科目性质'
        : (state.closeSignFrom === 'unknown' ? '共同类，请自己核' : '默认'));
    html += '<div class="stat"><span class="k">期末方向</span><span class="v">' + dir +
      '（' + from + '）</span></div>';
    if (state.closeSignFrom === 'unknown') {
      html += '<div class="note warn" style="margin-top:8px">科目 ' + esc($('subject').value) +
        ' 是共同类，借贷方向不固定，工具认不出方向，期末按「期初 + 借 − 贷」算。' +
        '期末列是公式时不受影响；不是公式的话请自己核一下这个数。</div>';
    }
    html += '<div class="stat"><span class="k">明细表空行</span><span class="v">' + state.blanks.length + ' 行</span></div>';
    $('statBox').innerHTML = html;
  }

  function renderPlan() {
    var box = $('planBody');
    if (!state.plan.length) {
      box.innerHTML = '';
      $('planPanel').classList.add('hidden');
      return;
    }
    var html = '';
    state.plan.forEach(function (p, i) {
      var open = 0, debit = 0, credit = 0, close = null;
      p.cells.forEach(function (c) {
        if (c.col === state.detail.cols.open) open = c.value;
        if (c.col === state.detail.cols.debit) debit = c.value;
        if (c.col === state.detail.cols.credit) credit = c.value;
        if (c.col === state.detail.cols.close) close = c.value;
      });
      // 期末列是公式时我们不写它，也就不该在预览里替它算一个数——
      // 往来科目有借有贷，算错了反而误导
      var closeCell = close === null
        ? '<span class="byFormula">公式算</span>'
        : num(close);
      html += '<tr>' +
        '<td>' + (i + 1) + '</td>' +
        '<td>' + (p.row + 1) + '</td>' +
        '<td>' + esc(p.party) + '</td>' +
        '<td class="num">' + num(open) + '</td>' +
        '<td class="num">' + num(debit) + '</td>' +
        '<td class="num">' + num(credit) + '</td>' +
        '<td class="num">' + closeCell + '</td>' +
        '</tr>';
    });
    box.innerHTML = html;
    $('planPanel').classList.remove('hidden');
  }
  function num(v) {
    if (typeof v !== 'number') return '';
    return v.toLocaleString('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }

  function renderAll() {
    var info = $('infoBox');
    var lines = [];
    if (state.error) lines.push('<div class="note bad">' + esc(state.error) + '</div>');
    state.problems.forEach(function (p) { lines.push('<div class="note warn">' + esc(p) + '</div>'); });
    renderMacroPreview();
    if (!state.error && state.detail && state.tplWb) {
      var where = state.blanks.length
        ? '可填空行 ' + state.blanks.length + ' 行（第 ' + (state.blanks[0] + 1) + ' 行起）'
        : '这个范围里没有能填的空行';
      lines.push('<div class="note">明细表「' + esc(state.sheetName) + '」：表头第 ' + (state.detail.headerRow + 1) +
        ' 行，' + where + '。填数时跳过公式格。</div>');
    }
    if (!state.tplWb) lines.push('<div class="note">先选底稿模板（带公式的那个 xlsx）。</div>');
    else if (!state.sheetName) lines.push('<div class="note bad">这个底稿里没找到明细表（表头要在前 60 行里，' +
      '并且有「项目名称 / 本期借方 / 本期贷方」这几列）。</div>');
    info.innerHTML = lines.join('');
    renderGroups();
    renderStats();
    renderPlan();
    refreshButtons();
  }

  function refreshButtons() {
    var ok = state.plan.length > 0;
    var needInsert = (state.missing || 0) > 0;
    $('genVba').disabled = !ok;
    $('genCsv').disabled = !ok;
    // 直接写 xlsx 没法插行：行数不够时只给宏和 CSV
    // 宏底稿（.xlsm）直接用 SheetJS 重写会把 VBA 弄丢，只能走宏
    $('genXlsx').disabled = !ok || needInsert || !!state.isMacroTemplate;
    $('genXlsx').title = needInsert
      ? '行数不够，需要插行，请用填充宏'
      : (state.isMacroTemplate ? '这是宏底稿，直接生成会丢掉 VBA，请用填充宏' : '');
  }

  /* ---------------- 导出 ---------------- */

  function buildMacroText() {
    if (!state.plan.length || !state.sheetName) return '';
    return Core.buildVBA(state.plan, state.sheetName, {
      missing: state.missing || 0,
      insertAfter: state.insertAfter,
      outsideNote: state.outsideNote || ''
    });
  }

  /**
   * 把宏的开头几行显示出来。粘贴进 VBE 的如果和这里不一样，
   * 说明模块里混了别的东西——这是用户唯一能自查的线索。
   */
  function renderMacroPreview() {
    var box = $('macroDetails');
    if (!box) return;
    var text = buildMacroText();
    if (!text) { box.classList.add('hidden'); return; }
    var lines = text.split(/\r?\n/).slice(0, 20);
    $('macroPreview').textContent = lines.join('\n') + '\n' +
      '…（共 ' + text.split(/\r?\n/).length + ' 行）';
    box.classList.remove('hidden');
  }

  function exportVba() {
    var vba = buildMacroText();
    download(new Blob([vba], { type: 'text/plain;charset=utf-8' }),
      '填充宏_' + state.sheetName + '.bas');
    $('genInfo').textContent = (state.missing || 0) > 0
      ? '已生成宏：会照最后一行复制插入 ' + state.missing + ' 行并填数。' +
        '发现可扩展的合计范围时，会先询问是否把新行计入。Alt+F11 → 插入模块 → 粘贴 → F5。'
      : '已生成宏：在 Excel 里 Alt+F11 → 插入模块 → 粘贴 → F5。公式不会被改动。';
  }

  function exportCsv() {
    var csv = '\ufeff' + Core.buildCsv(state.plan, state.detail);
    download(new Blob([csv], { type: 'text/csv;charset=utf-8' }),
      '明细行_' + state.sheetName + '.csv');
    $('genInfo').textContent = '已生成明细行 CSV，可以直接粘贴进底稿。';
  }

  function filledWorkbook(template, sheetName, plan) {
    var sheets = Object.assign({}, template.Sheets);
    var wb = Object.assign({}, template, { Sheets: sheets });
    // 每次从原模板生成，避免上一次导出留下的客户进入新文件。
    var ws = sheets[sheetName] = Object.assign({}, sheets[sheetName]);
    var isFormula = formulaChecker(ws);
    // 只写计划里的格；公式格已经在 planWrites 阶段排除
    plan.forEach(function (item) {
      item.cells.forEach(function (c) {
        var addr = XLSX.utils.encode_cell({ r: item.row, c: c.col });
        if (isFormula(item.row, c.col)) return;        // 双保险：公式格绝不覆盖
        ws[addr] = c.text
          ? { t: 's', v: String(c.value) }
          : { t: 'n', v: Number(c.value) };
      });
    });
    return wb;
  }

  function exportXlsx() {
    var wb = filledWorkbook(state.tplWb, state.sheetName, state.plan);
    XLSX.writeFile(wb, '已填充_' + (state.tplName || '底稿'));
    $('genInfo').textContent = '已生成填好的底稿。注意：这个方式可能丢掉部分格式，' +
      '要完全保真请用宏。' + (state.outsideNote ? ' ' + state.outsideNote : '');
  }

  function download(blob, name) {
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = name;
    document.body.appendChild(a);
    a.click();
    setTimeout(function () { document.body.removeChild(a); URL.revokeObjectURL(url); }, 0);
  }

  /* ---------------- 批量填充 ---------------- */

  var batch = { templates: [], balance: [], journal: [], journalWb: null, running: false };
  var excelToken = '';

  function setChoices(select, choices, placeholder, suggested) {
    select.innerHTML = '';
    [{ value: '', label: placeholder }].concat(choices).forEach(function (choice) {
      var option = document.createElement('option');
      option.value = choice.value;
      option.textContent = choice.label;
      select.appendChild(option);
    });
    select.value = choices.some(function (choice) { return choice.value === suggested; })
      ? suggested : (choices.length === 1 ? choices[0].value : '');
    select.disabled = !choices.length;
  }

  function sheetChoices(sheets) {
    return sheets.map(function (sheet, i) { return { value: String(i), label: sheet.name }; });
  }

  function balanceSheets(wb) {
    return wb.SheetNames.map(function (name) {
      var grid = sheetRows(wb, name);
      var parsed = Core.readBalance(grid.rows, grid.firstRow);
      return parsed && { name: name, parsed: parsed };
    }).filter(Boolean);
  }

  function activeBatchSheet(key) {
    return batch[key][$('batch' + (key === 'balance' ? 'Balance' : 'Journal') + 'Sheet').value];
  }

  function bindBatchSource(kind, key, listSheets, missingMessage) {
    var input = $('batch' + kind + 'File');
    var select = $('batch' + kind + 'Sheet');
    var info = $('batch' + kind + 'Info');
    var onSelection = key === 'balance' ? updateBatchSubjects : reviewBatch;
    var loadId = 0;
    input.addEventListener('change', function () {
      var id = ++loadId;
      var file = input.files && input.files[0];
      batch[key] = [];
      setChoices(select, [], '选择工作表');
      select.classList.add('hidden');
      info.textContent = file ? '正在读取 ' + file.name : '';
      onSelection();
      if (!file) return;
      readWorkbook(file).then(function (res) {
        if (id !== loadId) return;
        if (!res.ok) { info.textContent = '读取失败：' + res.error; return; }
        var sheets;
        try { sheets = listSheets(res.wb); }
        catch (e) { info.textContent = '无法解析工作表：' + e.message; return; }
        batch[key] = sheets;
        if (key === 'journal') batch.journalWb = res.wb;
        setChoices(select, sheetChoices(sheets), '选择工作表');
        if (sheets.length > 1) select.classList.remove('hidden');
        info.textContent = sheets.length === 1 ? '已读取「' + sheets[0].name + '」' :
          (sheets.length ? '找到 ' + sheets.length + ' 张表，请选同一期间、账套和币种的工作表。' : missingMessage);
        onSelection();
      });
    });
    select.addEventListener('change', function () {
      var sheet = batch[key][select.value];
      info.textContent = sheet ? '已读取「' + sheet.name + '」' : '请选择与另一张源表同期间、账套和币种的工作表。';
      onSelection();
    });
  }

  function batchSubjects() {
    var balance = activeBatchSheet('balance');
    if (!balance) return [];
    var names = Object.create(null);
    balance.parsed.records.forEach(function (r) {
      if (!names[r.code] || !r.party) names[r.code] = r.name || names[r.code] || '';
    });
    return Object.keys(names).sort().map(function (code) {
      return { value: code, name: names[code], label: code + (names[code] ? ' ' + names[code] : '') };
    });
  }

  function suggestBatchSubject(fileName, choices) {
    var stem = Core.norm(fileName.replace(/\.[^.]+$/, ''));
    var codes = stem.match(/\d+(?:[.\-_/]\d+)*/g) || [];
    var matches = choices.filter(function (choice) { return codes.indexOf(choice.value) >= 0; });
    if (!matches.length) {
      matches = choices.filter(function (choice) {
        var name = Core.norm(choice.name);
        return name.length > 1 && stem.indexOf(name) >= 0;
      });
    }
    return matches.length === 1 ? matches[0].value : '';
  }

  function updateBatchSubjects() {
    var choices = batchSubjects();
    batch.templates.forEach(function (item) {
      if (item.error) return;
      setChoices(item.subject, choices, '选择科目', suggestBatchSubject(item.name, choices));
      item.opening.value = '';
    });
    if ($('agingSubject')) {
      var prev = $('agingSubject').value;
      setChoices($('agingSubject'), choices, '选择往来科目', prev);
    }
    reviewBatch();
  }

  function batchCell(row, content, label) {
    var cell = document.createElement('td');
    if (label) cell.setAttribute('data-label', label);
    if (typeof content === 'string') cell.textContent = content;
    else cell.appendChild(content);
    row.appendChild(cell);
    return cell;
  }

  function selectBatchDetail(item) {
    var sheet = item.sheets[item.sheet.value];
    item.scan = sheet ? inspectDetail(item.wb.Sheets[sheet.name], sheet.det, sheet.rows, true) : null;
    var choices = [];
    if (item.scan) item.scan.groups.forEach(function (group, i) {
      if (group.blanks.length) choices.push({ value: String(i), label: group.title + ' · ' + group.blanks.length + ' 行' });
    });
    setChoices(item.group, choices, '选择分组');
  }

  function addSheetCheckboxes(list, wb) {
    var tabs = wb.Workbook && wb.Workbook.Sheets || [];
    var checks = [];
    wb.SheetNames.forEach(function (name) {
      var tab = tabs.find(function (item) { return item.name === name; });
      if (tab && tab.Hidden === 2) return;
      var label = document.createElement('label'), check = document.createElement('input');
      var text = document.createElement('span');
      check.type = 'checkbox';
      check.value = name;
      check.checked = !tab || !tab.Hidden;
      text.textContent = name;
      label.appendChild(check);
      label.appendChild(text);
      list.appendChild(label);
      checks.push(check);
    });
    return checks;
  }

  function renderBatchTemplates() {
    $('batchRows').innerHTML = '';
    if (batch.templates.length) $('batchTable').classList.remove('hidden');
    else $('batchTable').classList.add('hidden');
    batch.templates.forEach(function (item) {
      var tr = document.createElement('tr');
      var templateCell = batchCell(tr, item.name);
      if (item.error) {
        batchCell(tr, '');
        batchCell(tr, '');
        batchCell(tr, '');
      } else {
        var picker = document.createElement('details'), summary = document.createElement('summary');
        var list = document.createElement('div');
        picker.classList.add('batchSheetPicker');
        list.classList.add('auditSheets');
        summary.textContent = '选择导出工作表';
        picker.appendChild(summary);
        picker.appendChild(list);
        templateCell.appendChild(picker);
        item.sheetChecks = addSheetCheckboxes(list,item.wb);
        item.sheetChecks.forEach(function (check) {
          check.addEventListener('change', function () { item.sheetSelectionChanged = true; reviewBatch(); });
        });
        item.subject = document.createElement('select');
        item.subject.setAttribute('aria-label', item.name + ' 科目');
        item.sheet = document.createElement('select');
        item.sheet.setAttribute('aria-label', item.name + ' 明细工作表');
        item.group = document.createElement('select');
        item.group.setAttribute('aria-label', item.name + ' 明细分组');
        item.opening = document.createElement('textarea');
        item.opening.rows = 2;
        item.opening.placeholder = '客户名称 + 金额';
        item.opening.setAttribute('aria-label', item.name + ' 客户期初补录');
        batchCell(tr, item.subject, '科目');
        batchCell(tr, item.sheet, '明细表 / 分组').appendChild(item.group);
        batchCell(tr, item.opening, '客户期初补录');
        setChoices(item.sheet, sheetChoices(item.sheets), '选择明细表');
        selectBatchDetail(item);
        item.subject.addEventListener('change', function () {
          item.opening.value = '';
          reviewBatch();
        });
        item.sheet.addEventListener('change', function () { selectBatchDetail(item); reviewBatch(); });
        item.group.addEventListener('change', reviewBatch);
        item.opening.addEventListener('input', reviewBatch);
      }
      item.status = batchCell(tr, '', '处理状态');
      $('batchRows').appendChild(tr);
    });
    updateBatchSubjects();
  }

  function batchPlan(item, balance, journal) {
    if (item.error) return { message: item.error };
    if (!balance || !journal) return { message: '等待选择科目余额表和序时账。' };
    var code = item.subject.value;
    if (!code) return { message: '请选择科目。' };
    var sheet = item.sheets[item.sheet.value];
    if (!sheet) return { message: '请选择明细工作表。' };
    var show = [], hide = [];
    if (item.sheetSelectionChanged) {
      item.sheetChecks.forEach(function (check) { (check.checked ? show : hide).push(check.value); });
      if (!show.length) return { message: '请至少勾选一张导出工作表。' };
    }
    var scan = item.scan;
    var group = scan.groups[item.group.value];
    if (!group) return { message: item.group.disabled ? '所选明细表没有可填空行。' : '请选择分组。' };
    var ws = item.wb.Sheets[sheet.name];
    if (!scan.inTotalRange) return { message: '无法确认模板的合计范围，请在单份模式核对行号。' };
    var sign = inferCloseSign(ws, sheet.det, code);
    if (sign.from === 'unknown' || sign.from === 'default') {
      return { message: '无法确认期末借贷方向，请核对模板公式或按单份处理。' };
    }
    var account = Core.prepareBatchAccount(journal.parsed.records, balance.parsed.records, code, sign.sign, item.opening.value);
    if (account.error) return { message: account.error };
    if (!account.parties.length) return { message: '该科目本期没有待填的客户明细。' };
    var existing = Object.create(null);
    sheet.rows.forEach(function (row, r) {
      if (r <= sheet.det.headerRow || !row || !scan.inTotalRange(r)) return;
      existing[Core.cleanParty(row[sheet.det.cols.name])] = true;
    });
    if (account.parties.some(function (p) { return existing[p.party]; })) {
      return { message: '模板明细里已有同名客户或供应商，请选用空白模板，避免重复填入。' };
    }
    if (sheet.det.cols.open < 0 && Object.keys(account.openCents).some(function (name) { return account.openCents[name] !== 0; })) {
      return { message: '模板缺期初列，但该科目有客户期初余额。' };
    }
    var blanks = group.blanks.filter(function (r) { return !rowOccupied(ws, scan.ranges, r, sheet.det); });
    if (!blanks.length || (blanks.length < account.parties.length && !excelToken)) {
      return { message: '可填 ' + blanks.length + ' 行，需要 ' + account.parties.length + ' 行。请扩展模板或用单份填充宏。' };
    }
    var plan = Core.planWrites(account.parties, blanks, sheet.det, {
      noInsert: !excelToken, closeSign: sign.sign, openCents: account.openCents,
      canWrite: function (r, c) { return !scan.isFormula(r, c); },
      isMergedSubordinate: function (r, c) { return isMergedSubordinate(scan.merges, r, c); }
    });
    if (plan.plan.length !== account.parties.length) {
      return { message: plan.problems[0] || '模板部分目标行不能填写。' };
    }
    var additions = plan.missing ? ' · 自动插 ' + plan.missing + ' 行' : '';
    var boundaries = plan.missing ? insertionBoundaries(scan.totals, plan.insertAfter, plan.missing) : [];
    return { sheet: sheet.name, group: group.title, plan: plan.plan, insertCount: plan.missing,
      insertRow: plan.insertAfter + 1, boundaries: boundaries, additions: additions,
      show: show, hide: hide, message: '可生成 · ' + plan.plan.length + ' 户' + additions };
  }

  function insertionBoundaries(totals, source, count) {
    // 原范围从插入点开始时，Excel 会平移整段，须让它往回包含新行。
    return totals.filter(function (total) {
      return total.top === source && XLSX.utils.decode_cell(total.addr).r !== source;
    }).map(function (total) {
      var target = XLSX.utils.decode_cell(total.addr);
      if (target.r >= source) target.r += count;
      var shifted = function (ref) {
        return ref.replace(/\d+$/, function (row) { return String(Number(row) + count); });
      };
      var first = shifted(total.first), last = total.last ? shifted(total.last) : first;
      return {
        address: XLSX.utils.encode_cell(target),
        expected: total.last ? first + ':' + last : first,
        replacement: total.reversed ? first + ':' + total.last : total.first + ':' + last
      };
    });
  }

  function reviewBatch() {
    var balance = activeBatchSheet('balance'), journal = activeBatchSheet('journal');
    var ready = 0;
    batch.templates.forEach(function (item) {
      item.result = batchPlan(item, balance, journal);
      item.status.textContent = item.result.message;
      if (item.result.plan) {
        ready++;
        item.status.classList.add('batchReady');
        item.status.classList.remove('batchPending');
      } else {
        item.status.classList.add('batchPending');
        item.status.classList.remove('batchReady');
      }
    });
    $('genBatch').disabled = !ready || batch.running;
    $('batchSummary').textContent = batch.templates.length
      ? ready + ' 份可生成，' + (batch.templates.length - ready) + ' 份待处理。' : '';
  }

  function excelRequest(route, job) {
    return new Promise(function (resolve, reject) {
      var xhr = new XMLHttpRequest();
      xhr.open('POST', route);
      xhr.responseType = 'arraybuffer';
      xhr.setRequestHeader('X-Excel-Token', excelToken);
      xhr.setRequestHeader('Content-Type', 'application/json');
      xhr.onload = function () {
        if (xhr.status === 200) resolve(new Uint8Array(xhr.response));
        else reject(new Error(new TextDecoder('utf-8').decode(xhr.response)));
      };
      xhr.onerror = function () { reject(new Error('无法连接本机 Excel 模式，请重新启动。')); };
      xhr.send(JSON.stringify(job));
    });
  }

  function excelJsonRequest(route, job) {
    return new Promise(function (resolve, reject) {
      var xhr = new XMLHttpRequest();
      xhr.open('POST', route);
      xhr.responseType = 'text';
      xhr.setRequestHeader('X-Excel-Token', excelToken);
      xhr.setRequestHeader('Content-Type', 'application/json');
      xhr.onload = function () {
        if (xhr.status === 200) {
          try { resolve(JSON.parse(xhr.responseText || '{}')); }
          catch (e) { reject(new Error('无法解析本机 Excel 批量响应。')); }
        } else {
          var err = new Error(xhr.responseText || ('Excel 服务返回错误：' + xhr.status));
          err.status = xhr.status;
          reject(err);
        }
      };
      xhr.onerror = function () { reject(new Error('无法连接本机 Excel 模式，请重新启动。')); };
      xhr.send(JSON.stringify(job));
    });
  }

  function decodeBase64Bytes(b64) {
    var bin = atob(b64 || '');
    var out = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }

  function buildExcelJob(file, result) {
    var job = result.jobs ? { sheets: result.jobs, hide: result.hide, show: result.show } : {
      sheet: result.sheet, plan: result.plan, insertRow: result.insertRow,
      insertCount: result.insertCount, boundaries: result.boundaries, hide: result.hide, show: result.show
    };
    return new Promise(function (resolve, reject) {
      var reader = new FileReader();
      reader.onload = function () {
        job.extension = /\.xlsm$/i.test(file.name) ? 'xlsm' : 'xlsx';
        job.template = reader.result.slice(reader.result.indexOf(',') + 1);
        resolve(job);
      };
      reader.onerror = function () { reject(new Error('读取原始模板失败。')); };
      reader.readAsDataURL(file);
    });
  }

  function fillWithExcel(file, result) {
    return buildExcelJob(file, result).then(function (job) {
      return excelRequest('/excel/fill', job);
    });
  }

  function fillBatchWithExcel(readyJobs) {
    return Promise.all(readyJobs.map(function (job, idx) {
      return buildExcelJob(job.item.file, job.result).then(function (payload) {
        payload.id = idx;
        return payload;
      });
    })).then(function (payloads) {
      return excelJsonRequest('/excel/fill-batch', { jobs: payloads }).then(function (resp) {
        if (!resp || !Array.isArray(resp.results)) {
          throw new Error('本机 Excel 批量响应格式无效。');
        }
        return resp.results;
      });
    });
  }

  function importSapEd(base, journal, inputBooks, company, year, settings, status) {
    function tables(book) {
      return book.wb.SheetNames.map(function (name) { return sheetRows(book.wb,name).rows; });
    }
    var data = window.WpSapEd.sourceData({
      controls: tables(inputBooks[0]), customers: tables(inputBooks[1]), ledger: tables(journal),
      groups: inputBooks[2] ? tables(inputBooks[2]) : null
    },company,year);
    var initial = window.WpSapEd.plan(base.wb,data);
    status.textContent = '三份原始数据已对上。Excel 正在按组填表并复算…';
    if (!settings.visibleSheets && !settings.baseline) settings.baseline = base.wb;
    settings.sapAging = true;
    var insertions = initial.jobs.filter(function (job) { return job.insertCount; });
    var template = insertions.length ? base.file.arrayBuffer().then(function (bytes) {
      var expanded = window.WpEdRows.expand(bytes,base.wb,insertions);
      return new File([expanded],base.file.name);
    }) : Promise.resolve(base.file);
    return template.then(function (file) {
      return fillWithExcel(file,{jobs:initial.jobs.filter(function (job) { return !job.insertCount; })});
    }).then(function (bytes) {
      var filled = new File([bytes],base.file.name);
      return readWorkbook(filled).then(function (res) {
        if (!res.ok) throw new Error(res.error);
        var age = window.WpSapEd.finish(res.wb,data,initial);
        var turnover = data.totals[1] > 0 || data.totals[2] > 0;
        var result = window.WpAudit.supplement(res.wb,turnover ? data.ledger : null,settings);
        result.jobs = age.concat(result.jobs);
        var complete = data.parties.filter(function (p) { return p.age; }).length;
        var summary = '已核对并填入 ' + data.parties.length + ' 户，' + complete + ' 户已计算账龄' +
          (complete < data.parties.length ? '，' + (data.parties.length-complete) + ' 户账龄待核' : '');
        status.textContent = '分户金额已复算。Excel 正在保存底稿…';
        return fillWithExcel(filled,result).then(function (output) {
          return readWorkbook(new File([output],base.file.name)).then(function (verified) {
            if (!verified.ok) throw new Error(verified.error);
            window.WpSapEd.checkExport(verified.wb,data,initial,settings.finalize);
            return {bytes:output,summary:[summary,result.summary].filter(Boolean).join('。')};
          });
        });
      });
    });
  }

  function bindAudit() {
    var input = $('auditBook'), source = $('auditLedger'), button = $('genAudit'), status = $('auditStatus');
    if (!excelToken) {
      status.textContent = '请通过 Start-Excel-Mode.cmd 启动后使用。';
      return;
    }
    var active;
    var busy = false;
    var picker = $('auditSheetPicker'), sheetList = $('auditSheets');
    var selectionChanged = false, checks = [];
    sheetList.addEventListener('change', function () {
      selectionChanged = true;
      if (status.textContent === '请至少勾选一张工作表。') status.textContent = '';
    });
    var fields = [['auditPreparer','C4'],['auditPrepared','C5'],['auditReviewer','F4'],['auditReviewed','F5']];
    input.addEventListener('change', function () {
      var file = input.files && input.files[0];
      active = null;
      selectionChanged = false;
      picker.classList.add('hidden');
      sheetList.textContent = '';
      button.disabled = true;
      source.disabled = false;
      $('auditVouchers').disabled = false;
      $('auditFileInfo').textContent = '';
      status.textContent = '';
      fields.forEach(function (field) { $(field[0]).value = ''; });
      if (!file) return;
      readWorkbook(file).then(function (res) {
        if (!input.files || file !== input.files[0]) return;
        if (!res.ok || !res.wb.Sheets['目录']) {
          status.textContent = res.ok ? '没有识别到目录页。' : res.error;
          return;
        }
        active = { file: file, wb: res.wb };
        checks = addSheetCheckboxes(sheetList,res.wb);
        picker.classList.remove('hidden');
        var procedure = res.wb.Sheets['实际执行程序表'];
        $('auditProcedures').checked = !(procedure && procedure.B14 && procedure.B14.v);
        var detail = res.wb.Sheets['应收账款细节测试'];
        var hasSamples = !!(detail && detail.B6 && detail.B6.v);
        if (hasSamples) {
          source.value = '';
          source.disabled = true;
          $('auditVouchers').value = '';
          $('auditVouchers').disabled = true;
        }
        fields.forEach(function (field) {
          var cell = res.wb.Sheets['目录'][field[1]];
          var current = Core.str(cell && cell.v);
          if (/ed$/.test(field[0])) {
            current = current.replace(/^(\d{4})[/-](\d{1,2})[/-](\d{1,2})$/, function (_, y, m, d) {
              return y + '-' + ('0'+m).slice(-2) + '-' + ('0'+d).slice(-2);
            });
          }
          $(field[0]).value = current;
        });
        $('auditFileInfo').textContent = '已读取 ' + file.name + (hasSamples ? '。细节测试已有内容，可以单独应用登记信息。' : '');
        button.disabled = busy;
      });
    });
    button.addEventListener('click', function () {
      if (!active || busy) return;
      var base = active, file = source.files && source.files[0];
      var sapFiles = ['sapControl','sapCustomers','sapGroups'].map(function (id) {
        var files = $(id).files;
        return files && files[0];
      });
      var sapMode = sapFiles.some(Boolean), company = $('sapCompany').value, year = $('sapYear').value;
      if (sapMode && (!sapFiles[0] || !sapFiles[1] || !file)) {
        status.textContent = 'SAP 导入需要同一年度的科目余额表、客户往来余额表和序时账。';
        return;
      }
      var settings = { preparer: $('auditPreparer').value, prepared: $('auditPrepared').value,
        reviewer: $('auditReviewer').value, reviewed: $('auditReviewed').value,
        procedures: $('auditProcedures').checked, vouchers: $('auditVouchers').value, finalize: $('auditFinalize').checked };
      if (selectionChanged) {
        settings.visibleSheets = checks.filter(function (check) { return check.checked; }).map(function (check) { return check.value; });
        if (!settings.visibleSheets.length) { status.textContent = '请至少勾选一张工作表。'; return; }
      }
      busy = true;
      button.disabled = true;
      status.textContent = '正在核对底稿与凭证…';
      var baseline = !selectionChanged && $('auditBaseline').files && $('auditBaseline').files[0];
      Promise.all([file ? readWorkbook(file, false) : Promise.resolve(null),
        baseline ? readWorkbook(baseline) : Promise.resolve(null)].concat(sapMode ? sapFiles.map(function (f) {
          return f ? readWorkbook(f,false) : Promise.resolve(null);
        }) : [])).then(function (sources) {
        var res = sources[0], original = sources[1];
        var invalid = sources.find(function (input) { return input && !input.ok; });
        if (invalid) throw new Error(invalid.error);
        if (original) settings.baseline = original.wb;
        if (sapMode) {
          return importSapEd(base,res,sources.slice(2),company,year,settings,status).then(function (result) {
            download(new Blob([result.bytes],{type:'application/octet-stream'}),'已生成_'+base.file.name);
            status.textContent = result.summary+'。已下载。';
          });
        }
        var rows = null;
        if (res) {
          res.wb.SheetNames.some(function (n) {
            var grid = sheetRows(res.wb,n).rows;
            if (!grid.slice(0,12).some(function (r) { return r && r.indexOf('凭证行号') >= 0 && r.indexOf('过账日期') >= 0; })) return false;
            rows = grid;
            return true;
          });
          if (!rows) throw new Error('序时账没有找到包含凭证行号和过账日期的明细表。');
        }
        var result = window.WpAudit.supplement(base.wb,rows,settings);
        if (!result.jobs.length && !result.hide.length && !result.show.length) {
          status.textContent = result.summary || '没有待应用的内容。';
          return;
        }
        status.textContent = 'Excel 正在保存底稿副本…';
        return fillWithExcel(base.file,result).then(function (bytes) {
          download(new Blob([bytes], { type: 'application/octet-stream' }), '已补充_' + base.file.name);
          status.textContent = result.summary + '。已下载。';
        });
      }).catch(function (error) { status.textContent = error.message; }).then(function () {
        busy = false;
        button.disabled = !active;
      });
    });
  }

  function exportBatch() {
    reviewBatch();
    if ($('genBatch').disabled) return;
    var zip = XLSX.CFB.utils.cfb_new();
    var manifest = [['原模板', '科目代码', '明细工作表', '分组', '生成文件', '状态']];
    var addWorkbook = function (file, workbook) {
      var bytes = XLSX.write(workbook, { type: 'array', bookType: 'xlsx', compression: true });
      XLSX.CFB.utils.cfb_add(zip, file, new Uint8Array(bytes));
    };
    var jobs = batch.templates.map(function (item, i) {
      var code = item.subject ? item.subject.value : '';
      return { item: item, result: item.result, code: code,
        file: (i + 1) + '-' + code.replace(/[^a-z\d.-]/gi, '-') + (/\.xlsm$/i.test(item.name) ? '.xlsm' : '.xlsx') };
    });
    var exported = 0;
    var record = function (job, error) {
      var result = job.result, file = '', message = result.message;
      if (result.plan && !error) {
        file = job.file;
        exported++;
        message = '已生成 · ' + result.plan.length + ' 户' + (result.additions || '');
      } else if (error) message = '导出失败：' + error.message;
      job.item.status.textContent = message;
      manifest.push([job.item.name, job.code, result.sheet || '', result.group || '', file, message]);
    };
    var complete = function () {
      batch.running = false;
      $('genBatch').disabled = !batch.templates.some(function (item) { return !!item.result.plan; });
      if (!exported) {
        $('batchSummary').textContent = '生成失败，请查看各模板的处理状态。';
        return;
      }
      var index = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(index, XLSX.utils.aoa_to_sheet(manifest), '生成清单');
      try {
        addWorkbook('index.xlsx', index);
        var bytes = XLSX.CFB.write(zip, { type: 'array', fileType: 'zip' });
        download(new Blob([bytes], { type: 'application/zip' }), '已填充底稿.zip');
        $('batchSummary').textContent = '已生成 ' + exported + ' 份底稿，' +
          (jobs.length - exported) + ' 份待处理。ZIP 内的 index.xlsx 对应原模板和处理状态。';
      } catch (e) {
        $('batchSummary').textContent = '无法生成 ZIP：' + e.message;
      }
    };
    if (excelToken) {
      batch.running = true;
      $('genBatch').disabled = true;
      var readyJobs = jobs.filter(function (job) { return !!job.result.plan; });
      var runSequential = function () {
        return jobs.reduce(function (ready, job) {
          return ready.then(function () {
            if (!job.result.plan) { record(job); return; }
            $('batchSummary').textContent = 'Excel 正在填写 ' + job.item.name + '…';
            return fillWithExcel(job.item.file, job.result).then(function (bytes) {
              XLSX.CFB.utils.cfb_add(zip, job.file, bytes);
              record(job);
            }).catch(function (error) { record(job, error); });
          });
        }, Promise.resolve());
      };
      if (readyJobs.length > 1) {
        $('batchSummary').textContent = 'Excel 正在批量填写 ' + readyJobs.length + ' 份模板…';
        fillBatchWithExcel(readyJobs).then(function (results) {
          var byIdx = Object.create(null);
          results.forEach(function (entry) { byIdx[entry.index] = entry; });
          var readyPos = 0;
          jobs.forEach(function (job) {
            if (!job.result.plan) { record(job); return; }
            var entry = byIdx[readyPos++];
            if (!entry || !entry.ok || !entry.data) {
              record(job, new Error((entry && entry.error) || '批量返回缺少文件数据。'));
              return;
            }
            try {
              XLSX.CFB.utils.cfb_add(zip, job.file, decodeBase64Bytes(entry.data));
              record(job);
            } catch (err) { record(job, err); }
          });
        }).catch(function (error) {
          if (error && error.status === 404) return runSequential();
          jobs.forEach(function (job) { record(job, job.result.plan ? error : null); });
        }).then(complete);
      } else {
        runSequential().then(complete);
      }
    } else {
      jobs.forEach(function (job) {
        try {
          if (job.result.plan) {
            var wb = filledWorkbook(job.item.wb, job.result.sheet, job.result.plan);
            if (job.result.show.length) {
              wb.Workbook = Object.assign({}, wb.Workbook, {
                Sheets: wb.SheetNames.map(function (name, i) {
                  var tab = wb.Workbook && wb.Workbook.Sheets && wb.Workbook.Sheets[i];
                  var hidden = tab && tab.Hidden === 2 ? 2 : Number(job.result.hide.indexOf(name) >= 0);
                  return Object.assign({}, tab, { Hidden: hidden });
                })
              });
            }
            addWorkbook(job.file, wb);
          }
          record(job);
        } catch (e) { record(job, e); }
      });
      complete();
    }
  }

  function bindBatch() {
    excelToken = $('excelLocalToken').getAttribute('content') || '';
    if (excelToken) {
      $('batchExportMode').textContent = 'Excel 保真模式已开启。Excel 在原模板副本上填数，空行不足时自动插行。';
      var stop = $('stopExcelMode');
      stop.classList.remove('hidden');
      stop.addEventListener('click', function () {
        if (batch.running) return;
        excelRequest('/excel/stop', {}).then(function () {
          stop.classList.add('hidden');
          $('genBatch').disabled = true;
          $('batchExportMode').textContent = '本机服务已关闭。再次使用时，请双击 Start-Excel-Mode.cmd。';
        }).catch(function (e) { $('batchExportMode').textContent = e.message; });
      });
    }
    bindBatchSource('Balance', 'balance', balanceSheets, '未识别科目余额表，请核对科目代码和期初余额列。');
    bindBatchSource('Journal', 'journal', function (wb) {
      return listJournalSheets(wb).filter(function (sheet) { return sheet.header.cols.date >= 0; });
    }, '未识别序时账，请核对日期、科目代码、借方和贷方列。');
    var loadId = 0;
    $('batchTemplates').addEventListener('change', function () {
      var id = ++loadId;
      var files = Array.prototype.slice.call(this.files);
      batch.templates = [];
      renderBatchTemplates();
      $('batchTemplateInfo').textContent = files.length ? '正在读取 ' + files.length + ' 份模板…' : '可一次选中多份工作簿。';
      Promise.all(files.map(function (file) {
        if (!/\.xlsx$/i.test(file.name) && !(excelToken && /\.xlsm$/i.test(file.name))) {
          return { name: file.name, error: '批量生成支持 XLSX；保留 VBA 请用单份填充宏。' };
        }
        return readWorkbook(file).then(function (res) {
          var item = { name: file.name, wb: res.wb, file: file };
          if (!res.ok) { item.error = '读取失败：' + res.error; return item; }
          try {
            item.sheets = listDetailSheets(res.wb);
            if (!item.sheets.length) item.error = '未识别往来明细表，请检查项目名称和金额列。';
          } catch (e) { item.error = '无法解析模板：' + e.message; }
          return item;
        });
      })).then(function (items) {
        if (id !== loadId) return;
        batch.templates = items;
        renderBatchTemplates();
        if (items.length) $('batchTemplateInfo').textContent = '已选择 ' + items.length + ' 份模板。';
      });
    });
    $('genBatch').addEventListener('click', exportBatch);
  }

  /* ---------------- 损益类底稿自动填制 ---------------- */

  var EXPENSE_STORAGE_KEY = 'wp_expense_overrides_v1';
  var expense = {
    cur: null,
    prior: null,
    balanceRecords: null,
    templates: [],
    overrides: Object.create(null),
    running: false
  };

  function loadExpenseOverrides() {
    var map = Object.create(null);
    try {
      if (typeof window.localStorage !== 'undefined' && window.localStorage) {
        var raw = window.localStorage.getItem(EXPENSE_STORAGE_KEY);
        if (raw) {
          var obj = JSON.parse(raw);
          if (obj && typeof obj === 'object') {
            Object.keys(obj).forEach(function (k) { map[k] = obj[k]; });
          }
        }
      }
    } catch (e) {}
    return map;
  }

  function saveExpenseOverrides(map) {
    try {
      if (typeof window.localStorage !== 'undefined' && window.localStorage) {
        window.localStorage.setItem(EXPENSE_STORAGE_KEY, JSON.stringify(map));
      }
    } catch (e) {}
  }

  function pickBestJournalFile(files) {
    var Exp = window.ExpenseCore;
    return Promise.all(files.map(function (file) {
      return readWorkbook(file, false).then(function (res) {
        if (!res.ok) return { file: file, ok: false, error: res.error };
        var picked = Exp.pickJournalSheet(res.wb, XLSX);
        if (!picked) return { file: file, ok: false, error: '未识别到序时账表头' };
        return { file: file, ok: true, wb: res.wb, picked: picked };
      });
    })).then(function (list) {
      var valid = list.filter(function (x) { return x.ok; });
      if (!valid.length) return { ok: false, error: list[0] ? list[0].error : '未读取到有效文件' };
      valid.sort(function (a, b) { return b.picked.parsed.records.length - a.picked.parsed.records.length; });
      return { ok: true, best: valid[0], count: valid.length };
    });
  }

  function expenseTocSettings() {
    return {
      company: $('expCompany') ? $('expCompany').value : '',
      periodEnd: $('expPeriodEnd') ? $('expPeriodEnd').value : '',
      preparer: $('expPreparer') ? $('expPreparer').value : '',
      reviewer: $('expReviewer') ? $('expReviewer').value : '',
      preparedDate: $('expPreparedDate') ? $('expPreparedDate').value : '',
      reviewedDate: $('expReviewedDate') ? $('expReviewedDate').value : ''
    };
  }

  function recomputeExpense() {
    var Exp = window.ExpenseCore;
    if (!Exp || !$('expMappingBody')) return;

    var curRecs = expense.cur ? expense.cur.picked.parsed.records : [];
    var priorRecs = expense.prior ? expense.prior.picked.parsed.records : [];
    var curBySubj = Object.create(null);
    var priorBySubj = Object.create(null);
    var allMappingRows = [];

    Exp.SUBJECT_ORDER.forEach(function (code) {
      curBySubj[code] = expense.cur ? Exp.aggregateByItem(curRecs, code) : null;
      priorBySubj[code] = expense.prior ? Exp.aggregateByItem(priorRecs, code) : null;
      var mapped = Exp.mapAggregatedItems(curBySubj[code], priorBySubj[code], code, expense.overrides);
      allMappingRows = allMappingRows.concat(mapped.mappingRows);
    });

    // 渲染归属核对表
    var mapBody = $('expMappingBody');
    mapBody.innerHTML = '';
    if (allMappingRows.length) $('expMappingWrap').classList.remove('hidden');
    else $('expMappingWrap').classList.add('hidden');

    allMappingRows.forEach(function (row) {
      var tr = document.createElement('tr');
      var subj = Exp.SUBJECTS[row.prefix];
      batchCell(tr, subj.file + ' ' + subj.name);
      batchCell(tr, row.item + (row.sub ? '\\' + row.sub : (row.subs && row.subs.length ? '（子目：' + row.subs.slice(0, 2).join('/') + '）' : '')));
      batchCell(tr, row.sampleSummary ? row.sampleSummary.slice(0, 26) : '');
      var curTd = batchCell(tr, row.curTotal ? Exp.moneyText(row.curTotal) : '');
      curTd.classList.add('num');
      var priorTd = batchCell(tr, row.priorTotal ? Exp.moneyText(row.priorTotal) : '');
      priorTd.classList.add('num');

      var sel = document.createElement('select');
      sel.setAttribute('aria-label', subj.name + ' ' + row.item + ' 归属项目');
      var options = subj.standardLabels.slice();
      if (options.indexOf(row.label) < 0) options.unshift(row.label);
      options.forEach(function (lbl) {
        var opt = document.createElement('option');
        opt.value = lbl;
        opt.textContent = lbl;
        sel.appendChild(opt);
      });
      sel.value = row.label;
      sel.addEventListener('change', function () {
        expense.overrides[row.key] = sel.value;
        saveExpenseOverrides(expense.overrides);
        recomputeExpense();
      });
      batchCell(tr, sel);

      var statusText = row.confidence === 'low' ? ('待确认：' + row.reason) : (row.overridden ? '已人工指定' : (row.reason || '已匹配'));
      var stTd = batchCell(tr, statusText);
      stTd.classList.add(row.confidence === 'low' ? 'batchPending' : 'batchReady');
      mapBody.appendChild(tr);
    });

    // 为每份模板计算写入计划并渲染预览
    var tplBody = $('expTemplateBody');
    tplBody.innerHTML = '';
    if (expense.templates.length) $('expTemplateWrap').classList.remove('hidden');
    else $('expTemplateWrap').classList.add('hidden');

    var toc = expenseTocSettings();
    var readyCount = 0;
    var unconfirmedCount = allMappingRows.filter(function (r) { return r.confidence === 'low'; }).length;

    expense.templates.forEach(function (item) {
      var tr = document.createElement('tr');
      batchCell(tr, item.name);
      if (item.error) {
        item.plan = null;
        batchCell(tr, '未识别');
        batchCell(tr, '—');
        var errTd = batchCell(tr, item.error);
        errTd.classList.add('expBad');
        tplBody.appendChild(tr);
        return;
      }
      var subj = Exp.SUBJECTS[item.subjectCode];
      batchCell(tr, subj.file + ' ' + subj.name + '（' + item.subjectCode + '）');
      if (!expense.cur) {
        item.plan = null;
        batchCell(tr, '等待本期序时账');
        batchCell(tr, '请先上传本期序时账。');
        tplBody.appendChild(tr);
        return;
      }
      var plan = Exp.buildExpenseWritePlan(item.wb, XLSX, item.subjectCode, curBySubj[item.subjectCode], priorBySubj[item.subjectCode], {
        toc: toc,
        overrides: expense.overrides,
        balanceRecords: expense.balanceRecords
      });
      item.plan = plan;
      if (plan.error) {
        batchCell(tr, '0');
        var pErr = batchCell(tr, plan.error);
        pErr.classList.add('expBad');
        tplBody.appendChild(tr);
        return;
      }
      if (plan.jobs.length) readyCount++;

      // 写入格数 + 折叠清单
      var cellBox = document.createElement('div');
      var countText = document.createElement('div');
      countText.textContent = plan.preview.length + ' 格' + (plan.closingSkippedCur ? '（已剔除 ' + plan.closingSkippedCur + ' 条结转）' : '');
      cellBox.appendChild(countText);
      if (plan.preview.length) {
        var det = document.createElement('details');
        var sum = document.createElement('summary');
        sum.textContent = '查看将写入的格子';
        var pre = document.createElement('pre');
        pre.classList.add('expCellList');
        pre.textContent = plan.preview.map(function (p) {
          return p.sheet + '!' + p.addr + ' = ' + p.value + (p.prev ? '（原：' + p.prev + '）' : '');
        }).join('\n');
        det.appendChild(sum);
        det.appendChild(pre);
        cellBox.appendChild(det);
      }
      batchCell(tr, cellBox);

      // 自检与告警
      var infoBox = document.createElement('div');
      plan.checks.forEach(function (chk) {
        var div = document.createElement('div');
        div.textContent = (chk.ok ? '✓ ' : '✗ ') + chk.label + '：' + chk.detail;
        div.classList.add(chk.ok ? 'expOk' : 'expBad');
        infoBox.appendChild(div);
      });
      plan.warnings.forEach(function (w) {
        var wdiv = document.createElement('div');
        wdiv.textContent = '⚠ ' + w;
        wdiv.classList.add('expWarn');
        infoBox.appendChild(wdiv);
      });
      if (!plan.jobs.length && !plan.warnings.length) {
        var idle = document.createElement('div');
        idle.textContent = '无待写入变更（本期/上期无该科目发生额或与底稿一致）。';
        idle.classList.add('hint');
        infoBox.appendChild(idle);
      }
      batchCell(tr, infoBox);
      tplBody.appendChild(tr);
    });

    $('genExpense').disabled = !readyCount || expense.running;
    if (expense.templates.length) {
      $('expSummary').textContent = readyCount + ' 份可生成' +
        (unconfirmedCount ? '（另有 ' + unconfirmedCount + ' 项待确认归属，建议先在上方核对）' : '') + '。';
    } else {
      $('expSummary').textContent = '';
    }
  }

  function exportExpense() {
    recomputeExpense();
    if ($('genExpense').disabled) return;
    if (!excelToken) {
      $('expSummary').textContent = '损益类底稿需保留原公式并由 Excel 重算，请先双击 Start-Excel-Mode.cmd 启动后再点击生成。';
      return;
    }
    var targets = expense.templates.filter(function (t) { return t.plan && !t.plan.error && t.plan.jobs.length; });
    if (!targets.length) return;
    expense.running = true;
    $('genExpense').disabled = true;

    var zip = XLSX.CFB.utils.cfb_new();
    var logRows = [['原始模板', '科目', '写入格数', '状态', '核对与提示']];
    var exported = 0;

    targets.reduce(function (chain, item) {
      return chain.then(function () {
        $('expSummary').textContent = 'Excel 正在填写并重算 ' + item.name + '…';
        return fillWithExcel(item.file, {
          jobs: item.plan.jobs,
          show: item.plan.show,
          hide: item.plan.hide
        }).then(function (bytes) {
          var outName = item.name;
          XLSX.CFB.utils.cfb_add(zip, outName, bytes);
          exported++;
          var notes = item.plan.checks.map(function (c) { return (c.ok ? '[通过]' : '[差异]') + c.label + ':' + c.detail; })
            .concat(item.plan.warnings.map(function (w) { return '[提示]' + w; })).join('；');
          logRows.push([item.name, item.plan.fileCode + ' ' + item.plan.subjectName, item.plan.preview.length, '已生成', notes]);
        }).catch(function (err) {
          logRows.push([item.name, item.plan.fileCode + ' ' + item.plan.subjectName, item.plan.preview.length, '失败：' + err.message, '']);
        });
      });
    }, Promise.resolve()).then(function () {
      expense.running = false;
      $('genExpense').disabled = false;
      if (!exported) {
        $('expSummary').textContent = '生成失败，请检查模板状态或 Excel 是否被占用。';
        return;
      }
      var logWb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(logWb, XLSX.utils.aoa_to_sheet(logRows), '生成日志');
      var logBytes = XLSX.write(logWb, { type: 'array', bookType: 'xlsx', compression: true });
      XLSX.CFB.utils.cfb_add(zip, '生成日志.xlsx', new Uint8Array(logBytes));
      var zipBytes = XLSX.CFB.write(zip, { type: 'array', fileType: 'zip' });
      var comp = $('expCompany') && $('expCompany').value ? $('expCompany').value.replace(/[\\/:*?"<>|]/g, '_') + '_' : '';
      download(new Blob([zipBytes], { type: 'application/zip' }), comp + '损益类底稿.zip');
      $('expSummary').textContent = '已生成 ' + exported + ' 份损益底稿（已由 Excel 重算并保留原公式），ZIP 内附生成日志.xlsx。';
    });
  }

  function bindExpense() {
    if (!$('expCurJournal') || !window.ExpenseCore) return;
    expense.overrides = loadExpenseOverrides();
    if (excelToken && $('expModeHint')) {
      $('expModeHint').textContent = 'Excel 保真模式已开启：写入输入格后自动由本机 Excel 重算公式并保存。';
    }

    var curLoadId = 0;
    $('expCurJournal').addEventListener('change', function () {
      var id = ++curLoadId;
      var files = Array.prototype.slice.call(this.files || []);
      expense.cur = null;
      if (!files.length) { $('expCurInfo').textContent = '兼容原始双行表头与透视优化版；传多个文件时自动取记录多者。'; recomputeExpense(); return; }
      $('expCurInfo').textContent = '正在读取 ' + files.length + ' 份本期序时账…';
      pickBestJournalFile(files).then(function (res) {
        if (id !== curLoadId) return;
        if (!res.ok) { $('expCurInfo').textContent = '读取失败：' + res.error; recomputeExpense(); return; }
        expense.cur = res.best;
        var p = res.best.picked;
        $('expCurInfo').textContent = '已选用「' + res.best.file.name + '」（' + p.name + '，' + p.parsed.records.length + ' 条分录' +
          (p.layout.isTwoRow ? '，双行表头' : '，单行表头') + '）';
        if ($('expCompany') && !$('expCompany').value && p.layout.meta.company) {
          $('expCompany').value = p.layout.meta.company;
        }
        if ($('expPeriodEnd') && !$('expPeriodEnd').value && p.layout.meta.year) {
          $('expPeriodEnd').value = p.layout.meta.year + '/12/31';
        }
        recomputeExpense();
      });
    });

    var priorLoadId = 0;
    $('expPriorJournal').addEventListener('change', function () {
      var id = ++priorLoadId;
      var files = Array.prototype.slice.call(this.files || []);
      expense.prior = null;
      if (!files.length) { $('expPriorInfo').textContent = '用于自动填入上期审定数与上年同期月明细，新成立公司可留空。'; recomputeExpense(); return; }
      $('expPriorInfo').textContent = '正在读取上期序时账…';
      pickBestJournalFile(files).then(function (res) {
        if (id !== priorLoadId) return;
        if (!res.ok) { $('expPriorInfo').textContent = '未读取到上期数据（可留空）：' + res.error; recomputeExpense(); return; }
        expense.prior = res.best;
        var p = res.best.picked;
        $('expPriorInfo').textContent = '已选用「' + res.best.file.name + '」（' + p.parsed.records.length + ' 条分录）';
        recomputeExpense();
      });
    });

    var balLoadId = 0;
    $('expBalance').addEventListener('change', function () {
      var id = ++balLoadId;
      var file = this.files && this.files[0];
      expense.balanceRecords = null;
      if (!file) { $('expBalanceInfo').textContent = '上传后自动与序时账损益科目发生额交叉核对。'; recomputeExpense(); return; }
      $('expBalanceInfo').textContent = '正在读取 ' + file.name + '…';
      readWorkbook(file, false).then(function (res) {
        if (id !== balLoadId) return;
        if (!res.ok) { $('expBalanceInfo').textContent = '读取失败：' + res.error; recomputeExpense(); return; }
        var sheets = balanceSheets(res.wb);
        if (!sheets.length) { $('expBalanceInfo').textContent = '未识别到科目余额表格式。'; recomputeExpense(); return; }
        expense.balanceRecords = sheets[0].parsed.records;
        $('expBalanceInfo').textContent = '已读取「' + sheets[0].name + '」（' + expense.balanceRecords.length + ' 条科目行），已启用交叉核对。';
        recomputeExpense();
      });
    });

    var tplLoadId = 0;
    $('expTemplates').addEventListener('change', function () {
      var id = ++tplLoadId;
      var files = Array.prototype.slice.call(this.files || []);
      expense.templates = [];
      if (!files.length) { $('expTplInfo').textContent = '可同时选 HC / HD / HE / HF / HI / HJ / HK 空白模板，按工作表名自动识别科目。'; recomputeExpense(); return; }
      $('expTplInfo').textContent = '正在读取 ' + files.length + ' 份底稿模板…';
      Promise.all(files.map(function (file) {
        return readWorkbook(file, false).then(function (res) {
          if (!res.ok) return { name: file.name, file: file, error: '读取失败：' + res.error };
          var code = window.ExpenseCore.identifyExpenseTemplate(res.wb, XLSX);
          if (!code) return { name: file.name, file: file, error: '未识别为 HC/HD/HE/HF/HI/HJ/HK 损益底稿模板（按工作表名判断）。' };
          return { name: file.name, file: file, wb: res.wb, subjectCode: code };
        });
      })).then(function (items) {
        if (id !== tplLoadId) return;
        expense.templates = items;
        $('expTplInfo').textContent = '已读取 ' + items.length + ' 份模板。';
        recomputeExpense();
      });
    });

    ['expCompany', 'expPeriodEnd', 'expPreparer', 'expReviewer', 'expPreparedDate', 'expReviewedDate'].forEach(function (id) {
      if ($(id)) $(id).addEventListener('input', recomputeExpense);
    });
    $('genExpense').addEventListener('click', exportExpense);
    if ($('expResetMap')) {
      $('expResetMap').addEventListener('click', function () {
        expense.overrides = Object.create(null);
        saveExpenseOverrides(expense.overrides);
        recomputeExpense();
        $('expSummary').textContent = '已重置所有已保存的自定义映射。';
      });
    }
  }

  /* ---------------- 序时账优化转换（附件 1 → 附件 2） ---------------- */

  var optimizer = { items: [], running: false };

  function optimizerOptions() {
    var filterVal = $('optFilter') ? $('optFilter').value : 'all';
    return {
      headerStyle: $('optHeaderStyle') ? $('optHeaderStyle').value : 'clear',
      filterPrefixes: filterVal === 'pnl' ? ['6403', '6601', '6602', '6603', '6111', '6301', '6711'] : null,
      includeCounterpart: !!($('optCounterpart') && $('optCounterpart').checked),
      excludeClosing: !!($('optExcludeClosing') && $('optExcludeClosing').checked)
    };
  }

  function renderOptimizer() {
    var Exp = window.ExpenseCore;
    if (!Exp || !$('optRows')) return;
    var tbody = $('optRows');
    tbody.innerHTML = '';
    if (optimizer.items.length) $('optTableWrap').classList.remove('hidden');
    else $('optTableWrap').classList.add('hidden');

    var ready = 0;
    optimizer.items.forEach(function (item) {
      var tr = document.createElement('tr');
      batchCell(tr, item.name);
      if (!item.info || !item.info.ok) {
        batchCell(tr, '—');
        batchCell(tr, '—');
        batchCell(tr, '—');
        batchCell(tr, '—');
        batchCell(tr, '—');
        var err = batchCell(tr, item.error || (item.info && item.info.error) || '无法解析');
        err.classList.add('expBad');
      } else {
        ready++;
        var info = item.info;
        batchCell(tr, info.layout.isTwoRow ? '原始双行表头' : '单行表头');
        var rTd = batchCell(tr, info.records.length + (info.closingCount ? '（含结转 ' + info.closingCount + '）' : ''));
        rTd.classList.add('num');
        var sTd = batchCell(tr, String(info.subjectCount));
        sTd.classList.add('num');
        var dTd = batchCell(tr, Exp.moneyText(info.totalDebit));
        dTd.classList.add('num');
        var cTd = batchCell(tr, Exp.moneyText(info.totalCredit));
        cTd.classList.add('num');
        var balNote = info.unbalancedCount
          ? ('⚠ 发现 ' + info.unbalancedCount + ' 张借贷不平凭证')
          : ('借贷平衡（' + info.voucherCount + ' 张凭证）');
        var okTd = batchCell(tr, (item.statusText || '可转换') + ' · ' + balNote);
        okTd.classList.add(info.unbalancedCount ? 'batchPending' : 'batchReady');
      }
      tbody.appendChild(tr);
    });
    $('genOpt').disabled = !ready || optimizer.running;
    $('optSummary').textContent = optimizer.items.length
      ? ready + ' 份可转换' + (optimizer.items.length - ready ? '，' + (optimizer.items.length - ready) + ' 份无法识别' : '') + '。'
      : '';
  }

  function optimizeWithExcel(item, opts) {
    var job = window.ExpenseCore.buildOptimizeExcelJob(item.wb, XLSX, opts);
    if (job.error) return Promise.reject(new Error(job.error));
    return new Promise(function (resolve, reject) {
      var reader = new FileReader();
      reader.onload = function () {
        var m = /\.([^.]+)$/.exec(item.name);
        job.extension = m ? m[1].toLowerCase() : 'xlsx';
        job.template = reader.result.slice(reader.result.indexOf(',') + 1);
        resolve(excelRequest('/excel/optimize-journal', job));
      };
      reader.onerror = function () { reject(new Error('读取原始序时账失败。')); };
      reader.readAsDataURL(item.file);
    });
  }

  function exportOptimizedJournals() {
    var Exp = window.ExpenseCore;
    var targets = optimizer.items.filter(function (x) { return x.info && x.info.ok; });
    if (!targets.length || optimizer.running) return;
    var opts = optimizerOptions();
    optimizer.running = true;
    $('genOpt').disabled = true;

    var results = [];
    var processOne = function (item) {
      var outName = '优化版_' + item.name.replace(/\.[^.]+$/, '') + '.xlsx';
      if (excelToken) {
        $('optSummary').textContent = 'Excel 正在清洗表头并建立透视表：' + item.name + '…';
        return optimizeWithExcel(item, opts).then(function (bytes) {
          item.statusText = '已生成原生透视表';
          results.push({ name: outName, bytes: bytes });
        }).catch(function (err) {
          item.statusText = '失败：' + err.message;
        });
      }
      return Promise.resolve().then(function () {
        var built = Exp.buildOptimizedWorkbookFallback(item.wb, XLSX, opts);
        if (built.error) { item.statusText = '失败：' + built.error; return; }
        var bytes = XLSX.write(built.wb, { type: 'array', bookType: 'xlsx', compression: true });
        item.statusText = '已生成（透视汇总版）';
        results.push({ name: outName, bytes: new Uint8Array(bytes) });
      });
    };

    targets.reduce(function (p, item) {
      return p.then(function () { return processOne(item); });
    }, Promise.resolve()).then(function () {
      optimizer.running = false;
      renderOptimizer();
      if (!results.length) {
        $('optSummary').textContent = '转换失败，请检查文件状态。';
        return;
      }
      if (results.length === 1) {
        download(new Blob([results[0].bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), results[0].name);
        $('optSummary').textContent = '已输出 ' + results[0].name + (excelToken ? '（含原生 Excel 数据透视表）' : '（含透视汇总 Sheet1 + 清洗后明细表）') + '。';
      } else {
        var zip = XLSX.CFB.utils.cfb_new();
        results.forEach(function (r) { XLSX.CFB.utils.cfb_add(zip, r.name, r.bytes); });
        var zBytes = XLSX.CFB.write(zip, { type: 'array', fileType: 'zip' });
        download(new Blob([zBytes], { type: 'application/zip' }), '优化版序时账.zip');
        $('optSummary').textContent = '已批量转换 ' + results.length + ' 份序时账并打包下载。';
      }
    });
  }

  function bindOptimizer() {
    if (!$('optFiles') || !window.ExpenseCore) return;
    if (excelToken && $('optModeHint')) {
      $('optModeHint').textContent = 'Excel 保真模式已开启：将在 Sheet1 自动建立真正的原生 Excel 可交互数据透视表，并清洗「新的工作表」为单行表头。';
    }
    var loadId = 0;
    $('optFiles').addEventListener('change', function () {
      var id = ++loadId;
      var files = Array.prototype.slice.call(this.files || []);
      optimizer.items = [];
      renderOptimizer();
      if (!files.length) return;
      $('optSummary').textContent = '正在读取 ' + files.length + ' 份序时账…';
      Promise.all(files.map(function (file) {
        return readWorkbook(file, false).then(function (res) {
          if (!res.ok) return { name: file.name, file: file, error: '读取失败：' + res.error };
          var info = window.ExpenseCore.inspectJournalForOptimize(res.wb, XLSX);
          return { name: file.name, file: file, wb: res.wb, info: info };
        });
      })).then(function (items) {
        if (id !== loadId) return;
        optimizer.items = items;
        renderOptimizer();
      });
    });
    $('genOpt').addEventListener('click', exportOptimizedJournals);
  }

  /* ---------------- 往来账龄快速试算（FIFO） ---------------- */

  function bindAging() {
    var btn = $('genAging');
    if (!btn || !window.ExpenseCore) return;
    if ($('agingSubject')) {
      $('agingSubject').addEventListener('change', function () {
        var code = this.value || '';
        if (/^2/.test(code) && $('agingSign')) $('agingSign').value = '-1';
        else if (/^1/.test(code) && $('agingSign')) $('agingSign').value = '1';
      });
    }
    btn.addEventListener('click', function () {
      var Exp = window.ExpenseCore;
      var info = $('agingInfo');
      var bal = activeBatchSheet('balance');
      var jou = activeBatchSheet('journal');
      if (!bal || !jou || !batch.journalWb) {
        info.textContent = '请先在上方「批量填充底稿」上传科目余额表和序时账。';
        return;
      }
      var code = $('agingSubject') ? $('agingSubject').value : '';
      if (!code) { info.textContent = '请先选择要试算账龄的往来科目。'; return; }
      var sign = $('agingSign') && $('agingSign').value === '-1' ? -1 : 1;
      var cutoff = $('agingCutoff') ? $('agingCutoff').value : '2026-12-31';

      var prep = Core.prepareBatchAccount(jou.parsed.records, bal.parsed.records, code, sign, '');
      if (prep.error) { info.textContent = '核对未通过：' + prep.error; return; }
      var parties = prep.parties.map(function (p) {
        var open = prep.openCents[p.party] || 0;
        var close = open + sign * p.debit - sign * p.credit;
        return { party: p.party, open: open, debit: p.debit, credit: p.credit, close: close };
      });

      var pickedCur = Exp.pickJournalSheet(batch.journalWb, XLSX);
      var allRecs = pickedCur ? pickedCur.parsed.records.slice() : [];
      var extraFiles = ($('agingPriorJournals') && $('agingPriorJournals').files)
        ? Array.prototype.slice.call($('agingPriorJournals').files) : [];

      info.textContent = '正在计算先进先出（FIFO）账龄…';
      Promise.all(extraFiles.map(function (f) { return readWorkbook(f, false); })).then(function (extraRes) {
        extraRes.forEach(function (res) {
          if (res && res.ok) {
            var pk = Exp.pickJournalSheet(res.wb, XLSX);
            if (pk && pk.parsed && pk.parsed.records) allRecs = allRecs.concat(pk.parsed.records);
          }
        });
        var aging = Exp.computeAgingFIFO(parties, allRecs, {
          subjectCode: code,
          sign: sign,
          cutoffDate: cutoff
        });
        if (aging.error) { info.textContent = aging.error; return; }
        var wb = Exp.buildAgingWorkbook(aging, XLSX);
        var bytes = XLSX.write(wb, { type: 'array', bookType: 'xlsx', compression: true });
        download(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
          '账龄试算_' + code + '_' + cutoff + '.xlsx');
        var t = aging.totals;
        info.textContent = '已生成账龄试算表（' + aging.rows.length + ' 户，期末合计 ' + Exp.moneyText(t.close) +
          '；1年以内 ' + Exp.moneyText(t.b0_1) + '，1-2年 ' + Exp.moneyText(t.b1_2) +
          (t.uncovered ? '，早于序时账起期 ' + Exp.moneyText(t.uncovered) : '') + '）。';
      });
    });
  }

  /* ---------------- 事件 ---------------- */

  function bind() {
    $('tplFile').addEventListener('change', function () {
      var f = this.files && this.files[0];
      if (!f) return;
      state.error = '';
      $('tplInfo').textContent = '正在读 ' + f.name + ' …';
      readWorkbook(f).then(function (res) {
        if (!res.ok) { state.error = '底稿读不了：' + res.error; renderAll(); return; }
        state.tplWb = res.wb;
        state.tplName = res.fileName;
        // 换了一份底稿 → 上一份的行号一律作废，否则会套到新表上
        state.rangeDirty = false;
        if ($('rowFrom')) $('rowFrom').value = '';
        if ($('rowTo')) $('rowTo').value = '';
        // 宏底稿重写会丢 VBA，只能走填充宏
        state.isMacroTemplate = /\.xlsm$/i.test(f.name || res.fileName || '');
        var problems = [];
        var list = listDetailSheets(res.wb, problems);
        $('tplInfo').textContent = f.name + '（' + res.wb.SheetNames.length + ' 张表，认出 ' + list.length + ' 张明细表）' +
          (problems.length ? '。' + problems.join('；') : '');
        var sel = $('sheetSel');
        sel.innerHTML = '';
        list.forEach(function (s) {
          var opt = document.createElement('option');
          opt.value = s.name;
          opt.textContent = s.name;
          sel.appendChild(opt);
        });
        if (list.length) {
          sel.value = list[0].name;
          state.sheetName = list[0].name;
          state.detail = list[0].det;
          state.rows = list[0].rows;
        } else {
          state.sheetName = ''; state.detail = null; state.rows = null;
        }
        recompute();
      });
    });

    $('dataFile').addEventListener('change', function () {
      var f = this.files && this.files[0];
      if (!f) return;
      $('dataInfo').textContent = '正在读 ' + f.name + ' …';
      readWorkbook(f).then(function (res) {
        if (!res.ok) { state.error = '数据源读不了：' + res.error; renderAll(); return; }
        state.dataWb = res.wb;
        state.dataName = res.fileName;
        var js = pickJournalSheet(res.wb);
        $('dataInfo').textContent = f.name + (js
          ? '（序时账：' + js.name + '，' + js.parsed.records.length + ' 行，其中 ' + js.withParty + ' 行带客户档案）'
          : '（没找到序时账）');
        recompute();
      });
    });

    $('sheetSel').addEventListener('change', function () {
      var list = listDetailSheets(state.tplWb);
      var hit = list.filter(function (s) { return s.name === $('sheetSel').value; })[0];
      state.sheetName = hit ? hit.name : '';
      state.rangeDirty = false;                 // 换表 → 人工范围作废
      state.detail = hit ? hit.det : null;
      state.rows = hit ? hit.rows : null;
      recompute();
    });

    $('groupSel').addEventListener('change', function () {
      state.rangeDirty = false;                     // 换组 → 重新用自动判断
      if (state.tplWb) recompute();
    });
    // 手改行号 → 严格按用户给的范围填，机器不再自己划
    ['rowFrom', 'rowTo'].forEach(function (id) {
      if (!$(id)) return;
      $(id).addEventListener('input', function () {
        state.rangeDirty = true;
        if (state.tplWb) recompute();
      });
    });
    if ($('useAuto')) {
      $('useAuto').addEventListener('click', function () {
        state.rangeDirty = false;
        if ($('rowFrom')) $('rowFrom').value = '';
        if ($('rowTo')) $('rowTo').value = '';
        if (state.tplWb) recompute();
      });
    }
    $('subject').addEventListener('input', function () {
      state.rangeDirty = false;                 // 换科目 → 人工范围作废
      if (state.tplWb) recompute();
    });
    if ($('openBox')) $('openBox').addEventListener('input', function () { if (state.tplWb) recompute(); });
    $('genVba').addEventListener('click', exportVba);
    $('genCsv').addEventListener('click', exportCsv);
    $('genXlsx').addEventListener('click', exportXlsx);
  }

  function boot() {
    bind();
    bindBatch();
    bindAudit();
    bindExpense();
    bindOptimizer();
    bindAging();
    $('genVba').disabled = true;
    $('genXlsx').disabled = true;
    $('genCsv').disabled = true;
    renderAll();
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', boot);
  else boot();

  window.WpApp = {
    recompute: recompute, exportVba: exportVba, exportCsv: exportCsv, exportXlsx: exportXlsx,
    state: state
  };
})();
