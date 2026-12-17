(function (root) {
  'use strict';
  var cell = '(\\$?[A-Z]{1,3})(\\$?)([1-9]\\d*)';
  var qualifier = "('(?:[^']|'')+'|[^\\s+*/^<>=&,;(){}\\[\\]:!'-]+)!";
  var refs = new RegExp('(?<![\\w.\\]])(?:'+qualifier+')?'+cell+'(?::'+cell+')?(?![\\w.(])','gi');
  var relationship = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  var decoder = new TextDecoder('utf-8'), encoder = new TextEncoder();

  function elements(xml,name) { return Array.from(xml.getElementsByTagNameNS('*',name)); }
  function basename(path) { return path.slice(path.lastIndexOf('/')+1); }
  function resolve(path,target) { return new URL(target,'https://workbook.invalid/'+path).pathname.slice(1); }
  function related(path) { return path.slice(0,path.lastIndexOf('/')+1)+'_rels/'+basename(path)+'.rels'; }
  function sheetName(quoted) { return quoted && quoted.replace(/^'|'$/g,'').replace(/''/g,"'"); }
  function moveRow(row,inserts) {
    return inserts.reduce(function (value, insert) { return value+(row>=insert.insertRow ? insert.insertCount : 0); },row);
  }
  function references(text,context,changes,delta) {
    return (text || '').split(/("(?:[^"]|"")*")/).map(function (part,i) {
      if (i%2) return part;
      return part.replace(refs,function (original,sheet,c1,a1,r1,c2,a2,r2) {
        var following = changes.get(sheetName(sheet) || context);
        if (!following && !delta) return original;
        function shifted(col,absolute,row) {
          var next = following ? moveRow(+row,following) : +row;
          if (delta && !absolute) next += delta;
          if (next < 1 || next > 1048576) throw new Error('插行后单元格引用超出工作表。');
          return col+absolute+next;
        }
        return (sheet ? sheet+'!' : '')+shifted(c1,a1,r1)+(c2 ? ':'+shifted(c2,a2,r2) : '');
      });
    }).join('');
  }
  function attr(el,name,fn) {
    if (el.hasAttribute(name)) el.setAttribute(name,fn(el.getAttribute(name)));
  }

  function expand(bytes,workbook,tasks) {
    var changes = new Map();
    tasks.forEach(function (task) {
      if (!changes.has(task.sheet)) changes.set(task.sheet,[]);
      changes.get(task.sheet).push(task);
    });
    if (!changes.size) return bytes;
    var cfb = root.XLSX.CFB;
    var zip = cfb.read(new Uint8Array(bytes),{type:'array'});
    var parser = new DOMParser(), serializer = new XMLSerializer();
    function entry(path) { return cfb.find(zip,'/'+path); }
    function xml(path) {
      var file = entry(path);
      if (!file) throw new Error('ED 模板缺少工作簿结构文件。');
      var doc = parser.parseFromString(decoder.decode(new Uint8Array(file.content)),'application/xml');
      if (elements(doc,'parsererror').length) throw new Error('ED 模板有无法读取的工作簿结构。');
      return doc;
    }
    function store(path,doc) {
      var file = entry(path);
      file.content = encoder.encode(serializer.serializeToString(doc));
      file.size = file.content.length;
    }
    var bookPath = 'xl/workbook.xml', relPath = related(bookPath);
    var book = xml(bookPath), rels = xml(relPath);
    var relList = elements(rels,'Relationship'), names = elements(book,'sheet');
    var byId = new Map(relList.map(function (rel) { return [rel.getAttribute('Id'),rel]; }));
    var byXmlSheetId = new Map();
    names.forEach(function (node) {
      var name = node.getAttribute('name'), rel = byId.get(node.getAttributeNS(relationship,'id'));
      if (!rel || !/\/worksheet$/.test(rel.getAttribute('Type'))) return;
      var path = resolve(bookPath,rel.getAttribute('Target'));
      byXmlSheetId.set(node.getAttribute('sheetId'),name);
      var doc = xml(path), inserts = changes.get(name), sheet = workbook.Sheets[name];
      var modified = !!inserts;
      function shift(text) { return references(text,name,changes,0); }
      var formulas = elements(doc,'f'), changedShared = new Set();
      formulas.forEach(function (formula) {
        if (formula.parentNode.localName !== 'c' || formula.getAttribute('t') !== 'shared') return;
        var addr = formula.parentNode.getAttribute('r'), present = sheet && sheet[addr];
        if (!present || !present.f) throw new Error('无法读取模板的共享公式 '+name+'!'+addr+'。');
        if (inserts || shift(present.f) !== present.f) changedShared.add(formula.getAttribute('si'));
      });
      formulas.forEach(function (formula) {
        var parent = formula.parentNode;
        var shared = parent.localName === 'c' && formula.getAttribute('t') === 'shared';
        var raw = formula.textContent;
        if (shared) {
          if (!changedShared.has(formula.getAttribute('si'))) return;
          var address = parent.getAttribute('r'), present = sheet && sheet[address];
          raw = present.f;
          ['t','si','ref'].forEach(function (key) { formula.removeAttribute(key); });
          modified = true;
        }
        if (raw) {
          var shifted = shift(raw);
          if (formula.textContent !== shifted) { formula.textContent = shifted; modified = true; }
        }
        if (inserts && parent.localName === 'c') attr(formula,'ref',shift);
      });
      ['formula','formula1','formula2'].forEach(function (tag) {
        elements(doc,tag).forEach(function (formula) {
          if (formula.firstElementChild) return;
          var shifted = shift(formula.textContent);
          if (shifted !== formula.textContent) { formula.textContent = shifted; modified = true; }
        });
      });
      if (inserts) {
        var data = elements(doc,'sheetData')[0];
        var originals = new Map(elements(data,'row').map(function (row) { return [+row.getAttribute('r'),row]; }));
        originals.forEach(function (row,r) {
          row.setAttribute('r',moveRow(r,inserts));
          elements(row,'c').forEach(function (c) { attr(c,'r',shift); });
        });
        ['dimension','mergeCell','hyperlink','conditionalFormatting','dataValidation','autoFilter','sortState',
          'selection','pane','ignoredError'].forEach(function (tag) {
          elements(doc,tag).forEach(function (el) {
            ['ref','sqref','activeCell','topLeftCell'].forEach(function (key) { attr(el,key,shift); });
          });
        });
        elements(doc,'sqref').forEach(function (el) { el.textContent = shift(el.textContent); });
        elements(doc,'rowBreaks').forEach(function (el) {
          elements(el,'brk').forEach(function (brk) { attr(brk,'id',function (row) { return moveRow(+row+1,inserts)-1; }); });
        });
        inserts.forEach(function (insert) {
          var sample = originals.get(insert.insertRow), last = moveRow(insert.insertRow,inserts);
          if (!sample) throw new Error('找不到 ED 模板的插行样板。');
          for (var row = last-insert.insertCount; row < last; row++) {
            var copy = sample.cloneNode(true), delta = row-last;
            copy.setAttribute('r',row);
            elements(copy,'c').forEach(function (c) {
              attr(c,'r',function (address) { return address.replace(/\d+$/,row); });
              var value = elements(c,'v')[0], formula = elements(c,'f')[0];
              if (formula) {
                if (formula.hasAttribute('t')) throw new Error('ED 插行样板包含数组公式，无法复制。');
                formula.textContent = references(formula.textContent,name,new Map(),delta);
                if (value) c.removeChild(value);
              }
            });
            data.insertBefore(copy,sample);
          }
        });
        var localRels = related(path);
        if (entry(localRels)) elements(xml(localRels),'Relationship').forEach(function (rel) {
          var type = rel.getAttribute('Type'), target = resolve(path,rel.getAttribute('Target'));
          if (/\/comments$/.test(type)) {
            var comments = xml(target);
            elements(comments,'comment').forEach(function (comment) { attr(comment,'ref',shift); });
            store(target,comments);
          }
          if (/\/vmlDrawing$/.test(type)) {
            var drawing = xml(target);
            elements(drawing,'Row').forEach(function (el) { el.textContent = moveRow(+el.textContent+1,inserts)-1; });
            elements(drawing,'Anchor').forEach(function (el) {
              var anchor = el.textContent.split(',');
              if (anchor.length === 8) [2,6].forEach(function (i) { anchor[i] = moveRow(+anchor[i]+1,inserts)-1; });
              el.textContent = anchor.join(',');
            });
            store(target,drawing);
          }
        });
      }
      if (modified) store(path,doc);
    });
    elements(book,'definedName').forEach(function (item) {
      var local = item.getAttribute('localSheetId');
      item.textContent = references(item.textContent,local !== null && names[+local] && names[+local].getAttribute('name'),changes,0);
    });
    var calc = elements(book,'calcPr')[0];
    if (calc) calc.setAttribute('fullCalcOnLoad','1');
    relList.filter(function (rel) { return /\/calcChain$/.test(rel.getAttribute('Type')); }).forEach(function (rel) {
      var chainPath = resolve(bookPath,rel.getAttribute('Target')), chain = xml(chainPath), current;
      elements(chain,'c').forEach(function (item) {
        if (item.hasAttribute('i')) current = byXmlSheetId.get(item.getAttribute('i'));
        attr(item,'r',function (ref) { return references(ref,current,changes,0); });
      });
      store(chainPath,chain);
    });
    store(bookPath,book);
    return cfb.write(zip,{type:'array',fileType:'zip',compression:true});
  }

  root.WpEdRows = {expand:expand};
})(typeof self !== 'undefined' ? self : this);
