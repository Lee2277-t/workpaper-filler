const assert = require('node:assert/strict');
const { Blob, File } = require('node:buffer');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const root = path.join(__dirname, '..');
const XLSX = require('../vendor/xlsx.full.min.js');
const { detailRows, journal, workbook, runSuite } = require('./app-fixture');

function createExcelModeApp(xhrHandler) {
  const elements = new Map();
  const downloads = new Map();
  const objectUrls = new Map();
  let urlCount = 0;

  function makeElement(tag) {
    const handlers = new Map();
    const classes = new Set();
    let markup = '';
    return {
      value: '', textContent: '', disabled: false, files: null, style: {}, download: '',
      children: [],
      setAttribute(name, value) { this[name] = value; },
      getAttribute(name) { return this[name] || null; },
      get innerHTML() { return markup; },
      set innerHTML(value) { markup = value; this.children.length = 0; },
      classList: {
        add: name => classes.add(name),
        remove: name => classes.delete(name),
        contains: name => classes.has(name)
      },
      addEventListener(type, handler) {
        if (!handlers.has(type)) handlers.set(type, []);
        handlers.get(type).push(handler);
      },
      dispatchEvent(event) {
        event.target = this;
        for (const handler of handlers.get(event.type) || []) handler.call(this, event);
      },
      appendChild(child) { this.children.push(child); },
      removeChild(child) { this.children.splice(this.children.indexOf(child), 1); },
      click() {
        if (this.disabled) return;
        this.dispatchEvent({ type: 'click' });
        if (tag === 'a' && this.download) {
          downloads.set(path.extname(this.download).slice(1), {
            name: this.download,
            blob: objectUrls.get(this.href)
          });
        }
      }
    };
  }

  const html = fs.readFileSync(path.join(root, 'index.html'), 'utf8');
  for (const [, tag, before, id, after] of html.matchAll(/<(\w+)([^>]*?)\bid="([^"]+)"([^>]*)>/g)) {
    const attrs = before + after;
    const element = makeElement(tag);
    element.disabled = /\bdisabled\b/.test(attrs);
    for (const name of (attrs.match(/\bclass="([^"]+)"/)?.[1] || '').split(/\s+/).filter(Boolean)) {
      element.classList.add(name);
    }
    elements.set(id, element);
  }
  elements.get('excelLocalToken').setAttribute('content', 'test-token-123');

  class FileReader {
    readAsArrayBuffer(file) {
      file.arrayBuffer().then(res => { this.result = res; this.onload(); }, err => this.onerror(err));
    }
    readAsDataURL(file) {
      file.arrayBuffer().then(res => {
        this.result = 'data:application/octet-stream;base64,' + Buffer.from(res).toString('base64');
        this.onload();
      }, err => this.onerror(err));
    }
  }

  class XMLHttpRequest {
    constructor() { this.headers = {}; this.status = 0; this.response = null; this.responseText = ''; }
    open(method, url) { this.method = method; this.url = url; }
    setRequestHeader(k, v) { this.headers[k] = v; }
    send(body) {
      const payload = body ? JSON.parse(body) : null;
      Promise.resolve().then(() => xhrHandler(this, payload)).then(res => {
        this.status = res.status;
        if (this.responseType === 'arraybuffer') {
          this.response = res.body instanceof Uint8Array
            ? res.body.buffer.slice(res.body.byteOffset, res.body.byteOffset + res.body.byteLength)
            : Buffer.from(res.body || '').buffer;
        } else {
          this.responseText = typeof res.body === 'string' ? res.body : JSON.stringify(res.body);
        }
        this.onload();
      }).catch(() => this.onerror());
    }
  }

  const browser = {
    document: {
      readyState: 'complete',
      getElementById: id => elements.get(id),
      createElement: makeElement,
      body: makeElement('body')
    },
    Blob, FileReader, XMLHttpRequest, TextDecoder, atob: s => Buffer.from(s, 'base64').toString('binary'),
    URL: {
      createObjectURL(blob) { const u = 'blob:fill-batch/' + ++urlCount; objectUrls.set(u, blob); return u; },
      revokeObjectURL(url) { objectUrls.delete(url); }
    },
    setTimeout(cb, d) { return setTimeout(cb, d).unref(); }
  };
  browser.window = browser.self = browser;
  const ctx = vm.createContext(browser);
  for (const file of ['vendor/xlsx.full.min.js', 'core.js', 'expense-core.js', 'audit.js', 'sap-ed.js', 'app.js']) {
    new vm.Script(fs.readFileSync(path.join(root, file), 'utf8'), { filename: file }).runInContext(ctx);
  }

  async function flush() {
    for (let i = 0; i < 8; i++) await new Promise(setImmediate);
  }
  async function loadWb(id, wb, name) {
    elements.get(id).files = [new File([XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' })], name)];
    elements.get(id).dispatchEvent({ type: 'change' });
    await flush();
  }
  async function loadTemplates(list) {
    elements.get('batchTemplates').files = list.map(([n, wb]) =>
      new File([XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' })], n)
    );
    elements.get('batchTemplates').dispatchEvent({ type: 'change' });
    await flush();
  }

  return { elements, downloads, loadWb, loadTemplates, flush };
}

function fixtureInputs() {
  const balance = workbook({
    余额表: [
      ['合成科目余额表'],
      ['科目编码', '科目名称', '客户名称', '期初余额', null, '本期发生额', null],
      [null, null, null, '借方', '贷方', '借方', '贷方'],
      ['1221', '其他应收款', null, 0, 0, 50, 0],
      ['1221', '其他应收款', '甲', 0, 0, 50, 0],
      ['1122', '应收账款', null, 0, 0, 60, 0],
      ['1122', '应收账款', '乙', 0, 0, 60, 0]
    ]
  });
  const jr = journal([
    ['2026-01-05', '1221.01', '其他应收款', '甲', 50, 0],
    ['2026-01-06', '1122.01', '应收账款', '乙', 60, 0]
  ]);
  const tpl1 = workbook({ 明细: detailRows(2) });
  tpl1.Sheets.明细.F3 = { t: 'n', f: 'C3+D3-E3', v: 0 };
  tpl1.Sheets.明细.F5 = { t: 'n', f: 'SUM(F3:F4)', v: 0 };
  const tpl2 = workbook({ 明细: detailRows(2) });
  tpl2.Sheets.明细.F3 = { t: 'n', f: 'C3+D3-E3', v: 0 };
  tpl2.Sheets.明细.F5 = { t: 'n', f: 'SUM(F3:F4)', v: 0 };
  const fakeOut1 = new Uint8Array(XLSX.write(tpl1, { type: 'buffer', bookType: 'xlsx' }));
  const fakeOut2 = new Uint8Array(XLSX.write(tpl2, { type: 'buffer', bookType: 'xlsx' }));
  return { balance, jr, tpl1, tpl2, fakeOut1, fakeOut2 };
}

runSuite('Excel 批量端点 fill-batch', {

  async '多份模板优先走一次 /excel/fill-batch 并回写 ZIP'(check) {
    const calls = [];
    const fx = fixtureInputs();
    const app = createExcelModeApp((xhr, payload) => {
      calls.push({ url: xhr.url, token: xhr.headers['X-Excel-Token'], count: payload && payload.jobs && payload.jobs.length });
      assert.equal(xhr.url, '/excel/fill-batch');
      return {
        status: 200,
        body: {
          ok: true, total: 2, succeeded: 2, failed: 0,
          results: [
            { index: 0, id: 0, ok: true, data: Buffer.from(fx.fakeOut1).toString('base64') },
            { index: 1, id: 1, ok: true, data: Buffer.from(fx.fakeOut2).toString('base64') }
          ]
        }
      };
    });
    await app.loadWb('batchBalanceFile', fx.balance, 'balance.xlsx');
    await app.loadWb('batchJournalFile', fx.jr, 'journal.xlsx');
    await app.loadTemplates([['ED-1122-应收账款.xlsx', fx.tpl2], ['EH-1221-其他应收款.xlsx', fx.tpl1]]);
    app.elements.get('genBatch').click();
    await app.flush();

    check.equal(calls.length, 1, '两份模板合并为一次批量请求');
    check.equal(calls[0].token, 'test-token-123', '携带 X-Excel-Token');
    check.equal(calls[0].count, 2, 'jobs 数量为 2');
    check.equal(app.downloads.has('zip'), true, '产出 ZIP');
    check.match(app.elements.get('batchSummary').textContent, /已生成 2 份底稿/, '汇总提示 2 份');
  },

  async '服务端返回 404 时平滑回退到逐份 /excel/fill'(check) {
    const calls = [];
    const fx = fixtureInputs();
    const app = createExcelModeApp((xhr) => {
      calls.push(xhr.url);
      if (xhr.url === '/excel/fill-batch') return { status: 404, body: '找不到此页面。' };
      return { status: 200, body: fx.fakeOut1 };
    });
    await app.loadWb('batchBalanceFile', fx.balance, 'balance.xlsx');
    await app.loadWb('batchJournalFile', fx.jr, 'journal.xlsx');
    await app.loadTemplates([['ED-1122-应收账款.xlsx', fx.tpl2], ['EH-1221-其他应收款.xlsx', fx.tpl1]]);
    app.elements.get('genBatch').click();
    await app.flush();

    check.deepEqual(calls, ['/excel/fill-batch', '/excel/fill', '/excel/fill'], '404 后回退逐份 /excel/fill');
    check.match(app.elements.get('batchSummary').textContent, /已生成 2 份底稿/, '回退后仍生成 2 份');
  },

  async '单份失败不拖垮同批成功文件'(check) {
    const fx = fixtureInputs();
    const app = createExcelModeApp(() => ({
      status: 200,
      body: {
        ok: false, total: 2, succeeded: 1, failed: 1,
        results: [
          { index: 0, id: 0, ok: true, data: Buffer.from(fx.fakeOut1).toString('base64') },
          { index: 1, id: 1, ok: false, error: '工作簿受保护' }
        ]
      }
    }));
    await app.loadWb('batchBalanceFile', fx.balance, 'balance.xlsx');
    await app.loadWb('batchJournalFile', fx.jr, 'journal.xlsx');
    await app.loadTemplates([['ED-1122-应收账款.xlsx', fx.tpl2], ['EH-1221-其他应收款.xlsx', fx.tpl1]]);
    app.elements.get('genBatch').click();
    await app.flush();

    check.equal(app.downloads.has('zip'), true, '成功文件仍写入 ZIP');
    check.match(app.elements.get('batchSummary').textContent, /已生成 1 份底稿，1 份待处理/, '汇总准确反映 1 成功 1 失败');
  }
});
