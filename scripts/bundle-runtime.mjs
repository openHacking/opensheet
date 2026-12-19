import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { createServer } from 'node:http';
import { readFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { chromium, firefox, webkit } from '@playwright/test';

export const workerTelemetry = `self.addEventListener('securitypolicyviolation', e => self.postMessage({__opensheetCsp:{directive:e.effectiveDirective,blocked:e.blockedURI}}));`;

// Execute the exact lazy outputs measured by bundle-breakdown.mjs on a localhost subpath.
export async function runLazyRuntime(
  temp,
  outputs,
  xlsxOutputs,
  { strictCsp = false, engineCspProbe = false } = {},
) {
  const html = `<!doctype html><html><head><link rel="stylesheet" href="./lazy.css"></head><body><main id="root" class="os-framework-host"></main><button id="convert">Convert XLSX</button>${strictCsp ? '<script src="./probe.js"></script>' : ''}<script type="module" src="./runtime.js"></script></body></html>`;
  const runtime = `
import './lazy.js';
try {
  const app = window.api.createOpenSheet({container:'#root'});
  const book = await app.createWorkbook({sheets:[{name:'Data',rows:96,columns:48}]});
  const sheet = book.getSheets()[0];
  await sheet.insertRows(64,16);
  await sheet.insertColumns(32,16);
  await sheet.range('A1:B1').setValues([[6,8]]);
  await sheet.range('C1:D1').setFormulas([['A1+B1','QUOTIENT(0.3,0.1)']]);
  await sheet.range('A2:D2').setFormulas([['GCD(A1:B1)','LCM(A1:B1)','ADDRESS(A1,B1,2)','CHOOSE(2,9,)']]);
  await sheet.range('A3:A5').setValues([['draft'],['draft'],['draft']]);
  await sheet.setRowHidden(3,true);
  const scope = sheet.range('A3:A5').bounds;
  const preview = {
    visible: (await book.previewReplaceText(sheet.id,'draft','ready',{range:scope,visibleOnly:true})).cells,
    all: (await book.previewReplaceText(sheet.id,'draft','ready',{range:scope})).cells,
  };
  await book.replaceText(sheet.id,'draft','ready',scope,{visibleOnly:true});
  await sheet.range('AW81').setFormulas([['C1*2']]);
  await sheet.range('BL96').setValues([[0]]);
  await sheet.setHeadersVisible(false);
  await sheet.setFreeze(1,1);
  await sheet.setViewZoom(135);
  await app.ready();
  const readState = async (book) => {
    const sheet = book.getSheets()[0];
    const data = book.sheetData(sheet.id);
    const bounds = sheet.range('AG65:BL96').bounds;
    await book.prefetch(sheet.id,bounds);
    let loaded = 0;
    let occupied = 0;
    for (let row = bounds.startRow; row < bounds.endRow; row++) {
      for (let column = bounds.startColumn; column < bounds.endColumn; column++) {
        if (book.isLoaded(sheet.id,row,column)) loaded++;
        if (book.peekCell(sheet.id,row,column)) occupied++;
      }
    }
    return {
      values: await sheet.range('A1:D2').getValues(),
      replaced: await sheet.range('A3:A5').getValues(),
      viewport: {
        loaded, occupied,
        first: book.peekValue(sheet.id,bounds.startRow,bounds.startColumn),
        stored: book.peekValue(sheet.id,80,48),
        last: book.peekValue(sheet.id,bounds.endRow - 1,bounds.endColumn - 1),
      },
      view: {
        headersVisible: sheet.getHeadersVisible(),
        freeze: data.freeze,
        rowHidden: data.rows[data.rowOrder[3]]?.hidden === true,
        savedZoom: sheet.getViewZoom(),
        gridZoom: app.getGrid().getZoom(),
      },
    };
  };
  window.demo = {app,book,preview,readState};
  document.querySelector('#convert').onclick = async () => {
    try {
      const {fromSheetJSWithRules,writeXlsx,XLSX} = await window.api.loadXlsx();
      const {bytes, report} = writeXlsx(await window.demo.book.toNativeJSON(), XLSX);
      if (!report.issues.some(({code}) => code === 'XLSX_SCREEN_HEADERS_EXPORTED') ||
          report.summary.dropped || report.summary.blocked)
        throw Error('The XLSX writer did not preserve the worksheet view');
      const parsed = XLSX.read(bytes,{type:'array',sheetStubs:true,cellStyles:true,bookFiles:true});
      const formulas = ['C1','D1','A2','B2','C2','D2','AW81'].map(address => parsed.Sheets.Data[address]?.f);
      const imported = fromSheetJSWithRules(parsed,{unsupported:'strict'});
      await app.load(imported.file);
      const next = app.getWorkbook();
      const restored = await readState(next);
      await app.open(next.id);
      const reopened = app.getWorkbook();
      window.demo.book = reopened;
      window.demo.result = {
        restored,
        reopened: await readState(reopened),
        formulas,
        bytes: bytes.byteLength,
        readOnly: reopened.isReadOnly,
      };
      window.demo.runs = (window.demo.runs || 0) + 1;
    } catch (error) { document.body.dataset.error = String(error?.stack ?? error); }
  };
} catch(error) { document.body.dataset.error = String(error?.stack ?? error); }
`;
  const digest = (bytes) => createHash('sha256').update(bytes).digest('hex');
  const assets = new Map([
    ['index.html', Buffer.from(html)],
    ['runtime.js', Buffer.from(runtime)],
    [
      'probe.js',
      Buffer.from(
        "try { new Function('return 1')(); document.body.dataset.cspBlocked = 'false'; } catch { document.body.dataset.cspBlocked = 'true'; }",
      ),
    ],
    [
      'probe.worker.js',
      Buffer.from(
        workerTelemetry +
          "self.onmessage = () => { try { new Function('return 1')(); self.postMessage(false); } catch { self.postMessage(true); } };",
      ),
    ],
    ['engine.worker.js', readFileSync(join(temp, 'out/worker/engine.worker.js'))],
  ]);
  for (const [file, output] of Object.entries(outputs)) {
    const name = basename(file),
      bytes = readFileSync(join(temp, file));
    assert.ok(!assets.has(name), `Duplicate runtime asset name: ${name}`);
    assert.equal(digest(bytes), output.sha256, `Measured and served bytes differ: ${name}`);
    assets.set(name, bytes);
  }
  const prefix = '/embedded/sheets/';
  const csp = strictCsp
    ? "default-src 'none'; script-src 'self'; worker-src 'self'; style-src 'self'; img-src 'self' data:; connect-src 'self'; font-src 'self'; base-uri 'none'; object-src 'none'"
    : null;
  const server = createServer((req, res) => {
    const path = new URL(req.url, 'http://localhost').pathname;
    const file =
      path === prefix ? 'index.html' : path.startsWith(prefix) ? path.slice(prefix.length) : '';
    const bytes = assets.get(file);
    if (!bytes) {
      res.writeHead(404);
      res.end();
      return;
    }
    res.writeHead(200, {
      'Content-Type': file.endsWith('.css')
        ? 'text/css'
        : file.endsWith('.html')
          ? 'text/html'
          : 'text/javascript',
      'Cache-Control': 'no-store',
      ...(csp ? { 'Content-Security-Policy': csp } : {}),
    });
    res.end(bytes);
  });
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
  const results = [];
  try {
    for (const [engine, launcher] of Object.entries({ chromium, firefox, webkit })) {
      const browser = await launcher.launch();
      try {
        const page = await browser.newPage(),
          requests = [],
          errors = [],
          failures = [];
        page.on('request', (request) => requests.push(new URL(request.url()).pathname));
        page.on('pageerror', (error) => errors.push(String(error)));
        page.on('response', (response) => {
          if (response.status() >= 400) failures.push(`${response.status()} ${response.url()}`);
        });
        if (strictCsp)
          await page.addInitScript(() => {
            window.cspEvents = [];
            window.workerCspEvents = [];
            const NativeWorker = window.Worker;
            window.Worker = class extends NativeWorker {
              constructor(url, options) {
                super(url, options);
                const path = new URL(url, location.href).pathname;
                this.addEventListener('message', (event) => {
                  if (event.data?.__opensheetCsp)
                    window.workerCspEvents.push({ path, ...event.data.__opensheetCsp });
                });
              }
            };
            document.addEventListener('securitypolicyviolation', (event) =>
              window.cspEvents.push({
                directive: event.effectiveDirective,
                blocked: event.blockedURI,
                source: event.sourceFile,
              }),
            );
          });
        await page.goto(`http://127.0.0.1:${server.address().port}${prefix}`);
        await page.waitForFunction(() => window.demo || document.body.dataset.error, null, {
          timeout: 30000,
        });
        const before = await page.evaluate(async () => {
          if (document.body.dataset.error) throw Error(document.body.dataset.error);
          return {
            ...(await window.demo.readState(window.demo.book)),
            preview: window.demo.preview,
            height: document.querySelector('.opensheet').getBoundingClientRect().height,
            stylesheets: document.querySelectorAll('link[rel=stylesheet]').length,
          };
        });
        let cspControls = null;
        if (strictCsp) {
          cspControls = await page.evaluate(async () => ({
            pageBlocked: document.body.dataset.cspBlocked === 'true',
            workerBlocked: await new Promise((resolve, reject) => {
              const worker = new Worker('./probe.worker.js', { type: 'module' });
              const timer = setTimeout(() => {
                worker.terminate();
                reject(new Error('CSP Worker probe timed out'));
              }, 5000);
              worker.onmessage = (event) => {
                if (typeof event.data !== 'boolean') return;
                clearTimeout(timer);
                setTimeout(() => {
                  worker.terminate();
                  resolve(event.data);
                }, 1000);
              };
              worker.onerror = (event) => {
                clearTimeout(timer);
                worker.terminate();
                reject(new Error(event.message));
              };
              worker.postMessage(null);
            }),
          }));
          assert.deepEqual(cspControls, { pageBlocked: true, workerBlocked: true });
        }
        const beforeRequests = [...requests];
        const xlsxPaths = xlsxOutputs.map((file) => prefix + basename(file));
        const values = [
          [6, 8, 14, 3],
          [2, 24, 'H$6', 0],
        ];
        const state = {
          values,
          replaced: [['ready'], ['draft'], ['ready']],
          viewport: { loaded: 1024, occupied: 2, first: null, stored: 28, last: 0 },
          view: {
            headersVisible: false,
            freeze: { rows: 1, columns: 1 },
            rowHidden: true,
            savedZoom: 135,
            gridZoom: 1.35,
          },
        };
        const { height, stylesheets, preview, ...beforeState } = before;
        assert.deepEqual(beforeState, state);
        assert.deepEqual(preview, { visible: 2, all: 3 });
        assert.equal(height, 500);
        assert.equal(stylesheets, 1);
        assert.ok(beforeRequests.includes(prefix + 'engine.worker.js'));
        assert.ok(
          xlsxPaths.every((path) => !beforeRequests.includes(path)),
          'XLSX loaded before activation',
        );
        for (let run = 1; run <= 2; run++) {
          await page.locator('#convert').click();
          await page.waitForFunction(
            (run) => window.demo?.runs >= run || document.body.dataset.error,
            run,
            { timeout: 30000 },
          );
          const converted = await page.evaluate(() => {
            if (document.body.dataset.error) throw Error(document.body.dataset.error);
            return window.demo.result;
          });
          assert.deepEqual(converted.formulas, [
            'A1+B1',
            'QUOTIENT(0.3,0.1)',
            'GCD(A1:B1)',
            'LCM(A1:B1)',
            'ADDRESS(A1,B1,2)',
            'CHOOSE(2,9,)',
            'C1*2',
          ]);
          assert.deepEqual(converted.restored, state);
          assert.deepEqual(converted.reopened, state);
          assert.equal(converted.readOnly, false);
          assert.ok(converted.bytes > 0);
        }
        for (const path of xlsxPaths)
          assert.equal(requests.filter((request) => request === path).length, 1);
        assert.deepEqual(errors, []);
        assert.deepEqual(failures, []);
        const cspEvents = strictCsp ? await page.evaluate(() => window.cspEvents) : [];
        for (const event of cspEvents)
          assert.ok(
            event.blocked === 'eval' && event.source.endsWith('/probe.js'),
            `Unexpected CSP violation: ${JSON.stringify(event)}`,
          );
        const workerCspEvents = strictCsp ? await page.evaluate(() => window.workerCspEvents) : [];
        for (const event of workerCspEvents)
          assert.ok(
            (event.path.endsWith('/probe.worker.js') ||
              (engineCspProbe && event.path.endsWith('/engine.worker.js'))) &&
              event.blocked === 'eval',
            `Unexpected Worker CSP violation: ${JSON.stringify(event)}`,
          );
        results.push({
          engine,
          browser: browser.version(),
          before,
          cspControls,
          cspEvents,
          workerCspEvents,
          beforeRequests,
          afterRequests: requests,
          converted: await page.evaluate(() => window.demo.result),
          errors,
          failures,
        });
      } finally {
        await browser.close();
      }
    }
    return {
      prefix,
      csp,
      htmlSha256: digest(html),
      runtimeSha256: digest(runtime),
      workerTelemetrySha256: strictCsp ? digest(workerTelemetry) : null,
      pageProbeSha256: digest(assets.get('probe.js')),
      workerProbeSha256: digest(assets.get('probe.worker.js')),
      workerSha256: digest(assets.get('engine.worker.js')),
      results,
    };
  } finally {
    await new Promise((resolve) => server.close(resolve));
  }
}
