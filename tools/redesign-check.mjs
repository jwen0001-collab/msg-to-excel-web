// Regression checks for the redesigned workspace. Uses synthetic MSG fixtures only.
// node tools/redesign-check.mjs <single.msg> <nested.msg> <output-dir>
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import http from 'node:http';
import { chromium } from 'playwright';
import ExcelJS from 'exceljs';
const [single, nested, output] = process.argv.slice(2);
fs.mkdirSync(output, { recursive: true });
const dist = path.resolve('dist');
const server = http.createServer((req, res) => {
  const file = path.join(dist, new URL(req.url, 'http://localhost').pathname === '/' ? 'index.html' : new URL(req.url, 'http://localhost').pathname);
  if (!file.startsWith(dist + path.sep) || !fs.existsSync(file)) return res.writeHead(404).end();
  res.setHeader('Content-Type', ({'.html':'text/html','.js':'text/javascript','.css':'text/css'})[path.extname(file)] || 'application/octet-stream');
  res.end(fs.readFileSync(file));
});
await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
const base = `http://127.0.0.1:${server.address().port}`;
const browser = await chromium.launch({ channel: 'chrome', headless: true });
try {
  const page = await browser.newPage({ viewport: { width: 1440, height: 1100 }, acceptDownloads: true });
  const errors = [];
  const external = [];
  page.on('pageerror', e => errors.push(e.message));
  page.on('request', req => { if (!req.url().startsWith(base) && !req.url().startsWith('blob:')) external.push(req.url()); });
  await page.goto(base);
  await page.screenshot({path:path.join(output,'desktop.png'),fullPage:true,animations:'disabled'});
  assert.equal(await page.locator('#go').isDisabled(),true);
  assert.equal(await page.locator('#waiting').isVisible(),false);
  await page.setInputFiles('#files',[single,nested]);
  assert.equal(await page.locator('#file-count').textContent(),'2 files');
  async function exportWorkbook(name) {
    const pending = page.waitForEvent('download');
    await page.click('#go');
    const dl = await pending;
    const target = path.join(output,name+'.xlsx');
    await dl.saveAs(target);
    await page.waitForFunction(() => document.querySelector('#export-panel').dataset.state === 'success');
    assert.equal(await page.locator('#waiting').isVisible(),false);
    assert.equal(await page.locator('#go').isEnabled(),true);
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(target);
    return workbook.worksheets[0];
  }
  const local = await exportWorkbook('local');
  assert.equal(local.rowCount,3);
  assert.equal(local.columnCount,11);
  assert.deepEqual(external,[]);
  await page.check('input[value="nested"]');
  const unpacked = await exportWorkbook('nested');
  assert.equal(unpacked.getCell('B3').value, 'Nested NAV request');
  assert.equal(local.getCell('B3').value, 'Email bundle');
  await page.screenshot({path:path.join(output,'completed.png'),fullPage:true,animations:'disabled'});
  await page.check('input[value="files"]');
  await page.setInputFiles('#files',[single]);
  assert.equal(await page.locator('#results').textContent(),'');
  await page.fill('#key','sk-synthetic-test');
  assert.match(await page.locator('#mode-badge').textContent(),/AI-assisted/);
  let release;
  const gate = new Promise(resolve => { release = resolve; });
  let received;
  const requestStarted = new Promise(resolve => { received = resolve; });
  await page.route('**/api/chat',async route => {
    received();
    await gate;
    await route.fulfill({status:200,contentType:'application/json',body:JSON.stringify({choices:[{message:{content:JSON.stringify({summary:'Please follow up on the request.',issue_excerpt_id:1,requestor:{name:null,evidence:null},follow_up_by:[],urgent:{value:false,evidence:null}})}}]})});
  });
  const pending = page.waitForEvent('download');
  await page.click('#go');
  await requestStarted;
  assert.equal(await page.locator('#waiting').isVisible(),true);
  for (const id of ['go','files','key','url','model']) assert.equal(await page.locator('#'+id).isDisabled(),true);
  assert.equal(await page.locator('#export-panel').getAttribute('aria-busy'),'true');
  await page.screenshot({path:path.join(output,'loading.png'),fullPage:true,animations:'disabled'});
  release();
  await (await pending).saveAs(path.join(output,'ai.xlsx'));
  await page.waitForFunction(() => document.querySelector('#export-panel').dataset.state === 'success');
  assert.equal(await page.locator('#waiting').isVisible(),false);
  assert.equal(await page.locator('#key').isEnabled(),true);
  await page.unroute('**/api/chat');
  await page.route('**/api/chat',route => route.fulfill({status:401,contentType:'application/json',body:JSON.stringify({error:{message:'Invalid test key'}})}));
  let downloads = 0;
  page.on('download',() => downloads++);
  page.once('dialog',dialog => dialog.dismiss());
  await page.click('#go');
  await page.waitForFunction(() => document.querySelector('#export-panel').dataset.state === 'error');
  assert.equal(downloads,0);
  assert.equal(await page.locator('#waiting').isVisible(),false);
  assert.equal(await page.locator('#go').isEnabled(),true);
  assert.equal(await page.locator('#ai-error').isVisible(),true);
  page.once('dialog',dialog => dialog.accept());
  await exportWorkbook('approved-fallback');
  await page.fill('#key','');
  await page.setInputFiles('#files',{name:'broken.msg',mimeType:'application/octet-stream',buffer:Buffer.from('not a msg')});
  await page.click('#go');
  await page.waitForFunction(() => document.querySelector('#export-panel').dataset.state === 'error');
  assert.match(await page.locator('#status').textContent(),/No Excel file generated/);
  await page.reload();
  for (const width of [390,320,768,1440]) {
    await page.setViewportSize({width,height:900});
    assert.equal(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth),true,`horizontal overflow at ${width}`);
    if (width === 390) await page.screenshot({path:path.join(output,'mobile.png'),fullPage:true,animations:'disabled'});
  }
  await page.emulateMedia({reducedMotion:'reduce'});
  assert.equal(await page.locator('.loading-pages span').first().evaluate(el => getComputedStyle(el).animationName),'none');
  assert.deepEqual(errors,[]);
  console.log('PASS: desktop/mobile layouts, offline and nested exports, AI loading, success, cancel, approved fallback, malformed file, download reset, reduced motion; no page errors.');
} finally {
  await browser.close();
  server.close();
}

