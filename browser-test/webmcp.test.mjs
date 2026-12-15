/*
 * Checks the library against WebMCP in a real Chrome, because the API is a draft and still changes.
 * Uses the installed Chrome. Set CHROME_PATH to use another one.
 */
import assert from 'node:assert/strict';
import { createServer } from 'node:http';
import { after, before, beforeEach, test } from 'node:test';
import { setTimeout as delay } from 'node:timers/promises';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';
import puppeteer from 'puppeteer-core';

let browser;
let page;
let server;
let url;

before(async () => {
  const bundle = await build({
    entryPoints: [fileURLToPath(new URL('page.ts', import.meta.url))],
    bundle: true,
    write: false,
    define: { 'process.env.NODE_ENV': '"production"' }
  });
  const script = bundle.outputFiles[0].text;
  server = createServer((request, response) => {
    const isScript = request.url === '/page.js';
    response.setHeader('Content-Type', isScript ? 'text/javascript' : 'text/html');
    response.end(isScript ? script : '<!doctype html><title>Test</title><body><script src="/page.js"></script>');
  });
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
  // WebMCP needs a secure context, which localhost is.
  url = `http://localhost:${server.address().port}/`;

  const { CHROME_PATH } = process.env;
  browser = await puppeteer.launch({
    ...(CHROME_PATH ? { executablePath: CHROME_PATH } : { channel: 'chrome' }),
    args: ['--enable-features=WebMCP']
  });
  console.log(await browser.version());
});

after(async () => {
  await browser?.close();
  server?.close();
});

beforeEach(async () => {
  await page?.close();
  page = await browser.newPage();
  await page.goto(url);
  assert.ok(
    await page.evaluate(() => typeof document.modelContext?.registerTool === 'function'),
    'Chrome has no document.modelContext.registerTool. The flag or the API has changed.'
  );
  await page.waitForFunction(() => window.registry.list().every((tool) => tool.browserStatus !== 'pending'));
});

/** Calls a tool through the browser and returns the library's result. */
const call = (name, input) =>
  page.evaluate(
    async (toolName, toolInput) => {
      const tool = (await document.modelContext.getTools()).find((entry) => entry.name === toolName);
      return JSON.parse(await document.modelContext.executeTool(tool, toolInput));
    },
    name,
    input
  );
const toolNames = () =>
  page.evaluate(async () => (await document.modelContext.getTools()).map((tool) => tool.name).sort());
const writes = () => page.evaluate(() => window.writes);

test('Chrome lists the tools with their schema', async () => {
  assert.deepEqual(await toolNames(), ['test.greeting.get', 'test.note.add', 'test.widget.get']);
  assert.deepEqual(await page.evaluate(() => window.registry.list().map((tool) => tool.browserStatus)), [
    'registered',
    'registered',
    'registered'
  ]);
});

test('a call returns the result, and invalid input is refused', async () => {
  assert.deepEqual(await call('test.greeting.get', { name: 'Ada' }), { ok: true, data: { greeting: 'Hello Ada' } });
  const { ok, error } = await call('test.greeting.get', { name: 5 });
  assert.equal(ok, false);
  assert.equal(error.code, 'INVALID_INPUT');
});

test('an unregistered tool disappears and can be registered again', async () => {
  await page.evaluate(() => window.read.unregister());
  assert.deepEqual(await toolNames(), ['test.note.add', 'test.widget.get']);
  await page.evaluate(() =>
    window.registry.register(
      {
        name: 'test.greeting.get',
        description: 'Second version.',
        access: 'read',
        inputSchema: { type: 'object' },
        execute: () => 'again'
      },
      { owner: 'test' }
    )
  );
  await page.waitForFunction(() => window.registry.list()[0].browserStatus === 'registered');
  assert.deepEqual(await call('test.greeting.get', {}), { ok: true, data: 'again' });
});

test('calls go to the instance the user last clicked in or moved the focus to', async () => {
  const answers = [await call('test.widget.get', {})];
  await page.click('#one');
  answers.push(await call('test.widget.get', {}));
  await page.keyboard.press('Tab');
  answers.push(await call('test.widget.get', {}));
  assert.deepEqual(answers.map(({ data }) => data), ['two', 'one', 'two']);
});

test('a write waits for a real click on Allow', async () => {
  const result = call('test.note.add', { text: 'Hi' });
  const allow = await page.waitForSelector('::-p-xpath(//button[normalize-space()="Allow"])');
  // The dialog ignores clicks in its first half second, so wait to be sure the script is what is refused.
  await delay(800);
  await allow.evaluate((button) => button.click());
  await delay(200);
  assert.deepEqual(await writes(), []);

  await allow.click();
  assert.deepEqual(await result, { ok: true, data: { added: true } });
  assert.deepEqual(await writes(), [{ text: 'Hi' }]);
});

test('a write does not run when the user cancels', async () => {
  const result = call('test.note.add', { text: 'Hi' });
  const cancel = await page.waitForSelector('::-p-xpath(//button[normalize-space()="Cancel"])');
  await cancel.click();
  assert.equal((await result).error.code, 'USER_DECLINED');
  assert.deepEqual(await writes(), []);
});
