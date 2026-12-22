// Runs spec/browser/*.spec.js against dist/exceljs.js in headless Chrome/Edge.
// Build first (npm run build). CHROME_PATH must point at the browser, e.g.
//   CHROME_PATH=/usr/bin/google-chrome npm run test:jasmine

const fs = require('fs');
const path = require('path');
const {pathToFileURL} = require('url');
const puppeteer = require('puppeteer-core');

const root = path.resolve(__dirname, '..');
const jasmineDir = path.dirname(
  require.resolve('jasmine-core/lib/jasmine-core/jasmine.js')
);
const runnerFile = path.join(root, 'build/web/runner.html');
const TIMEOUT = 60000;

function scriptTag(file) {
  return `<script src="${pathToFileURL(file).href}"></script>`;
}

function writeRunner() {
  const reporter = `
    const env = jasmine.getEnv();
    env.addReporter({
      specDone: r => window.reportSpec({
        fullName: r.fullName,
        status: r.status,
        failures: r.failedExpectations.map(f => f.message + '\\n' + f.stack),
      }),
      jasmineDone: r => window.reportDone({
        overallStatus: r.overallStatus,
        incompleteReason: r.incompleteReason,
        failures: r.failedExpectations.map(f => f.message),
      }),
    });
    window.addEventListener('load', () => env.execute());`;
  const html = [
    '<!doctype html><html><head><meta charset="utf-8"></head><body>',
    scriptTag(path.join(jasmineDir, 'jasmine.js')),
    scriptTag(path.join(jasmineDir, 'jasmine-html.js')),
    scriptTag(path.join(jasmineDir, 'boot0.js')),
    `<script>${reporter}</script>`,
    scriptTag(path.join(root, 'dist/exceljs.js')),
    scriptTag(path.join(root, 'build/web/exceljs.spec.js')),
    '</body></html>',
  ].join('\n');
  fs.writeFileSync(runnerFile, html);
}

async function main() {
  const executablePath = process.env.CHROME_PATH;
  if (!executablePath) {
    throw new Error('Set CHROME_PATH to a Chrome or Edge executable');
  }
  for (const file of ['dist/exceljs.js', 'build/web/exceljs.spec.js']) {
    if (!fs.existsSync(path.join(root, file))) {
      throw new Error(`${file} is missing; run npm run build first`);
    }
  }
  writeRunner();

  const browser = await puppeteer.launch({
    executablePath,
    args: process.platform === 'linux' ? ['--no-sandbox'] : [],
  });
  let failed = 0;
  let passed = 0;
  try {
    const page = await browser.newPage();
    let resolveDone;
    let rejectDone;
    const done = new Promise((resolve, reject) => {
      resolveDone = resolve;
      rejectDone = reject;
    });
    // awaited below via Promise.race; avoid an unhandled rejection before then
    done.catch(() => {});
    page.on('pageerror', error => rejectDone(error));
    page.on('error', error => rejectDone(error));
    page.on('console', msg => console.warn(`  [browser] ${msg.text()}`));
    await page.exposeFunction('reportDone', result => resolveDone(result));
    await page.exposeFunction('reportSpec', spec => {
      if (spec.status === 'failed') {
        failed++;
        console.warn(
          `  ✗ ${spec.fullName}\n    ${spec.failures.join('\n    ')}`
        );
      } else if (spec.status === 'passed') {
        passed++;
        console.warn(`  ✓ ${spec.fullName}`);
      } else {
        console.warn(`  - ${spec.fullName} (${spec.status})`);
      }
    });
    await page.goto(pathToFileURL(runnerFile).href);

    let timer;
    const timeout = new Promise((resolve, reject) => {
      timer = setTimeout(
        () => reject(new Error(`browser specs timed out after ${TIMEOUT}ms`)),
        TIMEOUT
      );
    });
    const result = await Promise.race([done, timeout]);
    clearTimeout(timer);

    console.warn(
      `\n${passed} passed, ${failed} failed (${result.overallStatus})`
    );
    if (result.failures.length) {
      console.warn(result.failures.join('\n'));
    }
    if (result.overallStatus !== 'passed' || failed || !passed) {
      process.exitCode = 1;
    }
  } finally {
    await browser.close();
  }
}

main().catch(error => {
  console.warn(error.stack || error);
  process.exitCode = 1;
});
