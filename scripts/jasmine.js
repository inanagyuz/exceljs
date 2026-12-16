const {chromium} = require('playwright-core');

async function run() {
  const browser = await chromium.launch({executablePath: process.env.CHROME_BIN || '/usr/bin/chromium'});
  try {
    const page = await browser.newPage();
    for (const file of ['jasmine.js', 'jasmine-html.js', 'boot0.js']) {
      await page.addScriptTag({path: require.resolve(`jasmine-core/lib/jasmine-core/${file}`)});
    }
    await page.addScriptTag({path: 'dist/exceljs.js'});
    await page.addScriptTag({path: 'spec/browser/exceljs.spec.js'});
    const result = await page.evaluate(async () => {
      const env = globalThis.jasmine.getEnv();
      const specs = [];
      env.addReporter({specDone: spec => specs.push([spec.fullName, spec.status, spec.failedExpectations])});
      const {overallStatus} = await env.execute();
      return {overallStatus, specs};
    });
    console.log(JSON.stringify(result, null, 2));
    if (result.overallStatus !== 'passed') process.exitCode = 1;
  } finally {
    await browser.close();
  }
}

run();
