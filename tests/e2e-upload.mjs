import { createRequire } from 'node:module';
import path from 'node:path';

const dependencyRoot=process.env.CODEX_WORKSPACE_NODE_MODULES;
if(!dependencyRoot)throw new Error('CODEX_WORKSPACE_NODE_MODULES is required for this optional browser test');
const require=createRequire(path.join(dependencyRoot,'package.json'));
const {chromium}=require('playwright');

const browser=await chromium.launch({headless:true});
try{
 const page=await browser.newPage();
 const diagnostics=[];
 page.on('console',message=>diagnostics.push(`console ${message.type()}: ${message.text()}`));
 page.on('pageerror',error=>diagnostics.push(`pageerror: ${error.message}`));
 page.on('requestfailed',request=>diagnostics.push(`requestfailed: ${request.url()} ${request.failure()?.errorText}`));
 await page.goto(process.argv[2]);
 await page.waitForLoadState('networkidle');
 const button=page.getByRole('button',{name:'上传审核文件'});
 try{await button.waitFor({state:'visible',timeout:10000});}
 catch(error){
  const buttons=await page.getByRole('button').allTextContents();
  const body=(await page.locator('body').innerText()).slice(0,4000);
  throw new Error(`upload control missing; diagnostics=${JSON.stringify(diagnostics)}; buttons=${JSON.stringify(buttons)}; body=${body}`,{cause:error});
 }
 await button.click();
 await page.getByRole('button',{name:/审核报告/}).click();
 await page.locator('[data-adqc-upload-input]').setInputFiles(path.resolve('tests/fixtures/implanted-errors.docx'));
 await page.getByText(/已加入 1 个文件/).waitFor({state:'visible'});
 const draft=await page.locator('[contenteditable="true"]').first().innerText();
 if(!draft.includes('请审核以下报告文件'))throw new Error(`upload prompt missing: ${draft}`);
 const match=draft.match(/@workspace\/input\/[^\r\n]+\.docx/);
 if(!match)throw new Error(`canonical upload path missing: ${draft}`);
 process.stdout.write(match[0].slice(1));
}finally{await browser.close();}
