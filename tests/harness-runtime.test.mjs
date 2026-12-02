import {artifactPublisher} from '../extensions/cdmo-review/artifacts.mjs';
import {mkdtemp,mkdir,writeFile,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import path from 'node:path';
import test from 'node:test';
import assert from 'node:assert/strict';
import {apply,continuationNeeded,buildFinalReplyPrompt} from '../extensions/cdmo-review/index.mjs';
import {safeFilename,handleUpload} from '../extensions/adqc-upload/index.mjs';

function setup(){
 const hooks=new Map(),tools=new Map(),messages=[];let canceled;
 const agent={id:'test-runtime',session:{id:'test-runtime',append:(...x)=>messages.push(x)},cancel:e=>canceled=e};
 apply({on:(name,fn)=>hooks.set(name,fn),tools:{register:t=>tools.set(t.name,t)}});
 return {hooks,tools,agent,messages,get canceled(){return canceled;}};
}
test('whole-task timer cancels a stalled model before any tool',async t=>{
 t.mock.timers.enable({apis:['setTimeout','Date']});
 const s=setup();await s.hooks.get('agent/request')({agent:s.agent},async()=>({}));
 t.mock.timers.tick(1200001);
 assert.match(s.canceled.message,/检查点/);
 await assert.rejects(s.hooks.get('agent/request')({agent:s.agent},async()=>({})),/预算/);
});
test('stop without an opened report clears timer',async t=>{
 t.mock.timers.enable({apis:['setTimeout','Date']});
 const s=setup();await s.hooks.get('agent/request')({agent:s.agent},async()=>({}));
 await s.hooks.get('agent/turn-stopping')({agent:s.agent});
 t.mock.timers.tick(1200001);assert.equal(s.canceled,undefined);
});
test('native schema rejects missing fields before business execution',async t=>{
 t.mock.timers.enable({apis:['setTimeout','Date']});const s=setup();
 await assert.rejects(s.tools.get('lightweight_open').execute({payload:'broken'},{agent:s.agent}),/report/);
 assert.equal(s.tools.has('review_open'),false);
 assert.equal(s.tools.has('execute_table_check'),false);
 assert.equal(s.tools.has('lightweight_open'),true);
 assert.equal(s.tools.get('lightweight_open').parameters.properties.protocol.type,'string');
 assert.equal(s.tools.get('lightweight_open').parameters.properties.reference_report.type,'string');
 assert.equal(s.tools.get('lightweight_open').parameters.properties.raw_data.type,'array');
 assert.equal(s.tools.get('lightweight_open').parameters.properties.inputs_confirmed.type,'boolean');
  assert.equal(s.tools.has('lightweight_read'),true);
  assert.equal(s.tools.get('lightweight_read').parameters.properties.paragraph_offset.type,'integer');
  assert.equal(s.tools.get('lightweight_read').parameters.properties.include_relations.type,'boolean');
  assert.equal(s.tools.get('lightweight_read').parameters.properties.raw_terms.type,'array');
  assert.deepEqual(s.tools.get('lightweight_read').parameters.properties.raw_match_mode.enum,['any','all']);
  assert.equal(s.tools.get('lightweight_read').parameters.properties.raw_row_start.type,'integer');
 assert.equal(s.tools.has('lightweight_compute'),true);
 assert.equal(s.tools.has('lightweight_save'),true);
 assert.equal(s.tools.has('lightweight_finalize'),true);
});

test('ADQC upload validates Office names and writes a collision-safe input path',async()=>{
 assert.equal(safeFilename(encodeURIComponent('原始数据.xlsx')),'原始数据.xlsx');
 assert.throws(()=>safeFilename(encodeURIComponent('../bad.exe')),/只支持/);
 const name=`upload-${Date.now()}.docx`;
 const req={method:'POST',headers:{'x-adqc-filename':encodeURIComponent(name),'content-length':'6'},async *[Symbol.asyncIterator](){yield Buffer.from([0x50,0x4b,0x03,0x04,0,0]);}};
 let status,headers,body;const res={writeHead:(code,value)=>{status=code;headers=value;},end:value=>{body=value;}};
 await handleUpload(req,res,1024);
 const result=JSON.parse(body);assert.equal(status,201);assert.match(result.path,/^workspace\/input\//);assert.equal(headers['cache-control'],'no-store');
 await rm(path.resolve(result.path),{force:true});
});
test('business tool failures never create a plugin hard lock',async t=>{
 t.mock.timers.enable({apis:['setTimeout','Date']});const s=setup();
 const tool=s.tools.get('lightweight_read'),payload={run_id:'bad',global_context:true};
 for(let i=0;i<8;i++)await assert.rejects(tool.execute(payload,{agent:s.agent}),error=>{
  assert.match(error.message,/REVIEW_NOT_OPEN/);assert.doesNotMatch(error.message,/blocked|six failed|repeated twice/i);return true;
 });
 assert.deepEqual(await s.hooks.get('agent/request')({agent:s.agent},async()=>({ok:true})),{ok:true,maxTokens:8192});
});

test('finished selected batches do not hide whole-report pending work',()=>{
 assert.equal(continuationNeeded({pending_projects:2,finalized:false}),true);
  assert.equal(continuationNeeded({pending_projects:0,finalized:false}),true);
  assert.equal(continuationNeeded({pending_projects:0,finalized:true}),false);
});
test('official request waterfall caps generated tokens',async t=>{
 t.mock.timers.enable({apis:['setTimeout','Date']}); const s=setup();
 const result=await s.hooks.get('agent/request')({agent:s.agent},async()=>({maxTokens:30000,model:'test'}));
 assert.equal(result.maxTokens,8192); assert.equal(result.model,'test');
});
test('final reply prompt contains urgent summary and never degrades to an html-only reply',()=>{
 const prompt=buildFinalReplyPrompt({status:'complete',html_url:'http://127.0.0.1/result.html',unfinished_projects:[],final_summary:{confirmed_issues:2,major:1,minor:1,actionable_confirmations:0,limitations:0,priority_findings:[{severity:'major',location:'T017 R7',mismatch:'ppm方向相反',suggestion:'复算并修正报告值'}]}});
 assert.match(prompt,/T017 R7/);assert.match(prompt,/ppm方向相反/);assert.match(prompt,/复算并修正/);assert.match(prompt,/不得只回复链接/);assert.match(prompt,/http:\/\/127\.0\.0\.1\/result\.html/);
});

test('API failure remains distinguishable from exhausted budget',async t=>{
 t.mock.timers.enable({apis:['setTimeout','Date']}); const s=setup();
 s.hooks.get('agent/error')({agent:s.agent,error:new Error('400 context length exceeded')});
 await assert.rejects(s.hooks.get('agent/request')({agent:s.agent},async()=>({})),/400 context length exceeded/);
});

test('artifact carrier exposes only generated HTML with isolated browser policy',async()=>{
 const root=await mkdtemp(path.join(tmpdir(),'cdmo-artifact-'));const run='a'.repeat(24);let route;
 try{
  const folder=path.join(root,'workspace/output/harness',run);await mkdir(folder,{recursive:true});await writeFile(path.join(folder,'review.html'),'<html>test</html>');
  const publish=artifactPublisher({get:()=>({port:3093,register:r=>{route=r;return ()=>{};}}),on:()=>{}},root);
  const url=publish(run);assert.match(url,/http:\/\/127.0.0.1:3093\/cdmo-result\//);assert.equal(url,publish(run));
  let code,headers,body;const res={writeHead:(c,h)=>{code=c;headers=h;},end:b=>body=b};
  await route.handler({method:'GET'},res);assert.equal(code,200);assert.equal(body.toString(),'<html>test</html>');
  assert.match(headers['Content-Security-Policy'],/sandbox/);
  await route.handler({method:'POST'},res);assert.equal(code,405);
  assert.throws(()=>publish('../outside'),/Invalid artifact/);
 }finally{assert.ok(path.resolve(root).startsWith(path.resolve(tmpdir())+path.sep+'cdmo-artifact-'));await rm(root,{recursive:true,force:true});}
});
test('native calculation schema validates nested mapping before executing',async()=>{
 const s=setup();
 await assert.rejects(s.tools.get('lightweight_compute').execute({run_id:'bad',operations:[{operation:'difference',cells:[{table_id:'t',row:'wrong',column:1}]}]},{agent:s.agent}),/row/);
});

test('real user continuation resets pause; plugin steering does not',async t=>{
 t.mock.timers.enable({apis:['setTimeout','Date']});const s=setup();
 s.hooks.get('agent/error')({agent:s.agent,error:new Error('old failure')});
 await s.hooks.get('agent/pre-step')({agent:s.agent,turn:2,messages:[{source:{kind:'plugin'}}]},async()=>({}));
 await assert.rejects(s.hooks.get('agent/request')({agent:s.agent},async()=>({})),/old failure/);
 await s.hooks.get('agent/pre-step')({agent:s.agent,turn:2,messages:[{source:{kind:'user'}}]},async()=>({}));
 assert.equal((await s.hooks.get('agent/request')({agent:s.agent},async()=>({model:'test'}))).model,'test');
});

test('both review timers can be explicitly disabled',async t=>{
 t.mock.timers.enable({apis:['setTimeout','Date']});
 const previous=[process.env.CDMO_REVIEW_SECONDS,process.env.CDMO_CONTINUOUS_SECONDS];
 process.env.CDMO_REVIEW_SECONDS='0';
 process.env.CDMO_CONTINUOUS_SECONDS='0';
 try{
  const s=setup();
  await s.hooks.get('agent/request')({agent:s.agent},async()=>({}));
  t.mock.timers.tick(3600000);
  assert.equal(s.canceled,undefined);
 }finally{
  for(const [key,value] of [['CDMO_REVIEW_SECONDS',previous[0]],['CDMO_CONTINUOUS_SECONDS',previous[1]]]){
   if(value===undefined)delete process.env[key];
   else process.env[key]=value;
  }
 }
});

test('zero disables total budget but retains a continuous checkpoint',async t=>{
 t.mock.timers.enable({apis:['setTimeout','Date']});
 const previousSeconds=process.env.CDMO_REVIEW_SECONDS,previousCalls=process.env.CDMO_REVIEW_CALLS;
 process.env.CDMO_REVIEW_SECONDS='0';process.env.CDMO_REVIEW_CALLS='0';
 try{
  const s=setup();
  for(let i=0;i<600;i++)await s.hooks.get('agent/request')({agent:s.agent},async()=>({model:'test'}));
  t.mock.timers.tick(1200001);assert.match(s.canceled.message,/检查点/);
 }finally{
  if(previousSeconds===undefined)delete process.env.CDMO_REVIEW_SECONDS;else process.env.CDMO_REVIEW_SECONDS=previousSeconds;
  if(previousCalls===undefined)delete process.env.CDMO_REVIEW_CALLS;else process.env.CDMO_REVIEW_CALLS=previousCalls;
 }
});
