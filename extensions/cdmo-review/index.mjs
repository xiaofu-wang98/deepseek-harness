import { spawn } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import path from 'node:path';
import { mkdir, appendFile } from 'node:fs/promises';
import { createHash } from 'node:crypto';
import { defineTool } from '@deepseek-ai/dsh-tools';
import { artifactPublisher } from './artifacts.mjs';
import { apply as applySop, classifyTurn, inSopMode } from '../cdmo-sop/index.mjs';
import { schemas } from './schemas.mjs';
import { createUserMessage } from '@deepseek-ai/dsh-llm';
export const name='cdmo-review';
export const inject=['tools'];
const root=path.resolve(path.dirname(fileURLToPath(import.meta.url)),'../..');
async function logFailure(s,tool,payload,error){
 const rid=payload?.run_id??s.run;
 const directory=rid===s.run&&typeof rid==='string'&&/^[a-f0-9]{24}$/.test(rid)?path.join(s.workspaceRoot,'workspace/output/harness',rid):path.join(s.workspaceRoot,'workspace/output/tool-errors');
 await mkdir(directory,{recursive:true});
 const ownerHash=createHash('sha256').update(s.owner).digest('hex').slice(0,16);
 const record={time:new Date().toISOString(),session:ownerHash,tool,args:payload??null,error:error.message};
 const text=JSON.stringify(record,(k,v)=>/api.?key|authorization|password|token/i.test(k)?'[redacted]':v);
 await appendFile(path.join(directory,`tool-errors-${ownerHash}.jsonl`),text+'\n','utf8');
}
export function continuationNeeded(status){return Boolean(status.pending_projects||status.finalized===false);}
function compact(value,limit=180){const text=String(value??'').replace(/\s+/g,' ').trim();return text.length>limit?text.slice(0,limit-1)+'…':text;}
export function buildFinalReplyPrompt(result){
 const summary=result?.final_summary??{};
 const priorities=(summary.priority_findings??[]).map((item,index)=>`${index+1}. [${item.severity||'待确认'}] ${compact(typeof item.location==='string'?item.location:JSON.stringify(item.location),100)}；问题：${compact(item.mismatch)}；建议：${compact(item.suggestion)}`).join('\n');
 const unfinished=(result?.unfinished_projects??[]).join('；')||'无';
 return `审核文件已经落盘并生成 HTML。现在只输出一次面向用户的中文终稿，不调用工具、不继续分析。\n状态：${result?.status??'unknown'}；已确认问题 ${summary.confirmed_issues??result?.finding_count??0}（重大 ${summary.major??0}，一般 ${summary.minor??0}）；行动性待确认 ${summary.actionable_confirmations??0}；限制 ${summary.limitations??result?.limitation_count??0}；未完成范围：${unfinished}。\n需要快速修改的重点：\n${priorities||'没有已确认或行动性问题。'}\nHTML：${result?.html_url??result?.html_path??'未生成'}\n终稿必须先用2—6条简短要点概括重大问题或最优先修改项，说明位置、具体问题和修改方向；然后给出上述计数、未完成范围及可点击 HTML 链接。不得只回复链接，不得声称未完成范围已通过。`;
}
const descriptions={
 list_inputs:'List actual input DOCX and XLSX paths with file type. Multiple candidates require user selection; never guess report, protocol, or raw-data roles.',
 lightweight_open:'Open an ADQC report review, optionally with either one protocol or one reference report, plus XLSX raw-data sources. Multi-source roles must be shown to the user and explicitly confirmed before inputs_confirmed=true.',
 lightweight_read:'Read global context, a paragraph page, a table, or bounded Excel source rows. Excel raw_source accepts its alias, registered filename, or registered path; raw_match_mode supports bounded any/all lookup, then raw_row_start reads an exact verification window. Paragraph and table cursors are independent; table headers and footnotes repeat on every page.',
 lightweight_compute:'Batch deterministic calculations using parsed table IDs and original row/column cells. Supports cross-row, cross-column and fixed-reference inputs without model transcription.',
 lightweight_save:'Checkpoint one or up to twelve reviewed units. Normal content needs no no-conflict records. Findings retain automatic source locations.',
 lightweight_finalize:'Finalize only after all review units are saved. If work remains, return the next pending project without closing the run; partial work is never reported as passed.'
};

function createReviewWorker(workspaceRoot, executable){
let worker=null,workerBuffer='',workerErrors='',activeRequest=null,workerQueue=Promise.resolve(),idleTimer=null;
function stopWorker(){clearTimeout(idleTimer);idleTimer=null;if(worker){worker.kill();worker=null;}workerBuffer='';workerErrors='';}
function ensureWorker(){
 if(worker)return worker;
 worker=spawn(executable,[path.join(root,'src/cdmo_review/harness_engine.py'),'--server'],{cwd:root,windowsHide:true,env:{...process.env,PYTHONUTF8:'1',CDMO_WORKSPACE_ROOT:workspaceRoot},stdio:['pipe','pipe','pipe']});
 worker.stdout.setEncoding('utf8');worker.stderr.setEncoding('utf8');
 worker.stdout.on('data',chunk=>{
  workerBuffer+=chunk;
  for(let nl;(nl=workerBuffer.indexOf('\n'))>=0;){
   const line=workerBuffer.slice(0,nl);workerBuffer=workerBuffer.slice(nl+1);if(!line.trim())continue;
   const pending=activeRequest;activeRequest=null;if(!pending)continue;
   clearTimeout(pending.timer);pending.signal?.removeEventListener('abort',pending.abort);
   try{const response=JSON.parse(line);response.ok?pending.resolve(JSON.stringify(response.result)):pending.reject(new Error(JSON.stringify({error:response.error})));}
   catch(error){pending.reject(new Error('Invalid worker response: '+error.message));}
   idleTimer=setTimeout(stopWorker,60000);idleTimer.unref?.();
  }
 });
 worker.stderr.on('data',chunk=>{workerErrors=(workerErrors+chunk).slice(-4000);});
 const ownedWorker=worker;
 worker.on('close',()=>{if(worker!==ownedWorker)return;const pending=activeRequest;activeRequest=null;worker=null;if(pending){clearTimeout(pending.timer);pending.reject(new Error(workerErrors||'Python worker stopped'));}});
 worker.on('error',error=>{if(worker!==ownedWorker)return;const pending=activeRequest;activeRequest=null;worker=null;if(pending)pending.reject(error);});
 worker.unref?.();worker.stdout.unref?.();worker.stderr.unref?.();worker.stdin.unref?.();
 return worker;
}
function invokePython(request,signal){return new Promise((resolve,reject)=>{
 if(signal?.aborted){reject(new Error('Cancelled'));return;}
 clearTimeout(idleTimer);idleTimer=null;
 const child=ensureWorker();
 const abort=()=>{const pending=activeRequest;activeRequest=null;stopWorker();if(pending)pending.reject(new Error('Cancelled'));};
 const timer=setTimeout(()=>{const pending=activeRequest;activeRequest=null;stopWorker();if(pending)pending.reject(new Error('Tool timed out'));},60000);
 timer.unref?.();activeRequest={resolve,reject,timer,signal,abort};signal?.addEventListener('abort',abort,{once:true});
 child.stdin.write(JSON.stringify(request)+'\n');
});}
function python(tool,args,owner,signal,runtime_budget){
 const run=()=>invokePython({tool,args,owner,runtime_budget},signal);
 const result=workerQueue.catch(()=>{}).then(run);workerQueue=result;return result;
}
function close(){
 const pending=activeRequest;activeRequest=null;
 if(pending){
  clearTimeout(pending.timer);
  pending.signal?.removeEventListener('abort',pending.abort);
  pending.reject(new Error('Review plug-in disposed'));
 }
 stopWorker();
}
return {python, close};
}
export function apply(ctx, options={}){
 options??={};
 const sop=applySop(ctx,{...options,managedByReview:true});
 const workspaceRoot=path.resolve(options.workspaceRoot||process.env.CDMO_WORKSPACE_ROOT||root);
 const worker=createReviewWorker(workspaceRoot,options.python||process.env.CDMO_PYTHON||'python');
 const {python}=worker;
 const sessions=new Map();
 ctx.on('dispose',()=>{for(const s of sessions.values())clear(s);worker.close();sop.close();});
 const publish=artifactPublisher(ctx,workspaceRoot);
 const seconds=Math.max(0,Number(process.env.CDMO_REVIEW_SECONDS??600));
 const configuredCalls=Math.max(0,Number(process.env.CDMO_REVIEW_CALLS??200));
 const continuousSeconds=Math.max(0,Number(process.env.CDMO_CONTINUOUS_SECONDS??1200));
 // The review limit and the per-continuation checkpoint are independent. Either can be disabled.
 const turnSeconds=Math.min(seconds||Infinity,continuousSeconds||Infinity);
 const turnDeadline=()=>Date.now()+turnSeconds*1000;
 const stallCalls=Math.max(20,Number(process.env.CDMO_STALL_CALLS??120));
 const limit=configuredCalls===0?Number.MAX_SAFE_INTEGER:configuredCalls;
  function entry(agent){const owner=String(agent.session.id??agent.id);let s=sessions.get(owner);if(!s){s={owner,agent,workspaceRoot,queue:Promise.resolve(),attempts:0,steps:0,run:null,closed:false,stopCount:0,noActionStops:0,lastToolStep:0,toolRestriction:null,answerTextSeen:false,finalAnswerSeen:false,finalResponseAttempts:0};sessions.set(owner,s);}return s;}
  function enqueue(s,work){const p=s.queue.catch(()=>{}).then(work);s.queue=p;return p;}
  async function snapshot(s,reason,announce=true){
   if(!s.run)return;
  const result=JSON.parse(await enqueue(s,()=>python('_lightweight_snapshot',{run_id:s.run},s.owner,undefined,{remaining_calls:Math.max(0,limit-s.attempts),deadline_at:(s.deadline??Date.now())/1000})));
  const link=result.html_path?publish(s.run):null;if(link)result.html_url=link;
  const pending=result.pending_projects??0;
  process.stderr.write(`[CDMO] ${reason}; status=${result.status}; pending=${pending}; ${result.html_path}\n`);
   if(announce){
    const url=result.html_url??result.html_path?.replaceAll('\\','/');
    const summary=url?'[打开本次 HTML]('+url+')':'HTML 暂未生成';
    s.agent.session.append('user/message',createUserMessage({content:[{type:'text',
     text:'审核状态：'+result.status+'；未完成范围 '+pending+'。'+reason+'。结果：'+summary}],source:{kind:'plugin',plugin:name}}),{surfaceOp:'append'});
   }
  return result;
 }
 function startTimer(s){
  if(s.timer||s.closed)return;
  s.deadline??=turnDeadline();
  if(!Number.isFinite(s.deadline))return;
  s.timer=setTimeout(()=>{if(inSopMode(s.agent)){clear(s);return;}s.closed=true;s.pauseReason='连续运行检查点';process.stderr.write('[CDMO] 到达连续运行检查点，已取消模型请求并保存部分结果。\n');s.agent.cancel(new Error('到达连续运行检查点，已保存部分结果；在本会话回复“继续”可续审'));void snapshot(s,'连续运行检查点').catch(e=>process.stderr.write(`保存失败: ${e.message}\n`));},Math.max(1,s.deadline-Date.now()));
  s.timer.unref?.();
 }
 function clear(s){clearTimeout(s.timer);s.timer=null;}
 ctx.on('agent/pre-step',async({agent,messages,turn},next)=>{
  classifyTurn(agent,messages,turn);
  if(inSopMode(agent)){const previous=sessions.get(String(agent.session.id??agent.id));if(previous)clear(previous);return next();}
  const s=entry(agent);
  if(messages?.some(m=>m.source?.kind==='user')&&(s.userTurn!==turn||s.closed||s.finalResult)){
    clear(s);s.userTurn=turn;s.closed=false;s.failure=null;s.finalResult=null;s.finalResponseRequested=false;s.answerTextSeen=false;s.finalAnswerSeen=false;s.finalResponseAttempts=0;
    s.attempts=0;s.steps=0;s.stopCount=0;s.noActionStops=0;s.lastToolStep=0;s.deadline=turnDeadline();
   s.lastPending=null;s.lastProgressAttempt=0;s.pauseReason=null;
   if(!s.run)s.run=JSON.parse(await enqueue(s,()=>python('_find_owned_run',{},s.owner))).run_id;
  }
  return next();
 });
 ctx.on('session/event',(session,event)=>{
  if(!['assistant/message','assistant/attempt','request/header'].includes(event.type))return;
  const s=sessions.get(String(session.id));if(!s)return;
  if(inSopMode(s.agent))return;
  if(event.type==='assistant/message'){
   const hasText=event.data?.message?.content?.some(block=>block.type==='text'&&String(block.text??'').trim());
   if(hasText){s.answerTextSeen=true;if(s.finalResult)s.finalAnswerSeen=true;}
  }
  const record={time:event.time,type:event.type,step:event.data.step??null,usage:event.data.usage??null};
  if(event.type==='request/header')record.request=event.data;
  const directory=s.run?path.join(workspaceRoot,'workspace/output/harness',s.run):path.join(workspaceRoot,'workspace/output/metrics');
  const filename='requests-'+createHash('sha256').update(s.owner).digest('hex').slice(0,16)+'.jsonl';
  void enqueue(s,async()=>{await mkdir(directory,{recursive:true});await appendFile(path.join(directory,filename),JSON.stringify(record,(k,v)=>/api.?key|authorization|password|token$/i.test(k)?'[redacted]':v)+'\n','utf8');});
 });
 ctx.on('agent/request',async({agent},next)=>{
  if(inSopMode(agent))return next();
  const s=entry(agent);
  if(s.finalResult){
   if(s.finalResponseAttempts>=2)throw new Error('Final summary could not be emitted after two bounded attempts; open the generated HTML path from the saved result.');
   s.finalResponseRequested=true;s.finalResponseAttempts++;
   return {...await next(),reasoningEffort:'off',maxTokens:1536};
  }
  startTimer(s);s.steps++;
  if(s.closed||s.steps>limit+2||s.attempts>=limit){
   clear(s);s.closed=true;
   const saved=await snapshot(s,(s.pauseReason??'本轮已暂停')+'；在本会话回复“继续”可沿用账本续审');
   if(saved){s.finalResult=saved;s.finalResponseRequested=true;return {...await next(),reasoningEffort:'off',maxTokens:1024};}
   throw new Error(s.failure?'上一轮模型请求失败：'+s.failure+'；可在本会话继续。':'本轮预算已用完，尚未打开报告；可在本会话继续。');
  }
   const config=await next();const output={...config,maxTokens:Math.min(config.maxTokens??8192,Number(process.env.CDMO_MAX_OUTPUT_TOKENS)||8192)};
   if(s.noActionStops>0){output.reasoningEffort=s.noActionStops>1?'off':'low';output.maxTokens=Math.min(output.maxTokens,s.noActionStops>1?2048:4096);}
   return output;
 });
 ctx.on('agent/turn-stopping',async({agent})=>{
  if(inSopMode(agent))return sop.onTurnStopping(agent);
  const s=entry(agent);
  if(s.finalResult){
   clear(s);
   if(s.finalAnswerSeen){s.closed=true;return;}
   if(s.finalResponseAttempts<2){agent.steer(createUserMessage({content:[{type:'text',text:buildFinalReplyPrompt(s.finalResult)}],source:{kind:'plugin',plugin:name}}));return;}
   s.closed=true;return;
  }
  if(!s.run){clear(s);return;}
   const acted=s.lastToolStep===s.steps;if(acted)s.noActionStops=0;else s.noActionStops++;
   const status=await snapshot(s,'结束检查自动保存',false);
   if(continuationNeeded(status)&&!s.closed&&s.attempts<limit-5&&Date.now()<s.deadline-30000){
    s.stopCount++;
    const nextUnit=status.unfinished_projects?.[0];
    const text=(status.pending_projects===0
       ?'所有审核单元已保存。下一响应直接调用 lightweight_finalize，不再重新分析全文。'
       :`下一响应先执行工具，不再重新规划全文。只处理审核单元“${nextUnit}”：若正文已完整交付则不要重读；核验后立即 lightweight_save，可将多个已完成单元放入 items 批量保存。正常内容不登记。`);
   agent.steer(createUserMessage({content:[{type:'text',text}],source:{kind:'plugin',plugin:name}}));
  }else if(status.finalized&&!s.closed){
   if(s.answerTextSeen){clear(s);s.closed=true;return;}
   s.finalResult=status;s.finalResponseRequested=false;s.finalResponseAttempts=0;
   agent.steer(createUserMessage({content:[{type:'text',text:buildFinalReplyPrompt(status)}],source:{kind:'plugin',plugin:name}}));
  }else {clear(s);s.closed=true;}

 });
 ctx.on('agent/error',({agent,error})=>{if(inSopMode(agent))return;const s=entry(agent);s.failure=String(error?.message??error??'未知模型错误').slice(0,800);s.closed=true;clear(s);void snapshot(s,'模型或运行出错，未完成').catch(e=>process.stderr.write(`保存失败: ${e.message}\n`));});
 for(const [tool,parameters] of Object.entries(schemas))ctx.tools.register(defineTool({name:tool,description:descriptions[tool],
  parameters,output:{schema:{type:'string'},render:(_args,value)=>[{type:'text',text:value}]},
  async execute(args,exec){
   if(!exec.agent)throw new Error('Owning agent required');
   if(inSopMode(exec.agent))throw new Error('当前任务为 SOP 编制，请使用 sop_* 工具。');
   const s=entry(exec.agent);if(s.finalResult)throw new Error('Review finalized. Reply with final HTML link; no further tools.');startTimer(s);s.attempts++;
   if((s.closed||s.attempts>limit||Date.now()>s.deadline)&&tool!=='lightweight_finalize'){s.closed=true;throw new Error('本轮工具预算已用完；保存部分结果。用户在本会话回复“继续”即可续审。');}
   let result,payload;
   try{
    payload=args;
    if(s.run&&payload.run_id&&payload.run_id!==s.run)throw new Error('Run ID must match this session lightweight_open result');
    if(!s.run&&!['list_inputs','lightweight_open'].includes(tool))throw new Error('REVIEW_NOT_OPEN: call list_inputs then lightweight_open on the user-selected actual report; never invent run_id.');
    result=await enqueue(s,()=>python(tool,payload,s.owner,exec.signal,{remaining_calls:Math.max(0,limit-s.attempts+1),deadline_at:s.deadline/1000}));
   }
   catch(error){
    try{await logFailure(s,tool,payload,error);}catch(logError){process.stderr.write('Failed to persist tool error: '+logError.message+'\n');}
    throw error;
   }
    if(tool==='lightweight_open'){const opened=JSON.parse(result);if(opened.run_id)s.run=opened.run_id;}
    s.lastToolStep=s.steps;s.noActionStops=0;
   const observed=JSON.parse(result);
   observed.budget={remaining_calls:configuredCalls===0?null:Math.max(0,limit-s.attempts),remaining_seconds:seconds===0?null:Math.max(0,Math.ceil((s.deadline-Date.now())/1000)),unlimited_calls:configuredCalls===0,unlimited_time:seconds===0};
   if('remaining_calls' in observed)observed.remaining_calls=observed.budget.remaining_calls;
   if('remaining_seconds' in observed)observed.remaining_seconds=observed.budget.remaining_seconds;
   const pending=observed.progress?.pending_projects??observed.pending_projects;
   if(Number.isFinite(pending)){
    if(s.lastPending===null||pending<s.lastPending){s.lastPending=pending;s.lastProgressAttempt=s.attempts;}
    else if(s.attempts-s.lastProgressAttempt>=stallCalls){s.closed=true;s.pauseReason=`进度保护：连续 ${stallCalls} 次调用未减少待办`;}
   }
   result=JSON.stringify(observed);
   if(tool==='lightweight_finalize'){
    const value=JSON.parse(result);
    // A lightweight not-ready response is guidance, not a failed or completed finalize.
    if(value.finalized){
     value.html_url=publish(s.run);value.final_reply=buildFinalReplyPrompt(value);
     s.finalResult=value;s.finalAnswerSeen=false;s.finalResponseAttempts=0;clear(s);
    }
    result=JSON.stringify(value);
   }
   return result;
  }
 }));
}
