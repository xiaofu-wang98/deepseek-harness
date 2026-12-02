import { randomUUID } from 'node:crypto';
import { constants } from 'node:fs';
import { link, mkdir, open, rmdir, unlink } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import path from 'node:path';

export const name='adqc-upload';
export const inject=['webServer','connection'];
const projectRoot=path.resolve(path.dirname(fileURLToPath(import.meta.url)),'../..');
const reviewTypes = new Set(['.docx', '.xlsx']);
const sopTypes = new Map([
 ['report', new Set(['.docx'])],
 ['sop', new Set(['.docx'])],
 ['record', new Set(['.docx'])],
 ['ppt', new Set(['.pptx'])],
]);
const sopMaxBytes = 75 * 1024 * 1024;
const defaultMaxBytes=200*1024*1024;

export function safeFilename(encoded, supported=reviewTypes){
 let decoded;
 try{decoded=decodeURIComponent(String(encoded??''));}catch{throw new Error('文件名编码无效');}
 const base=path.basename(decoded).replace(/[<>:"/\\|?*\u0000-\u001f]/g,'_').trim().replace(/[. ]+$/g,'');
 const extension=path.extname(base).toLowerCase();
 let stem=path.basename(base,extension).trim().slice(0,140);
 if(!stem)stem='uploaded';
 if(!supported.has(extension))throw new Error('只支持 ' + [...supported].join(' / ') + ' 文件');
 return stem+extension;
}

async function receive(req,temp,maxBytes){
 const declared=Number(req.headers['content-length']??0);
 if(Number.isFinite(declared)&&declared>maxBytes)throw Object.assign(new Error('文件超过上传大小限制'),{status:413});
 const handle=await open(temp,constants.O_CREAT|constants.O_EXCL|constants.O_WRONLY,0o600);
 let total=0;let signature=Buffer.alloc(0);
 try{
  for await(const chunk of req){
   const bytes=Buffer.isBuffer(chunk)?chunk:Buffer.from(chunk);
   total+=bytes.length;
   if(total>maxBytes)throw Object.assign(new Error('文件超过上传大小限制'),{status:413});
   if(signature.length<4)signature=Buffer.concat([signature,bytes]).subarray(0,4);
   await handle.write(bytes);
  }
 }finally{await handle.close();}
 if(total===0)throw new Error('不能上传空文件');
 if(signature.length<4||signature[0]!==0x50||signature[1]!==0x4b||signature[2]!==0x03||signature[3]!==0x04)throw new Error('文件内容不是有效的 Office Open XML 压缩包');
 return total;
}

async function publishUnique(directory,temp,filename){
 const extension=path.extname(filename);const stem=path.basename(filename,extension);
 for(let index=1;index<10000;index++){
  const candidate=index===1?filename:`${stem} (${index})${extension}`;
  const destination=path.join(directory,candidate);
  try{await link(temp,destination);return {destination,filename:candidate};}
  catch(error){if(error?.code!=='EEXIST')throw error;}
 }
 throw new Error('无法生成不重复的上传文件名');
}

function json(res,status,value){
 const body=JSON.stringify(value);
 res.writeHead(status,{'content-type':'application/json; charset=utf-8','content-length':Buffer.byteLength(body),'cache-control':'no-store'});
 res.end(body);
}

export async function handleUpload(req,res,maxBytes=defaultMaxBytes,root=projectRoot){
 if(req.method!=='POST'){res.writeHead(405,{'allow':'POST'});res.end();return;}
 let temp;
 let uploadDirectory;
 try{
  const role = req.headers['x-adqc-upload-role'];
  if(role !== undefined && !sopTypes.has(role))throw new Error('无效的 SOP 上传文件角色');
  const filename = safeFilename(req.headers['x-adqc-filename'], role === undefined ? reviewTypes : sopTypes.get(role));
  const directory = role === undefined ? path.join(root,'workspace','input')
   : path.join(root,'workspace','uploads','sop',role,randomUUID());
  await mkdir(directory,{recursive:true});
  if(role !== undefined)uploadDirectory = directory;
  temp=path.join(directory,`.adqc-upload-${randomUUID()}.tmp`);
  const size=await receive(req,temp,role === undefined ? maxBytes : Math.min(maxBytes,sopMaxBytes));
  const saved=await publishUnique(directory,temp,filename);
  await unlink(temp);temp=undefined;
  json(res,201,{path:path.relative(root,saved.destination).split(path.sep).join('/'),filename:saved.filename,size});
 }catch(error){
  if(temp)await unlink(temp).catch(()=>{});
  if(uploadDirectory)await rmdir(uploadDirectory).catch(()=>{});
  json(res,error?.status??400,{error:error instanceof Error?error.message:String(error)});
 }
}

export function apply(ctx, options={}){
 options??={};
 const workspaceRoot=path.resolve(options.workspaceRoot||process.env.CDMO_WORKSPACE_ROOT||projectRoot);
 const configured=Number(process.env.CDMO_UPLOAD_MAX_BYTES||defaultMaxBytes);
 const maxBytes=Number.isFinite(configured)&&configured>0?configured:defaultMaxBytes;
 ctx.effect(()=>ctx.webServer.register({kind:'exact',path:'/adqc/upload',handler:async(req,res)=>{
  const rejection=ctx.connection.requestRejection(req);
  if(rejection){res.writeHead(rejection);res.end();return;}
  await handleUpload(req,res,maxBytes,workspaceRoot);
 }}),'adqc-upload: authenticated Office upload');
}
