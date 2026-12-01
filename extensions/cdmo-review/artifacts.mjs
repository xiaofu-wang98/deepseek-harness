import {readFile} from 'node:fs/promises';
import {randomBytes} from 'node:crypto';
import path from 'node:path';
// Reuse the official HTTP carrier; expose only one generated HTML, never arbitrary paths.
export function artifactPublisher(ctx,root){
 const links=new Map();
 return function publish(run){
  if(links.has(run))return links.get(run);
  if(!/^[a-f0-9]{24}$/.test(run))throw new Error('Invalid artifact run');
  const server=ctx.get?.('webServer');
  if(!server)return null;
  const route='/cdmo-result/'+randomBytes(24).toString('hex')+'/review.html';
  const dispose=server.register({kind:'exact',path:route,async handler(req,res){
   if(req.method!=='GET'){res.writeHead(405);res.end();return;}
   try{
    const content=await readFile(path.join(root,'workspace/output/harness',run,'review.html'));
    res.writeHead(200,{'Content-Type':'text/html; charset=utf-8','Cache-Control':'no-store',
     'Referrer-Policy':'no-referrer','X-Content-Type-Options':'nosniff',
     'Content-Security-Policy':"sandbox; default-src 'none'; style-src 'unsafe-inline'"});
    res.end(content);
   }catch{res.writeHead(404);res.end('Review artifact unavailable');}
  }});
  ctx.on('dispose',dispose);
  const url=`http://127.0.0.1:${server.port}${route}`;
  links.set(run,url);return url;
 };
}
