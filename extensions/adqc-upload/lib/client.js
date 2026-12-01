window.__ModuleLoader__.load({
 id:"@adqc/upload",
 factory:(require)=>{
  var module={exports:{}};var exports=module.exports;
  Object.defineProperty(exports,Symbol.toStringTag,{value:"Module"});
  const React=require("react");
  const jsx=require("react/jsx-runtime");
  const css=`.adqcUpload{display:inline-flex;align-items:center;gap:6px}.adqcUploadButton{height:28px;border:1px solid var(--dsw-alias-border-subtle);border-radius:8px;background:var(--dsw-alias-background-primary);color:var(--dsw-alias-text-primary);padding:0 10px;cursor:pointer;font-size:12px;white-space:nowrap}.adqcUploadButton:hover:not(:disabled){border-color:var(--dsw-alias-border-strong);background:var(--dsw-alias-background-secondary)}.adqcUploadButton:disabled{opacity:.55;cursor:default}.adqcUploadStatus{max-width:180px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;font-size:11px;color:var(--dsw-alias-text-secondary)}.adqcUploadInput{display:none}`;
  if(typeof document!=="undefined"&&!document.querySelector('style[data-plugin-css="@adqc/upload"]')){
   const style=document.createElement("style");style.dataset.plugin="@adqc/upload";style.dataset.pluginCss="@adqc/upload";style.textContent=css;document.head.appendChild(style);
  }
  function UploadControl({useInput,inputActions}){
   const input=useInput((state)=>state);
   const picker=React.useRef(null);
   const draftRef=React.useRef(input.draft);draftRef.current=input.draft;
   const [busy,setBusy]=React.useState(false);
   const [status,setStatus]=React.useState("");
   const select=()=>picker.current?.click();
   const upload=async(event)=>{
    const files=Array.from(event.target.files||[]).slice(0,6);event.target.value="";
    if(!files.length)return;
    setBusy(true);setStatus(`正在上传 0/${files.length}`);
    try{
     const paths=[];
     for(let index=0;index<files.length;index++){
      const file=files[index];
      const response=await fetch('/adqc/upload',{method:'POST',credentials:'same-origin',headers:{'content-type':'application/octet-stream','x-adqc-filename':encodeURIComponent(file.name)},body:file});
      const result=await response.json().catch(()=>({error:`HTTP ${response.status}`}));
      if(!response.ok)throw new Error(`${file.name}：${result.error||`HTTP ${response.status}`}`);
      paths.push('@'+result.path);setStatus(`正在上传 ${index+1}/${files.length}`);
     }
     const lead=paths.length===1?'请审核以下报告文件：':'请先确认以下文件的报告、方案/参考报告及原始数据角色，确认后开始审核：';
     const block=lead+'\n'+paths.join('\n');
     const current=draftRef.current;
     inputActions.setDraft(current.trim()?current.replace(/\s+$/,'')+'\n'+block:block);
     setStatus(`已加入 ${paths.length} 个文件`);
    }catch(error){setStatus(error instanceof Error?error.message:String(error));}
    finally{setBusy(false);}
   };
   return jsx.jsxs("span",{className:"adqcUpload",children:[
    jsx.jsx("button",{type:"button",className:"adqcUploadButton",disabled:busy||input.phase!=="plain",onClick:select,"aria-label":"上传 Word 或 Excel 审核文件",title:"上传 .docx 或 .xlsx 到当前审核工作区",children:busy?"上传中…":"上传审核文件"}),
    jsx.jsx("input",{ref:picker,className:"adqcUploadInput",type:"file",accept:".docx,.xlsx",multiple:true,onChange:upload,"data-adqc-upload-input":true}),
    status?jsx.jsx("span",{className:"adqcUploadStatus",role:"status",title:status,children:status}):null
   ]});
  }
  const inject=["slots"];
  function apply(ctx){ctx.slots.inject("conversation.input.left",()=>ctx.slots.register({name:"conversation.input.left",id:"adqc-upload",order:80,label:"上传审核文件"},UploadControl));}
  exports.apply=apply;exports.inject=inject;return module.exports;
 }
});
