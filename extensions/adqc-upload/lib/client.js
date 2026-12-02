window.__ModuleLoader__.load({
 id:"@adqc/upload",
 factory:(require)=>{
  const exports={};
  Object.defineProperty(exports,Symbol.toStringTag,{value:"Module"});
  const React=require("react");
  const jsx=require("react/jsx-runtime");
  const css=[
   ".adqcUpload{display:inline-flex;align-items:center;gap:6px}",
   ".adqcUploadButton,.adqcUploadDialog button{border:1px solid var(--dsw-alias-border-l3,#cbd5e1);border-radius:8px;background:var(--dsw-alias-bg-base,#fff);color:var(--dsw-alias-label-primary,#17283b);cursor:pointer}",
   ".adqcUploadButton{height:28px;padding:0 10px;font-size:12px;white-space:nowrap}",
   ".adqcUploadButton:hover:not(:disabled),.adqcUploadDialog button:hover:not(:disabled){border-color:var(--dsw-alias-border-l1,#607a9a);background:var(--dsw-alias-interactive-bg-hover-solid,#eef2f7)}",
   ".adqcUploadButton:disabled,.adqcUploadDialog button:disabled{opacity:.55;cursor:default}",
   ".adqcUploadStatus{max-width:180px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;font-size:11px;color:var(--dsw-alias-label-secondary,#4b5a6c)}",
   ".adqcUploadInput{display:none}",
   ".adqcUploadDialog{box-sizing:border-box;width:min(434px,calc(100vw - 28px));max-height:calc(100dvh - 36px);overflow:auto;padding:18px;border:1px solid var(--dsw-alias-border-l1,#607a9a);border-radius:12px;background:var(--dsw-alias-bg-base,#fff);color:var(--dsw-alias-label-primary,#17283b);font-size:13px}",
   ".adqcUploadDialog::backdrop{background:#10182565}",
   ".adqcUploadDialog h2{margin:0 0 12px;font-size:16px;font-weight:650}",
   ".adqcUploadDialog button{min-height:34px;padding:5px 10px;font:inherit}",
   ".adqcUploadDialog button:focus-visible,.adqcUploadDialog input:focus-visible{outline:2px solid var(--dsw-alias-border-l1,#607a9a);outline-offset:2px}",
   ".adqcUploadChoices{display:grid;gap:8px}",
   ".adqcUploadChoices button{text-align:left;padding:9px 11px}",
   ".adqcUploadChoices button span{display:block;font-size:11px;color:var(--dsw-alias-label-secondary,#4b5a6c);margin-top:3px}",
   ".adqcUploadRoles{display:grid;gap:9px}",
   ".adqcUploadRoles label{display:flex;flex-direction:column;gap:4px;min-width:0}",
   ".adqcUploadRoles input{box-sizing:border-box;max-width:100%;min-width:0;color:inherit;font:inherit}",
   ".adqcUploadRoles input[type=text]{min-height:30px;border:1px solid var(--dsw-alias-border-l3,#cbd5e1);border-radius:5px;padding:4px 7px;background:var(--dsw-alias-bg-base,#fff)}",
   ".adqcUploadActions{display:flex;justify-content:flex-end;gap:6px;margin-top:12px}",
   ".adqcUploadActions .adqcUploadConfirm{background:#2459a5;color:#fff;border-color:#2459a5}",
   ".adqcUploadActions .adqcUploadConfirm:hover:not(:disabled){background:#194a90;border-color:#194a90}",
   ".adqcUploadMessage{margin:10px 0 0;overflow-wrap:anywhere;color:var(--dsw-alias-label-secondary,#4b5a6c)}",
  ].join('');
  if(typeof document!=="undefined"&&!document.querySelector('style[data-plugin-css="@adqc/upload"]')){
   const style=document.createElement("style");
   style.dataset.plugin="@adqc/upload";
   style.dataset.pluginCss="@adqc/upload";
   style.textContent=css;
   document.head.appendChild(style);
  }

  const roles=[
   {id:'report', label:'AD 报告', extension:'.docx', required:true},
   {id:'sop', label:'主 SOP 空模板', extension:'.docx', required:true},
   {id:'record', label:'R01 空模板（可选）', extension:'.docx'},
   {id:'ppt', label:'补充 PPT（可选，最多 5 份）', extension:'.pptx', multiple:true},
  ];

  function UploadControl({useInput,inputActions}){
   const input=useInput(state=>state);
   const picker=React.useRef(null);
   const dialog=React.useRef(null);
   const draftRef=React.useRef(input.draft);
   draftRef.current=input.draft;
   const [busy,setBusy]=React.useState(false);
   const [status,setStatus]=React.useState("");
   const [message,setMessage]=React.useState("");
   const [sopForm,setSopForm]=React.useState(false);

   function show(){
    setSopForm(false);
    setMessage("");
    dialog.current.showModal();
   }

   function chooseReview(){
    dialog.current.close();
    picker.current?.click();
   }

   function addToDraft(text){
    const current=draftRef.current.trimEnd();
    inputActions.setDraft(current ? current+'\n'+text : text);
   }

   async function send(files, progress){
    setBusy(true);
    try{
     const uploaded=[];
     for(const [index,item] of files.entries()){
      progress('正在上传 '+(index+1)+'/'+files.length);
      const {file,role}=item;
      const headers={'content-type':'application/octet-stream','x-adqc-filename':encodeURIComponent(file.name)};
      if(role) headers['x-adqc-upload-role']=role;
      const response=await fetch('/adqc/upload',{method:'POST',credentials:'same-origin',headers,body:file});
      const result=await response.json().catch(()=>({error:'HTTP '+response.status}));
      if(!response.ok)throw new Error(file.name+'：'+(result.error||'HTTP '+response.status));
      uploaded.push({role,path:'@'+result.path});
     }
     return uploaded;
    }finally{
     setBusy(false);
    }
   }

   async function uploadReview(event){
    const selected=Array.from(event.target.files||[]).slice(0,6);
    event.target.value="";
    if(!selected.length)return;
    try{
     const uploaded=await send(selected.map(file=>({file})),setStatus);
     const lead=uploaded.length===1?'请审核以下报告文件：':'请先确认以下文件的报告、方案/参考报告及原始数据角色，确认后开始审核：';
     addToDraft(lead+'\n'+uploaded.map(item=>item.path).join('\n'));
     setStatus('已加入 '+uploaded.length+' 个文件');
    }catch(error){
     setStatus(error instanceof Error?error.message:String(error));
    }
   }

   async function uploadSop(){
    const fields=dialog.current;
    const files=[];
    for(const role of roles){
     const selected=Array.from(fields.querySelector('[data-adqc-sop-file="'+role.id+'"]').files);
     if(role.required&&!selected.length){setMessage('请选择'+role.label);return;}
     if(role.multiple&&selected.length>5){setMessage('补充 PPT 最多可上传 5 份');return;}
     files.push(...selected.map(file=>({file,role:role.id})));
    }
    const code=fields.querySelector('[data-adqc-project-code]').value.trim().toUpperCase();
    if(!code){setMessage('请输入项目号');return;}
    const documentNo=fields.querySelector('[data-adqc-document-no]').value.trim().toUpperCase();
    const recordNo=fields.querySelector('[data-adqc-record-no]').value.trim().toUpperCase();
    try{
     const uploaded=await send(files,setMessage);
     const names={report:'AD 报告',sop:'主 SOP 空模板',record:'R01 空模板',ppt:'补充 PPT'};
     const paired=uploaded.some(item=>item.role==='record');
     const lines=[
      paired?'请生成主 SOP 和 R01 草稿。':'请生成主 SOP 草稿。',
      '项目号：'+code,
      ...(documentNo?['主 SOP 文号：'+documentNo]:[]),
      ...(paired&&recordNo?['检测记录文号：'+recordNo]:[]),
      ...uploaded.map(item=>names[item.role]+'：'+item.path),
     ];
     addToDraft(lines.join('\n'));
     dialog.current.close();
     setStatus('已加入 '+uploaded.length+' 个 SOP 文件');
    }catch(error){
     setMessage(error instanceof Error?error.message:String(error));
    }
   }

   return jsx.jsxs("span",{className:"adqcUpload",children:[
    jsx.jsx("button",{type:"button",className:"adqcUploadButton",disabled:busy||input.phase!=="plain",
     onClick:show,"aria-label":"上传审核文件","aria-haspopup":"dialog",children:busy?"上传中…":"上传审核文件"}),
    jsx.jsx("input",{ref:picker,className:"adqcUploadInput",type:"file",accept:".docx,.xlsx",multiple:true,
     onChange:uploadReview,"data-adqc-upload-input":true}),
    status?jsx.jsx("span",{className:"adqcUploadStatus",role:"status",title:status,children:status}):null,
    jsx.jsxs("dialog",{ref:dialog,className:"adqcUploadDialog","aria-label":sopForm?"上传 SOP 文件":"选择上传用途",
     onCancel:event=>{if(busy)event.preventDefault();},
     children:[
      jsx.jsx("h2",{children:sopForm?"生成 SOP/R01":"选择上传用途"}),
      sopForm?jsx.jsxs("div",{className:"adqcUploadRoles",children:[
       ...roles.map(role=>jsx.jsxs("label",{children:[
        role.label,
        jsx.jsx("input",{type:"file",accept:role.extension,multiple:role.multiple,disabled:busy,onChange:()=>setMessage(""),"data-adqc-sop-file":role.id}),
       ]},role.id)),
       jsx.jsxs("label",{children:["项目号",jsx.jsx("input",{type:"text",placeholder:"IP999",maxLength:30,
        disabled:busy,onChange:()=>setMessage(""),"data-adqc-project-code":true})]}),
       jsx.jsxs("label",{children:["主 SOP 文号（可选）",jsx.jsx("input",{type:"text",placeholder:"SOP(C)-QC-IP999-1-003",
        maxLength:90,disabled:busy,onChange:()=>setMessage(""),"data-adqc-document-no":true})]}),
       jsx.jsxs("label",{children:["检测记录文号（可选）",jsx.jsx("input",{type:"text",placeholder:"SOP(C)-QC-IP999-1-003-R01",
        maxLength:90,disabled:busy,onChange:()=>setMessage(""),"data-adqc-record-no":true})]}),
      ]}):jsx.jsxs("div",{className:"adqcUploadChoices",children:[
       jsx.jsxs("button",{type:"button",onClick:chooseReview,children:["审核报告",jsx.jsx("span",{children:"选择 Word 或 Excel 审核文件"})]}),
       jsx.jsxs("button",{type:"button",onClick:()=>setSopForm(true),children:["生成 SOP/R01",jsx.jsx("span",{children:"上传 AD 报告、空模板和可选 PPT"})]}),
      ]}),
      message?jsx.jsx("p",{className:"adqcUploadMessage",role:"status",children:message}):null,
      jsx.jsxs("div",{className:"adqcUploadActions",children:[
       jsx.jsx("button",{type:"button",disabled:busy,onClick:()=>dialog.current.close(),children:"取消"}),
       sopForm?jsx.jsx("button",{type:"button",disabled:busy,className:"adqcUploadConfirm",onClick:uploadSop,children:"上传并填入输入框"}):null,
      ]}),
     ]}),
   ]});
  }
  function apply(ctx){
   ctx.slots.inject("conversation.input.left",()=>ctx.slots.register({name:"conversation.input.left",id:"adqc-upload",
    order:80,label:"上传审核文件"},UploadControl));
  }
  exports.apply=apply;
  exports.inject=["slots"];
  return exports;
 }
});
