import {resolveHighlights} from "./highlights.mjs";
const el = id => document.getElementById(id);
let book = null, headers = {}, entries = {};
let localPath = document.body.dataset.defaultPath || "", version = "";
const token = document.querySelector("meta[name=token]").content;
function clearPreview() { entries = {}; el("preview").hidden = true; }
function target() {
  const data = new FormData();
  if (localPath) { data.append("local_path",localPath); data.append("revision",version); }
  else if (book) data.append("book", book);
  data.append("sheet", el("sheet").value);
  data.append("row", el("row").value);
  return data;
}
async function post(url, data) {
  const res = await fetch(url, {method:"POST", body:data, headers:{"X-Library-Token":token}});
  if (!res.ok) throw Error((await res.json().catch(()=>({}))).error || "请求失败，请查看启动窗口。");
  return res;
}
async function run(message, action) {
  el("controls").disabled = true;
  el("status").textContent = message;
  try { el("status").textContent = (await action()) || ""; }
  catch (error) { el("status").textContent = error.message; }
  finally { el("controls").disabled = false; }
}
async function layout(keepPreview=false) {
  const previousColumns=JSON.stringify(headers);
  const previousSheet=el("sheet").value;
  el("format").hidden=true; if (!keepPreview) clearPreview(); headers = {}; el("columns").replaceChildren();
  const body = await (await post("/layout", target())).json();
  headers = body.headers; version=body.revision || "";
  if (keepPreview && (previousSheet!==body.sheet || previousColumns!==JSON.stringify(headers))) clearPreview();
  el("save").textContent=localPath?"确认并写入原表":"确认并下载更新后的表格";
  el("format").textContent=localPath?"仅排版并保存原表":"仅排版并下载";
  el("refreshBook").hidden=!localPath;
  el("current").textContent=localPath?"写入原文件："+localPath : (book?.name || "当前使用通用模板");
  el("sheet").replaceChildren(...body.sheets.map(s=>new Option(s,s,false,s===body.sheet)));
  for (const [key,name] of Object.entries(headers)) {
    const box = document.createElement("input"), label = document.createElement("label");
    box.type="checkbox"; box.value=key; box.checked=true;
    label.append(box, document.createTextNode(name)); el("columns").append(label);
  }
  el("format").hidden=(!book && !localPath) || !Object.keys(headers).length;
  if (!Object.keys(headers).length) return "这一行没有表头，请调整行号。";
}
async function switchBook(path,file) {
  localPath=path; book=file; version="";
  el("sheet").replaceChildren(); el("row").value=1;
  el("current").textContent=path || file?.name || "当前使用通用模板";
  if (!file) el("book").value="";
  return layout();
}
el("book").onchange=()=>run("正在读取工作簿…",()=>switchBook("",el("book").files[0] || null));
el("useTemplate").onclick=()=>run("正在读取模板…",()=>switchBook("",null));
el("local").onclick=()=>run("请选择要更新的 Excel 工作簿…",async()=>{
  const data=new FormData(); data.append("initial",localPath);
  const {path}=await (await post("/choose-local",data)).json();
  if (path) return switchBook(path,null);
});
el("path").onclick=()=>{
  const path=window.prompt("本地工作簿的完整路径",localPath)?.trim();
  if (path) run("正在读取工作簿…",()=>switchBook(path,null));
};
el("refreshBook").onclick=()=>run("正在读取当前磁盘版本…",()=>layout(true));
for (const id of ["sheet","row"]) el(id).onchange=()=>run("正在读取栏目…",layout);
for (const id of ["columns","paper","si","focus"]) el(id).addEventListener("input",clearPreview);

el("analyze").onclick=()=>run("正在读取文献并生成笔记，请保持页面打开…",async()=>{
  clearPreview();
  const paper=el("paper").files[0];
  if (!paper) throw Error("请选择正文 PDF。");
  const fields=Object.fromEntries([...el("columns").querySelectorAll(":checked")].map(box=>[box.value,headers[box.value]]));
  if (!Object.keys(fields).length) throw Error("请选择要填写的栏目。");
  const data=new FormData(); data.append("paper",paper);
  for (const file of el("si").files) data.append("paper",file);
  data.append("fields",JSON.stringify(fields)); data.append("focus",el("focus").value);
  const body=await (await post("/analyze",data)).json();
  el("notes").textContent=body.notes.join(" "); el("fields").replaceChildren();
  for (const [key,item] of Object.entries(body.result)) {
    const label=document.createElement("label"), input=document.createElement("textarea"), note=document.createElement("small");
    input.value=item.text; input.rows=item.text.length>100?5:2;
    const refresh=()=>{
      const highlights=resolveHighlights(input.value.trim(),item.highlights);
      entries[key]={text:input.value,highlights}; note.textContent=highlights.length?"标红："+highlights.join(" · "):"";
    };
    input.oninput=refresh; refresh();
    label.append(document.createTextNode(headers[key]),input,note); el("fields").append(label);
  }
  el("preview").hidden=false; el("preview").scrollIntoView({behavior:"smooth"});
});
el("save").onclick=()=>run("正在检查重复并写入表格…",async()=>{
  const data=target(); data.append("values",JSON.stringify(entries));
  const response=await post("/export",data);
  const message=localPath ? await savedMessage(response) :
    "已生成 "+downloadBook(await response.blob(),"_已更新")+"。下次打开时请选择最新下载的工作簿。";
  clearPreview(); el("paper").value=""; el("si").value="";
  return message;
});
async function savedMessage(response) {
  const saved=await response.json(); version=saved.revision;
  return (saved.row?"已写入第 "+saved.row+" 行":"排版已保存")+" · "+saved.path+"\n写入前备份："+saved.backup;
}
function downloadBook(blob,suffix) {
  const name=(book?.name || "文献库.xlsx").replace(/(?:_已更新|_已排版)*\.xlsx$/i,suffix+".xlsx");
  book=new File([blob],name,{type:blob.type});
  const link=document.createElement("a"); link.href=URL.createObjectURL(blob); link.download=name;
  document.body.append(link); link.click(); link.remove(); setTimeout(()=>URL.revokeObjectURL(link.href),60000);
  el("current").textContent="当前工作簿："+name; el("format").hidden=false;
  return name;
}
el("format").onclick=()=>run("正在调整工作表排版…",async()=>{
  const response=await post("/format",target());
  return localPath ? savedMessage(response) : "已生成 "+downloadBook(await response.blob(),"_已排版");
});
await run("正在读取模板…", layout);

