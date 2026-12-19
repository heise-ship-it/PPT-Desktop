"use strict";
const P="http://schemas.openxmlformats.org/presentationml/2006/main";
const A="http://schemas.openxmlformats.org/drawingml/2006/main";
const enc=new TextEncoder(), dec=new TextDecoder();
const $=id=>document.getElementById(id);
const all=(n,ns,name)=>Array.from(n?.getElementsByTagNameNS(ns,name)||[]);
const first=(n,ns,name)=>all(n,ns,name)[0]||null;
const own=(n,ns,name)=>Array.from(n?.children||[]).find(x=>x.namespaceURI===ns&&x.localName===name)||null;
const get=(n,k,f="")=>n?.getAttribute(k)??f;
const px=v=>Number(v||0)/9525;
const color=(n,fallback="transparent")=>{const c=first(n,A,"srgbClr");return c?"#"+get(c,"val"):fallback};
const bytesFrom64=s=>Uint8Array.from(atob(s),c=>c.charCodeAt(0));
const source=new Map(Object.entries(window.PPT_TEMPLATE).map(([p,b])=>[p,bytesFrom64(b)]));
const parser=new DOMParser(), serializer=new XMLSerializer();
const pages=["封面","目录","第1章","自我介绍","第2章","岗位理解","第3章","工作规划","结尾"];
const ids=["name","className","role","tagline","strength1","strength2","strength3","experience","role1","role2","role3","plan1","plan2","plan3"];
let selected=0, portrait=null, portraitUrl=null;
const status=(msg,type="")=>{$("status").textContent=msg;$("status").className="status "+type};
const clean=s=>String(s??"").replace(/[\u0000-\u001F\u007F]/g," ").replace(/\s+/g," ").trim();
const value=id=>clean($(id).value);
const roleAdvice={
 "学习委员":["做好学习伙伴，把学习信息及时传达给每位同学。","整理课程资料、组织自愿交流，并收集学习中的困难。","帮助同学更方便地获取资源，让问题能及时得到反馈。","开学第一周收集学习需求，整理同学需要的课程信息和资料。","每周汇总课程提醒和公开学习资源，安排适合班级的自愿交流。","每月收集使用反馈，与同学、老师沟通并调整学习服务。"],
 "班长":["做好班级协调者，倾听同学意见并及时沟通。","配合老师组织班级事务，明确活动分工与反馈渠道。","让班级任务更有秩序，让同学的合理建议得到回应。","开学第一周梳理班级任务、意见和沟通方式。","每周汇总需要协调的事务，及时沟通任务分工。","定期听取同学反馈，与老师和班委讨论改进办法。"],
 "团支书":["做好班级团组织活动的联络者与服务者。","按学校制度协助组织活动、传达信息和记录参与情况。","让同学清楚活动目标和安排，方便自愿参与。","先了解学校团务安排和同学的活动需求。","按实际活动安排组织沟通、分工与资料整理。","在每次活动结束后汇总反馈，改进后续安排。"],
 "生活委员":["关注同学日常生活中的合理需求，协助解决公共事务。","协助维护班级公共环境，收集生活事项并反馈。","提升日常事务处理效率，让需求被及时关注。","开学第一周了解班级公共用品与生活需求。","定期整理公共用品情况和需要沟通的问题。","每月与同学和老师沟通反馈，调整服务方式。"],
 "纪律委员":["做好班级秩序的提醒与协助者，尊重每位同学。","协助老师了解日常秩序问题，采用文明提醒与沟通。","促进良好的学习环境，避免公开指责或不当监督。","了解班规与常见问题，协商文明提醒方式。","在日常事务中协助老师提醒、记录必要信息。","定期听取同学意见，和老师讨论更合适的做法。"],
 "宣传委员":["做好班级活动和信息的沟通者。","按学校要求整理通知、活动素材和班级宣传内容。","让班级信息传达及时准确，让同学了解活动。","了解班级宣传渠道、授权要求和活动计划。","按活动安排整理文字和获准使用的图片，及时发布。","收集同学反馈，持续改进信息的清晰度。"],
 "文艺委员":["做好班级文艺活动的组织与协作者。","收集兴趣意向，协调排练、报名及活动准备。","让有兴趣的同学得到适合的参与机会。","调查同学兴趣，并了解学校活动安排。","根据实际活动需求协助组织报名、排练和分工。","活动后总结体验与反馈，调整下一次安排。"],
 "体育委员":["做好班级体育活动的协调者，尊重个体差异。","协助老师做好活动安排、队伍组织及安全提醒。","促进同学自愿、适度参与健康的校园活动。","了解班级兴趣、场地条件与学校活动要求。","协助老师开展合适的体育活动，注意参与安全。","收集反馈并调整活动安排，照顾不同同学的需求。"]
};
roleAdvice["副班长"]=roleAdvice["班长"];
const genericAdvice=["认真了解岗位要求，倾听同学的真实需求。","在学校制度和老师指导下，做好信息沟通与事务协助。","把同学的合理问题及时反馈，推动能够落实的改进。","开学第一周梳理岗位职责和同学需求。","每周记录实际任务进展，及时与班委及老师沟通。","定期收集反馈，根据实际效果调整工作方式。"];
function advice(){return roleAdvice[value("role")]||genericAdvice}
function applyAdvice(force=false){
 const k=["role1","role2","role3","plan1","plan2","plan3"];
 if(!force&&k.some(id=>value(id))&&!confirm("用当前职位的建议替换已有岗位理解和工作规划？"))return;
 advice().forEach((v,i)=>$(k[i]).value=v);
 update();status("已填入建议，请根据实际情况修改");
}
function readData(preview=false){
 const d={};ids.forEach(id=>d[id]=value(id));
 const role=d.role||(preview?"[职位]":"");
 const ph=(v,p)=>v||(preview?p:"");
 let result={
  coverTitle:"竞选"+role,
  tagline:ph(d.tagline,"[竞选口号]"),
  candidate:ph(d.name,"[姓名]")+"  /  "+ph(d.className,"[班级]"),
  roleHeading:"我对"+role+"的理解"
 };
 for (const id of ["strength1","strength2","strength3","experience","role1","role2","role3","plan1","plan2","plan3"]) result[id]=ph(d[id], ({
   strength1:"[个人优势一]",strength2:"[个人优势二]",strength3:"[个人优势三]",experience:"[真实经历或行动意愿]",role1:"[角色定位]",role2:"[核心职责]",role3:"[服务价值]",plan1:"[短期行动]",plan2:"[持续行动]",plan3:"[反馈改进]"
 })[id]);
 return result;
}
const measure=document.createElement("canvas").getContext("2d");
function bounds(sp){
 const tr=first(own(sp,P,"spPr"),A,"xfrm"),off=own(tr,A,"off"),ext=own(tr,A,"ext");
 return [px(get(off,"x")),px(get(off,"y")),px(get(ext,"cx")),px(get(ext,"cy"))];
}
function fontFor(sp){
 const run=first(sp,A,"rPr")||first(sp,A,"defRPr");
 return {pt:Number(get(run,"sz","2000"))/100,bold:get(run,"b","0")==="1",col:color(own(run,A,"solidFill"),"#2B2225")};
}
function lineCount(text,width,size,bold){
 measure.font=(bold?"700 ":"400 ")+(size*4/3)+"px \"Noto Sans CJK SC\", \"Microsoft YaHei\", sans-serif";
 let row="",lines=1;
 for(const char of text){
  if(row&&measure.measureText(row+char).width>width){lines++;row=char}else row+=char;
 }
 return lines;
}
function fitPoint(sp,text,role){
 const [, , w,h]=bounds(sp),font=fontFor(sp);
 let point=font.pt;
 const limit=role==="coverTitle"?1:/^(role[123]|plan[123])$/.test(role)?2:Infinity;
 const usableWidth=w*(limit < Infinity ? .90 : .96);
 while(point>13.5&&(lineCount(text,usableWidth,point,font.bold)*point*4/3*1.32>h*.92||lineCount(text,usableWidth,point,font.bold)>limit)){
  point-=.5;
 }
 return point;
}
function getDoc(n,values){
 const path="ppt/slides/slide"+n+".xml";
 const doc=parser.parseFromString(dec.decode(source.get(path)),"application/xml");
 if(doc.getElementsByTagName("parsererror").length)throw new Error("模板页解析失败：" + n);
 for(const sp of all(doc,P,"sp")){
  const n=get(first(sp,P,"cNvPr"),"name","");
  if(!n.startsWith("slot:"))continue;
  const key=n.slice(5);
  if(!Object.prototype.hasOwnProperty.call(values,key))throw new Error("模板字段缺失："+key);
  const ts=all(sp,A,"t");if(!ts[0])throw new Error("文本框缺失："+key);
  const newText=values[key];
  const point=fitPoint(sp,newText,key);
  ts[0].textContent=newText;ts.slice(1).forEach(t=>t.textContent="");
  for(const tag of ["rPr","defRPr","endParaRPr"])for(const prop of all(sp,A,tag))if(prop.hasAttribute("sz"))prop.setAttribute("sz",Math.round(point*100));
 }
 return doc;
}
function drawSlide(){
 const box=$("slide");box.replaceChildren();
 const doc=getDoc(selected+1,readData(true));const tree=first(doc,P,"spTree");
 box.style.background=color(first(doc,P,"bg"),"#FFF8EE");
 for (const sp of Array.from(tree.children)){
  if(!["sp","pic"].includes(sp.localName))continue;
  const [x,y,w,h]=bounds(sp);if(!(w>=0&&h>=0))continue;
  const div=document.createElement("div");
  Object.assign(div.style,{position:"absolute",left:x+"px",top:y+"px",width:w+"px",height:h+"px",boxSizing:"border-box",overflow:"hidden"});
  const pr=own(sp,P,"spPr");
  if(sp.localName==="pic"){
   if(portraitUrl){const im=document.createElement("img");im.src=portraitUrl;im.alt="候选人照片";im.style.cssText="width:100%;height:100%;object-fit:cover;display:block";div.append(im)}
   box.append(div);continue;
  }
  const fill=own(pr,A,"solidFill"),line=own(pr,A,"ln");
  div.style.background=color(fill);if(line&&own(line,A,"solidFill"))div.style.border=px(get(line,"w","9525"))+"px solid "+color(own(line,A,"solidFill"));
  const geometry=get(own(pr,A,"prstGeom"),"prst");
  if(geometry==="ellipse")div.style.borderRadius="50%";else if(geometry==="roundRect")div.style.borderRadius="10px";
  if(first(sp,P,"txBody")){
   const f=fontFor(sp),t=all(sp,A,"t").map(i=>i.textContent).join("");
   const pp=first(sp,A,"pPr")||first(sp,A,"defPPr"),bp=first(sp,A,"bodyPr");
   const inner=document.createElement("div");inner.textContent=t;
   Object.assign(div.style,{display:"flex",flexDirection:"column",justifyContent:get(bp,"anchor")==="ctr"?"center":get(bp,"anchor")==="b"?"flex-end":"flex-start"});
   Object.assign(inner.style,{fontFamily:'"Noto Sans CJK SC","Microsoft YaHei",sans-serif',fontSize:f.pt*4/3+"px",fontWeight:f.bold?"700":"400",color:f.col,textAlign:({ctr:"center",r:"right",l:"left"})[get(pp,"algn","l")]||"left",lineHeight:"1.27",overflowWrap:"anywhere",whiteSpace:"pre-wrap",width:"100%"});
   div.append(inner);
  }
  box.append(div);
 }
 $("page-label").textContent=String(selected+1).padStart(2,"0")+" / 09 · "+pages[selected];
 $("prev").disabled=selected===0;$("next").disabled=selected===8;
 [...$("pages").children].forEach((b,i)=>{b.classList.toggle("active",i===selected);b.setAttribute("aria-current",i===selected?"true":"false")});
 resize();
}
function resize(){$("slide").style.transform="scale("+($("stage").clientWidth/1280)+")"}
function update(){drawSlide()}
function select(i){selected=Math.max(0,Math.min(8,i));update()}
pages.forEach((title,i)=>{const b=document.createElement("button");b.type="button";b.className="page-btn";b.title=title;b.setAttribute("aria-label","第"+(i+1)+"页："+title);b.append(String(i+1).padStart(2,"0"),document.createElement("br"));const s=document.createElement("span");s.textContent=title;b.append(s);b.onclick=()=>select(i);$("pages").append(b)});
new ResizeObserver(resize).observe($("stage"));
$("prev").onclick=()=>select(selected-1);$("next").onclick=()=>select(selected+1);
for(const id of ids)$(id).addEventListener("input",update);
$("suggest").onclick=()=>applyAdvice();
$("demo").onclick=()=>{
 const demo={name:"林小满",className:"高一（3）班",role:"学习委员",tagline:"认真做事，把承诺变成行动",strength1:"善于整理学习资料",strength2:"沟通耐心，乐于助人",strength3:"做事认真，有责任心",experience:"在班级活动中，我愿意协助整理课程笔记、分享可公开资料，并承担小组信息汇总与反馈。"};
 for(const [k,v] of Object.entries(demo))$(k).value=v;applyAdvice(true);select(0);status("示例已填充，请替换为本人真实信息");
}
function removePhoto(){portrait=null;portraitUrl=null;$("photo").value="";$("photo-thumb").textContent="照片";$("remove-photo").disabled=true;update()}
$("remove-photo").onclick=removePhoto;
$("reset").onclick=()=>{if(ids.some(id=>value(id)&&!(id==="role"||id==="tagline"))&&!confirm("清空所有已填写的竞选资料？"))return;for(const id of ids)$(id).value="";$("role").value="学习委员";$("tagline").value="认真做事，把承诺变成行动";removePhoto();select(0);status("已清空")};
$("photo").addEventListener("change",async()=>{
 const f=$("photo").files[0];if(!f)return;
 if(f.size>12*1024*1024||!["image/png","image/jpeg","image/webp"].includes(f.type)){status("请上传 12 MB 内的 JPG、PNG、WebP 照片","error");$("photo").value="";return}
 try {
 const bitmap=await createImageBitmap(f);
 const cv=document.createElement("canvas");cv.width=720;cv.height=960;
 const ctx=cv.getContext("2d");const ratio=Math.max(720/bitmap.width,960/bitmap.height),sw=720/ratio,sh=960/ratio;
 ctx.drawImage(bitmap,(bitmap.width-sw)/2,(bitmap.height-sh)/2,sw,sh,0,0,720,960);bitmap.close();
 const blob=await new Promise((res,rej)=>cv.toBlob(b=>b?res(b):rej(new Error("照片转换失败")),"image/png"));
 portrait=new Uint8Array(await blob.arrayBuffer());portraitUrl=cv.toDataURL("image/png");
 const im=document.createElement("img");im.src=portraitUrl;im.alt="已选择的候选人照片";$("photo-thumb").replaceChildren(im);$("remove-photo").disabled=false;
 select(0);status("照片已添加至封面");
 }catch(e){status("无法读取照片："+e.message,"error")}
});
const crcTable=Uint32Array.from({length:256},(_,i)=>{let x=i;for(let j=0;j<8;j++)x=(x&1)?(0xedb88320^(x>>>1)):(x>>>1);return x>>>0});
function crc32(data){let c=0xffffffff;for(const b of data)c=crcTable[(c^b)&255]^(c>>>8);return(c^0xffffffff)>>>0}
// ZIP archive with uncompressed OOXML entries, no third-party runtime or network dependency.
function zipStore(files){
 const chunks=[],directory=[];let offset=0,centralSize=0;
 for(const [path,data] of files){
  let name=enc.encode(path),crc=crc32(data);
  const lh=new Uint8Array(30),l=new DataView(lh.buffer);
  l.setUint32(0,0x04034b50,true);l.setUint16(4,20,true);l.setUint16(6,0x800,true);l.setUint16(12,0x21,true);l.setUint32(14,crc,true);l.setUint32(18,data.length,true);l.setUint32(22,data.length,true);l.setUint16(26,name.length,true);
  const ch=new Uint8Array(46),c=new DataView(ch.buffer);
  c.setUint32(0,0x02014b50,true);c.setUint16(4,20,true);c.setUint16(6,20,true);c.setUint16(8,0x800,true);c.setUint16(14,0x21,true);c.setUint32(16,crc,true);c.setUint32(20,data.length,true);c.setUint32(24,data.length,true);c.setUint16(28,name.length,true);c.setUint32(42,offset,true);
  chunks.push(lh,name,data);directory.push(ch,name);offset+=lh.length+name.length+data.length;centralSize+=ch.length+name.length;
 }
 const end=new Uint8Array(22),e=new DataView(end.buffer);e.setUint32(0,0x06054b50,true);e.setUint16(8,files.size,true);e.setUint16(10,files.size,true);e.setUint32(12,centralSize,true);e.setUint32(16,offset,true);
 return new Blob([...chunks,...directory,end],{type:"application/vnd.openxmlformats-officedocument.presentationml.presentation"});
}
async function exportPptx(){
 const form=$("data-form");
 if(!form.reportValidity()){status("请填写带 * 的必填信息，再生成 PPT。","error");return}
 for(const id of ids.filter(i=>i!=="tagline"))if(!value(id)){$(id).focus();status("请补全候选人资料，不能只填写空格。","error");return}
 const b=$("export");b.disabled=true;
 try{
  const data=readData();if(!data.tagline)data.tagline="认真做事，把承诺变成行动";
  const files=new Map(source);
  for(let i=1;i<=9;i++)files.set("ppt/slides/slide"+i+".xml",enc.encode(serializer.serializeToString(getDoc(i,data))));
  if(portrait)files.set(window.PORTRAIT_PATH,portrait);
  const blob=zipStore(files),url=URL.createObjectURL(blob);
  const anchor=document.createElement("a");
  const safe=s=>s.replace(/[<>:"/\\|?*]/g,"_").trim().slice(0,36);
  anchor.href=url;anchor.download=safe(value("name"))+"_"+safe(value("role"))+"竞选.pptx";
  document.body.append(anchor);anchor.click();anchor.remove();setTimeout(()=>URL.revokeObjectURL(url),30000);
  status("PPTX 已交给浏览器保存，请在下载列表查看。","success");
 }catch(e){status("生成失败："+e.message,"error");console.error(e)}
 finally{b.disabled=false}
}
$("data-form").addEventListener("submit",e=>{e.preventDefault();exportPptx()});
$("export").onclick=()=>exportPptx();
select(0);
