"use client";

import { useEffect, useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";
import JSZip from "jszip";

type AssetKind = "人物" | "场景" | "道具";
type AssetStatus = "待生成" | "待审核" | "已锁定" | "需补充";
type Asset = { id:string; name:string; kind:AssetKind; episodes:string; note:string; status:AssetStatus; preview?:string; form?:string; source?:"excel"|"manual"|"file"; sheet?:string; row?:number };
type Mode = "正常漫画" | "情绪夸张" | "搞笑颜艺" | "Q版吐槽" | "规则建议";
type Orientation = "竖图" | "横图" | "方图";
type IssueLevel = "error" | "suggest" | "temporary" | "info" | "warning";
type ShotIssue = { level:IssueLevel; message:string; source?:string; candidate?:string };
type Placement = { character:string; anchor:string; pose:string; facing:string; gaze:string; movement:string; inherit:boolean };
type Shot = { id:string; episode:number; no:string; characters:string; scene:string; sceneId:string; cameraId:string; axisId:string; weather:string; time:string; size:string; angle:string; content:string; dialogue:string; emotion:string; intensity:number; mode:Mode; orientation:Orientation; placements:Placement[]; issues:ShotIssue[] };
type OptimizeAction = "保留" | "拆分" | "合并" | "删除" | "改写";
type OptimizeState = "待确认" | "已接受" | "已拒绝" | "已编辑";
type OptimizeItem = { id:string; shotId:string; episode:number; originalNo:string; original:string; action:OptimizeAction; reason:string; risk:"高"|"中"|"低"; suggestion:string; state:OptimizeState };
type DialogGroup = { id:string; scene:string; refs:string[]; shots:Shot[]; reason:string };
type RoleMatch = { raw:string; canonical:string; kind:"asset"|"voice"|"variant"|"alias"|"temporary"|"suggestion"|"missing"; candidate?:string };

const MODES:Mode[] = ["规则建议","正常漫画","情绪夸张","搞笑颜艺","Q版吐槽"];
const ORIENTATIONS:Orientation[] = ["竖图","横图","方图"];
const EMOTIONS = ["平静","开心","愤怒","惊讶","委屈","悲伤","恐惧","无语","尴尬","得意","嫌弃","抓狂"];
const POSES=["站立","坐姿","蹲姿","跪姿","躺卧","半起身","行走中"];
const MOVEMENT_RE=/(走向|离开|坐下|起身|站起|后退|进入|转身|换座|冲向|跑向|移动|退到|来到|靠近|绕到|跨过)/;
const HARD_RULES = [
  ["正式输出尺寸","保持所选画幅等比输出；正式图片短边不得低于1280px。优先从生成源导出更大版本，并为后期裁切保留安全区域。"],
  ["画面洁净最高优先级","宁可减少纹理、装饰与背景信息，也不得出现乱线、毛刺、颗粒、碎高光和脏笔触。"],
  ["头发硬规则","3—6组完整主发束；碎发不超过6缕；高光1—2条；禁止逐根发丝、交叉乱线和密集小卷。"],
  ["服装细节预算","主要结构褶皱8条以内；花纹与蕾丝只保留一层概括轮廓，不画纤维、针脚和重复碎褶。"],
  ["户外背景专项简化","只保留前中后3层；树叶、草地、砖瓦用大色块概括；背景对比度与纹理低于人物。"],
  ["参考图优先级","已审核角色/场景/道具资产 ＞ 本格分镜文字 ＞ 历史生成图。历史图不得成为唯一参考。"],
  ["合格母版准入","客户审核通过的三视图即人物标准；通过的场景图即场景母版；未审核、返修、废图不得进入母版。"],
  ["表情不改人设","表情可夸张，但角色脸型、年龄、发型、服装和标志性配饰必须保持一致；Q版仅作用当前镜头。"],
  ["人物站位连续性","先固定人物在场景中的物理落点，再选择机位观察。镜头变化不代表人物移动；无明确动作时继承上一格落点、姿态、朝向、视线和道具。"],
];
function optimizeShot(s:Shot):OptimizeItem{
  const body=s.content.trim(), sequence=/(随后|接着|然后|再|之后|与此同时|一边.+一边|先.+再)/;
  const repeated=/走向|快步走|转身|抬手|迈步|继续走/;
  const spaceRisk=/身后|背后|左侧|右侧|对面|反打|回头|走廊|电梯门|冲向|拦住/;
  let action:OptimizeAction="保留",risk:"高"|"中"|"低"="低",reason="单格静态成立，具备明确画面作用",suggestion=body;
  if(sequence.test(body)||body.length>78){action="拆分";risk="高";reason="包含有先后关系的连续动作，一张静态画面可能无法同时成立";suggestion=`请选择本格最关键的决定性瞬间；其余必要动作拆为下一格。原内容：${body}`}
  else if(repeated.test(body)&&body.length<38){action="合并";risk="中";reason="疑似仅交代移动或姿势变化，未形成独立剧情信息";suggestion=`建议与相邻结果镜头合并，只保留能交代位置或推进剧情的瞬间：${body}`}
  else if(!s.dialogue&&body.length<14){action="删除";risk="中";reason="信息量过低，可能是动画式过渡镜头";suggestion=`若前后格已能承接，可删除：${body}`}
  else if(spaceRisk.test(body)){action="改写";risk="中";reason="涉及人物站位、视线或场景方向，需要补齐空间关系";suggestion=`${body}；明确人物左右位置、面向与视线目标，并锁定与前后镜头一致的场景结构。`}
  return{id:`O-${s.id}`,shotId:s.id,episode:s.episode,originalNo:s.no,original:body,action,reason,risk,suggestion,state:"待确认"};
}
const DEMO_ASSETS:Asset[] = [
  {id:"P01",name:"元酒",kind:"人物",episodes:"1—10",note:"角色三视图",status:"已锁定"},
  {id:"P02",name:"雍长殊",kind:"人物",episodes:"1—10",note:"常态＋特殊形态",status:"已锁定"},
  {id:"S01",name:"北海市商业区街道",kind:"场景",episodes:"1",note:"户外街道",status:"已锁定"},
  {id:"S02",name:"银光大楼外景",kind:"场景",episodes:"1、6—7",note:"建筑外景",status:"已锁定"},
  {id:"S03",name:"银光大楼一层大堂",kind:"场景",episodes:"1、6",note:"室内大堂",status:"已锁定"},
  {id:"S04",name:"银光大楼负一层事故现场",kind:"场景",episodes:"1、6",note:"事故现场",status:"已锁定"},
];

function text(v:unknown){ return String(v ?? "").trim(); }
function findCol(headers:string[], pattern:RegExp){ return headers.findIndex(v=>pattern.test(v)); }
function inferEmotion(content:string){
  const rules:[RegExp,string][]=[[/抓狂|崩溃|发疯|暴走/,"抓狂"],[/无语|吐槽|腹诽|沉默|翻白眼|嘴角抽搐/,"无语"],[/嫌弃|鄙夷|不屑|撇嘴/,"嫌弃"],[/得意|骄傲|窃喜|挑眉|勾唇/,"得意"],[/尴尬|窘迫|社死|讪笑|摸鼻/,"尴尬"],[/恐惧|害怕|惊恐|发抖|冷汗|脸色发白|连连后退/,"恐惧"],[/委屈|可怜|瘪嘴|泪眼汪汪/,"委屈"],[/悲伤|难过|落泪|哭|眼眶|哽咽/,"悲伤"],[/愤怒|生气|暴怒|怒吼|冷脸|咬牙|呵斥|瞪着|拍桌|厉声/,"愤怒"],[/震惊|惊讶|怔住|愣住|猛地|骤然|瞳孔一缩|倒吸一口气|失声/,"惊讶"],[/开心|高兴|微笑|大笑|欢喜|笑出声|眉眼弯弯/,"开心"]];
  return rules.find(([r])=>r.test(content))?.[1] ?? "平静";
}
function inferIntensity(content:string, emotion:string){
  if(/暴怒|嚎哭|狂喜|惊恐|崩溃|抓狂|目瞪口呆|歇斯底里|！！|!!/.test(content)) return 5;
  if(/震惊|大笑|哭喊|怒吼|发抖|吐槽|瞳孔一缩|倒吸一口气|拍桌|厉声/.test(content)) return 4;
  if(emotion!=="平静"||/[！!？?]/.test(content))return 3;
  return 2;
}
function inferOrientation(content:string,size:string,characters:string,angle:string):Orientation{
  const all=content+size+angle,people=countCharacters(characters);
  if(/大特写|特写|局部|面部|眼睛|瞳孔|嘴角|手部|道具细节|反应镜头/.test(all))return "方图";
  if(people>=3||/大全景|全景|远景|环境|群像|众人|人群|街道|建筑外景|俯瞰|高位俯拍|横向移动|追逐/.test(all))return "横图";
  return "竖图";
}
function resolvedMode(shot:Shot):Exclude<Mode,"规则建议">{
  if(shot.mode !== "规则建议") return shot.mode;
  const s=shot.content+shot.dialogue;
  if(/Q版|小人|吐槽|腹诽|内心.*无语/.test(s)) return "Q版吐槽";
  if(/颜艺|鬼脸|滑稽|搞笑|社死|抓狂/.test(s)) return "搞笑颜艺";
  if(shot.intensity>=3 && shot.emotion!=="平静") return "情绪夸张";
  return "正常漫画";
}
function looksOutdoor(scene:string){ return /街道|外景|户外|山|林|院|菜地|公园|田野/.test(scene); }
function countCharacters(v:string){ return v.split(/[、,，/；;\s]+/).filter(Boolean).length; }
function roleTokens(v:string){return v.split(/[、,，/；;]+/).map(x=>x.trim()).filter(Boolean)}
function visibleRoleTokens(v:string){return roleTokens(v).filter(n=>!/[（(](电话|画外音|声音|旁白|未出镜)[）)]/.test(n))}
function inferPose(content:string){if(/半起身/.test(content))return"半起身";if(/坐下|坐在|落座/.test(content))return"坐姿";if(/站起|起身/.test(content))return"站立";if(/跪下|跪在/.test(content))return"跪姿";if(/躺|倒地/.test(content))return"躺卧";if(/蹲/.test(content))return"蹲姿";if(/走向|跑向|冲向|行走/.test(content))return"行走中";return"站立"}
function inferCamera(angle:string){if(/反打/.test(angle))return"CAM-反打";if(/侧面|侧向/.test(angle))return"CAM-侧向";if(/俯拍|俯视|高位/.test(angle))return"CAM-俯视";if(/仰拍|低机位/.test(angle))return"CAM-低机位";return"CAM-主视角"}
function sceneCode(episode:number,scene:string){let h=0;for(const c of scene)h=(h*31+c.charCodeAt(0))%10000;return`SC-E${episode}-${String(h).padStart(4,"0")}`}
function buildPlacements(characters:string,content:string,previous?:Shot):Placement[]{
  const names=visibleRoleTokens(characters),moving=MOVEMENT_RE.test(content);return names.map((character,i)=>{
    const prev=previous?.placements.find(p=>p.character===character);if(prev&&!moving)return{...prev,movement:"",inherit:true};
    const other=names.find(n=>n!==character)||"镜头目标";return{character,anchor:prev?.anchor||String.fromCharCode(65+i),pose:inferPose(content),facing:other,gaze:other,movement:moving?content.match(MOVEMENT_RE)?.[1]||"剧情明确移动":"",inherit:!!prev&&!moving};
  });
}
function continuityConflicts(current:Shot,previous?:Shot){
  if(!previous||previous.sceneId!==current.sceneId)return[];const moving=MOVEMENT_RE.test(current.content)||current.placements.some(p=>p.movement);const out:string[]=[];
  current.placements.forEach(p=>{const prev=previous.placements.find(x=>x.character===p.character);if(!prev)return;if(!moving&&p.anchor!==prev.anchor)out.push(`${p.character}上一格位于${prev.anchor}点，本格变为${p.anchor}点，但没有移动动作`);if(!/(坐下|起身|站起|跪下|躺下|蹲下)/.test(current.content)&&p.pose!==prev.pose)out.push(`${p.character}上一格为${prev.pose}，本格变为${p.pose}，但没有姿态变化动作`);if(!/转身|回头/.test(current.content)&&p.facing!==prev.facing)out.push(`${p.character}身体朝向无依据变化`)});return out;
}
function editDistance(a:string,b:string){const d=Array.from({length:a.length+1},(_,i)=>Array(b.length+1).fill(0).map((_,j)=>i?j?0:i:j));for(let i=1;i<=a.length;i++)for(let j=1;j<=b.length;j++)d[i][j]=Math.min(d[i-1][j]+1,d[i][j-1]+1,d[i-1][j-1]+(a[i-1]===b[j-1]?0:1));return d[a.length][b.length]}
function matchRole(raw:string,assetNames:Set<string>,aliases:Record<string,string>):RoleMatch{
  if(assetNames.has(raw))return{raw,canonical:raw,kind:"asset"};
  const annotation=raw.match(/[（(]([^）)]+)[）)]/)?.[1]||"";const withoutAnnotation=raw.replace(/[（(][^）)]+[）)]/g,"").trim();
  const alias=aliases[raw]||aliases[withoutAnnotation];if(alias&&assetNames.has(alias))return{raw,canonical:alias,kind:"alias"};
  if(/电话|画外音|声音|旁白|未出镜/.test(annotation)){const base=assetNames.has(withoutAnnotation)?withoutAnnotation:aliases[withoutAnnotation];return{raw,canonical:base||withoutAnnotation,kind:"voice"}}
  if(assetNames.has(withoutAnnotation))return{raw,canonical:withoutAnnotation,kind:"variant"};
  const variantBase=withoutAnnotation.replace(/^(幼年|童年|少年|成年|青年|老年|年轻时的?)/,"");if(variantBase!==withoutAnnotation&&assetNames.has(variantBase))return{raw,canonical:variantBase,kind:"variant"};
  if(/群演|路人|众人|群众|灾民|消防员|保安|办公人员|工作人员|职员|员工|老道士|摊主|店员|服务员|司机|护士|医生|警察|老板$/.test(withoutAnnotation))return{raw,canonical:withoutAnnotation,kind:"temporary"};
  const candidates=[...assetNames].filter(n=>Math.abs(n.length-withoutAnnotation.length)<=1&&editDistance(n,withoutAnnotation)===1);
  if(candidates.length===1)return{raw,canonical:withoutAnnotation,kind:"suggestion",candidate:candidates[0]};
  return{raw,canonical:withoutAnnotation,kind:"missing"};
}
function referenceNames(s:Shot,assetNames:Set<string>,aliases:Record<string,string>){return roleTokens(s.characters).map(n=>matchRole(n,assetNames,aliases)).filter(m=>["asset","alias","variant"].includes(m.kind)).map(m=>m.canonical)}
function validateShot(base:Omit<Shot,"issues">, assetNames:Set<string>,aliases:Record<string,string>){
  const issues:ShotIssue[]=[]; const people=countCharacters(base.characters);
  if(/双人/.test(base.size)&&people>2) issues.push({level:"warning",message:`景别写“双人”，但角色栏有${people}人`});
  if(/单人/.test(base.size)&&people>1) issues.push({level:"warning",message:`景别写“单人”，但角色栏有${people}人`});
  roleTokens(base.characters).forEach(n=>{const m=matchRole(n,assetNames,aliases);if(m.kind==="voice")issues.push({level:"info",message:`${n}：电话／画外音，已按“${m.canonical}”识别，不强制上传参考图`});else if(m.kind==="variant")issues.push({level:"info",message:`${n}：已匹配基础人物“${m.canonical}”，请确认是否需要专门形态`});else if(m.kind==="alias")issues.push({level:"info",message:`${n}：已按名称映射识别为“${m.canonical}”`});else if(m.kind==="temporary")issues.push({level:"temporary",message:`${n}：临时职能角色，可直接生成，不强制做人设`});else if(m.kind==="suggestion")issues.push({level:"suggest",message:`未找到“${n}”，疑似“${m.candidate}”`,source:n,candidate:m.candidate});else if(m.kind==="missing"&&assetNames.size)issues.push({level:"error",message:`正式人设缺失：${n}`,source:n})});
  if(base.content.length>72 || /(随后|接着|然后|与此同时|又.*又)/.test(base.content)) issues.push({level:"warning",message:"单格可能包含多个连续动作"});
  if(!base.scene) issues.push({level:"warning",message:"场景未标注"});
  return issues;
}
function promptFor(s:Shot,assetNames:Set<string>,aliases:Record<string,string>){
  const mode=resolvedMode(s);
  const performance:Record<Exclude<Mode,"规则建议">,string>={
    "正常漫画":"正常人物比例，用清晰但克制的眉眼、嘴型、视线和动作表达情绪",
    "情绪夸张":"正常人物比例，放大眉眼、嘴型和动作，情绪一眼可读但保持角色美型",
    "搞笑颜艺":"身体比例不变，夸张面部，可加入汗滴、青筋、豆豆眼、黑线等无文字漫画符号",
    "Q版吐槽":"仅吐槽主体临时变为2—3头身Q版，保留发型、服装和标志配饰，下一镜恢复正常",
  };
  const matched=roleTokens(s.characters).map(n=>matchRole(n,assetNames,aliases));const visible=matched.filter(m=>m.kind!=="voice").map(m=>m.kind==="temporary"?`${m.canonical}（临时角色，造型简洁、不抢主体）`:m.candidate||m.canonical);const voices=matched.filter(m=>m.kind==="voice").map(m=>m.canonical);
  const blocking=s.placements.map(p=>`${p.character}：${p.anchor}点，${p.pose}，身体朝向${p.facing||"按分镜"}，视线看向${p.gaze||"按分镜"}${p.movement?`，本格移动：${p.movement}`:"，不移动"}`).join("；");
  return `【参考资产】确认画风参考 ＞ 原始角色三视图 ＞ 已审核场景母版及当前机位图 ＞ 本格分镜 ＞ 历史生成图。
【角色处理】出镜：${visible.join("、")||"按画面内容"}${voices.length?`；电话／画外音：${voices.join("、")}，除非画面明确切到对方，否则不要生成其人物形象`:""}。
【场景锁定】场景编号${s.sceneId}；保持门窗、家具、通道和光线不变，禁止镜像或重新布置。机位${s.cameraId}；对峙轴线${s.axisId}，不得无说明越轴。
【人物调度】${blocking||"本格无人出镜"}。
【连续性】${s.placements.some(p=>p.inherit)?"继承上一格人物落点、姿态、朝向、距离、视线和道具状态；":"本格为该场景初始站位；"}镜头改变只改变观察方向，不代表人物移动。除非分镜明确描述移动，否则禁止交换人物位置、改变站姿或坐姿、镜像场景、跨越对峙轴线或重新排列人物。
【画幅构图】${s.orientation}${s.orientation==="竖图"?"，9:16竖向构图":s.orientation==="横图"?"，16:9横向构图":"，1:1方形构图"}；保持画幅等比输出，正式图片短边不得低于1280px，能导出更大版本时优先更大；关键人物、动作和道具保持在裁切安全区域，不裁切头部、手部和关键物件。
【本格】第${s.episode}话 ${s.no}｜${s.scene}｜${s.weather}${s.time}｜${s.size}｜${s.angle}。${s.content}
【人物表演】${s.emotion}，强度${s.intensity}/5，${mode}。${performance[mode]}；表情夸张但不得改变脸型、年龄、发型、服装与标志配饰。
【洁净最高优先】头发用3—6组完整主发束、碎发≤6、高光1—2条；服装主要褶皱≤8；禁止逐根发丝、乱线、毛刺、颗粒、碎高光、密集花纹。${looksOutdoor(s.scene)?"户外背景只保留前中后3层，用大色块概括树叶、草地和建筑，背景细节低于人物。":"背景用清晰大色块概括，细节和对比度低于人物。"}
【输出】单张漫画画面，只呈现一个静态瞬间；不生成对白文字、气泡、Logo、水印、多余人物或重复道具。`;
}

function xmlNodes(root:Document|Element,name:string){return [...root.getElementsByTagName("*")].filter(n=>n.localName===name)}
function xmlFirst(root:Document|Element,name:string){return xmlNodes(root,name)[0]}
function relationshipId(node:Element|undefined){return node?.getAttribute("r:id")||node?.getAttribute("r:embed")||node?.getAttribute("id")||node?.getAttribute("embed")||""}
function resolveZipPath(base:string,target:string){
  const parts=base.split("/");parts.pop();
  target.split("/").forEach(p=>{if(!p||p===".")return;if(p==="..")parts.pop();else parts.push(p)});
  return parts.join("/");
}
function relsPath(path:string){const p=path.split("/");const file=p.pop();return [...p,"_rels",`${file}.rels`].join("/")}
function mimeFor(path:string){const ext=path.split(".").pop()?.toLowerCase();return ext==="png"?"image/png":ext==="webp"?"image/webp":ext==="gif"?"image/gif":"image/jpeg"}
async function workbookImagesByRow(buffer:ArrayBuffer,wb:XLSX.WorkBook){
  const zip=await JSZip.loadAsync(buffer),parser=new DOMParser(),cache=new Map<string,string>();
  const readXml=async(path:string)=>{const f=zip.file(path);return f?parser.parseFromString(await f.async("text"),"application/xml"):null};
  const imageUrl=async(path:string)=>{if(cache.has(path))return cache.get(path)!;const f=zip.file(path);if(!f)return "";const url=URL.createObjectURL(new Blob([await f.async("arraybuffer")],{type:mimeFor(path)}));cache.set(path,url);return url};
  const relMap=async(path:string)=>{const doc=await readXml(relsPath(path)),m=new Map<string,string>();if(!doc)return m;xmlNodes(doc,"Relationship").forEach(r=>{const id=r.getAttribute("Id"),target=r.getAttribute("Target");if(id&&target)m.set(id,resolveZipPath(path,target))});return m};
  const result=new Map<string,Map<number,string[]>>();
  const add=(sheet:string,row:number,url:string)=>{if(!url)return;const byRow=result.get(sheet)||new Map<number,string[]>();const items=byRow.get(row)||[];if(!items.includes(url))items.push(url);byRow.set(row,items);result.set(sheet,byRow)};

  const book=await readXml("xl/workbook.xml"),bookRels=await relMap("xl/workbook.xml");
  if(book){
    for(const sheetNode of xmlNodes(book,"sheet")){
      const sheetName=sheetNode.getAttribute("name")||"",sheetPath=bookRels.get(relationshipId(sheetNode));if(!sheetPath)continue;
      const sheetDoc=await readXml(sheetPath),sheetRels=await relMap(sheetPath);if(!sheetDoc)continue;
      const drawingNode=xmlFirst(sheetDoc,"drawing"),drawingPath=drawingNode?sheetRels.get(relationshipId(drawingNode)):undefined;
      if(drawingPath){
        const drawingDoc=await readXml(drawingPath),drawingRels=await relMap(drawingPath);
        if(drawingDoc)for(const anchor of [...xmlNodes(drawingDoc,"oneCellAnchor"),...xmlNodes(drawingDoc,"twoCellAnchor")]){
          const from=xmlFirst(anchor,"from"),row=Number(xmlFirst(from,"row")?.textContent||0)+1,blip=xmlFirst(anchor,"blip"),media=drawingRels.get(relationshipId(blip));
          if(media)add(sheetName,row,await imageUrl(media));
        }
      }
    }
  }

  const cellImages=await readXml("xl/cellimages.xml");
  if(cellImages){
    const cellRels=await relMap("xl/cellimages.xml"),idToUrl=new Map<string,string>();
    for(const pic of xmlNodes(cellImages,"pic")){
      const id=xmlFirst(pic,"cNvPr")?.getAttribute("name")||"",media=cellRels.get(relationshipId(xmlFirst(pic,"blip")));if(id&&media)idToUrl.set(id,await imageUrl(media));
    }
    wb.SheetNames.forEach(sheet=>{const ws=wb.Sheets[sheet];Object.keys(ws).filter(k=>!k.startsWith("!")).forEach(addr=>{const formula=String(ws[addr]?.f||"");const id=formula.match(/DISPIMG\(\s*[\"']([^\"']+)/i)?.[1];if(id&&idToUrl.has(id))add(sheet,XLSX.utils.decode_cell(addr).r+1,idToUrl.get(id)!);})});
  }
  return result;
}
function rowsFromSheet(wb:XLSX.WorkBook,name:string){ return XLSX.utils.sheet_to_json(wb.Sheets[name],{header:1,defval:""}) as unknown[][]; }
function detectEpisode(name:string){ return Number(name.match(/第?\s*(\d+)\s*话/)?.[1]||0); }

const DB_NAME="fanqie-workbench",DB_STORE="manual-assets";
function assetDb(){return new Promise<IDBDatabase>((resolve,reject)=>{const request=indexedDB.open(DB_NAME,1);request.onupgradeneeded=()=>{if(!request.result.objectStoreNames.contains(DB_STORE))request.result.createObjectStore(DB_STORE,{keyPath:"id"})};request.onsuccess=()=>resolve(request.result);request.onerror=()=>reject(request.error)})}
async function loadManualAssets(){const db=await assetDb();return new Promise<Asset[]>((resolve,reject)=>{const r=db.transaction(DB_STORE,"readonly").objectStore(DB_STORE).getAll();r.onsuccess=()=>resolve(r.result as Asset[]);r.onerror=()=>reject(r.error)})}
async function persistManualAsset(asset:Asset){const db=await assetDb();return new Promise<void>((resolve,reject)=>{const r=db.transaction(DB_STORE,"readwrite").objectStore(DB_STORE).put(asset);r.onsuccess=()=>resolve();r.onerror=()=>reject(r.error)})}
async function removeManualAsset(id:string){const db=await assetDb();return new Promise<void>((resolve,reject)=>{const r=db.transaction(DB_STORE,"readwrite").objectStore(DB_STORE).delete(id);r.onsuccess=()=>resolve();r.onerror=()=>reject(r.error)})}
function fileAsDataUrl(file:File){return new Promise<string>((resolve,reject)=>{const r=new FileReader();r.onload=()=>resolve(String(r.result));r.onerror=()=>reject(r.error);r.readAsDataURL(file)})}
const IMAGE_EXT=/\.(png|jpe?g|webp|gif)$/i;
function inferAssetKind(path:string):AssetKind|undefined{
  if(/(^|[\\/ _-])(场景|环境|地点|scene)([\\/ _-]|$)/i.test(path))return "场景";
  if(/(^|[\\/ _-])(道具|物件|物品|prop)([\\/ _-]|$)/i.test(path))return "道具";
  if(/(^|[\\/ _-])(人物|人设|角色|character|role)([\\/ _-]|$)/i.test(path))return "人物";
}
function assetNameFromPath(path:string){
  const raw=(path.split(/[\\/]/).pop()||"").replace(/\.[^.]+$/,"").replace(/^\d+[._、\s-]*/,"").trim();
  return raw.replace(/[._-]+/g," ").replace(/\s*(正面|侧面|背面|近脸|脸部|半身|全身|三视图|四视图|设定图|参考图|场景图|道具图)\s*$/i,"").trim()||raw||"待补充名称";
}
function mergeFileAssets(items:{path:string;url:string}[],scopeLabel:string){
  const grouped=new Map<string,{kind:AssetKind;name:string;urls:string[];paths:string[];uncertain:boolean}>();
  items.forEach(item=>{
    const inferred=inferAssetKind(item.path),kind=inferred||"人物",name=assetNameFromPath(item.path),key=`${kind}|${name}`;
    const current=grouped.get(key)||{kind,name,urls:[],paths:[],uncertain:!inferred};current.urls.push(item.url);current.paths.push(item.path);current.uncertain ||= !inferred;grouped.set(key,current);
  });
  return [...grouped.values()].map((g,i):Asset=>({id:`F-${Date.now()}-${i}`,name:g.name,kind:g.kind,episodes:scopeLabel,note:`文件导入 · 共${g.urls.length}张${g.uncertain?" · 类型待确认":""}`,status:g.uncertain||g.name==="待补充名称"?"需补充":"待审核",preview:g.urls[0],source:"file",sheet:g.paths[0]}));
}

export default function Home(){
  const [tab,setTab]=useState<"assets"|"optimize"|"shots"|"rules"|"cost">("assets");
  const [scopeMode,setScopeMode]=useState<"range"|"custom">("range"),[start,setStart]=useState(1),[end,setEnd]=useState(10),[custom,setCustom]=useState("1,3,5");
  const [assets,setAssets]=useState<Asset[]>([]),[assetFile,setAssetFile]=useState(""),[assetKind,setAssetKind]=useState<"全部"|AssetKind>("全部");
  const [shots,setShots]=useState<Shot[]>([]),[scriptFile,setScriptFile]=useState(""),[selectedEpisode,setSelectedEpisode]=useState<number|"全部">("全部"),[selectedGroup,setSelectedGroup]=useState<DialogGroup|null>(null);
  const [blockingShotId,setBlockingShotId]=useState<string|null>(null);
  const [packageMode,setPackageMode]=useState<"smart"|"all">("smart");
  const [optimizations,setOptimizations]=useState<OptimizeItem[]>([]),[optEpisode,setOptEpisode]=useState<number|"全部">("全部");
  const [aliases,setAliases]=useState<Record<string,string>>({});
  const [assetEditor,setAssetEditor]=useState<{kind:AssetKind;name:string;episodes:string;note:string;form:string;status:AssetStatus;preview:string;editId?:string;source?:Asset["source"]}|null>(null);
  const [notice,setNotice]=useState(""),[rulesOpen,setRulesOpen]=useState(false),[apiBudget,setApiBudget]=useState(100);
  const assetInput=useRef<HTMLInputElement>(null),scriptInput=useRef<HTMLInputElement>(null);
  const scopeLabel=scopeMode==="range"?`第${start}—${end}话`:`第${custom||"—"}话`;
  const assetNames=useMemo(()=>new Set(assets.filter(a=>a.kind==="人物").map(a=>a.name)),[assets]);
  const visibleAssets=assets.filter(a=>assetKind==="全部"||a.kind===assetKind);
  const visibleShots=shots.filter(s=>selectedEpisode==="全部"||s.episode===selectedEpisode);
  const blockingShot=shots.find(s=>s.id===blockingShotId)||null;
  const episodes=[...new Set(shots.map(s=>s.episode))].sort((a,b)=>a-b);
  const visibleOptimizations=optimizations.filter(o=>optEpisode==="全部"||o.episode===optEpisode);
  const acceptedOptimizations=optimizations.filter(o=>o.state==="已接受"||o.state==="已编辑").length;
  const orientationCounts={竖图:visibleShots.filter(s=>s.orientation==="竖图").length,横图:visibleShots.filter(s=>s.orientation==="横图").length,方图:visibleShots.filter(s=>s.orientation==="方图").length};
  const shotConflicts=(s:Shot)=>continuityConflicts(s,shots[shots.findIndex(x=>x.id===s.id)-1]);
  const blockingConflictCount=shots.reduce((n,s)=>n+shotConflicts(s).length,0);
  const issueCount=shots.reduce((n,s)=>n+s.issues.filter(i=>["error","suggest","warning"].includes(i.level)).length,0)+blockingConflictCount;
  const issueStats={error:shots.reduce((n,s)=>n+s.issues.filter(i=>i.level==="error").length,0),suggest:shots.reduce((n,s)=>n+s.issues.filter(i=>i.level==="suggest").length,0),temporary:shots.reduce((n,s)=>n+s.issues.filter(i=>i.level==="temporary").length,0),info:shots.reduce((n,s)=>n+s.issues.filter(i=>i.level==="info").length,0)};
  function flash(v:string){setNotice(v);window.setTimeout(()=>setNotice(""),2200)}
  useEffect(()=>{try{const saved=localStorage.getItem("fanqie-role-aliases");if(saved)queueMicrotask(()=>setAliases(JSON.parse(saved)))}catch{}loadManualAssets().then(saved=>setAssets(cur=>[...cur.filter(a=>a.source!=="manual"),...saved])).catch(()=>{})},[]);

  function openAssetEditor(kind:AssetKind="人物",name="",episode?:number){setAssetEditor({kind,name,episodes:episode?String(episode):scopeLabel,note:"",form:"",status:"待审核",preview:""})}
  function editImportedAsset(asset:Asset){setAssetEditor({kind:asset.kind,name:asset.name,episodes:asset.episodes,note:asset.note,form:asset.form||asset.note,status:asset.status,preview:asset.preview||"",editId:asset.id,source:asset.source})}
  function revalidateAll(nextAssets:Asset[],nextAliases=aliases){const names=new Set(nextAssets.filter(a=>a.kind==="人物").map(a=>a.name));setShots(cur=>cur.map(s=>{const {issues,...base}=s;void issues;return{...s,issues:validateShot(base,names,nextAliases)}}))}
  async function saveAssetEditor(){
    if(!assetEditor?.name.trim())return flash("请先填写资产名称");
    if(assetEditor.editId){
      const next=assets.map(a=>a.id===assetEditor.editId?{...a,...assetEditor,name:assetEditor.name.trim(),note:assetEditor.form||assetEditor.note,form:assetEditor.form}:a);setAssets(next);revalidateAll(next);setAssetEditor(null);flash(`已更新“${assetEditor.name.trim()}”`);return;
    }
    const asset:Asset={...assetEditor,name:assetEditor.name.trim(),id:`M-${Date.now()}`,source:"manual"};await persistManualAsset(asset);
    const next=[...assets,asset];setAssets(next);revalidateAll(next);setAssetEditor(null);flash(`已把“${asset.name}”补充到工作台资产库`);
  }
  async function deleteManual(id:string){await removeManualAsset(id);const next=assets.filter(a=>a.id!==id);setAssets(next);revalidateAll(next);flash("已删除工作台补充资产")}

  async function importAssets(file:File){
    const buffer=await file.arrayBuffer(); const wb=XLSX.read(buffer,{type:"array",cellFormula:true}); const images=await workbookImagesByRow(buffer,wb);
    const sheetKinds:Record<string,AssetKind>={};wb.SheetNames.forEach(n=>{if(/索引/.test(n))return;if(/场景/.test(n))sheetKinds[n]="场景";else if(/道具/.test(n))sheetKinds[n]="道具";else if(/人设|人物|角色设定/.test(n))sheetKinds[n]="人物"});
    const parsed:Asset[]=[];
    Object.entries(sheetKinds).forEach(([sheet,kind])=>{
      const rows=rowsFromSheet(wb,sheet).map(r=>r.map(text));
      const headerAt=rows.findIndex(r=>r.some(v=>/人物.*身份|人物名称|角色名称|场景.*编号|场景名称|道具.*编号|道具名称|图片\s*1|场景图|形态.*说明|剧情用途/.test(v)));
      if(headerAt<0)return;const h=rows[headerAt],nameI=findCol(h,kind==="人物"?/人物.*身份|人物名称|角色名称|^人物$|^角色$/:kind==="场景"?/场景.*编号|场景名称|^场景$/:/道具.*编号|道具名称|^道具$/),epI=findCol(h,/出现话数|话数|出现集数/),descI=findCol(h,/形态.*说明|说明|剧情用途|用途|备注|状态/);
      rows.slice(headerAt+1).forEach((r,offset)=>{
        const row=headerAt+offset+2,raw=text(r[nameI>=0?nameI:0]),name=raw.split(/\r?\n/).map(text).find(Boolean)||"";
        if(!name||name.length>50||/^(待补说明|范围|备注|说明[:：]?|人物名称|本页|后续)/.test(name))return;
        const rowImages=images.get(sheet)?.get(row)||[];if(!rowImages.length&&!r.some(Boolean))return;
        const identity=raw.split(/\r?\n/).map(text).filter(Boolean).slice(1).join("；"),form=text(r[descI]);
        const describedEpisodes=form.match(/第\s*\d+(?:[—\-至、；;]\s*\d+)*\s*话/g)?.join("、")||"";
        parsed.push({id:`${kind[0]}-${sheet}-R${row}`,name,kind,episodes:text(r[epI])||describedEpisodes||scopeLabel,note:[identity,form].filter(Boolean).join(" · ")||`${kind}标准资产`,form,preview:rowImages[0],status:rowImages.length?"已锁定":"需补充",source:"excel",sheet,row});
      });
    });
    const manual=await loadManualAssets().catch(()=>[] as Asset[]),next=[...parsed,...manual];setAssets(next);setAssetFile(file.name);revalidateAll(next);
    const withImages=parsed.filter(a=>a.preview).length;
    flash(`已按表格行识别 ${parsed.filter(a=>a.kind==="人物").length} 项人物、${parsed.filter(a=>a.kind==="场景").length} 项场景、${parsed.filter(a=>a.kind==="道具").length} 项道具；正确绑定 ${withImages} 张首图`);
  }

  async function importAssetFiles(files:FileList){
    const selected=[...files];if(!selected.length)return;
    if(selected.length===1&&/\.xlsx$/i.test(selected[0].name))return importAssets(selected[0]);
    const collected:{path:string;url:string}[]=[];let skipped=0;
    for(const file of selected){
      if(/\.xlsx$/i.test(file.name)){skipped++;continue}
      if(/\.zip$/i.test(file.name)){
        try{
          const zip=await JSZip.loadAsync(await file.arrayBuffer());
          for(const entry of Object.values(zip.files)){
            if(entry.dir||!IMAGE_EXT.test(entry.name)||/(^|\/)__MACOSX\//.test(entry.name))continue;
            const bytes=await entry.async("arraybuffer");collected.push({path:entry.name,url:URL.createObjectURL(new Blob([bytes],{type:mimeFor(entry.name)}))});
          }
        }catch{skipped++}
      }else if(file.type.startsWith("image/")||IMAGE_EXT.test(file.name))collected.push({path:file.name,url:await fileAsDataUrl(file)});
      else skipped++;
    }
    if(!collected.length){flash("没有找到可识别的图片；ZIP内请放入PNG、JPG或WEBP文件");return}
    const parsed=mergeFileAssets(collected,scopeLabel),manual=await loadManualAssets().catch(()=>[] as Asset[]);
    const next=[...assets.filter(a=>a.source!=="manual"),...parsed,...manual];setAssets(next);setAssetFile(selected.map(f=>f.name).join("、"));revalidateAll(next);
    flash(`已从${selected.some(f=>/\.zip$/i.test(f.name))?"压缩包／文件":"文件"}识别 ${parsed.length} 组资产、${collected.length} 张图片${skipped?`；${skipped}个文件未处理`:""}`);
  }

  async function importScript(file:File){
    const buffer=await file.arrayBuffer(); const wb=XLSX.read(buffer,{type:"array"}); const made:Shot[]=[];
    wb.SheetNames.forEach((sheetName,si)=>{
      const episode=detectEpisode(sheetName)||si+1; const rows=rowsFromSheet(wb,sheetName).map(r=>r.map(text)).filter(r=>r.some(Boolean)); if(rows.length<2)return;
      const headerAt=rows.findIndex(r=>r.some(v=>/格号|镜号/.test(v))&&r.some(v=>/画面内容|画面描述/.test(v))); if(headerAt<0)return;
      const h=rows[headerAt], col=(re:RegExp)=>findCol(h,re); const idx={no:col(/格号|镜号|序号/),characters:col(/出现角色|出场角色|角色/),scene:col(/当前场景|场景/),weather:col(/天气/),time:col(/时间/),size:col(/景别/),angle:col(/机位|角度/),content:col(/画面内容|画面描述|分镜内容/),dialogue:col(/台词|对白/)};
      rows.slice(headerAt+1).forEach((r,ri)=>{const content=text(r[idx.content]);if(!content)return;const dialogue=text(r[idx.dialogue]),characters=text(r[idx.characters]),scene=text(r[idx.scene]),size=text(r[idx.size]),angle=text(r[idx.angle]),emotion=inferEmotion(content+dialogue),sceneId=sceneCode(episode,scene||"场景待确认"),previous=made.at(-1);const structural={id:`E${episode}-${ri+1}`,episode,no:text(r[idx.no])||String(ri+1),characters,scene,sceneId,cameraId:inferCamera(angle),axisId:`AXIS-${sceneId}`,weather:text(r[idx.weather]),time:text(r[idx.time]),size,angle,content,dialogue,emotion,intensity:inferIntensity(content+dialogue,emotion),mode:"规则建议" as Mode,orientation:inferOrientation(content,size,characters,angle)};const base={...structural,placements:buildPlacements(characters,content,previous?.sceneId===sceneId?previous:undefined)};made.push({...base,issues:validateShot(base,assetNames,aliases)})});
    });
    setShots(made);setOptimizations(made.map(optimizeShot));setScriptFile(file.name);setSelectedEpisode("全部");setOptEpisode("全部");setTab("optimize");
    flash(`已识别 ${new Set(made.map(s=>s.episode)).size} 话、${made.length} 个分镜，已进入分镜优化`);
  }

  function patchOptimization(id:string,patch:Partial<OptimizeItem>){setOptimizations(cur=>cur.map(o=>o.id===id?{...o,...patch}:o))}
  function acceptSafeOptimizations(){setOptimizations(cur=>cur.map(o=>(optEpisode==="全部"||o.episode===optEpisode)&&o.risk!=="高"?{...o,state:"已接受"}:o));flash("已接受当前范围的低／中风险建议；高风险拆分仍需逐格确认")}
  function confirmOptimizedStoryboard(){
    const pending=visibleOptimizations.filter(o=>o.state==="待确认");if(pending.length)return flash(`还有 ${pending.length} 条建议待确认`);
    setShots(cur=>cur.filter(s=>{const o=optimizations.find(x=>x.shotId===s.id);return !(o&&(o.state==="已接受"||o.state==="已编辑")&&o.action==="删除")}).map(s=>{const o=optimizations.find(x=>x.shotId===s.id);return o&&(o.state==="已接受"||o.state==="已编辑")&&["改写","拆分","合并"].includes(o.action)?{...s,content:o.suggestion}:s}));
    setTab("shots");flash("优化版分镜已确认，已送入画面生产")
  }

  function patchShot(id:string,patch:Partial<Shot>){setShots(cur=>cur.map(s=>s.id===id?{...s,...patch}:s))}
  function patchPlacement(shotId:string,index:number,patch:Partial<Placement>){setShots(cur=>cur.map(s=>s.id===shotId?{...s,placements:s.placements.map((p,i)=>i===index?{...p,...patch}:p)}:s))}
  function bulkPatch(patch:Partial<Shot>){const ids=new Set(visibleShots.map(s=>s.id));setShots(cur=>cur.map(s=>ids.has(s.id)?{...s,...patch}:s));flash(`已统一修改当前范围 ${ids.size} 个镜头`)}
  function rerunAutoAnalysis(){const ids=new Set(visibleShots.map(s=>s.id));setShots(cur=>cur.map(s=>{if(!ids.has(s.id))return s;const combined=s.content+s.dialogue,emotion=inferEmotion(combined);return{...s,emotion,intensity:inferIntensity(combined,emotion),mode:"规则建议",orientation:inferOrientation(s.content,s.size,s.characters,s.angle)}}));flash(`已重新分析当前范围 ${ids.size} 个镜头`)}
  function confirmAlias(source:string,candidate:string){const next={...aliases,[source]:candidate};setAliases(next);localStorage.setItem("fanqie-role-aliases",JSON.stringify(next));setShots(cur=>cur.map(s=>{const {issues,...base}=s;void issues;return{...s,issues:validateShot(base,assetNames,next)}}));flash(`已记住：${source} → ${candidate}`)}
  const groups=useMemo(()=>{
    const out:DialogGroup[]=[];let current:DialogGroup|undefined;
    visibleShots.forEach(s=>{
      const refs=referenceNames(s,assetNames,aliases);const light=`${s.weather}|${s.time}`,hard=`${s.episode}|${s.scene}|${light}|${resolvedMode(s)==="Q版吐槽"?"Q":"N"}`;
      const prev=current?.shots.at(-1),prevHard=prev?`${prev.episode}|${prev.scene}|${prev.weather}|${prev.time}|${resolvedMode(prev)==="Q版吐槽"?"Q":"N"}`:"";
      if(!current||hard!==prevHard||current.shots.length>=6){current={id:`C${String(out.length+1).padStart(2,"0")}`,scene:s.scene||"场景待确认",refs:[],shots:[],reason:resolvedMode(s)==="Q版吐槽"?"Q版镜头单独分组":"同一话、连续场景与时间光线"};out.push(current)}
      current.refs=[...new Set([...current.refs,...refs])];current.shots.push(s);
    });return out;
  },[visibleShots,assetNames,aliases]);
  function taskPackageFor(group:DialogGroup){return `【会话参考】上传本组涉及的已审核人物/场景/道具标准图：${[...new Set(group.refs)].join("、")||"按镜头补充"}。同一对话框保持人物、服装、场景结构、光线与洁净规则一致。\n\n${group.shots.map((s,i)=>`—— ${i+1}/${group.shots.length} · 第${s.episode}话 ${s.no} ——\n${promptFor(s,assetNames,aliases)}`).join("\n\n")}`}
  function allPackagesText(){return groups.map((g,i)=>`====================\n对话框 ${i+1}/${groups.length} · ${g.id} · ${g.scene}\n${g.reason} · ${g.shots.length}格\n====================\n\n${taskPackageFor(g)}`).join("\n\n\n")}
  function copy(v:string){navigator.clipboard.writeText(v);flash("已复制")}
  function copyShotPrompt(s:Shot){const conflicts=shotConflicts(s);if(conflicts.length)return flash(`存在${conflicts.length}项站位冲突，请先修正`);copy(promptFor(s,assetNames,aliases))}
  function copyGroupPackage(group:DialogGroup){const conflicts=group.shots.reduce((n,s)=>n+shotConflicts(s).length,0);if(conflicts)return flash(`本组存在${conflicts}项站位冲突，已停止复制`);copy(taskPackageFor(group))}
  function copyAllPackages(){if(blockingConflictCount)return flash(`当前范围存在${blockingConflictCount}项站位冲突，已停止复制`);copy(allPackagesText())}

  return <main className="shell">
    {notice&&<div className="toast">{notice}</div>}
    <header className="topbar"><div className="brand"><span>F</span><div><b>漫画生图工作台</b><small>V16 · 人物站位稳定版</small></div></div><div className="top-status"><i/> V16 · API未连接</div></header>
    <section className="hero"><div><p className="eyebrow">PROJECT WORKSPACE</p><h1>先锁定资产，再生产分镜</h1><p>把人物、场景、常用道具与具体分镜分开管理；审核通过的资产自动成为后续生成标准。</p></div><div className="scope-card"><span>当前生产范围</span><b>{scopeLabel}</b><button onClick={()=>setTab("assets")}>调整范围</button></div></section>
    <nav className="tabs">
      <button className={tab==="assets"?"active":""} onClick={()=>setTab("assets")}><b>01</b> 人设与资产</button>
      <button className={tab==="optimize"?"active":""} onClick={()=>setTab("optimize")}><b>02</b> 分镜优化</button>
      <button className={tab==="shots"?"active":""} onClick={()=>setTab("shots")}><b>03</b> 分镜生产</button>
      <button className={tab==="rules"?"active":""} onClick={()=>setTab("rules")}><b>04</b> 生产规范</button>
      <button className={tab==="cost"?"active":""} onClick={()=>setTab("cost")}><b>05</b> 产能与成本</button>
    </nav>

    {tab==="assets"&&<section className="workspace">
      <div className="section-head"><div><p className="eyebrow">ASSET PRODUCTION</p><h2>人设与资产生产</h2><p>选择任意话数范围，导入一份包含人物与场景的项目资产表。道具按高频或剧情关键程度补充。</p></div><div className="status-pill">{assets.length?`已载入 ${assets.length} 项资产`:"等待导入"}</div></div>
      <div className="asset-setup">
        <article className="card scope-panel"><h3>1. 选择生产话数</h3><div className="seg"><button className={scopeMode==="range"?"on":""} onClick={()=>setScopeMode("range")}>连续范围</button><button className={scopeMode==="custom"?"on":""} onClick={()=>setScopeMode("custom")}>自定义话数</button></div>{scopeMode==="range"?<div className="range-inputs"><label>从第<input type="number" min="1" value={start} onChange={e=>setStart(+e.target.value)}/>话</label><span>—</span><label>到第<input type="number" min={start} value={end} onChange={e=>setEnd(+e.target.value)}/>话</label></div>:<label className="wide-input">话数<input value={custom} onChange={e=>setCustom(e.target.value)} placeholder="例如 1,3,5-8"/></label>}<p className="hint">工作台不固定“前10话”，每个项目都可以重新选择。</p></article>
        <article className="card upload-panel"><h3>2. 导入项目资产</h3><p>支持 Excel、ZIP压缩包和单张／批量图片。Excel按“人设／场景／道具”表格行绑定；ZIP优先按同名文件夹分类；图片可多选。同一资产的正面、侧面、背面会自动合并。</p><input ref={assetInput} hidden multiple type="file" accept=".xlsx,.zip,image/png,image/jpeg,image/webp,image/gif" onChange={e=>e.target.files&&importAssetFiles(e.target.files)}/><button className="primary" onClick={()=>assetInput.current?.click()}>{assetFile?"重新导入":"选择Excel、ZIP或图片"}</button>{assetFile&&<span className="filename">{assetFile}</span>}<small className="storage-note">推荐ZIP结构：人物／场景／道具文件夹；文件名写“人物名_正面”等。无法判断的资产会标记为“需补充”。</small><button className="link-btn" onClick={()=>{setAssets(DEMO_ASSETS);setAssetFile("玄门项目结构示例");flash("已载入结构示例；正式使用请导入项目资产")}}>预览示例结构</button></article>
      </div>
      <div className="summary-grid"><article><span>人物资产</span><b>{assets.filter(a=>a.kind==="人物").length}</b><small>审核通过后成为角色标准</small></article><article><span>场景资产</span><b>{assets.filter(a=>a.kind==="场景").length}</b><small>合格后进入场景母版</small></article><article><span>道具资产</span><b>{assets.filter(a=>a.kind==="道具").length}</b><small>高频／关键道具才需建立</small></article><article><span>已锁定</span><b>{assets.filter(a=>a.status==="已锁定").length}</b><small>可用于分镜匹配</small></article></div>
      <div className="card asset-list"><div className="list-head"><div><h3>工作台资产库</h3><p>Excel资产按所在行绑定；压缩包和图片按目录、文件名归类；分镜里新发现的人物、场景或道具也可以直接补充。</p></div><div className="asset-actions"><button className="add-asset" onClick={()=>openAssetEditor()}>＋ 新增资产</button><div className="filters">{(["全部","人物","场景","道具"] as const).map(k=><button key={k} className={assetKind===k?"on":""} onClick={()=>setAssetKind(k)}>{k}</button>)}</div></div></div>
        {!visibleAssets.length?<div className="empty"><b>还没有资产</b><span>导入Excel、ZIP或图片，或直接点击“新增资产”。</span></div>:<div className="asset-grid">{visibleAssets.map(a=><article key={a.id} className="asset-card">{a.preview?<img src={a.preview} alt=""/>:<div className={`asset-placeholder ${a.kind}`}>{a.kind[0]}</div>}<div><small>{a.source==="manual"?"工作台补充":a.source==="file"?`文件导入${a.sheet?` · ${a.sheet}`:""}`:`${a.sheet||"Excel"} · 第${a.row||"—"}行`} · {a.kind}</small><h4>{a.name}</h4><p>{a.note} · 出现话数 {a.episodes||"待确认"}</p><div className="asset-card-actions"><select value={a.status} onChange={e=>setAssets(cur=>cur.map(x=>x.id===a.id?{...x,status:e.target.value as AssetStatus}:x))}><option>待生成</option><option>待审核</option><option>已锁定</option><option>需补充</option></select><button onClick={()=>editImportedAsset(a)}>编辑</button>{a.source==="manual"&&<button onClick={()=>deleteManual(a.id)}>删除</button>}</div></div></article>)}</div>}
      </div>
    </section>}

    {tab==="optimize"&&<section className="workspace">
      <div className="section-head"><div><p className="eyebrow">STORYBOARD OPTIMIZATION</p><h2>分镜优化</h2><p>原始分镜锁定不覆盖；检查静态可实现性、无效过渡、站位与空间连续性，确认后才进入画面生产。</p></div><input ref={scriptInput} hidden type="file" accept=".xlsx" onChange={e=>e.target.files?.[0]&&importScript(e.target.files[0])}/><button className="primary" onClick={()=>scriptInput.current?.click()}>{scriptFile?"重新导入原始分镜":"导入原始分镜Excel"}</button></div>
      <div className="opt-summary"><article><span>原始分镜</span><b>{shots.length}</b><small>锁定保留</small></article><article><span>建议拆分</span><b>{optimizations.filter(o=>o.action==="拆分").length}</b><small>必须逐格确认</small></article><article><span>可合并／删除</span><b>{optimizations.filter(o=>o.action==="合并"||o.action==="删除").length}</b><small>减少无效镜头</small></article><article><span>已确认</span><b>{acceptedOptimizations}</b><small>接受或编辑</small></article></div>
      {episodes.map(ep=>{const count=shots.filter(s=>s.episode===ep).length;return <div key={ep} className={`episode-budget ${count>35?"over":count>=30?"good":"low"}`}><b>第{ep}话</b><span>当前 {count} 格</span><em>{count>35?"超过35格，需继续合并／删除":count>=30?"处于30—35格正常范围":"低于30格，检查是否遗漏必要信息"}</em></div>})}
      <div className="card optimize-panel"><div className="list-head"><div><h3>逐格诊断与优化建议</h3><p>拆分不是越细越好；一格必须能静态成立，并且具备明确的信息或情绪作用。</p></div><div className="bulk-controls"><select value={optEpisode} onChange={e=>setOptEpisode(e.target.value==="全部"?"全部":+e.target.value)}><option value="全部">全部话数</option>{episodes.map(e=><option key={e} value={e}>第{e}话</option>)}</select><button onClick={acceptSafeOptimizations}>接受安全建议</button><button className="confirm-board" onClick={confirmOptimizedStoryboard}>确认优化版并进入生产</button></div></div>
        {!optimizations.length?<div className="empty"><b>等待原始分镜</b><span>导入后会自动生成“保留／拆分／合并／删除／改写”建议。</span></div>:<div className="optimization-list">{visibleOptimizations.map(o=><article key={o.id} className={`optimization-row ${o.state}`}><div className="opt-original"><span>第{o.episode}话 · 原{o.originalNo}格</span><strong>{o.original}</strong><small>原始内容已锁定</small></div><div className="opt-arrow">→</div><div className="opt-advice"><div><select value={o.action} onChange={e=>patchOptimization(o.id,{action:e.target.value as OptimizeAction,state:"已编辑"})}>{(["保留","拆分","合并","删除","改写"] as OptimizeAction[]).map(x=><option key={x}>{x}</option>)}</select><i className={`risk-${o.risk}`}>{o.risk}风险</i></div><p>{o.reason}</p><textarea value={o.suggestion} onChange={e=>patchOptimization(o.id,{suggestion:e.target.value,state:"已编辑"})}/></div><div className="opt-actions"><button className="accept" onClick={()=>patchOptimization(o.id,{state:"已接受"})}>接受</button><button onClick={()=>patchOptimization(o.id,{state:"已拒绝"})}>保留原格</button><small>{o.state}</small></div></article>)}</div>}
      </div>
      <div className="card output-standard"><b>正式成图尺寸</b><span>保持所选画幅等比；短边不得低于1280px。能从生成源导出更大版本时优先更大，并给后期截取特写保留安全区域。</span></div>
    </section>}

    {tab==="shots"&&<section className="workspace">
      <div className="section-head"><div><p className="eyebrow">STORYBOARD PRODUCTION</p><h2>分镜画面生产</h2><p>读取真实分镜脚本，先校验资产与脚本冲突，再给出情绪、强度和表演方式建议。</p></div><input ref={scriptInput} hidden type="file" accept=".xlsx" onChange={e=>e.target.files?.[0]&&importScript(e.target.files[0])}/><button className="primary" onClick={()=>scriptInput.current?.click()}>{scriptFile?"重新导入脚本":"导入分镜Excel"}</button></div>
      <div className="process-strip"><div className={assets.length?"done":""}><b>1</b><span>资产已锁定</span></div><i>→</i><div className={shots.length?"done":""}><b>2</b><span>脚本识别</span></div><i>→</i><div className={shots.length?"done":""}><b>3</b><span>冲突检查</span></div><i>→</i><div><b>4</b><span>人工确认表演</span></div><i>→</i><div><b>5</b><span>复制任务包</span></div></div>
      <div className="summary-grid compact"><article><span>已识别分镜</span><b>{shots.length}</b><small>{scriptFile||"未导入"}</small></article><article><span>覆盖话数</span><b>{episodes.length}</b><small>{episodes.length?`第${episodes.join("、")}话`:"—"}</small></article><article><span>需要处理</span><b className={issueCount?"warn":""}>{issueCount}</b><small>真正缺失／错字待确认／脚本冲突</small></article><article><span>对话框任务包</span><b>{groups.length}</b><small>按连续场景与时间光线分组</small></article></div>
      {shots.length>0&&<div className="card role-match-panel"><div className="list-head"><div><h3>角色名称匹配与例外处理</h3><p>括号状态、错别字、临时角色和画外音分开判断，不再全部算作“缺少人设”。</p></div><span className="status-pill">已记住 {Object.keys(aliases).length} 条映射</span></div><div className="match-stats"><span className="error"><b>{issueStats.error}</b>正式人设确实缺失</span><span className="suggest"><b>{issueStats.suggest}</b>疑似错字待确认</span><span className="temporary"><b>{issueStats.temporary}</b>临时角色无需人设</span><span className="info"><b>{issueStats.info}</b>电话／状态已识别</span></div>{Object.keys(aliases).length>0&&<div className="alias-list"><b>已保存映射</b>{Object.entries(aliases).map(([from,to])=><span key={from}>{from} → {to}<button onClick={()=>{const next={...aliases};delete next[from];setAliases(next);localStorage.setItem("fanqie-role-aliases",JSON.stringify(next));setShots(cur=>cur.map(s=>{const {issues,...base}=s;void issues;return{...s,issues:validateShot(base,assetNames,next)}}))}}>删除</button></span>)}</div>}</div>}
      <div className="card"><div className="list-head"><div><h3>镜头分析</h3><p>自动判断情绪、强度、表演与画幅；当前画幅：竖图 {orientationCounts.竖图}｜横图 {orientationCounts.横图}｜方图 {orientationCounts.方图}。</p></div><div className="bulk-controls"><select value={selectedEpisode} onChange={e=>setSelectedEpisode(e.target.value==="全部"?"全部":+e.target.value)}><option value="全部">全部话数</option>{episodes.map(e=><option key={e} value={e}>第{e}话</option>)}</select><select defaultValue="" onChange={e=>{if(e.target.value)bulkPatch({orientation:e.target.value as Orientation});e.currentTarget.value=""}}><option value="" disabled>统一画幅</option>{ORIENTATIONS.map(x=><option key={x} value={x}>{x}</option>)}</select><select defaultValue="" onChange={e=>{if(e.target.value)bulkPatch({intensity:+e.target.value});e.currentTarget.value=""}}><option value="" disabled>统一强度</option>{[1,2,3,4,5].map(x=><option key={x} value={x}>{x}级</option>)}</select><select defaultValue="" onChange={e=>{if(e.target.value)bulkPatch({mode:e.target.value as Mode});e.currentTarget.value=""}}><option value="" disabled>统一表演</option>{MODES.map(x=><option key={x} value={x}>{x}</option>)}</select><button onClick={rerunAutoAnalysis}>重新自动分析</button></div></div>
        {!shots.length?<div className="empty"><b>等待正式分镜脚本</b><span>先导入项目资产表，再导入分镜Excel，系统会自动检查缺图、站位和标注冲突。</span></div>:<div className="shot-list">{visibleShots.map(s=>{const previous=shots[shots.findIndex(x=>x.id===s.id)-1],conflicts=continuityConflicts(s,previous);return <article key={s.id} className={`shot-row ${conflicts.length?"blocking-conflict":""}`}><div className="shot-no"><b>{s.no}</b><span>第{s.episode}话</span></div><div className="shot-main"><strong>{s.content}</strong><p>{s.scene||"场景待确认"} · {s.sceneId} · {s.cameraId} · {s.characters||"角色待确认"}</p>{conflicts.length>0&&<div className="issues">{conflicts.map(x=><span className="error" key={x}>站位连续性冲突：{x}</span>)}</div>}{s.issues.length>0&&<div className="issues">{s.issues.map((x,i)=><span className={x.level} key={`${x.message}-${i}`}>{x.message}{x.level==="suggest"&&x.source&&x.candidate&&<button onClick={()=>confirmAlias(x.source!,x.candidate!)}>确认映射</button>}{x.level==="error"&&x.source&&<button onClick={()=>openAssetEditor("人物",x.source,s.episode)}>补充到资产库</button>}{x.level==="temporary"&&<button onClick={()=>openAssetEditor("人物",x.message.split("：")[0],s.episode)}>需要固定时加入</button>}</span>)}</div>}</div><div className="performance"><label>画幅<select value={s.orientation} onChange={e=>patchShot(s.id,{orientation:e.target.value as Orientation})}>{ORIENTATIONS.map(x=><option key={x} value={x}>{x}</option>)}</select></label><label>情绪<select value={s.emotion} onChange={e=>patchShot(s.id,{emotion:e.target.value})}>{EMOTIONS.map(x=><option key={x} value={x}>{x}</option>)}</select></label><label>强度<select value={s.intensity} onChange={e=>patchShot(s.id,{intensity:+e.target.value})}>{[1,2,3,4,5].map(x=><option key={x} value={x}>{x}级</option>)}</select></label><label>表演<select value={s.mode} onChange={e=>patchShot(s.id,{mode:e.target.value as Mode})}>{MODES.map(x=><option key={x} value={x}>{x}</option>)}</select><small>→ {resolvedMode(s)}</small></label></div><div className="shot-actions"><button className="blocking" onClick={()=>setBlockingShotId(s.id)}>站位</button><button className="copy" onClick={()=>copy(promptFor(s,assetNames,aliases))}>复制提示词</button></div></article>})}</div>}
      </div>
      <div className="card"><div className="list-head"><div><h3>按对话框生成任务包</h3><p>同一话、连续场景、时间光线和空间状态归为一组；人物参考取连续段并集。Q版强制另开对话框。</p></div><span className="status-pill">每组最多6格</span></div><div className="seg package-mode"><button className={packageMode==="smart"?"on":""} onClick={()=>setPackageMode("smart")}>智能分组·逐组复制</button><button className={packageMode==="all"?"on":""} onClick={()=>setPackageMode("all")}>全部打包·自己分</button></div>{packageMode==="smart"?<div className="group-grid">{groups.map(g=><button key={g.id} onClick={()=>setSelectedGroup(g)}><span>{g.id}</span><b>{g.scene}</b><small>{g.shots.length}格 · {g.reason}</small><em>参考并集：{[...new Set(g.refs)].join("、")||"按镜头补充"}</em></button>)}</div>:groups.length?<div className="all-package"><div><b>当前范围共 {groups.length} 个对话框、{visibleShots.length} 格</b><span>复制一次；总包内部已保留醒目的对话框分隔线，可自行拆分粘贴。</span></div><button className="primary" onClick={()=>copy(allPackagesText())}>复制全部任务包</button></div>:null}{!groups.length&&<div className="empty slim">导入分镜后自动生成任务包</div>}</div>
    </section>}

    {tab==="rules"&&<section className="workspace"><div className="section-head"><div><p className="eyebrow">PRODUCTION STANDARD</p><h2>生产规范</h2><p>规则默认折叠；系统硬规则锁定，项目管理员可以调整项目参数，学生只执行镜头任务。</p></div><span className="status-pill">规则版本 2026.09 · 已启用</span></div><div className="card rules-summary" onClick={()=>setRulesOpen(!rulesOpen)}><div><b>强制规则与质量标准</b><span>测试流程 · 三种景别与场景母版校准 · 画风锁 · 洁净度与细节预算 · 头发硬规则</span></div><button>{rulesOpen?"收起":"展开查看"}</button></div>{rulesOpen&&<div className="rules-grid">{HARD_RULES.map(([title,body],i)=><article className="card" key={title}><div><span>{String(i+1).padStart(2,"0")}</span><i>系统锁定</i></div><h3>{title}</h3><p>{body}</p></article>)}</div>}<div className="card permission"><h3>修改权限</h3><div><span><b>系统硬规则</b><small>不可修改 · 防止学生误删</small></span><span><b>项目级参数</b><small>管理员可调整 · 版本留痕</small></span><span><b>镜头级表演</b><small>可人工确认 · 情绪／强度／模式</small></span></div></div></section>}

    {tab==="cost"&&<section className="workspace"><div className="section-head"><div><p className="eyebrow">CAPACITY & COST</p><h2>产能与成本</h2><p>当前先记录半自动流程；API只预留小批量测试入口，不在浏览器保存密钥，也不会自动扣费。</p></div><span className="status-pill muted">API 未连接</span></div><div className="cost-layout"><article className="card"><h3>半自动模式（当前）</h3><div className="cost-row"><span>Excel识别与校验</span><b>自动</b></div><div className="cost-row"><span>提示词与任务包</span><b>自动</b></div><div className="cost-row"><span>图片生成</span><b>手动复制</b></div><div className="cost-row"><span>API图片费用</span><b>¥0</b></div></article><article className="card api-card"><div className="api-title"><div><h3>API小批量测试</h3><p>稳定后用5—10格测成本；服务端密钥、预算上限和急停开关缺一不可。</p></div><span>待配置</span></div><label>测试预算上限（元）<input type="number" value={apiBudget} onChange={e=>setApiBudget(+e.target.value)}/></label><button disabled>连接API并开始测试</button><small>当前按钮已安全禁用，不会产生费用。</small></article></div><div className="card roadmap"><h3>全自动学生版路线</h3><div><span><b>现在</b>半自动验证规则</span><i>→</i><span><b>下一步</b>文本AI分析表情</span><i>→</i><span><b>小批量</b>图像API测成本</span><i>→</i><span><b>稳定后</b>学生全自动工作台</span></div></div></section>}

    {assetEditor&&<div className="modal-backdrop" onClick={()=>setAssetEditor(null)}><div className="modal asset-editor" onClick={e=>e.stopPropagation()}><button className="close" onClick={()=>setAssetEditor(null)}>×</button><p className="eyebrow">WORKBENCH ASSET</p><h2>{assetEditor.name?`补充“${assetEditor.name}”`:"新增项目资产"}</h2><p>补充后会立即重新检查分镜，并同步更新单格提示词与对话框参考资产。</p><div className="editor-grid"><label>资产类型<select value={assetEditor.kind} onChange={e=>setAssetEditor({...assetEditor,kind:e.target.value as AssetKind})}><option>人物</option><option>场景</option><option>道具</option></select></label><label>名称<input value={assetEditor.name} onChange={e=>setAssetEditor({...assetEditor,name:e.target.value})} placeholder="例如 幼年元酒"/></label><label>出现话数<input value={assetEditor.episodes} onChange={e=>setAssetEditor({...assetEditor,episodes:e.target.value})} placeholder="例如 1—5"/></label><label>审核状态<select value={assetEditor.status} onChange={e=>setAssetEditor({...assetEditor,status:e.target.value as AssetStatus})}><option>待生成</option><option>待审核</option><option>已锁定</option><option>需补充</option></select></label><label className="span-2">形态／说明<input value={assetEditor.form} onChange={e=>setAssetEditor({...assetEditor,form:e.target.value,note:e.target.value})} placeholder="年龄、服装、身份、特殊形态或剧情状态"/></label><label className="span-2 image-upload">资产图片<input type="file" accept="image/png,image/jpeg,image/webp" onChange={async e=>{const f=e.target.files?.[0];if(f)setAssetEditor({...assetEditor,preview:await fileAsDataUrl(f)})}}/>{assetEditor.preview?<img src={assetEditor.preview} alt="待添加资产预览"/>:<span>上传三视图、场景图或道具图</span>}</label></div><button className="primary save-asset" onClick={saveAssetEditor}>保存到资产库</button><small className="storage-note">当前保存在此浏览器的项目资产库；更换电脑前请保留原始图片文件。</small></div></div>}

    {blockingShot&&<div className="modal-backdrop" onClick={()=>setBlockingShotId(null)}><div className="modal blocking-editor" onClick={e=>e.stopPropagation()}><button className="close" onClick={()=>setBlockingShotId(null)}>×</button><p className="eyebrow">BLOCKING · 第{blockingShot.episode}话 {blockingShot.no}</p><h2>人物站位与机位</h2><p>镜头变化不代表人物移动。同一场景默认继承上一格；只有剧情明确移动或改变姿态时才填写变化。</p><div className="blocking-head"><label>场景编号<input value={blockingShot.sceneId} onChange={e=>patchShot(blockingShot.id,{sceneId:e.target.value})}/></label><label>机位编号<input value={blockingShot.cameraId} onChange={e=>patchShot(blockingShot.id,{cameraId:e.target.value})}/></label><label>对峙轴线<input value={blockingShot.axisId} onChange={e=>patchShot(blockingShot.id,{axisId:e.target.value})}/></label></div><div className="placement-list">{blockingShot.placements.length?blockingShot.placements.map((p,i)=><article key={`${p.character}-${i}`}><b>{p.character}</b><label>落点<input value={p.anchor} onChange={e=>patchPlacement(blockingShot.id,i,{anchor:e.target.value})} placeholder="A／门边"/></label><label>姿态<select value={p.pose} onChange={e=>patchPlacement(blockingShot.id,i,{pose:e.target.value})}>{POSES.map(x=><option key={x}>{x}</option>)}</select></label><label>身体朝向<input value={p.facing} onChange={e=>patchPlacement(blockingShot.id,i,{facing:e.target.value})}/></label><label>视线目标<input value={p.gaze} onChange={e=>patchPlacement(blockingShot.id,i,{gaze:e.target.value})}/></label><label>移动路径<input value={p.movement} onChange={e=>patchPlacement(blockingShot.id,i,{movement:e.target.value,inherit:!e.target.value})} placeholder="无移动留空；例 A→C"/></label><label className="inherit"><input type="checkbox" checked={p.inherit} onChange={e=>patchPlacement(blockingShot.id,i,{inherit:e.target.checked})}/>继承上一格</label></article>):<div className="empty slim">本格没有可编辑的出镜人物</div>}</div><button className="primary" onClick={()=>setBlockingShotId(null)}>确认站位</button><small className="storage-note">若无明确移动动作却更换落点、姿态或朝向，镜头列表会显示冲突并阻止直接忽略。</small></div></div>}

    {selectedGroup&&<div className="modal-backdrop" onClick={()=>setSelectedGroup(null)}><div className="modal" onClick={e=>e.stopPropagation()}><button className="close" onClick={()=>setSelectedGroup(null)}>×</button><p className="eyebrow">{selectedGroup.id} · TASK PACKAGE</p><h2>{selectedGroup.scene}</h2><p>{selectedGroup.reason} · 共{selectedGroup.shots.length}格</p><textarea readOnly value={taskPackageFor(selectedGroup)}/><button className="primary" onClick={()=>copy(taskPackageFor(selectedGroup))}>复制完整任务包</button></div></div>}
  </main>
}
