"use strict";

const brands = ["肌研", "曼秀", "樂敦", "50惠", "MCC"];
const fields = ["曝光次數", "點擊次數（全部）", "連結點擊次數", "粉絲專頁的讚",
  "貼文的讚", "貼文留言", "貼文分享次數", "行動應用程式：購買（共享商品）",
  "網站：購買轉換值（共享商品）(TWD)", "花費含服務費 (TWD)"];
const dayMs = 86_400_000;
const epoch = Date.UTC(1899, 11, 30);
const first = Date.UTC(2026, 10, 4) / dayMs;
const maxDays = 35;
const parseDay = value => typeof value === "number" ? Math.floor(value) + epoch / dayMs : Date.parse(value) / dayMs;
const today = new Intl.DateTimeFormat("sv-SE", {timeZone:"Asia/Taipei", year:"numeric",month:"2-digit",day:"2-digit"});
const iso = day => new Date(day * dayMs).toISOString().slice(0, 10);
const md = day => iso(day).slice(5).split("-").map(Number).join("/");
const fmt = n => n.toLocaleString("zh-TW");
const div = (a,b) => b ? a/b : null;
const decimal = n => n === null ? "—" : n.toFixed(2);
const ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const parser = new DOMParser();
const serializer = new XMLSerializer();
const xml = content => {
  const doc = parser.parseFromString(content, "application/xml");
  if (doc.querySelector("parsererror")) throw Error("無法解析 Excel 檔案。");
  return doc;
};
const tags = (node, name) => [...node.getElementsByTagNameNS(ns,name)];
const child = (c,name) => [...c.children].find(n => n.localName === name);
const readXml = async (zip,path) => xml(await zip.file(path).async("string"));
const sum = (a,b) => a.map((n,i) => n+b[i]);
const zero = () => Array(10).fill(0);
const refPattern = /(?<![A-Za-z0-9_.])(?:(?:'([^']+)'|([^!+*/(),:\s]+))!)?(\$?[A-Z]{1,3}\$?\d+)(?![A-Za-z0-9_])/g;
const col = n => n > 26 ? col(Math.floor((n-1)/26))+col((n-1)%26+1) : String.fromCharCode(64+n);
const colIndex = addr => [...addr.match(/^[A-Z]+/)[0]].reduce((n,c)=>26*n+c.charCodeAt(0)-64,0);
const rowIndex = addr => Number(addr.match(/\d+$/)[0]);

async function openBook(data, options) {
  const zip = await JSZip.loadAsync(data, options);
  const book = await readXml(zip,"xl/workbook.xml");
  const rels = await readXml(zip,"xl/_rels/workbook.xml.rels");
  const paths = new Map([...rels.documentElement.children].map(r=>[r.getAttribute("Id"),r.getAttribute("Target")]));
  const strings = zip.file("xl/sharedStrings.xml")
    ? tags(await readXml(zip,"xl/sharedStrings.xml"),"si").map(si=>tags(si,"t").map(t=>t.textContent).join("")) : [];
  return {zip,strings, paths:new Map(tags(book,"sheet").map(s=>{
    const id = [...s.attributes].find(a=>a.localName==="id").value;
    const p = paths.get(id);
    return [s.getAttribute("name"),p.startsWith("/")?p.slice(1):"xl/"+p];
  }))};
}

function getValue(cell, strings) {
  if (!cell) return null;
  const type = cell.getAttribute("t");
  if (type === "inlineStr") return tags(cell,"t").map(n=>n.textContent).join("");
  const value = child(cell,"v")?.textContent;
  if (value === undefined || value === "") return null;
  if (type === "s") return strings[Number(value)];
  if (type === "e" || type === "str" || type === "d") return value;
  return Number(value);
}

async function readRaw(file, allowed) {
  const {zip,strings,paths} = await openBook(await file.arrayBuffer());
  for (const path of paths.values()) {
    const doc = await readXml(zip,path);
    const rows = tags(doc,"row").map(row=>new Map(tags(row,"c").map(c=>[colIndex(c.getAttribute("r")),getValue(c,strings)])));
    const pos = rows.findIndex(row=>[...row.values()].includes("花費含服務費 (TWD)"));
    if (pos < 0) continue;
    const header = new Map([...rows[pos]].map(([k,v])=>[v,k]));
    const required = ["開始日期","結束日期","行銷活動","廣告",...fields];
    for (const key of required) if (!header.has(key)) throw Error(file.name+" 缺少欄位「"+key+"」。");
    const data = new Map(allowed.map(b=>[b,new Map()]));
    const footer = rows.slice(pos+1).find(row=>row.get(header.get("開始日期"))==="總覽");
    const all = zero();
    const periods=new Set();
    const dates=new Set();
    const campaigns=new Map(allowed.map(brand=>[brand,new Map()]));
    for (const row of rows.slice(pos+1)) {
      const v = name=>row.get(header.get(name));
      if (v("開始日期")==null || v("開始日期")==="總覽") continue;
      const date = parseDay(v("開始日期"));
      const campaign=String(v("行銷活動"));
      const brand=campaign.split("_")[2];
      const period=campaign.match(/^\d{4}_P\d+(?=_|$)/i)?.[0].toUpperCase();
      if(period)periods.add(period);
      dates.add(date);
      const ad = v("廣告");
      if (!Number.isInteger(date) || date!==parseDay(v("結束日期")) || !data.has(brand) || typeof ad!=="string")
        throw Error(file.name+" 含有無法對應的品牌、廣告或日期。請確認為對應品牌的逐日匯出。");
      const brandCampaigns=campaigns.get(brand);
      if(!brandCampaigns.has(campaign))brandCampaigns.set(campaign,new Set());
      brandCampaigns.get(campaign).add(date);
      const numbers = fields.map(v);
      if (!numbers.every(Number.isFinite)) throw Error(file.name+" 含有空白或無法辨識的成效欄位。");
      numbers.forEach((n,i)=>all[i]+=n);
      const days = data.get(brand);
      if (!days.has(date)) days.set(date,new Map());
      const ads = days.get(date);
      ads.set(ad,sum(ads.get(ad)||zero(),numbers));
    }
    const delta = footer ? all[8]-footer.get(header.get(fields[8])) : 0;
    return {data,delta,periods,dates,campaigns};
  }
  throw Error(file.name+" 找不到「花費含服務費 (TWD)」欄位。");
}

function aggregate(days,start,end,ad=null) {
  let total=zero();
  for(let date=start;date<=end;date++)
    for(const [name,values] of days.get(date)||[])
      if(ad===null||ad===name) total=sum(total,values);
  return total;
}

function sheetContext(doc, strings) {
  const rows = new Map(tags(doc,"row").map(r=>[Number(r.getAttribute("r")),r]));
  const cells = new Map(tags(doc,"c").map(c=>[c.getAttribute("r"),c]));
  const add = (addr,value) => {
    let cell = cells.get(addr);
    if (!cell) {
      const row=rows.get(rowIndex(addr));
      if(!row) throw Error("母檔缺少儲存格 "+addr);
      cell=doc.createElementNS(ns,"c");
      cell.setAttribute("r",addr);
      const after=[...row.children].find(c=>c.localName==="c"&&colIndex(c.getAttribute("r"))>colIndex(addr));
      row.insertBefore(cell,after||null);
      cells.set(addr,cell);
    }
    for(const n of [...cell.children]) n.remove();
    cell.removeAttribute("t");
    if(value===null) return;
    if(typeof value==="string") {
      cell.setAttribute("t","inlineStr");
      const inline=doc.createElementNS(ns,"is"), t=doc.createElementNS(ns,"t");
      t.textContent=value; inline.append(t); cell.append(inline);
    } else {
      const n=doc.createElementNS(ns,"v"); n.textContent=value;cell.append(n);
    }
  };
  return {doc,rows,cells,add,get:addr=>getValue(cells.get(addr),strings)};
}

function recalculate(sheets) {
  const memo=new Map();
  const formulas=new Map();
  for(const [name,s] of sheets){
    const anchors=new Map(), entries=new Map();
    for(const [addr,c] of s.cells){
      const f=child(c,"f");
      if(f?.getAttribute("t")==="shared"&&f.textContent)
        anchors.set(f.getAttribute("si"),[addr,f.textContent]);
    }
    for(const [addr,c] of s.cells){
      const f=child(c,"f");
      if(!f)continue;
      if(f.textContent)entries.set(addr,f.textContent);
      else if(f.getAttribute("t")==="shared"){
        const [anchor,expression]=anchors.get(f.getAttribute("si"));
        const dc=colIndex(addr)-colIndex(anchor),dr=rowIndex(addr)-rowIndex(anchor);
        entries.set(addr,expression.replace(refPattern,(whole,quoted,bare,cell)=>{
          const [,absCol,letters,absRow,number]=cell.match(/^(\$?)([A-Z]+)(\$?)(\d+)$/);
          const shifted=absCol+col(colIndex(letters)+(absCol?0:dc))+absRow+(Number(number)+(absRow?0:dr));
          return whole.slice(0,-cell.length)+shifted;
        }));
      }
    }
    formulas.set(name,entries);
  }
  const formulaError = value=>typeof value==="string" && /^#(DIV\/0!|REF!|VALUE!|NAME\?|N\/A)/.test(value);
  const calc=(name,addr)=>{
    addr=addr.replaceAll("$","");
    const key=name+"!"+addr;
    if(memo.has(key))return memo.get(key);
    const s=sheets.get(name);
    if(!s)throw Error("母檔公式引用了缺少的分頁 "+name);
    const f=formulas.get(name).get(addr);
    if(!f)return s.get(addr);
    const get=(_,quoted,bare,cell)=>calc(quoted||bare||name,cell);
    const refs=[...f.matchAll(refPattern)];
    let result;
    if(refs.length===1 && refs[0][0]===f) result=get(...refs[0])??0;
    else {
      try {
        const replaceRange=(_,a,b)=>{
          a=a.replaceAll("$","");b=b.replaceAll("$","");
          let total=0;
          for(let r=rowIndex(a);r<=rowIndex(b);r++)
            for(let c=colIndex(a);c<=colIndex(b);c++){
              const n=calc(name,col(c)+r);
              if(formulaError(n)) throw n;
              if(typeof n==="number") total+=n;
            }
          return String(total);
        };
        const expression=f.replace(/SUM\((\$?[A-Z]+\$?\d+):(\$?[A-Z]+\$?\d+)\)/g,replaceRange)
          .replace(refPattern,(...parts)=>{
            const n=get(...parts);
            if(formulaError(n))throw n;
            if(n!==null&&typeof n!=="number")throw "#VALUE!";
            return String(n??0);
          });
        // The templates use arithmetic references and range sums only.
        if(!/^[\d.eE+*/() -]+$/.test(expression)||expression.includes("**")||expression.includes("//")||expression.includes("/*"))
          throw Error("母檔公式無法計算 "+key);
        result=Function('"use strict";return ('+expression+');')();
        if(!Number.isFinite(result))result="#DIV/0!";
      } catch(error) {
        if(!formulaError(error))throw error;
        result=error;
      }
    }
    memo.set(key,result);
    return result;
  };
  for(const [name,s] of sheets)
    for(const [addr,cell] of s.cells) {
      if(!formulas.get(name).has(addr)) continue;
      const result=calc(name,addr);
      if(typeof result==="string")cell.setAttribute("t",formulaError(result)?"e":"str");
      else cell.removeAttribute("t");
      const value=child(cell,"v")||cell.appendChild(s.doc.createElementNS(ns,"v"));
      value.textContent=result;
    }
  return calc;
}

async function lockPrior(file, data, start, end) {
  const {zip,strings,paths}=await openBook(await file.arrayBuffer());
  let cutoff, anchor;
  const adjustments=new Map();
  for(const brand of brands){
    if(!paths.has(brand))throw Error("上週 Daily 缺少「"+brand+"」分頁。");
    const sheet=sheetContext(await readXml(zip,paths.get(brand)),strings);
    const firstDate=parseDay(sheet.get("A16"));
    if(!Number.isInteger(firstDate)||(anchor!==undefined&&anchor!==firstDate)||end>=firstDate+maxDays)
      throw Error("上週 Daily 的起始日期列或本次日期範圍不符合版型。");
    anchor=firstDate;
    const dates=[];
    for(let r=16;r<=50;r++){
      const row=sheet.rows.get(r);
      if(!row||["1","true"].includes(row.getAttribute("hidden")))continue;
      if(parseDay(sheet.get("A"+r))!==anchor+r-16)throw Error("上週 Daily 的日期列無法核對。");
      dates.push(anchor+r-16);
    }
    const lastDate=dates.at(-1);
    if(dates[0]!==start||dates.some((d,i)=>d!==start+i)||lastDate>=end||
      (cutoff!==undefined&&cutoff!==lastDate))
      throw Error("請確認上週 Daily 的起始日與本次相同、五品牌截止日一致，且本次截止日晚於上週。");
    cutoff=lastDate;
    const days=data.get(brand), differences=new Map();
    const columns=new Map();
    for(let c=15;c<=417;c+=13){
      const ad=sheet.get(col(c)+13);
      if(ad)columns.set(ad,c);
    }
    for(const date of dates){
      const current=days.get(date), published=new Map();
      const r=date-anchor+16;
      for(const ad of new Set([...columns.keys(),...current.keys()])){
        const c=columns.get(ad);
        const values=c===undefined?zero():fields.map((_,idx)=>sheet.get(col(c+idx)+r)??0);
        if(!values.every(Number.isFinite))throw Error("上週 Daily 的成效儲存格無法核對。");
        const latest=current.get(ad)||zero();
        differences.set(ad,sum(differences.get(ad)||zero(),latest.map((n,i)=>n-values[i])));
        published.set(ad,values);
      }
      days.set(date,published);
    }
    const postingDate=Math.max(cutoff+1,end-(new Date(end*dayMs).getUTCDay()+6)%7);
    const posting=days.get(postingDate);
    let net=zero();
    for(const [ad,values] of differences){
      if(values.some(n=>n!==0))posting.set(ad,sum(posting.get(ad)||zero(),values));
      net=sum(net,values);
    }
    adjustments.set(brand,{postingDate,net});
  }
  return {cutoff,anchor,adjustments};
}

function dailySettings(campaigns,start,end,campaignPeriod,controls){
  const result=new Map();
  const unique=values=>{
    const distinct=new Set(values);
    return distinct.size===1?[...distinct][0]:null;
  };
  for(const brand of brands){
    const entries=[...campaigns.get(brand)].filter(([,dates])=>[...dates].some(day=>day>=start&&day<=end));
    const names=entries.map(([name])=>name);
    const dates=unique(names.map(name=>name.match(/(?:^|_)(\d{1,2}\/\d{1,2}\s*[-–~～]\s*\d{1,2}\/\d{1,2})(?=_|$)/)?.[1].replace(/\s/g,"").replace(/[–~～]/g,"-")??null));
    const budget=unique(names.map(name=>{
      const amount=name.match(/(?:^|_)(?:NT\s*)?[$＄]([0-9,]+(?:\.\d+)?)(?=_|$)/i)?.[1];
      return amount===undefined?null:Number(amount.replaceAll(",",""));
    }));
    const [projectInput,dateInput,budgetInput]=controls.get(brand);
    const manualBudget=budgetInput.value.trim();
    const parsedBudget=Number(manualBudget.replaceAll(",",""));
    if(manualBudget&&(!/^(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?$/.test(manualBudget)||!Number.isFinite(parsedBudget)))
      throw Error(brand+" 的預算請填寫非負金額，例如 35,000。");
    const phase=campaignPeriod?.split("_").at(-1);
    const inferredProject=phase
      ? phase+"_CPAS_"+brand
      : names.length===1?names[0]:null;
    result.set(brand,{
      project:projectInput.value.trim()||inferredProject,
      dates:dateInput.value.trim()||dates,
      budget:manualBudget?parsedBudget:budget
    });
  }
  return result;
}

const adCollator=new Intl.Collator("en",{numeric:true,sensitivity:"base"});
const compareAds=(a,b)=>adCollator.compare(a,b)||(a<b?-1:a>b?1:0);
const adDisplayName=name=>name.replace(/^(?:\d{4}_)?P\d+_\d{1,2}\/\d{1,2}(?:\s*[-–~～]\s*\d{1,2}\/\d{1,2})?_\s*/i,"").trim()||name;
const compareFullAds=(a,b)=>compareAds(adDisplayName(a),adDisplayName(b))||compareAds(a,b);

async function moveDailyPictures(zip,sheetPath,sheet,moves){
  if(![...moves.values()].some(offset=>offset!==0))return;
  const drawings=tags(sheet.doc,"drawing");
  if(!drawings.length)return;
  const rels=await readXml(zip,sheetPath.replace(/([^/]+)$/,"_rels/$1.rels"));
  for(const drawing of drawings){
    const id=[...drawing.attributes].find(attr=>attr.localName==="id").value;
    const rel=[...rels.documentElement.children].find(node=>node.getAttribute("Id")===id);
    const target=rel.getAttribute("Target");
    const path=new URL(target,"https://workbook.invalid/"+sheetPath).pathname.slice(1);
    const doc=await readXml(zip,path);
    for(const picture of doc.documentElement.children){
      const from=child(picture,"from");
      if(!from){
        if(picture.localName==="absoluteAnchor")
          throw Error("Daily 有採絕對位置的圖片，無法確認廣告對應。請將圖片設為隨儲存格移動後重試。");
        continue;
      }
      const column=child(from,"col");
      const start=Number(column.textContent);
      const group=14+13*Math.floor((start-14)/13);
      const offset=moves.get(group+1)||0;
      if(!offset)continue;
      column.textContent=start+offset;
      const end=child(child(picture,"to")||{children:[]},"col");
      if(end)end.textContent=Number(end.textContent)+offset;
    }
    zip.file(path,serializer.serializeToString(doc));
  }
}

async function build(template, tracking, data, start, end, prior, campaignPeriod, settings) {
  const {zip,strings,paths}=await openBook(template,{base64:typeof template==="string"});
  const sheets=new Map();
  for(const [name,path] of paths){
    if(!brands.some(b=>name===b||name===b+"_Summary"||name.startsWith(b)&&name.includes("Weekly Performance")))continue;
    sheets.set(name,sheetContext(await readXml(zip,path),strings));
  }
  const period=md(start)+"–"+md(end);
  const cleanLayout=typeof template==="string";
  const anchor=prior?.anchor??start;
  const adPeriod=campaignPeriod?.split("_").at(-1)??"本期";
  if(cleanLayout&&!tracking&&paths.has("7月")){
    const path=paths.get("7月");
    const workbook=await readXml(zip,"xl/workbook.xml");
    const tab=tags(workbook,"sheet").find(n=>n.getAttribute("name")==="7月");
    const id=[...tab.attributes].find(a=>a.localName==="id").value;
    tab.remove();
    for(const n of tags(workbook,"definedName"))if(n.getAttribute("localSheetId")==="5"||n.textContent.includes("7月"))n.remove();
    const relPath="xl/_rels/workbook.xml.rels", rels=await readXml(zip,relPath);
    [...rels.documentElement.children].find(n=>n.getAttribute("Id")===id)?.remove();
    zip.file("xl/workbook.xml",serializer.serializeToString(workbook));
    zip.file(relPath,serializer.serializeToString(rels));
    const types=await readXml(zip,"[Content_Types].xml");
    [...types.documentElement.children].find(n=>n.getAttribute("PartName")==="/"+path)?.remove();
    zip.file("[Content_Types].xml",serializer.serializeToString(types));
    zip.remove(path);
    zip.remove(path.replace(/([^/]+)$/,"_rels/$1.rels"));
  }
  const weekStart=Math.max(start,prior ? prior.cutoff+1 : start,end-(new Date(end*dayMs).getUTCDay()+6)%7);
  for(const b of brands){
    const days=data.get(b);
    const rawNames=new Set([...days.values()].flatMap(ads=>[...ads.keys()]));
    if(!tracking){
      const s=sheets.get(b);
      const previousColumns=new Map();
      for(let c=15;c<=417;c+=13) {
        const name=s.get(col(c)+13);
        if(name&&!cleanLayout)previousColumns.set(name,c);
      }
      if(settings){
        const {project,dates,budget}=settings.get(b);
        s.add("B1",project);
        s.add("B2",dates);
        s.add("B3",budget);
        if(!(budget>0))s.add("K54",null);
      }
      if(cleanLayout)for(const n of tags(s.doc,"drawing"))n.remove();
      const ordered=[...new Set([...previousColumns.keys(),...rawNames])].sort(compareFullAds);
      if(ordered.length>31)throw Error(b+" 的廣告超過 Daily 版型容量。");
      const named=new Map(ordered.map((name,index)=>[name,15+13*index]));
      const occupied=new Set(named.values());
      const moves=new Map([...previousColumns].map(([name,c])=>[c,named.get(name)-c]));
      await moveDailyPictures(zip,paths.get(b),s,moves);
      for(let c=15;c<=417;c+=13)s.add(col(c)+13,ordered[(c-15)/13]??null);
      if(cleanLayout||[...named.values()].some(c=>c>=15)){
        const lastCol=Math.max(14,...[...named.values()].map(c=>c+12));
        const cols=tags(s.doc,"cols")[0];
        for(const item of [...cols.children]){
          const min=Number(item.getAttribute("min")),max=Number(item.getAttribute("max"));
          if(min>lastCol)item.setAttribute("hidden","1");
          else if(max>=15){
            item.removeAttribute("hidden");
            if(max>lastCol){
              const rest=item.cloneNode();
              rest.setAttribute("min",lastCol+1);
              rest.setAttribute("hidden","1");
              item.setAttribute("max",lastCol);
              item.after(rest);
            }
          }
        }
      }
      for(let d=anchor;d<anchor+maxDays;d++){
        const r=d-anchor+16;
        const included=start<=d&&d<=end;
        if(!prior)s.add("A"+r,d-epoch/dayMs);
        if(included)s.rows.get(r).removeAttribute("hidden");
        else s.rows.get(r).setAttribute("hidden","1");
        const locked=new Map();
        if(prior&&included&&d<=prior.cutoff)
          for(const [name,c] of previousColumns)
            locked.set(name,fields.map((_,i)=>s.get(col(c+i)+r)));
        if(cleanLayout||prior)for(let c=15;c<=417;c+=13)if(!occupied.has(c))
          for(let i=0;i<10;i++)if(s.cells.has(col(c+i)+r))s.add(col(c+i)+r,null);
        for(const [name,c] of named){
          const values=locked.get(name)||days.get(d)?.get(name)||zero();
          for(let i=0;i<10;i++)s.add(col(c+i)+r,included?values[i]:null);
        }
      }
    } else {
      const s=[...sheets].find(([name])=>name.startsWith(b)&&name.includes("Weekly Performance"))[1];
      const summary=sheets.get(b+"_Summary");
      const names=new Map([...rawNames].map(a=>[adDisplayName(a),a]));
      const limit=Number(child(s.cells.get("D3"),"f").textContent.match(/:D(\d+)/)[1]);
      const previousDates=new Map();
      if(b==="肌研"){
        const currencyStyle=s.cells.get("M3").getAttribute("s");
        for(let r=4;r<=limit;r++){
          if(s.cells.has("O"+r))s.add("O"+r,null);
          if(!s.cells.has("M"+r))s.add("M"+r,null);
          if(currencyStyle!==null)s.cells.get("M"+r).setAttribute("s",currencyStyle);
        }
      }
      if(cleanLayout){
        for(const n of tags(s.doc,"drawing"))n.remove();
        for(const [addr,cell] of s.cells)
          if(rowIndex(addr)>limit&&!child(cell,"f")&&typeof s.get(addr)==="string")s.add(addr,null);
        for(const r of summary.rows.keys())if(r>=11){
          for(const c of ["A","B","E"])summary.add(c+r,null);
          summary.rows.get(r).setAttribute("hidden","1");
        }
      }
      for(let r=4;r<=limit;r++){
        const title=s.get("B"+r);
        if(!cleanLayout&&typeof title==="string")previousDates.set(title.trim(),s.get("C"+r));
      }
      const ordered=[...new Set([...previousDates.keys(),...names.keys()])].sort(compareAds);
      if(ordered.length>limit-3)throw Error(b+" 的廣告超過 Tracking Report 版型容量。");
      for(let r=4;r<=limit;r++){
        const title=ordered[r-4],ad=names.get(title);
        const totals=ad?aggregate(days,start,end,ad):zero();
        const dates=previousDates.get(title)??ad?.match(/_([0-9]+\/[0-9]+(?:-[0-9]+\/[0-9]+)?)_/)?.[1]??null;
        s.add("B"+r,title??null);
        s.add("C"+r,dates);
        for(const [c,i] of [["D",0],["E",2],["H",7],["I",8],["M",9]])s.add(c+r,title?totals[i]:null);
        if(title)s.rows.get(r).removeAttribute("hidden");
        else s.rows.get(r).setAttribute("hidden","1");
      }
      summary.add("A3",adPeriod);
      for(const sh of [s,summary])sh.add("A1",sh.get("A1").trimEnd().replace(/\s+\d+\/\d+[–-]\d+\/\d+$/,"")+" "+period);
      const total=aggregate(days,start,end), week=aggregate(days,weekStart,end);
      let top=null;
      for(const name of [...rawNames].sort()){
        const values=aggregate(days,weekStart,end,name);
        if(values[7]>0&&(!top||values[7]>top[1][7]||values[7]===top[1][7]&&values[8]>top[1][8])) top=[name,values];
      }
      let note="數據截至"+md(end)+"，"+period+"累計 "+fmt(total[2])+" 次連結點擊，LCPC=$"+decimal(div(total[9],total[2]))+
        "，購買 "+fmt(total[7])+" 筆，購買轉換值 $"+fmt(total[8])+"，ROAS="+decimal(div(total[8],total[9]))+"。\n"+
        md(weekStart)+"–"+md(end)+"共 "+fmt(week[2])+" 次連結點擊、"+fmt(week[7])+" 筆購買，購買轉換值 $"+
        fmt(week[8])+"，廣告費用 $"+fmt(week[9])+"，ROAS="+decimal(div(week[8],week[9]))+"。";
      if(top){
        const ties=[...rawNames].filter(a=>aggregate(days,weekStart,end,a)[7]===top[1][7]).length;
        note+="\n廣告表現：「"+top[0].split("_").slice(2).join("_")+"」帶入 "+fmt(top[1][7])+
          " 筆購買，為該期間最多"+(ties>1?"（並列）":"")+"，ROAS="+decimal(div(top[1][8],top[1][9]))+"。";
      }
      if(prior){
        const {postingDate,net}=prior.adjustments.get(b);
        const signed=n=>(n>0?"+":"")+fmt(n);
        note+="\n回撈差額列入 "+md(postingDate)+"：連結點擊 "+signed(net[2])+"、購買 "+signed(net[7])+
          "、購買轉換值 NT$"+signed(net[8])+"、廣告費用 NT$"+signed(net[9])+"。";
      }
      let target=cleanLayout?11:13;
      if(prior){
        target=[...summary.rows.keys()].find(r=>r>=11&&summary.get("A"+r)==null&&summary.get("E"+r)==null);
        if(target===undefined)throw Error(b+" 的 Summary 已無空白 Finding 列。");
      }
      for(const r of prior||cleanLayout?[]:[11,12]){
        const dates=summary.get("A"+r)?.match(/\d+\/\d+/g);
        if(!dates||dates.length!==2)continue;
        const history=dates.map(d=>parseDay("2026-"+d.split("/").map(n=>n.padStart(2,"0")).join("-")));
        if(history[0]<start || history[1]>=end || history[0]>=weekStart)summary.rows.get(r).setAttribute("hidden","1");
        if(history[0]===weekStart&&history[1]===end&&start===first)target=r;
      }
      summary.rows.get(target).removeAttribute("hidden");
      summary.add("A"+target,md(weekStart)+"-"+md(end));
      summary.add("E"+target,note);
      if(!prior&&target!==13)summary.add("B"+target,null);
    }
  }
  const calc=recalculate(sheets);
  for(const b of brands){
    const total=aggregate(data.get(b),start,end);
    const name=tracking?b+"_Summary":b;
    const checks=tracking?[["B4",0],["C4",2],["F4",7],["G4",8],["K4",9]]:[["B51",0],["D51",2],["I51",7],["J51",8],["K51",9]];
    if(checks.some(([addr,i])=>calc(name,addr)!==total[i]))throw Error(b+" 的報表與 Raw data 加總不一致。");
  }
  for(const [name,s] of sheets)zip.file(paths.get(name),serializer.serializeToString(s.doc));
  const workbookRels="xl/_rels/workbook.xml.rels";
  const rels=await readXml(zip,workbookRels);
  for(const rel of [...rels.documentElement.children])
    if(rel.getAttribute("Type").endsWith("/calcChain"))rel.remove();
  zip.file(workbookRels,serializer.serializeToString(rels));
  zip.remove("xl/calcChain.xml");
  const types=await readXml(zip,"[Content_Types].xml");
  for(const entry of [...types.documentElement.children]){
    const part=entry.getAttribute("PartName");
    if(part==="/xl/calcChain.xml"||cleanLayout&&part?.startsWith("/xl/drawings/"))entry.remove();
  }
  zip.file("[Content_Types].xml",serializer.serializeToString(types));
  if(cleanLayout){
    for(const name of sheets.keys()){
      const path=paths.get(name).replace(/([^/]+)$/,"_rels/$1.rels");
      if(!zip.file(path))continue;
      const sheetRels=await readXml(zip,path);
      for(const rel of [...sheetRels.documentElement.children])
        if(rel.getAttribute("Type").endsWith("/drawing"))rel.remove();
      zip.file(path,serializer.serializeToString(sheetRels));
    }
    zip.remove("xl/drawings");
    zip.remove("xl/media");
  }
  return zip.generateAsync({type:"blob",compression:"DEFLATE",compressionOptions:{level:1},mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
}

const $=id=>document.getElementById(id);
const startField=$("start"),endField=$("end"),status=$("status"),button=$("run");
const dailyInputs=new Map(brands.map(brand=>{
  const fieldset=document.createElement("fieldset");
  fieldset.className="brand-fields";
  const legend=document.createElement("legend");
  legend.textContent=brand;
  const grid=document.createElement("div");
  grid.className="grid";
  const inputs=[["廣告專案","例如 P13_CPAS_肌研"],["活動走期","例如 12/3-12/31"],["預算（TWD）","例如 35,000"]].map(([name,placeholder],index)=>{
    const label=document.createElement("label"),input=document.createElement("input");
    input.type="text";
    input.placeholder=placeholder;
    if(index===2)input.inputMode="decimal";
    label.append(name,input);
    grid.append(label);
    return input;
  });
  fieldset.append(legend,grid);
  $("daily-fields").append(fieldset);
  return [brand,inputs];
}));
const isUpdate=()=>document.querySelector('[name="mode"]:checked').value==="update";
for(const mode of document.querySelectorAll('[name="mode"]'))mode.addEventListener("change",()=>{
  const update=isUpdate();
  $("previous").hidden=$("update-note").hidden=!update;
  $("daily-setup").hidden=update;
  $("prior-daily").disabled=$("prior-tracking").disabled=!update;
  $("prior-daily").required=$("prior-tracking").required=update;
});
const fileLinks=[];
function setStatus(message,error=false){
  status.textContent=message;
  status.classList.toggle("error",error);
}
function loadTemplates(){
  if(window.reportTemplates)return Promise.resolve(window.reportTemplates);
  return new Promise((resolve,reject)=>{
    const s=document.createElement("script");
    s.src="templates.js";
    s.onload=()=>window.reportTemplates?resolve(window.reportTemplates):reject(Error("無法讀取內建母檔。"));
    s.onerror=()=>{s.remove();reject(Error("無法讀取內建母檔。請保留完整資料夾。"));};
    document.head.append(s);
  });
}
$("generator").addEventListener("submit",async event=>{
  event.preventDefault();
  const rohto=$("rohto").files[0],other=$("other").files[0];
  const update=isUpdate(), oldDaily=$("prior-daily").files[0], oldTracking=$("prior-tracking").files[0];
  button.disabled=true;
  $("results").hidden=true;
  fileLinks.splice(0).forEach(URL.revokeObjectURL);
  $("downloads").replaceChildren();
  setStatus("正在核對 Raw data 的品牌、日期與欄位…");
  try{
    const [a,b]=await Promise.all([readRaw(rohto,["樂敦"]),readRaw(other,brands.filter(n=>n!=="樂敦"))]);
    const periods=new Set([...a.periods,...b.periods]);
    if(periods.size>1)throw Error("Raw Data 包含多個期別，請將同一期別的資料分開匯出。");
    const detectedPeriod=[...periods][0];
    const manualPeriod=$("campaign-period").value.trim().toUpperCase();
    if(manualPeriod&&!/^(?:\d{4}_)?P\d+$/.test(manualPeriod))
      throw Error("請輸入 P13 或 2026_P13 形式的報表期別。");
    const dates=[...a.dates,...b.dates];
    if(!dates.length)throw Error("Raw Data 沒有可用的日期。");
    const start=startField.value?parseDay(startField.value):Math.min(...dates);
    const end=endField.value?parseDay(endField.value):Math.max(...dates);
    if(!Number.isInteger(start)||!Number.isInteger(end)||start>end||end-start>=maxDays)
      throw Error("請確認報表起訖日，單份報表最多可放 35 天。");
    const data=new Map([...a.data,...b.data]);
    for(const [brand,days] of data){
      for(const day of days.keys())if(day<start||day>end)days.delete(day);
      for(let d=start;d<=end;d++)if(!days.has(d))throw Error(brand+" 缺少 "+md(d)+" 的逐日資料。");
    }
    const campaignPeriod=manualPeriod
      ? (manualPeriod.includes("_") ? manualPeriod : (detectedPeriod?.split("_")[0]??iso(start).slice(0,4))+"_"+manualPeriod)
      : detectedPeriod;
    const prefix=$("prefix").value.trim()||campaignPeriod||"CPAS";
    if(/[\\/:*?"<>|]/.test(prefix))throw Error("檔名前綴含有無法使用的符號。");
    const sourceTotals=new Map(brands.map(name=>[name,aggregate(data.get(name),start,end)]));
    const prior=update?await lockPrior(oldDaily,data,start,end):null;
    for(const name of brands)
      if(aggregate(data.get(name),start,end).some((n,i)=>Math.abs(n-sourceTotals.get(name)[i])>1e-8))
        throw Error(name+" 的累計與最新 Raw Data 不一致。");
    const settings=update?null:dailySettings(new Map([...a.campaigns,...b.campaigns]),start,end,campaignPeriod,dailyInputs);
    const templates=await loadTemplates();
    setStatus("正在更新 Daily 與 Tracking Report…");
    const daily=await build(update?await oldDaily.arrayBuffer():templates[0],false,data,start,end,prior,campaignPeriod,settings);
    const tracking=await build(update?await oldTracking.arrayBuffer():templates[1],true,data,start,end,prior,campaignPeriod);
    const label=today.format(new Date()).slice(5).replace("-","");
    for(const [text,base,blob] of [["下載 Daily","WAS CPAS_FB",daily],["下載 Tracking Report","WAS_FB CPAS Tracking Report",tracking]]){
      const a=document.createElement("a");
      a.className="download";a.textContent=text;a.href=URL.createObjectURL(blob);
      fileLinks.push(a.href);a.download=prefix+"_"+base+"_"+label+"更新.xlsx";$("downloads").append(a);
    }
    $("totals").replaceChildren(...brands.map(name=>{
      const t=aggregate(data.get(name),start,end),row=document.createElement("tr");
      for(const value of [name,fmt(t[2]),fmt(t[7]),"NT$"+fmt(t[8]),"NT$"+fmt(t[9]),decimal(div(t[8],t[9]))]){
        const cell=document.createElement("td");cell.textContent=value;row.append(cell);
      }
      return row;
    }));
    const delta=(label,n)=>label+" "+(n>0?"多":"少")+" NT$"+fmt(Math.abs(n));
    const differences=[a.delta&&delta("樂敦",a.delta),b.delta&&delta("其餘四品牌合計",b.delta)].filter(Boolean);
    $("period").textContent=md(start)+"–"+md(end)+"。"+(differences.length?"購買轉換值依逐列明細加總，與 Raw data 匯出總覽相比，"+differences.join("、")+"。":"");
    $("results").hidden=false;
    setStatus(prior?"兩份報表已產出。已鎖定至 "+md(prior.cutoff)+"，並將回撈差額列入本週。":"兩份報表已產出，五個品牌的合計已對帳。");
  } catch(error) {
    setStatus(error.message||String(error),true);
  } finally {button.disabled=false;}
});
