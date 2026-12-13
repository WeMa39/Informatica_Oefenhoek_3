/* =====================================================================
   NAKIJKEN IN DE BROWSER (.xlsx en .pptx). Er wordt niets verstuurd of bewaard.
   Elke controle geeft {ok, t (wat), tip, w (gewicht)}.
   ===================================================================== */
"use strict";
const NK = (() => {
const norm = n => String(n||"").toLowerCase().replace(/\s+/g," ").trim();
async function unzip(buf){
  const u8=new Uint8Array(buf), dv=new DataView(buf); let e=-1;
  for(let i=u8.length-22;i>=Math.max(0,u8.length-66000);i--) if(dv.getUint32(i,true)===0x06054b50){ e=i; break; }
  if(e<0) throw new Error("geen zip");
  const n=dv.getUint16(e+10,true); let off=dv.getUint32(e+16,true); const out={}, td=new TextDecoder();
  for(let k=0;k<n;k++){
    if(dv.getUint32(off,true)!==0x02014b50) break;
    const meth=dv.getUint16(off+10,true), csize=dv.getUint32(off+20,true), nl=dv.getUint16(off+28,true), xl=dv.getUint16(off+30,true), cl=dv.getUint16(off+32,true), lho=dv.getUint32(off+42,true);
    const name=td.decode(u8.subarray(off+46,off+46+nl)); off+=46+nl+xl+cl;
    if(!/\.(xml|rels)$/i.test(name)){ out[name]=null; continue; }
    const start=lho+30+dv.getUint16(lho+26,true)+dv.getUint16(lho+28,true), data=u8.subarray(start,start+csize);
    if(meth===0) out[name]=td.decode(data);
    else if(meth===8){ const s=new Blob([data]).stream().pipeThrough(new DecompressionStream("deflate-raw")); out[name]=await new Response(s).text(); }
  }
  return out;
}
const XP = new DOMParser();
const xml = s => XP.parseFromString(s||"<x/>", "application/xml");
const kids = (el, tag) => el? [...el.children].filter(c=>c.localName===tag) : [];
const kid = (el, tag) => kids(el, tag)[0] || null;
const all = (el, tag) => el? [...el.getElementsByTagNameNS("*", tag)] : [];
const at = (el, a) => el? el.getAttribute(a) : null;
const atL = (el, local) => { if(!el) return null; const x=[...el.attributes].find(a=>a.localName===local); return x? x.value : null; };
const rid = el => el? (el.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships","id") || el.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships","embed") || at(el,"r:id")) : null;
function relPath(base, target){ if(target.startsWith("/")) return target.slice(1); const p=base.split("/"); p.pop(); for(const s of target.split("/")){ if(s==="..") p.pop(); else if(s!==".") p.push(s); } return p.join("/"); }
function rels(F, path){ const p=path.split("/"), f=p.pop(), r=xml(F[[...p,"_rels",f+".rels"].join("/")]), o={};
  all(r,"Relationship").forEach(x=>o[at(x,"Id")]= at(x,"TargetMode")==="External"? {ext:at(x,"Target")} : relPath(path, at(x,"Target"))); return o; }
const item = (ok, t, fout, tip, w=2) => ({ok, t: ok? t : t + (fout? " – " + fout : ""), tip: ok? "" : (tip||""), w});

/* ---------- documenteigenschappen (voor de AI- en kopiecontrole) ---------- */
function props(F){
  const core=xml(F["docProps/core.xml"]), app=xml(F["docProps/app.xml"]), cus=xml(F["docProps/custom.xml"]);
  const t = (d, n) => { const e=all(d,n)[0]; return e? e.textContent.trim() : ""; };
  const mark = all(cus,"property").filter(p=>at(p,"name")==="oefenhoek").map(p=>p.textContent.trim())[0] || "";
  return { lastBy:t(core,"lastModifiedBy"), creator:t(core,"creator"), modified:t(core,"modified"), app:t(app,"Application"), totalTime: t(app,"TotalTime")===""? null : +t(app,"TotalTime"), mark };
}

/* =====================================================================  EXCEL  */
const colNum = s => [...s].reduce((a,c)=>a*26+c.charCodeAt(0)-64,0);
const colName = n => { let s=""; while(n>0){ const m=(n-1)%26; s=String.fromCharCode(65+m)+s; n=Math.floor((n-1)/26); } return s; };
const splitRef = r => { const m=String(r).replace(/\$/g,"").match(/^([A-Z]+)(\d+)$/); return m? [colNum(m[1]), +m[2]] : null; };
const range = ref => { const [a,b]=ref.split(":"), A=splitRef(a), B=splitRef(b||a), o=[]; for(let r=A[1];r<=B[1];r++) for(let c=A[0];c<=B[0];c++) o.push(colName(c)+r); return o; };
const BUILTIN = {0:"General",1:"0",2:"0.00",3:"#,##0",4:"#,##0.00",5:"€ #,##0",6:"€ #,##0",7:"€ #,##0.00",8:"€ #,##0.00",9:"0%",10:"0.00%",11:"0.00E+00",14:"d/mm/yyyy",37:"#,##0 ;(#,##0)",38:"#,##0 ;[Red](#,##0)",39:"#,##0.00;(#,##0.00)",40:"#,##0.00;[Red](#,##0.00)",42:"_-€ * #,##0_-",44:"_-€ * #,##0.00_-",49:"@"};
function xmodel(F){
  const wbPath="xl/workbook.xml", wbx=xml(F[wbPath]), wr=rels(F, wbPath);
  const ss = all(xml(F["xl/sharedStrings.xml"]),"si").map(si=>all(si,"t").map(t=>t.textContent).join(""));
  const sx = xml(F["xl/styles.xml"]);
  const numFmts = {...BUILTIN}; all(sx,"numFmt").forEach(n=>numFmts[at(n,"numFmtId")]=at(n,"formatCode"));
  const colKey = c => { if(!c) return ""; if(at(c,"rgb")) return "rgb:"+at(c,"rgb").slice(-6).toUpperCase(); if(at(c,"theme")!==null) return "th:"+at(c,"theme")+":"+(+(at(c,"tint")||0)).toFixed(2); if(at(c,"indexed")!==null) return "ix:"+at(c,"indexed"); return ""; };
  const on = e => !!e && at(e,"val")!=="0" && at(e,"val")!=="false";
  const fonts = kids(kid(sx.documentElement,"fonts"),"font").map(f=>({b:on(kid(f,"b")), i:on(kid(f,"i")), sz:+(at(kid(f,"sz"),"val")||11), color:colKey(kid(f,"color")), name:at(kid(f,"name"),"val")||""}));
  const fills = kids(kid(sx.documentElement,"fills"),"fill").map(f=>{ const p=kid(f,"patternFill"), g=kid(f,"gradientFill"); if(g) return "grad"; if(!p) return ""; const t=at(p,"patternType"); if(!t||t==="none") return ""; const k=colKey(kid(p,"fgColor")); return (k==="rgb:FFFFFF"||k==="th:0:0.00")? "" : (k||"solid"); });
  const borders = kids(kid(sx.documentElement,"borders"),"border").map(b=>{ const o={}; for(const s of ["left","right","top","bottom"]){ const e=kid(b,s); o[s]= e && at(e,"style") && at(e,"style")!=="none"? at(e,"style") : ""; } return o; });
  const xfs = kids(kid(sx.documentElement,"cellXfs"),"xf").map(x=>{ const a=kid(x,"alignment");
    return { fmt: numFmts[at(x,"numFmtId")||0] || "General", font: fonts[+(at(x,"fontId")||0)]||fonts[0]||{b:false,sz:11,color:"",name:""}, fill: fills[+(at(x,"fillId")||0)]||"", border: borders[+(at(x,"borderId")||0)]||{}, h: at(a,"horizontal")||"", v: at(a,"vertical")||"", wrap: !!a && (at(a,"wrapText")==="1"||at(a,"wrapText")==="true") }; });
  const sheets = all(wbx,"sheet").map(s=>{ const path=wr[rid(s)]||""; return { name:at(s,"name"), path, kind: /chartsheets\//.test(path)? "cs" : "ws" }; });
  const M = { F, ss, xfs, sheets };
  M.sheet = n => sheets.find(s=>s.name===n) || sheets.find(s=>norm(s.name)===norm(n)) || null;
  return M;
}
function shiftF(f, from, to){ const a=splitRef(from), b=splitRef(to), dc=b[0]-a[0], dr=b[1]-a[1];
  return f.replace(/("[^"]*")|(?<![A-Za-z_\d.!])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(A-Za-z_])/g, (m, str, c$, col, r$, row)=> str? str : (c$? "$"+col : colName(colNum(col)+dc)) + (r$? "$"+row : (+row+dr))); }
function sheetData(M, sh){
  if(sh._d) return sh._d;
  const d = xml(M.F[sh.path]), cells = {}, shared = {};
  for(const c of all(d,"c")){
    const r=at(c,"r"), t=at(c,"t"), fe=kid(c,"f"), ve=kid(c,"v"); let v=null, f=null;
    if(ve && ve.textContent!=="") v = t==="s"? M.ss[+ve.textContent] : (t==="str"||t==="e")? ve.textContent : t==="b"? ve.textContent==="1" : +ve.textContent;
    if(t==="inlineStr") v = all(c,"t").map(x=>x.textContent).join("");
    if(fe){ const si=at(fe,"si"); f=fe.textContent;
      if(at(fe,"t")==="shared"){ if(f) shared[si]={f, r}; else if(shared[si]) f=shiftF(shared[si].f, shared[si].r, r); } }
    cells[r] = { v, f: f? f.replace(/_xlfn\./g,"") : null, s:+(at(c,"s")||0) };
  }
  const cols = all(d,"col").map(c=>({min:+at(c,"min"), max:+at(c,"max"), w:+at(c,"width"), hidden:at(c,"hidden")==="1"}));
  const fp = all(d,"sheetFormatPr")[0], defW = +(at(fp,"defaultColWidth")||0) || (+(at(fp,"baseColWidth")||8) + 0.43);
  const merges = all(d,"mergeCell").map(m=>at(m,"ref"));
  const hf = all(d,"headerFooter")[0];
  const footer = hf? (kid(hf,"oddFooter")||{textContent:""}).textContent : "", header = hf? (kid(hf,"oddHeader")||{textContent:""}).textContent : "";
  const ps = all(d,"pageSetup")[0], tab = all(d,"tabColor")[0];
  const dr = all(d,"drawing")[0]; let drawing=null; if(dr){ const rr=rels(M.F, sh.path); drawing = rr[rid(dr)]; }
  return sh._d = { cells, cols, defW, merges, footer, header, orient: at(ps,"orientation")||"", tab: !!tab, drawing, name: sh.name, M };
}
function W(M, name){ const sh=M.sheet(name); if(!sh || sh.kind!=="ws") return null; return sheetData(M, sh); }
const cell = (D, r) => D.cells[r] || {v:null, f:null, s:0};
const txt = (D, r) => { const v=cell(D,r).v; return v===null||v===undefined? "" : String(v).trim(); };
const sty = (D, r) => D.M.xfs[cell(D,r).s] || D.M.xfs[0];
const colW = (D, letter) => { const n=colNum(letter), c=D.cols.find(c=>c.min<=n && n<=c.max); return c? c.w : D.defW; };
const same = (a, b) => norm(a).replace(/[.\s]/g,"") === norm(b).replace(/[.\s]/g,"");
const NL = {VLOOKUP:"VERT.ZOEKEN",SUM:"SOM",AVERAGE:"GEMIDDELDE",COUNT:"AANTAL",COUNTA:"AANTALARG",SUMIF:"SOM.ALS",FALSE:"ONWAAR",TRUE:"WAAR",ROUND:"AFRONDEN",IF:"ALS",MAX:"MAX",MIN:"MIN"};
const nlF = f => "="+String(f).replace(/("[^"]*")|\b([A-Z]+)\b(?=\()|\b(FALSE|TRUE)\b|(\d)\.(\d)|,/g,(m,s,fn,b,d1,d2)=> s? s : fn? (NL[fn]||fn) : b? NL[b] : d1? d1+","+d2 : ";");
const shown = c => c.f? `'${nlF(c.f)}'` : (c.v===null||c.v===undefined||c.v==="")? "leeg" : `${typeof c.v==="number"? String(+c.v.toFixed(4)).replace(".",",") : "'"+c.v+"'"} (getypt, geen formule)`;
const near = (a, b) => typeof a==="number" && Math.abs(a-b) < 0.006;
function args(f, fn){ const m=String(f||"").replace(/^=/,"").replace(/\s/g,"").match(new RegExp("^"+fn+"\\((.*)\\)$","i")); if(!m) return null;
  const out=[]; let d=0, cur="", q=false; for(const ch of m[1]){ if(ch==='"') q=!q; if(!q&&ch==="(") d++; if(!q&&ch===")") d--; if(!q&&d===0&&ch===","){ out.push(cur); cur=""; } else cur+=ch; } out.push(cur); return out; }
function fmtInfo(code){ const sec=String(code||"General").split(";")[0], clean=sec.replace(/"[^"]*"|\\.|\[[^\]]*\]/g, m=>/€/.test(m)? "€" : "");
  const dm = clean.match(/\.([0#?]+)/); return { eur: /€|EUR/.test(sec), pct: /%/.test(clean), dec: dm? dm[1].length : 0, thou: /[#0],[#0]/.test(clean), general: /^general$/i.test(sec.trim()), red: /\[(red|rood)\]/i.test(code||""), code:String(code||"") }; }
const isColor = k => !!k && !["th:1:0.00","rgb:000000","ix:8","ix:64"].includes(k);
const missing = n => [item(false, `Het werkblad '${n}' werd niet gevonden`, "", "Wijzig de namen van de werkbladen niet, tenzij de opdracht het vraagt.")];
function hasEdge(D, ref, side){ const [c,r]=splitRef(ref), b=sty(D,ref).border||{}; if(b[side]) return b[side];
  const nb = side==="left"? [c-1,r,"right"] : side==="right"? [c+1,r,"left"] : side==="top"? [c,r-1,"bottom"] : [c,r+1,"top"];
  if(nb[0]<1||nb[1]<1) return ""; return (sty(D, colName(nb[0])+nb[1]).border||{})[nb[2]] || ""; }
function edges(ref){ const cs=range(ref), [c1,r1]=splitRef(cs[0]), [c2,r2]=splitRef(cs[cs.length-1]); return {cs,c1,r1,c2,r2}; }
const thick = s => /medium|thick|double/.test(s||"");
function inMerge(D, ref){ const [c,r]=splitRef(ref); return D.merges.some(m=>{ const [a,b]=m.split(":"), A=splitRef(a), B=splitRef(b); return c>=A[0]&&c<=B[0]&&r>=A[1]&&r<=B[1]; }); }
function dispLen(D, ref){ const c=cell(D,ref), s=sty(D,ref); if(c.v===null||c.v===undefined||c.v==="") return 0;
  if(typeof c.v!=="number") return String(c.v).length;
  { const cc=String(s.fmt||"").split(";")[0].replace(/"[^"]*"|\[[^\]]*\]/g,""); if(/mmmm|dddd/i.test(cc) || /\[\$-F800\]/i.test(s.fmt||"")) return 26; if(/mmm/i.test(cc)) return 12; if(/[dy]/i.test(cc) && !/h/i.test(cc)) return 10; if(/h/i.test(cc)) return 5; }
  const fi=fmtInfo(s.fmt), n=Math.abs(c.v), ip=Math.floor(fi.pct? n*100 : n).toString(), dec=fi.general? Math.min(String(c.v).split(".")[1]?.length||0, 9) : fi.dec;
  let L = ip.length + (dec? dec+1 : 0) + (c.v<0?1:0); if(fi.thou||fi.eur) L += Math.floor((ip.length-1)/3); if(fi.eur) L += 2; if(fi.pct) L += 1;
  const lit=(fi.code.split(";")[0].match(/"([^"]*)"/g)||[]).map(x=>x.slice(1,-1)).join("").replace(/€/,""); return L + lit.length; }
function fitCheck(D, col, r1, r2){ const w=colW(D,col); let worst=null, need=0;
  for(let r=r1;r<=r2;r++){ const ref=col+r; if(inMerge(D,ref) || sty(D,ref).wrap) continue; const c=cell(D,ref); if(c.v===null||c.v===undefined||c.v==="") continue;
    const num=typeof c.v==="number", len=dispLen(D,ref), req = num? len*0.95+0.3 : len*(sty(D,ref).font.b? 0.98 : 0.86);
    if(req>w && req-w > (need)){ need=req-w; worst={ref, text: num? null : String(c.v), num}; } }
  return worst; }

/* basis die in elke Excel-oefening terugkomt */
function basisX(M, B, alt){
  const res=[]; const D = W(M,B.sheet) || (alt? W(M,alt) : null); if(!D) return missing(alt||B.sheet).map(x=>({...x,w:1}));
  const [r1,r2]=B.rows.split(":").map(Number);
  if(B.koppen){ const nb=range(B.koppen).filter(r=>!sty(D,r).font.b), nf=range(B.koppen).filter(r=>!sty(D,r).fill);
    res.push(item(!nb.length && !nf.length, `Basis · tabelkoppen ${B.koppen} vet met een opvulkleur`, nb.length? `niet vet: ${nb.join(", ")}` : `geen opvulkleur: ${nf.join(", ")}`, "Selecteer de kopjes › Start › Vet en kies een opvulkleur (verfemmertje).", 1)); }
  for(const col of B.fit){ const w=fitCheck(D,col,r1,r2);
    res.push(item(!w, `Basis · kolom ${col} is breed genoeg`, w? (w.num? `${w.ref} toont #### of wordt afgekapt` : `'${w.text.slice(0,40)}' in ${w.ref} valt weg`) : "", `Dubbelklik op de rand rechts van kolomkop ${col}.`, 1)); }
  const fmtRanges = (key, test, lab, tip) => { for(const ref of B[key]||[]){ const [sh,rr]= ref.includes("!")? ref.split("!") : [null,ref]; const E= sh? W(M,sh) : D; if(!E) continue;
    const bad=range(rr).filter(r=>{ const c=cell(E,r); return c.v!==null && c.v!=="" && !test(fmtInfo(sty(E,r).fmt)); });
    res.push(item(!bad.length, `Basis · ${rr}: ${lab}`, `nog niet bij ${bad.slice(0,4).join(", ")}${bad.length>4?"…":""}`, tip, 1)); } };
  fmtRanges("eur", f=>f.eur && f.dec===2, "valuta (€) met 2 cijfers na de komma", "Selecteer de bedragen › Start › Getal › Valuta.");
  fmtRanges("pct", f=>f.pct && f.dec===0, "procent zonder cijfers na de komma", "Klik op % en daarna eventueel op Minder decimalen.");
  fmtRanges("dec2", f=>!f.pct && f.dec===2, "2 cijfers na de komma", "Gebruik Meer/Minder decimalen.");
  fmtRanges("dec1", f=>!f.pct && f.dec===1, "1 cijfer na de komma", "Gebruik Meer/Minder decimalen.");
  return res;
}
/* grafieken */
function chartsOf(M, sh){ let dpath;
  if(sh.kind==="cs"){ const d=xml(M.F[sh.path]), dr=all(d,"drawing")[0]; if(!dr) return []; dpath=rels(M.F, sh.path)[rid(dr)]; }
  else dpath = sheetData(M, sh).drawing;
  if(!dpath || !M.F[dpath]) return [];
  const dr = rels(M.F, dpath);
  return all(xml(M.F[dpath]),"chart").map(c=>dr[rid(c)]).filter(p=>p&&M.F[p]).map(p=>({path:p, doc:xml(M.F[p]), M, sheet:sh}));
}
const allCharts = M => M.sheets.flatMap(sh=>chartsOf(M,sh));
const tText = t => t? (all(t,"t").map(x=>x.textContent).join("") || all(t,"v").map(x=>x.textContent).join("")).replace(/\s+/g," ").trim() : "";
const fillOf = sp => sp && (kid(sp,"solidFill")||kid(sp,"gradFill")||kid(sp,"pattFill")||kid(sp,"blipFill"));
function chartInfo(C){
  const d=C.doc, chart=all(d,"chart")[0], pa=kid(chart,"plotArea");
  const plot = pa? [...pa.children].find(e=>/Chart$/.test(e.localName)) : null;
  const ax = n => kid(pa, n);
  const ser = plot? kids(plot,"ser") : [];
  const ref = (s, n) => { const e=kid(s,n); return e? all(e,"f").map(x=>x.textContent)[0]||"" : ""; };
  const lbl = s => { const L=kid(s,"dLbls"); const on=(e,n)=>at(kid(e,n),"val")==="1";
    return { all: !!L && !kid(L,"delete") && (on(L,"showVal")||on(L,"showPercent")), pct: !!L && on(L,"showPercent"),
      idx: L? kids(L,"dLbl").filter(x=>!kid(x,"delete") && (on(x,"showVal")||on(x,"showPercent"))).map(x=>+at(kid(x,"idx"),"val")) : [] }; };
  const title = kid(chart,"title");
  const tRpr = title? [...all(title,"rPr"), ...all(title,"defRPr")] : [];
  const sty = []; all(d,"style").forEach(e=>{ const v=+at(e,"val"); if(!isNaN(v)) sty.push(v); });
  return { type: plot? plot.localName : "", barDir: at(kid(plot,"barDir"),"val")||"",
    title: tText(title), autoDel: at(kid(chart,"autoTitleDeleted"),"val")==="1",
    titleFmt: tRpr.some(r=>at(r,"b")==="1") && tRpr.some(r=>+at(r,"sz")>=1500),
    catTitle: tText(kid(ax("catAx")||ax("dateAx"),"title")), valTitle: tText(kid(ax("valAx"),"title")),
    major: +(at(kid(ax("valAx"),"majorUnit"),"val")||0),
    plotPic: !!kid(kid(pa,"spPr"),"blipFill"), plotFill: !!(kid(kid(pa,"spPr"),"solidFill")||kid(kid(pa,"spPr"),"gradFill")||kid(kid(pa,"spPr"),"pattFill")),
    spacePic: !!kid(kid(d.documentElement,"spPr"),"blipFill"),
    legend: kid(chart,"legend")? (at(kid(kid(chart,"legend"),"legendPos"),"val")||"r") : "",
    styleIds: sty,
    ser: ser.map(s=>({ cat:ref(s,"cat"), val:ref(s,"val"), fill: (()=>{ const f=fillOf(kid(s,"spPr")); if(!f) return ""; const c=kid(f,"srgbClr")||kid(f,"schemeClr"); return f.localName+":"+(at(c,"val")||""); })(),
      dPt: kids(s,"dPt").filter(p=>fillOf(kid(p,"spPr"))).map(p=>+at(kid(p,"idx"),"val")),
      expl: [...kids(s,"dPt").filter(p=>+at(kid(p,"explosion"),"val")>0).map(p=>+at(kid(p,"idx"),"val")), ...(+at(kid(s,"explosion"),"val")>0? ["alle"]:[])],
      lbl: lbl(s) })) };
}
const refNorm = s => String(s||"").replace(/['$]/g,"").toLowerCase();
function styleChanged(M, i){
  const parts = Object.keys(M.F).filter(p=>/xl\/charts\/style\d*\.xml$/.test(p)).map(p=>+(at(xml(M.F[p]).documentElement,"id")||0));
  const s=i.ser[0]||{}; const colored = s.fill && !/accent1$|4472C4$/i.test(s.fill);
  return colored || parts.some(v=>v && ![201,227,251,286,297,340].includes(v)) || i.styleIds.some(v=>v>2 && v!==102);
}
function footerParts(f){ const sec={L:"",C:"",R:""}; let cur="C"; f=f||"";
  for(let k=0;k<f.length;k++){ if(f[k]==="&" && "LCR".includes(f[k+1])){ cur=f[k+1]; k++; continue; } sec[cur]+=f[k]; } return sec; }
const plainHF = s => s.replace(/&"[^"]*"/g,"").replace(/&\d+/g,"").replace(/&[A-Z]/g,"").trim();
function fontOk9(sec){ return Object.values(sec).filter(x=>x.trim()).every(x=>{ const m=x.match(/&(\d+)/); return m && +m[1]===9; }); }
function numbersIn(M){ const s=new Set(); for(const sh of M.sheets){ if(sh.kind!=="ws") continue; const D=sheetData(M,sh); for(const c of Object.values(D.cells)) if(typeof c.v==="number" && !c.f) s.add(Math.round(c.v*1000)/1000); else if(typeof c.v==="string") s.add(c.v); } return s; }

/* ---------- controles per Excel-oefening ---------- */
const fnTip = fn => ({SUM:"=SOM(eerste:laatste)", MAX:"=MAX(bereik)", MIN:"=MIN(bereik)", AVERAGE:"=GEMIDDELDE(bereik)", COUNT:"=AANTAL(bereik)", COUNTA:"=AANTALARG(bereik)"})[fn];
function funcCheck(D, ref, fn, rng, label){
  const c=cell(D,ref), a=args(c.f, fn); let fout="", tip="";
  if(!c.f){ fout=`${ref}: ${shown(c)}`; tip=`Typ in ${ref} een functie: ${fnTip(fn)}.`; }
  else if(/^[^(]*\+/.test(c.f.replace(/^=/,"")) && !a){ fout=`${ref}: ${shown(c)}`; tip="Tel veel cellen niet op met +, gebruik de functie SOM met een bereik."; }
  else if(!a){ fout=`${ref}: ${shown(c)}`; tip=`Gebruik de functie ${NL[fn]||fn}.`; }
  else if(a.length!==1 || a[0].replace(/\$/g,"").toUpperCase()!==rng){ fout=`${ref}: ${shown(c)}`; tip=`Het bereik moet ${rng} zijn: van de eerste tot de laatste cel.`; }
  return item(!fout, `${label}: =${NL[fn]||fn}(${rng})`, fout, tip);
}
function lookupCheck(D, ref, p, idx, keyRef){
  const c=cell(D,ref), a=args(c.f,"VLOOKUP"); let fout="", tip="";
  const tbl = `${p.src}!${p.table}`.toLowerCase();
  if(!c.f){ fout=`${ref}: ${shown(c)}`; tip="Gebruik =VERT.ZOEKEN(zoekwaarde;tabel;kolomnummer;"+(p.exact?"ONWAAR":"WAAR")+")."; }
  else if(!a){ fout=`${ref}: ${shown(c)}`; tip="Gebruik de functie VERT.ZOEKEN."; }
  else {
    const tb=a[1].replace(/'/g,"").toLowerCase(), k=a[0].replace(/\$/g,"").toUpperCase(), last=(a[3]||"").toUpperCase().replace(/\(\)$/,"");
    if(k!==keyRef) { fout=`${ref}: de zoekwaarde is ${a[0]}, verwacht ${keyRef}`; tip="De zoekwaarde is de cel met de code in dezelfde rij."; }
    else if(!/\$[a-z]+\$\d+:\$[a-z]+\$\d+$/.test(tb)) { fout=`${ref}: de tabel ${a[1]} heeft geen $-tekens`; tip="Selecteer de tabel in de formule en druk op F4: dan schuift ze niet mee als je naar beneden kopieert."; }
    else if(tb.replace(/\$/g,"")!==tbl.replace(/\$/g,"")) { fout=`${ref}: de tabel is ${a[1]}, verwacht ${p.src}!$${p.table.replace(/(\d+):/,"$$$1:$").replace(/([A-Z])(\d)/g,"$1$$$2")}`; tip=`Selecteer op het blad ${p.src} enkel de gegevens (zonder kopjes): ${p.table}.`; }
    else if(+a[2]!==idx) { fout=`${ref}: kolomnummer ${a[2]}, verwacht ${idx}`; tip="Tel de kolommen van de tabel vanaf de eerste kolom (de code = 1)."; }
    else if(p.exact && !/^(FALSE|0|ONWAAR)$/.test(last)) { fout=`${ref}: het laatste argument moet ONWAAR zijn`; tip="Met ONWAAR zoekt Excel een exacte overeenkomst (de juiste code)."; }
    else if(!p.exact && /^(FALSE|0|ONWAAR)$/.test(last)) { fout=`${ref}: gebruik WAAR (benaderd), geen ONWAAR`; tip="Bij grenzen (vanaf 50%, vanaf 70%...) zoekt Excel de grootste grens die kleiner is: dat doet WAAR."; }
    else if(/#N\/?[AB]/i.test(String(c.v))) { fout=`${ref}: geeft #N/B`; tip="Kijk na of de tabel alle codes bevat."; }
  }
  return {ok:!fout, fout, tip};
}
function formulaRows(D, p, col, expr, label, tipAbs){
  // expr bv. "B*$B$3" of "D*(1-$B$3)": kolomletters zonder rij = dezelfde rij, $-cellen = vast
  const [r1,r2]=p.rows; let fout="", tip="";
  for(let r=r1;r<=r2 && !fout;r++){
    const ref=col+r, c=cell(D,ref), want=expr.replace(/(?<![$A-Z])([A-Z])(?![A-Z$\d])/g, "$1"+r).replace(/\s/g,"").toUpperCase();
    const got=String(c.f||"").replace(/\s/g,"").toUpperCase();
    const gotN=got.replace(/\$/g,""), wantN=want.replace(/\$/g,"");
    const alt = s => s.replace(/^SUM\(([A-Z])(\d+):([A-Z])\2\)$/, (m,a,n,b)=>{ const o=[]; for(let k=a.charCodeAt(0);k<=b.charCodeAt(0);k++) o.push(String.fromCharCode(k)+n); return o.join("+"); });
    const eq = (x,y) => { const sw = s => s.split(/([*+])/).length===3? s.split(/([*+])/).reverse().join("") : s; return x===y || sw(x)===y || alt(x)===y; };
    if(!c.f){ fout=`${ref}: ${shown(c)}`; tip= typeof c.v==="number"? "Typ geen uitkomst: maak een formule met celverwijzingen (begin met =)." : `Typ in ${ref} de formule =${want.replace(/,/g,";")}.`; }
    else if(/\d[.,]\d|\b(0?\.?\d+%|1[.,]21|0[.,]\d+)\b/.test(got.replace(/\$?[A-Z]+\$?\d+/g,"")) ){ fout=`${ref}: ${shown(c)} bevat een getypt getal`; tip="Verwijs naar de cel waar het getal staat in plaats van het getal zelf te typen."; }
    else if(!eq(gotN,wantN)){ fout=`${ref}: ${shown(c)}`; tip=`Verwacht: =${want}.`; }
    else if(!eq(got,want)){ fout=`${ref}: de $-tekens ontbreken of staan verkeerd (${shown(c)})`; tip=tipAbs||"Klik in de formule op de vaste cel en druk op F4."; }
  }
  return item(!fout, label, fout, tip);
}

/* =====================================================================
   LEERCURSUS: algemene controles. Elke opdrachtregel heeft eigen controles (c),
   zodat er nooit iets nagekeken wordt dat niet in de opdracht staat.
   ===================================================================== */
const ser = d => { const t=Date.UTC(d[0],d[1]-1,d[2]); return Math.round(t/86400000)+25569; };   // datum -> Excel-getal
/* ---------- een kleine formule-rekenmachine (om formules te vergelijken op hun uitkomst) ---------- */
function evalF(M, D, f){
  const s=String(f).replace(/^=/,"").replace(/_xlfn\./g,""); let i=0;
  const peek=()=>s[i], ws=()=>{ while(s[i]===" ") i++; };
  const sheetD = n => { const sh=M.sheet(n); if(!sh||sh.kind!=="ws") throw new Error("blad"); return sheetData(M,sh); };
  const valAt = (E, ref) => { const v=cell(E,ref.replace(/\$/g,"")).v; return v===null||v===undefined||v===""? 0 : v; };
  function refTok(){ ws(); let sh=null, m;
    const rest=s.slice(i);
    if((m=rest.match(/^'([^']+)'!/)) || (m=rest.match(/^([A-Za-z0-9_.À-ÿ]+)!/))){ sh=m[1]; i+=m[0].length; }
    const r2=s.slice(i).match(/^(\$?[A-Z]{1,3}\$?\d+)(:(\$?[A-Z]{1,3}\$?\d+))?/);
    if(!r2){ if(sh) throw new Error("ref"); return null; }
    i+=r2[0].length; const E= sh? sheetD(sh) : D;
    if(r2[3]) return {range: range(r2[1].replace(/\$/g,"")+":"+r2[3].replace(/\$/g,"")).map(x=>cell(E,x).v), E, a:r2[1].replace(/\$/g,""), b:r2[3].replace(/\$/g,"")};
    return {v: valAt(E, r2[1])};
  }
  function args_(){ const out=[]; ws(); if(s[i]===")"){ i++; return out; }
    while(true){ ws(); const save=i; const r=refTok(); ws();
      if(r && r.range && (s[i]===","||s[i]===";"||s[i]===")")){ out.push(r); } else { i=save; out.push({v:expr()}); }
      ws(); if(s[i]===","||s[i]===";"){ i++; continue; } if(s[i]===")"){ i++; break; } throw new Error("args"); }
    return out; }
  const nums = a => a.flatMap(x=>x.range? x.range.filter(v=>typeof v==="number") : [x.v]).filter(v=>typeof v==="number");
  const FN = {
    SUM:a=>nums(a).reduce((p,c)=>p+c,0), AVERAGE:a=>{ const n=nums(a); return n.reduce((p,c)=>p+c,0)/n.length; },
    MIN:a=>Math.min(...nums(a)), MAX:a=>Math.max(...nums(a)), COUNT:a=>nums(a).length,
    COUNTA:a=>a.flatMap(x=>x.range? x.range : [x.v]).filter(v=>v!==null&&v!==undefined&&v!=="").length,
    ROUND:a=>{ const p=10**a[1].v; return Math.round(a[0].v*p)/p; },
    SUMIF:a=>{ const crit=String(a[1].v).toLowerCase(), sr=(a[2]||a[0]).range; let t=0; a[0].range.forEach((v,k)=>{ if(String(v??"").toLowerCase()===crit && typeof sr[k]==="number") t+=sr[k]; }); return t; },
    COUNTIF:a=>{ const crit=String(a[1].v).toLowerCase(); return a[0].range.filter(v=>String(v??"").toLowerCase()===crit).length; },
    VLOOKUP:a=>{ const t=a[1], A=splitRef(t.a), B=splitRef(t.b), key=a[0].v, col=a[2].v, exact=a[3]? !(a[3].v===true||a[3].v===1) : false; let hit=-1;
      for(let r=A[1];r<=B[1];r++){ const v=cell(t.E, colName(A[0])+r).v;
        if(exact){ if(String(v).toLowerCase()===String(key).toLowerCase()){ hit=r; break; } }
        else { if(typeof v==="number" && v<=key) hit=r; else if(typeof v==="number" && v>key) break; } }
      if(hit<0) throw new Error("NB"); return cell(t.E, colName(A[0]+col-1)+hit).v; },
  };
  function prim(){ ws(); const c=peek();
    if(c==="("){ i++; const v=expr(); ws(); i++; return v; }
    if(c==="-"){ i++; return -prim(); } if(c==="+"){ i++; return prim(); }
    if(c==='"'){ const j=s.indexOf('"',i+1); const v=s.slice(i+1,j); i=j+1; return v; }
    let m=s.slice(i).match(/^\d+(\.\d+)?%?/); if(m){ i+=m[0].length; return m[0].endsWith("%")? parseFloat(m[0])/100 : parseFloat(m[0]); }
    m=s.slice(i).match(/^(TRUE|FALSE)\b(?!\()/i); if(m){ i+=m[0].length; return /TRUE/i.test(m[0]); }
    m=s.slice(i).match(/^([A-Z][A-Z0-9.]*)\(/i);
    if(m && !/^[A-Z]{1,3}\d+$/.test(m[1])){ i+=m[0].length; const fn=FN[m[1].toUpperCase()]; if(!fn) throw new Error("fn "+m[1]); return fn(args_()); }
    const r=refTok(); if(r && !r.range) return r.v; throw new Error("tok"); }
  function pow(){ let v=prim(); ws(); while(s[i]==="^"){ i++; v=v**prim(); ws(); } ws(); if(s[i]==="%"){ i++; v/=100; } return v; }
  function term(){ let v=pow(); ws(); while(s[i]==="*"||s[i]==="/"){ const o=s[i++]; const w=pow(); v= o==="*"? v*w : v/w; ws(); } return v; }
  function expr(){ let v=term(); ws(); while(s[i]==="+"||s[i]==="-"||s[i]==="&"){ const o=s[i++]; const w=term(); v= o==="+"? v+w : o==="-"? v-w : String(v)+String(w); ws(); } return v; }
  const v=expr(); ws(); if(i<s.length) throw new Error("rest"); return v;
}
const tryEval = (M, D, f) => { try{ return evalF(M, D, f); }catch(e){ return undefined; } };
const sameVal = (a, b) => typeof a==="number" && typeof b==="number"? Math.abs(a-b) < 1e-6*Math.max(1,Math.abs(b)) : norm(a)===norm(b);
/* expr met {r} = de rij; geeft de formule voor rij r */
const fill = (t, r, c) => String(t).replace(/\{r\}/g, r).replace(/\{c\}/g, c||"");
function cellsOf(c){ if(c.cells) return range(c.cells); if(c.ref) return [c.ref]; const o=[]; for(let r=c.rows[0]; r<=c.rows[1]; r++) o.push(c.col+r); return o; }
const NLtxt = f => nlF(f).slice(1);
function formulaCheck(M, c){
  const D=W(M,c.s); if(!D) return missing(c.s);
  const cs=cellsOf(c), want=c.abs||[]; let fout="", tip="";
  for(const ref of cs){
    const [cn, r]=splitRef(ref), col=colName(cn), cl=cell(D,ref), ex=fill(c.expr, r, col);
    if(!cl.f){ fout=`${ref}: ${shown(cl)}`; tip= typeof cl.v==="number"? "Typ geen uitkomst: maak een formule die begint met = en gebruik celverwijzingen." : `Typ in ${ref} een formule (begin met =).`; break; }
    const f=cl.f.toUpperCase().replace(/\s/g,"");
    if(c.fn && !new RegExp("\\b"+c.fn+"\\(").test(f)){ fout=`${ref}: ${shown(cl)}`; tip=`Gebruik de functie ${NL[c.fn]||c.fn}.`; break; }
    const consts=f.replace(/"[^"]*"/g,"").replace(/('[^']+'|[A-Z0-9_.]+)?!?\$?[A-Z]{1,3}\$?\d+/g,"").match(/\d+(\.\d+)?%?/g)||[];
    const allowed=(c.ok||[]).map(String);
    const bad=consts.filter(x=>!allowed.includes(x));
    if(bad.length && !c.anynum){ fout=`${ref}: ${shown(cl)} bevat het getal ${bad[0].replace(".",",")}`; tip="Typ geen getallen in je formule: klik op de cel waar het getal staat."; break; }
    const got=tryEval(M,D,cl.f), exp=tryEval(M,D,ex);
    if(exp===undefined){ console.warn("verwachte formule onberekenbaar", ref, ex); continue; }
    if(got===undefined || !sameVal(got,exp)){ fout=`${ref}: ${shown(cl)}`; tip=c.tip || `Dit geeft niet de juiste uitkomst. ${c.hint||""}`.trim(); break; }
    for(const a of want){ const aa=fill(a, r, col); if(!f.includes(aa.toUpperCase().replace(/\s/g,""))){ fout=`${ref}: ${shown(cl)}: ${aa.replace(/^.*!/,"")} staat niet vast met $-tekens`; tip=`Klik in de formule op ${aa.replace(/\$/g,"").replace(/^.*!/,"")} en druk op F4: dan wordt het ${aa.replace(/^.*!/,"")}.`; break; } }
    if(fout) break;
  }
  return [item(!fout, c.lab, fout, tip, c.w||2)];
}
function rangeBad(D, rng, test){ return range(rng).filter(r=>!test(r)); }
const list3 = a => a.slice(0,4).join(", ")+(a.length>4?"…":"");
const NF = {
  eur2:[f=>f.eur&&f.dec===2, "valuta (€) met 2 cijfers na de komma", "Start › groep Getal › kies Valuta (of Financieel)."],
  eur0:[f=>f.eur&&f.dec===0, "valuta (€) zonder cijfers na de komma", "Kies Valuta en klik op Minder decimalen."],
  pct0:[f=>f.pct&&f.dec===0, "procent zonder cijfers na de komma", "Klik op % (Procentnotatie)."],
  pct1:[f=>f.pct&&f.dec===1, "procent met 1 cijfer na de komma", "Klik op % en daarna één keer op Meer decimalen."],
  dec0:[f=>!f.pct&&!f.eur&&f.dec===0&&!f.general, "getal zonder cijfers na de komma", "Celeigenschappen › Getal › 0 decimalen."],
  dec1:[f=>!f.pct&&!f.eur&&f.dec===1, "1 cijfer na de komma", "Gebruik Meer/Minder decimalen."],
  dec2:[f=>!f.pct&&!f.eur&&f.dec===2, "2 cijfers na de komma", "Gebruik Meer/Minder decimalen."],
  thou0:[f=>f.thou&&f.dec===0&&!f.eur&&!f.pct, "scheidingsteken voor duizendtallen, geen decimalen", "Celeigenschappen › Getal › 0 decimalen › vink Scheidingsteken voor duizendtallen aan."],
  red:[f=>f.red&&f.eur&&f.dec===2, "valuta met negatieve bedragen in het rood", "Celeigenschappen › Valuta › kies bij Negatieve getallen de rode."],
  date:[(f,code)=>/[dy]/i.test(code.replace(/"[^"]*"|\[[^\]]*\]/g,"")) && !/h/i.test(code), "notatie Datum", "Start › Getal › kies Datum (kort of lang)."],
  dateshort:[(f,code)=>{ const c=code.split(";")[0].replace(/"[^"]*"|\[[^\]]*\]|\\/g,""); return /^d{1,2}[\/\-.]m{1,2}[\/\-.]y{2,4}$/i.test(c.trim()); }, "korte datumnotatie (zoals 14/02/2026)", "Start › Getal › keuzelijst › Korte datumnotatie."],
  datelong:[(f,code)=>/mmmm|dddd|\[\$-F800\]/i.test(code), "lange datumnotatie (met de naam van de maand)", "Start › Getal › Lange datumnotatie."],
  time:[(f,code)=>/h/i.test(code.replace(/"[^"]*"|\[[^\]]*\]/g,"")), "notatie Tijd", "Start › Getal › Tijd."],
};
function nfCheck(M, c){
  const D=W(M,c.s); if(!D) return missing(c.s);
  if(c.f==="unit"){ const dec=c.dec||0, u=c.unit;
    const typed=range(c.rng).filter(r=>typeof cell(D,r).v==="string");
    const b=range(c.rng).filter(r=>{ const cl=cell(D,r); if(cl.v===null||cl.v==="") return false; const code=sty(D,r).fmt, f=fmtInfo(code); return !(new RegExp('"\\s*'+u.replace(/[.*+?^${}()|[\]\\]/g,"\\$&")+'\\s*"|\\\\'+u.split("").join("\\\\")).test(code) && f.dec===dec); });
    return [item(!b.length && !typed.length, c.lab || `${c.rng}: aangepaste notatie die eindigt op ' ${u}'${dec? ` (${dec} cijfer na de komma)` : ""}`, typed.length? `in ${typed[0]} is de eenheid getypt: dan is het geen getal meer` : `nog niet bij ${list3(b)}`, `Celeigenschappen › Getal › Aangepast › typ ${dec? '0,'+"0".repeat(dec) : "0"}" ${u}"`, c.w||2)]; }
  const [test, lab, tip] = NF[c.f];
  const b=range(c.rng).filter(r=>{ const cl=cell(D,r); if(cl.v===null||cl.v===undefined||cl.v==="") return false; const code=sty(D,r).fmt; return !test(fmtInfo(code), code); });
  const typed = (c.f==="eur2"||c.f==="pct0"||c.f==="pct1")? range(c.rng).filter(r=>typeof cell(D,r).v==="string" && /[€%]/.test(cell(D,r).v)) : [];
  return [item(!b.length && !typed.length, c.lab || `${c.rng}: ${lab}`, typed.length? `in ${typed[0]} is het teken zelf getypt` : `nog niet bij ${list3(b)}`, typed.length? "Typ enkel het getal en kies daarna de getalnotatie." : tip, c.w||2)];
}
function asType(cl, sty_, as){
  if(cl.v===null||cl.v===undefined||cl.v==="") return "leeg";
  if(typeof cl.v==="string") return "text";
  const code=sty_.fmt, clean=String(code).replace(/"[^"]*"|\[[^\]]*\]/g,"");
  if(/h|:ss|AM\/PM/i.test(clean) && !/[dy]/i.test(clean)) return "time";
  if(/[dy]/i.test(clean) || /mmm/i.test(clean)) return "date";
  return "number";
}
const TYPE_NL = {text:"tekst", number:"een getal", date:"een datum", time:"een tijd", leeg:"leeg"};
function vlist(c, V){ return c.vals[0]==="$v"? V[c.vals[1]] : c.vals; }
function valsCheck(M, c, V){
  const D=W(M,c.s); if(!D) return missing(c.s);
  const cs=range(c.rng), want=vlist(c,V); let bad=null;
  cs.forEach((r,k)=>{ if(bad) return; const cl=cell(D,r), w=want[k];
    if(c.noformula && cl.f){ bad=[r, `${r} bevat nog een formule`]; return; }
    let v=cl.v; if(Array.isArray(w)) { if(!(typeof v==="number" && Math.abs(v-ser(w))<0.5)) bad=[r, `${r}: ${shown(cl)}`]; return; }
    if(typeof w==="number"){ if(!(typeof v==="number" && Math.abs(v-w)<(c.tol||0.006))) bad=[r, `${r}: ${shown(cl)}, verwacht ${String(w).replace(".",",")}`]; return; }
    if(w===null) return;
    if(!(norm(v)===norm(w))) bad=[r, `${r}: ${v===null||v===undefined||v===""? "leeg" : "'"+v+"'"}${c.show===false? "" : ", verwacht '"+w+"'"}`]; });
  return [item(!bad, c.lab, bad? bad[1] : "", c.tip||"", c.w||2)];
}
function chartFind(M, name){ const C=allCharts(M); return C.find(x=>same(x.sheet.name,name)) || null; }
function chartCheck(M, c){
  const C=allCharts(M); if(!C.length) return [item(false, c.lab||"Er staat een grafiek in je bestand", "er werd geen grafiek gevonden", "Selecteer de gegevens (met de kopjes) › Invoegen › kies de grafiek.", c.w||2)];
  const g=chartFind(M, c.sheetname) || C.find(x=>{ const i=chartInfo(x); return (i.ser[0]||{}).val && refNorm(i.ser[0].val).endsWith(refNorm(c.val)); }) || C[0];
  const i=chartInfo(g), res=[], s=i.ser[0]||{lbl:{idx:[]}}, tn={col:"kolomgrafiek",bar:"staafdiagram",line:"lijngrafiek",pie:"cirkeldiagram",col3d:"3D-kolomgrafiek"}[c.type];
  const okT = c.type==="col"? ((i.type==="barChart"||i.type==="bar3DChart") && i.barDir==="col") : c.type==="colbar"? (i.type==="barChart"||i.type==="bar3DChart") : c.type==="col3d"? i.type==="bar3DChart" && i.barDir==="col" : c.type==="line"? /^line/.test(i.type) : /^pie/.test(i.type);
  const lst = c.items||["type","data","sheet","title"];
  if(lst.includes("type")) res.push(item(okT, `Het is een ${tn||"kolom- of staafdiagram"}`, `gevonden: ${({barChart: i.barDir==="bar"?"staafdiagram (liggend)":"kolomgrafiek",bar3DChart:"3D-grafiek",lineChart:"lijngrafiek",line3DChart:"3D-lijngrafiek",pieChart:"cirkeldiagram",pie3DChart:"3D-cirkeldiagram",doughnutChart:"ringdiagram",areaChart:"vlakdiagram",scatterChart:"spreidingsdiagram"})[i.type]||"een andere grafiek"}`, `Klik op de grafiek › Grafiekontwerp › Ander grafiektype › ${tn}.`, c.w||2));
  if(lst.includes("data")){ const okD = i.ser.length===(c.nser||1) && refNorm(s.val).endsWith(refNorm(c.val)) && refNorm(s.cat).endsWith(refNorm(c.cat));
    res.push(item(okD, `De grafiek toont ${c.datalab}`, `gevonden: ${i.ser.map(x=>(x.val||"?").replace(/\$/g,"")).join(" en ")||"geen gegevens"}${i.ser.length>(c.nser||1)? " (te veel reeksen)" : ""}`, "Selecteer enkel de gevraagde kolommen, met hun kopjes. Niet-naast-elkaar? Houd Ctrl ingedrukt.", c.w||2)); }
  if(lst.includes("sheet")) res.push(item(g.sheet.kind==="cs" && same(g.sheet.name,c.sheetname), `De grafiek staat op een eigen grafiekblad '${c.sheetname}'`, g.sheet.kind==="cs"? `het blad heet '${g.sheet.name}'` : `ze staat als object op het blad '${g.sheet.name}'`, "Grafiekontwerp › Grafiek verplaatsen › Nieuw blad › typ de naam.", c.w||2));
  if(lst.includes("title")) res.push(item(same(i.title,c.title), `Grafiektitel: '${c.title}'`, i.title? `gevonden: '${i.title}'` : "geen titel", "Klik op de titel en typ de nieuwe titel.", c.w||2));
  if(lst.includes("axes")) res.push(item(same(i.catTitle,c.axes[0]) && same(i.valTitle,c.axes[1]), `Astitels: horizontaal '${c.axes[0]}', verticaal '${c.axes[1]}'`, `gevonden: '${i.catTitle||"geen"}' en '${i.valTitle||"geen"}'`, "Plusteken (Grafiekelementen) › vink Astitels aan › klik op elke astitel en typ.", c.w||2));
  if(lst.includes("labels")) res.push(item(s.lbl.all, "Gegevenslabels bij alle "+(c.type==="pie"? "stukken" : "punten"), "", "Plusteken (Grafiekelementen) › vink Gegevenslabels aan.", c.w||2));
  if(lst.includes("pct")) res.push(item(s.lbl.pct, "De gegevenslabels tonen percentages", s.lbl.all? "de labels tonen nog geen percentage" : "geen gegevenslabels", "Gegevenslabels › Meer opties › vink Percentage aan (en Waarde uit).", c.w||2));
  if(lst.includes("nolegend")) res.push(item(!i.legend, "Geen legenda", "er staat nog een legenda", "Plusteken › vink Legenda uit.", c.w||1));
  if(lst.includes("legendb")) res.push(item(i.legend==="b", "De legenda staat onderaan", i.legend? "staat nog niet onderaan" : "geen legenda", "Plusteken › Legenda › Onder.", c.w||1));
  if(lst.includes("style")) res.push(item(styleChanged(M,i), "Een andere grafiekstijl of andere kleuren", "", "Klik op de grafiek › Grafiekontwerp › kies een andere stijl (of Kleuren wijzigen).", c.w||2));
  if(lst.includes("plotpic")) res.push(item(i.plotPic, "Een afbeelding in het tekengebied", i.spacePic? "de afbeelding staat in het hele grafiekgebied" : "geen afbeelding gevonden", "Rechtermuisknop op de ruimte achter de kolommen › Tekengebied opmaken › Opvulling met figuur of patroon › Invoegen.", c.w||2));
  const D=c.vs? W(M,c.vs) : null, vals=D? range(c.vr).map(r=>+cell(D,r).v) : [], top=vals.indexOf(Math.max(...vals));
  if(lst.includes("topcolor")) res.push(item(s.dPt.length===1 && s.dPt[0]===top, "Enkel de hoogste kolom heeft een andere kleur", s.dPt.length? (s.dPt.includes(top)? "meerdere kolommen kregen een eigen kleur" : "een andere kolom kreeg een eigen kleur") : "geen kolom met een eigen kleur", "Klik één keer op een kolom, dan nog één keer op de hoogste: nu is enkel die geselecteerd › Opvulling.", c.w||2));
  if(lst.includes("toplabel")) res.push(item(!s.lbl.all && s.lbl.idx.length===1 && s.lbl.idx[0]===top, "Enkel de hoogste kolom heeft een gegevenslabel", s.lbl.all||s.lbl.idx.length>1? "meerdere kolommen hebben een label" : s.lbl.idx.length? "het label staat bij een andere kolom" : "geen gegevenslabel", "Selecteer enkel de hoogste kolom (twee keer apart klikken) › rechtermuisknop › Gegevenslabel toevoegen.", c.w||2));
  if(lst.includes("major")) res.push(item(i.major===c.major, `Verticale as: primaire eenheid ${c.major}`, i.major? `nu ${i.major}` : "nog automatisch", "Dubbelklik op de verticale as › Asopties › Eenheden › Primair.", c.w||2));
  return res;
}
function footerCheck(M, c){ const res=[];
  for(const n of c.sheets){ const D=W(M,n); if(!D){ res.push(...missing(n)); continue; }
    const sec=footerParts(D.footer), pre=c.sheets.length>1? n+": " : "";
    if(!D.footer.trim()){ res.push(item(false, `${pre}voettekst`, "er is geen voettekst", "Invoegen › Koptekst en voettekst › klik op Naar voettekst.", c.w||2)); continue; }
    const L=plainHF(sec.L);
    if(c.L) res.push(item(c.L==="digit"? /\d/.test(L) : norm(L).includes(c.L), `${pre}voettekst links: ${c.L==="digit"? "je klas en nummer" : "'"+c.L+"'"}`, L? `gevonden: '${L}'` : "links is leeg", "Klik in het linkervak van de voettekst en typ.", c.w||2));
    if(c.C) res.push(item(/&D/.test(sec.C), `${pre}voettekst midden: de datum (automatisch)`, /\d/.test(plainHF(sec.C))? "de datum is getypt" : "geen automatische datum", "Klik in het middelste vak › knop Huidige datum.", c.w||2));
    if(c.R==="&P") res.push(item(/&P/.test(sec.R), `${pre}voettekst rechts: het paginanummer (automatisch)`, /\d/.test(plainHF(sec.R))? "het nummer is getypt" : "", "Klik in het rechtervak › knop Paginanummer.", c.w||2));
    if(c.R==="&N") res.push(item(/&N/.test(sec.R), `${pre}voettekst rechts: het aantal pagina's (automatisch)`, /&P/.test(sec.R)? "dat is het paginanummer, niet het aantal pagina's" : "", "Knop Aantal pagina's.", c.w||2));
    if(c.size) res.push(item(fontOk9(sec), `${pre}de voettekst is ${c.size} pt`, "", "Selecteer de tekst in elk vak (ook &[Datum]) › Start › tekengrootte 9.", 1));
  }
  return res; }
function sortedCheck(M, c, V){ const D=W(M,c.s); if(!D) return missing(c.s); const res=[];
  const {c1,r1,c2,r2}=edges(c.table); const rows=[]; for(let r=r1;r<=r2;r++){ const row=[]; for(let k=c1;k<=c2;k++){ const v=cell(D,colName(k)+r).v; row.push(typeof v==="number"? Math.round(v*100)/100 : String(v??"").trim()); } rows.push(row); }
  const orig=V[c.rowsv]||null, use=orig? orig[0].map(x=>x!==null) : null;
  const key=r=>r.filter((x,i)=>!use||use[i]).map(x=>String(x).toLowerCase()).join("|");
  const intact = !orig || JSON.stringify(rows.map(key).sort())===JSON.stringify(orig.map(r=>r.map(x=>typeof x==="number"? Math.round(x*100)/100 : String(x))).map(key).sort());
  const ci=c.keys.map(k=>colNum(k)-c1);
  const cmp=(a,b)=>{ for(const i of ci){ const x=a[i], y=b[i]; const d= typeof x==="number"&&typeof y==="number"? x-y : String(x).localeCompare(String(y),"nl",{sensitivity:"base"}); if(d) return d; } return 0; };
  const sorted = rows.every((r,i)=>!i || (c.asc? cmp(rows[i-1],r)<=0 : cmp(rows[i-1],r)>=0));
  res.push(item(sorted && intact, c.lab, !intact? "de rijen zijn door elkaar geraakt (enkel één kolom gesorteerd?)" : "nog niet (juist) gesorteerd", !intact? "Sorteer altijd de hele tabel: klik in één cel van de tabel › Gegevens › Sorteren." : "Gegevens › Sorteren › kies de kolom en de volgorde.", c.w||2));
  return res; }
function bordersCheck(M, c){ const D=W(M,c.s); if(!D) return missing(c.s); const e=edges(c.rng);
  if(c.mode==="all"){ const no=e.cs.filter(r=>["left","right","top","bottom"].some(s=>!hasEdge(D,r,s)));
    return [item(!no.length, c.lab||`Alle randen op ${c.rng}`, `geen randen bij ${list3(no)}`, "Selecteer de hele tabel › Start › Randen › Alle randen.", c.w||2)]; }
  const want = c.mode==="thickbox"? thick : x=>!!x;
  const out=e.cs.filter(r=>{ const [k,rr]=splitRef(r); return (rr===e.r1&&!want(hasEdge(D,r,"top")))||(rr===e.r2&&!want(hasEdge(D,r,"bottom")))||(k===e.c1&&!want(hasEdge(D,r,"left")))||(k===e.c2&&!want(hasEdge(D,r,"right"))); });
  return [item(!out.length, c.lab||`${c.mode==="thickbox"? "Dikke kaderrand" : "Rand"} rondom ${c.rng}`, `ontbreekt bij ${list3(out)}`, c.mode==="thickbox"? "Selecteer opnieuw › Randen › Dikke kaderrand." : "Selecteer › Randen › Kaderrand.", c.w||2)]; }
const C_ = {
  sheets(M,c){ const names=M.sheets.map(s=>s.name); return [item(names.length===c.names.length && c.names.every((n,i)=>same(names[i],n)), c.lab||`Werkbladen: ${c.names.join(", ")}`, `nu: ${names.join(", ")}`, c.tip||"Dubbelklik op een tab om de naam te wijzigen, sleep een tab om de volgorde te veranderen.", c.w||2)]; },
  sheet(M,c){ const sh=M.sheet(c.name), D= sh && sh.kind==="ws"? sheetData(M,sh) : null; const ok=!!sh && (!c.a || (D && txt(D,c.a)!==""));
    return [item(ok, c.lab||`Er is een werkblad '${c.name}'`, sh? "het blad is leeg (je maakte een nieuw blad in plaats van het te hernoemen?)" : `niet gevonden (bladen: ${M.sheets.map(s=>s.name).join(", ")})`, c.tip||"Dubbelklik op de tab onderaan en typ de naam.", c.w||2)]; },
  gone(M,c){ return [item(!M.sheet(c.name), c.lab||`Het blad '${c.name}' is verwijderd`, "het staat er nog", "Rechtermuisknop op de tab › Verwijderen.", c.w||2)]; },
  last(M,c){ const n=M.sheets[M.sheets.length-1]; return [item(!!n && same(n.name,c.name), c.lab||`'${c.name}' is het laatste blad`, n? `het laatste blad is '${n.name}'` : "", "Sleep de tab naar achter.", c.w||1)]; },
  first(M,c){ const n=M.sheets[0]; return [item(!!n && same(n.name,c.name), c.lab||`'${c.name}' is het eerste blad`, n? `het eerste blad is '${n.name}'` : "", "Sleep de tab helemaal naar voren.", c.w||1)]; },
  type(M,c){ const D=W(M,c.s); if(!D) return missing(c.s); const bad=range(c.rng).filter(r=>asType(cell(D,r),sty(D,r))!==c.as);
    const got= bad.length? asType(cell(D,bad[0]),sty(D,bad[0])) : "";
    return [item(!bad.length, c.lab, bad.length? `${bad[0]} is ${TYPE_NL[got]}` : "", c.tip||({date:"Typ een datum met schuine strepen, bv. 14/02/2026. Excel zet ze dan rechts.", number:"Typ enkel cijfers, zonder letters of spaties.", text:"Typ tekst.", time:"Typ een tijd met een dubbelpunt, bv. 14:30."})[c.as], c.w||2)]; },
  vals: valsCheck,
  merge(M,c){ const D=W(M,c.s); if(!D) return missing(c.s); const m=D.merges.find(x=>x.split(":")[0]===c.ref.split(":")[0]), h=sty(D,c.ref.split(":")[0]).h;
    return [item(m===c.ref && (h==="center"||h==="centerContinuous"), c.lab||`${c.ref} is samengevoegd en gecentreerd`, m? (m!==c.ref? `samengevoegd over ${m}` : "niet gecentreerd") : "niet samengevoegd", `Selecteer ${c.ref} › Start › Samenvoegen en centreren.`, c.w||2)]; },
  font(M,c){ const D=W(M,c.s); if(!D) return missing(c.s); const why=[];
    const bad=range(c.rng).filter(r=>{ const f=sty(D,r).font; const w=[]; if(c.b&&!f.b) w.push("niet vet"); if(c.i&&!f.i) w.push("niet cursief"); if(c.minsz&&f.sz<c.minsz) w.push(`${f.sz} pt`); if(c.sz&&f.sz!==c.sz) w.push(`${f.sz} pt`); if(c.color&&!isColor(f.color)) w.push("geen tekstkleur"); if(c.font&&(!f.name||/^(calibri|aptos)/i.test(f.name))) w.push(`lettertype ${f.name}`); if(w.length&&!why.length) why.push(r+": "+w.join(", ")); return w.length; });
    return [item(!bad.length, c.lab, why[0]||"", c.tip||"Selecteer de cellen › Start › groep Lettertype.", c.w||2)]; },
  fill(M,c){ const D=W(M,c.s); if(!D) return missing(c.s); const bad=rangeBad(D,c.rng,r=>!!sty(D,r).fill); return [item(!bad.length, c.lab||`${c.rng} heeft een opvulkleur`, `geen opvulkleur bij ${list3(bad)}`, "Start › Opvulkleur (het verfemmertje).", c.w||2)]; },
  center(M,c){ const D=W(M,c.s); if(!D) return missing(c.s); const bad=range(c.rng).filter(r=>{ const cl=cell(D,r); return (c.all || (cl.v!==null&&cl.v!=="")) && !["center","centerContinuous"].includes(sty(D,r).h); }); return [item(!bad.length, c.lab||`${c.rng} staat gecentreerd`, `niet gecentreerd: ${list3(bad)}`, "Selecteer de cellen › Start › Centreren.", c.w||2)]; },
  wrap(M,c){ const D=W(M,c.s); if(!D) return missing(c.s); const bad=rangeBad(D,c.rng,r=>sty(D,r).wrap); return [item(!bad.length, c.lab||`Tekstterugloop op ${c.rng}`, `ontbreekt bij ${list3(bad)}`, "Selecteer de cellen › Start › Terugloop.", c.w||2)]; },
  borders: bordersCheck,
  fit(M,c){ const D=W(M,c.s); if(!D) return missing(c.s); const [r1,r2]=c.rows.split(":").map(Number); const bad=[];
    for(const col of c.cols){ const w=fitCheck(D,col,r1,r2); if(w) bad.push([col,w]); }
    return [item(!bad.length, c.lab||`Kolom ${c.cols.join(", ")} breed genoeg`, bad.length? bad.slice(0,2).map(([col,w])=> w.num? `${w.ref} toont ####` : `'${w.text.slice(0,30)}' in ${w.ref} valt weg`).join("; ") : "", "Dubbelklik op de rand rechts van de kolomletter: de kolom past zich aan.", c.w||2)]; },
  nf: nfCheck,
  formula: formulaCheck,
  func(M,c){ const D=W(M,c.s); if(!D) return missing(c.s); let bad=null;
    for(const ref of cellsOf(c)){ const [cn,r]=splitRef(ref), col=colName(cn); const it=funcCheck(D,ref,c.fn,fill(c.rng,r,col),""); if(!it.ok){ bad=it; break; } }
    return [item(!bad, c.lab, bad? bad.t.replace(/^: [^–]*– /,"") : "", bad? bad.tip : "", c.w||2)]; },
  lookup(M,c){ const D=W(M,c.s); if(!D) return missing(c.s); if(!W(M,c.src)) return missing(c.src); let bad=null;
    for(let r=c.rows[0];r<=c.rows[1]&&!bad;r++){ const x=lookupCheck(D,c.col+r,{src:c.src,table:c.table,exact:c.exact},c.idx,c.key+r); if(!x.ok) bad=x; }
    return [item(!bad, c.lab, bad? bad.fout : "", bad? bad.tip : "", c.w||2)]; },
  pasteval(M,c){ const D=W(M,c.s); if(!D) return missing(c.s); const t=cell(D,c.ref), src=cell(D,c.src);
    const ok = !t.f && typeof t.v==="number" && typeof src.v==="number" && Math.abs(t.v-src.v)<0.006 && fmtInfo(sty(D,c.ref).fmt).eur===fmtInfo(sty(D,c.src).fmt).eur;
    return [item(ok, c.lab, t.f? `${c.ref} bevat een formule (${shown(t)})` : typeof t.v!=="number"? `${c.ref} is leeg` : `${c.ref} is niet dezelfde waarde of opmaak als ${c.src}`, `Kopieer ${c.src} › klik op ${c.ref} › Plakken speciaal › Opmaak van waarden en getallen.`, c.w||2)]; },
  footer: footerCheck,
  landscape(M,c){ const D=W(M,c.s); if(!D) return missing(c.s); return [item(D.orient==="landscape", c.lab||"Afdrukstand liggend", "", "Pagina-indeling › Afdrukstand › Liggend.", c.w||2)]; },
  chart: chartCheck,
  sorted: sortedCheck,
  same(M,c){ const A=W(M,c.from), B=W(M,c.s); if(!A) return missing(c.from); if(!B) return missing(c.s); const a=sty(A,c.fromref);
    const bad=range(c.rng).filter(r=>{ const b=sty(B,r); return a.font.b!==b.font.b || a.fill!==b.fill || a.font.sz!==b.font.sz || a.font.color!==b.font.color; });
    return [item(!bad.length, c.lab, bad.length? `anders bij ${list3(bad)}` : "", `Klik op ${c.from==c.s? "" : c.from+" › "}${c.fromref} › Opmaak kopiëren/plakken (het borsteltje) › klik of sleep over ${c.rng}.`, c.w||2)]; },
  width(M,c){ const D=W(M,c.s); if(!D) return missing(c.s); const bad=c.cols.filter(k=>colW(D,k)>c.max+0.75); return [item(!bad.length, c.lab, `te breed: ${bad.join(", ")}`, "Sleep de rand van de kolomletter of Opmaak › Kolombreedte.", c.w||1)]; },
};
async function check(file, ex, expectName){
  const res=[], nm=file.name;
  const okName = nm.toLowerCase()===expectName.toLowerCase();
  let tip = "Bewaar je bestand met precies de naam die bij de oefening staat.";
  if(/\.xlsx\.xlsx$/i.test(nm)) tip="Je typte zelf .xlsx achter de naam: dat zet Excel er al achter.";
  else if(/\(\d\)/.test(nm)) tip="Er staat (1) in de naam: je laadt een gedownloade kopie op. Bewaar het bestand zelf in je map Excel › Leercursus.";
  else if(/opgave|-v\d/i.test(nm)) tip="Je laadt nog de opgave op: bewaar eerst met de juiste naam (Opslaan als).";
  res.push({...item(okName, `Bestandsnaam: ${nm}`, okName? "" : `verwacht '${expectName}'`, tip, 1), n:0});
  if(!/\.xlsx$/i.test(nm)) return {res:res.concat([item(false, "Dit is geen Excel-bestand (.xlsx)", "", "Bewaar als Excel-werkmap.")]), meta:{}};
  let F; try{ F=await unzip(await file.arrayBuffer()); }catch(e){ return {res:res.concat([item(false,"Ik kan dit bestand niet openen","","Is het wel bewaard als .xlsx?")]), meta:{}}; }
  const meta=props(F), mk=meta.mark.split("|");
  if(mk.length===3 && mk[1]!==ex.id) return {res:res.concat([item(false, `Dit is het bestand van oefening ${mk[1]}, niet van ${ex.id}`, "", "Laad het bestand van deze oefening op.")]), meta};
  let v = mk.length===3? +mk[2].slice(1) : -1;
  try{
    const M=xmodel(F); if(!M.sheets.length) throw 0;
    if(v<0){ const nums=numbersIn(M); v=ex.v.findIndex(x=>x.fp.length && x.fp.every(n=>nums.has(typeof n==="number"? Math.round(n*1000)/1000 : n))); meta.noMark=true; }
    meta.variant=v; const V=ex.v[Math.max(0,v)]||{};
    ex.opdracht.forEach((o,k)=>{ for(const c0 of o.c||[]){ const c={}; for(const [a,b] of Object.entries(c0)) c[a]= typeof b==="string" && b.startsWith("$v:")? V[b.slice(3)] : b; let out; try{ out=C_[c.k](M,c,V); }catch(err){ console.error(ex.id, c, err); out=[item(false, c.lab||"controle", "kon niet nagekeken worden", "Kijk na of je de opdracht juist uitvoerde.", c.w||2)]; } out.forEach(x=>{ x.n=k+1; res.push(x); }); } });
    return {res, meta};
  }catch(e){ console.error(e); return {res:res.concat([item(false,"Er liep iets mis bij het nakijken","","Kijk na of je het juiste bestand oplaadt. Lukt het niet, vraag hulp aan je leerkracht.")]), meta}; }
}
return { check, norm, _evalF: evalF, _xmodel: xmodel, _unzip: unzip };
})();
