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
const X = {
 WER1(M,p){ return sheetsCheck(M,p); }, WER2(M,p){ return sheetsCheck(M,p); }, WER3(M,p){ return sheetsCheck(M,p); },
 TIT1(M,p){ return titleCheck(M,p); }, TIT2(M,p){ return titleCheck(M,p); }, TIT3(M,p){ return titleCheck(M,p); },
 TAB1(M,p){ const D=W(M,p.sheet); if(!D) return missing(p.sheet); const res=[], e=edges(p.table);
   const noIn=e.cs.filter(r=>["left","right","top","bottom"].some(s=>!hasEdge(D,r,s)));
   res.push(item(!noIn.length, `Alle randen op ${p.table}`, `geen randen bij ${noIn.slice(0,4).join(", ")}${noIn.length>4?"…":""}`, "Selecteer de hele tabel › Randen › Alle randen."));
   const out=e.cs.filter(r=>{ const [c,rr]=splitRef(r); return (rr===e.r1&&!thick(hasEdge(D,r,"top")))||(rr===e.r2&&!thick(hasEdge(D,r,"bottom")))||(c===e.c1&&!thick(hasEdge(D,r,"left")))||(c===e.c2&&!thick(hasEdge(D,r,"right"))); });
   res.push(item(!out.length, "Een dikke kaderrand rondom de tabel", `niet dik bij ${out.slice(0,3).join(", ")}`, "Selecteer de tabel opnieuw › Randen › Dikke kaderrand (dit doe je ná Alle randen)."));
   const fc=range(p.fontcolor).filter(r=>!isColor(sty(D,r).font.color));
   res.push(item(!fc.length, "De kopjes hebben een tekstkleur", `nog zwart: ${fc.join(", ")}`, "Start › pijltje bij Tekstkleur (de A met een streep)."));
   const nc=range(p.center).filter(r=>sty(D,r).h!=="center");
   res.push(item(!nc.length, `De aantallen ${p.center} staan gecentreerd`, `niet gecentreerd: ${nc.slice(0,4).join(", ")}`, "Selecteer de aantallen › Start › Centreren."));
   return res; },
 TAB2(M,p){ const D=W(M,p.sheet); if(!D) return missing(p.sheet); const res=[];
   const nw=range(p.wrap).filter(r=>!sty(D,r).wrap), nc=range(p.wrap).filter(r=>sty(D,r).h!=="center");
   res.push(item(!nw.length, `Tekstterugloop op ${p.wrap}`, `ontbreekt bij ${nw.join(", ")}`, "Selecteer de kopjes › Start › Terugloop."));
   res.push(item(!nc.length, `De kopjes ${p.wrap} staan gecentreerd`, `niet bij ${nc.join(", ")}`, "Start › Centreren."));
   const nb=range(p.bold).filter(r=>!sty(D,r).font.b); res.push(item(!nb.length, `De vakken ${p.bold} zijn vet`, `niet vet: ${nb.join(", ")}`, "Selecteer A4:A10 › Vet."));
   const tb=range(p.total).filter(r=>!sty(D,r).font.b), tr=range(p.total).filter(r=>!hasEdge(D,r,"top"));
   res.push(item(!tb.length && !tr.length, "De totaalrij is vet met een rand erboven", tb.length? `niet vet: ${tb.join(", ")}` : `geen bovenrand bij ${tr.join(", ")}`, "Selecteer A11:F11 › Vet › Randen › Bovenrand."));
   return res; },
 TAB3(M,p){ const D=W(M,p.sheet); if(!D) return missing(p.sheet); const res=[];
   const bad=range(p.sub).filter(r=>{ const f=sty(D,r).font; return !(f.b && f.i && f.sz===12); });
   res.push(item(!bad.length, "Subtitels rij 11: 12 pt, vet en cursief", `nog niet bij ${bad.join(", ")}`, "Selecteer A11:D11 › tekengrootte 12 › Vet › Cursief."));
   const nc=range(p.center).filter(r=>sty(D,r).h!=="center"); res.push(item(!nc.length, `Eenheidsprijzen en aantallen ${p.center} gecentreerd`, `niet bij ${nc.slice(0,4).join(", ")}${nc.length>4?"…":""}`, "Selecteer B12:C19 › Centreren."));
   const e=edges(p.table), noIn=e.cs.filter(r=>["left","right","top","bottom"].some(s=>!hasEdge(D,r,s)));
   res.push(item(!noIn.length, `Alle randen op ${p.table}`, `geen randen bij ${noIn.slice(0,4).join(", ")}${noIn.length>4?"…":""}`, "Selecteer A11:D19 › Randen › Alle randen.")); return res; },
 KOL1(M,p){ return colCheck(M,p); }, KOL2(M,p){ return colCheck(M,p); }, KOL3(M,p){ return colCheck(M,p); },
 GET1(M,p){ return fmtCheck(M,p); }, GET2(M,p){ return fmtCheck(M,p); }, GET3(M,p){ return fmtCheck(M,p); },
 FOR1(M,p){ const D=W(M,p.sheet); if(!D) return missing(p.sheet); return [formulaRows(D,p,"D",p.D,`Bedrag (D${p.rows[0]}:D${p.rows[1]}) = prijs per uur × aantal uren`), formulaRows(D,p,"E",p.E,`Na korting (E${p.rows[0]}:E${p.rows[1]}) met $B$3`)]; },
 FOR2(M,p){ const D=W(M,p.sheet); if(!D) return missing(p.sheet); return [formulaRows(D,p,"D",p.D,"Prijs incl. btw met $B$2"), formulaRows(D,p,"E",p.E,"Ontvangsten = prijs incl. btw × aantal"), formulaRows(D,p,"F",p.F,"Aandeel = ontvangsten / $E$13", "E13 (het totaal) moet vast staan: =E5/$E$13.")]; },
 FOR3(M,p){ const D=W(M,p.sheet); if(!D) return missing(p.sheet); return [formulaRows(D,p,"E",p.E,"Ontvangst kinderen met $B$4"), formulaRows(D,p,"F",p.F,"Ontvangst volwassenen met $B$5"), formulaRows(D,p,"G",p.G,"Ontvangst senioren met $B$6"), formulaRows(D,p,"H",p.H,"Totaal per dag")]; },
 FUN1(M,p){ const D=W(M,p.sheet); if(!D) return missing(p.sheet); const L={SUM:"Totale afstand",MAX:"Langste etappe",MIN:"Kortste etappe",AVERAGE:"Gemiddelde",COUNT:"Aantal etappes"};
   const r=p.cells.map(([ref,fn])=>funcCheck(D,ref,fn,p.rng,L[fn])); const f=fmtInfo(sty(D,"B23").fmt); r.push(item(f.dec===1, "Het gemiddelde (B23) met 1 cijfer na de komma", "", "Gebruik Meer/Minder decimalen.", 1)); return r; },
 FUN2(M,p){ const D=W(M,p.sheet); if(!D) return missing(p.sheet); const L={COUNTA:"Aantal producten",MAX:"Duurste product",MIN:"Goedkoopste product",AVERAGE:"Gemiddelde prijs",SUM:"Totale omzet"};
   return p.cells.map(([ref,fn,rg])=>{ const it=funcCheck(D,ref,fn,rg,L[fn]); if(!it.ok && fn==="COUNTA" && args(cell(D,ref).f,"COUNT")){ it.tip="AANTAL telt enkel getallen. Productnamen zijn tekst: gebruik AANTALARG."; } return it; }); },
 FUN3(M,p){ const D=W(M,p.sheet); if(!D) return missing(p.sheet); const res=[];
   let fout="", tip=""; for(let r=p.rows[0];r<=p.rows[1]&&!fout;r++){ const it=funcCheck(D,"E"+r,"SUM",`B${r}:D${r}`,""); if(!it.ok){ fout=it.t.replace(/^: [^–]*– /,""); tip=it.tip; } }
   res.push(item(!fout, `Totaal per leerling (E4:E15) met SOM`, fout, tip));
   const L={COUNT:"Aantal deelnemers",AVERAGE:"Gemiddelde",MAX:"Beste score",MIN:"Slechtste score"};
   for(const [row,fn] of p.stats){ let bad=null; for(const c of p.cols){ const it=funcCheck(D,c+row,fn,`${c}4:${c}15`,""); if(!it.ok){ bad=it; break; } }
     res.push(item(!bad, `${L[fn]} (rij ${row}) voor elke kolom B tot E`, bad? bad.t.replace(/^: [^–]*– /,"") : "", bad? bad.tip : "")); }
   const nd=p.cols.filter(c=>fmtInfo(sty(D,c+p.dec1row).fmt).dec!==1); res.push(item(!nd.length, "Het gemiddelde met 1 cijfer na de komma", `nog niet bij ${nd.map(c=>c+p.dec1row).join(", ")}`, "Meer/Minder decimalen.", 1));
   return res; },
 OPZ1(M,p){ return lookCheck(M,p); }, OPZ2(M,p){ const r=lookCheck(M,p); const D=W(M,p.sheet); if(D){ const nc=range(p.center).filter(x=>sty(D,x).h!=="center"); r.push(item(!nc.length,"Het aantal leden staat gecentreerd",`niet bij ${nc.slice(0,3).join(", ")}…`,"Selecteer E4:E15 › Centreren.",1)); } return r; }, OPZ3(M,p){ return lookCheck(M,p); },
 KOP1(M,p){ const D=W(M,p.sheet); if(!D) return missing(p.sheet); const res=[];
   const where=range("A10:A30").find(r=>norm(txt(D,r))===norm(p.first));
   res.push(item(where==="A15" && norm(txt(D,"A16")).length>0, `De gegevens van Blad2 staan vanaf ${p.at}`, where? `'${p.first}' staat in ${where}` : "niet gevonden", "Klik op A15 voor je plakt."));
   const h=sty(D,"A3"), diff=range(p.head).filter(r=>{ const s=sty(D,r); return s.font.b!==h.font.b || s.font.color!==h.font.color || s.fill!==h.fill; });
   res.push(item(!diff.length, `${p.head} heeft dezelfde opmaak als de kopjes in rij 3`, `anders bij ${diff.join(", ")}`, "Klik op A3 › Opmaak kopiëren/plakken (borsteltje) › sleep over A15:B15."));
   const nb=range(p.bold).filter(r=>!sty(D,r).font.b); res.push(item(!nb.length, `${p.bold} is vet`, `niet vet: ${nb.join(", ")}`, "Selecteer A16:A20 › Vet."));
   res.push(item(!M.sheet(p.gone), `${p.gone} is verwijderd`, "het staat er nog", "Rechtermuisknop op de tab › Verwijderen.")); return res; },
 KOP2(M,p,V){ return sortCheck(M,p,V); }, KOP3(M,p,V){ const res=sortCheck(M,p,V); const P=W(M,p.podium), D=W(M,p.sheet);
   if(!P) return res.concat(missing(p.podium));
   const top=[]; for(let r=4;r<=8;r++) top.push([txt(D,"A"+r), cell(D,"B"+r).v]);
   const okC = top.every((t,i)=>same(txt(P,"A"+(4+i)),t[0]) && cell(P,"B"+(4+i)).v===t[1]);
   res.push(item(okC, "Podium: de top 5 (naam en score) staat vanaf A4", "de namen of scores kloppen niet (sorteer eerst, kopieer dan A4:B8)", "Sorteer eerst, kopieer daarna de eerste 5 rijen (A4:B8) en plak op Podium in A4."));
   const h=sty(D,"A3"), diff=["A3","B3"].filter(r=>{ const s=sty(P,r); return s.font.b!==h.font.b || s.fill!==h.fill; });
   res.push(item(!diff.length, "Podium: de kopjes hebben dezelfde opmaak", `anders bij ${diff.join(", ")}`, "Opmaak kopiëren/plakken vanaf de kopjes op Highscores.")); return res; },
 GRA1(M,p){ return chartMake(M,p); }, GRA2(M,p){ return chartMake(M,p); }, GRA3(M,p){ return chartMake(M,p); },
 GRO1(M,p,V){ const C=allCharts(M); if(!C.length) return [item(false,"Er werd geen grafiek gevonden","","")]; const i=chartInfo(C[0]), s=i.ser[0]||{dPt:[],lbl:{idx:[]}}, res=[];
   const D=W(M,"Scores"), vals=D? range("B4:B11").map(r=>+cell(D,r).v) : [], top=vals.indexOf(Math.max(...vals));
   res.push(item(styleChanged(M,i), "Een andere grafiekstijl of andere kleuren", "", "Grafiekontwerp › kies een stijl, of Kleuren wijzigen."));
   res.push(item(i.plotPic, "Een afbeelding in het tekengebied", i.spacePic? "de afbeelding staat in het grafiekgebied" : "geen afbeelding gevonden", "Rechtermuisknop op de ruimte rond de kolommen (tekengebied), niet op de rand van de grafiek."));
   res.push(item(s.dPt.length===1 && s.dPt[0]===top, "De hoogste kolom heeft een andere kleur", s.dPt.length? (s.dPt.includes(top)? "meerdere kolommen kregen een eigen kleur" : "een andere kolom kreeg een eigen kleur") : "geen kolom met een eigen kleur", "Klik één keer op een kolom en daarna nog eens op de hoogste: nu is enkel die geselecteerd."));
   const lb=s.lbl; res.push(item(!lb.all && lb.idx.length===1 && lb.idx[0]===top, "Enkel de hoogste kolom heeft een gegevenslabel", lb.all||lb.idx.length>1? "meerdere kolommen hebben een label" : lb.idx.length? "het label staat bij een andere kolom" : "geen gegevenslabel", "Selecteer enkel de hoogste kolom (twee keer klikken) › rechtermuisknop › Gegevenslabel toevoegen."));
   return res; },
 GRO2(M,p){ const C=allCharts(M); if(!C.length) return [item(false,"Er werd geen grafiek gevonden","","")]; const i=chartInfo(C[0]), s=i.ser[0]||{lbl:{idx:[]}}, res=[];
   const D=W(M,"Etappes"), vals=D? range("B4:B13").map(r=>+cell(D,r).v) : [], hi=vals.indexOf(Math.max(...vals)), lo=vals.indexOf(Math.min(...vals));
   res.push(item(i.major===p.major, `Verticale as: primaire eenheid ${p.major}`, i.major? `nu ${i.major}` : "nog automatisch", "Dubbelklik op de verticale as › Asopties › Eenheden › Primair."));
   res.push(item(i.plotFill||i.plotPic, "Het tekengebied heeft een opvulkleur", i.spacePic? "de kleur staat op het hele grafiekgebied" : "", "Rechtermuisknop op de ruimte rond de lijn › Tekengebied opmaken › Effen opvulling."));
   res.push(item(i.titleFmt, "De titel is vet en groter (minstens 15 pt)", "", "Klik op de titel › Start › Vet en tekengrootte 18."));
   const ids=[...s.lbl.idx].sort((a,b)=>a-b), want=[hi,lo].sort((a,b)=>a-b);
   res.push(item(!s.lbl.all && ids.length===2 && ids[0]===want[0] && ids[1]===want[1], "Enkel het hoogste en het laagste punt hebben een gegevenslabel", s.lbl.all||ids.length>2? "te veel punten hebben een label" : ids.length? "niet bij de juiste punten" : "geen labels gevonden", "Klik op de lijn, dan nog eens op één punt › Gegevenslabel toevoegen."));
   return res; },
 GRO3(M,p){ const C=allCharts(M); if(!C.length) return [item(false,"Er werd geen grafiek gevonden","","")]; const i=chartInfo(C[0]), s=i.ser[0]||{dPt:[],expl:[],lbl:{idx:[]}}, res=[];
   const D=W(M,"Medailles"), vals=D? range("B4:B9").map(r=>+cell(D,r).v) : [], top=vals.indexOf(Math.max(...vals));
   res.push(item(s.expl.length===1 && s.expl[0]===top, "Het grootste stuk is naar buiten geschoven", s.expl.includes("alle")? "alle stukken zijn uit elkaar geschoven" : s.expl.length? "een ander stuk is verschoven" : "geen stuk verschoven", "Klik op de cirkel, dan nog eens op het grootste stuk, en sleep het naar buiten."));
   res.push(item(s.dPt.includes(top), "Het grootste stuk heeft een andere kleur", "", "Selecteer enkel dat stuk › Opvulling."));
   res.push(item(i.legend==="b", "De legenda staat onderaan", i.legend? "staat nog niet onderaan" : "geen legenda", "Grafiekelementen › Legenda › Onder."));
   res.push(item(s.lbl.all, "Alle stukken hebben een gegevenslabel", "", "Grafiekelementen › vink Gegevenslabels aan."));
   res.push(item(!i.title && i.autoDel, "De titel is verwijderd", i.title? `er staat nog '${i.title}'` : "", "Klik op de titel › Delete.")); return res; },
 VOE1(M,p){ return footCheck(M,p); }, VOE2(M,p){ return footCheck(M,p); }, VOE3(M,p){ return footCheck(M,p); }
};
function sheetsCheck(M,p){ const res=[], names=M.sheets.map(s=>s.name);
  res.push(item(names.length===p.names.length && p.names.every((n,i)=>same(names[i],n)), `Werkbladen in deze volgorde: ${p.names.join(", ")}`, `nu: ${names.join(", ")}`, "Dubbelklik op een tab om de naam te wijzigen. Sleep een tab om de volgorde te veranderen."));
  for(const g of p.gone) res.push(item(!M.sheet(g), `${g} is verwijderd`, "het staat er nog", "Rechtermuisknop op de tab › Verwijderen."));
  if(p.data){ const D=W(M,p.data); res.push(item(!!D && txt(D,"A4")!=="", `De gegevens staan nog op ${p.data}`, "niet gevonden", "Hernoem het blad, maak geen nieuw blad.")); }
  if(p.tab){ const D=W(M,p.tab); res.push(item(!!D && D.tab, `${p.tab} heeft een tabkleur`, "", "Rechtermuisknop op de tab › Tabkleur.")); }
  if(p.copy){ const A=W(M,p.copy[0]), Bb=W(M,p.copy[1]);
    const ok=A&&Bb&&range("A3:D3").every(r=>txt(A,r)===txt(Bb,r)) && txt(A,"A4")===txt(Bb,"A4") && sty(Bb,"A3").font.b===sty(A,"A3").font.b && sty(Bb,"A3").fill===sty(A,"A3").fill;
    res.push(item(!!ok, `${p.copy[1]} is een kopie van ${p.copy[0]} (met opmaak)`, Bb? "de inhoud of opmaak is anders" : "", "Gebruik Verplaatsen of kopiëren met het vinkje Kopie maken, nadat je Week 1 hebt opgemaakt."));
    if(Bb) res.push(item(norm(txt(Bb,"A1")).includes(p.a1), `Op ${p.copy[1]} staat in A1 de titel met '${p.a1}'`, `gevonden: '${txt(Bb,"A1")}'`, "Typ in A1 van Week 2 de nieuwe titel.", 1)); }
  return res; }
function titleCheck(M,p){ const D=W(M,p.sheet); if(!D) return missing(p.sheet); const res=[];
  const m=D.merges.find(x=>x.startsWith("A1:")); res.push(item(m===p.merge, `Titel samengevoegd over ${p.merge}`, m? `samengevoegd over ${m}` : "niet samengevoegd", `Selecteer ${p.merge} › Samenvoegen en centreren.`));
  const s=sty(D,"A1"); res.push(item(s.h==="center"||s.h==="centerContinuous", "De titel staat gecentreerd", "", "Gebruik Samenvoegen en centreren.", 1));
  if(p.minsz) res.push(item(s.font.sz>=p.minsz, `Titel minstens ${p.minsz} pt`, `nu ${s.font.sz} pt`, "Start › tekengrootte."));
  if(p.sz) res.push(item(s.font.sz===p.sz, `Titel ${p.sz} pt`, `nu ${s.font.sz} pt`, "Start › tekengrootte."));
  if(p.fill) res.push(item(!!s.fill, "De titel heeft een opvulkleur", "", "Start › Opvulkleur (verfemmertje)."));
  if(p.box){ const e=edges(p.merge); const ok=e.cs.every(r=>{ const [c]=splitRef(r); return hasEdge(D,r,"top")&&hasEdge(D,r,"bottom")&&(c!==e.c1||hasEdge(D,r,"left"))&&(c!==e.c2||hasEdge(D,r,"right")); });
    res.push(item(ok, "Een rand rondom de titel", "", "Selecteer de titel › Randen › Kaderrand.")); }
  if(p.font) res.push(item(s.font.name && !/^(calibri|aptos)/i.test(s.font.name), "Een ander lettertype voor de titel", `nu ${s.font.name}`, "Start › kies een ander lettertype."));
  if(p.color) res.push(item(isColor(s.font.color), "De titel heeft een tekstkleur", "", "Start › Tekstkleur."));
  if(p.italic) res.push(item(sty(D,p.italic).font.i, `De ondertitel in ${p.italic} staat cursief`, "", "Klik op A2 › Cursief (I).", 1));
  if(p.src){ const S=W(M,p.src); if(S){ const a=sty(S,"A1");
    const diff=[]; if(a.font.sz!==s.font.sz) diff.push(`grootte ${s.font.sz} in plaats van ${a.font.sz}`); if(a.font.b!==s.font.b) diff.push("vet"); if(a.font.color!==s.font.color) diff.push("tekstkleur"); if(a.fill!==s.fill) diff.push("opvulkleur");
    res.push(item(!diff.length, `De titel heeft dezelfde opmaak als op ${p.src}`, `anders: ${diff.join(", ")}`, "Klik op de titel van Resultaten › Opmaak kopiëren/plakken › klik op A1 van Analyse.")); } }
  return res; }
function colCheck(M,p){ const D=W(M,p.sheet); if(!D) return missing(p.sheet); const res=[];
  if(p.wrap){ const nw=range(p.wrap).filter(r=>!sty(D,r).wrap); res.push(item(!nw.length, `Tekstterugloop op de kopjes ${p.wrap}`, `ontbreekt bij ${nw.join(", ")}`, "Selecteer de kopjes › Start › Terugloop.")); }
  if(p.narrow){ const wide=p.narrow.filter(c=>colW(D,c)>p.maxw+0.75); res.push(item(!wide.length, `Kolommen ${p.narrow.join(", ")} zijn smal (maximaal ${p.maxw})`, `te breed: ${wide.map(c=>c+" ("+Math.round(colW(D,c)-0.71)+")").join(", ")}`, "Met tekstterugloop mag de kolom smaller: sleep de rand of Opmaak › Kolombreedte.")); }
  if(p.exact) for(const [c,w] of Object.entries(p.exact)){ const got=colW(D,c); res.push(item(got>=w-0.1 && got<=w+0.8, `Kolom ${c} is precies ${w} breed`, `nu ${String(Math.round((got-0.71)*10)/10).replace(".",",")}`, `Rechtermuisknop op kolomkop ${c} › Kolombreedte › ${w}.`)); }
  if(p.vcenter){ const nv=range(p.vcenter).filter(r=>sty(D,r).v!=="center"||sty(D,r).h!=="center"); res.push(item(!nv.length, `De kopjes ${p.vcenter} staan horizontaal én verticaal gecentreerd`, `niet bij ${nv.join(", ")}`, "Start › Centreren én Midden uitlijnen.")); }
  return res; }
function fmtCheck(M,p){ const D=W(M,p.sheet); if(!D) return missing(p.sheet); const res=[];
  const each = (rr, test) => range(rr).filter(r=>{ const c=cell(D,r); return c.v!==null && !test(fmtInfo(sty(D,r).fmt), sty(D,r).fmt, c); });
  for(const rr of p.eur||[]){ const b=each(rr,f=>f.eur&&f.dec===2); res.push(item(!b.length, `${rr}: valuta (€) met 2 cijfers na de komma`, `nog niet bij ${b.slice(0,3).join(", ")}`, "Start › groep Getal › Valuta.")); }
  for(const rr of p.pct0||[]){ const b=each(rr,f=>f.pct&&f.dec===0); res.push(item(!b.length, `${rr}: procent zonder decimalen`, `nog niet bij ${b.slice(0,3).join(", ")}`, "Klik op % en eventueel Minder decimalen.")); }
  for(const rr of p.pct1||[]){ const b=each(rr,f=>f.pct&&f.dec===1); res.push(item(!b.length, `${rr}: procent met 1 cijfer na de komma`, `nog niet bij ${b.slice(0,3).join(", ")}`, "Klik op % en daarna één keer op Meer decimalen.")); }
  for(const rr of p.dec2||[]){ const b=each(rr,f=>!f.pct&&f.dec===2); res.push(item(!b.length, `${rr}: 2 cijfers na de komma`, "", "Meer/Minder decimalen.")); }
  for(const rr of p.dec1||[]){ const b=each(rr,f=>!f.pct&&f.dec===1); res.push(item(!b.length, `${rr}: 1 cijfer na de komma`, `nog niet bij ${b.slice(0,3).join(", ")}`, "Meer/Minder decimalen.")); }
  for(const [rr,u] of Object.entries(p.unit||{})){ const dec=(p.unitdec||{})[rr]||0;
    const typed=range(rr).filter(r=>typeof cell(D,r).v==="string"); const b=each(rr,(f,code)=>new RegExp('"\\s*'+u+'\\s*"|\\\\'+u.split("").join("\\\\")).test(code) && (f.dec===dec));
    res.push(item(!b.length && !typed.length, `${rr}: aangepaste notatie die eindigt op ' ${u}'${dec? " (1 cijfer na de komma)":""}`, typed.length? `in ${typed[0]} is de eenheid getypt: dan is het geen getal meer` : `nog niet bij ${b.slice(0,3).join(", ")}`, `Celeigenschappen › Aangepast › ${dec? '0,0" '+u+'"' : '0" '+u+'"'}`)); }
  for(const rr of p.red||[]){ const b=each(rr,f=>f.red&&f.dec===2); res.push(item(!b.length, `${rr}: negatieve bedragen automatisch rood`, `nog niet bij ${b.slice(0,3).join(", ")}`, "Celeigenschappen › Valuta › Negatieve getallen: kies de rode.")); }
  for(const rr of p.thou||[]){ const b=each(rr,f=>f.thou&&f.dec===0&&!f.eur); res.push(item(!b.length, `${rr}: scheidingsteken voor duizendtallen, geen decimalen`, `nog niet bij ${b.slice(0,3).join(", ")}`, "Celeigenschappen › Getal › 0 decimalen › vink Scheidingsteken voor duizendtallen aan.")); }
  return res; }
function lookCheck(M,p){ const D=W(M,p.sheet); if(!D) return missing(p.sheet); if(!W(M,p.src)) return missing(p.src); const res=[];
  const lab={2:"de tweede kolom",3:"de derde kolom",4:"de vierde kolom"};
  for(const [col,idx] of Object.entries(p.cols)){ let bad=null;
    for(let r=p.rows[0];r<=p.rows[1]&&!bad;r++){ const x=lookupCheck(D,col+r,p,idx,p.key+r); if(!x.ok) bad=x; }
    res.push(item(!bad, `Kolom ${col} (${txt(D,col+"3")||"opzoeken"}): VERT.ZOEKEN met kolomnummer ${idx}${p.exact? " en ONWAAR":" en WAAR"}`, bad? bad.fout : "", bad? bad.tip : "")); }
  return res; }
function sortCheck(M,p,V){ const D=W(M,p.sheet); if(!D) return missing(p.sheet); const res=[];
  const {cs,c1,r1,c2,r2}=edges(p.table); const rows=[]; for(let r=r1;r<=r2;r++){ const row=[]; for(let c=c1;c<=c2;c++){ const v=cell(D,colName(c)+r).v; row.push(typeof v==="number"? Math.round(v*100)/100 : String(v??"").trim()); } rows.push(row); }
  const head = txt(D,"A3"); res.push(item(head && !/^\d+$/.test(head) && rows.every(r=>String(r[0])!==head), "De kopjes staan nog in rij 3", "de kopjes zijn mee gesorteerd", "Vink 'Mijn gegevens bevatten kopteksten' aan.", 1));
  const key=r=>r.map(x=>String(x).toLowerCase()).join("|"), orig=(V&&V.rows)||null;
  if(orig){ const intact = JSON.stringify(rows.map(key).sort())===JSON.stringify(orig.map(r=>r.map(x=>typeof x==="number"? Math.round(x*100)/100 : String(x)).map(x=>String(x).toLowerCase()).join("|")).sort());
    res.push(item(intact, "Elke rij bleef bij elkaar", "de rijen zijn door elkaar geraakt", "Sorteer altijd de hele tabel: klik in één cel en gebruik Gegevens › Sorteren, selecteer nooit één kolom.", 1)); }
  const ci=p.keys.map(k=>colNum(k)-c1);
  const cmp=(a,b)=>{ for(const i of ci){ const x=a[i], y=b[i]; const d= typeof x==="number"&&typeof y==="number"? x-y : String(x).localeCompare(String(y),"nl",{sensitivity:"base"}); if(d) return d; } return 0; };
  const sorted = rows.every((r,i)=>!i || (p.asc? cmp(rows[i-1],r)<=0 : cmp(rows[i-1],r)>=0));
  res.push(item(sorted, p.asc? `Gesorteerd van A naar Z op ${p.keys.map(k=>txt(D,k+"3")).join(", daarna op ")}` : `Gesorteerd van groot naar klein op ${txt(D,p.keys[0]+"3")}`, "nog niet (volledig) gesorteerd", p.keys.length>1? "Gegevens › Sorteren › eerste niveau Achternaam, Niveau toevoegen › Voornaam." : "Gegevens › Sorteren › Volgorde: van groot naar klein."));
  return res; }
function chartMake(M,p){ const C=allCharts(M); if(!C.length) return [item(false,"Er werd geen grafiek gevonden","","Selecteer de gegevens (met de kopjes) › Invoegen › kies de grafiek.")];
  const c=C[0], i=chartInfo(c), res=[], tn={bar:"kolomgrafiek",line:"lijngrafiek",pie:"cirkeldiagram"}[p.type];
  const okT = p.type==="bar"? (i.type==="barChart" && i.barDir==="col") : p.type==="line"? i.type==="lineChart" : (i.type==="pieChart");
  res.push(item(okT, `Het is een ${tn}`, `gevonden: ${({barChart: i.barDir==="bar"?"staafdiagram (liggend)":"kolomgrafiek",bar3DChart:"3D-grafiek",lineChart:"lijngrafiek",line3DChart:"3D-lijngrafiek",pieChart:"cirkeldiagram",pie3DChart:"3D-cirkeldiagram",doughnutChart:"ringdiagram"})[i.type]||"een andere grafiek"}`, `Klik op de grafiek › Grafiekontwerp › Ander grafiektype › ${tn}.`));
  const s=i.ser[0]||{}; const okD = i.ser.length===1 && refNorm(s.val).endsWith(refNorm(p.val)) && refNorm(s.cat).endsWith(refNorm(p.cat));
  res.push(item(okD, `De grafiek toont de juiste gegevens (${p.cat.split("!")[1]} en ${p.val.split("!")[1]})`, `gevonden: ${i.ser.map(x=>(x.val||"?").replace(/\$/g,"")).join(", ")||"geen gegevens"}`, "Selecteer enkel de kolommen die gevraagd zijn, met hun kopjes."));
  res.push(item(c.sheet.kind==="cs" && same(c.sheet.name,p.sheetname), `De grafiek staat op een eigen grafiekblad '${p.sheetname}'`, c.sheet.kind==="cs"? `het blad heet '${c.sheet.name}'` : `ze staat als object op '${c.sheet.name}'`, "Grafiekontwerp › Grafiek verplaatsen › Nieuw blad en typ de naam."));
  res.push(item(same(i.title,p.title), `Titel: '${p.title}'`, i.title? `gevonden: '${i.title}'` : "geen titel", "Klik op de titel en typ de nieuwe titel."));
  if(p.axes) res.push(item(same(i.catTitle,p.axes[0]) && same(i.valTitle,p.axes[1]), `Astitels: '${p.axes[0]}' en '${p.axes[1]}'`, `gevonden: '${i.catTitle||"geen"}' en '${i.valTitle||"geen"}'`, "Plusteken Grafiekelementen › Astitels."));
  if(p.labels) res.push(item(s.lbl && s.lbl.all, "Gegevenslabels bij alle punten", "", "Grafiekelementen › Gegevenslabels."));
  if(p.percent) res.push(item(s.lbl && s.lbl.pct, "Gegevenslabels in procent", s.lbl&&s.lbl.all? "de labels tonen nog geen percentage" : "geen gegevenslabels", "Gegevenslabels › Meer opties › vink Percentage aan."));
  return res; }
function footCheck(M,p){ const res=[];
  if(p.names){ const names=M.sheets.map(s=>s.name); res.push(item(names.length===1 && same(names[0],p.names[0]), `Enkel het werkblad '${p.names[0]}'`, `nu: ${names.join(", ")}`, "Hernoem Blad1 en verwijder de andere bladen.")); }
  for(const n of p.sheets){ const D=W(M,n); if(!D){ res.push(...missing(n)); continue; }
    const sec=footerParts(D.footer), pre=p.sheets.length>1? n+": " : "";
    if(!D.footer.trim()){ res.push(item(false, `${pre}voettekst`, "er is geen voettekst", "Invoegen › Koptekst en voettekst › Naar voettekst.")); continue; }
    const L=plainHF(sec.L);
    res.push(item(p.L==="digit"? /\d/.test(L) : norm(L).includes(p.L), `${pre}links ${p.L==="digit"? "je klas en nummer" : "'"+p.L[0].toUpperCase()+p.L.slice(1)+"'"}`, L? `gevonden: '${L}'` : "links is leeg", "Klik in het linkervak van de voettekst en typ de tekst."));
    res.push(item(/&D/.test(sec.C), `${pre}midden de datum (automatisch)`, /\d/.test(plainHF(sec.C))? "de datum is getypt" : "geen automatische datum", "Klik in het middelste vak › knop Huidige datum."));
    if(p.R==="&P") res.push(item(/&P/.test(sec.R), `${pre}rechts het paginanummer (automatisch)`, /\d/.test(plainHF(sec.R))? "het nummer is getypt" : "", "Klik in het rechtervak › knop Paginanummer."));
    if(p.R==="&N") res.push(item(/&N/.test(sec.R), `${pre}rechts het aantal pagina's (automatisch)`, /&P/.test(sec.R)? "dat is het paginanummer, niet het aantal pagina's" : "", "Knop Aantal pagina's."));
    if(p.R==="&P&N") res.push(item(/&P/.test(sec.R) && /&N/.test(sec.R) && /van/i.test(sec.R), `${pre}rechts 'Pagina x van y'`, `gevonden: '${sec.R.replace(/&\d+|&"[^"]*"/g,"").replace(/&P/,"[pagina]").replace(/&N/,"[aantal]")}'`, "Typ Pagina, knop Paginanummer, typ van, knop Aantal pagina's."));
    res.push(item(fontOk9(sec), `${pre}de voettekst is 9 pt`, "", "Selecteer de tekst in elk vak (ook &[Datum]) › tekengrootte 9.", 1));
    if(p.header) res.push(item(/&A/.test(footerParts(D.header).C), `${pre}koptekst midden: de bladnaam`, "", "Ga naar de koptekst › middelste vak › knop Bladnaam.", 1));
    if(p.landscape) res.push(item(D.orient==="landscape", `${pre}afdrukstand liggend`, "", "Pagina-indeling › Afdrukstand › Liggend."));
  }
  return res; }

/* =====================================================================  POWERPOINT  */
function pmodel(F){
  const pp="ppt/presentation.xml", pd=xml(F[pp]), pr=rels(F,pp);
  const slides = all(pd,"sldId").map(s=>pr[rid(s)]).filter(Boolean);
  const sz=all(pd,"sldSz")[0], W_= +at(sz,"cx"), H_= +at(sz,"cy");
  const masterPath = Object.values(pr).find(x=>typeof x==="string" && /slideMasters\//.test(x));
  const themes = Object.keys(F).filter(k=>/^ppt\/theme\/theme\d+\.xml$/.test(k));
  const mr = masterPath? rels(F, masterPath) : {}; const themePath = Object.values(mr).find(x=>typeof x==="string" && /theme\//.test(x)) || themes[0];
  const theme = themePath? at(xml(F[themePath]).documentElement,"name")||"" : "";
  const masterBg = masterPath? kid(kid(xml(F[masterPath]).documentElement,"cSld"),"bg") : null;
  const S = slides.map((path,i)=>slideInfo(F,path,i,slides));
  return { F, slides:S, w:W_, h:H_, theme, masterBg, paths:slides };
}
function shapeList(el, out, grp){
  for(const c of el.children){ const n=c.localName;
    if(n==="sp"||n==="pic"||n==="cxnSp"||n==="graphicFrame"){ out.push(shapeInfo(c, grp)); }
    else if(n==="grpSp"){ const g=shapeInfo(c, grp); g.kind="grp"; g.kids=[]; out.push(g); shapeList(c, g.kids, g); out.push(...g.kids.map(k=>({...k, inGroup:g.id}))); }
    else if(n==="AlternateContent"){ const ch=kid(c,"Choice")||kid(c,"Fallback"); if(ch) shapeList(ch, out, grp); }
  } }
function shapeInfo(e, grp){
  const nv=[...e.children].find(c=>/^nv/.test(c.localName)), cnv=kid(nv,"cNvPr"), ph=all(nv,"ph")[0];
  const sp=kid(e,"spPr")||kid(e,"grpSpPr"), xf=kid(sp,"xfrm")||kid(e,"xfrm"), off=kid(xf,"off"), ext=kid(xf,"ext");
  const geom=at(kid(sp,"prstGeom"),"prst")||"";
  const tb=kid(e,"txBody");
  const paras = tb? kids(tb,"p").map(p=>{ const pPr=kid(p,"pPr"); const runs=kids(p,"r").map(r=>({t:all(r,"t").map(x=>x.textContent).join(""), rPr:kid(r,"rPr")}));
    return { text: runs.map(r=>r.t).join(""), lvl:+(at(pPr,"lvl")||0), algn:at(pPr,"algn")||"", buNone:!!kid(pPr,"buNone"), buChar:at(kid(pPr,"buChar"),"char"), buAuto:!!kid(pPr,"buAutoNum"), buBlip:!!kid(pPr,"buBlip"), runs }; }) : [];
  return { el:e, kind:e.localName==="pic"? "pic" : e.localName==="sp"? "sp" : e.localName, id:at(cnv,"id"), name:at(cnv,"name")||"", ph: ph? (at(ph,"type")||"body") : "", phIdx: ph? at(ph,"idx") : null,
    geom, x:+at(off,"x")||0, y:+at(off,"y")||0, cx:+at(ext,"cx")||0, cy:+at(ext,"cy")||0, fill: !!(kid(sp,"solidFill")||kid(sp,"gradFill")||kid(sp,"blipFill")||kid(sp,"pattFill")) || !!kid(kid(e,"style"),"fillRef"),
    text: paras.map(p=>p.text).join("\n").trim(), paras, bodyPr: kid(tb,"bodyPr"), hlink: kid(cnv,"hlinkClick"), isVideo: !!all(e,"videoFile").length || !!all(e,"media").length, grp };
}
function slideInfo(F, path, i, all_){
  const d=xml(F[path]), r=rels(F,path), root=d.documentElement, csld=kid(root,"cSld"), tree=kid(csld,"spTree");
  const shapes=[]; shapeList(tree, shapes, null);
  const layoutPath = Object.values(r).find(x=>typeof x==="string" && /slideLayouts\//.test(x));
  const ld = layoutPath? xml(F[layoutPath]).documentElement : null;
  const tr = [...all(root,"transition")][0] || null;
  const trKind = tr? ([...tr.children].map(c=>c.localName)[0] || "none") : "";
  const timing = kid(root,"timing");
  const anims = timing? all(timing,"cTn").filter(c=>at(c,"presetClass")).map(c=>({ cls:at(c,"presetClass"), id:+at(c,"presetID"), node:at(c,"nodeType"), spid: at(all(c,"spTgt")[0],"spid"),
     scale: (()=>{ const by=all(c,"by")[0]; return by? +at(by,"x") : 0; })() })) : [];
  const title = shapes.find(s=>s.ph==="title"||s.ph==="ctrTitle");
  const linkTarget = h => { if(!h) return null; const id=rid(h), act=at(h,"action")||""; const t=id? r[id] : null;
    if(t && t.ext) return {url:t.ext}; if(typeof t==="string" && /slides\/slide\d+\.xml$/.test(t)) return {slide: all_.indexOf(t)+1, action:act};
    const m=act.match(/jump=(\w+)/); return {jump: m? m[1] : act}; };
  shapes.forEach(s=>{ s.link=linkTarget(s.hlink); s.paras.forEach(p=>p.runs.forEach(rn=>{ rn.link=linkTarget(kid(rn.rPr,"hlinkClick")); })); });
  return { i:i+1, path, doc:d, root, rels:r, shapes, layout: ld? (at(ld,"type")||"cust") : "", layoutBg: ld? kid(kid(ld,"cSld"),"bg") : null, bg: kid(csld,"bg"),
    showMasterSp: at(root,"showMasterSp")!=="0", tr, trKind, trDur: tr? +(atL(tr,"dur")||0) || ({fast:500,med:750,slow:1000})[at(tr,"spd")||"fast"] : 0, advTm: tr? +(at(tr,"advTm")||0) : 0,
    anims, title: title? title.text : "" };
}
const isOfficeTheme = n => /^(office|kantoor)[\s-]*(theme|thema)?$/i.test(String(n).trim()) || !n;
const LAYOUT = {blank:"Leeg", titleOnly:"Alleen titel", obj:"Titel en object", twoObj:"Twee inhoudsblokken", title:"Titeldia"};
const effBg = (P, s) => s.bg || s.layoutBg || P.masterBg;
function wordartInfo(sh){
  const rprs = sh.paras.flatMap(p=>p.runs.map(r=>r.rPr)).filter(Boolean);
  const isWA = rprs.some(r=>{ const ln=kid(r,"ln"); return (ln && !kid(ln,"noFill")) || !!kid(r,"gradFill") || (at(r,"cap")==="none" && at(r,"spc")==="0"); });
  const eff=new Set();
  for(const r of rprs){ const L=kid(r,"effectLst"); if(L) for(const c of L.children) eff.add(({outerShdw:"schaduw",innerShdw:"schaduw",prstShdw:"schaduw",glow:"gloed",reflection:"weerspiegeling",softEdge:"zachte randen"})[c.localName]||c.localName);
    if(kid(r,"sp3d")||kid(r,"scene3d")) eff.add("3D"); }
  const warp=kid(sh.bodyPr,"prstTxWarp"); if(warp && at(warp,"prst")!=="textNoShape") eff.add("transformeren");
  if(kid(sh.bodyPr,"scene3d")||kid(sh.bodyPr,"sp3d")) eff.add("3D");
  return { isWA, eff:[...eff] };
}
const CALLOUT = /callout|Callout|cloud/i;
const P_ = {
 ONT1(P,p,V){ const s=P.slides[0], res=[themeItem(P)];
   res.push(item(P.slides.length===p.count, `De presentatie heeft ${p.count} dia's`, `nu ${P.slides.length}`, "Voeg één nieuwe lege dia toe en zet ze vooraan."));
   res.push(item(s.layout==="blank", "Dia 1 heeft de indeling Leeg", `dia 1 heeft de indeling ${LAYOUT[s.layout]||s.layout}`, "Nieuwe dia › Leeg, en sleep die dia naar boven."));
   const bf=s.bg && all(s.bg,"blipFill")[0]; res.push(item(!!bf, "Dia 1 heeft een afbeelding als achtergrond", s.shapes.some(x=>x.kind==="pic")? "de afbeelding is ingevoegd als foto, niet als achtergrond" : "", "Rechtermuisknop op de dia › Achtergrond opmaken › Opvulling met figuur."));
   const am=bf && all(bf,"alphaModFix")[0], tr=am? 100-(+at(am,"amt"))/1000 : 0;
   res.push(item(tr>=p.alpha[0] && tr<=p.alpha[1], `De achtergrond is doorzichtig (tussen ${p.alpha[0]}% en ${p.alpha[1]}%)`, bf? `doorzichtigheid nu ${Math.round(tr)}%` : "", "Achtergrond opmaken › schuif Doorzichtigheid."));
   const allBg = P.slides.slice(1).every(x=>x.bg && all(x.bg,"blipFill").length); res.push(item(!allBg, "De achtergrond staat enkel op dia 1", "ze staat op alle dia's", "Klik niet op Op alles toepassen. Zet de andere dia's terug (Achtergrond herstellen).", 1));
   res.push(item(s.shapes.some(x=>norm(x.text).includes(norm(V.topic))), `Op dia 1 staat '${V.topic}'`, "", "Invoegen › Tekstvak en typ het onderwerp."));
   return res; },
 ONT2(P,p){ const res=[themeItem(P)]; const bad=P.slides.filter(s=>{ const b=effBg(P,s); return !(b && all(b,"gradFill").length); }).map(s=>s.i);
   res.push(item(!bad.length, "Alle dia's hebben een achtergrond met kleurovergang", `nog niet op dia ${bad.join(", ")}`, "Achtergrond opmaken › Opvulling met kleurovergang › Op alles toepassen.")); return res; },
 ONT3(P,p){ const res=[], r=P.w/P.h; res.push(item(Math.abs(r-16/9)<0.02, "Breedbeeld (16:9)", Math.abs(r-4/3)<0.02? "nog 4:3" : "", "Ontwerpen › Diagrootte › Breedbeeld."));
   const b=P.slides[0].bg; res.push(item(!!(b && all(b,"solidFill").length), "Dia 1 heeft een effen achtergrondkleur", "", "Achtergrond opmaken › Effen opvulling (niet Op alles toepassen)."));
   const other=P.slides.slice(1).filter(s=>s.bg && all(s.bg,"solidFill").length).length===P.slides.length-1 && P.slides.length>1;
   res.push(item(!other, "Die kleur staat enkel op dia 1", "ze staat op alle dia's", "Klik niet op Op alles toepassen.", 1));
   const s3=P.slides[p.hide-1]; res.push(item(!!s3 && !s3.showMasterSp, `Dia ${p.hide}: achtergrondafbeeldingen verborgen`, "", "Achtergrond opmaken › vink Achtergrondafbeeldingen verbergen aan."));
   return res; },
 TEK1(P,p,V){ return waCheck(P,p,V); }, TEK3(P,p,V){ return waCheck(P,p,V); },
 TEK2(P,p){ const s=P.slides[p.slide-1], res=[]; const t=s&&s.shapes.find(x=>x.ph==="title"), b=s&&s.shapes.find(x=>x.ph==="body"||(x.ph&&x.ph!=="title"&&x.paras.length>1));
   if(!t) return [item(false,`Dia ${p.slide} heeft geen titel`,"","")];
   res.push(item(t.paras.every(x=>x.algn==="ctr"), "De titel is gecentreerd", "", "Klik in de titel › Start › Centreren."));
   const rp=t.paras.flatMap(x=>x.runs).map(r=>r.rPr);
   res.push(item(rp.length && rp.every(r=>at(r,"b")==="1"), "De titel is vet", "", "Selecteer de titel › Vet."));
   res.push(item(rp.length && rp.every(r=>!!(r && (kid(r,"solidFill")||kid(r,"gradFill")))), "De titel heeft een tekstkleur", "", "Selecteer de titel › Tekstkleur."));
   res.push(item(!!b && b.paras.filter(x=>x.text).every(x=>x.algn==="ctr"), "De opsomming is gecentreerd", "", "Selecteer alle tekst van de opsomming › Centreren."));
   return res; },
 OPS1(P,p,V){ const s=P.slides[p.slide-1], res=[]; const b=s&&s.shapes.find(x=>x.ph==="body"||(x.ph&&x.ph!=="title"));
   const ps=b? b.paras.filter(x=>x.text) : []; const wrong=ps.filter(x=> (/^[a-z0-9']/.test(x.text)? x.lvl<1 : x.lvl!==0));
   res.push(item(ps.length>=6 && !wrong.length, "Details springen in onder hun hoofdpunt", wrong.length? `nog niet goed: '${wrong[0].text}'` : "", "Klik in de regel › Start › Lijstniveau verhogen (of druk op Tab vooraan de regel). Hoofdpunten (met een hoofdletter) blijven links."));
   const last=P.slides[P.slides.length-1];
   res.push(item(last.layout===p.newslide, "De laatste dia heeft de indeling Titel en object", `nu ${LAYOUT[last.layout]||last.layout}`, "Start › Nieuwe dia › Titel en object."));
   const lb=last.shapes.find(x=>x.ph && x.ph!=="title" && x.paras.some(q=>q.text));
   res.push(item(same(last.title,p.newtitle) && !!lb && lb.paras.filter(q=>q.text).length>=2, `Laatste dia: titel '${p.newtitle}' met minstens 2 bronnen`, `titel '${last.title||"leeg"}'`, "Typ de titel en twee bronnen in het vak eronder.")); return res; },
 OPS2(P,p){ const s=P.slides[p.slide-1], res=[]; const b=s&&s.shapes.find(x=>x.ph==="body"||(x.ph&&x.ph!=="title"&&x.paras.length>1)), t=s&&s.shapes.find(x=>x.ph==="title");
   res.push(item(!!t && same(t.text,p.title), `De titel van dia ${p.slide} is '${p.title}'`, t? `nu '${t.text}'` : "", "Klik in de titel en typ Inhoud."));
   const ps=b? b.paras.filter(x=>x.text) : []; res.push(item(ps.length && ps.every(x=>x.buNone), "Geen opsommingstekens", "", "Selecteer de lijst › Opsommingstekens › Geen."));
   res.push(item(ps.length && ps.every(x=>x.algn==="ctr") && !!t && t.paras.every(x=>x.algn==="ctr"), "Titel en lijst gecentreerd", "", "Selecteer titel en lijst › Centreren.")); return res; },
 OPS3(P,p){ const res=[]; const body = s => s && s.shapes.find(x=>x.ph==="body"||(x.ph&&x.ph!=="title"&&x.paras.length>1));
   const b2=body(P.slides[p.num-1]), b3=body(P.slides[p.char-1]);
   res.push(item(!!b2 && b2.paras.filter(x=>x.text).every(x=>x.buAuto), `Dia ${p.num}: genummerde lijst`, "", "Selecteer de lijst › Start › Nummering."));
   res.push(item(!!b3 && b3.paras.filter(x=>x.text).every(x=>(x.buChar && x.buChar!=="•") || x.buBlip), `Dia ${p.char}: een ander opsommingsteken`, "", "Selecteer de lijst › pijltje bij Opsommingstekens › kies een ander teken."));
   const last=P.slides[P.slides.length-1]; res.push(item(last.layout===p.newslide, "Achteraan een dia met de indeling Twee inhoudsblokken", `nu ${LAYOUT[last.layout]||last.layout}`, "Start › Nieuwe dia › Twee inhoudsblokken."));
   return res; },
 OBJ1(P,p){ const s=P.slides[p.slide-1], res=[];
   res.push(item(s.layout===p.layout, `Dia ${p.slide} heeft de indeling Alleen titel`, `nu ${LAYOUT[s.layout]||s.layout}`, "Start › Indeling › Alleen titel."));
   const ps=s.shapes.filter(x=>x.kind==="pic"); res.push(item(ps.length===p.pics, `${p.pics} afbeeldingen op dia ${p.slide}`, `nu ${ps.length}`, "Knip ze van de dia Materiaal en plak ze hier."));
   const bad=ps.filter(x=>Math.abs(x.cy-p.h*360000)>0.03*p.h*360000); res.push(item(ps.length && !bad.length, `Elke afbeelding is ${p.h} cm hoog`, bad.length? `${bad.length} afbeelding(en) hebben een andere hoogte (${(bad[0].cy/360000).toFixed(1).replace(".",",")} cm)` : "", "Afbeeldingsopmaak › Grootte › Hoogte."));
   res.push(item(!P.slides.some(x=>same(x.title,"Materiaal")), "De dia Materiaal is verwijderd", "", "Rechtermuisknop op de dia › Dia verwijderen.")); return res; },
 OBJ2(P,p){ const s=P.slides[p.slide-1], res=[];
   const cs=s.shapes.filter(x=>CALLOUT.test(x.geom)); res.push(item(cs.length>=p.callouts, `${p.callouts} tekstballonnen`, `nu ${cs.length}`, "Invoegen › Vormen › Toelichtingen."));
   const ct=cs.filter(x=>x.text.split(/\s+/).filter(Boolean).length>=2); res.push(item(ct.length>=p.callouts, "In elke tekstballon staat een kenmerk", "", "Klik in de ballon en typ een kenmerk."));
   const gs=s.shapes.filter(x=>x.kind==="grp"&&!x.inGroup).filter(g=>g.kids.some(k=>k.kind==="pic") && g.kids.some(k=>CALLOUT.test(k.geom)));
   res.push(item(gs.length>=p.groups, "Elke afbeelding is gegroepeerd met haar tekstballon", `${gs.length} groep(en) gevonden`, "Selecteer afbeelding + ballon (Ctrl) › rechtermuisknop › Groeperen.")); return res; },
 OBJ3(P,p){ const s=P.slides[p.slide-1], res=[];
   const rs=s.shapes.filter(x=>/^(rect|roundRect|snip|round)/.test(x.geom) && !x.ph && x.text); res.push(item(rs.length>=p.rects, `${p.rects} rechthoekige vormen met tekst`, `nu ${rs.length}`, "Invoegen › Vormen › Rechthoek, en typ erin."));
   const bad=rs.filter(x=>Math.abs(x.cx-p.w*360000)>0.02*p.w*360000 || Math.abs(x.cy-p.h*360000)>0.02*p.h*360000);
   res.push(item(rs.length && !bad.length, `Elke vorm is ${p.w} cm breed en ${p.h} cm hoog`, bad.length? `${bad.length} vorm(en) hebben een andere grootte` : "", "Vormopmaak › Grootte: typ de hoogte en de breedte."));
   const ys=rs.map(x=>x.y); res.push(item(rs.length>=2 && Math.max(...ys)-Math.min(...ys)<36000, "De vormen staan op dezelfde hoogte", "", "Selecteer ze › Uitlijnen › Boven uitlijnen."));
   res.push(item(rs.length && rs.every(x=>x.fill), "De vormen hebben een opvulkleur", "", "Vormopmaak › Opvulling van vorm.", 1)); return res; },
 ANI1(P,p){ return animCheck(P,p); }, ANI2(P,p){ return animCheck(P,p); }, ANI3(P,p){ return animCheck(P,p); },
 OVE1(P,p){ const res=[], k=P.slides.map(s=>s.trKind);
   const miss=P.slides.filter(s=>!s.trKind||s.trKind==="none").map(s=>s.i); res.push(item(!miss.length, "Alle dia's hebben een overgang", `geen overgang op dia ${miss.join(", ")}`, "Klik op Op alles toepassen."));
   res.push(item(new Set(k).size===1, "Overal dezelfde overgang", "", "Kies één overgang en klik op Op alles toepassen."));
   const bd=P.slides.filter(s=>Math.abs(s.trDur-p.dur)>60).map(s=>s.i); res.push(item(!bd.length, "Duur 1,30 seconden", `andere duur op dia ${bd.join(", ")}`, "Overgangen › Duur: 01,30.")); return res; },
 OVE2(P,p){ const res=[], a=P.slides[p.src-1], b=P.slides[p.morph-1];
   const pa=a&&a.shapes.find(x=>x.kind==="pic"), pb=b&&b.shapes.find(x=>x.kind==="pic");
   res.push(item(!!pb && same(a.title,b.title), `Dia ${p.morph} is een kopie van dia ${p.src}`, "", "Rechtermuisknop op dia 2 › Dia dupliceren."));
   res.push(item(!!(pa&&pb) && pb.cx>pa.cx*1.1 && (Math.abs(pb.x-pa.x)>180000||Math.abs(pb.y-pa.y)>180000), `Op dia ${p.morph} is de afbeelding groter en verplaatst`, "", "Maak de afbeelding op de kopie groter en sleep ze weg."));
   res.push(item(!!b && b.trKind==="morph", `Dia ${p.morph} heeft de overgang Morph`, b&&b.trKind? `nu: ${b.trKind}` : "", "Klik op dia 3 › Overgangen › Morph.")); return res; },
 OVE3(P,p){ const res=[];
   const nk=P.slides.filter(s=>s.trKind!==p.kind).map(s=>s.i); res.push(item(!nk.length, "Alle dia's hebben de overgang Splitsen", `nog niet op dia ${nk.join(", ")}`, "Overgangen › Splitsen › Op alles toepassen."));
   const bd=P.slides.filter(s=>Math.abs(s.trDur-p.dur)>60).map(s=>s.i); res.push(item(!bd.length, "Duur 1,30 seconden", `andere duur op dia ${bd.join(", ")}`, "Duur: 01,30."));
   const ba=P.slides.filter(s=>Math.abs(s.advTm-p.adv)>100).map(s=>s.i); res.push(item(!ba.length, "Automatisch verder na 3 seconden", `niet op dia ${ba.join(", ")}`, "Volgende dia › vink Na aan › 00:03,00.")); return res; },
 LNK1(P,p,V){ const s=P.slides[p.index-1]; const b=s&&s.shapes.find(x=>x.ph==="body"||(x.ph&&x.ph!=="title"&&x.paras.length>1)); const res=[];
   const ps=b? b.paras.filter(x=>x.text) : [];
   for(const q of ps.slice(0,p.words)){ const ln=q.runs.map(r=>r.link).find(Boolean); const tgt=ln&&ln.slide? P.slides[ln.slide-1] : null;
     res.push(item(!!tgt && same(tgt.title,q.text), `'${q.text}' linkt naar de dia ${q.text}`, ln? (tgt? `linkt naar dia ${ln.slide} (${tgt.title})` : ln.url? "linkt naar een website" : "linkt niet naar een dia") : "geen koppeling", "Selecteer het woord › Invoegen › Koppeling › Plaats in dit document.")); }
   return res; },
 LNK2(P,p){ const res=[];
   for(let i=p.back[0];i<=p.back[1];i++){ const s=P.slides[i-1]; if(!s) continue; const ok=s.shapes.some(x=>!x.ph && x.link && (x.link.slide===p.index));
     res.push(item(ok, `Dia ${i}: een vorm met een koppeling naar de indexdia`, s.shapes.some(x=>!x.ph&&x.link)? "de koppeling gaat niet naar dia 2" : "geen vorm met koppeling", "Klik op de vorm › Invoegen › Koppeling › Plaats in dit document › Inhoud.", 1.5)); }
   return res; },
 LNK3(P,p){ const res=[], s1=P.slides[0], last=P.slides[P.slides.length-1];
   const ab=s1.shapes.find(x=>/^actionButton/.test(x.geom)); res.push(item(!!ab && !!ab.link && /next/i.test(ab.link.jump||"") , "Dia 1: actieknop Volgende", ab? "de knop gaat niet naar de volgende dia" : "geen actieknop", "Invoegen › Vormen › Actieknoppen › Volgende."));
   const mi=last.shapes.find(x=>/meer info/i.test(x.text)); const ul=mi && (mi.link || mi.paras.flatMap(q=>q.runs).map(r=>r.link).find(Boolean));
   res.push(item(!!ul && !!ul.url && /^https?:\/\//i.test(ul.url), "'Meer info' linkt naar een website", ul? "dit is geen webadres" : "geen koppeling", "Selecteer Meer info › Invoegen › Koppeling › typ een adres dat begint met https://."));
   const pic=last.shapes.find(x=>x.kind==="pic"); res.push(item(!!pic && !!pic.link && (pic.link.slide===1 || /first/i.test(pic.link.jump||"")), "De afbeelding linkt naar dia 1", pic&&pic.link? "de koppeling gaat niet naar dia 1" : "", "Klik op de afbeelding › Invoegen › Koppeling › Plaats in dit document › dia 1.")); return res; }
};
function waCheck(P,p,V){ const s=P.slides[p.slide-1], res=[];
  const was=s.shapes.filter(x=>x.text && wordartInfo(x).isWA), wa=was.find(x=>norm(x.text).includes(norm(V.topic))) || was[0];
  res.push(item(!!wa && norm(wa.text).includes(norm(V.topic)), `De titel '${V.topic}' staat in WordArt`, wa? `WordArt gevonden met '${wa.text}'` : "geen WordArt gevonden (enkel gewone tekstvakken)", "Invoegen › WordArt en typ de titel."));
  const plain=s.shapes.filter(x=>x!==wa && norm(x.text)===norm(V.topic)); res.push(item(!plain.length, "Het oude tekstvak met de titel is verwijderd", "", "Klik op de rand van het oude tekstvak › Delete.", 1));
  const e=wa? wordartInfo(wa).eff : [];
  if(p.effects) res.push(item(e.length>=p.effects, `Minstens ${p.effects} teksteffecten`, e.length? `nu ${e.length}: ${e.join(", ")}` : "geen teksteffecten", "Vormopmaak › Teksteffecten › Schaduw, Gloed, Weerspiegeling of Transformeren."));
  if(p.warp) res.push(item(e.includes("transformeren"), "Teksteffect Transformeren", "", "Teksteffecten › Transformeren."));
  if(p.shadow) res.push(item(e.includes("schaduw"), "Teksteffect Schaduw", "", "Teksteffecten › Schaduw."));
  if(p.sub){ const sb=s.shapes.find(x=>x!==wa && /weetjes/i.test(x.text)); const rp=sb? sb.paras.flatMap(q=>q.runs).map(r=>r.rPr) : [];
    res.push(item(rp.length && rp.every(r=>+at(r,"sz")>=2400), "Ondertitel minstens 24 pt", "", "Tekengrootte 24 of meer."));
    res.push(item(rp.length && rp.every(r=>!!(r&&kid(r,"solidFill"))), "Ondertitel met een tekstkleur", "", "Start › Tekstkleur.", 1));
    res.push(item(!!sb && Math.abs(sb.x+sb.cx/2-P.w/2) < P.w*0.02, "De ondertitel staat horizontaal gecentreerd op de dia", "", "Vormopmaak › Uitlijnen › Horizontaal centreren.")); }
  return res; }
function animCheck(P,p){ const s=P.slides[p.slide-1], res=[]; if(!s) return [item(false,`Dia ${p.slide} niet gevonden`,"","")];
  const pics=s.shapes.filter(x=>x.kind==="pic"), title=s.shapes.find(x=>x.ph==="title"||x.ph==="ctrTitle");
  const who = k => k==="title"? (title&&title.id) : (pics[+k.slice(3)]||{}).id;
  const A=s.anims, name={emph150:"Vergroten/verkleinen (Groot)", path:"animatiepad", exit:"een eindeffect", exitfade:"eindeffect Vervagen", entr:"een ingangseffect"};
  const match = (a, kind) => kind==="emph150"? (a.cls==="emph" && a.id===6) : kind==="path"? a.cls==="path" : kind==="exit"? a.cls==="exit" : kind==="exitfade"? (a.cls==="exit" && a.id===10) : a.cls==="entr";
  res.push(item(A.length===p.seq.length, `${p.seq.length} animaties op dia ${p.slide}`, `nu ${A.length}`, "Kijk in het Animatiedeelvenster: verwijder dubbele of ontbrekende animaties."));
  p.seq.forEach(([obj,kind],i)=>{ const a=A[i], tgt=who(obj), lab=obj==="title"? "de titel" : `afbeelding ${+obj.slice(3)+1}`;
    const ok = !!a && a.spid===tgt && match(a,kind);
    res.push(item(ok, `Animatie ${i+1}: ${lab} – ${name[kind]}`, !a? "ontbreekt" : a.spid!==tgt? "staat op een ander object of in een andere volgorde" : `gevonden: ${({emph:"nadruk",entr:"ingang",exit:"eind",path:"pad"})[a.cls]||a.cls}${a.cls==="emph"&&a.id!==6?" (een ander nadrukeffect)":""}`, kind==="emph150"? "Animaties › Vergroten/verkleinen." : kind==="path"? "Animatie toevoegen › Animatiepaden." : "Animatie toevoegen › kies het effect. Herschik de volgorde in het Animatiedeelvenster.", 1.5));
    if(kind==="emph150" && a && match(a,kind)) res.push(item(a.scale>=145000, `Animatie ${i+1}: hoeveelheid Groot (150%)`, `nu ${Math.round(a.scale/1000)}%`, "Effectopties › Groot.", 1)); });
  const notAfter=(p.after||[]).filter(i=>A[i] && A[i].node!=="afterEffect").map(i=>i+1);
  res.push(item(!notAfter.length, "Begin: Na vorige", `nog niet bij animatie ${notAfter.join(", ")}`, "Klik op de animatie › Begin: Na vorige.")); return res; }
const themeItem = P => item(!isOfficeTheme(P.theme), "Een ontwerp gekozen", "nog het standaard Office-thema", "Tabblad Ontwerpen › klik op een ontwerp.");
function basisP(P){ return [item(!isOfficeTheme(P.theme), "Basis · een ontwerp gekozen", "nog het standaard Office-thema", "Tabblad Ontwerpen › klik op een ontwerp.", 1)]; }

/* ---------- algemeen ---------- */
async function check(file, ex, expectName, variantOf){
  const res=[], nm=file.name, ext=ex.ext;
  const okName = nm.toLowerCase()===expectName.toLowerCase();
  let tip = "Bewaar je bestand met precies de naam die bij de oefening staat.";
  if(/\.(xlsx|pptx)\.(xlsx|pptx)$/i.test(nm)) tip="Je typte zelf .xlsx/.pptx achter de naam: dat zet Excel/PowerPoint er al achter.";
  else if(/\(\d\)/.test(nm)) tip="Er staat (1) in de naam: je uploadt een gedownloade kopie. Bewaar het bestand zelf in je map Remediëring.";
  else if(/opgave|-v\d/i.test(nm)) tip="Je uploadt nog de opgave: bewaar eerst met de juiste naam (Opslaan als).";
  res.push(item(okName, `Bestandsnaam: ${nm}`, okName? "" : `verwacht '${expectName}'`, tip, 1));
  if(!new RegExp("\\."+ext+"$","i").test(nm)) return {res:res.concat([item(false, ext==="xlsx"? "Dit is geen Excel-bestand (.xlsx)" : "Dit is geen PowerPoint-bestand (.pptx)", "", "Bewaar als Excel-werkmap of PowerPoint-presentatie.")]), meta:{}};
  let F; try{ F=await unzip(await file.arrayBuffer()); }catch(e){ return {res:res.concat([item(false,"Ik kan dit bestand niet openen","","Is het wel bewaard als ."+ext+"?")]), meta:{}}; }
  const meta=props(F);
  const mk = meta.mark.split("|");
  if(mk.length===3 && mk[1]!==ex.id) return {res:res.concat([item(false, `Dit is de opgave van oefening ${mk[1]}, niet van ${ex.id}`, "", "Upload het bestand van deze oefening.")]), meta};
  let v = mk.length===3? +mk[2].slice(1) : -1;
  try{
    if(ext==="xlsx"){ const M=xmodel(F); if(!M.sheets.length) throw 0;
      if(v<0){ const nums=numbersIn(M); v=ex.v.findIndex(x=>x.fp.length && x.fp.every(n=>nums.has(typeof n==="number"? Math.round(n*1000)/1000 : n))); meta.noMark=true; }
      meta.variant=v; const V=ex.v[Math.max(0,v)]||{};
      const alt={WER1:"Leden",WER2:"Inschrijvingen",VOE3:"Factuur"}[ex.id];
      return {res: res.concat(X[ex.id](M, ex.p, V), basisX(M, ex.basis, alt)), meta};
    } else { const P=pmodel(F); if(!P.slides.length) throw 0;
      if(v<0){ const txtAll=P.slides.map(s=>s.shapes.map(x=>x.text).join(" ")).join(" ").toLowerCase(); v=ex.v.findIndex(x=>txtAll.includes(x.items[0].toLowerCase())); meta.noMark=true; }
      meta.variant=v; const V=ex.v[Math.max(0,v)]||ex.v[0];
      return {res: res.concat(P_[ex.id](P, ex.p, V), ex.th==="ontwerp"&&ex.id!=="ONT3"? [] : basisP(P)), meta};
    }
  }catch(e){ console.error(e); return {res:res.concat([item(false,"Er liep iets mis bij het nakijken","","Kijk na of je het juiste bestand uploadt. Lukt het niet, vraag hulp aan je leerkracht.")]), meta}; }
}
return { check, norm };
})();
