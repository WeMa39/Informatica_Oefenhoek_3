/* =====================================================================
   NAKIJKEN IN DE BROWSER (.docx) voor de Word-remediëring trimester 1.
   Er wordt niets verstuurd of bewaard. Elke controle geeft {ok, t (wat), tip, w (gewicht)}; elk onderdeel weegt samen 2.
   Basis: remediering_bibliotheek.py (W, 14/12/2026), uitgebreid met de onderdelen uit W's Word-analyse van trimester 1.
   ===================================================================== */
"use strict";
const NK = (() => {
const norm = n => String(n||"").toLowerCase().replace(/\s+/g," ").trim();
const normT = n => norm(String(n||"").replace(/[‘’´`]/g,"'").replace(/[“”]/g,'"').replace(/[‐-―]/g,"-").replace(/ /g," "));
const hkey = t => normT(t).replace(/^\d+(\.\d+)*\.?\s+/,"");   // titel zonder getypt nummer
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
const atL = (el, local) => { if(!el) return null; const x=[...el.attributes].find(a=>a.localName===local); return x? x.value : null; };
const item = (ok, t, fout, tip, w=1) => ({ok:!!ok, t: ok? t : t + (fout? " – " + fout : ""), tip: ok? "" : (tip||""), w});
const fmt = n => String(Math.round(n*10)/10).replace(".",",");
const fmt2 = n => String(Math.round(n*100)/100).replace(".",",");
const onv = el => !!el && !/^(0|false|off)$/i.test(atL(el,"val")||"1");
const anc = (el, tag) => { for(let x=el.parentElement; x; x=x.parentElement) if(x.localName===tag) return x; return null; };
const inTable = el => !!anc(el,"tbl");
const inSdt = el => !!anc(el,"sdt");
const share = (list, f) => list.length? list.filter(f).length/list.length : 0;

function props(F){
  const core=xml(F["docProps/core.xml"]), app=xml(F["docProps/app.xml"]), cus=xml(F["docProps/custom.xml"]);
  const t = (d, n) => { const e=all(d,n)[0]; return e? e.textContent.trim() : ""; };
  const mark = all(cus,"property").filter(p=>p.getAttribute("name")==="oefenhoek").map(p=>p.textContent.trim())[0] || "";
  return { lastBy:t(core,"lastModifiedBy"), creator:t(core,"creator"), modified:t(core,"modified"), app:t(app,"Application"), totalTime: t(app,"TotalTime")===""? null : +t(app,"TotalTime"), mark };
}

/* ---------- het Word-document ---------- */
function dmodel(F){
  const doc=xml(F["word/document.xml"]), body=all(doc,"body")[0], st=xml(F["word/styles.xml"]), styles={};
  const th=xml(F[Object.keys(F).find(k=>/^word\/theme\/theme\d*\.xml$/.test(k))]);
  const tf = n => { const f=all(th,n)[0], l=f&&kid(f,"latin"); return l? atL(l,"typeface") : null; };
  const themeFont = { minor: tf("minorFont"), major: tf("majorFont") };
  for(const s of all(st,"style")){ const id=atL(s,"styleId"), nm=kid(s,"name"), bo=kid(s,"basedOn");
    styles[id]={ id, name:norm(nm? atL(nm,"val") : id), basis: bo? atL(bo,"val") : null, pPr:kid(s,"pPr"), rPr:kid(s,"rPr") }; }
  const dP=all(st,"pPrDefault")[0], dR=all(st,"rPrDefault")[0];
  const nb=xml(F["word/numbering.xml"]), abs={}, nums={};
  for(const a of all(nb,"abstractNum")){ const o={}; for(const l of kids(a,"lvl")){ const f=kid(l,"numFmt"), pp=kid(l,"pPr"), ind=pp&&kid(pp,"ind");
      o[atL(l,"ilvl")]={ fmt: f? atL(f,"val") : "decimal", left: ind? +(atL(ind,"left")||atL(ind,"start")||0) : 0, hanging: ind? +(atL(ind,"hanging")||0) : 0, style: kid(l,"pStyle")? atL(kid(l,"pStyle"),"val") : null }; }
    abs[atL(a,"abstractNumId")]={lv:o}; }
  for(const n of all(nb,"num")){ const a=kid(n,"abstractNumId"); nums[atL(n,"numId")]={ abs: a? atL(a,"val") : null, lv: a? (abs[atL(a,"val")]||{lv:{}}).lv : {} }; }
  return { F, doc, body, styles, themeFont, dPPr: dP&&kid(dP,"pPr"), dRPr: dR&&kid(dR,"rPr"), nums };
}
const ptext = p => all(p,"t").map(t=>t.textContent).join("");
const pPr = p => kid(p,"pPr");
const pStyle = p => { const pp=pPr(p), s=pp&&kid(pp,"pStyle"); return s? atL(s,"val") : null; };
function styleChain(D, sid){ const out=[]; let n=0; while(sid && n<12 && D.styles[sid]){ out.push(D.styles[sid]); sid=D.styles[sid].basis; n++; }
  if(D.styles.Normal && !out.includes(D.styles.Normal)) out.push(D.styles.Normal); return out; }
/* effectieve alinea-eigenschap: rechtstreeks › stijl (en de stijlen waarop ze gebaseerd is) › standaard */
function pget(D, p, get){ const v=get(pPr(p)); if(v!==null && v!==undefined) return v;
  for(const s of styleChain(D, pStyle(p)||"Normal")){ const x=get(s.pPr); if(x!==null && x!==undefined) return x; } return D.dPPr? get(D.dPPr) : null; }
/* effectieve teken-eigenschap van een run */
function rget(D, p, r, get){ const rp=kid(r,"rPr"); let v=get(rp); if(v!==null && v!==undefined) return v;
  const rs=rp&&kid(rp,"rStyle"); if(rs) for(const s of styleChain(D, atL(rs,"val"))){ if(s.id==="Normal") break; const x=get(s.rPr); if(x!==null && x!==undefined) return x; }
  for(const s of styleChain(D, pStyle(p)||"Normal")){ const x=get(s.rPr); if(x!==null && x!==undefined) return x; } return D.dRPr? get(D.dRPr) : null; }
/* let op: in Word wint een themalettertype (asciiTheme) van een gewoon lettertype (ascii) */
const gFont = D => rp => { const rf=kid(rp,"rFonts"); if(!rf) return null; const t=atL(rf,"asciiTheme")||atL(rf,"hAnsiTheme"); if(t) return /major/i.test(t)? D.themeFont.major : D.themeFont.minor; return atL(rf,"ascii")||atL(rf,"hAnsi")||null; };
const gSize = rp => { const s=kid(rp,"sz"); return s? +atL(s,"val")/2 : null; };
const gColor = rp => { const c=kid(rp,"color"); return c? (atL(c,"val")||"").toUpperCase() : null; };
const gItal = rp => { const i=kid(rp,"i"); return i? onv(i) : null; };
const gShdR = rp => { const s=kid(rp,"shd"), h=kid(rp,"highlight"); const f=s&&(atL(s,"fill")||"").toUpperCase(); if(f && f!=="AUTO" && f!=="FFFFFF") return true; if(h && atL(h,"val")!=="none") return true; return null; };
const gJc = pp => { const j=kid(pp,"jc"); return j? atL(j,"val") : null; };
const gAfter = pp => { const s=kid(pp,"spacing"); return s&&atL(s,"after")!==null? +atL(s,"after") : null; };
const gBefore = pp => { const s=kid(pp,"spacing"); return s&&atL(s,"before")!==null? +atL(s,"before") : null; };
const gLine = pp => { const s=kid(pp,"spacing"); return s&&atL(s,"line")!==null? {v:+atL(s,"line"), rule:atL(s,"lineRule")||"auto"} : null; };
const gInd = side => pp => { const i=kid(pp,"ind"); if(!i) return null; const v=atL(i,side)??atL(i,side==="left"?"start":"end"); return v!==null? +v : null; };
const gShdP = pp => { const s=kid(pp,"shd"); const f=s&&(atL(s,"fill")||"").toUpperCase(); return s? (!!f && f!=="AUTO" && f!=="FFFFFF") : null; };
const gNum = pp => { const n=kid(pp,"numPr"); if(!n) return null; const id=kid(n,"numId"), il=kid(n,"ilvl"); return {id: id? atL(id,"val") : null, ilvl: il? +atL(il,"val") : null}; };
const gBdr = side => pp => { const b=kid(pp,"pBdr"), e=b&&kid(b,side); return e? !/^(nil|none)$/.test(atL(e,"val")||"") : null; };
function numOf(D, p){ const d=gNum(pPr(p)); let id=d&&d.id, il=d&&d.ilvl; const sid=pStyle(p);
  if(!id || il===null){ for(const s of styleChain(D, sid||"Normal")){ const x=gNum(s.pPr); if(x){ if(!id) id=x.id; if(il===null && x.ilvl!==null) il=x.ilvl; if(id) break; } } }
  if(!id || id==="0") return null; const n=D.nums[id]||{lv:{}};
  if(il===null){ const hit=Object.entries(n.lv).find(([k,l])=>l.style && l.style===sid); il= hit? +hit[0] : 0; }
  return { id, abs:n.abs, ilvl:il, lvl:n.lv[il]||{fmt:"decimal",left:0,hanging:0} }; }
function level(D, p){ const sid=pStyle(p); if(!sid) return 0; const s=D.styles[sid]||{name:norm(sid)};
  const m=(s.name||"").match(/^(?:heading|kop)\s*(\d)$/) || String(sid).match(/^(?:heading|kop)(\d)$/i); return m? +m[1] : 0; }
const isTocStyle = (D, p) => { const sid=pStyle(p)||"", nm=(D.styles[sid]||{}).name||""; return /^(toc|inhopg|contents)\s*\d/i.test(sid) || /^(toc|inhopg|inhoudsopgave|contents)\s*\d/.test(nm); };
const bodyPars = D => all(D.body,"p").filter(p=>!inTable(p));
const headingLike = t => /^\d+(\.\d+)*\.?\s+\S/.test(t.trim());
const runsWithText = p => all(p,"r").filter(r=>all(r,"t").some(t=>t.textContent.trim()));
/* de lopende tekst: lange alinea's, geen titel, geen inhoudsopgave */
function lopend(D, V){ const titles=new Set([...V.h1,...V.h2].map(hkey)); const tk=normT(V.title);
  return bodyPars(D).filter(p=>{ const t=ptext(p).trim(); return t.length>=40 && normT(t)!==tk && !level(D,p) && !isTocStyle(D,p) && !inSdt(p) && !headingLike(t) && !titles.has(hkey(t)); }); }
const findPar = (D, text, key=normT) => bodyPars(D).filter(p=>!isTocStyle(D,p) && !inSdt(p)).find(p=>key(ptext(p))===key(text));
const titlePar = (D, V) => findPar(D, V.title);
const headPars = (D, list) => { const m={}; for(const p of bodyPars(D)){ if(isTocStyle(D,p)||inSdt(p)) continue; const k=hkey(ptext(p)); (m[k]=m[k]||[]).push(p); } return list.map(t=>(m[hkey(t)]||[])); };
function charShare(D, pars, test){ let tot=0, ok=0; const seen={};
  for(const p of pars) for(const r of runsWithText(p)){ const n=all(r,"t").map(x=>x.textContent).join("").length; const v=test(p,r); tot+=n; if(v===true) ok+=n; else seen[String(v)]=(seen[String(v)]||0)+n; }
  const most = Object.entries(seen).sort((a,b)=>b[1]-a[1])[0]; return {share: tot? ok/tot : 0, most: most? most[0] : ""}; }

/* ---------- de controles per onderdeel ---------- */
const C = {
 marges(D, V){
  const secs=all(D.body,"sectPr"), want=V.cmn, fout=new Set(); let found=0;
  for(const sp of secs){ const pm=kid(sp,"pgMar"); if(!pm) continue; found++;
    for(const [k,nm] of [["top","boven"],["bottom","onder"],["left","links"],["right","rechts"]]){ const v=Math.abs(+atL(pm,k))/566.929; if(!(Math.abs(v-want)<=0.1)) fout.add(`${nm} ${fmt(v)} cm`); } }
  return [item(found && !fout.size, `Alle marges zijn ${V.cm} cm`, found? "nu: "+[...fout].join(", ") : "geen marges gevonden", "Indeling › Marges › Aangepaste marges: typ bij boven, onder, links en rechts "+V.cm+".", 2)];
 },
 stijlen(D, V){
  const res=[];
  for(const [lv,list,n] of [[1,V.h1,"hoofdtitels"],[2,V.h2,"ondertitels"]]){
    const P=headPars(D,list), bad=list.filter((t,i)=>!P[i].some(p=>level(D,p)===lv));
    res.push(item(!bad.length, `Alle ${list.length} ${n} hebben de stijl Kop ${lv}`, `nog niet: ${bad.slice(0,3).map(t=>"'"+t+"'").join(", ")}${bad.length>3? " en nog "+(bad.length-3) : ""}`,
      `Klik in de titel › Start › Stijlen › Kop ${lv}. ${lv===1? "Hoofdtitels hebben één cijfer (1. …)." : "Ondertitels hebben twee cijfers (1.1 …)."}`, 1));
  }
  return res;
 },
 stijlwijzigen(D, V){
  const sid = n => Object.values(D.styles).find(s=>s.name===`heading ${n}` || new RegExp(`^(heading|kop)${n}$`,"i").test(s.id));
  const S1=sid(1), S2=sid(2);
  const rg=(S,g)=>{ for(const s of S? styleChain(D,S.id) : []){ const v=g(s.rPr); if(v!==null && v!==undefined) return v; } return D.dRPr? g(D.dRPr) : null; };
  const pg=(S,g)=>{ for(const s of S? styleChain(D,S.id) : []){ const v=g(s.pPr); if(v!==null && v!==undefined) return v; } return D.dPPr? g(D.dPPr) : null; };
  const f1=rg(S1,gFont(D)), z1=rg(S1,gSize), c1=rg(S1,gColor), b1=pg(S1,gBefore), a1=pg(S1,gAfter), z2=rg(S2,gSize);
  const ORIG=["365F91","4F81BD","2F5496","0F4761","1F3763","4472C4"];
  return [item(norm(f1)===norm(V.k1f), `Stijl Kop 1: lettertype ${V.k1f}`, `in de stijl staat ${f1||"het standaardlettertype"}`, "Rechtermuisknop op Kop 1 (Start › Stijlen) › Wijzigen › kies het lettertype. Opmaak via het lint telt niet: wijzig de stijl zelf.", 0.5),
          item(z1!==null && Math.abs(z1-V.k1pt)<0.1, `Stijl Kop 1: ${V.k1pt} pt`, `in de stijl staat ${z1? fmt(z1)+" pt" : "niets"}`, "Kop 1 › Wijzigen › tekengrootte.", 0.4),
          item(!!c1 && !ORIG.includes(c1) && c1!=="AUTO", "Stijl Kop 1: een andere kleur dan de standaardkleur", "nog de standaardkleur", "Kop 1 › Wijzigen › kies een andere tekstkleur.", 0.3),
          item(b1===240 && a1===120, "Stijl Kop 1: afstand voor 12 pt en na 6 pt", `nu voor ${fmt((b1||0)/20)} pt en na ${fmt((a1||0)/20)} pt`, "Kop 1 › Wijzigen › Opmaak › Alinea › Afstand voor 12 pt, na 6 pt.", 0.5),
          item(z2!==null && Math.abs(z2-V.k2pt)<0.1, `Stijl Kop 2: ${V.k2pt} pt`, `in de stijl staat ${z2? fmt(z2)+" pt" : "niets"}`, "Rechtermuisknop op Kop 2 › Wijzigen › tekengrootte.", 0.3)];
 },
 nummering(D, V){
  const P1=headPars(D,V.h1), P2=headPars(D,V.h2), all1=P1.flat(), all2=P2.flat();
  const typed=[...all1,...all2].filter(p=>headingLike(ptext(p))).length;
  const n1=all1.map(p=>numOf(D,p)), n2=all2.map(p=>numOf(D,p));
  const ok1=P1.every(ps=>ps.some(p=>{ const n=numOf(D,p); return n && n.ilvl===0 && n.lvl.fmt!=="bullet"; }));
  const ok2=P2.every(ps=>ps.some(p=>{ const n=numOf(D,p); return n && n.ilvl===1 && n.lvl.fmt!=="bullet"; }));
  const abs1=new Set(n1.filter(Boolean).map(n=>n.abs)), abs2=new Set(n2.filter(Boolean).map(n=>n.abs));
  const one = abs1.size===1 && abs2.size===1 && [...abs1][0]===[...abs2][0];
  const kop = all1.length>0 && all1.every(p=>level(D,p)===1) && all2.every(p=>level(D,p)===2);
  /* positie: tekst = linkerinspringing, nummer = links min verkeerd ingesprongen deel; volgorde: rechtstreeks › lijst › stijl */
  const gH = pp => { const i=kid(pp,"ind"); if(!i) return null; if(atL(i,"hanging")!==null) return +atL(i,"hanging"); if(atL(i,"firstLine")!==null) return -atL(i,"firstLine"); return null; };
  const pos = p => { const n=numOf(D,p); if(!n) return null; const d=pPr(p);
    let L=gInd("left")(d), H=gH(d); if(L===null) L=n.lvl.left||null; if(H===null && n.lvl.left) H=n.lvl.hanging;
    if(L===null) L=pget(D,p,gInd("left")); if(H===null) H=pget(D,p,gH); return {tekst:(L||0)/567, nummer:((L||0)-(H||0))/567}; };
  const posOk = (ps, t, nr) => ps.length>0 && ps.every(p=>{ const q=pos(p); return q && Math.abs(q.tekst-t)<=0.06 && Math.abs(q.nummer-nr)<=0.06; });
  const q1=all1.map(pos).find(Boolean), q2=all2.map(pos).find(Boolean);
  const pfout = q => q? `nu nummer op ${fmt2(q.nummer)} cm en tekst op ${fmt2(q.tekst)} cm` : "geen nummering";
  return [item(!typed && all1.length, "De getypte nummers voor de titels zijn weg", all1.length? `nog ${typed} titels met een zelf getypt nummer` : "titels niet gevonden", "Verwijder de getypte nummers (1., 1.1 …): Word nummert zelf.", 0.3),
          item(ok1 && kop, "Hoofdtitels (Kop 1) zijn automatisch genummerd: 1, 2, 3 …", kop? "nog niet overal" : "geef eerst alle titels de stijl Kop 1 en Kop 2", "Klik in een hoofdtitel › Start › Lijst met meerdere niveaus › kies de lijst met Kop 1, Kop 2 (1 / 1.1).", 0.5),
          item(ok2 && kop, "Ondertitels (Kop 2) zijn genummerd op niveau 2: 1.1, 1.2 …", "nog niet overal", "Gebruik een lijst met meerdere niveaus die gekoppeld is aan Kop 1 en Kop 2: dan krijgen de ondertitels vanzelf 1.1, 1.2 ….", 0.5),
          item(ok1 && ok2 && one, "Hoofd- en ondertitels zitten in dezelfde lijst", "het zijn aparte lijsten", "Gebruik één lijst met meerdere niveaus (niet gewone nummering per titel).", 0.3),
          item(posOk(all1,V.n1x??1,V.n1n??0), `Kop 1: nummer op ${fmt2(V.n1n??0)} cm, tekst op ${fmt2(V.n1x??1)} cm`, pfout(q1), `Rechtermuisknop op het nummer van een Kop 1 › Lijstinspringing aanpassen › Positie nummer ${fmt2(V.n1n??0)} cm, Tekstinspringing ${fmt2(V.n1x??1)} cm.`, 0.2),
          item(posOk(all2,V.n2x??1.5,V.n2n??0), `Kop 2: nummer op ${fmt2(V.n2n??0)} cm, tekst op ${fmt2(V.n2x??1.5)} cm`, pfout(q2), `Rechtermuisknop op het nummer van een Kop 2 › Lijstinspringing aanpassen › Positie nummer ${fmt2(V.n2n??0)} cm, Tekstinspringing ${fmt2(V.n2x??1.5)} cm.`, 0.2)];
 },
 inhoud(D, V, mods=[]){
  const isTocInstr = s => /^\s*TOC\b/i.test(s||"");
  const instr = all(D.body,"instrText").filter(i=>isTocInstr(i.textContent)), simple=all(D.body,"fldSimple").filter(f=>isTocInstr(atL(f,"instr")));
  const sdts = all(D.body,"sdt").filter(s=>all(s,"docPartGallery").some(g=>/table of contents/i.test(atL(g,"val")||"")));
  const has = instr.length || simple.length || sdts.length;
  const res=[item(!!has, "Er staat een automatische inhoudsopgave", "niet gevonden", "Verwijzingen › Inhoudsopgave › Automatische tabel 1. Typ de inhoudsopgave niet zelf.", 1)];
  if(!has) return res.concat([item(false,"De inhoudsopgave toont je titels","","",0.5), item(false,"De inhoudsopgave staat vóór de eerste hoofdtitel","","",0.5)]);
  const tocTxt = normT(sdts.map(ptext).join(" ") + " " + bodyPars(D).filter(p=>isTocStyle(D,p)).map(ptext).join(" ") + " " + (instr[0]? ptext(anc(instr[0],"p")||instr[0]) : ""));
  const shown = V.h1.filter(t=>tocTxt.includes(hkey(t))).length, shown2 = V.h2.filter(t=>tocTxt.includes(hkey(t))).length;
  res.push(item(shown===V.h1.length && shown2===V.h2.length, "De inhoudsopgave toont al je hoofd- en ondertitels", !shown? "ze is (nog) leeg" : shown<V.h1.length? `er ontbreken nog ${V.h1.length-shown} hoofdtitels` : `er ontbreken nog ${V.h2.length-shown2} ondertitels`, "Geef eerst de titels Kop 1 en Kop 2. Klik dan in de inhoudsopgave › Tabel bijwerken › Hele tabel bijwerken.", 0.5));
  const top = el => { let x=el; while(x && x.parentElement!==D.body) x=x.parentElement; return x; };
  const ch=[...D.body.children], tocEl=top(sdts[0]||instr[0]||simple[0]);
  const h1 = ch.find(c=>c.localName==="p" && hkey(ptext(c))===hkey(V.h1[0]) && !isTocStyle(D,c));
  res.push(item(!!h1 && ch.indexOf(tocEl) < ch.indexOf(h1), "De inhoudsopgave staat vóór de eerste hoofdtitel", "ze staat op een andere plaats", `Zet de inhoudsopgave op een lege lijn vóór '${V.h1[0]}'.`, 0.5));
  if(V.numToc && mods.includes("nummering")){
    /* na het nummeren moet de inhoudsopgave bijgewerkt zijn: dan staan de nummers (1, 2 … en 1.1 …) voor de titels */
    const ptab = p => all(p,"r").map(r=>[...r.children].map(c=>c.localName==="t"? c.textContent : c.localName==="tab"? " " : "").join("")).join("");
    const tocPs = [...sdts.flatMap(x=>all(x,"p")), ...bodyPars(D).filter(p=>isTocStyle(D,p))];
    const entry = t => tocPs.find(p=>normT(ptab(p)).includes(hkey(t)));
    const e1=entry(V.h1[0]), e2=entry(V.h2[0]);
    const ok = !!e1 && !!e2 && /^\s*1\.?\s/.test(normT(ptab(e1))) && /^\s*1\.1\.?\s/.test(normT(ptab(e2)));
    res.forEach(x=>x.w*=0.8);
    res.push(item(ok, "De inhoudsopgave is bijgewerkt na het nummeren: de nummers staan erin", "nog niet", "Klik in de inhoudsopgave › Tabel bijwerken › Hele tabel bijwerken.", 0.4));
  }
  return res;
 },
 lettertype(D, V){
  const L=lopend(D,V);
  if(!L.length) return [item(false,"Lopende tekst gevonden","","Is dit wel je opgave?",2)];
  const F=charShare(D,L,(p,r)=>{ const f=rget(D,p,r,gFont(D)); return norm(f)===norm(V.font) || f; });
  const Z=charShare(D,L,(p,r)=>{ const z=rget(D,p,r,gSize); return (z!==null && Math.abs(z-V.pt)<0.1) || (z===null? "?" : fmt(z)+" pt"); });
  const I=V.intro.map(t=>findPar(D,t)).filter(Boolean), IT=charShare(D,I,(p,r)=>rget(D,p,r,gItal)===true);
  return [item(F.share>=0.95, `De lopende tekst staat in ${V.font}`, `ik zie vooral ${F.most}`, `Selecteer de tekst (Ctrl+A selecteert alles) › Start › lettertype ${V.font}.`, 0.7),
          item(Z.share>=0.95, `De lopende tekst is ${V.pt} pt`, `ik zie vooral ${Z.most}`, `Selecteer de tekst › Start › tekengrootte ${V.pt}.`, 0.7),
          item(I.length===2 && IT.share>=0.95, "De inleiding (de 2 alinea's onder de titel) is cursief", "nog niet", "Selecteer de 2 alinea's onder de titel › Start › Cursief (Ctrl+I).", 0.6)];
 },
 hoofdtitel(D, V){
  const p=titlePar(D,V); if(!p) return [item(false,"De hoofdtitel gevonden","",`De eerste lijn moet '${V.title}' blijven.`,2)];
  const F=charShare(D,[p],(q,r)=>norm(rget(D,q,r,gFont(D)))===norm(V.tf)), Z=charShare(D,[p],(q,r)=>{ const z=rget(D,q,r,gSize); return z!==null && Math.abs(z-V.tpt)<0.1; });
  const Wt=charShare(D,[p],(q,r)=>rget(D,q,r,gColor)==="FFFFFF"), bg = pget(D,p,gShdP)===true || charShare(D,[p],(q,r)=>rget(D,q,r,gShdR)===true).share>=0.95;
  const jc=pget(D,p,gJc), af=pget(D,p,gAfter);
  return [item(F.share>=0.95 && Z.share>=0.95, `Hoofdtitel: ${V.tf}, ${V.tpt} pt`, F.share<0.95? "ander lettertype" : "andere tekengrootte", `Selecteer de hoofdtitel › Start › lettertype ${V.tf}, tekengrootte ${V.tpt}.`, 0.6),
          item(Wt.share>=0.95 && bg, `Hoofdtitel: witte tekst op een ${V.tkleur}e achtergrond`, Wt.share<0.95? "de tekst is niet wit" : "geen achtergrondkleur", "Tekstkleur wit (Start › letter A). Achtergrond: Start › Arcering (de emmer bij Alinea) › kies een donkere kleur.", 0.6),
          item(jc==="center", "Hoofdtitel: gecentreerd", "nog niet", "Klik in de titel › Start › Centreren (Ctrl+E).", 0.4),
          item(af===240, "Hoofdtitel: afstand na 12 pt", `nu ${fmt((af||0)/20)} pt`, "Klik in de titel › Indeling › Afstand na: 12 pt.", 0.4)];
 },
 alinea(D, V){
  const L=lopend(D,V); if(!L.length) return [item(false,"Lopende tekst gevonden","","Is dit wel je opgave?",2)];
  const just=share(L,p=>pget(D,p,gJc)==="both"), af=share(L,p=>pget(D,p,gAfter)===V.na*20), ln=share(L,p=>{ const l=pget(D,p,gLine); const v=l? l.v : 240; return (l? l.rule : "auto")==="auto" && Math.abs(v-V.rlv)<=6; });
  const I=V.intro.map(t=>findPar(D,t)).filter(Boolean), ind=I.length===2 && I.every(p=>Math.abs((pget(D,p,gInd("left"))||0)-567)<=30 && Math.abs((pget(D,p,gInd("right"))||0)-567)<=30);
  return [item(just>=0.95, "De lopende tekst is uitgevuld", "nog niet overal", "Selecteer de tekst › Start › Uitvullen (Ctrl+J).", 0.5),
          item(af>=0.95, `Afstand na elke alinea: ${V.na} pt`, "nog niet overal", `Selecteer de tekst › Indeling › Afstand na: ${V.na} pt.`, 0.5),
          item(ln>=0.95, `Regelafstand: ${V.rl}`, "nog niet overal", `Selecteer de tekst › Start › Regelafstand (pijltjes bij Alinea) › ${V.rl === "Enkel"? "1,0" : "1,5"}.`, 0.5),
          item(ind, "De inleiding springt links en rechts 1 cm in", "nog niet", "Selecteer de 2 alinea's onder de titel › Indeling › Inspringen links 1 cm en rechts 1 cm.", 0.5)];
 },
 pagina(D, V){
  const ch=[...D.body.children], h=ch.find(c=>c.localName==="p" && hkey(ptext(c))===hkey(V.pgtitel));
  if(!h) return [item(false,`Hoofdstuk ${V.pg} gevonden`,"",`Laat de titel '${V.pgtitel}' staan.`,2)];
  const i=ch.indexOf(h), brk = el => !!el && all(el,"br").some(b=>atL(b,"type")==="page");
  let prev=ch[i-1]; while(prev && prev.localName==="p" && !ptext(prev).trim() && !brk(prev) && !all(prev,"sectPr").length) prev=ch[ch.indexOf(prev)-1];
  const hp=pPr(h), pbb=!!(hp && kid(hp,"pageBreakBefore") && onv(kid(hp,"pageBreakBefore")));
  const firstRunBr = (() => { for(const r of all(h,"r")){ if(all(r,"t").some(t=>t.textContent.trim())) return false; if(brk(r)) return true; } return false; })();
  const sect = !!prev && all(prev,"sectPr").length>0;
  const ok = brk(prev) || pbb || firstRunBr || sect;
  let maxEmpty=0, run=0; for(const c of ch){ if(c.localName==="p" && !ptext(c).trim() && !all(c,"drawing").length && !brk(c)){ run++; maxEmpty=Math.max(maxEmpty,run); } else run=0; }
  return [item(ok, `Hoofdstuk ${V.pg} begint op een nieuwe pagina met een pagina-einde`, "geen pagina-einde gevonden", `Klik vooraan in '${V.pgtitel}' › Invoegen › Pagina-einde (of Ctrl+Enter).`, 1.2),
          item(maxEmpty<2, "Geen lege Enters om naar een nieuwe pagina te gaan", `${maxEmpty} lege alinea's na elkaar gevonden`, "Verwijder de lege alinea's (Start › ¶ toont ze). Gebruik een pagina-einde.", 0.8)];
 },
 tabel(D, V, mods){
  const S=bestTable(D,V); if(!S) return [item(false,"Er staat een tabel in je document","","Invoegen › Tabel › kies 3 kolommen en 4 rijen.",2)];
  const nr=V.nrij||4, nc=V.ncol||3;
  const extra=S.trs.length===nr+1 && kids(S.trs[nr],"tc").length===1 && mods.includes("tabelopmaak");
  const dimOk = (S.trs.length===nr || extra) && S.ncol===nc;
  const want=V.cells.flat(), miss=want.filter(w=>!S.cells.includes(normT(w)));
  const r0=S.trs[0], bold = r0 && all(r0,"b").some(onv);
  const shd = r0 && all(r0,"shd").some(s=>{ const f=(atL(s,"fill")||"").toLowerCase(); return f && f!=="auto" && f!=="ffffff"; });
  const tp=kid(S.t,"tblPr"), ts=tp&&kid(tp,"tblStyle"), lk=tp&&kid(tp,"tblLook");
  const styled = ts && !/^(tablegrid|tabelraster|normaltable|standaardtabel)$/i.test(atL(ts,"val")||"") && lk && (atL(lk,"firstRow")==="1" || atL(lk,"firstRow")==="true" || ((parseInt(atL(lk,"val")||"0",16))&0x20));
  return [item(dimOk, `De tabel heeft ${nc} kolommen en ${nr} rijen`, `nu ${S.trs.length} rijen en ${S.ncol} kolommen`, `Invoegen › Tabel › ${nc}×${nr}. Een rij te veel? Rechtermuisknop › Verwijderen › Rij verwijderen.`, 0.6),
          item(!miss.length, "Alle gegevens staan in de juiste cellen", `niet gevonden: ${miss.slice(0,4).join(", ")}${miss.length>4? " …" : ""}`, `Typ elk woord in een eigen cel (met Tab naar de volgende cel): ${V.kop}; ${V.rijen}.`, 0.8),
          item(!!(bold||shd||styled), "De eerste rij is opgemaakt (vet of opvulkleur)", "nog niet", "Selecteer de eerste rij › Start › Vet, of Tabelontwerp › Arcering.", 0.6)];
 },
 tabelopmaak(D, V){
  const S=bestTable(D,V); if(!S) return [item(false,"Tabel gevonden om op te maken","","Maak eerst de tabel.",2)];
  const c0=kids(S.trs[0],"tc");
  const fill = c0.length && c0.every(tc=>all(tc,"shd").some(s=>{ const f=(atL(s,"fill")||"").toUpperCase(); return f && f!=="AUTO" && f!=="FFFFFF"; }));
  const ps0=c0.flatMap(tc=>all(tc,"p")).filter(p=>ptext(p).trim());
  const white = ps0.length && charShare(D,ps0,(p,r)=>rget(D,p,r,gColor)==="FFFFFF").share>=0.95;
  const cent = ps0.length && ps0.every(p=>pget(D,p,gJc)==="center");
  const w = tc => { const tp=kid(tc,"tcPr"), x=tp&&kid(tp,"tcW"); return x && (atL(x,"type")||"dxa")==="dxa" && +atL(x,"w")>0? +atL(x,"w")/567 : null; };
  const grid=all(S.t,"gridCol").map(g=>+atL(g,"w")/567);
  const firsts=S.trs.map(tr=>kids(tr,"tc")[0]).filter(tc=>{ if(!tc) return false; const tp=kid(tc,"tcPr"), gs=tp&&kid(tp,"gridSpan"); return !gs || +atL(gs,"val")===1; });
  const widths=firsts.map(w).filter(x=>x!==null), wk = widths.length? widths : (grid.length? [grid[0]] : []);
  const wOk = wk.length && wk.every(x=>Math.abs(x-V.kbn)<=0.15);
  const last=S.trs[S.trs.length-1], lc=kids(last,"tc"), gsp=lc.length===1 && (()=>{ const tp=kid(lc[0],"tcPr"), gs=tp&&kid(tp,"gridSpan"); return !!gs && +atL(gs,"val")===3; })();
  const zp = s => normT(s).replace(/[\s.!:;]+$/,""); const merged = gsp && zp(ptext(lc[0]))===zp(V.bron);   // een punt op het einde mag
  return [item(fill && white, "Eerste rij: witte tekst op een gekleurde achtergrond", !fill? "geen opvulkleur in alle cellen" : "de tekst is niet wit", "Selecteer de eerste rij › Tabelontwerp › Arcering + Start › tekstkleur wit.", 0.5),
          item(cent, "De tekst in de eerste rij is gecentreerd", "nog niet", "Selecteer de eerste rij › Start › Centreren (of Indeling › Uitlijning).", 0.4),
          item(wOk, `Kolom 1 is ${V.kb} cm breed`, wk.length? `nu ${fmt(wk[0])} cm` : "geen vaste breedte", `Klik in kolom 1 › Indeling (tabel) › Breedte: ${V.kb} cm.`, 0.5),
          item(merged, `Onderaan een extra rij met 3 samengevoegde cellen: ${V.bron}`, gsp? "de tekst klopt niet" : "nog niet (rij toevoegen en cellen samenvoegen)", "Klik in de laatste cel › Tab (nieuwe rij) › selecteer de 3 cellen › Indeling › Cellen samenvoegen › typ de tekst.", 0.6)];
 },
 voettekst(D, V){
  const fk=Object.keys(D.F).filter(k=>/^word\/footer\d*\.xml$/.test(k)), hk=Object.keys(D.F).filter(k=>/^word\/header\d*\.xml$/.test(k));
  const fs=fk.map(k=>xml(D.F[k])), hs=hk.map(k=>xml(D.F[k]));
  const fTxt=normT(fs.map(f=>ptext(f)).join(" ")), hTxt=normT(hs.map(f=>ptext(f)).join(" "));
  const isPage = el => all(el,"instrText").some(i=>/\bPAGE\b/.test(i.textContent)) || all(el,"fldSimple").some(s=>/\bPAGE\b/.test(atL(s,"instr")||""));
  const page=fs.some(isPage);
  const fPall=fs.flatMap(f=>all(f,"p")), hPall=hs.flatMap(f=>all(f,"p"));
  const fP=fPall.filter(p=>ptext(p).trim()), hP=hPall.filter(p=>ptext(p).trim());
  const z9 = P => P.length>0 && charShare(D,P,(p,r)=>{ const z=rget(D,p,r,gSize); return z!==null && Math.abs(z-9)<0.1; }).share>=0.95;
  /* tekst vóór de eerste tab van een alinea, en of er na een tab nog iets staat */
  const voorTab = p => { let s=""; for(const r of all(p,"r")){ for(const c of [...r.children]){ if(c.localName==="tab") return {s, tab:true}; if(c.localName==="t") s+=c.textContent; } } return {s, tab:false}; };
  const jcOf = p => pget(D,p,gJc) || "left";
  /* links: de alinea met de tekst is links uitgelijnd en de tekst staat vóór elke tab */
  const vP = fP.find(p=>normT(ptext(p)).includes(normT(V.voet)));
  const links = !!vP && /^(left|start|both)$/.test(jcOf(vP)) && normT(voorTab(vP).s).includes(normT(V.voet));
  /* rechts: het paginanummer staat na een tab in dezelfde alinea, of in een eigen rechts uitgelijnde alinea */
  const pP = fPall.find(isPage);
  const pageNaTab = p => { let seen=false; for(const el of p.getElementsByTagNameNS("*","*")){ if(el.localName==="tab" && anc(el,"r")) seen=true;
      if(seen && ((el.localName==="instrText" && /\bPAGE\b/.test(el.textContent)) || (el.localName==="fldSimple" && /\bPAGE\b/.test(atL(el,"instr")||"")))) return true; } return false; };
  const rechts = !!pP && (pageNaTab(pP) || (pP!==vP && jcOf(pP)==="right"));
  const hTp = hP.find(p=>normT(ptext(p)).includes(normT(V.topic)));
  const midden = !!hTp && (jcOf(hTp)==="center" || (voorTab(hTp).tab && !normT(voorTab(hTp).s) && all(hTp,"tab").filter(t=>anc(t,"r")).length===1));
  const bTop = fPall.some(p=>pget(D,p,gBdr("top"))===true), bBot = hPall.some(p=>pget(D,p,gBdr("bottom"))===true);
  return [item(fTxt.includes(normT(V.voet)), `In de voettekst staat '${V.voet}'`, "niet gevonden", `Dubbelklik onderaan een pagina en typ ${V.voet}.`, 0.25),
          item(page, "In de voettekst staat een automatisch paginanummer", "niet gevonden (typ het nummer niet zelf)", "Klik in de voettekst achter je tekst › Koptekst en voettekst › Paginanummer › Huidige positie › Normaal nummer.", 0.25),
          item(links && rechts, `Voettekst: '${V.voet}' links en het paginanummer rechts`, !links? `'${V.voet}' staat niet links` : "het paginanummer staat niet rechts", `Typ ${V.voet}, druk 2 keer op Tab en voeg dan het paginanummer in.`, 0.25),
          item(z9(fP), "De voettekst is 9 pt", "nog niet", "Selecteer alles in de voettekst (ook het nummer) › tekengrootte 9.", 0.25),
          item(bTop, "Boven de voettekst staat een dunne lijn (bovenrand)", "nog niet", "Klik in de voettekst › Start › Randen › Rand boven.", 0.2),
          item(hTxt.includes(normT(V.topic)), `In de koptekst staat '${V.topic}'`, hP.length? "andere tekst" : "de koptekst is leeg", `Dubbelklik bovenaan een pagina en typ ${V.topic}.`, 0.2),
          item(midden, "De koptekst staat in het midden", "nog niet", "Klik in de koptekst › Start › Centreren (Ctrl+E).", 0.2),
          item(z9(hP), "De koptekst is 9 pt", "nog niet", "Selecteer de koptekst › tekengrootte 9.", 0.2),
          item(bBot, "Onder de koptekst staat een dunne lijn (onderrand)", "nog niet", "Klik in de koptekst › Start › Randen › Rand onder.", 0.2)];
 },
 opsomming(D, V){
  const pars=bodyPars(D), bad=[], nr=[], indBad=[];
  for(const it of V.items){ const p=pars.find(x=>normT(ptext(x))===normT(it) && !isTocStyle(D,x)); if(!p){ bad.push(it); continue; }
    const n=numOf(D,p); if(!n){ bad.push(it); continue; } if(n.lvl.fmt!=="bullet") nr.push(it);
    const pp=pPr(p), ind=pp&&kid(pp,"ind");
    const left = ind && (atL(ind,"left")!==null || atL(ind,"start")!==null)? +(atL(ind,"left")??atL(ind,"start")) : n.lvl.left;
    const hang = ind && (atL(ind,"hanging")!==null || atL(ind,"firstLine")!==null)? +(atL(ind,"hanging")||0)-+(atL(ind,"firstLine")||0) : n.lvl.hanging;
    const T=(V.opsT??0)*567, X=(V.opsX??1)*567;
    if(!(Math.abs(left-X)<=30 && Math.abs((left-hang)-T)<=30)) indBad.push(it); }
  const head=`De vier lijnen onder '${V.lijstkop}' hebben opsommingstekens`;
  if(bad.length) return [item(false, head, `nog niet bij: ${bad.join(", ")}`, "Selecteer de vier lijnen › Start › Opsommingstekens.", 1.2), item(false,`Opsommingsteken op ${fmt2(V.opsT??0)} cm, tekst op ${fmt2(V.opsX??1)} cm`,"","",0.8)];
  return [item(!nr.length, head, "je koos nummering (1, 2, 3) in plaats van opsommingstekens", "Selecteer de lijnen › Start › Opsommingstekens (het knopje links van Nummering).", 1.2),
          item(!indBad.length, `Opsommingsteken op ${fmt2(V.opsT??0)} cm, tekst op ${fmt2(V.opsX??1)} cm`, "nog niet", `Selecteer de lijnen › rechtermuisknop › Lijstinspringing aanpassen › positie opsommingsteken ${fmt2(V.opsT??0)} cm, tekstinspringing ${fmt2(V.opsX??1)} cm.`, 0.8)];
 },
 afbeelding(D, V){
  const R=bestPic(D,V); if(!R) return [item(false,"Er staat een afbeelding in je document","","Invoegen › Afbeeldingen › Onlineafbeeldingen (of een eigen foto).",2)];
  if(!V.wrap) return [item(true,"Er staat een afbeelding in je document","","",1),
          item(R.ok, `De afbeelding is ongeveer ${V.bw} cm breed`, `ze is ${fmt(R.cm)} cm breed`, `Klik op de afbeelding › Afbeeldingsopmaak › Grootte › breedte ${V.bw} cm (laat de hoogte meeschalen).`, 0.5),
          item(R.c, "De afbeelding is gecentreerd", "nog niet", "Klik op de afbeelding › Start › Centreren (Ctrl+E).", 0.5)];
  /* afbeelding in de tekst: zwevend (anchor) met de gevraagde tekstterugloop, aan de juiste kant, in het juiste hoofdstuk */
  const host=kid(R.d,"anchor"), WR={"Vierkant":["wrapSquare"],"Contour":["wrapTight"],"Door":["wrapThrough"]}[V.wrap]||["wrapSquare"];
  const wrapOk = !!host && WR.some(w=>kid(host,w));
  const ph=host&&kid(host,"positionH"), al=ph&&kid(ph,"align"), po=ph&&kid(ph,"posOffset");
  let off = po? +po.textContent/360000 : null; if(off!==null && /^page$/.test(atL(ph,"relativeFrom")||"")) off -= (V.cmn||2);
  const tw = 21 - 2*(V.cmn||2);
  const kant = !!ph && (al? al.textContent.trim()===(V.afbKant==="rechts"? "right" : "left") || al.textContent.trim()===(V.afbKant==="rechts"? "outside" : "inside")
                          : off!==null && (V.afbKant==="rechts"? off+R.cm >= tw-1.5 : off <= 1.5));
  const ch=[...D.body.children], hi=n=>ch.findIndex(c=>c.localName==="p" && !isTocStyle(D,c) && hkey(ptext(c))===hkey(V.h1[n]));
  const p=anc(R.d,"p"), top=(()=>{ let x=p; while(x && x.parentElement!==D.body) x=x.parentElement; return x; })(), i=ch.indexOf(top);
  const a0=hi(V.afbHfd-1), a1=V.afbHfd<V.h1.length? hi(V.afbHfd) : ch.length;
  const inH = a0>=0 && i>a0 && (a1<0 || i<a1);
  return [item(true,"Er staat een afbeelding in je document","","",0.6),
          item(R.ok, `De afbeelding is ongeveer ${V.bw} cm breed`, `ze is ${fmt(R.cm)} cm breed`, `Klik op de afbeelding › Afbeeldingsopmaak › Grootte › breedte ${V.bw} cm (laat de hoogte meeschalen).`, 0.3),
          item(wrapOk, `Tekstterugloop: ${V.wrap}`, host? "een andere tekstterugloop" : "de afbeelding staat nog 'In lijn met tekst'", `Klik op de afbeelding › Afbeeldingsopmaak › Tekstterugloop › ${V.wrap}.`, 0.5),
          item(wrapOk && kant, `De afbeelding staat ${V.afbKant} naast de tekst`, "nog niet", `Afbeeldingsopmaak › Positie › kies een positie aan de ${V.afbKant}kant, of sleep de afbeelding.`, 0.3),
          item(inH, `De afbeelding staat in hoofdstuk ${V.afbHfd}`, "ze staat in een ander deel van de tekst", `Sleep de afbeelding naar een alinea van hoofdstuk ${V.afbHfd} (${V.afbHfdTitel}).`, 0.3)];
 },
 afbeeldingopmaak(D, V){
  const R=bestPic(D,V); if(!R) return [item(false,"Afbeelding gevonden om op te maken","","Voeg eerst een afbeelding in.",2)];
  const sp=all(R.d,"spPr")[0], geom=sp&&kid(sp,"prstGeom"), prst=geom? atL(geom,"prst") : "rect";
  const shadow = all(R.d,"outerShdw").length || all(R.d,"innerShdw").length || all(R.d,"prstShdw").length;
  const ln=sp&&kid(sp,"ln"), rand = !!ln && !kid(ln,"noFill") && !!(kid(ln,"solidFill") || kid(ln,"gradFill"));
  const dik = !!ln && Math.abs((+atL(ln,"w")||0)-38100)<=3200;
  const effOk = V.eff==="Gloed"? all(R.d,"glow").length>0 : V.eff==="Weerspiegeling"? all(R.d,"reflection").length>0 : shadow;
  return [item(prst===V.prst, `De afbeelding is bijgesneden naar de vorm ${V.vorm}`, prst==="rect"? "nog niet bijgesneden" : "een andere vorm", `Klik op de afbeelding › Afbeeldingsopmaak › pijltje onder Bijsnijden › Bijsnijden naar vorm › ${V.vorm}.`, 0.7),
          V.rand==="3pt"? item(rand && dik, "De afbeelding heeft een rand van 3 pt", rand? `de rand is ${fmt((+atL(ln,"w")||9525)/12700)} pt` : "nog geen rand", "Afbeeldingsopmaak › Afbeeldingsrand › kies een kleur › Dikte › 3 pt.", 0.6)
                         : item(rand, "De afbeelding heeft een gekleurde rand", "nog niet", "Afbeeldingsopmaak › Afbeeldingsrand › kies een kleur.", 0.6),
          V.eff && V.eff!=="Schaduw"? item(effOk, `De afbeelding heeft het effect ${V.eff}`, "nog niet", `Afbeeldingsopmaak › Afbeeldingseffecten › ${V.eff} › kies een variant.`, 0.7)
                         : item(shadow, "De afbeelding heeft een schaduw", "nog niet", "Afbeeldingsopmaak › Afbeeldingseffecten › Schaduw › kies een buitenschaduw.", 0.7)];
 },
};
/* basisversies voor de volledige oefening (zoals in W's eerste remediëring): enkel de eerste controles, samen weer 2 */
const scale = list => { const t=list.reduce((a,x)=>a+x.w,0)||1; return list.map(x=>({...x, w:x.w*2/t})); };
C.lettertype0 = (D, V) => scale(C.lettertype(D, V).slice(0,2));
C.voettekst0 = (D, V) => scale(C.voettekst(D, V).slice(0,4));
C.opsomming0 = (D, V) => scale(C.opsomming(D, V).slice(0,1));
function bestTable(D, V){ const want=V.cells.flat().map(normT);
  return all(D.body,"tbl").filter(t=>!inTable(t)).map(t=>{ const trs=kids(t,"tr"), cells=trs.flatMap(tr=>kids(tr,"tc").map(tc=>normT(ptext(tc)))); return { t, trs, ncol: Math.max(0,...trs.slice(0,V.nrij||4).map(tr=>kids(tr,"tc").length)), cells, hit: want.filter(w=>cells.includes(w)).length }; }).sort((a,b)=>b.hit-a.hit)[0] || null; }
function bestPic(D, V){ const pics=all(D.body,"drawing").filter(d=>all(d,"pic").length || all(d,"blipFill").length); if(!pics.length) return null;
  const one = d => { const host=kid(d,"inline")||kid(d,"anchor"), ext=host&&kid(host,"extent"), cm=ext? +atL(ext,"cx")/360000 : 0; let c=false;
    if(host&&host.localName==="inline"){ const p=anc(d,"p"); c = !!p && pget(D,p,gJc)==="center"; }
    else { const ph=host&&kid(host,"positionH"), al=ph&&kid(ph,"align"); c = !!al && al.textContent.trim()==="center"; }
    return {d, cm, c, ok: Math.abs(cm-V.bwn)<=0.8, fl: !!kid(d,"anchor")}; };
  return pics.map(one).sort((a,b)=>(V.wrap? (b.fl-a.fl)*2 : 0)+(b.ok+b.c)-(a.ok+a.c))[0]; }

async function check(file, ex, expectName){
  const res=[], nm=file.name;
  const okName = nm.toLowerCase()===expectName.toLowerCase();
  let tip = "Bewaar je bestand met precies de naam die bij de oefening staat.";
  if(/\.docx\.docx$/i.test(nm)) tip="Je typte zelf .docx achter de naam: dat zet Word er al achter.";
  else if(/\(\d\)/.test(nm)) tip="Er staat (1) in de naam: je uploadt een gedownloade kopie. Bewaar het bestand zelf in je map Remediëring.";
  else if(/opgave|-v\d/i.test(nm)) tip="Je uploadt nog de opgave: bewaar eerst met de juiste naam (Opslaan als).";
  res.push(item(okName, `Bestandsnaam: ${nm}`, okName? "" : `verwacht '${expectName}'`, tip, 1));
  if(!/\.docx$/i.test(nm)) return {res:res.concat([item(false, /\.doc$/i.test(nm)? "Dit is een oud Word-bestand (.doc)" : "Dit is geen Word-bestand (.docx)", "", "Bewaar als Word-document (.docx).")]), meta:{}};
  let F; try{ F=await unzip(await file.arrayBuffer()); if(!F["word/document.xml"]) throw 0; }catch(e){ return {res:res.concat([item(false,"Ik kan dit bestand niet openen","","Is het wel bewaard als Word-document (.docx)?")]), meta:{}}; }
  const meta=props(F), mk=meta.mark.split("|");
  if(mk.length===3 && mk[1]!==ex.id) return {res:res.concat([item(false, `Dit is de opgave van oefening ${mk[1]}, niet van ${ex.id}`, "", "Upload het bestand van deze oefening.")]), meta};
  let v = mk.length===3? +mk[2].slice(1) : -1;
  try{
    const D=dmodel(F);
    if(v<0){ const txt=normT(bodyPars(D).slice(0,4).map(ptext).join(" ")); v=ex.v.findIndex(x=>txt.includes(normT(x.title))); meta.noMark=true; }
    meta.variant=v; const V=ex.v[Math.max(0,v)];
    for(const m of ex.mods){ try{ res.push(...C[m](D, V, ex.mods)); }catch(e){ console.error(m, e); res.push(item(false, `Onderdeel '${m}' kon niet nagekeken worden`, "", "Kijk na of je het juiste bestand uploadt.", 2)); } }
    return {res, meta};
  }catch(e){ console.error(e); return {res:res.concat([item(false,"Er liep iets mis bij het nakijken","","Kijk na of je het juiste bestand uploadt. Lukt het niet, vraag hulp aan je leerkracht.")]), meta}; }
}
return { check, norm };
})();
