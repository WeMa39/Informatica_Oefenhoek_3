/* =====================================================================
   NAKIJKEN IN DE BROWSER (.docx) voor de Word-remediëring trimester 1.
   Er wordt niets verstuurd of bewaard. Elke controle geeft {ok, t (wat), tip, w (gewicht)}.
   Regels overgenomen uit remediering_bibliotheek.py (W, 14/12/2026), strenger waar nodig.
   ===================================================================== */
"use strict";
const NK = (() => {
const norm = n => String(n||"").toLowerCase().replace(/\s+/g," ").trim();
const normT = n => norm(String(n||"").replace(/[‘’´`]/g,"'").replace(/[“”]/g,'"').replace(/[‐-―]/g,"-").replace(/ /g," "));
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
const item = (ok, t, fout, tip, w=1) => ({ok, t: ok? t : t + (fout? " – " + fout : ""), tip: ok? "" : (tip||""), w});
const fmt = n => String(Math.round(n*10)/10).replace(".",",");

function props(F){
  const core=xml(F["docProps/core.xml"]), app=xml(F["docProps/app.xml"]), cus=xml(F["docProps/custom.xml"]);
  const t = (d, n) => { const e=all(d,n)[0]; return e? e.textContent.trim() : ""; };
  const mark = all(cus,"property").filter(p=>p.getAttribute("name")==="oefenhoek").map(p=>p.textContent.trim())[0] || "";
  return { lastBy:t(core,"lastModifiedBy"), creator:t(core,"creator"), modified:t(core,"modified"), app:t(app,"Application"), totalTime: t(app,"TotalTime")===""? null : +t(app,"TotalTime"), mark };
}

/* ---------- het Word-document ---------- */
function dmodel(F){
  const doc=xml(F["word/document.xml"]), body=all(doc,"body")[0];
  const st=xml(F["word/styles.xml"]), styles={};
  // themalettertypes (Calibri, Cambria, ...) voor wie de themafonts niet wijzigt
  const th=xml(F[Object.keys(F).find(k=>/^word\/theme\/theme\d*\.xml$/.test(k))]);
  const tf = n => { const f=all(th,n)[0], l=f&&kid(f,"latin"); return l? atL(l,"typeface") : null; };
  const themeFont = { minor: tf("minorFont"), major: tf("majorFont") };
  const rfont = rpr => { const rf=kid(rpr,"rFonts"); if(!rf) return null; const a=atL(rf,"ascii")||atL(rf,"hAnsi"); if(a) return a;
    const t=atL(rf,"asciiTheme")||atL(rf,"hAnsiTheme"); return t? (/major/i.test(t)? themeFont.major : themeFont.minor) : null; };
  const rsize = rpr => { const s=kid(rpr,"sz"); return s? +atL(s,"val")/2 : null; };
  for(const s of all(st,"style")){
    const id=atL(s,"styleId"), nm=kid(s,"name"), bo=kid(s,"basedOn"), rpr=kid(s,"rPr"), ppr=kid(s,"pPr");
    const np=ppr&&kid(ppr,"numPr"), jc=ppr&&kid(ppr,"jc");
    styles[id]={ id, type:atL(s,"type"), name:norm(nm? atL(nm,"val") : id), basis: bo? atL(bo,"val") : null, font: rpr? rfont(rpr) : null, size: rpr? rsize(rpr) : null,
      numId: np&&kid(np,"numId")? atL(kid(np,"numId"),"val") : null, jc: jc? atL(jc,"val") : null };
  }
  const dr=all(st,"rPrDefault")[0], drp=dr&&kid(dr,"rPr");
  const dd={ font: (drp&&rfont(drp)) || themeFont.minor, size: (drp&&rsize(drp)) || 10 };
  // nummering: numId -> soort per niveau
  const nb=xml(F["word/numbering.xml"]), abs={}, nums={};
  for(const a of all(nb,"abstractNum")){ const o={}; for(const l of kids(a,"lvl")){ const f=kid(l,"numFmt"); o[atL(l,"ilvl")]= f? atL(f,"val") : "decimal"; } abs[atL(a,"abstractNumId")]=o; }
  for(const n of all(nb,"num")){ const a=kid(n,"abstractNumId"); nums[atL(n,"numId")]= a? abs[atL(a,"val")]||{} : {}; }
  return { F, doc, body, styles, dd, nums, themeFont };
}
const ptext = p => all(p,"t").map(t=>t.textContent).join("");
const pPr = p => kid(p,"pPr");
const pStyle = p => { const pp=pPr(p), s=pp&&kid(pp,"pStyle"); return s? atL(s,"val") : null; };
function chain(D, sid, key){ let n=0; while(sid && n<12){ const s=D.styles[sid]; if(!s) break; if(s[key]!==null && s[key]!==undefined) return s[key]; sid=s.basis; n++; } return null; }
function level(D, p){ const sid=pStyle(p); if(!sid) return 0; const s=D.styles[sid]||{name:norm(sid)};
  const m=(s.name||"").match(/^(?:heading|kop)\s*(\d)$/) || String(sid).match(/^(?:heading|kop)(\d)$/i); return m? +m[1] : 0; }
const isTocStyle = (D, p) => { const sid=pStyle(p)||"", nm=(D.styles[sid]||{}).name||""; return /^(toc|inhopg|contents)\s*\d/i.test(sid) || /^(toc|inhopg|inhoudsopgave|contents)\s*\d/.test(nm); };
const anc = (el, tag) => { for(let x=el.parentElement; x; x=x.parentElement) if(x.localName===tag) return x; return null; };
const inTable = el => { for(let x=el.parentElement; x; x=x.parentElement) if(x.localName==="tbl") return true; return false; };
const inSdt = el => { for(let x=el.parentElement; x; x=x.parentElement) if(x.localName==="sdt") return true; return false; };
const bodyPars = D => all(D.body,"p").filter(p=>!inTable(p));
const headingLike = t => /^\d+(\.\d+)*\.?\s+\S/.test(t.trim());

/* ---------- de controles per onderdeel (elk onderdeel weegt samen 2) ---------- */
const C = {
 marges(D, V){
  const secs=all(D.body,"sectPr"), want=V.cmn, fout=new Set(); let found=0;
  for(const sp of secs){ const pm=kid(sp,"pgMar"); if(!pm) continue; found++;
    for(const [k,nm] of [["top","boven"],["bottom","onder"],["left","links"],["right","rechts"]]){ const v=Math.abs(+atL(pm,k))/566.929; if(!(Math.abs(v-want)<=0.1)) fout.add(`${nm} ${fmt(v)} cm`); } }
  return [item(found && !fout.size, `Alle marges zijn ${V.cm} cm`, found? "nu: "+[...fout].join(", ") : "geen marges gevonden", "Indeling › Marges › Aangepaste marges: typ bij boven, onder, links en rechts "+V.cm+".", 2)];
 },
 stijlen(D, V){
  const pars=bodyPars(D).filter(p=>!isTocStyle(D,p) && !inSdt(p)), byText={};
  for(const p of pars){ const t=normT(ptext(p)); (byText[t]=byText[t]||[]).push(p); }
  const res=[];
  for(const [lv,list,n] of [[1,V.h1,"hoofdtitels"],[2,V.h2,"ondertitels"]]){
    const bad=list.filter(t=>!(byText[normT(t)]||[]).some(p=>level(D,p)===lv));
    res.push(item(!bad.length, `Alle ${list.length} ${n} hebben de stijl Kop ${lv}`, `nog niet: ${bad.slice(0,3).map(t=>"'"+t+"'").join(", ")}${bad.length>3? " en nog "+(bad.length-3) : ""}`,
      `Klik in de titel › Start › Stijlen › Kop ${lv}. ${lv===1? "Hoofdtitels hebben één cijfer (1. …)." : "Ondertitels hebben twee cijfers (1.1 …)."}`, 1));
  }
  return res;
 },
 inhoud(D, V){
  const isTocInstr = s => /^\s*TOC\b/i.test(s||"");
  const instr = all(D.body,"instrText").filter(i=>isTocInstr(i.textContent)), simple=all(D.body,"fldSimple").filter(f=>isTocInstr(atL(f,"instr")));
  const sdts = all(D.body,"sdt").filter(s=>all(s,"docPartGallery").some(g=>/table of contents/i.test(atL(g,"val")||"")));
  const has = instr.length || simple.length || sdts.length;
  const res=[item(!!has, "Er staat een automatische inhoudsopgave", "niet gevonden", "Verwijzingen › Inhoudsopgave › Automatische tabel 1. Typ de inhoudsopgave niet zelf.", 1)];
  if(!has) return res.concat([item(false,"De inhoudsopgave toont je titels","","",0.5), item(false,"De inhoudsopgave staat vóór de eerste hoofdtitel","","",0.5)]);
  const tocTxt = normT(sdts.map(ptext).join(" ") + " " + bodyPars(D).filter(p=>isTocStyle(D,p)).map(ptext).join(" ") + " " + (instr[0]? ptext(anc(instr[0],"p")||instr[0]) : ""));
  const shown = V.h1.filter(t=>tocTxt.includes(normT(t))).length;
  res.push(item(shown===V.h1.length, "De inhoudsopgave toont je titels", shown? `er ontbreken nog ${V.h1.length-shown} hoofdtitels` : "ze is (nog) leeg", "Geef eerst de titels Kop 1 en Kop 2. Klik dan in de inhoudsopgave › Tabel bijwerken › Hele tabel bijwerken.", 0.5));
  const top = el => { let x=el; while(x && x.parentElement!==D.body) x=x.parentElement; return x; };
  const ch=[...D.body.children], tocEl=top(sdts[0]||instr[0]||simple[0]);
  const h1 = ch.find(c=>c.localName==="p" && normT(ptext(c))===normT(V.h1[0]) && !isTocStyle(D,c));
  res.push(item(!!h1 && ch.indexOf(tocEl) < ch.indexOf(h1), "De inhoudsopgave staat vóór de eerste hoofdtitel", "ze staat op een andere plaats", `Zet de inhoudsopgave op een lege lijn vóór '${V.h1[0]}'.`, 0.5));
  return res;
 },
 lettertype(D, V){
  let tot=0, okf=0, oks=0; const fonts={}, sizes={};
  for(const p of bodyPars(D)){ const t=ptext(p).trim();
    if(t.length<40 || level(D,p) || isTocStyle(D,p) || inSdt(p) || headingLike(t)) continue;
    const sid=pStyle(p)||"Normal";
    for(const r of all(p,"r")){ const n=all(r,"t").map(x=>x.textContent).join("").length; if(!n) continue;
      const rpr=kid(r,"rPr"); let f=null, s=null;
      if(rpr){ const rf=kid(rpr,"rFonts"); if(rf){ f=atL(rf,"ascii")||atL(rf,"hAnsi"); const th=atL(rf,"asciiTheme")||atL(rf,"hAnsiTheme"); if(!f && th) f=/major/i.test(th)? D.themeFont.major : D.themeFont.minor; }
        const sz=kid(rpr,"sz"); if(sz) s=+atL(sz,"val")/2; }
      if(!f) f=chain(D,sid,"font")||D.dd.font; if(s===null) s=chain(D,sid,"size")||D.dd.size;
      tot+=n; if(norm(f)===norm(V.font)) okf+=n; if(Math.abs(s-V.pt)<0.1) oks+=n;
      fonts[f]=(fonts[f]||0)+n; sizes[s]=(sizes[s]||0)+n; } }
  if(!tot) return [item(false,"Lopende tekst gevonden","","Is dit wel je opgave?",2)];
  const top = o => Object.entries(o).sort((a,b)=>b[1]-a[1])[0][0];
  return [item(okf/tot>=0.95, `De lopende tekst staat in ${V.font}`, `ik zie vooral ${top(fonts)}`, `Selecteer de tekst (Ctrl+A selecteert alles) › Start › lettertype ${V.font}.`, 1),
          item(oks/tot>=0.95, `De lopende tekst is ${V.pt} pt`, `ik zie vooral ${fmt(+top(sizes))} pt`, `Selecteer de tekst › Start › tekengrootte ${V.pt}.`, 1)];
 },
 tabel(D, V){
  const tbls=all(D.body,"tbl").filter(t=>!inTable(t));
  if(!tbls.length) return [item(false,"Er staat een tabel in je document","","Invoegen › Tabel › kies 3 kolommen en 4 rijen.",2)];
  const want=V.cells.flat().map(normT);
  const sc = t => { const trs=kids(t,"tr"), cells=trs.flatMap(tr=>kids(tr,"tc").map(tc=>normT(ptext(tc)))); return { t, trs, ncol: Math.max(0,...trs.map(tr=>kids(tr,"tc").length)), cells, hit: want.filter(w=>cells.includes(w)).length }; };
  const S=tbls.map(sc).sort((a,b)=>b.hit-a.hit)[0];
  const dimOk = S.trs.length===4 && S.ncol===3;
  const miss = want.filter(w=>!S.cells.includes(w)).map(w=>V.cells.flat()[want.indexOf(w)]);
  const r0=S.trs[0], bold = r0 && all(r0,"b").some(b=>!/^(0|false|off)$/i.test(atL(b,"val")||"1"));
  const shd = r0 && all(r0,"shd").some(s=>{ const f=(atL(s,"fill")||"").toLowerCase(); return f && f!=="auto" && f!=="ffffff"; });
  const tp=kid(S.t,"tblPr"), ts=tp&&kid(tp,"tblStyle"), lk=tp&&kid(tp,"tblLook");
  const styled = ts && !/^(tablegrid|tabelraster|normaltable|standaardtabel)$/i.test(atL(ts,"val")||"") && lk && (atL(lk,"firstRow")==="1" || atL(lk,"firstRow")==="true" || ((parseInt(atL(lk,"val")||"0",16))&0x20));
  return [item(dimOk, "De tabel heeft 3 kolommen en 4 rijen", `nu ${S.trs.length} rijen en ${S.ncol} kolommen`, "Invoegen › Tabel › 3×4. Een rij te veel? Rechtermuisknop › Verwijderen › Rij verwijderen.", 0.6),
          item(!miss.length, "Alle gegevens staan in de juiste cellen", `niet gevonden: ${miss.slice(0,4).join(", ")}${miss.length>4? " …" : ""}`, `Typ elk woord in een eigen cel (met Tab naar de volgende cel): ${V.kop}; ${V.rijen}.`, 0.8),
          item(!!(bold||shd||styled), "De eerste rij is opgemaakt (vet of opvulkleur)", "nog niet", "Selecteer de eerste rij › Start › Vet, of Tabelontwerp › Arcering.", 0.6)];
 },
 voettekst(D, V){
  const fs=Object.keys(D.F).filter(k=>/^word\/footer\d*\.xml$/.test(k)).map(k=>xml(D.F[k]));
  if(!fs.length) return [item(false,"Er is een voettekst","","Dubbelklik onderaan een pagina om de voettekst te openen.",2)];
  const txt=normT(fs.map(f=>ptext(f)).join(" "));
  const page=fs.some(f=>all(f,"instrText").some(i=>/\bPAGE\b/.test(i.textContent)) || all(f,"fldSimple").some(s=>/\bPAGE\b/.test(atL(s,"instr")||"")));
  return [item(txt.includes(normT(V.voet)), `In de voettekst staat '${V.voet}'`, "niet gevonden", `Dubbelklik onderaan een pagina en typ ${V.voet}.`, 1),
          item(page, "In de voettekst staat een automatisch paginanummer", "niet gevonden (typ het nummer niet zelf)", "Klik in de voettekst achter je tekst › Koptekst en voettekst › Paginanummer › Huidige positie › Normaal nummer.", 1)];
 },
 opsomming(D, V){
  const pars=bodyPars(D), bad=[], nr=[];
  for(const it of V.items){ const p=pars.find(x=>normT(ptext(x))===normT(it) && !isTocStyle(D,x)); if(!p){ bad.push(it); continue; }
    const pp=pPr(p), np=pp&&kid(pp,"numPr"); let numId=np&&kid(np,"numId")? atL(kid(np,"numId"),"val") : null; const il=np&&kid(np,"ilvl")? atL(kid(np,"ilvl"),"val") : "0";
    if(numId===null) numId=chain(D,pStyle(p),"numId");
    if(!numId || numId==="0"){ bad.push(it); continue; }
    const f=(D.nums[numId]||{})[il]||"bullet"; if(f!=="bullet") nr.push(it); }
  if(bad.length) return [item(false, `De vier lijnen onder '${V.lijstkop}' hebben opsommingstekens`, `nog niet bij: ${bad.join(", ")}`, "Selecteer de vier lijnen › Start › Opsommingstekens.", 2)];
  return [item(!nr.length, `De vier lijnen onder '${V.lijstkop}' hebben opsommingstekens`, "je koos nummering (1, 2, 3) in plaats van opsommingstekens", "Selecteer de lijnen › Start › Opsommingstekens (het knopje links van Nummering).", 2)];
 },
 afbeelding(D, V){
  const pics=all(D.body,"drawing").filter(d=>all(d,"pic").length);
  if(!pics.length) return [item(false,"Er staat een afbeelding in je document","","Invoegen › Afbeeldingen › Onlineafbeeldingen (of een eigen foto).",2)];
  const one = d => { const host=kid(d,"inline")||kid(d,"anchor"), ext=host&&kid(host,"extent"), cm=ext? +atL(ext,"cx")/360000 : 0; let c=false;
    if(host&&host.localName==="inline"){ const p=anc(d,"p"); const pp=p&&pPr(p), jc=pp&&kid(pp,"jc"); c = (jc? atL(jc,"val") : chain(D,pStyle(p),"jc"))==="center"; }
    else { const ph=host&&kid(host,"positionH"), al=ph&&kid(ph,"align"); c = !!al && al.textContent.trim()==="center"; }
    return {cm, c, ok: Math.abs(cm-V.bwn)<=0.8}; };
  const R=pics.map(one).sort((a,b)=>(b.ok+b.c)-(a.ok+a.c))[0];
  return [item(true,"Er staat een afbeelding in je document","","",1),
          item(R.ok, `De afbeelding is ongeveer ${V.bw} cm breed`, `ze is ${fmt(R.cm)} cm breed`, `Klik op de afbeelding › Afbeeldingsopmaak › Grootte › breedte ${V.bw} cm (laat de hoogte meeschalen).`, 0.5),
          item(R.c, "De afbeelding is gecentreerd", "nog niet", "Klik op de afbeelding › Start › Centreren (Ctrl+E).", 0.5)];
 },
};

async function check(file, ex, expectName){
  const res=[], nm=file.name, ext="docx";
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
    if(v<0){ const first=normT(bodyPars(D).map(ptext).find(t=>t.trim())||""); v=ex.v.findIndex(x=>first.includes(normT(x.title))); meta.noMark=true; }
    meta.variant=v; const V=ex.v[Math.max(0,v)];
    for(const m of ex.mods) res.push(...C[m](D, V));
    return {res, meta};
  }catch(e){ console.error(e); return {res:res.concat([item(false,"Er liep iets mis bij het nakijken","","Kijk na of je het juiste bestand uploadt. Lukt het niet, vraag hulp aan je leerkracht.")]), meta}; }
}
return { check, norm };
})();
