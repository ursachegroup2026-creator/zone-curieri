/**
 * Zone curieri – primește zonele trimise de pe pagina curierilor și le scrie în acest Google Sheet.
 *
 * Foaia „Trasee”: un rând pe traseu (Traseu, Indicativ, Nume, Telefon, Actualizat).
 *   Când pleacă un curier, schimbi DOAR Indicativ/Nume/Telefon pe rândul traseului.
 *   Zonele rămân pe traseu.
 * Foaia „Zone”: un rând pe stradă (Traseu, Localitate, Stradă, Numere, Tip, Trimis de, Data).
 *   Când un curier trimite din nou, zonele traseului lui se înlocuiesc cu lista nouă.
 *
 * Linkul pentru curieri este chiar adresa /exec a acestui script.
 *
 * Instalare: Extensions → Apps Script → lipești tot codul → Deploy → New deployment →
 * Web app, Execute as: Me, Who has access: Anyone → Deploy → copiezi URL-ul /exec.
 */

const T_SHEET = 'Trasee';
const Z_SHEET = 'Zone';
const T_HEAD = ['Traseu', 'Indicativ', 'Nume', 'Telefon', 'Actualizat'];
const Z_HEAD = ['Traseu', 'Localitate', 'Stradă', 'Numere', 'Tip', 'Trimis de', 'Data'];
const IND_RE = /^[A-Z]{2}-[A-Z]{2}-\d{2,4}$/;
const TIPURI = ['ambele', 'fizice', 'juridice'];
const MAX_ZONE = 300;

function sheet_(name, head) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), head.length).setNumberFormat('@'); // text: 1-50, 07xx rămân cum sunt scrise
  }
  return sh;
}

function rows_(sh) {
  const n = sh.getLastRow();
  return n < 2 ? [] : sh.getRange(2, 1, n - 1, sh.getLastColumn()).getValues();
}

function clean_(v, max) {
  return String(v == null ? '' : v).replace(/[\r\n\t]+/g, ' ').replace(/^[=+\-@]+/, '').trim().slice(0, max);
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function nextCod_(trasee) {
  const used = new Set(trasee.map(r => String(r[0]).toUpperCase()));
  let n = 1;
  while (used.has('T' + String(n).padStart(2, '0'))) n++;
  return 'T' + String(n).padStart(2, '0');
}

/** GET ?ind=SV-ND-612 → traseul și zonele curierului, ca să le poată corecta. */
function doGet(e) {
  // fără ?ind= → pagina pentru curieri; cu ?ind= → datele curierului (JSON)
  if (!(e && e.parameter && e.parameter.ind)) {
    return HtmlService.createHtmlOutput(PAGE)
      .setTitle('Zonele mele')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  const ind = clean_(e && e.parameter && e.parameter.ind, 30).toUpperCase();
  if (!IND_RE.test(ind)) return out_({ ok: false, err: 'Indicativ invalid.' });
  const tr = rows_(sheet_(T_SHEET, T_HEAD)).find(r => String(r[1]).toUpperCase() === ind);
  if (!tr) return out_({ ok: true, traseu: null, zone: [] });
  const zone = rows_(sheet_(Z_SHEET, Z_HEAD))
    .filter(r => String(r[0]) === String(tr[0]))
    .map(r => ({ loc: r[1], str: r[2], num: r[3], tip: r[4] }));
  return out_({ ok: true, traseu: tr[0], nume: tr[2], zone });
}

/** POST {ind, nume, tel, tr, zone:[{loc,str,num,tip}]} → salvează. */
function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, err: 'Date invalide.' }); }

  const ind = clean_(d.ind, 30).toUpperCase();
  const nume = clean_(d.nume, 60);
  const tel = clean_(d.tel, 20);
  const trCerut = clean_(d.tr, 20).toUpperCase();
  if (!IND_RE.test(ind)) return out_({ ok: false, err: 'Indicativul trebuie să arate ca SV-ND-612.' });
  if (!nume) return out_({ ok: false, err: 'Scrie numele.' });
  const zone = (Array.isArray(d.zone) ? d.zone : []).slice(0, MAX_ZONE).map(z => ({
    loc: clean_(z.loc, 60), str: clean_(z.str, 80), num: clean_(z.num, 30),
    tip: TIPURI.indexOf(z.tip) >= 0 ? z.tip : 'ambele'
  })).filter(z => z.loc);
  if (!zone.length) return out_({ ok: false, err: 'Adaugă cel puțin o localitate.' });

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const tSh = sheet_(T_SHEET, T_HEAD), zSh = sheet_(Z_SHEET, Z_HEAD);
    const trasee = rows_(tSh);
    const now = new Date();
    let idx = trasee.findIndex(r => String(r[1]).toUpperCase() === ind);
    let cod;

    if (idx >= 0) {
      cod = String(trasee[idx][0]);
      tSh.getRange(idx + 2, 3, 1, 3).setValues([[nume, tel || trasee[idx][3], now]]);
    } else if (trCerut) {
      idx = trasee.findIndex(r => String(r[0]).toUpperCase() === trCerut);
      if (idx >= 0 && String(trasee[idx][1]).trim()) {
        return out_({ ok: false, err: 'Traseul ' + trCerut + ' are alt curier (' + trasee[idx][1] + '). Vorbește cu dispecerul.' });
      }
      cod = trCerut;
      if (idx >= 0) tSh.getRange(idx + 2, 2, 1, 4).setValues([[ind, nume, tel, now]]);
      else tSh.appendRow([cod, ind, nume, tel, now]);
    } else {
      cod = nextCod_(trasee);
      tSh.appendRow([cod, ind, nume, tel, now]);
    }

    // înlocuiește zonele traseului cu lista nouă
    const all = rows_(zSh);
    const keep = all.filter(r => String(r[0]) !== cod);
    const nou = zone.map(z => [cod, z.loc, z.str, z.num, z.tip, ind, now]);
    const data = keep.concat(nou);
    if (all.length) zSh.getRange(2, 1, all.length, Z_HEAD.length).clearContent();
    if (data.length) zSh.getRange(2, 1, data.length, Z_HEAD.length).setValues(data);

    return out_({ ok: true, traseu: cod, n: nou.length });
  } finally {
    lock.releaseLock();
  }
}

/* Pagina pentru curieri (nu modifica). */
const PAGE = "<!DOCTYPE html>\n<html lang=\"ro\">\n<head>\n<meta charset=\"utf-8\">\n<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">\n<title>Zonele mele – curieri</title>\n<meta name=\"robots\" content=\"noindex\">\n<link rel=\"preconnect\" href=\"https://fonts.googleapis.com\">\n<link rel=\"preconnect\" href=\"https://fonts.gstatic.com\" crossorigin>\n<link href=\"https://fonts.googleapis.com/css2?family=Schibsted+Grotesk:wght@400;500;700&display=swap\" rel=\"stylesheet\">\n<style>\n:root{color-scheme:light dark;--bg:light-dark(#e7e4df,#171513);--ink:light-dark(#141210,#eeeae4);--mute:light-dark(#5d5852,#a59f97);--panel:light-dark(#fff,#221f1c);--line:light-dark(#d3cec7,#37322d);--brick:light-dark(#c8371e,#ef6a50);--field:light-dark(#fff,#1b1917)}\n*{box-sizing:border-box;min-width:0}\nbody{margin:0;background:var(--bg);color:var(--ink);font:16px/1.5 \"Schibsted Grotesk\",system-ui,sans-serif;overflow-x:clip}\n.band{padding:clamp(22px,4vw,44px) max(5vw,16px)}\n.wrap{max-width:640px;margin:0 auto}\nh1{font-size:clamp(32px,7vw,46px);line-height:1.05;margin:0 0 10px}\n.lead{color:var(--mute);font-size:17px;margin:0}\n.steps{display:flex;flex-wrap:wrap;gap:0;margin-top:20px;border-top:2px solid var(--ink)}\n.steps div{flex:1 1 150px;padding:10px 12px 0 0;font-size:15px}\n.steps b{display:block;font-size:28px;line-height:1;color:var(--brick)}\n.panel{background:var(--panel);border:1px solid var(--line);padding:18px}\nlabel{display:block;font-size:14px;font-weight:500;margin:12px 0 4px}\nlabel small{font-weight:400;color:var(--mute)}\ninput,select,textarea{width:100%;font:inherit;font-size:16px;color:var(--ink);background:var(--field);border:1px solid var(--line);padding:10px;min-height:44px;border-radius:0}\ntextarea{min-height:110px;resize:vertical}\nbutton{font:inherit;font-size:15px;font-weight:500;min-height:44px;padding:8px 16px;border:1px solid var(--ink);background:transparent;color:var(--ink);cursor:pointer;border-radius:0}\nbutton.link{border:0;color:var(--brick);text-decoration:underline;padding:4px 6px;min-height:36px}\n:focus-visible{outline:3px solid var(--brick);outline-offset:2px}\n.row{display:flex;gap:8px;flex-wrap:wrap;margin-top:14px}\n.hint{font-size:13px;color:var(--mute);margin:6px 0 0}\n.blk{border:1px solid var(--line);padding:4px 12px 12px;margin-top:14px}\n.blk h3{font-size:15px;margin:10px 0 0;display:flex;justify-content:space-between;align-items:center}\npre{white-space:pre-wrap;background:var(--field);border:1px solid var(--line);padding:12px;font:14px/1.45 ui-monospace,Menlo,Consolas,monospace;max-height:260px;overflow:auto;margin:0}\na.wa{display:inline-flex;align-items:center;min-height:48px;padding:10px 20px;background:#1f7a4d;color:#fff;text-decoration:none;font-weight:700;font-size:17px}\na.wa[aria-disabled=true]{opacity:.45}\nbutton.main{background:var(--ink);color:var(--bg);font-size:17px;font-weight:700;min-height:50px;padding:10px 28px}\nbutton:disabled{opacity:.5}\n#res.ok{color:#1f7a4d;font-weight:500}#res.bad{color:var(--brick);font-weight:500}\ndetails{margin-top:16px}summary{cursor:pointer;min-height:44px;display:flex;align-items:center;color:var(--mute)}\n#toast{position:fixed;left:50%;bottom:20px;transform:translateX(-50%);background:var(--ink);color:var(--bg);padding:10px 14px;display:none;max-width:calc(100% - 32px)}\n</style>\n</head>\n<body>\n<header class=\"band\">\n <div class=\"wrap\">\n  <h1>Zonele mele</h1>\n  <p class=\"lead\">Trece indicativul tău și străzile pe care le faci la ridicări, apoi apasă „Salvează”. Poți reveni oricând să corectezi.</p>\n  <div class=\"steps\"><div><b>1</b>Indicativ și nume</div><div><b>2</b>Localități și străzi</div><div><b>3</b>Salvează</div></div>\n </div>\n</header>\n<main class=\"band\" style=\"padding-top:0\">\n <form class=\"wrap panel\" id=\"f\" autocomplete=\"off\">\n  <label for=\"ind\">Indicativul tău</label>\n  <input id=\"ind\" placeholder=\"SV-ND-6xx\" maxlength=\"30\">\n  <label for=\"nume\">Nume și prenume</label>\n  <input id=\"nume\" maxlength=\"60\">\n  <label for=\"tel\">Telefon <small>(opțional)</small></label>\n  <input id=\"tel\" type=\"tel\" maxlength=\"20\">\n  <label for=\"tr\">Traseu <small>(dacă îl știi, ex. T07)</small></label>\n  <input id=\"tr\" maxlength=\"20\">\n  <div id=\"blks\"></div>\n  <div class=\"row\"><button id=\"more\" type=\"button\">+ Altă localitate</button></div>\n  <div class=\"row\"><button id=\"save\" type=\"button\" class=\"main\">Salvează</button></div>\n  <p id=\"res\" class=\"hint\" role=\"status\" style=\"font-size:15px\"></p>\n  <details id=\"alt\"><summary>Nu merge salvarea? Trimite pe WhatsApp</summary>\n   <pre id=\"msg\"></pre>\n   <div class=\"row\"><a class=\"wa\" id=\"wa\" href=\"#\" target=\"_blank\" rel=\"noopener\">Trimite pe WhatsApp</a><button id=\"copy\" type=\"button\">Copiază mesajul</button></div>\n  </details>\n  <p class=\"hint\">Când trimiți din nou, lista ta de zone se înlocuiește cu cea nouă.</p>\n </form>\n</main>\n<div id=\"toast\" role=\"status\"></div>\n<script>\n{\n/* Numărul de WhatsApp al dispecerului, doar cifre, cu prefix de țară (ex. 40712345678).\n   Gol = WhatsApp îl lasă pe curier să aleagă conversația. */\nconst DISPECER='';\n/* Adresa scriptului Google (Deploy → Web app), se termină în /exec. Gol = doar WhatsApp. */\nconst API='https://script.google.com/macros/s/AKfycbzO8F6_KKHNPiiM-pZG0bJD-SIPWq9t0pnLD_0Tn6-glJzq-4-pES1OcGL3oOVzptqc/exec';\n\nconst $=id=>document.getElementById(id);\nconst esc=s=>String(s??'').replace(/[&<>\"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','\"':'&quot;',\"'\":'&#39;'}[c]));\nconst TIP={ambele:'Ambele',fizice:'Doar persoane fizice',juridice:'Doar persoane juridice'};\nconst LS='zoneCurier.v1';\nlet C={ind:'',nume:'',tel:'',tr:'',b:[{loc:'',tip:'ambele',str:''}]};\ntry{const s=JSON.parse(localStorage.getItem(LS)||'null');if(s&&Array.isArray(s.b)&&s.b.length)C=s}catch{}\nconst save=()=>{try{localStorage.setItem(LS,JSON.stringify(C))}catch{}};\nlet tt=0;const toast=m=>{const t=$('toast');t.textContent=m;t.style.display='block';clearTimeout(tt);tt=setTimeout(()=>t.style.display='none',5000)};\n\nfunction text(){\n const L=['ZONE CURIER','Indicativ: '+C.ind.trim().toUpperCase(),'Nume: '+C.nume.trim()];\n if(C.tel.trim())L.push('Telefon: '+C.tel.trim());\n if(C.tr.trim())L.push('Traseu: '+C.tr.trim().toUpperCase());\n C.b.filter(b=>b.loc.trim()).forEach(b=>{\n  L.push('# '+b.loc.trim()+' | '+b.tip);\n  const s=b.str.split('\\n').map(x=>x.trim()).filter(Boolean);\n  if(s.length)s.forEach(x=>L.push(x));else L.push('(toată localitatea)');\n });\n return L.join('\\n');\n}\nfunction blocks(){\n $('blks').innerHTML=C.b.map((b,i)=>`<div class=\"blk\" data-i=\"${i}\"><h3>Localitatea ${i+1}${C.b.length>1?'<button type=\"button\" class=\"link\" data-rm>Scoate</button>':''}</h3>\n <label for=\"l${i}\">Localitate</label><input id=\"l${i}\" data-k=\"loc\" maxlength=\"60\" value=\"${esc(b.loc)}\" placeholder=\"ex. Suceava\">\n <label for=\"s${i}\">Străzi <small>(câte una pe rând; numerele după virgulă)</small></label><textarea id=\"s${i}\" data-k=\"str\" placeholder=\"Tineretului, 1-50&#10;Ștefan cel Mare, pare\">${esc(b.str)}</textarea>\n <p class=\"hint\">Gol = toată localitatea.</p>\n <label for=\"p${i}\">Tip ridicare</label><select id=\"p${i}\" data-k=\"tip\">${Object.entries(TIP).map(([k,v])=>`<option value=\"${k}\"${b.tip===k?' selected':''}>${v}</option>`).join('')}</select></div>`).join('');\n}\nfunction upd(){\n const m=text();$('msg').textContent=m;\n $('wa').href='https://wa.me/'+DISPECER.replace(/\\D/g,'')+'?text='+encodeURIComponent(m);\n $('wa').setAttribute('aria-disabled',C.ind.trim()&&C.nume.trim()&&C.b.some(b=>b.loc.trim())?'false':'true');\n}\n['ind','nume','tel','tr'].forEach(k=>{$(k).value=C[k]||'';$(k).addEventListener('input',()=>{C[k]=$(k).value;save();upd()})});\n$('blks').addEventListener('input',e=>{const k=e.target.dataset.k;if(!k)return;C.b[+e.target.closest('.blk').dataset.i][k]=e.target.value;save();upd()});\n$('blks').addEventListener('change',e=>{if(e.target.dataset.k==='tip'){C.b[+e.target.closest('.blk').dataset.i].tip=e.target.value;save();upd()}});\n$('blks').addEventListener('click',e=>{if(!e.target.closest('[data-rm]'))return;C.b.splice(+e.target.closest('.blk').dataset.i,1);save();blocks();upd()});\n$('more').addEventListener('click',()=>{C.b.push({loc:'',tip:'ambele',str:''});save();blocks();upd();$('l'+(C.b.length-1)).focus()});\n$('wa').addEventListener('click',e=>{if($('wa').getAttribute('aria-disabled')==='true'){e.preventDefault();toast('Completează indicativul, numele și cel puțin o localitate.')}});\n$('copy').addEventListener('click',async()=>{try{await navigator.clipboard.writeText(text());toast('Mesajul a fost copiat. Lipește-l în WhatsApp la dispecer.')}catch{toast('Nu s-a putut copia. Selectează textul și copiază-l.')}});\n$('f').addEventListener('submit',e=>e.preventDefault());\n\nfunction res(m,cls){const r=$('res');r.textContent=m;r.className='hint '+(cls||'')}\nfunction zoneList(){\n const z=[];C.b.filter(b=>b.loc.trim()).forEach(b=>{\n  const s=b.str.split('\\n').map(x=>x.trim()).filter(Boolean);\n  if(!s.length)z.push({loc:b.loc.trim(),str:'',num:'',tip:b.tip});\n  s.forEach(l=>{const i=l.indexOf(',');z.push({loc:b.loc.trim(),str:(i<0?l:l.slice(0,i)).trim(),num:i<0?'':l.slice(i+1).trim(),tip:b.tip})});\n });return z;\n}\nif(!API){$('save').hidden=true;$('alt').open=true}\n$('save').addEventListener('click',async()=>{\n if(!C.ind.trim()||!C.nume.trim()||!C.b.some(b=>b.loc.trim())){res('Completează indicativul, numele și cel puțin o localitate.','bad');return}\n $('save').disabled=true;res('Se salvează…');\n try{\n  const r=await fetch(API,{method:'POST',body:JSON.stringify({ind:C.ind.trim().toUpperCase(),nume:C.nume.trim(),tel:C.tel.trim(),tr:C.tr.trim().toUpperCase(),zone:zoneList()})});\n  const j=await r.json();\n  if(j.ok){C.tr=j.traseu;$('tr').value=j.traseu;save();res('Salvat: '+j.n+' zone pe traseul '+j.traseu+'. Mulțumim!','ok')}\n  else res(j.err||'Nu s-a putut salva.','bad');\n }catch{res('Nu s-a putut salva (internet?). Încearcă din nou sau trimite pe WhatsApp mai jos.','bad');$('alt').open=true}\n finally{$('save').disabled=false}\n});\n/* dacă telefonul nu are nimic salvat, aduce zonele existente ale curierului */\n$('ind').addEventListener('change',async()=>{\n const ind=C.ind.trim().toUpperCase();\n if(!API||!/^[A-Z]{2}-[A-Z]{2}-\\d{2,4}$/.test(ind)||C.b.some(b=>b.loc.trim()||b.str.trim()))return;\n try{\n  const j=await (await fetch(API+'?ind='+encodeURIComponent(ind))).json();\n  if(!j.ok||!j.traseu||!j.zone.length)return;\n  const g={};j.zone.forEach(z=>{const k=z.loc+'|'+z.tip;(g[k]=g[k]||{loc:String(z.loc),tip:TIP[z.tip]?z.tip:'ambele',l:[]}).l.push(z.str?(z.str+(z.num?', '+z.num:'')):'')});\n  C.b=Object.values(g).map(x=>({loc:x.loc,tip:x.tip,str:x.l.filter(Boolean).join('\\n')}));\n  C.tr=String(j.traseu);$('tr').value=C.tr;if(!C.nume&&j.nume){C.nume=String(j.nume);$('nume').value=C.nume}\n  save();blocks();upd();res('Am adus zonele tale deja salvate ('+j.zone.length+'). Corectează și apasă Salvează.','ok');\n }catch{}\n});\nblocks();upd();\n}\n</script>\n</body>\n</html>\n";
