/* ===================== RAP → RAB (V1) =====================
   Sumber kebenaran = objek P (proyek). RAP per item dihitung calc(); RAB/sat = ceil(RAP/sat × (1+margin)).
   Excel TS/STAFF/ADMIN memakai makeXlsx V7 apa adanya; ADMIN diisi otomatis lewat m.rap (rapPrefill / buildRapSheets). */
const RAP_VER=1,LSK='rap_v1_proyek';
const RAP_TODAY=()=>{const d=new Date();return new Date(Date.UTC(d.getFullYear(),d.getMonth(),d.getDate()))};
const hk=(n,s)=>String(n??'').trim().toLowerCase()+'|'+String(s??'').trim().toLowerCase();
const katOf=s=>/^A\./.test(s)?'Upah':/^C\./.test(s)?'Alat':'Bahan';
const KATS=['Upah','Bahan','Alat'];
/* katalog per kode */
let CAT={},CATROWS=AHSP_KAT;function setCat(rows){CATROWS=rows;CAT={};rows.forEach(x=>{const c=String(x[0]).trim();if(!c)return;const o=CAT[c]||(CAT[c]={code:c,name:x[1],sat:x[2],comps:[]});o.comps.push({kat:katOf(String(x[3])),kode:x[4],name:String(x[5]).trim(),sat:String(x[6]).trim(),koef:+x[7]||0,harga:x[8]==null||x[8]===''?null:+x[8],note:x[9]||''})});}
setCat(AHSP_KAT);
/* angka: format Indonesia & internasional. money=true: "1.500" = 1500; selain itu "1.5" = 1,5 */
function num(v,money){if(typeof v==='number')return isFinite(v)?v:NaN;let s=String(v??'').replace(/\s|Rp\.?/gi,'');if(s==='')return NaN;
 const neg=/^\(.*\)$/.test(s)||/^-/.test(s);s=s.replace(/[()\-+]/g,'');if(!/^[\d.,]+$/.test(s))return NaN;
 const d=s.lastIndexOf('.'),c=s.lastIndexOf(',');let r;
 if(d>=0&&c>=0)r=d>c?s.replace(/,/g,''):s.replace(/\./g,'').replace(',','.');
 else if(c>=0)r=(s.match(/,/g).length>1)?s.replace(/,/g,''):s.replace(',','.');
 else if(d>=0)r=(s.match(/\./g).length>1||(money&&/^\d{1,3}\.\d{3}$/.test(s)))?s.replace(/\./g,''):s;
 else r=s;const n=parseFloat(r);return isNaN(n)?NaN:(neg?-n:n)}
const fm=n=>(Math.round(n)||0).toLocaleString('id-ID'),f2=n=>(+(+n||0).toFixed(4)).toLocaleString('id-ID',{maximumFractionDigits:4});
const ceilTo=(x,st)=>{st=st>0?st:1;const y=Math.round(x*1e6)/1e6;return Math.ceil(y/st-1e-9)*st};/* = CEILING(ROUND(x,6),st) di template */
const splitPel=p=>{const o=[];String(p||'').split(/[,;:]/).map(x=>x.trim()).filter(Boolean).forEach(x=>{if(!o.some(y=>y.toLowerCase()===x.toLowerCase()))o.push(x)});return o};

let P=null;
function blank(){const t0=new Date();setCat(AHSP_KAT);return{v:RAP_VER,cat:null,meta:{client:'',project:'',quo:'',date:'',addr1:'',addr2:''},margin:15,rs:100,overhead:0,disc:0,rg:0,
 d1:iso(t0),d2:iso(new Date(t0.getFullYear(),t0.getMonth(),t0.getDate()+41)),pel:'Pak Alfa, Pak Beta, Pak Charlie',termin:defTermin(4),hsd:{},
 secs:[{L:'A',name:'PEKERJAAN PERSIAPAN',items:[]}]}}
const newItem=()=>({code:'',name:'',spec:'',vol:1,sat:'ls',comps:[],upOv:null,mtOv:null,rabOv:null,pel:'',s:1,f:1});
/* harga dasar: pastikan ada entri untuk komponen */
function ensureH(c,harga,src){const k=hk(c.name,c.sat);if(!P.hsd[k])P.hsd[k]={kat:c.kat,name:c.name,sat:c.sat,harga:harga==null?null:harga,src:src||'Manual'};return P.hsd[k]}
function applyCode(it,code){const C=CAT[code];if(!C)return false;it.code=code;if(!it.name)it.name=C.name;if(!it.sat||it.sat==='ls'||it.sat===C.sat)it.sat=C.sat;
 it.comps=C.comps.map(c=>{ensureH(c,c.harga,c.harga==null?'AHSP (harga kosong: '+(c.note||'isi manual')+')':'AHSP referensi');return{kat:c.kat,name:c.name,sat:c.sat,koef:c.koef,src:'AHSP',ak:c.koef}});it.upOv=null;it.mtOv=null;return true}
function calc(it){let upC=0,mtC=0;const miss=[];
 const cs=(it.comps||[]).map(c=>{const h=P.hsd[hk(c.name,c.sat)],hg=h&&h.harga>0?+h.harga:0,kf=+c.koef||0;if(!(hg>0)&&kf>0)miss.push(c.name+' ('+c.sat+')');const b=kf*hg;if(c.kat==='Upah')upC+=b;else mtC+=b;return{...c,harga:hg,biaya:b}});
 const up=it.upOv!=null?+it.upOv:upC,mt=it.mtOv!=null?+it.mtOv:mtC,rap=up+mt,m=+P.margin||0,rabA=rap>0?ceilTo(rap*(1+m/100),+P.rs||1):0,rab=it.rabOv!=null?+it.rabOv:rabA,vol=+it.vol||0;
 return{cs,upC,mtC,up,mt,rap,rab,rabA,vol,miss,jRap:rap*vol,jRab:rab*vol}}
function totals(){let rap=0,rab=0,up=0,mt=0,n=0;P.secs.forEach(s=>s.items.forEach(it=>{const c=calc(it);rap+=c.jRap;rab+=c.jRab;up+=c.up*c.vol;mt+=c.mt*c.vol;n++}));
 const ov=(+P.overhead||0)/100,tot=rab+rab*ov,n6=+P.rg||0,f=Math.pow(10,n6),dib=Math.floor(tot/f+1e-9)*f,gt=dib-(+P.disc||0);return{rap,rab,up,mt,n,tot,dib,gt}}
/* ---------- validasi ---------- */
function issues(){const W=[],E=[];let k0=0;
 if(!P.secs.some(s=>s.items.length))E.push('Belum ada item.');
 P.secs.forEach(s=>{if(!s.items.length)W.push('Seksi '+s.L+' kosong (diabaikan).');s.items.forEach((it,i)=>{const c=calc(it),id=s.L+(i+1)+' '+(it.name||'(tanpa nama)');
  if(!String(it.name||'').trim())E.push(id+': uraian kosong');
  if(!(c.vol>0))E.push(id+': volume harus > 0');
  if(!String(it.sat||'').trim())E.push(id+': satuan kosong');
  if(!(c.rap>0))E.push(id+': RAP/sat = 0 (isi rincian atau upah/bahan manual)');
  if(c.miss.length&&it.mtOv==null&&it.upOv==null)W.push(id+': harga dasar kosong untuk '+c.miss.join(', ')+' (dihitung 0)');
  else if(c.miss.length)W.push(id+': ada komponen tanpa harga dasar ('+c.miss.join(', ')+')');
  const pn=splitPel(it.pel);if(pn.length>1)W.push(id+': '+Math.min(5,pn.length)+' pelaksana: isi pembagian volume di file STAFF (BOBOT PEK AN-AR); bila kosong dibagi rata');if(!pn.length&&c.up>0)W.push(id+': pelaksana kosong: upah tidak bisa masuk BOBOT PEK ADMIN');if(pn.length>5)W.push(id+': '+pn.length+' pelaksana (maks 5, sisanya diabaikan)');
  if(it.rabOv!=null&&c.rap>0&&it.rabOv<c.rap)W.push(id+': harga RAB manual '+fm(it.rabOv)+' di bawah RAP/sat '+fm(c.rap));
  if(it.code&&!CAT[it.code])W.push(id+': kode AHSP "'+it.code+'" tidak ada di katalog');
  if(it.code&&CAT[it.code]&&String(it.sat).trim().toLowerCase()!==String(CAT[it.code].sat).trim().toLowerCase())W.push(id+': satuan "'+it.sat+'" beda dengan satuan AHSP "'+CAT[it.code].sat+'" (koefisien per '+CAT[it.code].sat+')');
  k0++})});
 const m=+P.margin;if(!isFinite(m))E.push('Margin bukan angka.');else if(m<0)W.push('Margin negatif: harga jual di bawah RAP.');
 const tt=(P.termin||[]).reduce((a,t)=>a+(t.pct||0),0);if(Math.abs(tt-1)>1e-4)W.push('Total termin '+(+(tt*100).toFixed(2))+'% (harus 100%).');
 return{W,E}}
/* ---------- simpan ---------- */
let svT=0;function save(){clearTimeout(svT);svT=setTimeout(()=>{try{localStorage.setItem(LSK,JSON.stringify(strip(P)))}catch(e){say('Peringatan: gagal simpan otomatis ('+e.message+')')}},300)}
function strip(p){return JSON.parse(JSON.stringify(p,(k,v)=>k==='_open'?undefined:v))}
function readUI(){P.meta={...P.meta,client:$('cl').value,project:$('pj').value,quo:$('qn').value,date:$('qd').value};P.d1=$('d1').value;P.d2=$('d2').value;P.pel=$('pl').value;
 const m=num($('mg').value);P.margin=isNaN(m)?P.margin:m;P.rs=+$('rs').value||1;const o=num($('ov').value);P.overhead=isNaN(o)?0:o;const d=num($('dc').value,1);P.disc=isNaN(d)?0:d;P.rg=+$('rg').value||0;P.termin=TM.map(t=>({...t}))}
function writeUI(){$('cl').value=P.meta.client||'';$('pj').value=P.meta.project||'';$('qn').value=P.meta.quo||'';$('qd').value=P.meta.date||'';$('d1').value=P.d1||'';$('d2').value=P.d2||'';$('pl').value=P.pel||'';
 $('mg').value=P.margin;$('rs').value=String(P.rs||1);if(!$('rs').value){$('rs').value='1';P.rs=1}$('ov').value=P.overhead||0;$('dc').value=P.disc||0;$('rg').value=String(P.rg||0);TM=(P.termin&&P.termin.length?P.termin:defTermin(4)).map(t=>({...t}));renderT()}
function validP(o){if(!o||typeof o!=='object'||!Array.isArray(o.secs))throw new Error('bukan file proyek RAP');const b=blank();const p={...b,...o,meta:{...b.meta,...(o.meta||{})},hsd:o.hsd&&typeof o.hsd==='object'?o.hsd:{}};
 p.secs=o.secs.map((s,k)=>({L:String(s.L||String.fromCharCode(65+k%26)),name:String(s.name||''),items:(Array.isArray(s.items)?s.items:[]).map(it=>{const n={...newItem(),...it};n.comps=Array.isArray(n.comps)?n.comps.filter(c=>c&&c.name!=null).map(c=>({kat:KATS.includes(c.kat)?c.kat:'Bahan',name:String(c.name),sat:String(c.sat??''),koef:+c.koef||0,src:c.src||'Manual',ak:c.ak})):[];
  n.vol=+n.vol||0;n.s=Math.max(1,parseInt(n.s)||1);n.f=Math.max(n.s,parseInt(n.f)||n.s);n.upOv=n.upOv==null||n.upOv===''?null:+n.upOv;n.mtOv=n.mtOv==null||n.mtOv===''?null:+n.mtOv;n.rabOv=n.rabOv==null||n.rabOv===''?null:+n.rabOv;return n})}));
 p.cat=Array.isArray(o.cat)&&o.cat.length?o.cat:null;setCat(p.cat||AHSP_KAT);
 for(const s of p.secs)for(const it of s.items)for(const c of it.comps)if(!p.hsd[hk(c.name,c.sat)])p.hsd[hk(c.name,c.sat)]={kat:c.kat,name:c.name,sat:c.sat,harga:null,src:'Manual'};return p}
/* ---------- render ---------- */
let TAB='tk';
function catOpts(){$('akd').innerHTML=Object.values(CAT).map(c=>`<option value="${esc(c.code)}">${esc(c.name+' ('+c.sat+')')}</option>`).join('')}
function hsdOpts(){const seen=new Set(),o=[];Object.values(P.hsd).forEach(h=>{const k=hk(h.name,'');if(!seen.has(k)){seen.add(k);o.push(h.name)}});HARGA_SMG.forEach(x=>{const k=hk(x[0],'');if(!seen.has(k)){seen.add(k);o.push(x[0])}});$('hsl').innerHTML=o.map(n=>`<option value="${esc(n)}">`).join('')}
function render(){pmTxt();$('pld').innerHTML=pels().map(x=>`<option value="${esc(x)}">`).join('');let h='';
 P.secs.forEach((s,k)=>{let sub=0,subR=0;h+=`<tr class=sec><td><input data-s=${k} data-f=L value="${esc(s.L)}" size=2></td><td colspan=9><input data-s=${k} data-f=sname value="${esc(s.name)}" style="width:100%"></td><td colspan=5><button data-add=${k}>+ item</button> <button data-dels=${k}>hapus seksi</button> pelaksana semua: <input list=pld data-all=${k} size=12 placeholder="pilih/ketik"></td></tr>`;
  s.items.forEach((it,i)=>{const c=calc(it);sub+=c.jRab;subR+=c.jRap;const A=`data-s=${k} data-i=${i}`,bad=!(c.vol>0)||!(c.rap>0)||!String(it.sat||'').trim()||!String(it.name||'').trim();
   h+=`<tr class=it><td>${esc(s.L)}${i+1}</td><td><input list=akd ${A} data-f=code value="${esc(it.code)}" size=8 style="min-width:74px" placeholder="kode/cari" title="${esc(CAT[it.code]?CAT[it.code].name+' ('+CAT[it.code].sat+')':'Ketik kode AHSP atau pilih dari daftar')}"></td>`+
   `<td><input ${A} data-f=name value="${esc(it.name)}" style="min-width:200px" class="${String(it.name||'').trim()?'':'bad'}"></td><td><input ${A} data-f=spec value="${esc(it.spec)}" size=10></td>`+
   `<td><input class="n ${c.vol>0?'':'bad'}" ${A} data-f=vol value="${esc(it.vol)}" size=6></td><td><input ${A} data-f=sat value="${esc(it.sat)}" size=4 class="${String(it.sat||'').trim()?'':'bad'}"></td>`+
   `<td><input class="n ${it.upOv!=null?'ov':''}" ${A} style="min-width:92px" data-f=upOv value="${it.upOv!=null?it.upOv:Math.round(c.upC*100)/100}" size=9 title="${it.upOv!=null?'Manual (rincian: '+fm(c.upC)+'). Kosongkan untuk kembali ke rincian.':'Dari rincian. Ketik angka untuk isi manual.'}"></td>`+
   `<td><input class="n ${it.mtOv!=null?'ov':''}" ${A} style="min-width:92px" data-f=mtOv value="${it.mtOv!=null?it.mtOv:Math.round(c.mtC*100)/100}" size=9 title="${it.mtOv!=null?'Manual (rincian: '+fm(c.mtC)+'). Kosongkan untuk kembali ke rincian.':'Dari rincian. Ketik angka untuk isi manual.'}"></td>`+
   `<td class="c ${c.rap>0?'':'bad'}">${fm(c.rap)}</td><td><input class="n ${it.rabOv!=null?'ov':''}" style="min-width:92px;font-weight:700" ${A} data-f=rabOv value="${it.rabOv!=null?it.rabOv:c.rabA}" size=9 title="${it.rabOv!=null?'Harga RAB manual (otomatis: '+fm(c.rabA)+'). Kosongkan untuk kembali otomatis.':'Otomatis = RAP/sat × (1+margin). Ketik angka untuk harga manual.'}"></td><td class=c>${fm(c.jRab)}</td>`+
   ['s','f'].map(f=>`<td><input class=n ${A} data-f=${f} value="${it[f]??''}" size=2></td>`).join('')+
   `<td><input list=pld ${A} data-f=pel value="${esc(it.pel||'')}" size=12 style="min-width:130px" placeholder="pilih/ketik"></td><td style="white-space:nowrap"><button data-open="${k},${i}" title="Rincian komponen (upah, bahan, alat)">${it._open?'▾':'▸'} ${it.comps.length}</button> <button data-up="${k},${i}" title="Naikkan">↑</button><button data-dn="${k},${i}" title="Turunkan">↓</button> <button data-dup="${k},${i}" title="Duplikat">⧉</button> <button data-del="${k},${i}" title="Hapus">×</button>${bad?' <span class=warn data-tip="Uraian, volume, satuan dan RAP/sat harus terisi">!</span>':''}${c.miss.length?' <span class=warn data-tip="'+esc('Harga dasar kosong: '+c.miss.join(', ')+'. Isi di tabel Harga satuan dasar.')+'">Rp</span>':''}</td></tr>`;
   if(it._open){h+=`<tr class=rin><td></td><td colspan=14><table><thead><tr><td>Kategori</td><td>Komponen</td><td>Sat</td><td class=n>Koefisien /${esc(it.sat)}</td><td class=n>Harga dasar (Rp)</td><td class=n>Biaya /${esc(it.sat)}</td><td class=n>Kebutuhan total</td><td></td></tr></thead><tbody>`+
    c.cs.map((x,j)=>{const B=`data-s=${k} data-i=${i} data-c=${j}`;return`<tr><td><select ${B} data-f=kat>${KATS.map(t=>`<option${t===x.kat?' selected':''}>${t}</option>`).join('')}</select></td><td><input list=hsl ${B} data-f=name value="${esc(x.name)}" style="min-width:220px"></td><td><input ${B} data-f=sat value="${esc(x.sat)}" size=5></td><td><input class=n ${B} data-f=koef value="${x.koef}" size=8></td><td><input class="n ${x.harga>0?'':'bad'}" data-h="${esc(hk(x.name,x.sat))}" value="${x.harga>0?x.harga:''}" size=10 placeholder="isi harga"></td><td class=c>${fm(x.biaya)}</td><td class=c>${f2(x.koef*c.vol)} ${esc(x.sat)}</td><td><button ${B} data-delc=1>×</button></td></tr>`}).join('')+
    `<tr><td colspan=8><button data-addc="${k},${i},Upah">+ tenaga kerja</button> <button data-addc="${k},${i},Bahan">+ bahan</button> <button data-addc="${k},${i},Alat">+ alat</button> <span class=hint>Upah rincian ${fm(c.upC)} + bahan/alat ${fm(c.mtC)} per ${esc(it.sat)}${it.code?' · AHSP '+esc(it.code)+' <button data-reset="'+k+','+i+'">kembalikan ke AHSP</button>':''}</span></td></tr></tbody></table></td></tr>`}});
  h+=`<tr class=sub><td></td><td colspan=7>Subtotal ${esc(s.L)}</td><td class=c>${fm(subR)}</td><td></td><td class=c>${fm(sub)}</td><td colspan=4></td></tr>`});
 h+=`<tr><td colspan=15><button data-add=${P.secs.length-1} ${P.secs.length?'':'disabled'}>+ item di seksi terakhir</button></td></tr>`;
 $('tb').innerHTML=h;renderK();renderH();renderR();save()}
function renderK(){const t=totals(),mg=t.rab-t.rap,{W,E}=issues();
 $('kpi').innerHTML=`<div>Total RAP<br><b>${fm(t.rap)}</b></div><div>Upah<br><b>${fm(t.up)}</b></div><div>Bahan + alat<br><b>${fm(t.mt)}</b></div><div>Jumlah RAB (harga jual)<br><b>${fm(t.rab)}</b></div><div>Margin<br><b>${fm(mg)}</b> (${t.rap>0?(mg/t.rap*100).toFixed(2):'0'}% dari RAP · ${t.rab>0?(mg/t.rab*100).toFixed(2):'0'}% dari RAB)</div><div>Grand total klien<br><b>${fm(t.gt)}</b></div><div>${t.n} item</div>`;
 $('warn').textContent=(E.length?'HARUS DIBETULKAN:\n- '+E.slice(0,12).join('\n- ')+(E.length>12?'\n- … '+(E.length-12)+' lagi':'')+'\n':'')+(W.length?'Perhatian:\n- '+W.slice(0,12).join('\n- ')+(W.length>12?'\n- … '+(W.length-12)+' lagi':''):'')+(IMPW.length?'\nCatatan import / beda dengan file:\n- '+IMPW.slice(0,15).join('\n- ')+(IMPW.length>15?'\n- … '+(IMPW.length-15)+' lagi':''):'')}
function usage(){const u={};P.secs.forEach(s=>s.items.forEach(it=>{const seen=new Set();(it.comps||[]).forEach(c=>{const k=hk(c.name,c.sat);if(!seen.has(k)){seen.add(k);u[k]=(u[k]||0)+1}})}));return u}
function renderH(){const u=usage(),ks=Object.keys(P.hsd).filter(k=>u[k]).sort((a,b)=>{const x=P.hsd[a],y=P.hsd[b];return KATS.indexOf(x.kat)-KATS.indexOf(y.kat)||x.name.localeCompare(y.name)});
 $('hb').innerHTML=ks.length?ks.map(k=>{const x=P.hsd[k];return`<tr><td>${esc(x.kat)}</td><td>${esc(x.name)}</td><td>${esc(x.sat)}</td><td><input class="n ${x.harga>0?'':'bad'}" data-h="${esc(k)}" value="${x.harga>0?x.harga:''}" size=12 placeholder="isi harga"></td><td class=small>${esc(x.src||'')}</td><td class=c>${u[k]} item</td></tr>`}).join(''):'<tr><td colspan=6 class=hint>Belum ada komponen.</td></tr>';hsdOpts()}
function rekap(){const tk={},pl={},mt={};let upM=0,mtM=0;
 P.secs.forEach(s=>s.items.forEach(it=>{const c=calc(it),v=c.vol;
  if(it.upOv==null)c.cs.filter(x=>x.kat==='Upah').forEach(x=>{const k=hk(x.name,x.sat),o=tk[k]||(tk[k]={name:x.name,sat:x.sat,q:0,h:x.harga});o.q+=x.koef*v});else upM+=c.up*v;
  if(it.mtOv==null)c.cs.filter(x=>x.kat!=='Upah').forEach(x=>{const k=hk(x.name,x.sat),o=mt[k]||(mt[k]={kat:x.kat,name:x.name,sat:x.sat,q:0,h:x.harga});o.q+=x.koef*v});else mtM+=c.mt*v;
  const pn=splitPel(it.pel).slice(0,5),L=pn.length?pn:['(belum ada pelaksana)'];L.forEach(n=>{const o=pl[n.toLowerCase()]||(pl[n.toLowerCase()]={name:n,n:0,rp:0});o.n++;o.rp+=c.up*v/L.length})}));
 return{tk:Object.values(tk).sort((a,b)=>b.q*b.h-a.q*a.h),pl:Object.values(pl).sort((a,b)=>b.rp-a.rp),mt:Object.values(mt).sort((a,b)=>b.q*b.h-a.q*a.h),upM,mtM}}
function renderR(){const R=rekap();document.querySelectorAll('[data-tab]').forEach(b=>b.classList.toggle('on',b.dataset.tab===TAB));let h='';
 if(TAB==='tk'){let t=0;h='<table><thead><tr><td>Jenis tenaga kerja</td><td class=n>Kebutuhan</td><td>Sat</td><td class=n>Upah dasar</td><td class=n>Total (Rp)</td></tr></thead><tbody>'+R.tk.map(x=>{t+=x.q*x.h;return`<tr><td>${esc(x.name)}</td><td class=c>${f2(x.q)}</td><td>${esc(x.sat)}</td><td class=c>${fm(x.h)}</td><td class=c>${fm(x.q*x.h)}</td></tr>`}).join('')+(R.upM?`<tr><td colspan=4>Upah manual (tanpa rincian jenis tukang)</td><td class=c>${fm(R.upM)}</td></tr>`:'')+`<tr class=sub><td colspan=4>Total upah</td><td class=c>${fm(t+R.upM)}</td></tr></tbody></table>`}
 else if(TAB==='pl'){let t=0;h='<table><thead><tr><td>Pelaksana</td><td class=n>Jumlah item</td><td class=n>Total upah RAP (Rp)</td></tr></thead><tbody>'+R.pl.map(x=>{t+=x.rp;return`<tr><td>${esc(x.name)}</td><td class=c>${x.n}</td><td class=c>${fm(x.rp)}</td></tr>`}).join('')+`<tr class=sub><td colspan=2>Total</td><td class=c>${fm(t)}</td></tr></tbody></table><p class=hint>Item dengan beberapa pelaksana dibagi rata di sini; pembagian sebenarnya mengikuti volume di file STAFF.</p>`}
 else{let t=0;h='<table><thead><tr><td>Kategori</td><td>Bahan / alat</td><td class=n>Kebutuhan</td><td>Sat</td><td class=n>Harga</td><td class=n>Total (Rp)</td></tr></thead><tbody>'+R.mt.map(x=>{t+=x.q*x.h;return`<tr><td>${esc(x.kat)}</td><td>${esc(x.name)}</td><td class=c>${f2(x.q)}</td><td>${esc(x.sat)}</td><td class=c>${fm(x.h)}</td><td class=c>${fm(x.q*x.h)}</td></tr>`}).join('')+(R.mtM?`<tr><td colspan=5>Bahan manual (tanpa rincian)</td><td class=c>${fm(R.mtM)}</td></tr>`:'')+`<tr class=sub><td colspan=5>Total bahan + alat</td><td class=c>${fm(t+R.mtM)}</td></tr></tbody></table>`}
 $('rk').innerHTML=h}
/* ---------- event ---------- */
const IT=t=>P.secs[t.dataset.s].items[t.dataset.i];
document.addEventListener('input',e=>{const t=e.target;if(!P)return;
 if(t.dataset.h!=null){const x=P.hsd[t.dataset.h];if(x){const n=num(t.value,1);x.harga=t.value.trim()===''||isNaN(n)?null:n;if(x.src&&/^AHSP/.test(x.src))x.src='Diubah (AHSP)';else if(!x.src)x.src='Manual';renderK();save()}return}
 if(t.dataset.s==null)return;const s=P.secs[t.dataset.s],f=t.dataset.f;
 if(t.dataset.i==null){if(f==='L')s.L=t.value;else if(f==='sname')s.name=t.value;save();return}
 const it=IT(t);
 if(t.dataset.c!=null){const c=it.comps[t.dataset.c];if(f==='koef'){const n=num(t.value);c.koef=isNaN(n)?0:n}save();return}
 if(f==='vol'){const n=num(t.value);it.vol=isNaN(n)?0:n}
 else if(f==='upOv'||f==='mtOv'||f==='rabOv'){const n=num(t.value,1);it[f]=t.value.trim()===''||isNaN(n)?null:n}
 else if(f==='s'||f==='f'){it[f]=Math.max(1,Math.min(weeks(),parseInt(t.value)||1))}
 else if(['name','spec','sat','pel'].includes(f))it[f]=t.value;
 renderK();save()});
document.addEventListener('change',e=>{const t=e.target;if(!P)return;
 if(['cl','pj','qn','qd','d1','d2','mg','rs','ov','dc','rg','pl'].includes(t.id)){readUI();render();return}
 if(t.dataset.g!=null){P.termin=TM.map(x=>({...x}));renderK();save();return}
 if(t.id==='nt'){P.termin=TM.map(x=>({...x}));renderK();save();return}
 if(t.dataset.h!=null){render();return}
 if(t.dataset.all!=null){const v=addPel(t.value);P.secs[t.dataset.all].items.forEach(i=>i.pel=v);readUI();render();return}
 if(t.dataset.s==null||t.dataset.i==null){return}
 const it=IT(t),f=t.dataset.f;
 if(t.dataset.c!=null){const c=it.comps[t.dataset.c];
  if(f==='kat'){c.kat=t.value;c.src='Manual'}
  else if(f==='name'||f==='sat'){c[f]=t.value.trim();c.src='Manual';const h=P.hsd[hk(c.name,c.sat)];if(!h){const sm=HARGA_SMG.find(x=>hk(x[0],x[1])===hk(c.name,c.sat))||(f==='name'&&!c.sat?HARGA_SMG.find(x=>hk(x[0],'')===hk(c.name,'')):null);if(sm&&!c.sat)c.sat=sm[1];
    const any=Object.values(P.hsd).find(x=>hk(x.name,'')===hk(c.name,'')&&(!c.sat||hk('',x.sat)===hk('',c.sat)));if(any&&!c.sat)c.sat=any.sat;
    if(!P.hsd[hk(c.name,c.sat)])ensureH(c,sm&&hk(sm[0],sm[1])===hk(c.name,c.sat)?+sm[2]:null,sm&&hk(sm[0],sm[1])===hk(c.name,c.sat)?'Harga Kota Semarang':'Manual')}}
  else if(f==='koef')c.src=c.koef===c.ak?c.src:'Manual';
  render();return}
 if(f==='code'){const v=t.value.trim();if(!v){it.code='';render();return}
  if(CAT[v]){if(it.comps.length&&it.code!==v&&!confirm('Ganti rincian item ini dengan komponen AHSP '+v+'?')){t.value=it.code;return}if(it.code!==v||!it.comps.length)applyCode(it,v);render();say('AHSP '+v+': '+CAT[v].name+' ('+CAT[v].sat+'), '+CAT[v].comps.length+' komponen.')}
  else{const q=v.toLowerCase(),hit=Object.values(CAT).filter(c=>c.name.toLowerCase().includes(q)||c.code.startsWith(v));if(hit.length===1){t.value=hit[0].code;return t.dispatchEvent(new Event('change',{bubbles:true}))}
   say(hit.length?hit.length+' kode cocok "'+v+'": '+hit.slice(0,6).map(c=>c.code+' '+c.name).join(' | ')+(hit.length>6?' …':''):'Kode AHSP "'+v+'" tidak ada di katalog. Kosongkan kolom kode untuk item manual.');t.value=it.code}return}
 if(f==='pel'){it.pel=splitPel(t.value).map(addPel).filter(Boolean).join(', ');readUI();render();return}
 render()});
document.addEventListener('click',e=>{const t=e.target;if(!P)return;const xy=a=>a.split(',').map(Number);
 if(t.dataset.tab){TAB=t.dataset.tab;renderR();return}
 if(t.dataset.add!=null){const s=P.secs[t.dataset.add];if(!s)return;const it=newItem();const pv=s.items[s.items.length-1];if(pv){it.s=pv.s;it.f=pv.f;it.pel=pv.pel}s.items.push(it);render();return}
 if(t.dataset.dels!=null){const s=P.secs[t.dataset.dels];if(s.items.length&&!confirm('Hapus seksi '+s.L+' beserta '+s.items.length+' item?'))return;P.secs.splice(t.dataset.dels,1);render();return}
 if(t.dataset.del){const[k,i]=xy(t.dataset.del);P.secs[k].items.splice(i,1);render();return}
 if(t.dataset.dup){const[k,i]=xy(t.dataset.dup);const c=JSON.parse(JSON.stringify(P.secs[k].items[i]));delete c._open;P.secs[k].items.splice(i+1,0,c);render();return}
 if(t.dataset.up||t.dataset.dn){const[k,i]=xy(t.dataset.up||t.dataset.dn),a=P.secs[k].items,j=t.dataset.up?i-1:i+1;if(j<0||j>=a.length)return;[a[i],a[j]]=[a[j],a[i]];render();return}
 if(t.dataset.open){const[k,i]=xy(t.dataset.open),it=P.secs[k].items[i];it._open=!it._open;render();return}
 if(t.dataset.addc){const[k,i,kat]=t.dataset.addc.split(','),it=P.secs[+k].items[+i];it.comps.push({kat,name:'',sat:kat==='Upah'?'OH':'',koef:0,src:'Manual'});it._open=true;render();return}
 if(t.dataset.delc){const it=IT(t);it.comps.splice(+t.dataset.c,1);render();return}
 if(t.dataset.reset){const[k,i]=xy(t.dataset.reset),it=P.secs[k].items[i];if(confirm('Kembalikan rincian ke komponen AHSP '+it.code+'? Komponen tambahan & isian manual upah/bahan dihapus.')){applyCode(it,it.code);render()}return}});
$('addS').onclick=()=>{const L=P.secs.length?String.fromCharCode(Math.min(90,P.secs[P.secs.length-1].L.charCodeAt(0)+1)):'A';P.secs.push({L,name:'',items:[]});render()};
$('auto').onclick=()=>{readUI();autoSchedule(P.secs.filter(s=>s.items.length),weeks());render();say('Jadwal otomatis: seksi berurutan dalam '+weeks()+' periode.')};
$('pNew').onclick=()=>{if(!confirm('Mulai proyek baru? RAP yang sekarang (di browser ini) diganti. Simpan dulu ke .json bila perlu.'))return;P=blank();IMPW=[];writeUI();render();say('Proyek baru.')};
$('pSave').onclick=()=>{readUI();const b=new Blob([JSON.stringify(strip(P),null,1)],{type:'application/json'}),a=document.createElement('a');a.href=URL.createObjectURL(b);a.download='RAP_'+(P.meta.quo||P.meta.project||'proyek').replace(/[\\/:*?"<>|]+/g,'_')+'.json';a.click();say('Proyek disimpan: '+a.download+' (INTERNAL: memuat RAP).')};
$('pOpen').onclick=()=>{$('pFile').value='';$('pFile').click()};
$('pFile').onchange=async e=>{const f=e.target.files[0];if(!f)return;try{P=validP(JSON.parse(await f.text()));IMPW=[];writeUI();render();say('Proyek dibuka: '+f.name)}catch(x){say('Error buka proyek: '+x.message)}};
/* ---------- Excel ---------- */
function buildM(){readUI();const secs=P.secs.filter(s=>s.items.length).map(s=>({L:s.L,name:s.name,items:s.items.map(it=>{const c=calc(it);
  const ahs=it.mtOv!=null?(it.mtOv>0?[{name:'Bahan manual: '+String(it.name||'item').slice(0,60),sat:String(it.sat||'').trim(),koef:1,harga:+it.mtOv,tag:'RAP HTML (bahan manual)',uniq:1}]:[])
   :c.cs.filter(x=>x.kat!=='Upah'&&x.harga>0&&x.koef>0).map(x=>({name:x.name,sat:x.sat,koef:+x.koef,harga:x.harga,tag:x.src==='AHSP'&&it.code&&CAT[it.code]&&x.koef===x.ak?'AHSP '+it.code:'RAP HTML'}));
  return{name:String(it.name).trim(),spec:it.spec||'',vol:+it.vol,vol0:+it.vol,sat:String(it.sat).trim(),price:c.rab,amt:c.rab*(+it.vol),pdfAmt:c.rab*(+it.vol),ok:1,act:{},s:it.s,f:Math.max(it.s,it.f),pel:splitPel(it.pel).join(', '),_rap:{up:c.up,code:CAT[it.code]?it.code:'',ahs,c,src:it}}})}));
 const t=totals();return{meta:{...P.meta},mode:'rap',secs,overhead:+P.overhead||0,disc:+P.disc||0,pdfTotal:null,pdfGrand:null,rnd:{n:+P.rg||0,down:true},subtotals:secs.map(()=>({amt:null})),manual:[[],[],[]],
  rap:{margin:+P.margin||0,rs:+P.rs||1,tot:t,rekap:rekap()}}}
function rapPrefill(m,flat){const row={},ahs=[],mat=[],mk=new Map(),names=new Set();
 const matName=(c,r)=>{const k=c.uniq?'#'+r+'|'+hk(c.name,c.sat):hk(c.name,c.sat);if(mk.has(k))return mk.get(k).name;
  let base=String(c.name).trim().slice(0,90)||'Material',nm=base,j=2;if(names.has(nm.toLowerCase())){nm=base+' ['+(c.sat||'-')+']';while(names.has(nm.toLowerCase()))nm=base+' ['+(c.sat||'-')+'] '+(j++)}
  names.add(nm.toLowerCase());const o={name:nm,sat:String(c.sat||'').trim()||'-',harga:c.harga,ket:c.uniq?'RAP: bahan manual baris '+r:(P.hsd[hk(c.name,c.sat)]||{}).src||'RAP (HTML)'};mk.set(k,o);mat.push(o);return nm};
 for(const x of flat){const r=x.it._rap;if(!r)continue;const pn=splitPel(x.it.pel).slice(0,5),up=[null,null,null,null,null],gd=up.slice();pn.forEach((n,k)=>{up[k]=r.up;gd[k]=n});row[x.row]={up,gd,code:r.code||''};
  for(const c of r.ahs)ahs.push({row:x.row,name:matName(c,x.row),koef:c.koef,tag:c.tag})}
 if(ahs.length>1000)throw new Error('Komponen bahan/alat '+ahs.length+' baris: melebihi kapasitas sheet AHS (1000).');
 if(mat.length>994)throw new Error('Jenis bahan/alat '+mat.length+': melebihi kapasitas sheet MATERIAL (994).');
 if(CATROWS.length>1000)throw new Error('Katalog AHSP '+CATROWS.length+' baris: melebihi kapasitas sheet AHSP ADMIN (1000).');
 return{row,ahs,mat,cat:CATROWS}}
function buildRapSheets(ws,wr,put,m,flat){const R=m.rap,MN='#,##0',HD={font:{bold:true},fill:'BDD7EE',bd:1,al:{horizontal:'center',vertical:'middle',wrapText:true}},SE={font:{bold:true},fill:'DDEBF7',bd:1};
 put(ws,'A1','RAP - RENCANA ANGGARAN PROYEK',{font:{bold:true,size:13}});
 put(ws,'A2','INTERNAL: JANGAN DIBAGIKAN KE KLIEN. Salinan RAP saat file dibuat dari HTML (tidak ikut berubah). RAP berjalan (upah & material terkini) ada di sheet BOBOT PEK kolom AC-AG.',{font:{bold:true,color:{argb:'FFC00000'}}});
 put(ws,'A3','Proyek: '+(m.meta.project||'-')+'   Klien: '+(m.meta.client||'-')+'   No: '+(m.meta.quo||'-'));
 put(ws,'A4','Margin global: '+R.margin+'%   Pembulatan harga satuan RAB: ke atas Rp '+fm(R.rs)+'   Dibuat: '+new Date().toLocaleString('id-ID'));
 const H=['Baris RAB','No','Uraian pekerjaan','Kode AHSP','Volume','Sat','Upah /sat','Bahan+alat /sat','RAP /sat','RAP jumlah','RAB /sat','RAB jumlah','Margin (Rp)','Margin % thd RAP','Pelaksana','Catatan'];
 H.forEach((h,i)=>put(ws,cl(i+1)+'6',h,HD));ws.getRow(6).height=32;
 let r=7;const subs=[];let sk=-1,first=0;const closeSec=()=>{if(sk<0)return;put(ws,'C'+r,'Subtotal',{font:{bold:true},fill:'F2F2F2',bd:1});['J','L','M'].forEach(c=>put(ws,c+r,{formula:`SUM(${c}${first}:${c}${r-1})`},{font:{bold:true},fmt:MN,fill:'F2F2F2',bd:1}));subs.push(r);r++};
 flat.forEach(x=>{if(x.k!==sk){closeSec();sk=x.k;put(ws,'B'+r,m.secs[x.k].L,SE);put(ws,'C'+r,m.secs[x.k].name,SE);r++;first=r}
  const a=x.it._rap,c=a.c,it=a.src,note=[it.upOv!=null?'upah manual':'',it.mtOv!=null?'bahan manual':'',it.rabOv!=null?'harga RAB manual':'',c.miss.length?'harga dasar kosong: '+c.miss.join(', '):''].filter(Boolean).join('; ');
  put(ws,'A'+r,x.row,{bd:1,al:{horizontal:'center'}});put(ws,'B'+r,m.secs[x.k].L+(x.i+1),{bd:1,al:{horizontal:'center'}});put(ws,'C'+r,x.it.name,{bd:1,al:{wrapText:true,vertical:'top'}});put(ws,'D'+r,a.code||null,{bd:1,al:{horizontal:'center'}});
  put(ws,'E'+r,x.it.vol,{bd:1,fmt:'#,##0.###'});put(ws,'F'+r,x.it.sat,{bd:1,al:{horizontal:'center'}});put(ws,'G'+r,c.up,{bd:1,fmt:MN});put(ws,'H'+r,c.mt,{bd:1,fmt:MN});
  put(ws,'I'+r,{formula:`G${r}+H${r}`},{bd:1,fmt:MN});put(ws,'J'+r,{formula:`E${r}*I${r}`},{bd:1,fmt:MN});put(ws,'K'+r,x.it.price,{bd:1,fmt:MN});put(ws,'L'+r,{formula:`E${r}*K${r}`},{bd:1,fmt:MN});
  put(ws,'M'+r,{formula:`L${r}-J${r}`},{bd:1,fmt:MN});put(ws,'N'+r,{formula:`IF(J${r}>0,M${r}/J${r},"")`},{bd:1,fmt:'0.00%'});put(ws,'O'+r,x.it.pel||null,{bd:1});put(ws,'P'+r,note||null,{bd:1,al:{wrapText:true}});r++});
 closeSec();r++;
 const tot=(c)=>subs.map(q=>c+q).join('+')||'0';
 put(ws,'C'+r,'TOTAL',{font:{bold:true},fill:'FFFF00',bd:1});['J','L','M'].forEach(c=>put(ws,c+r,{formula:tot(c)},{font:{bold:true},fmt:MN,fill:'FFFF00',bd:1}));put(ws,'N'+r,{formula:`IF(J${r}>0,M${r}/J${r},"")`},{font:{bold:true},fmt:'0.00%',fill:'FFFF00',bd:1});const TR=r;r+=2;
 const blk=(title,hd,rows,tot)=>{put(ws,'C'+r,title,{font:{bold:true,size:10,color:{argb:'FF1F4E79'}}});r++;hd.forEach((h,i)=>put(ws,cl(3+i)+r,h,HD));r++;const a=r;rows.forEach(v=>{v.forEach((x,i)=>put(ws,cl(3+i)+r,typeof x==='string'&&x[0]==='='?{formula:x.slice(1).replace(/#/g,r)}:x,{bd:1,fmt:typeof x==='number'||(typeof x==='string'&&x[0]==='=')?(i===1?'#,##0.####':MN):undefined}));r++});
  if(tot!=null){put(ws,'C'+r,'Total',{font:{bold:true},fill:'F2F2F2',bd:1});put(ws,cl(3+tot)+r,{formula:`SUM(${cl(3+tot)}${a}:${cl(3+tot)}${Math.max(a,r-1)})`},{font:{bold:true},fmt:MN,fill:'F2F2F2',bd:1});r++}r++};
 const K=R.rekap;
 blk('REKAP TENAGA KERJA (JENIS TUKANG) - kebutuhan = koefisien AHSP x volume',['Jenis tenaga kerja','Kebutuhan','Sat','Upah dasar (Rp)','Total (Rp)'],K.tk.map(x=>[x.name,x.q,x.sat,x.h,'=D#*F#']).concat(K.upM?[['Upah manual (tanpa rincian jenis tukang)',null,null,null,K.upM]]:[]),4);
 blk('REKAP UPAH PER PELAKSANA (borongan; item dengan beberapa pelaksana dibagi rata, pembagian akhir mengikuti volume di file STAFF)',['Pelaksana','Jumlah item','Total upah RAP (Rp)'],K.pl.map(x=>[x.name,x.n,x.rp]),2);
 blk('REKAP BAHAN & ALAT',['Bahan / alat','Kebutuhan','Sat','Harga (Rp)','Total (Rp)','Kategori'],K.mt.map(x=>[x.name,x.q,x.sat,x.h,'=D#*F#',x.kat]).concat(K.mtM?[['Bahan manual (tanpa rincian)',null,null,null,K.mtM,'']]:[]),4);
 [[1,8],[2,6],[3,46],[4,10],[5,11],[6,7],[7,13],[8,13],[9,13],[10,16],[11,13],[12,16],[13,15],[14,10],[15,18],[16,36]].forEach(([c,w])=>ws.getColumn(c).width=w);
 ws.views=[{state:'frozen',ySplit:6,showGridLines:false}];
 /* RAP RINCIAN */
 put(wr,'A1','RAP RINCIAN - komponen per item (koefisien per 1 satuan pekerjaan)',{font:{bold:true,size:13}});
 put(wr,'A2','INTERNAL: JANGAN DIBAGIKAN KE KLIEN. Salinan saat file dibuat.',{font:{bold:true,color:{argb:'FFC00000'}}});
 ['Baris RAB','No','Uraian / komponen','Kategori','Sat','Koefisien','Harga dasar (Rp)','Biaya /sat pekerjaan (Rp)','Kebutuhan total','Biaya total (Rp)'].forEach((h,i)=>put(wr,cl(i+1)+'4',h,HD));wr.getRow(4).height=32;
 let q=5;flat.forEach(x=>{const a=x.it._rap,c=a.c,it=a.src;put(wr,'A'+q,x.row,{...SE,al:{horizontal:'center'}});put(wr,'B'+q,m.secs[x.k].L+(x.i+1),SE);put(wr,'C'+q,x.it.name+'  ('+x.it.vol+' '+x.it.sat+(a.code?', AHSP '+a.code:'')+')',SE);for(let j=4;j<=10;j++)put(wr,cl(j)+q,null,SE);const hq=q;q++;
  c.cs.forEach(y=>{put(wr,'C'+q,y.name,{bd:1});put(wr,'D'+q,y.kat,{bd:1});put(wr,'E'+q,y.sat,{bd:1,al:{horizontal:'center'}});put(wr,'F'+q,y.koef,{bd:1,fmt:'#,##0.####'});put(wr,'G'+q,y.harga,{bd:1,fmt:MN});put(wr,'H'+q,{formula:`F${q}*G${q}`},{bd:1,fmt:MN});put(wr,'I'+q,{formula:`F${q}*${x.it.vol}`},{bd:1,fmt:'#,##0.####'});put(wr,'J'+q,{formula:`H${q}*${x.it.vol}`},{bd:1,fmt:MN});q++});
  if(it.upOv!=null){put(wr,'C'+q,'UPAH /sat diisi manual (rincian tenaga kerja di atas tidak dipakai)',{bd:1,font:{italic:true}});put(wr,'D'+q,'Upah',{bd:1});put(wr,'H'+q,c.up,{bd:1,fmt:MN});put(wr,'J'+q,{formula:`H${q}*${x.it.vol}`},{bd:1,fmt:MN});q++}
  if(it.mtOv!=null){put(wr,'C'+q,'BAHAN+ALAT /sat diisi manual (rincian bahan/alat di atas tidak dipakai)',{bd:1,font:{italic:true}});put(wr,'D'+q,'Bahan',{bd:1});put(wr,'H'+q,c.mt,{bd:1,fmt:MN});put(wr,'J'+q,{formula:`H${q}*${x.it.vol}`},{bd:1,fmt:MN});q++}
  put(wr,'C'+q,'RAP /sat = upah '+fm(c.up)+' + bahan&alat '+fm(c.mt),{font:{bold:true},fill:'F2F2F2',bd:1});put(wr,'H'+q,c.rap,{font:{bold:true},fmt:MN,fill:'F2F2F2',bd:1});put(wr,'J'+q,c.jRap,{font:{bold:true},fmt:MN,fill:'F2F2F2',bd:1});q+=2});
 [[1,8],[2,6],[3,52],[4,9],[5,8],[6,11],[7,14],[8,16],[9,14],[10,16]].forEach(([c,w])=>wr.getColumn(c).width=w);wr.views=[{state:'frozen',ySplit:4,showGridLines:false}];
 return TR}
const dl=(b,name,type)=>{const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([b],{type}));a.download=name;a.click();return name};
const XT='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
async function libs(){await load('https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js');await load('https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js')}
function preflight(){readUI();const{E,W}=issues();if(E.length){say('Error: '+E.length+' masalah harus dibetulkan dulu (lihat daftar merah di bawah Margin). Pertama: '+E[0]);renderK();return null}
 if(!P.d1||!P.d2){say('Error: isi Tanggal mulai dan Tanggal selesai proyek dulu.');return null}if(fromIso(P.d2)<fromIso(P.d1)){say('Error: Tanggal selesai lebih awal dari tanggal mulai.');return null}return W}
$('mk').onclick=async()=>{const W=preflight();if(!W)return;try{say('Membuat Excel…');const M0=buildM();{const fl=[];let q=9;M0.secs.forEach((s,k)=>{s.items.forEach((it,i)=>fl.push({row:q+i,k,i,it}));q+=s.items.length+2});rapPrefill(M0,fl)}await libs();
 M0.pelList=pels();M0.secs.forEach(s=>s.items.forEach(i=>splitPel(i.pel).forEach(p=>{if(!M0.pelList.some(y=>y.toLowerCase()===p.toLowerCase())&&M0.pelList.length<40)M0.pelList.push(p)})));
 M0.readme=$('rdm').checked;M0.start=fromIso(P.d1);M0.end=fromIso(P.d2);M0.showDG=$('sdg').checked;M0.termin=TM.map(t=>({...t}));
 const base='TS_'+(M0.meta.quo||M0.meta.project||'RAP').replace(/[\\/:*?"<>|]+/g,'_'),modes=$('fm').value==='sp'?[['staff','_STAFF'],['owner','_ADMIN'],['script','_SINKRON']]:[['full','']],names=[];
 for(const[md,suf]of modes){M0.fmode=md;const b=await makeXlsx(M0);names.push(dl(b,base+suf+(md==='script'?'.gs':'.xlsx'),md==='script'?'text/plain':XT));if(md!==modes[modes.length-1][0])await new Promise(r=>setTimeout(r,400))}
 const pm=pmode(M0.start,M0.end),X=[];if(pm.g==='M'&&pm.tot>pm.maxP)X.push('proyek '+pm.tot+' bulan (>'+pm.maxP+'): dipotong di Bulan '+pm.maxP);
 say('Excel dibuat: '+names.join(' + ')+(modes.length===1?' (mode Lengkap: RAP TIDAK ikut)':' (RAP ada di file ADMIN)')+(W.length?' · '+W.length+' catatan perhatian (lihat di bawah Margin)':'')+(X.length?' · PERINGATAN: '+X.join('; '):''))}catch(err){say('Error: '+err.message);console.error(err)}};
async function makeRabKlien(){const M0=buildM(),wb=new ExcelJS.Workbook(),ws=wb.addWorksheet('RAB',{views:[{showGridLines:false}]}),A={name:'Arial',size:10},thin={style:'thin',color:{argb:'FF999999'}},BD={top:thin,left:thin,bottom:thin,right:thin};
 wb.creator=CO&&CO.name||'';const put=(a,v,o={})=>{const c=ws.getCell(a);if(v!=null)c.value=v;c.font={...A,...(o.font||{})};if(o.fill)c.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF'+o.fill}};if(o.fmt)c.numFmt=o.fmt;if(o.al)c.alignment=o.al;if(o.bd)c.border=BD;return c};
 put('A1',CO&&CO.name||'',{font:{bold:true,size:12}});put('A2','RENCANA ANGGARAN BIAYA (RAB)',{font:{bold:true,size:14}});
 [['Klien',M0.meta.client],['Proyek',M0.meta.project],['No.',M0.meta.quo],['Tanggal',M0.meta.date]].forEach(([k,v],i)=>{put('A'+(4+i),k,{font:{bold:true}});put('C'+(4+i),': '+(v||''))});
 const hd=['No','Uraian pekerjaan','Spesifikasi','Volume','Sat','Harga satuan (Rp)','Jumlah (Rp)'];hd.forEach((h,i)=>put(cl(i+1)+'9',h,{font:{bold:true},fill:'BDD7EE',bd:1,al:{horizontal:'center',vertical:'middle',wrapText:true}}));
 let r=10;const subs=[];M0.secs.forEach(s=>{put('A'+r,s.L,{font:{bold:true},fill:'DDEBF7',bd:1,al:{horizontal:'center'}});put('B'+r,s.name,{font:{bold:true},fill:'DDEBF7',bd:1});for(let c=3;c<=7;c++)put(cl(c)+r,null,{fill:'DDEBF7',bd:1});r++;const a=r;
  s.items.forEach((it,i)=>{put('A'+r,i+1,{bd:1,al:{horizontal:'center'}});put('B'+r,it.name,{bd:1,al:{wrapText:true,vertical:'top'}});put('C'+r,it.spec||null,{bd:1,al:{wrapText:true,vertical:'top'}});put('D'+r,it.vol,{bd:1,fmt:'#,##0.###'});put('E'+r,it.sat,{bd:1,al:{horizontal:'center'}});put('F'+r,it.price,{bd:1,fmt:'#,##0'});put('G'+r,{formula:`D${r}*F${r}`,result:it.vol*it.price},{bd:1,fmt:'#,##0'});r++});
  put('B'+r,'Subtotal '+s.L,{font:{bold:true},fill:'F2F2F2',bd:1});for(let c=3;c<=6;c++)put(cl(c)+r,null,{fill:'F2F2F2',bd:1});put('A'+r,null,{fill:'F2F2F2',bd:1});put('G'+r,{formula:`SUM(G${a}:G${r-1})`},{font:{bold:true},fmt:'#,##0',fill:'F2F2F2',bd:1});subs.push(r);r+=2});
 const J=r,t=totals(),lab=[['JUMLAH PEKERJAAN',subs.map(q=>'G'+q).join('+')],['Overhead',`G${J}*${(+P.overhead||0)/100}`],['TOTAL ANGGARAN (BELUM PAJAK)',`G${J}+G${J+1}`],['DIBULATKAN',`ROUNDDOWN(G${J+2},-${+P.rg||0})`],['Disc',null],['GRAND TOTAL',`G${J+3}-G${J+4}`]];
 lab.forEach(([l,f],k)=>{put('F'+(J+k),l+(k===1&&+P.overhead?' '+P.overhead+'%':''),{font:{bold:true},al:{horizontal:'right'}});put('G'+(J+k),f?{formula:f}:(+P.disc||0),{font:{bold:true},fmt:'#,##0',bd:1,fill:k===5?'FFFF00':undefined})});
 [[1,6],[2,48],[3,24],[4,10],[5,7],[6,18],[7,20]].forEach(([c,w])=>ws.getColumn(c).width=w);ws.pageSetup={paperSize:9,orientation:'portrait',fitToPage:true,fitToWidth:1,fitToHeight:0,margins:{left:.4,right:.4,top:.6,bottom:.6,header:.3,footer:.3}};ws.views=[{state:'frozen',ySplit:9,showGridLines:false}];
 return{buf:await wb.xlsx.writeBuffer(),gt:t.gt}}
$('mkR').onclick=async()=>{if(!preflight())return;try{say('Membuat RAB klien…');await libs();const r=await makeRabKlien();const n=dl(r.buf,'RAB_'+(P.meta.quo||P.meta.project||'klien').replace(/[\\/:*?"<>|]+/g,'_')+'.xlsx',XT);say('RAB klien dibuat: '+n+' · grand total '+fm(r.gt)+' (tanpa RAP & margin).')}catch(err){say('Error: '+err.message);console.error(err)}};
/* ---------- start ---------- */
(function(){let o=null;try{o=JSON.parse(localStorage.getItem(LSK)||'null')}catch(e){}try{P=o?validP(o):blank()}catch(e){P=blank()}catOpts();writeUI();render();if(o)say('Proyek terakhir dimuat dari browser ini.')})();
