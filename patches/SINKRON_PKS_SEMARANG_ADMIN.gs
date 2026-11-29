/* (PEL3 + V6) SINKRON FILE ADMIN <- FILE STAFF (dibuat otomatis oleh HTML). Upah per pekerjaan+pelaksana (BOBOT PEK), material (AHS + MATERIAL), katalog AHSP; menu Tarif & Material. Tempel di file ADMIN: Extensions > Apps Script (hapus isi lama, tempel seluruhnya). */
var CFG={"N":75,"LASTR":88,"B0":40,"NT":7,"NP":40,"NSAT":8,"NKS":8,"RTB":52,"RTH":53,"RT1":54,"D1":98,"Q":[9,10,11,12,15,16,17,18,19,20,21,22,23,24,25,26,27,28,29,30,31,32,33,34,35,36,37,38,39,40,41,42,43,44,45,46,47,48,49,50,51,52,53,54,57,58,59,60,61,62,63,64,65,66,67,68,69,70,71,72,73,74,75,76,77,78,79,80,81,82,83,84,85,86,87]};
function extractId_(v){var m=String(v||'').match(/\/d\/([a-zA-Z0-9_-]+)/);return m?m[1]:String(v||'').trim();}
function baca_(src,sheet,a1){
  var s=src.getSheetByName(sheet);
  if(!s)throw new Error('Sheet tidak ada di file STAFF: '+sheet);
  return s.getRange(a1).getValues();
}
function tulis_(dst,cell,v){
  dst.getRange(cell).offset(0,0,v.length,v[0].length).setValues(v);
}
function sinkron(){
  var ss=SpreadsheetApp.getActive(),su=ss.getSheetByName('SETUP'),ds=ss.getSheetByName('DATA STAF');
  try{
    var id=extractId_(su.getRange('B3').getValue());
    if(!id)throw new Error('ID/URL file STAFF belum diisi di SETUP!B3');
    var st=SpreadsheetApp.openById(id),N=CFG.N,L=CFG.LASTR,n=L-7;
    /* semua blok disejajarkan ke NOMOR BARIS RAB (baris 8..LASTR): baris yang sama = item yang sama */
    var ph=st.getSheetByName('PRODUKTIVITAS HARIAN');if(!ph)throw new Error('Sheet tidak ada di file STAFF: PRODUKTIVITAS HARIAN');
    var v=ph.getRange('B5:J'+(4+N)).getValues(),out=[],i,hit=0;
    for(i=0;i<n;i++)out.push(['','','','','','','','','']);
    v.forEach(function(r){var ref=Number(r[0]);if(ref>=8&&ref<=L){out[ref-8]=r;hit++;}});
    if(hit!==N)throw new Error('Jumlah item di PRODUKTIVITAS HARIAN ('+hit+') tidak sama dengan '+N+'. Apakah ada baris yang disisipkan/dihapus di file STAFF?');
    var bp=st.getSheetByName('BOBOT PEK');if(!bp)throw new Error('Sheet tidak ada di file STAFF: BOBOT PEK');
    /* kolom & baris BOBOT PEK dicari lewat JUDUL kolom + isi uraian (bukan koordinat tetap) */
    var bv=bp.getRange(1,1,Math.max(bp.getLastRow(),L),Math.max(bp.getLastColumn(),21)).getValues(),cU=-1,cC=-1,cS=-1,cV=-1,cN=-1,h0=-1,r,c,t,cP=[-1,-1,-1,-1,-1],pv=[[],[],[],[],[]],cM=-1,mm=[];
    for(r=0;r<Math.min(15,bv.length)&&cU<0;r++)for(c=0;c<bv[r].length;c++){t=String(bv[r][c]).trim().toUpperCase();if(t==='PELAKSANA'&&cU<0){cU=c;h0=r}if(t==='URAIAN PEKERJAAN'&&cC<0)cC=c;if(t==='STATUS ITEM'&&cS<0)cS=c;if(t==='VOLUME REVISI'&&cV<0)cV=c;if(t==='CATATAN STATUS'&&cN<0)cN=c;if(/^(VOLUME PELAKSANA|PELAKSANA) [1-5]/.test(t))cP[Number(t.replace(/^\D+ (\d).*$/,'$1'))-1]=c;if(t==='MODE PEMBAGIAN')cM=c;}
    if(cU<0||cC<0||cS<0||cV<0||cN<0)throw new Error('Judul kolom PELAKSANA / Uraian Pekerjaan / STATUS ITEM / VOLUME REVISI / CATATAN STATUS tidak ditemukan di BOBOT PEK (baris 1-15)');
    var key=function(x){return String(x).replace(/\s+/g,' ').trim();},used={},kk=[],ll=[],ss=[],vv=[],nn=[],miss=[];
    for(i=0;i<n;i++){kk.push(['']);ll.push(['']);ss.push(['']);vv.push(['']);nn.push(['']);pv.forEach(function(a){a.push(['']);});mm.push(['']);}
    v.forEach(function(q){var ref=Number(q[0]);if(!(ref>=8&&ref<=L))return;var it=key(q[3]),rr=ref-1,ok=(rr<bv.length&&key(bv[rr][cC])===it&&!used[rr]);
      if(!ok){var best=-1,d,bd=1e9;for(var z=h0+1;z<bv.length;z++){if(!used[z]&&key(bv[z][cC])===it){d=Math.abs(z-rr);if(d<bd){bd=d;best=z;}}}if(best<0){miss.push(ref);return;}rr=best;}
      used[rr]=1;kk[ref-8]=[bv[rr][cU]];ll[ref-8]=[bv[rr][cC]];ss[ref-8]=[String(bv[rr][cS]).trim().toUpperCase()];vv[ref-8]=[(typeof bv[rr][cV]==='number'&&bv[rr][cV]>0)?bv[rr][cV]:''];nn[ref-8]=[String(bv[rr][cN]||'')];cP.forEach(function(cc,k){var x=cc>=0?bv[rr][cc]:'';pv[k][ref-8]=[(typeof x==='number'&&x>0)?x:''];});mm[ref-8]=[cM>=0?String(bv[rr][cM]||'').trim().toUpperCase():''];});
    if(miss.length)throw new Error('Item tidak ditemukan di BOBOT PEK (baris RAB '+miss.slice(0,10).join(',')+(miss.length>10?'...':'')+'): uraian di BOBOT PEK berbeda dengan PRODUKTIVITAS HARIAN');
    var kal=baca_(st,'KALENDER MINGGU','A'+CFG.B0+':K'+(CFG.B0+CFG.NT-1)),rkn=baca_(st,'REKAP PELAKSANA','B7:B'+(6+CFG.NP));
    /* SEMUA data sudah terbaca & lolos cek; baru menulis (tidak ada data setengah jadi bila gagal) */
    ds.getRange('A8:L'+L).clearContent();
    ds.getRange(8,32,n,6).clearContent();
    ds.getRange(8,1,n,9).setValues(out);
    ds.getRange(8,10,n,1).setValues(ss);
    ds.getRange(8,27,n,1).setValues(vv);
    ds.getRange(8,29,n,1).setValues(nn);
    for(var k2=0;k2<5;k2++)ds.getRange(8,32+k2,n,1).setValues(pv[k2]);
    ds.getRange(8,37,n,1).setValues(mm);
    ds.getRange(8,11,n,1).setValues(kk);
    ds.getRange(8,12,n,1).setValues(ll);
    tulis_(ds,'M5',kal);
    tulis_(ds,'Y5',rkn);
    su.getRange('B5').setValue('OK '+Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'dd-MMM-yyyy HH:mm')+' ('+hit+' item)');
    try{if(manAktif_())manKeAdmin();else su.getRange('B5').setValue(su.getRange('B5').getValue()+' | manual: belum aktif (menu Sinkron > Pasang sinkron manual)');}catch(x){su.getRange('B5').setValue(su.getRange('B5').getValue()+' | manual GAGAL: '+x.message);}
  }catch(e){
    su.getRange('B5').setValue('GAGAL: '+e.message);
    throw e;
  }
}
/* Tarif 2 arah: ketik Upah satuan (kolom H, tabel DETAIL) -> otomatis masuk tabel TARIF (pelaksana x satuan). Tabel TARIF -> kolom H lewat rumus.
   Posisi tabel dicari lewat JUDUL, dan nomor item dibaca dari rumus kolom D baris itu sendiri: aman bila baris disisipkan/dihapus. */
/* ===== MANUAL TAMBAH / KURANG: sinkron 2 arah STAFF <-> ADMIN (blok [MANUAL] ... [AKHIR MANUAL] pada sheet PERUBAHAN) =====
   Kolom dicari lewat judul header (KODE, AREA, URAIAN, STATUS, ALASAN/DESKRIPSI, VOLUME, SAT., T/K, HARGA SATUAN, KETERANGAN),
   jadi aman bila kolom disisip / digeser. Penanda blok ada di satu kolom yang berisi tulisan [MANUAL] (SEK, SUB, [AKHIR MANUAL]).
   Kode (KODE) dihitung rumus, tidak disalin. Harga hanya ada di ADMIN dan diikat ke uraian+satuan. */
var MAN={ST:{sheet:'PERUBAHAN PEKERJAAN'},AD:{sheet:'PERUBAHAN (Rp)'}};
function manCols_(sh,hdr){
  var v=sh.getRange(hdr,1,1,30).getValues()[0],m={ar:0,ur:0,st:0,ds:0,vo:0,sa:0,tk:0,hg:0,ke:0},i,t;
  for(i=0;i<v.length;i++){
    t=String(v[i]).toUpperCase().replace(/^\s+/,'');
    if(t.indexOf('AREA')===0)m.ar=i+1;
    else if(t.indexOf('URAIAN')===0)m.ur=i+1;
    else if(t.indexOf('STATUS')===0)m.st=i+1;
    else if(t.indexOf('ALASAN')===0||t.indexOf('DESKRIPSI')===0)m.ds=i+1;
    else if(t.indexOf('VOLUME')===0)m.vo=i+1;
    else if(t.indexOf('SAT')===0)m.sa=i+1;
    else if(t==='T/K')m.tk=i+1;
    else if(t.indexOf('HARGA SATUAN')===0)m.hg=i+1;
    else if(t.indexOf('KETERANGAN')===0)m.ke=i+1;
  }
  var miss=['ur','st','ds','vo','sa','tk','ke'].filter(function(k){return !m[k]});
  if(miss.length)throw new Error('Header manual tidak lengkap di '+sh.getName()+' (baris '+hdr+'): '+miss.join(', '));
  m.last=Math.max(m.ke,m.hg,m.ar,m.ur,m.st,m.ds,m.vo,m.sa,m.tk)+3;
  return m;
}
function manSecs_(sh){
  var last=sh.getLastRow(),W=Math.max(sh.getLastColumn(),20),V=sh.getRange(1,1,last,W).getValues(),
      mc=0,i,j,t,s=-1,e=-1,secs=[],cur=null;
  for(i=0;i<last&&!mc;i++)for(j=0;j<W;j++)if(String(V[i][j]).trim()==='[MANUAL]'){mc=j+1;s=i+1;break;}
  if(!mc)throw new Error('Penanda [MANUAL] tidak ditemukan di sheet '+sh.getName()+'. Blok dihapus / diubah?');
  for(i=s;i<last;i++){
    t=String(V[i][mc-1]).trim();
    if(t==='[AKHIR MANUAL]'){e=i+1;break;}
    if(t==='SEK'){cur={h:i+1,sub:0,t:''};secs.push(cur);for(j=0;j<W;j++){var q=String(V[i][j]).trim();if(q.length>2){cur.t=manKey_(q);break;}}}
    else if(t==='SUB'&&cur&&!cur.sub)cur.sub=i+1;
  }
  if(e<0)throw new Error('Penanda [AKHIR MANUAL] tidak ditemukan di sheet '+sh.getName());
  secs.forEach(function(x){if(!x.sub||x.sub-x.h<2)throw new Error('Seksi manual rusak di '+sh.getName()+' (baris '+x.h+'): minimal 1 baris data antara judul seksi dan Subtotal.');});
  var hdr=s+1;for(i=0;i<s;i++)if(String(V[i][mc-1]).trim()==='[HDR]'){hdr=i+1;break;}
  return {s:s,e:e,mc:mc,secs:secs,hdr:hdr};
}
function manKey_(x){return String(x==null?'':x).replace(/ +/g,' ').trim().toLowerCase();}
function manRead_(sh,C,info){
  return info.secs.map(function(x){
    var n=x.sub-x.h-1,v=sh.getRange(x.h+1,1,n,C.last).getValues();
    return v.map(function(r){
      var g=function(k){return C[k]?r[C[k]-1]:'';};
      return {ar:g('ar'),tk:g('tk'),ur:g('ur'),st:g('st'),ds:g('ds'),vo:g('vo'),sa:g('sa'),ke:g('ke'),hg:g('hg')};
    });
  });
}
function manAlign_(sh,x,n,C){
  var cur=x.sub-x.h-1,nc=C.last;
  while(cur<n){
    sh.insertRowBefore(x.sub-1);
    sh.getRange(x.sub,1,1,nc).copyTo(sh.getRange(x.sub-1,1,1,nc));
    x.sub++;cur++;
  }
  while(cur>n&&cur>1){sh.deleteRow(x.sub-1);x.sub--;cur--;}
}
/* pasangkan seksi antar file lewat judul (bukan nomor), supaya beda jumlah seksi tidak merusak sinkron */
function manPairs_(src,dst){
  var out={secs:[],idx:[],miss:[]};
  dst.secs.forEach(function(x){var i=src.secs.findIndex(function(y){return y.t===x.t;});if(i>=0){out.secs.push(x);out.idx.push(i);}else out.miss.push(x.t);});
  return out;
}
function manWrite_(sh,C,info,data,prices){
  var k,i,col;
  for(k=info.secs.length-1;k>=0;k--){
    var x=info.secs[k],rows=data[k]||[];
    manAlign_(sh,x,Math.max(1,rows.length),C);
    var n=x.sub-x.h-1,r0=x.h+1;
    col=function(f){var o=[];for(i=0;i<n;i++)o.push([rows[i]&&rows[i][f]!=null?rows[i][f]:'']);return o;};
    ['ar','tk','ur','st','ds','vo','sa','ke'].forEach(function(f){if(C[f])sh.getRange(r0,C[f],n,1).setValues(col(f));});
    if(C.hg&&prices){var hv=[];for(i=0;i<n;i++){var q=rows[i]?prices[manKey_(rows[i].ur)+'|'+manKey_(rows[i].sa)]:'';hv.push([q==null?'':q]);}sh.getRange(r0,C.hg,n,1).setValues(hv);}
  }
}
function manStaff_(){
  var ad=SpreadsheetApp.getActive(),su=ad.getSheetByName('SETUP'),id=extractId_(su.getRange('B3').getValue());
  if(!id)throw new Error('ID/URL file STAFF belum diisi di SETUP!B3');
  var st=SpreadsheetApp.openById(id),sh=st.getSheetByName(MAN.ST.sheet);
  if(!sh)throw new Error('Sheet tidak ada di file STAFF: '+MAN.ST.sheet);
  return {ad:ad,st:st,shS:sh,shA:ad.getSheetByName(MAN.AD.sheet)};
}
/* STAFF -> ADMIN (baris + isi dari STAFF; harga ADMIN dipertahankan lewat uraian+sat) */
function manKeAdmin(){
  var o=manStaff_(),iS=manSecs_(o.shS),iA=manSecs_(o.shA),cS=manCols_(o.shS,iS.hdr),cA=manCols_(o.shA,iA.hdr);
  var dS=manRead_(o.shS,cS,iS),dA=manRead_(o.shA,cA,iA),prices={},p=manPairs_(iS,iA);
  dA.forEach(function(sec){sec.forEach(function(r){if(manKey_(r.ur)&&r.hg!==''&&r.hg!=null)prices[manKey_(r.ur)+'|'+manKey_(r.sa)]=r.hg;});});
  PropertiesService.getDocumentProperties().setProperty('MAN_TS',String(Date.now()));
  manWrite_(o.shA,cA,{secs:p.secs},p.idx.map(function(i){return dS[i];}),prices);
  PropertiesService.getDocumentProperties().setProperty('MAN_TS',String(Date.now()));
  var msg='Manual STAFF -> ADMIN selesai'+(p.miss.length?'. Seksi di ADMIN tidak ada: '+p.miss.join(' | '):'');
  SpreadsheetApp.getActive().toast(msg,'Sinkron',8);
}
/* ADMIN -> STAFF (tanpa harga) */
function manKeStaff(){
  var o=manStaff_(),iS=manSecs_(o.shS),iA=manSecs_(o.shA),cS=manCols_(o.shS,iS.hdr),cA=manCols_(o.shA,iA.hdr);
  var dA=manRead_(o.shA,cA,iA),p=manPairs_(iA,iS);
  manWrite_(o.shS,cS,{secs:p.secs},p.idx.map(function(i){return dA[i];}),null);
  var msg='Manual ADMIN -> STAFF selesai'+(p.miss.length?'. Seksi di STAFF tidak ada di ADMIN (tidak diubah): '+p.miss.join(' | '):'');
  SpreadsheetApp.getActive().toast(msg,'Sinkron',8);
}
function manAktif_(){return ScriptApp.getProjectTriggers().some(function(t){return t.getHandlerFunction()==='onEditManual';});}
function onEditManual(e){
  try{
    if(!e||!e.range)return;
    var sh=e.range.getSheet();if(sh.getName()!==MAN.AD.sheet)return;
    var info=manSecs_(sh),C=manCols_(sh,info.hdr),r1=e.range.getRow(),r2=e.range.getLastRow();
    if(r2<info.s||r1>info.e)return;
    var c1=e.range.getColumn(),c2=e.range.getLastColumn(),hit=false,c,d=[C.ar,C.ur,C.st,C.ds,C.vo,C.sa,C.tk,C.ke];
    for(c=c1;c<=c2;c++)if(d.indexOf(c)>=0)hit=true;
    if(hit)manKeStaff();
  }catch(x){SpreadsheetApp.getActive().toast('Sinkron manual gagal: '+x.message,'Sinkron',10);}
}
function onChangeManual(e){
  try{
    if(!e||(e.changeType!=='INSERT_ROW'&&e.changeType!=='REMOVE_ROW'))return;
    var ts=Number(PropertiesService.getDocumentProperties().getProperty('MAN_TS')||0);
    if(Date.now()-ts<30000)return;
    var sh=SpreadsheetApp.getActiveSheet();if(!sh||sh.getName()!==MAN.AD.sheet)return;
    manKeStaff();
  }catch(x){SpreadsheetApp.getActive().toast('Sinkron manual gagal: '+x.message,'Sinkron',10);}
}
function pasangManual(){
  ScriptApp.getProjectTriggers().forEach(function(t){var h=t.getHandlerFunction();if(h==='onEditManual'||h==='onChangeManual')ScriptApp.deleteTrigger(t);});
  var ss=SpreadsheetApp.getActive();
  ScriptApp.newTrigger('onEditManual').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('onChangeManual').forSpreadsheet(ss).onChange().create();
  ss.toast('Sinkron manual 2 arah aktif (ADMIN -> STAFF langsung; STAFF -> ADMIN saat Sinkron).','Sinkron',8);
}
function matikanOtomatis(){
  ScriptApp.getProjectTriggers().forEach(function(t){if(t.getHandlerFunction()==='sinkron')ScriptApp.deleteTrigger(t);});
}
function pasangOtomatis(){
  matikanOtomatis();
  ScriptApp.newTrigger('sinkron').timeBased().everyMinutes(15).create();
}
/* ===================== UPAH + MATERIAL + AHSP (V5) =====================
   BOBOT PEK (ADMIN): 1 baris = 1 pekerjaan; nomor baris SAMA dengan RAB UPDATE / NILAI PROGRES / DATA STAF.
   G:I pelaksana 1 (nama, volume/%, UPAH kuning) ... S:U pelaksana 5. V = CEK. W:AA (tersembunyi) = nama saat upah diisi.
   AC:AG material kantor/sat, material dibeli pelaksana/sat, RAP item, nilai RAB item, selisih (dari sheet AHS).
   AHS: komponen material per pekerjaan (pilih dari MATERIAL x koefisien). MATERIAL: master harga satuan. AHSP: katalog koefisien (data bawaan di akhir file).
   NILAI PROGRES AM:AQ membaca langsung sel UPAH di baris yang sama. Upah hanya dipakai bila nama pelaksana sekarang = nama saat upah diisi. */
var BP={SH:'BOBOT PEK',AR:'ARSIP_UPGRADE_V3',R0:8,NM:[7,10,13,16,19],VL:[8,11,14,17,20],UP:[9,12,15,18,21],CEK:22,GD:[23,24,25,26,27],RAW:28,MAT:[29,30,31,32,33],AHSP:[34,35,36]};
var MT={SH:'MATERIAL',R0:7,RN:1000};
var AP={SH:'AHSP',R0:7,RN:1006};
var AH={SH:'AHS',R0:7,RN:1006};

function colL_(n){var s='',m;while(n>0){m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=Math.floor((n-1)/26);}return s;}
function bpKunci_(fn){
  var lk=LockService.getDocumentLock();
  if(!lk.tryLock(30000))throw new Error('Spreadsheet sedang dipakai proses lain. Coba lagi sebentar lagi.');
  try{return fn();}finally{lk.releaseLock();}
}

function bpNKS_(){return CFG.NKS!=null?CFG.NKS:3;}

function bpB50_(rp){
  var v=rp.getRange(1,2,Math.min(rp.getLastRow(),150),1).getValues();
  for(var i=0;i<v.length;i++)if(String(v[i][0]).indexOf('Item bertugas tapi tarif belum diisi')===0)return i+1;
  return 0;
}

function bpAktif_(){
  var np=SpreadsheetApp.getActive().getSheetByName('NILAI PROGRES');if(!np)return false;
  var F=np.getRange(BP.R0,39,CFG.LASTR-BP.R0+1,1).getFormulas();
  for(var i=0;i<F.length;i++)if(F[i][0]!=='')return String(F[i][0]).indexOf("'BOBOT PEK'!")>=0;
  return false;
}

function bpItems_(){
  var ss=SpreadsheetApp.getActive(),np=ss.getSheetByName('NILAI PROGRES'),ds=ss.getSheetByName('DATA STAF'),n=CFG.LASTR-BP.R0+1;
  if(!np||!ds)throw new Error('Sheet NILAI PROGRES / DATA STAF tidak ditemukan');
  var V=np.getRange(BP.R0,1,n,48).getValues(),R=ds.getRange(BP.R0,1,n,1).getValues(),out=[],i,k,v,nm;
  var num=function(z){return Number(z)||0;};
  for(i=0;i<n;i++){
    if(Number(R[i][0])!==i+BP.R0)continue;
    v=V[i];nm=[];
    for(k=0;k<5;k++)nm.push(String(v[28+k]==null?'':v[28+k]).trim());
    out.push({r:i+BP.R0,uraian:String(v[1]==null?'':v[1]),st:String(v[18]==null?'':v[18]).trim().toUpperCase(),vol:num(v[2]),names:nm,
      am:[38,39,40,41,42].map(function(z){return num(v[z]);}),ong:[43,44,45,46,47].map(function(z){return num(v[z]);}),oc:num(v[14])});
  }
  return out;
}

function bpFA_(r){
  var N="'NILAI PROGRES'!",D="'DATA STAF'!";
  return [
    'IF('+N+'A'+r+'="","",'+N+'A'+r+')',
    'IF('+N+'B'+r+'="","",'+N+'B'+r+')',
    'IF(ISTEXT('+N+'D'+r+'),'+N+'D'+r+',"")',
    'IF(ISNUMBER('+N+'C'+r+'),'+N+'C'+r+',"")',
    'IF('+N+'S'+r+'="","",'+N+'S'+r+')',
    'IF('+D+'$A'+r+'<>'+r+',"",IF(TRIM('+D+'$AK'+r+'&"")="","VOLUME",UPPER(TRIM('+D+'$AK'+r+'&""))))'
  ].map(function(x){return '='+x;});
}

function bpFS_(r,k){
  var N="'NILAI PROGRES'!",D="'DATA STAF'!",a=N+colL_(29+k)+r,nm=colL_(BP.NM[k])+r,v=D+colL_(32+k)+r;
  return ['=IF('+a+'="","",'+a+')','=IF('+nm+'="","",IF('+v+'="","",'+v+'))'];
}

function bpFAM_(r,k){
  var nm=colL_(29+k)+r;
  return '=IF(OR('+nm+'="",UPPER(TRIM($S'+r+'))="BATAL"),0,IF(TRIM(\'BOBOT PEK\'!'+colL_(BP.GD[k])+r+'&"")=TRIM('+nm+'),N(\'BOBOT PEK\'!'+colL_(BP.UP[k])+r+'),0))';
}

function bpFB50_(){
  var rg="'BOBOT PEK'!$V$"+BP.R0+':$V$'+CFG.LASTR;
  return '="Item bertugas tapi tarif belum diisi: "&(COUNTIF('+rg+',"*UPAH KOSONG*")+COUNTIF('+rg+',"*NAMA BERUBAH*"))';
}

function bpArsip_(items){
  var ss=SpreadsheetApp.getActive(),np=ss.getSheetByName('NILAI PROGRES'),rp=ss.getSheetByName('REKAP PELAKSANA (Rp)'),n=CFG.LASTR-BP.R0+1,i,k;
  var F=np.getRange(BP.R0,39,n,5).getFormulas(),X=np.getRange(BP.R0,49,n,2).getFormulas(),Vv=np.getRange(BP.R0,39,n,5).getValues();
  var sh=ss.getSheetByName(BP.AR)||ss.insertSheet(BP.AR);sh.clear();
  sh.getRange(1,1,1,13).setValues([['Baris NP','F_AM','F_AN','F_AO','F_AP','F_AQ','F_AW','F_AX','V_AM','V_AN','V_AO','V_AP','V_AQ']]).setFontWeight('bold');
  sh.getRange(2,2,n,7).setNumberFormat('@');                              /* rumus disimpan sebagai TEKS */
  var rows=[];for(i=0;i<n;i++)rows.push([i+BP.R0].concat(F[i],X[i],Vv[i]));
  sh.getRange(2,1,n,13).setValues(rows);
  var b50=bpB50_(rp),fb=b50?rp.getRange(b50,2).getFormula():'',s=0;
  items.forEach(function(x){x.ong.forEach(function(o){s+=o;});});
  sh.getRange(1,15,4,1).setValues([['B50_BARIS'],['B50_RUMUS'],['SUM_ONGKOS'],['WAKTU']]);
  sh.getRange(2,16).setNumberFormat('@');
  sh.getRange(1,16,4,1).setValues([[b50],[fb],[s],[new Date()]]);
  sh.hideSheet();
}

function bpUpgrade_(){
  var ss=SpreadsheetApp.getActive(),np=ss.getSheetByName('NILAI PROGRES'),rp=ss.getSheetByName('REKAP PELAKSANA (Rp)'),L=CFG.LASTR,n=L-BP.R0+1,k,i,r;
  var already=bpAktif_(),items=bpItems_(),info={impor:0,sudah:already};
  if(!already)bpArsip_(items);
  var sh=bpBangun_();
  if(already)return info;
  /* impor upah dari nilai AM:AQ yang tampil sekarang (hanya sel upah yang masih kosong) */
  var upV=[],gdV=[],byR={},pre=0;
  items.forEach(function(x){byR[x.r]=x;x.ong.forEach(function(o){pre+=o;});});
  for(k=0;k<5;k++){upV.push(sh.getRange(BP.R0,BP.UP[k],n,1).getValues());gdV.push(sh.getRange(BP.R0,BP.GD[k],n,1).getValues());}
  var bad=[];
  items.forEach(function(x){
    for(k=0;k<5;k++){
      var nm=x.names[k];if(!nm||x.st==='BATAL')continue;
      var i0=x.r-BP.R0,cur=upV[k][i0][0],old=x.am[k];
      if(cur===''||cur===null){
        if(old>0){upV[k][i0][0]=old;gdV[k][i0][0]=nm;info.impor++;}
      }else if(Math.abs((Number(cur)||0)-old)>0.005){bad.push('baris '+x.r+' '+nm);}
    }
  });
  if(bad.length)throw new Error('BOBOT PEK sudah berisi upah yang BEDA dari upah lama di: '+bad.slice(0,5).join('; ')+'. Tidak ada yang diubah di NILAI PROGRES. Samakan atau kosongkan sel itu, lalu ulangi.');
  for(k=0;k<5;k++){sh.getRange(BP.R0,BP.UP[k],n,1).setValues(upV[k]);sh.getRange(BP.R0,BP.GD[k],n,1).setValues(gdV[k]);}
  SpreadsheetApp.flush();
  /* pindahkan rumus AM:AQ */
  var F=np.getRange(BP.R0,39,n,5).getFormulas();
  for(i=0;i<n;i++)for(k=0;k<5;k++)if(F[i][k]!=='')F[i][k]=bpFAM_(i+BP.R0,k);
  np.getRange(BP.R0,39,n,5).setFormulas(F);
  np.getRange(BP.R0,49,n,2).clearContent();
  var b50=bpB50_(rp);if(b50)rp.getRange(b50,2).setFormula(bpFB50_());
  bpCatatan_(true);
  SpreadsheetApp.flush();
  /* cek sesudah: upah per pelaksana dan total harus sama persis */
  var after=bpItems_(),post=0,diff=[];
  after.forEach(function(x){x.ong.forEach(function(o){post+=o;});var o=byR[x.r];for(k=0;k<5;k++)if(Math.abs(x.am[k]-o.am[k])>0.005)diff.push('baris '+x.r+' '+x.names[k]);});
  if(diff.length||Math.abs(post-pre)>1){
    bpRollback_();
    throw new Error('Cek sesudah upgrade GAGAL ('+diff.slice(0,5).join('; ')+'; total sebelum '+Math.round(pre)+' sesudah '+Math.round(post)+'). Sudah di-ROLLBACK otomatis.');
  }
  info.total=Math.round(post);
  return info;
}

function bpRollback_(){
  var ss=SpreadsheetApp.getActive(),np=ss.getSheetByName('NILAI PROGRES'),rp=ss.getSheetByName('REKAP PELAKSANA (Rp)'),ar=ss.getSheetByName(BP.AR),n=CFG.LASTR-BP.R0+1;
  if(!ar)throw new Error('Sheet '+BP.AR+' tidak ada: rollback otomatis tidak bisa dilakukan.');
  var d=ar.getRange(2,1,n,8).getValues(),F=[],X=[],i;
  for(i=0;i<n;i++){
    F.push([d[i][1],d[i][2],d[i][3],d[i][4],d[i][5]].map(function(f){return String(f||'');}));
    X.push([String(d[i][6]||''),String(d[i][7]||'')]);
  }
  np.getRange(BP.R0,39,n,5).setFormulas(F);
  np.getRange(BP.R0,49,n,2).setFormulas(X);
  var inf=ar.getRange(1,16,2,1).getValues(),b50=Number(inf[0][0]);
  if(b50&&inf[1][0])rp.getRange(b50,2).setFormula(String(inf[1][0]));
  bpCatatan_(false);
  SpreadsheetApp.flush();
}

function bpDaftarBeda_(){
  var ss=SpreadsheetApp.getActive(),sh=ss.getSheetByName(BP.SH),n=CFG.LASTR-BP.R0+1,out=[],k,i;
  if(!sh)return out;
  var nm=[],up=[],gd=[],ur=sh.getRange(BP.R0,2,n,1).getValues();
  for(k=0;k<5;k++){nm.push(sh.getRange(BP.R0,BP.NM[k],n,1).getValues());up.push(sh.getRange(BP.R0,BP.UP[k],n,1).getValues());gd.push(sh.getRange(BP.R0,BP.GD[k],n,1).getValues());}
  for(i=0;i<n;i++)for(k=0;k<5;k++){
    var a=String(nm[k][i][0]).trim(),g=String(gd[k][i][0]).trim();
    if(a!==''&&up[k][i][0]!==''&&a.toLowerCase()!==g.toLowerCase())out.push({r:i+BP.R0,k:k,nama:a,lama:g,uraian:String(ur[i][0]).slice(0,30)});
  }
  return out;
}

function bpKonfirmasi_(){
  var sh=SpreadsheetApp.getActive().getSheetByName(BP.SH),L=bpDaftarBeda_();
  L.forEach(function(x){sh.getRange(x.r,BP.GD[x.k]).setValue(x.nama);});
  return L.length;
}

function bpStempel_(sh,r1,r2,c1,c2){
  r1=Math.max(r1,BP.R0);if(r2<r1)return;
  var n=r2-r1+1,k,i;
  for(k=0;k<5;k++){
    if(BP.UP[k]<c1||BP.UP[k]>c2)continue;
    var nm=sh.getRange(r1,BP.NM[k],n,1).getValues(),out=[];
    for(i=0;i<n;i++)out.push([String(nm[i][0]).trim()]);
    sh.getRange(r1,BP.GD[k],n,1).setValues(out);
  }
}

/* ---------- CEK baris BOBOT PEK (kolom mentah AB, ditampilkan di kolom V) ---------- */
function bpFRaw_(r){
  var nm=[],vl=[],up=[],gd=[],k;
  for(k=0;k<5;k++){nm.push(colL_(BP.NM[k])+r);vl.push(colL_(BP.VL[k])+r);up.push(colL_(BP.UP[k])+r);gd.push(colL_(BP.GD[k])+r);}
  var S='$E'+r,F='$F'+r,D='$D'+r,MC=BP.MAT.map(function(c){return colL_(c)+r;}),NN="N('NILAI PROGRES'!N"+r+")",
    cnt='('+nm.map(function(x){return '('+x+'<>"")';}).join('+')+')',
    a=nm.map(function(x,k){return 'IF(AND('+x+'<>"",'+up[k]+'=""),"UPAH KOSONG "&'+x+'&"; ","")';}),
    b=nm.map(function(x,k){return 'IF(AND('+x+'<>"",'+up[k]+'<>"",TRIM('+gd[k]+'&"")<>TRIM('+x+')),"NAMA BERUBAH "&'+x+'&" (upah dibuat untuk "&IF(TRIM('+gd[k]+'&"")="","?",TRIM('+gd[k]+'&""))&"); ","")';}),
    c=nm.map(function(x,k){return 'IF(AND('+x+'<>"",'+vl[k]+'<>"",ISTEXT('+vl[k]+')),"ANGKA PEMBAGIAN BUKAN ANGKA "&'+x+'&"; ","")';}),
    s='('+nm.map(function(x,k){return 'IF(AND('+x+'<>"",ISNUMBER('+vl[k]+')),'+vl[k]+',0)';}).join('+')+')',
    sp='('+nm.map(function(x,k){return 'IF(AND('+x+'<>"",ISNUMBER('+vl[k]+')),IF('+vl[k]+'>1,'+vl[k]+'/100,'+vl[k]+'),0)';}).join('+')+')',
    p1='IF(AND('+cnt+'=0,'+S+'="AKTIF",N('+D+')>0),"TANPA PELAKSANA; ","")',
    p2='IF(AND('+cnt+'>0,'+S+'="AKTIF",N('+D+')<=0),"VOLUME KOSONG; ","")',
    pm='IF('+cnt+'<2,"",IF('+F+'="PERSEN",IF('+s+'<=0,"PERSEN BELUM DIISI (dibagi rata); ",IF(ABS('+sp+'-1)>0.001,"PERSEN TOTAL "&TEXT('+sp+'*100,"0.#")&"% (harus 100%); ","")),IF('+F+'="SAMA","",IF('+s+'<=0,"VOLUME PELAKSANA BELUM DIISI (dibagi rata); ",IF(ABS('+s+'-N('+D+'))>0.01,"ALOKASI "&TEXT('+s+',"#,##0.##")&" BEDA DARI VOLUME "&TEXT(N('+D+'),"#,##0.##")&"; ","")))))',
    pu='IF(AND('+F+'<>"VOLUME",'+F+'<>"SAMA",'+F+'<>"PERSEN"),"MODE TIDAK DIKENAL; ","")',
    p3='IF(AND(N('+MC[1]+')>0,'+NN+'>0,'+NN+'<N('+MC[1]+')),"UPAH/BORONGAN LEBIH KECIL DARI MATERIAL PELAKSANA; ","")',
    p4='IF(AND(N('+MC[3]+')>0,N('+MC[4]+')<0),"RAP LEBIH BESAR DARI NILAI RAB; ","")',
    p5='IF(AND($'+colL_(BP.AHSP[0])+r+'<>"",COUNTIF(AHSP!$A$'+AP.R0+':$A$'+AP.RN+',$'+colL_(BP.AHSP[0])+r+')=0),"KODE AHSP TIDAK ADA DI KATALOG; ","")';
  return '=IF(OR('+F+'="",'+S+'="BATAL"),"",'+[p1,p2].concat(a,b,c,[pm,pu,p3,p4,p5]).join('&')+')';
}
function bpFCek_(r){var R='$'+colL_(BP.RAW)+r;return '=IF(OR($F'+r+'="",$E'+r+'="BATAL"),"",IF('+R+'="","OK",LEFT('+R+',LEN('+R+')-2)))';}
/* material & RAP per pekerjaan: AC material kantor/sat, AD material dibeli pelaksana/sat, AE RAP item, AF nilai RAB item, AG selisih */
function bpFMat_(r){
  var H='AHS!$H$'+AH.R0+':$H$'+AH.RN,A='AHS!$A$'+AH.R0+':$A$'+AH.RN,G='AHS!$G$'+AH.R0+':$G$'+AH.RN,
    C=BP.MAT.map(function(c){return colL_(c)+r;}),F='$F'+r,live='OR('+F+'="",$E'+r+'="BATAL")';
  return [
    '=IF('+F+'="","",SUMIFS('+H+','+A+','+r+')-'+C[1]+')',
    '=IF('+F+'="","",SUMIFS('+H+','+A+','+r+','+G+',"PELAKSANA"))',
    '=IF('+live+',"",(N(\'NILAI PROGRES\'!N'+r+')+'+C[0]+')*N($D'+r+'))',
    '=IF('+live+',"",N(\'NILAI PROGRES\'!F'+r+'))',
    '=IF('+live+',"",'+C[3]+'-'+C[2]+')'
  ];
}
/* referensi AHSP per pekerjaan (KODE AHSP di kolom AH): AI upah AHSP /sat, AJ bahan+alat AHSP /sat */
function bpFAhsp_(r){
  var A='AHSP!$A$'+AP.R0+':$A$'+AP.RN,J='AHSP!$J$'+AP.R0+':$J$'+AP.RN,D='AHSP!$D$'+AP.R0+':$D$'+AP.RN,K='AHSP!$K$'+AP.R0+':$K$'+AP.RN,
    code='$'+colL_(BP.AHSP[0])+r,ai=colL_(BP.AHSP[1])+r,guard='OR($F'+r+'="",'+code+'="")',flag='COUNTIFS('+A+','+code+','+K+',"?*")>0';
  return [
    '=IF('+guard+',"",IF(COUNTIF('+A+','+code+')=0,"KODE?",IF('+flag+',"CEK AHSP",SUMIFS('+J+','+A+','+code+','+D+',"A. Tenaga Kerja"))))',
    '=IF('+guard+',"",IF(COUNTIF('+A+','+code+')=0,"KODE?",IF('+flag+',"CEK AHSP",SUMIFS('+J+','+A+','+code+')-N('+ai+'))))'
  ];
}

/* ---------- bangun / perbaiki BOBOT PEK + AHS + MATERIAL (tidak menyentuh sel input) ---------- */
function bpSheet_(nm,after){var ss=SpreadsheetApp.getActive();return ss.getSheetByName(nm)||ss.insertSheet(nm,after.getIndex());}
function bpBangun_(){
  var ss=SpreadsheetApp.getActive(),np=ss.getSheetByName('NILAI PROGRES'),L=CFG.LASTR,R0=BP.R0,n=L-R0+1,items=bpItems_(),isItem={},k,i,r;
  items.forEach(function(x){isItem[x.r]=1;});
  var sh=bpSheet_(BP.SH,np),ah=bpSheet_(AH.SH,sh),ap=bpSheet_(AP.SH,ah),mt=bpSheet_(MT.SH,ap);        /* semua sheet ada dulu sebelum rumus saling merujuk */
  var fa=[],raw=[],cek=[],mf=[];
  for(r=R0;r<=L;r++){fa.push(bpFA_(r));raw.push([bpFRaw_(r)]);cek.push([bpFCek_(r)]);mf.push(bpFMat_(r));}
  sh.getRange(R0,1,n,6).setFormulas(fa);
  for(k=0;k<5;k++){
    var fs=[];for(r=R0;r<=L;r++)fs.push(bpFS_(r,k));
    sh.getRange(R0,BP.NM[k],n,2).setFormulas(fs);
  }
  sh.getRange(R0,BP.CEK,n,1).setFormulas(cek);
  sh.getRange(R0,BP.RAW,n,1).setFormulas(raw);
  sh.getRange(R0,BP.MAT[0],n,5).setFormulas(mf);
  var af=[];for(r=R0;r<=L;r++)af.push(bpFAhsp_(r));
  sh.getRange(R0,BP.AHSP[1],n,2).setFormulas(af);
  sh.getRange(1,1).setValue('BOBOT PEK + UPAH PELAKSANA + RAP (ADMIN)').setFontWeight('bold').setFontSize(13);
  sh.getRange(2,1).setValue('Isi UPAH per satuan (kolom KUNING) untuk tiap pelaksana, di baris pekerjaannya. Nama, volume/% dan status otomatis dari file STAFF: jangan diubah di sini. MATERIAL: isi komponen di sheet AHS (harga dari sheet MATERIAL); hasilnya tampil di kolom hijau. Kolom CEK menjelaskan yang perlu dibenahi.');
  sh.getRange(3,1).setValue('Upah dikunci ke NAMA pelaksana saat diisi. Jika nama/urutan pelaksana di STAFF berubah, upah itu TIDAK dipakai dan CEK menandai: periksa, lalu menu Tarif > Konfirmasi upah sesuai nama sekarang.');
  sh.getRange(4,1).setValue('Perlu dicek:').setFontWeight('bold');
  sh.getRange(4,3).setFormula('=SUMPRODUCT((V'+R0+':V'+L+'<>"")*(V'+R0+':V'+L+'<>"OK"))&" item"').setFontWeight('bold').setFontColor('#C00000');
  var h6=['','','','','','','PELAKSANA 1','','','PELAKSANA 2','','','PELAKSANA 3','','','PELAKSANA 4','','','PELAKSANA 5','','','','','','','','',''],
      h7=['No','Uraian pekerjaan','Sat','Volume','Status','Mode'];
  for(k=0;k<5;k++)h7.push('Nama','Volume / %','UPAH /sat (Rp)');
  h7.push('CEK','nama saat upah diisi 1','nama saat upah diisi 2','nama saat upah diisi 3','nama saat upah diisi 4','nama saat upah diisi 5','cek mentah');
  sh.getRange(6,1,1,28).setValues([h6]).setFontWeight('bold').setBackground('#BDD7EE');
  sh.getRange(7,1,1,28).setValues([h7]).setFontWeight('bold').setBackground('#BDD7EE').setWrap(true).setHorizontalAlignment('center');
  var mc=BP.MAT[0],mL=colL_;
  sh.getRange(6,mc,1,5).setValues([['MATERIAL & RAP (material dari sheet AHS)','','','','']]).setFontWeight('bold').setBackground('#C6E0B4');
  sh.getRange(7,mc,1,5).setValues([['MATERIAL KANTOR /sat (Rp)','MATERIAL DIBELI PELAKSANA /sat (Rp)','RAP item (Rp) = (upah + material kantor) x volume','NILAI RAB item (Rp)','SELISIH RAB - RAP (Rp)']]).setFontWeight('bold').setBackground('#C6E0B4').setWrap(true).setHorizontalAlignment('center');
  sh.getRange(6,BP.AHSP[0],1,3).setValues([['AHSP (referensi dari katalog)','','']]).setFontWeight('bold').setBackground('#D9D2E9');
  sh.getRange(7,BP.AHSP[0],1,3).setValues([['KODE AHSP (isi, mis. 1.1.4.2)','UPAH AHSP /sat (Rp) pembanding upah','BAHAN + ALAT AHSP /sat (Rp) pembanding AHS']]).setFontWeight('bold').setBackground('#D9D2E9').setWrap(true).setHorizontalAlignment('center');
  sh.getRange(5,mc+1).setValue('TOTAL (tanpa item BATAL)').setFontWeight('bold');
  sh.getRange(5,mc+2,1,3).setFormulas([['=SUM('+mL(mc+2)+R0+':'+mL(mc+2)+L+')','=SUM('+mL(mc+3)+R0+':'+mL(mc+3)+L+')','=SUM('+mL(mc+4)+R0+':'+mL(mc+4)+L+')']]).setFontWeight('bold').setNumberFormat('#,##0');
  var W=[40,300,50,70,70,70];for(i=0;i<6;i++)sh.setColumnWidth(i+1,W[i]);
  for(k=0;k<5;k++){sh.setColumnWidth(BP.NM[k],110);sh.setColumnWidth(BP.VL[k],75);sh.setColumnWidth(BP.UP[k],110);}
  sh.setColumnWidth(BP.CEK,380);
  for(i=0;i<5;i++)sh.setColumnWidth(mc+i,125);
  sh.setColumnWidth(BP.AHSP[0],110);sh.setColumnWidth(BP.AHSP[1],130);sh.setColumnWidth(BP.AHSP[2],130);
  var kb=[];for(r=R0;r<=L;r++)kb.push([isItem[r]?'#FFF2CC':'#FFFFFF']);
  var kr=sh.getRange(R0,BP.AHSP[0],n,1),ac=colL_(BP.AHSP[0]);
  kr.setNumberFormat('@').setBackgrounds(kb).setDataValidation(SpreadsheetApp.newDataValidation().requireFormulaSatisfied('=OR('+ac+R0+'="",COUNTIF(AHSP!$A$'+AP.R0+':$A$'+AP.RN+','+ac+R0+')>0)').setAllowInvalid(false).setHelpText('Isi kode AHSP yang ada di sheet AHSP (mis. 1.1.4.2) atau kosongkan.').build());
  sh.getRange(R0,BP.AHSP[1],n,2).setNumberFormat('#,##0');
  sh.getRange(R0,4,n,1).setNumberFormat('#,##0.00');
  sh.getRange(R0,mc,n,5).setNumberFormat('#,##0');
  sh.getRange(R0,2,n,1).setWrap(true);
  var rule=SpreadsheetApp.newDataValidation().requireNumberGreaterThanOrEqualTo(0).setAllowInvalid(false).setHelpText('Isi angka rupiah per satuan (>= 0).').build(),unprot=[],rules=[];
  for(k=0;k<5;k++){
    var bg=[];for(r=R0;r<=L;r++)bg.push([isItem[r]?'#FFF2CC':'#FFFFFF']);
    var ur=sh.getRange(R0,BP.UP[k],n,1);
    ur.setBackgrounds(bg).setNumberFormat('#,##0').setDataValidation(rule);
    unprot.push(ur);
    var uc=colL_(BP.UP[k]),nc=colL_(BP.NM[k]),gc=colL_(BP.GD[k]);
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($'+nc+R0+'<>"",$'+uc+R0+'<>"",TRIM($'+gc+R0+'&"")<>TRIM($'+nc+R0+'))').setBackground('#FFD966').setRanges([ur]).build());
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($'+nc+R0+'<>"",$'+uc+R0+'="")').setBackground('#FFC7CE').setRanges([ur]).build());
  }
  var cr=sh.getRange(R0,BP.CEK,n,1);
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($V'+R0+'<>"",$V'+R0+'<>"OK")').setBackground('#F8D7DA').setFontColor('#9C0006').setRanges([cr]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$V'+R0+'="OK"').setFontColor('#2E7D32').setRanges([cr]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND(ISNUMBER($'+mL(mc+4)+R0+'),$'+mL(mc+4)+R0+'<0)').setFontColor('#9C0006').setRanges([sh.getRange(R0,mc+4,n,1)]).build());
  sh.setConditionalFormatRules(rules);
  sh.setFrozenRows(7);sh.setFrozenColumns(2);
  sh.hideColumns(BP.GD[0],6);
  sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(function(p){p.remove();});
  var pr=sh.protect().setDescription('BOBOT PEK: hanya kolom UPAH (kuning) yang diisi').setWarningOnly(true);
  unprot.push(sh.getRange(R0,BP.AHSP[0],n,1));
  pr.setUnprotectedRanges(unprot);
  var su=ss.getSheetByName('SETUP');
  if(su){
    su.getRange(6,1).setValue('BOBOT PEK perlu dicek:').setFontWeight('bold');
    su.getRange(6,2).setFormula("=SUMPRODUCT(('BOBOT PEK'!V"+R0+":V"+L+"<>\"\")*('BOBOT PEK'!V"+R0+":V"+L+"<>\"OK\"))&\" item (lihat sheet BOBOT PEK kolom CEK)\"");
  }
  matBangun_(mt);ahsBangun_(ah);ahspBangun_(ap);
  return sh;
}

/* ---------- sheet MATERIAL: master harga satuan material (satu-satunya tempat harga diubah) ---------- */
function matF_(r){
  var R0=MT.R0,RN=MT.RN;
  return {F:'=IF($A'+r+'="","",IF(COUNTIF($A$'+R0+':$A$'+RN+',$A'+r+')>1,"NAMA GANDA",IF($B'+r+'="","SATUAN KOSONG",IF(NOT(ISNUMBER($C'+r+')),"HARGA KOSONG","OK"))))'};
}
function matBangun_(sh){
  var R0=MT.R0,RN=MT.RN,n=RN-R0+1,r,F=[];
  for(r=R0;r<=RN;r++)F.push([matF_(r).F]);
  sh.getRange(R0,6,n,1).setFormulas(F);
  sh.getRange(1,1).setValue('MATERIAL: DAFTAR HARGA SATUAN (master)').setFontWeight('bold').setFontSize(13);
  sh.getRange(2,1).setValue('Satu baris = satu material dengan satuan belinya (sak, kg, m3, meter, buah, ...). Ubah HARGA di sini saja: semua AHS dan RAP ikut berubah. Tambah material baru di baris kosong (nama harus unik). Sheet AHS memilih material dari daftar ini.');
  sh.getRange(3,1).setValue('Isi dari file/daftar harga Anda sendiri, atau muat daftar Kota Semarang & katalog AHSP lewat menu Material.');
  sh.getRange(4,1).setValue('Perlu dicek:').setFontWeight('bold');
  sh.getRange(4,3).setFormula('=SUMPRODUCT((F'+R0+':F'+RN+'<>"")*(F'+R0+':F'+RN+'<>"OK"))&" baris"').setFontWeight('bold').setFontColor('#C00000');
  sh.getRange(6,1,1,6).setValues([['Material','Sat','HARGA (Rp/sat)','Update harga','Sumber / catatan','CEK']]).setFontWeight('bold').setBackground('#BDD7EE').setWrap(true).setHorizontalAlignment('center');
  var W=[330,70,120,100,330,140];for(var i=0;i<6;i++)sh.setColumnWidth(i+1,W[i]);
  [1,2,3,5].forEach(function(c){sh.getRange(R0,c,n,1).setBackground('#FFF2CC');});
  sh.getRange(R0,3,n,1).setNumberFormat('#,##0').setDataValidation(SpreadsheetApp.newDataValidation().requireNumberGreaterThanOrEqualTo(0).setAllowInvalid(false).setHelpText('Isi angka rupiah per satuan.').build());
  sh.getRange(R0,4,n,1).setNumberFormat('dd-mmm-yyyy');
  sh.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($F'+R0+'<>"",$F'+R0+'<>"OK")').setBackground('#F8D7DA').setFontColor('#9C0006').setRanges([sh.getRange(R0,6,n,1)]).build()]);
  sh.setFrozenRows(6);sh.setFrozenColumns(1);
  return sh;
}

/* ---------- sheet AHS: komponen material per pekerjaan (material dipilih dari MATERIAL x koefisien) ---------- */
function ahsF_(r){
  var BN="'BOBOT PEK'!",MA='MATERIAL!$A$'+MT.R0+':$A$'+MT.RN,MB='MATERIAL!$B$'+MT.R0+':$B$'+MT.RN,MC='MATERIAL!$C$'+MT.R0+':$C$'+MT.RN,
    vol='N(IFERROR(INDEX('+BN+'$D:$D,$A'+r+'),0))';
  return {
    B:'=IF($A'+r+'="","",IF(N($A'+r+')<8,"?",IFERROR(INDEX('+BN+'$B:$B,$A'+r+'),"?")))',
    D:'=IF($C'+r+'="","",IFERROR(INDEX('+MB+',MATCH($C'+r+','+MA+',0)),"?"))',
    F:'=IF($C'+r+'="","",IFERROR(N(INDEX('+MC+',MATCH($C'+r+','+MA+',0))),"?"))',
    H:'=IF($A'+r+'="","",IF(AND(ISNUMBER($E'+r+'),N($F'+r+')>0),$E'+r+'*$F'+r+',0))',
    I:'=IF(OR($A'+r+'="",NOT(ISNUMBER($E'+r+'))),"",$E'+r+'*'+vol+')',
    J:'=IF(OR($A'+r+'="",$H'+r+'=""),"",$H'+r+'*'+vol+')',
    K:'=IF(AND($A'+r+'="",$C'+r+'="",$E'+r+'=""),"",IF(N($A'+r+')<8,"ISI NO BARIS (angka baris di sheet BOBOT PEK)",IF(IFERROR(INDEX('+BN+'$F:$F,$A'+r+'),"")="","BARIS BUKAN PEKERJAAN",IF($C'+r+'="","MATERIAL KOSONG",IF($D'+r+'="?","MATERIAL TIDAK ADA DI SHEET MATERIAL",IF(NOT(ISNUMBER($E'+r+')),"KOEFISIEN KOSONG",IF(N($F'+r+')<=0,"HARGA MATERIAL KOSONG (isi di sheet MATERIAL)",IF(AND($G'+r+'<>"",$G'+r+'<>"KANTOR",$G'+r+'<>"PELAKSANA"),"DIBELI OLEH: isi KANTOR atau PELAKSANA","OK"))))))))'
  };
}
function ahsBangun_(sh){
  var R0=AH.R0,RN=AH.RN,n=RN-R0+1,r,B=[],D=[],F=[],H=[],I=[],J=[],K=[];
  for(r=R0;r<=RN;r++){var f=ahsF_(r);B.push([f.B]);D.push([f.D]);F.push([f.F]);H.push([f.H]);I.push([f.I]);J.push([f.J]);K.push([f.K]);}
  sh.getRange(R0,2,n,1).setFormulas(B);
  sh.getRange(R0,4,n,1).setFormulas(D);
  sh.getRange(R0,6,n,1).setFormulas(F);
  sh.getRange(R0,8,n,1).setFormulas(H);
  sh.getRange(R0,9,n,1).setFormulas(I);
  sh.getRange(R0,10,n,1).setFormulas(J);
  sh.getRange(R0,11,n,1).setFormulas(K);
  sh.getRange(1,1).setValue('AHS: MATERIAL PER PEKERJAAN (material x koefisien)').setFontWeight('bold').setFontSize(13);
  sh.getRange(2,1).setValue('Satu baris = satu komponen material pada satu pekerjaan. NO BARIS = angka baris pekerjaan di sheet BOBOT PEK (uraiannya tampil di kolom B untuk dicek). MATERIAL = pilih dari sheet MATERIAL (satuan & harga otomatis). KOEFISIEN = jumlah material untuk 1 SATUAN PEKERJAAN.');
  sh.getRange(3,1).setValue('DIBELI OLEH: KANTOR (masuk RAP kantor) atau PELAKSANA (borongan: material dibeli pelaksana/vendor; hanya pembanding terhadap upah). Kosong = KANTOR. Material tidak dibagi per pelaksana. Contoh: pasang titik lampu = 3 baris (kabel meter, fitting unit, lampu unit) dengan NO BARIS yang sama.');
  sh.getRange(4,1).setValue('Baris perlu dicek:').setFontWeight('bold');
  sh.getRange(4,3).setFormula('=SUMPRODUCT((K'+R0+':K'+RN+'<>"")*(K'+R0+':K'+RN+'<>"OK"))&" baris"').setFontWeight('bold').setFontColor('#C00000');
  sh.getRange(6,1,1,12).setValues([['NO BARIS (BOBOT PEK)','Uraian pekerjaan','Material','Sat material','KOEFISIEN per 1 sat pekerjaan','Harga /sat material (Rp)','DIBELI OLEH','Biaya per 1 sat pekerjaan (Rp)','Kebutuhan total (qty material)','Biaya total (Rp)','CEK','SUMBER (AHSP = diisi otomatis; hapus tulisan agar baris dijaga manual)']]).setFontWeight('bold').setBackground('#BDD7EE').setWrap(true).setHorizontalAlignment('center');
  var W=[80,300,200,80,100,120,100,120,120,120,320,170];for(var i=0;i<12;i++)sh.setColumnWidth(i+1,W[i]);
  [1,3,5,7].forEach(function(c){sh.getRange(R0,c,n,1).setBackground('#FFF2CC');});
  sh.getRange(R0,5,n,1).setNumberFormat('#,##0.####');
  [6,8,10].forEach(function(c){sh.getRange(R0,c,n,1).setNumberFormat('#,##0');});
  sh.getRange(R0,9,n,1).setNumberFormat('#,##0.##');
  var ss=SpreadsheetApp.getActive();
  sh.getRange(R0,1,n,1).setDataValidation(SpreadsheetApp.newDataValidation().requireNumberGreaterThanOrEqualTo(8).setAllowInvalid(false).setHelpText('Isi angka baris pekerjaan di sheet BOBOT PEK.').build());
  sh.getRange(R0,3,n,1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(ss.getSheetByName(MT.SH).getRange(MT.R0,1,MT.RN-MT.R0+1,1),true).setAllowInvalid(false).setHelpText('Pilih dari sheet MATERIAL (tambahkan dulu di sana bila belum ada).').build());
  sh.getRange(R0,5,n,1).setDataValidation(SpreadsheetApp.newDataValidation().requireNumberGreaterThanOrEqualTo(0).setAllowInvalid(false).setHelpText('Isi angka >= 0.').build());
  sh.getRange(R0,7,n,1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['KANTOR','PELAKSANA'],true).setAllowInvalid(false).build());
  sh.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($K'+R0+'<>"",$K'+R0+'<>"OK")').setBackground('#F8D7DA').setFontColor('#9C0006').setRanges([sh.getRange(R0,11,n,1)]).build()]);
  sh.setFrozenRows(6);
  return sh;
}

/* ---------- bagian lama yang disamarkan setelah BOBOT PEK aktif ---------- */
function bpTabelLama_(rp){
  var B=rp.getRange(1,2,Math.max(rp.getLastRow(),1),1).getValues(),i;
  for(i=0;i<B.length;i++)if(String(B[i][0]).indexOf('TARIF UPAH PER PELAKSANA')===0)return {RTB:i+1,RTH:i+2,RT1:i+3};
  return null;
}
function bpCatatan_(on){
  var ss=SpreadsheetApp.getActive(),np=ss.getSheetByName('NILAI PROGRES'),rp=ss.getSheetByName('REKAP PELAKSANA (Rp)'),T=bpTabelLama_(rp);
  np.getRange(6,22).setNote(on?'Tidak dipakai lagi. Upah diisi di sheet BOBOT PEK.':'');
  np.getRange(6,23).setNote(on?'Tidak dipakai lagi. Upah diisi di sheet BOBOT PEK.':'');
  if(T){
    rp.getRange(T.RTH,2,1+CFG.NP,CFG.NSAT+bpNKS_()+1).setBackground(on?'#D9D9D9':'#FFFF00');
    rp.getRange(T.RTH,2).setNote(on?'ARSIP: tabel ini tidak dipakai lagi. Upah per pelaksana diisi di sheet BOBOT PEK.':'');
  }
  ['TARIF_PEKERJAAN','BACKUP_TARIF_ITEM','BACKUP_TARIF_GLOBAL'].forEach(function(s){
    var x=ss.getSheetByName(s);if(!x)return;
    try{if(on)x.hideSheet();else x.showSheet();}catch(e){}
  });
}
/* HAPUS PERMANEN sisa versi lama (setelah V3/V4 dipastikan benar). Rollback tidak bisa lagi sesudahnya. */
function bpBersih_(){
  var ss=SpreadsheetApp.getActive(),out=[],np=ss.getSheetByName('NILAI PROGRES'),ru=ss.getSheetByName('RAB UPDATE'),rp=ss.getSheetByName('REKAP PELAKSANA (Rp)');
  if(!bpAktif_())throw new Error('BOBOT PEK belum aktif. Jalankan "Perbarui BOBOT PEK + AHS + MATERIAL" dulu.');
  ['TARIF_PEKERJAAN','BACKUP_TARIF_ITEM','BACKUP_TARIF_GLOBAL',BP.AR].forEach(function(s){var x=ss.getSheetByName(s);if(x){ss.deleteSheet(x);out.push('sheet '+s);}});
  if(ru){
    var qv=ru.getRange(1,17,Math.max(ru.getLastRow(),1),1).getValues(),ch=0;
    qv.forEach(function(r){if(/^PK-[0-9A-F]{8}$/i.test(String(r[0]))||String(r[0]).indexOf('ID PEKERJAAN')===0){r[0]='';ch++;}});
    if(ch){ru.getRange(1,17,qv.length,1).setValues(qv);out.push('RAB UPDATE kolom Q ('+ch+' ID lama)');}
  }
  if(np&&String(np.getRange(6,49).getValue()).indexOf('ID PEKERJAAN')===0){np.getRange(6,49,1,2).clearContent();out.push('NILAI PROGRES AW:AX (judul lama)');}
  var T=rp?bpTabelLama_(rp):null;
  if(T){var nr=CFG.NP+2;rp.getRange(T.RTB,2,nr,CFG.NSAT+bpNKS_()+1).clear();rp.hideRows(T.RTB,nr);out.push('tabel TARIF lama di REKAP (dikosongkan & disembunyikan)');}
  return out;
}
/* sheet REKAP saat BOBOT PEK aktif: kolom Upah satuan (H) hanya tampilan; tabel lama = arsip */
function bpRekapEdit_(sh,r1,r2,c1,c2){
  var ss=SpreadsheetApp.getActive(),tst=function(m){ss.toast(m,'Upah',10);},last=sh.getLastRow(),i;
  if(c1<=8&&c2>=8){
    var Hh=sh.getRange(1,8,last,1).getValues(),d1=-1;
    for(i=0;i<last;i++)if(String(Hh[i][0]).indexOf('Upah satuan')===0){d1=i+2;break;}
    var a=Math.max(r1,d1),b=Math.min(r2,last);
    if(d1>0&&a<=b){
      var n=b-a+1,dF=sh.getRange(a,4,n,1).getFormulas(),cur=sh.getRange(a,8,n,1).getFormulas(),fix=0;
      for(i=0;i<n;i++){
        var mm=/NILAIPROGRES'!F(\d+)$/.exec(String(dF[i][0]).replace(/\s+/g,''));
        if(!mm)continue;
        var f="='NILAI PROGRES'!N"+mm[1];
        if(String(cur[i][0]).replace(/\s+/g,'')!==f){sh.getRange(a+i,8).setFormula(f);fix++;}
      }
      if(fix){tst('Kolom Upah satuan di tabel ini hanya tampilan. Isi upah di sheet BOBOT PEK (kolom kuning).');return;}
    }
  }
  var T=bpTabelLama_(sh);
  if(T&&r2>=T.RT1&&r1<=T.RT1+CFG.NP-1&&c2>=3&&c1<=2+CFG.NSAT+bpNKS_())tst('Tabel TARIF ini ARSIP dan tidak dipakai lagi. Isi upah di sheet BOBOT PEK.');
}
/* tanggal "Update harga" otomatis saat HARGA di sheet MATERIAL diubah */
function matStempel_(sh,r1,r2,c1,c2){
  r1=Math.max(r1,MT.R0);if(r2<r1||c1>3||c2<3)return;
  var n=r2-r1+1,v=sh.getRange(r1,3,n,1).getValues(),out=[],i,now=new Date(),d=sh.getRange(r1,4,n,1).getValues();
  for(i=0;i<n;i++)out.push([v[i][0]===''?'':now]);
  sh.getRange(r1,4,n,1).setValues(out);
}


/* ---------- sheet AHSP: katalog koefisien AHSP (referensi + sumber pengisian AHS) ---------- */
function ahspF_(r){return {J:'=IF($A'+r+'="","",N($H'+r+')*N($I'+r+'))'};}
function ahspBangun_(sh){
  var R0=AP.R0,RN=AP.RN,n=RN-R0+1,r,J=[];
  for(r=R0;r<=RN;r++)J.push([ahspF_(r).J]);
  sh.getRange(R0,10,n,1).setFormulas(J);
  sh.getRange(1,1).setValue('AHSP: KATALOG ANALISA HARGA SATUAN PEKERJAAN (koefisien per 1 satuan pekerjaan)').setFontWeight('bold').setFontSize(13);
  sh.getRange(2,1).setValue('Sumber koefisien. Isi kolom KODE AHSP di sheet BOBOT PEK, lalu menu Material > Isi AHS dari KODE AHSP: bahan & alat masuk ke sheet AHS. Tenaga kerja hanya pembanding upah (kolom UPAH AHSP di BOBOT PEK).');
  sh.getRange(3,1).setValue('HARGA dasar di sini adalah harga referensi AHSP, bukan harga lokal. Harga yang dipakai RAP ada di sheet MATERIAL. Baris bercatatan (satuan beda / harga dasar tidak ada) TIDAK dipakai otomatis dan membuat pembanding tampil "CEK AHSP".');
  sh.getRange(4,1).setValue('Isi katalog: menu Material > Muat katalog AHSP, atau tempel sendiri.');
  sh.getRange(6,1,1,11).setValues([['Kode AHSP','Uraian pekerjaan','Sat','Kategori','Kode HSD','Komponen','Sat komponen','Koefisien','Harga dasar (Rp/sat komponen)','Biaya per 1 sat pekerjaan (Rp)','Catatan']]).setFontWeight('bold').setBackground('#BDD7EE').setWrap(true).setHorizontalAlignment('center');
  var W=[90,320,60,110,70,260,80,90,120,130,330];for(var i=0;i<11;i++)sh.setColumnWidth(i+1,W[i]);
  sh.getRange(R0,1,n,1).setNumberFormat('@');
  sh.getRange(R0,8,n,1).setNumberFormat('#,##0.0000');
  sh.getRange(R0,9,n,2).setNumberFormat('#,##0');
  sh.setFrozenRows(6);
  return sh;
}
function ahspMuat_(){
  var sh=SpreadsheetApp.getActive().getSheetByName(AP.SH);
  if(!sh)throw new Error('Sheet AHSP belum ada. Jalankan menu Tarif > Upgrade / perbarui dulu.');
  var R0=AP.R0,n=AP.RN-AP.R0+1,d=AHSP_KATALOG,a=[],k=[],i,x,kode={},cat=0;
  if(d.length>n)throw new Error('Katalog ('+d.length+' baris) melebihi kapasitas sheet AHSP ('+n+' baris).');
  for(i=0;i<n;i++){
    x=d[i];
    if(x){a.push([x[0],x[1],x[2],x[3],x[4],x[5],x[6],x[7],x[8]===null?'':x[8]]);k.push([x[9]||'']);kode[x[0]]=1;if(x[9])cat++;}
    else{a.push(['','','','','','','','','']);k.push(['']);}
  }
  sh.getRange(R0,1,n,1).setNumberFormat('@');
  sh.getRange(R0,1,n,9).setValues(a);
  sh.getRange(R0,11,n,1).setValues(k);
  return {kode:Object.keys(kode).length,baris:d.length,catatan:cat};
}
function matMuatSemarang_(){
  var mt=SpreadsheetApp.getActive().getSheetByName(MT.SH);
  if(!mt)throw new Error('Sheet MATERIAL belum ada. Jalankan menu Tarif > Upgrade / perbarui dulu.');
  var R0=MT.R0,n=MT.RN-MT.R0+1,v=mt.getRange(R0,1,n,5).getValues(),have={},free=[],i,baru=0,ada=0,now=new Date();
  for(i=0;i<n;i++){var nm=String(v[i][0]).trim().toLowerCase();if(nm)have[nm]=1;else free.push(i);}
  AHSP_SEMARANG.forEach(function(x){
    var key=String(x[0]).toLowerCase();
    if(have[key]){ada++;return;}
    if(!free.length)return;
    v[free.shift()]=[x[0],x[1],x[2],now,'Harga Kota Semarang'];have[key]=1;baru++;
  });
  mt.getRange(R0,1,n,5).setValues(v);
  return {baru:baru,ada:ada,tidakMuat:AHSP_SEMARANG.length-baru-ada};
}
/* isi AHS dari KODE AHSP (kolom AH di BOBOT PEK): bahan & alat saja; baris bertanda 'AHSP ' dibuat ulang, baris manual tidak disentuh */
function ahspIsiAhs_(){
  var ss=SpreadsheetApp.getActive(),bp=ss.getSheetByName(BP.SH),ah=ss.getSheetByName(AH.SH),ap=ss.getSheetByName(AP.SH),mt=ss.getSheetByName(MT.SH);
  if(!bp||!ah||!ap||!mt)throw new Error('Sheet BOBOT PEK / AHS / AHSP / MATERIAL belum lengkap. Jalankan menu Tarif > Upgrade / perbarui dulu.');
  var L=CFG.LASTR,R0=BP.R0,n=L-R0+1,i;
  var codes=bp.getRange(R0,BP.AHSP[0],n,1).getValues(),isItem={};
  bpItems_().forEach(function(x){isItem[x.r]=1;});
  var cat=ap.getRange(AP.R0,1,AP.RN-AP.R0+1,11).getValues(),by={};
  cat.forEach(function(x){var c=String(x[0]).trim();if(c)(by[c]=by[c]||[]).push(x);});
  var AN=AH.RN-AH.R0+1,A=ah.getRange(AH.R0,1,AN,1).getValues(),C=ah.getRange(AH.R0,3,AN,1).getValues(),E=ah.getRange(AH.R0,5,AN,1).getValues(),G=ah.getRange(AH.R0,7,AN,1).getValues(),T=ah.getRange(AH.R0,12,AN,1).getValues();
  for(i=0;i<AN;i++)if(String(T[i][0]).indexOf('AHSP ')===0){A[i][0]='';C[i][0]='';E[i][0]='';G[i][0]='';T[i][0]='';}
  var MN=MT.RN-MT.R0+1,M=mt.getRange(MT.R0,1,MN,5).getValues(),map={},freeM=[],free=[],out={item:0,baris:0,baru:0,lewat:[]},now=new Date();
  for(i=0;i<MN;i++){var nm=String(M[i][0]).trim();if(nm)map[nm.toLowerCase()]=String(M[i][1]).trim().toLowerCase();else freeM.push(i);}
  for(i=0;i<AN;i++)if(String(A[i][0])===''&&String(C[i][0])==='')free.push(i);
  for(i=0;i<n;i++){
    var code=String(codes[i][0]).trim();
    if(!code||!isItem[R0+i])continue;
    var comp=by[code];
    if(!comp){out.lewat.push('baris '+(R0+i)+': kode '+code+' tidak ada di katalog');continue;}
    out.item++;
    for(var q=0;q<comp.length;q++){
      var x=comp[q];
      if(String(x[3]).indexOf('A.')===0)continue;
      var name=String(x[5]).trim(),sat=String(x[6]).trim(),pr=x[8],key=name.toLowerCase();
      if(x[10]||pr===''||pr===null){out.lewat.push(code+' '+name+': '+(x[10]||'harga dasar kosong'));continue;}   /* x[10] = kolom K (catatan); x[9] = biaya (rumus) */
      if(map[key]===undefined){
        if(!freeM.length){out.lewat.push(code+' '+name+': sheet MATERIAL penuh');continue;}
        M[freeM.shift()]=[name,sat,pr,now,'AHSP - harga referensi, ganti dengan harga lokal'];map[key]=sat.toLowerCase();out.baru++;
      }else if(map[key]!==sat.toLowerCase()){out.lewat.push(code+' '+name+': di MATERIAL satuannya '+map[key]+', katalog '+sat);continue;}
      if(!free.length){out.lewat.push(code+' '+name+': sheet AHS penuh');continue;}
      var ri=free.shift();A[ri][0]=R0+i;C[ri][0]=name;E[ri][0]=Number(x[7]);G[ri][0]='KANTOR';T[ri][0]='AHSP '+code;out.baris++;
    }
  }
  mt.getRange(MT.R0,1,MN,5).setValues(M);
  ah.getRange(AH.R0,1,AN,1).setValues(A);ah.getRange(AH.R0,3,AN,1).setValues(C);ah.getRange(AH.R0,5,AN,1).setValues(E);ah.getRange(AH.R0,7,AN,1).setValues(G);ah.getRange(AH.R0,12,AN,1).setValues(T);
  SpreadsheetApp.flush();
  return out;
}
function ahspMuat(){
  var ui=SpreadsheetApp.getUi();
  if(ui.alert('Muat katalog AHSP','Isi sheet AHSP diganti dengan katalog bawaan (harga dasar yang Anda ubah di sheet AHSP ikut tertimpa). Lanjut?',ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  var r=bpKunci_(ahspMuat_);
  ui.alert('Katalog dimuat: '+r.kode+' kode AHSP, '+r.baris+' baris komponen.\n'+r.catatan+' baris bercatatan (satuan beda / harga dasar tidak ada): tidak dipakai otomatis.');
}
function matSemarang(){
  var ui=SpreadsheetApp.getUi();
  if(ui.alert('Muat daftar harga Kota Semarang','Bahan bangunan dan sewa peralatan ditambahkan ke sheet MATERIAL (nama yang sudah ada dilewati; harga yang sudah ada tidak diubah). Lanjut?',ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  var r=bpKunci_(matMuatSemarang_);
  ui.alert(r.baru+' material ditambahkan, '+r.ada+' sudah ada'+(r.tidakMuat>0?', '+r.tidakMuat+' tidak muat (sheet MATERIAL penuh).':'.'));
}
function ahspIsi(){
  var ui=SpreadsheetApp.getUi();
  if(ui.alert('Isi AHS dari KODE AHSP','Baris AHS bertanda "AHSP ..." dihapus dan dibuat ulang dari KODE AHSP di BOBOT PEK. Baris manual tidak disentuh (hapus tulisan "AHSP ..." di kolom L agar sebuah baris dijaga). Material baru masuk ke MATERIAL dengan harga REFERENSI AHSP: ganti dengan harga lokal. Lanjut?',ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  var r=bpKunci_(ahspIsiAhs_);
  ui.alert(r.item+' pekerjaan diproses: '+r.baris+' baris AHS dibuat, '+r.baru+' material baru.'+(r.lewat.length?'\n\nDilewati ('+r.lewat.length+'):\n- '+r.lewat.slice(0,8).join('\n- ')+(r.lewat.length>8?'\n...':''):''));
}

/* ====================== MENU (dipanggil pengguna) ====================== */
function tarifUpgrade(){
  var ui=SpreadsheetApp.getUi();
  if(bpAktif_()){ui.alert('Sudah memakai sheet BOBOT PEK. BOBOT PEK, AHS dan MATERIAL diperiksa/dilengkapi ulang (upah, baris AHS dan harga material yang sudah diisi tidak diubah).');}
  else if(ui.alert('Upgrade ke BOBOT PEK','Upah pelaksana yang tampil sekarang disalin ke sheet BOBOT PEK, lalu NILAI PROGRES membaca dari sana. Sheet AHS dan MATERIAL ikut dibuat. Kondisi lama diarsipkan (bisa ROLLBACK). Total upah dicek sebelum dan sesudah; bila beda otomatis dibatalkan. Lanjut?',ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  var r=bpKunci_(bpUpgrade_);
  ui.alert(r.sudah?'Selesai (sheet diperiksa ulang).':'Upgrade berhasil: '+r.impor+' upah disalin. Total upah individual sama persis ('+r.total+'). Isi/ubah upah di sheet BOBOT PEK; material di sheet MATERIAL dan AHS.');
}
function tarifKonfirmasi(){
  var ui=SpreadsheetApp.getUi(),L=bpDaftarBeda_();
  if(!L.length){ui.alert('Semua upah sudah sesuai nama pelaksana sekarang.');return;}
  var t=L.slice(0,10).map(function(x){return 'baris '+x.r+' ('+x.uraian+'): upah dibuat untuk "'+x.lama+'", sekarang "'+x.nama+'"';}).join('\n');
  if(ui.alert('Konfirmasi upah sesuai nama sekarang',L.length+' upah akan dianggap milik nama sekarang:\n'+t+(L.length>10?'\n...':'')+'\n\nPastikan itu memang orang yang sama (bukan tertukar urutan). Lanjut?',ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  var n=bpKunci_(bpKonfirmasi_);ui.alert(n+' upah dikonfirmasi.');
}
function tarifRollback(){
  var ui=SpreadsheetApp.getUi();
  if(ui.alert('ROLLBACK','Kembalikan rumus upah NILAI PROGRES ke kondisi sebelum upgrade (dari sheet '+BP.AR+'). Sheet BOBOT PEK, AHS dan MATERIAL tidak dihapus. Lanjut?',ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  bpKunci_(bpRollback_);
  ui.alert('Rollback selesai.');
}
function tarifBersih(){
  var ui=SpreadsheetApp.getUi();
  if(ui.alert('Bersihkan sisa versi lama','HAPUS PERMANEN: sheet TARIF_PEKERJAAN, BACKUP_TARIF_*, ARSIP_UPGRADE_V3, kolom ID di RAB UPDATE (Q), judul lama di NILAI PROGRES (AW:AX), dan isi tabel TARIF lama di REKAP. Setelah ini ROLLBACK tidak bisa lagi. Lakukan hanya bila BOBOT PEK sudah dipakai dan hasilnya benar. Lanjut?',ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  var o=bpKunci_(bpBersih_);
  ui.alert(o.length?'Dibersihkan:\n- '+o.join('\n- '):'Tidak ada sisa lama yang perlu dibersihkan.');
}

/* ====================== FUNGSI LAMA YANG DIGANTI ====================== */
/* GANTI onEdit lama dengan ini. */
function onEdit(e){
  try{
    if(!e||!e.range)return;
    var sh=e.range.getSheet(),nm=sh.getName(),r1=e.range.getRow(),r2=e.range.getLastRow(),c1=e.range.getColumn(),c2=e.range.getLastColumn();
    if(nm===BP.SH){bpStempel_(sh,r1,r2,c1,c2);return;}
    if(nm===MT.SH){matStempel_(sh,r1,r2,c1,c2);return;}
    if(nm!=='REKAP PELAKSANA (Rp)'||c1>8||c2<8)return;
    if(bpAktif_())bpRekapEdit_(sh,r1,r2,c1,c2);
    else SpreadsheetApp.getActive().toast('Upah satuan kini diisi di sheet BOBOT PEK. Jalankan menu Tarif > Upgrade / perbarui dulu.','Upah',10);
  }catch(x){SpreadsheetApp.getActive().toast('Gagal: '+x.message,'Upah',10);}
}
/* GANTI onOpen lama dengan ini (menu Sinkron tetap; ditambah menu Tarif dan Material). */
function onOpen(){
  var ui=SpreadsheetApp.getUi();
  ui.createMenu('Sinkron')
    .addItem('Sinkron sekarang','sinkron')
    .addItem('Pasang sinkron manual (2 arah)','pasangManual')
    .addItem('Manual: tarik dari STAFF','manKeAdmin')
    .addItem('Manual: kirim ke STAFF','manKeStaff')
    .addItem('Aktifkan otomatis tiap 15 menit','pasangOtomatis')
    .addItem('Matikan otomatis','matikanOtomatis')
    .addToUi();
  ui.createMenu('Tarif')
    .addItem('Konfirmasi upah sesuai nama sekarang','tarifKonfirmasi')
    .addItem('Upgrade / perbarui BOBOT PEK + AHS + MATERIAL (aman diulang)','tarifUpgrade')
    .addSeparator()
    .addItem('Bersihkan sisa versi lama (hapus permanen)','tarifBersih')
    .addItem('ROLLBACK upgrade','tarifRollback')
    .addToUi();
  ui.createMenu('Material')
    .addItem('Isi AHS dari KODE AHSP (kolom AH di BOBOT PEK)','ahspIsi')
    .addSeparator()
    .addItem('Muat katalog AHSP','ahspMuat')
    .addItem('Muat daftar harga Kota Semarang','matSemarang')
    .addToUi();
}

/* ===== DATA bawaan: katalog AHSP Cipta Karya 2026 (master v3) + harga bahan & sewa alat Kota Semarang ===== */
var AHSP_KATALOG=[["1.1.4.2","Pasangan 1 m' Bouwplank","m'","A. Tenaga Kerja","L.01","Pekerja","OH",0.012,115000,""],["1.1.4.2","Pasangan 1 m' Bouwplank","m'","A. Tenaga Kerja","L.02","Tukang Kayu","OH",0.006,145000,""],["1.1.4.2","Pasangan 1 m' Bouwplank","m'","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.0006,165000,""],["1.1.4.2","Pasangan 1 m' Bouwplank","m'","A. Tenaga Kerja","L.04","Mandor","OH",0.0012,185000,""],["1.1.4.2","Pasangan 1 m' Bouwplank","m'","B. Bahan","M.001","Kayu Kaso 5/7 cm Kelas II","m3",0.013,3800000,""],["1.1.4.2","Pasangan 1 m' Bouwplank","m'","B. Bahan","M.002","Papan Kayu 3/20 cm Kelas II","m3",0.007,4200000,""],["1.1.4.2","Pasangan 1 m' Bouwplank","m'","B. Bahan","M.003","Paku Biasa 2\" - 5\"","kg",0.02,22000,""],["1.1.4.2","Pasangan 1 m' Bouwplank","m'","C. Peralatan","E.003","Waterpass / Theodolite","hari",0.006,150000,""],["1.1.3.1","1 m2 Pembersihan & Pengupasan (Stripping) s.d. Tanaman dia 2 cm","m2","A. Tenaga Kerja","L.01","Pekerja","OH",0.1,115000,""],["1.1.3.1","1 m2 Pembersihan & Pengupasan (Stripping) s.d. Tanaman dia 2 cm","m2","A. Tenaga Kerja","L.04","Mandor","OH",0.005,185000,""],["1.1.3.6","Tebas Tebang 1 Batang Pohon dia >50 s.d 75 cm","batang","A. Tenaga Kerja","L.01","Pekerja","OH",0.17,115000,""],["1.1.3.6","Tebas Tebang 1 Batang Pohon dia >50 s.d 75 cm","batang","A. Tenaga Kerja","L.04","Mandor","OH",0.017,185000,""],["1.1.3.6","Tebas Tebang 1 Batang Pohon dia >50 s.d 75 cm","batang","C. Peralatan","E.002","Chainsaw 30\" 7.5HP","hari",0.08,180000,""],["1.1.3.10","Gali & Cabut 1 Tunggul Pohon Tanaman Keras dia >30 s.d 50 cm","tunggul","A. Tenaga Kerja","L.01","Pekerja","OH",0.2613,115000,""],["1.1.3.10","Gali & Cabut 1 Tunggul Pohon Tanaman Keras dia >30 s.d 50 cm","tunggul","A. Tenaga Kerja","L.04","Mandor","OH",0.0261,185000,""],["1.1.3.10","Gali & Cabut 1 Tunggul Pohon Tanaman Keras dia >30 s.d 50 cm","tunggul","C. Peralatan","E.002","Chainsaw 20\" 5.5HP","hari",0.35,180000,""],["1.2.1.1.3","Penggalian 1 m3 Tanah Biasa Sedalam s.d. 1 m Manual","m3","A. Tenaga Kerja","L.01","Pekerja","OH",0.4,115000,""],["1.2.1.1.3","Penggalian 1 m3 Tanah Biasa Sedalam s.d. 1 m Manual","m3","A. Tenaga Kerja","L.04","Mandor","OH",0.04,185000,""],["1.2.1.2.1","Penggalian 1 m3 Tanah Biasa Sedalam >0 s.d 1 m Semi Mekanis","m3","A. Tenaga Kerja","L.01","Pekerja","OH",0.135,115000,""],["1.2.1.2.1","Penggalian 1 m3 Tanah Biasa Sedalam >0 s.d 1 m Semi Mekanis","m3","A. Tenaga Kerja","L.04","Mandor","OH",0.0135,185000,""],["1.2.1.2.1","Penggalian 1 m3 Tanah Biasa Sedalam >0 s.d 1 m Semi Mekanis","m3","C. Peralatan","E.004","Jack Hammer Drill 1.5KW + Genset","hari",0.045,350000,""],["1.2.2.2.1","Penggalian 1 m3 Pasir Sedalam >0 s.d 1 m Semi Mekanis","m3","A. Tenaga Kerja","L.01","Pekerja","OH",0.25,115000,""],["1.2.2.2.1","Penggalian 1 m3 Pasir Sedalam >0 s.d 1 m Semi Mekanis","m3","A. Tenaga Kerja","L.04","Mandor","OH",0.025,185000,""],["1.2.2.2.1","Penggalian 1 m3 Pasir Sedalam >0 s.d 1 m Semi Mekanis","m3","C. Peralatan","E.005","Pompa Sedot Pasir Diesel 7.5KW 5\"","hari",0.04,400000,""],["1.2.3.2.1","Penggalian 1 m3 Tanah Berbatu Sedalam >0 s.d 1 m Semi Mekanis","m3","A. Tenaga Kerja","L.01","Pekerja","OH",0.3024,115000,""],["1.2.3.2.1","Penggalian 1 m3 Tanah Berbatu Sedalam >0 s.d 1 m Semi Mekanis","m3","A. Tenaga Kerja","L.04","Mandor","OH",0.0302,185000,""],["1.2.3.2.1","Penggalian 1 m3 Tanah Berbatu Sedalam >0 s.d 1 m Semi Mekanis","m3","C. Peralatan","E.004","Jack Hammer Drill 2.5KW + Genset","hari",0.0756,350000,""],["1.2.4.2.1","Penggalian 1 m3 Cadas/Tanah Keras Sedalam >0 s.d 1 m Semi Mekanis","m3","A. Tenaga Kerja","L.01","Pekerja","OH",0.2268,115000,""],["1.2.4.2.1","Penggalian 1 m3 Cadas/Tanah Keras Sedalam >0 s.d 1 m Semi Mekanis","m3","A. Tenaga Kerja","L.04","Mandor","OH",0.0227,185000,""],["1.2.4.2.1","Penggalian 1 m3 Cadas/Tanah Keras Sedalam >0 s.d 1 m Semi Mekanis","m3","C. Peralatan","E.004","Jack Hammer Drill 2.5KW + Genset","hari",0.063,350000,""],["1.2.5.2.2","Penggalian 1 m3 Lumpur Sedalam >1 s.d 2 m Semi Mekanis","m3","A. Tenaga Kerja","L.01","Pekerja","OH",0.295,115000,""],["1.2.5.2.2","Penggalian 1 m3 Lumpur Sedalam >1 s.d 2 m Semi Mekanis","m3","A. Tenaga Kerja","L.04","Mandor","OH",0.0295,185000,""],["1.2.5.2.2","Penggalian 1 m3 Lumpur Sedalam >1 s.d 2 m Semi Mekanis","m3","C. Peralatan","E.006","Pompa Lumpur Diesel 10KW 5\"","hari",0.045,450000,""],["1.3.1.2","1 m3 Urukan Pasir Uruk Manual","m3","A. Tenaga Kerja","L.01","Pekerja","OH",0.3,115000,""],["1.3.1.2","1 m3 Urukan Pasir Uruk Manual","m3","A. Tenaga Kerja","L.04","Mandor","OH",0.015,185000,""],["1.3.1.2","1 m3 Urukan Pasir Uruk Manual","m3","B. Bahan","M.006","Pasir Uruk","m3",1.2,190000,""],["1.3.3.1","1 m3 Pemadatan Tanah t=10cm Mesin Stamper Kuda","m3","C. Peralatan","E.008","Stamper Kuda 70 kg","hari",0.077,220000,""],["1.3.3.6","1 m3 Timbunan & Pemadatan Makadam Semi Mekanis","m3","A. Tenaga Kerja","L.01","Pekerja","OH",0.4,115000,""],["1.3.3.6","1 m3 Timbunan & Pemadatan Makadam Semi Mekanis","m3","A. Tenaga Kerja","L.04","Mandor","OH",0.02,185000,""],["1.3.3.6","1 m3 Timbunan & Pemadatan Makadam Semi Mekanis","m3","B. Bahan","M.015","Makadam (Batu Pecah 5/7)","m3",1.13,295000,""],["1.3.3.6","1 m3 Timbunan & Pemadatan Makadam Semi Mekanis","m3","C. Peralatan","E.009","Stamper Kodok 150 kg","hari",0.0574,250000,""],["2.2.1.11.2","1 kg Pekerjaan Grouting Injeksi Epoxy Resin","kg","B. Bahan","M.018","Epoxy Resin Grout","kg",1.1,185000,""],["2.2.1.11.2","1 kg Pekerjaan Grouting Injeksi Epoxy Resin","kg","C. Peralatan","E.013","Pressure Grout Machine 30KW","jam",0.1667,185000,""],["2.2.1.11.2","1 kg Pekerjaan Grouting Injeksi Epoxy Resin","kg","C. Peralatan","E.011","Mesin Bor Cordless","jam",0.1667,null,"SATUAN BEDA: koefisien dalam jam, harga dasar per hari"],["2.2.2.2.1","1 m3 Pondasi Beton Siklop 60% Beton fc' 15 MPa : 40% Batu Belah","m3","A. Tenaga Kerja","L.01","Pekerja","OH",1.3901,115000,""],["2.2.2.2.1","1 m3 Pondasi Beton Siklop 60% Beton fc' 15 MPa : 40% Batu Belah","m3","A. Tenaga Kerja","L.02","Tukang Batu/Tembok","OH",0.2896,145000,""],["2.2.2.2.1","1 m3 Pondasi Beton Siklop 60% Beton fc' 15 MPa : 40% Batu Belah","m3","A. Tenaga Kerja","L.04","Mandor","OH",0.0695,185000,""],["2.2.2.2.1","1 m3 Pondasi Beton Siklop 60% Beton fc' 15 MPa : 40% Batu Belah","m3","B. Bahan","M.014","Batu Belah 15-20 cm","m3",0.528,290000,""],["2.2.2.2.1","1 m3 Pondasi Beton Siklop 60% Beton fc' 15 MPa : 40% Batu Belah","m3","B. Bahan","M.004","Semen Portland (PC)","kg",190.0,1550,""],["2.2.2.2.1","1 m3 Pondasi Beton Siklop 60% Beton fc' 15 MPa : 40% Batu Belah","m3","B. Bahan","M.005","Pasir Beton","kg",494.0,null,"SATUAN BEDA: koefisien dalam kg, harga dasar per m3"],["2.2.2.2.1","1 m3 Pondasi Beton Siklop 60% Beton fc' 15 MPa : 40% Batu Belah","m3","B. Bahan","M.007","Batu Kerikil / Split 2-3 cm","kg",606.0,null,"SATUAN BEDA: koefisien dalam kg, harga dasar per m3"],["2.2.2.2.1","1 m3 Pondasi Beton Siklop 60% Beton fc' 15 MPa : 40% Batu Belah","m3","B. Bahan","M.008","Air Bersih","liter",121.0,120,""],["2.2.2.3.1","Pengeboran 1 m' Lubang Bored Pile dia 20 cm pada Tanah Lunak","m'","A. Tenaga Kerja","L.01","Pekerja","OH",0.0667,115000,""],["2.2.2.3.1","Pengeboran 1 m' Lubang Bored Pile dia 20 cm pada Tanah Lunak","m'","A. Tenaga Kerja","L.04","Mandor","OH",0.0067,185000,""],["2.2.2.3.1","Pengeboran 1 m' Lubang Bored Pile dia 20 cm pada Tanah Lunak","m'","B. Bahan","M.016","Bentonite","m3",0.0314,450000,""],["2.2.2.3.1","Pengeboran 1 m' Lubang Bored Pile dia 20 cm pada Tanah Lunak","m'","C. Peralatan","E.014","Stang Bor + Auger Bor dia 20cm","hari",0.0167,550000,""],["2.2.2.3.1","Pengeboran 1 m' Lubang Bored Pile dia 20 cm pada Tanah Lunak","m'","C. Peralatan","E.015","Sewa Casing PVC dia 20cm","m'",0.2,null,"SATUAN BEDA: koefisien dalam m', harga dasar per jam"],["2.2.2.3.17","Pengeboran 1 m' Lubang Bored Pile dia 60 cm (Mekanis)","m'","A. Tenaga Kerja","L.01","Pekerja","OJ",0.2494,null,"SATUAN BEDA: koefisien dalam OJ, harga dasar per OH"],["2.2.2.3.17","Pengeboran 1 m' Lubang Bored Pile dia 60 cm (Mekanis)","m'","A. Tenaga Kerja","L.02","Tukang Batu/Tembok","OJ",0.2494,null,"SATUAN BEDA: koefisien dalam OJ, harga dasar per OH"],["2.2.2.3.17","Pengeboran 1 m' Lubang Bored Pile dia 60 cm (Mekanis)","m'","A. Tenaga Kerja","L.04","Mandor","OJ",0.0249,null,"SATUAN BEDA: koefisien dalam OJ, harga dasar per OH"],["2.2.2.3.17","Pengeboran 1 m' Lubang Bored Pile dia 60 cm (Mekanis)","m'","C. Peralatan","E.016","Bored Pile Machine Hidraulik Auger dia 60cm","jam",0.2494,45000,""],["2.2.2.5.1","1 m' Penetrasi Turap Beton Pre-cast 12x30cm; pjg 4m","m'","A. Tenaga Kerja","L.01","Pekerja","OJ",0.0837,null,"SATUAN BEDA: koefisien dalam OJ, harga dasar per OH"],["2.2.2.5.1","1 m' Penetrasi Turap Beton Pre-cast 12x30cm; pjg 4m","m'","A. Tenaga Kerja","L.02","Tukang Batu/Tembok","OJ",0.0418,null,"SATUAN BEDA: koefisien dalam OJ, harga dasar per OH"],["2.2.2.5.1","1 m' Penetrasi Turap Beton Pre-cast 12x30cm; pjg 4m","m'","A. Tenaga Kerja","L.04","Mandor","OJ",0.0084,null,"SATUAN BEDA: koefisien dalam OJ, harga dasar per OH"],["2.2.2.5.1","1 m' Penetrasi Turap Beton Pre-cast 12x30cm; pjg 4m","m'","C. Peralatan","E.017","Crawler Crane 10 Ton + Leader","jam",0.0418,750000,""],["2.2.2.5.1","1 m' Penetrasi Turap Beton Pre-cast 12x30cm; pjg 4m","m'","C. Peralatan","E.018","Hydraulic Pile Driver 2 Ton","jam",0.0418,650000,""],["2.3.1.1","1 kg Pekerjaan Pembakalan/Fabrikasi Baja Profil IWF/H-Beam","kg","A. Tenaga Kerja","L.01","Pekerja","OH",0.0375,115000,""],["2.3.1.1","1 kg Pekerjaan Pembakalan/Fabrikasi Baja Profil IWF/H-Beam","kg","A. Tenaga Kerja","L.02","Tukang Besi/Besi Beton","OH",0.0125,145000,""],["2.3.1.1","1 kg Pekerjaan Pembakalan/Fabrikasi Baja Profil IWF/H-Beam","kg","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.0025,165000,""],["2.3.1.1","1 kg Pekerjaan Pembakalan/Fabrikasi Baja Profil IWF/H-Beam","kg","A. Tenaga Kerja","L.04","Mandor","OH",0.0008,185000,""],["2.3.1.1","1 kg Pekerjaan Pembakalan/Fabrikasi Baja Profil IWF/H-Beam","kg","B. Bahan","M.019","Baja Profil IWF / H-Beam","kg",1.15,21500,""],["2.3.1.1","1 kg Pekerjaan Pembakalan/Fabrikasi Baja Profil IWF/H-Beam","kg","B. Bahan","M.024","Kawat Las Listrik E6013/E7018","kg",0.053,42000,""],["2.3.1.1","1 kg Pekerjaan Pembakalan/Fabrikasi Baja Profil IWF/H-Beam","kg","C. Peralatan","E.016","Mesin Las Listrik 350A","jam",0.033,45000,""],["2.3.1.1","1 kg Pekerjaan Pembakalan/Fabrikasi Baja Profil IWF/H-Beam","kg","C. Peralatan","E.019","Mobile Crane 7 Ton","jam",0.0013,600000,""],["2.3.1.2","1 kg Pemasangan Angkur Steel","kg","A. Tenaga Kerja","L.01","Pekerja","OH",0.0406,115000,""],["2.3.1.2","1 kg Pemasangan Angkur Steel","kg","A. Tenaga Kerja","L.02","Tukang Besi/Besi Beton","OH",0.0406,145000,""],["2.3.1.2","1 kg Pemasangan Angkur Steel","kg","A. Tenaga Kerja","L.04","Mandor","OH",0.0041,185000,""],["2.3.1.2","1 kg Pemasangan Angkur Steel","kg","B. Bahan","M.020","Angkur Steel M16/M20","kg",1.0,28000,""],["2.3.1.2","1 kg Pemasangan Angkur Steel","kg","B. Bahan","M.024","Kawat Las Listrik E6013/E7018","kg",0.0075,42000,""],["2.3.1.2","1 kg Pemasangan Angkur Steel","kg","C. Peralatan","E.016","Mesin Las Listrik 350A","hari",0.0406,null,"SATUAN BEDA: koefisien dalam hari, harga dasar per jam"],["2.3.1.3","1 kg Pemasangan Mur dan Baut High Strength","kg","A. Tenaga Kerja","L.01","Pekerja","OH",0.0357,115000,""],["2.3.1.3","1 kg Pemasangan Mur dan Baut High Strength","kg","A. Tenaga Kerja","L.02","Tukang Besi/Besi Beton","OH",0.0357,145000,""],["2.3.1.3","1 kg Pemasangan Mur dan Baut High Strength","kg","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.0036,165000,""],["2.3.1.3","1 kg Pemasangan Mur dan Baut High Strength","kg","A. Tenaga Kerja","L.04","Mandor","OH",0.0012,185000,""],["2.3.1.3","1 kg Pemasangan Mur dan Baut High Strength","kg","B. Bahan","M.021","Mur dan Baut High Strength","kg",1.0,32000,""],["2.3.1.5","1 kg Pekerjaan Baja Profil Siku dengan Pengelasan","kg","A. Tenaga Kerja","L.01","Pekerja","OH",0.0345,115000,""],["2.3.1.5","1 kg Pekerjaan Baja Profil Siku dengan Pengelasan","kg","A. Tenaga Kerja","L.02","Tukang Besi/Besi Beton","OH",0.0345,145000,""],["2.3.1.5","1 kg Pekerjaan Baja Profil Siku dengan Pengelasan","kg","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.0034,165000,""],["2.3.1.5","1 kg Pekerjaan Baja Profil Siku dengan Pengelasan","kg","A. Tenaga Kerja","L.04","Mandor","OH",0.0011,185000,""],["2.3.1.5","1 kg Pekerjaan Baja Profil Siku dengan Pengelasan","kg","B. Bahan","M.023","Baja Profil Siku L 50.50.5","kg",1.15,20000,""],["2.3.1.5","1 kg Pekerjaan Baja Profil Siku dengan Pengelasan","kg","B. Bahan","M.024","Kawat Las Listrik E6013/E7018","kg",0.053,42000,""],["2.3.1.5","1 kg Pekerjaan Baja Profil Siku dengan Pengelasan","kg","C. Peralatan","E.016","Mesin Las Listrik 350A","jam",0.033,45000,""],["2.4.5.4","Ereksi 1 Buah Komponen Balok Beton Pracetak","buah","A. Tenaga Kerja","L.01","Pekerja","OH",0.061,115000,""],["2.4.5.4","Ereksi 1 Buah Komponen Balok Beton Pracetak","buah","A. Tenaga Kerja","L.02","Tukang Batu/Tembok","OH",0.183,145000,""],["2.4.5.4","Ereksi 1 Buah Komponen Balok Beton Pracetak","buah","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.061,165000,""],["2.4.5.4","Ereksi 1 Buah Komponen Balok Beton Pracetak","buah","A. Tenaga Kerja","L.04","Mandor","OH",0.02,185000,""],["2.4.5.4","Ereksi 1 Buah Komponen Balok Beton Pracetak","buah","C. Peralatan","E.019","Mobile Crane 7 Ton","unit hari",0.061,null,"SATUAN BEDA: koefisien dalam unit hari, harga dasar per jam"],["2.7.5","1 m3 Pasangan Bronjong Kawat Galvanis Lubang 80x100mm","m3","A. Tenaga Kerja","L.01","Pekerja","OH",0.6157,115000,""],["2.7.5","1 m3 Pasangan Bronjong Kawat Galvanis Lubang 80x100mm","m3","A. Tenaga Kerja","L.02","Tukang Batu/Tembok","OH",0.3957,145000,""],["2.7.5","1 m3 Pasangan Bronjong Kawat Galvanis Lubang 80x100mm","m3","A. Tenaga Kerja","L.04","Mandor","OH",0.0616,185000,""],["2.7.5","1 m3 Pasangan Bronjong Kawat Galvanis Lubang 80x100mm","m3","B. Bahan","M.014","Batu Belah 15-20 cm","m3",1.3,290000,""],["2.7.5","1 m3 Pasangan Bronjong Kawat Galvanis Lubang 80x100mm","m3","B. Bahan","M.027","Kawat Bendrat / Bronjong 2-4mm","kg",13.85,24000,""],["3.1.2.1","Pemasangan 1 m2 Atap Serat Semen Gelombang 92x250x5mm","m2","A. Tenaga Kerja","L.01","Pekerja","OH",0.14,115000,""],["3.1.2.1","Pemasangan 1 m2 Atap Serat Semen Gelombang 92x250x5mm","m2","A. Tenaga Kerja","L.02","Tukang Kayu","OH",0.075,145000,""],["3.1.2.1","Pemasangan 1 m2 Atap Serat Semen Gelombang 92x250x5mm","m2","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.0075,165000,""],["3.1.2.1","Pemasangan 1 m2 Atap Serat Semen Gelombang 92x250x5mm","m2","A. Tenaga Kerja","L.04","Mandor","OH",0.0025,185000,""],["3.1.2.1","Pemasangan 1 m2 Atap Serat Semen Gelombang 92x250x5mm","m2","B. Bahan","M.028","Atap Serat Semen Gelombang 92x250x5mm","lembar",0.5,115000,""],["3.1.2.1","Pemasangan 1 m2 Atap Serat Semen Gelombang 92x250x5mm","m2","B. Bahan","M.003","Paku Biasa 2\" - 5\"","kg",0.12,22000,""],["3.1.2.19","Pemasangan 1 m' Nok/Bubung Paten (Permanen) 105 cm","m'","A. Tenaga Kerja","L.01","Pekerja","OH",0.084,115000,""],["3.1.2.19","Pemasangan 1 m' Nok/Bubung Paten (Permanen) 105 cm","m'","A. Tenaga Kerja","L.02","Tukang Kayu","OH",0.125,145000,""],["3.1.2.19","Pemasangan 1 m' Nok/Bubung Paten (Permanen) 105 cm","m'","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.0125,165000,""],["3.1.2.19","Pemasangan 1 m' Nok/Bubung Paten (Permanen) 105 cm","m'","A. Tenaga Kerja","L.04","Mandor","OH",0.0042,185000,""],["3.1.2.19","Pemasangan 1 m' Nok/Bubung Paten (Permanen) 105 cm","m'","B. Bahan","M.029","Nok Paten 105 cm / 108 cm","lembar",1.2,68000,""],["3.6.2.2","Pemasangan 1 m2 Dinding Conblock HB20 Campuran 1SP:4PP","m2","A. Tenaga Kerja","L.01","Pekerja","OH",0.1667,115000,""],["3.6.2.2","Pemasangan 1 m2 Dinding Conblock HB20 Campuran 1SP:4PP","m2","A. Tenaga Kerja","L.02","Tukang (Kayu/Batu/Besi/Las/Listrik)","OH",0.0833,145000,""],["3.6.2.2","Pemasangan 1 m2 Dinding Conblock HB20 Campuran 1SP:4PP","m2","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.0083,165000,""],["3.6.2.2","Pemasangan 1 m2 Dinding Conblock HB20 Campuran 1SP:4PP","m2","A. Tenaga Kerja","L.04","Mandor","OH",0.0028,185000,""],["3.6.2.2","Pemasangan 1 m2 Dinding Conblock HB20 Campuran 1SP:4PP","m2","B. Bahan","M.030","Conblock / Batako HB-20","buah",14.0,9500,""],["3.6.2.2","Pemasangan 1 m2 Dinding Conblock HB20 Campuran 1SP:4PP","m2","B. Bahan","M.004","Semen Portland (PC)","kg",30.32,1550,""],["3.6.2.2","Pemasangan 1 m2 Dinding Conblock HB20 Campuran 1SP:4PP","m2","B. Bahan","M.005","Pasir Beton / Pasir Pasang","m3",0.728,280000,""],["3.6.2.2","Pemasangan 1 m2 Dinding Conblock HB20 Campuran 1SP:4PP","m2","B. Bahan","M.020","Angkur Steel M16/M20","kg",0.28,28000,""],["3.6.3.5","Pemasangan 1 m2 Dinding Kerawang (Rooster) 20x20 cm","m2","A. Tenaga Kerja","L.01","Pekerja","OH",0.2,115000,""],["3.6.3.5","Pemasangan 1 m2 Dinding Kerawang (Rooster) 20x20 cm","m2","A. Tenaga Kerja","L.02","Tukang (Kayu/Batu/Besi/Las/Listrik)","OH",0.1,145000,""],["3.6.3.5","Pemasangan 1 m2 Dinding Kerawang (Rooster) 20x20 cm","m2","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.01,165000,""],["3.6.3.5","Pemasangan 1 m2 Dinding Kerawang (Rooster) 20x20 cm","m2","A. Tenaga Kerja","L.04","Mandor","OH",0.0033,185000,""],["3.6.3.5","Pemasangan 1 m2 Dinding Kerawang (Rooster) 20x20 cm","m2","B. Bahan","M.033","Bata Rooster 12x11x24 cm / 20x20","buah",26.25,14000,""],["3.6.3.5","Pemasangan 1 m2 Dinding Kerawang (Rooster) 20x20 cm","m2","B. Bahan","M.004","Semen Portland (PC)","kg",14.0,1550,""],["3.6.3.5","Pemasangan 1 m2 Dinding Kerawang (Rooster) 20x20 cm","m2","B. Bahan","M.005","Pasir Beton / Pasir Pasang","m3",0.032,280000,""],["3.7.8","Pemasangan 1 m2 Acian Semen","m2","A. Tenaga Kerja","L.01","Pekerja","OH",0.25,115000,""],["3.7.8","Pemasangan 1 m2 Acian Semen","m2","A. Tenaga Kerja","L.02","Tukang (Kayu/Batu/Besi/Las/Listrik)","OH",0.125,145000,""],["3.7.8","Pemasangan 1 m2 Acian Semen","m2","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.0125,165000,""],["3.7.8","Pemasangan 1 m2 Acian Semen","m2","A. Tenaga Kerja","L.04","Mandor","OH",0.0042,185000,""],["3.7.8","Pemasangan 1 m2 Acian Semen","m2","B. Bahan","M.004","Semen Portland (PC)","kg",6.24,1550,""],["3.7.13","Pemasangan 1 m2 Kamprotan Finishing 1SP:2PP","m2","A. Tenaga Kerja","L.01","Pekerja","OH",0.133,115000,""],["3.7.13","Pemasangan 1 m2 Kamprotan Finishing 1SP:2PP","m2","A. Tenaga Kerja","L.02","Tukang (Kayu/Batu/Besi/Las/Listrik)","OH",0.067,145000,""],["3.7.13","Pemasangan 1 m2 Kamprotan Finishing 1SP:2PP","m2","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.007,165000,""],["3.7.13","Pemasangan 1 m2 Kamprotan Finishing 1SP:2PP","m2","A. Tenaga Kerja","L.04","Mandor","OH",0.002,185000,""],["3.7.13","Pemasangan 1 m2 Kamprotan Finishing 1SP:2PP","m2","B. Bahan","M.004","Semen Portland (PC)","kg",4.32,1550,""],["3.7.13","Pemasangan 1 m2 Kamprotan Finishing 1SP:2PP","m2","B. Bahan","M.005","Pasir Beton / Pasir Pasang","m3",0.006,280000,""],["3.8.1","Pengikisan/Pengerokan 1 m2 Permukaan Cat Lama","m2","A. Tenaga Kerja","L.01","Pekerja","OH",0.15,115000,""],["3.8.1","Pengikisan/Pengerokan 1 m2 Permukaan Cat Lama","m2","A. Tenaga Kerja","L.04","Mandor","OH",0.0075,185000,""],["3.8.1","Pengikisan/Pengerokan 1 m2 Permukaan Cat Lama","m2","B. Bahan","M.035","Soda Api (Caustic Soda)","kg",0.05,35000,""],["3.8.8","Pelaburan 1 m2 Bidang Kayu dengan Vernis/Pelitur","m2","A. Tenaga Kerja","L.01","Pekerja","OH",0.16,115000,""],["3.8.8","Pelaburan 1 m2 Bidang Kayu dengan Vernis/Pelitur","m2","A. Tenaga Kerja","L.02","Tukang (Kayu/Batu/Besi/Las/Listrik)","OH",0.16,145000,""],["3.8.8","Pelaburan 1 m2 Bidang Kayu dengan Vernis/Pelitur","m2","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.016,165000,""],["3.8.8","Pelaburan 1 m2 Bidang Kayu dengan Vernis/Pelitur","m2","A. Tenaga Kerja","L.04","Mandor","OH",0.0053,185000,""],["3.8.8","Pelaburan 1 m2 Bidang Kayu dengan Vernis/Pelitur","m2","B. Bahan","M.036","Vernis Kayu / Pelitur","liter",0.15,65000,""],["3.9.1.2","Pemasangan 1 m2 Lantai Ubin PC Abu-abu 30x30 cm","m2","A. Tenaga Kerja","L.01","Pekerja","OH",0.1429,115000,""],["3.9.1.2","Pemasangan 1 m2 Lantai Ubin PC Abu-abu 30x30 cm","m2","A. Tenaga Kerja","L.02","Tukang (Kayu/Batu/Besi/Las/Listrik)","OH",0.0714,145000,""],["3.9.1.2","Pemasangan 1 m2 Lantai Ubin PC Abu-abu 30x30 cm","m2","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.0071,165000,""],["3.9.1.2","Pemasangan 1 m2 Lantai Ubin PC Abu-abu 30x30 cm","m2","A. Tenaga Kerja","L.04","Mandor","OH",0.0024,185000,""],["3.9.1.2","Pemasangan 1 m2 Lantai Ubin PC Abu-abu 30x30 cm","m2","B. Bahan","M.037","Ubin PC Abu-abu 30x30 cm","buah",11.667,16000,""],["3.9.1.2","Pemasangan 1 m2 Lantai Ubin PC Abu-abu 30x30 cm","m2","B. Bahan","M.004","Semen Portland (PC)","kg",13.632,1550,""],["3.9.1.2","Pemasangan 1 m2 Lantai Ubin PC Abu-abu 30x30 cm","m2","B. Bahan","M.005","Pasir Beton / Pasir Pasang","m3",0.027,280000,""],["3.11.4.1","Pemasangan 1 Buah Kunci Silinder Pintu","buah","A. Tenaga Kerja","L.01","Pekerja","OH",0.005,115000,""],["3.11.4.1","Pemasangan 1 Buah Kunci Silinder Pintu","buah","A. Tenaga Kerja","L.02","Tukang Kayu","OH",0.5,145000,""],["3.11.4.1","Pemasangan 1 Buah Kunci Silinder Pintu","buah","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.05,165000,""],["3.11.4.1","Pemasangan 1 Buah Kunci Silinder Pintu","buah","A. Tenaga Kerja","L.04","Mandor","OH",0.017,185000,""],["3.11.4.1","Pemasangan 1 Buah Kunci Silinder Pintu","buah","B. Bahan","M.040","Kunci Silinder Pintu","buah",1.0,185000,""],["3.11.4.2","Pemasangan 1 Buah Door Closer Automatic","buah","A. Tenaga Kerja","L.01","Pekerja","OH",0.05,115000,""],["3.11.4.2","Pemasangan 1 Buah Door Closer Automatic","buah","A. Tenaga Kerja","L.02","Tukang Kayu","OH",0.5,145000,""],["3.11.4.2","Pemasangan 1 Buah Door Closer Automatic","buah","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.05,165000,""],["3.11.4.2","Pemasangan 1 Buah Door Closer Automatic","buah","A. Tenaga Kerja","L.04","Mandor","OH",0.017,185000,""],["3.11.4.2","Pemasangan 1 Buah Door Closer Automatic","buah","B. Bahan","M.042","Door Closer Automatic","buah",1.0,320000,""],["3.11.4.20","Pemasangan 1 Buah Grendel Pintu Tanam","buah","A. Tenaga Kerja","L.01","Pekerja","OH",0.0225,115000,""],["3.11.4.20","Pemasangan 1 Buah Grendel Pintu Tanam","buah","A. Tenaga Kerja","L.02","Tukang Kayu","OH",0.225,145000,""],["3.11.4.20","Pemasangan 1 Buah Grendel Pintu Tanam","buah","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.0225,165000,""],["3.11.4.20","Pemasangan 1 Buah Grendel Pintu Tanam","buah","A. Tenaga Kerja","L.04","Mandor","OH",0.0075,185000,""],["3.11.4.20","Pemasangan 1 Buah Grendel Pintu Tanam","buah","B. Bahan","M.046","Grendel Pintu / Grendel Tanam","buah",1.0,55000,""],["3.13.5","Pembuatan & Pemasangan 1 m' Railing Tangga/Ramp Besi h=0.85m","m'","A. Tenaga Kerja","L.01","Pekerja","OH",0.2,115000,""],["3.13.5","Pembuatan & Pemasangan 1 m' Railing Tangga/Ramp Besi h=0.85m","m'","A. Tenaga Kerja","L.02","Tukang Besi/Besi Beton","OH",0.1,145000,""],["3.13.5","Pembuatan & Pemasangan 1 m' Railing Tangga/Ramp Besi h=0.85m","m'","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.01,165000,""],["3.13.5","Pembuatan & Pemasangan 1 m' Railing Tangga/Ramp Besi h=0.85m","m'","A. Tenaga Kerja","L.04","Mandor","OH",0.0033,185000,""],["3.13.5","Pembuatan & Pemasangan 1 m' Railing Tangga/Ramp Besi h=0.85m","m'","B. Bahan","M.047","Pipa Besi Hitam 3\" / 2\" / 1.5\"","m'",7.0,145000,""],["3.13.5","Pembuatan & Pemasangan 1 m' Railing Tangga/Ramp Besi h=0.85m","m'","B. Bahan","M.048","Cat Zyncromate Anti Karat","kg",0.1,62000,""],["3.13.5","Pembuatan & Pemasangan 1 m' Railing Tangga/Ramp Besi h=0.85m","m'","B. Bahan","M.024","Kawat Las Listrik E6013/E7018","kg",0.05,42000,""],["3.13.5","Pembuatan & Pemasangan 1 m' Railing Tangga/Ramp Besi h=0.85m","m'","C. Peralatan","E.016","Mesin Las Listrik 350A","hari",0.1,null,"SATUAN BEDA: koefisien dalam hari, harga dasar per jam"],["3.14.1","Pembuatan 1 m2 Plywood Rangkap Lapis Formika Rangka Kayu","m2","A. Tenaga Kerja","L.01","Pekerja","OH",0.5952,115000,""],["3.14.1","Pembuatan 1 m2 Plywood Rangkap Lapis Formika Rangka Kayu","m2","A. Tenaga Kerja","L.02","Tukang Kayu","OH",0.2976,145000,""],["3.14.1","Pembuatan 1 m2 Plywood Rangkap Lapis Formika Rangka Kayu","m2","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.0298,165000,""],["3.14.1","Pembuatan 1 m2 Plywood Rangkap Lapis Formika Rangka Kayu","m2","A. Tenaga Kerja","L.04","Mandor","OH",0.0099,185000,""],["3.14.1","Pembuatan 1 m2 Plywood Rangkap Lapis Formika Rangka Kayu","m2","B. Bahan","M.001","Kayu Kaso 5/7 cm Kelas II","m3",0.025,3800000,""],["3.14.1","Pembuatan 1 m2 Plywood Rangkap Lapis Formika Rangka Kayu","m2","B. Bahan","M.050","Plywood 4mm 90x220 cm","lembar",1.0,95000,""],["3.14.1","Pembuatan 1 m2 Plywood Rangkap Lapis Formika Rangka Kayu","m2","B. Bahan","M.051","Formika 120x240 cm","lembar",0.5,180000,""],["3.16.2.1","Pemasangan Signage Akrilik + Stiker pada Dinding","m2","A. Tenaga Kerja","L.01","Pekerja","OH",0.036,115000,""],["3.16.2.1","Pemasangan Signage Akrilik + Stiker pada Dinding","m2","A. Tenaga Kerja","L.02","Tukang (Kayu/Batu/Besi/Las/Listrik)","OH",0.036,145000,""],["3.16.2.1","Pemasangan Signage Akrilik + Stiker pada Dinding","m2","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.0036,165000,""],["3.16.2.1","Pemasangan Signage Akrilik + Stiker pada Dinding","m2","A. Tenaga Kerja","L.04","Mandor","OH",0.0012,185000,""],["3.16.2.1","Pemasangan Signage Akrilik + Stiker pada Dinding","m2","B. Bahan","M.052","Signage Akrilik + Stiker","m2",0.09,480000,""],["3.16.2.1","Pemasangan Signage Akrilik + Stiker pada Dinding","m2","B. Bahan","M.049","Dynabolt M12 x 100mm","buah",4.0,12000,""],["4.1.1.3","Pengadaan & Pengangkutan Pohon Kecil di Polybag 20 Liter","pohon","A. Tenaga Kerja","L.01","Pekerja","OH",0.0256,115000,""],["4.1.1.3","Pengadaan & Pengangkutan Pohon Kecil di Polybag 20 Liter","pohon","A. Tenaga Kerja","L.04","Mandor","OH",0.0026,185000,""],["4.1.1.3","Pengadaan & Pengangkutan Pohon Kecil di Polybag 20 Liter","pohon","B. Bahan","M.060","Pohon Tanaman Polybag 20L - 100L","pohon",1.0,350000,""],["4.1.1.3","Pengadaan & Pengangkutan Pohon Kecil di Polybag 20 Liter","pohon","C. Peralatan","E.025","Colt T-120 Pick Up 12m3","jam",0.0253,null,"HSD E.025 tidak ada di daftar harga dasar"],["4.1.1.11","Pengadaan & Pengangkutan Pohon Besar di Polybag 100 Liter","pohon","A. Tenaga Kerja","L.01","Pekerja","OH",0.5269,115000,""],["4.1.1.11","Pengadaan & Pengangkutan Pohon Besar di Polybag 100 Liter","pohon","A. Tenaga Kerja","L.04","Mandor","OH",0.0527,185000,""],["4.1.1.11","Pengadaan & Pengangkutan Pohon Besar di Polybag 100 Liter","pohon","B. Bahan","M.060","Pohon Tanaman Polybag 20L - 100L","pohon",1.0,350000,""],["4.1.1.11","Pengadaan & Pengangkutan Pohon Besar di Polybag 100 Liter","pohon","C. Peralatan","E.026","Fuso Truck 35m3","jam",0.1819,null,"HSD E.026 tidak ada di daftar harga dasar"],["4.1.1.11","Pengadaan & Pengangkutan Pohon Besar di Polybag 100 Liter","pohon","C. Peralatan","E.020","Crane Truck 3 Ton + Winch 5 Ton","jam",0.1318,380000,""],["4.1.1.31","Pengadaan & Pengangkutan Palem Tunggal di Polybag 50 Liter","pohon","A. Tenaga Kerja","L.01","Pekerja","OH",0.0563,115000,""],["4.1.1.31","Pengadaan & Pengangkutan Palem Tunggal di Polybag 50 Liter","pohon","A. Tenaga Kerja","L.04","Mandor","OH",0.0056,185000,""],["4.1.1.31","Pengadaan & Pengangkutan Palem Tunggal di Polybag 50 Liter","pohon","B. Bahan","M.061","Palem Sadeng / Phoenix / Bismarkia 50L-150L","pohon",1.0,750000,""],["4.1.1.31","Pengadaan & Pengangkutan Palem Tunggal di Polybag 50 Liter","pohon","C. Peralatan","E.026","Fuso Truck 35m3","jam",0.0268,null,"HSD E.026 tidak ada di daftar harga dasar"],["4.1.7.1","Penanaman Rumput / Vegetasi Teknik Hydroseeding Matras Tipe I","m2","A. Tenaga Kerja","L.01","Pekerja","OH",0.0005,115000,""],["4.1.7.1","Penanaman Rumput / Vegetasi Teknik Hydroseeding Matras Tipe I","m2","A. Tenaga Kerja","L.05","Tukang Tanam / Pemelihara Taman","OH",0.001,140000,""],["4.1.7.1","Penanaman Rumput / Vegetasi Teknik Hydroseeding Matras Tipe I","m2","A. Tenaga Kerja","L.06","Kepala Tukang Tanam","OH",0.0001,160000,""],["4.1.7.1","Penanaman Rumput / Vegetasi Teknik Hydroseeding Matras Tipe I","m2","A. Tenaga Kerja","L.04","Mandor","OH",3e-05,185000,""],["4.1.7.1","Penanaman Rumput / Vegetasi Teknik Hydroseeding Matras Tipe I","m2","B. Bahan","M.062","Matras Geotextile Hydroseeding Tipe I-III","m2",1.0,45000,""],["4.1.7.1","Penanaman Rumput / Vegetasi Teknik Hydroseeding Matras Tipe I","m2","B. Bahan","M.063","Pupuk Organik / Humus","kg",0.6,4500,""],["4.1.7.1","Penanaman Rumput / Vegetasi Teknik Hydroseeding Matras Tipe I","m2","B. Bahan","M.008","Air Bersih","liter",5.6,120,""],["4.1.7.1","Penanaman Rumput / Vegetasi Teknik Hydroseeding Matras Tipe I","m2","C. Peralatan","E.022","Sewa Mesin Hydroseeding 2000L","hari",0.0005,1200000,""],["4.1.10.3","Penyiraman 1 m2 Rumput per Hari dengan Selang Plastik 3/4\"","m2","A. Tenaga Kerja","L.01","Pekerja","OH",0.0004,115000,""],["4.1.10.3","Penyiraman 1 m2 Rumput per Hari dengan Selang Plastik 3/4\"","m2","A. Tenaga Kerja","L.04","Mandor","OH",2e-05,185000,""],["4.1.10.3","Penyiraman 1 m2 Rumput per Hari dengan Selang Plastik 3/4\"","m2","B. Bahan","M.008","Air Bersih","liter",4.0,120,""],["4.1.11.1","Penyiraman 1 Buah Pohon di Tanah Tidak Subur dengan Water Truck","pohon","A. Tenaga Kerja","L.01","Pekerja","OH",0.0024,115000,""],["4.1.11.1","Penyiraman 1 Buah Pohon di Tanah Tidak Subur dengan Water Truck","pohon","A. Tenaga Kerja","L.04","Mandor","OH",0.00012,185000,""],["4.1.11.1","Penyiraman 1 Buah Pohon di Tanah Tidak Subur dengan Water Truck","pohon","B. Bahan","M.008","Air Bersih","liter",10.0,120,""],["4.1.11.1","Penyiraman 1 Buah Pohon di Tanah Tidak Subur dengan Water Truck","pohon","C. Peralatan","E.024","Water Truck Tangki Air","hari",0.0005,950000,""],["5.1.1.7.2","Pemasangan 1 m' Kabel BCC 6 mm2 (Grounding)","m'","A. Tenaga Kerja","L.01","Pekerja","OH",0.019,115000,""],["5.1.1.7.2","Pemasangan 1 m' Kabel BCC 6 mm2 (Grounding)","m'","A. Tenaga Kerja","L.02","Tukang (Kayu/Batu/Besi/Las/Listrik)","OH",0.032,145000,""],["5.1.1.7.2","Pemasangan 1 m' Kabel BCC 6 mm2 (Grounding)","m'","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.003,165000,""],["5.1.1.7.2","Pemasangan 1 m' Kabel BCC 6 mm2 (Grounding)","m'","A. Tenaga Kerja","L.04","Mandor","OH",0.001,185000,""],["5.1.1.7.2","Pemasangan 1 m' Kabel BCC 6 mm2 (Grounding)","m'","B. Bahan","M.065","Kabel BCC 4mm2 / 6mm2 Grounding","m'",1.15,24000,""],["5.1.2.14","Pemasangan 1 Unit Panel Kontrol IPAL","unit","A. Tenaga Kerja","L.01","Pekerja","OH",0.562,115000,""],["5.1.2.14","Pemasangan 1 Unit Panel Kontrol IPAL","unit","A. Tenaga Kerja","L.02","Tukang (Kayu/Batu/Besi/Las/Listrik)","OH",0.938,145000,""],["5.1.2.14","Pemasangan 1 Unit Panel Kontrol IPAL","unit","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.094,165000,""],["5.1.2.14","Pemasangan 1 Unit Panel Kontrol IPAL","unit","A. Tenaga Kerja","L.04","Mandor","OH",0.031,185000,""],["5.1.2.14","Pemasangan 1 Unit Panel Kontrol IPAL","unit","B. Bahan","M.066","Panel Kontrol IPAL / WTP / Power","unit",1.0,18500000,""],["5.1.3.7","Pemasangan 1 Unit Genset Silent Type 35 kVA","unit","A. Tenaga Kerja","L.01","Pekerja","OH",2.783,115000,""],["5.1.3.7","Pemasangan 1 Unit Genset Silent Type 35 kVA","unit","A. Tenaga Kerja","L.02","Tukang (Kayu/Batu/Besi/Las/Listrik)","OH",0.928,145000,""],["5.1.3.7","Pemasangan 1 Unit Genset Silent Type 35 kVA","unit","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.093,165000,""],["5.1.3.7","Pemasangan 1 Unit Genset Silent Type 35 kVA","unit","A. Tenaga Kerja","L.04","Mandor","OH",0.031,185000,""],["5.1.3.7","Pemasangan 1 Unit Genset Silent Type 35 kVA","unit","B. Bahan","M.067","Genset Silent Type 35 kVA","unit",1.03,145000000,""],["5.1.3.7","Pemasangan 1 Unit Genset Silent Type 35 kVA","unit","C. Peralatan","E.019","Mobile Crane 7 Ton","hari",2.0,null,"SATUAN BEDA: koefisien dalam hari, harga dasar per jam"],["5.2.1","Pemasangan 1 Unit Air Terminal Penangkap Petir 1000mm","unit","A. Tenaga Kerja","L.01","Pekerja","OH",0.19,115000,""],["5.2.1","Pemasangan 1 Unit Air Terminal Penangkap Petir 1000mm","unit","A. Tenaga Kerja","L.02","Tukang (Kayu/Batu/Besi/Las/Listrik)","OH",0.318,145000,""],["5.2.1","Pemasangan 1 Unit Air Terminal Penangkap Petir 1000mm","unit","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.032,165000,""],["5.2.1","Pemasangan 1 Unit Air Terminal Penangkap Petir 1000mm","unit","A. Tenaga Kerja","L.04","Mandor","OH",0.011,185000,""],["5.2.1","Pemasangan 1 Unit Air Terminal Penangkap Petir 1000mm","unit","B. Bahan","M.069","Air Terminal Penangkap Petir 1000mm","unit",1.1,2800000,""],["5.3.1.19","Pemasangan 1 Unit Lampu PJU LED 50W + Solar Cell + Tiang 7m","unit","A. Tenaga Kerja","L.01","Pekerja","OH",2.029,115000,""],["5.3.1.19","Pemasangan 1 Unit Lampu PJU LED 50W + Solar Cell + Tiang 7m","unit","A. Tenaga Kerja","L.02","Tukang (Kayu/Batu/Besi/Las/Listrik)","OH",3.388,145000,""],["5.3.1.19","Pemasangan 1 Unit Lampu PJU LED 50W + Solar Cell + Tiang 7m","unit","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.339,165000,""],["5.3.1.19","Pemasangan 1 Unit Lampu PJU LED 50W + Solar Cell + Tiang 7m","unit","A. Tenaga Kerja","L.04","Mandor","OH",0.113,185000,""],["5.3.1.19","Pemasangan 1 Unit Lampu PJU LED 50W + Solar Cell + Tiang 7m","unit","B. Bahan","M.070","Lampu PJU LED 50W + Solar Cell + Tiang 7m","unit",1.05,6800000,""],["5.3.1.25","Pemasangan 1 Unit Fitting + Lampu Baret 20W + Nicad Battery","unit","A. Tenaga Kerja","L.01","Pekerja","OH",0.064,115000,""],["5.3.1.25","Pemasangan 1 Unit Fitting + Lampu Baret 20W + Nicad Battery","unit","A. Tenaga Kerja","L.02","Tukang (Kayu/Batu/Besi/Las/Listrik)","OH",0.107,145000,""],["5.3.1.25","Pemasangan 1 Unit Fitting + Lampu Baret 20W + Nicad Battery","unit","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.011,165000,""],["5.3.1.25","Pemasangan 1 Unit Fitting + Lampu Baret 20W + Nicad Battery","unit","A. Tenaga Kerja","L.04","Mandor","OH",0.004,185000,""],["5.3.1.25","Pemasangan 1 Unit Fitting + Lampu Baret 20W + Nicad Battery","unit","B. Bahan","M.071","Fitting + Lampu Baret 20W + Nicad Battery","unit",1.1,420000,""],["5.3.1.42","Pemasangan 1 m' Kabel Fiber Optic Dual Core + Conduit HDPE 20mm","m'","A. Tenaga Kerja","L.01","Pekerja","OH",0.024,115000,""],["5.3.1.42","Pemasangan 1 m' Kabel Fiber Optic Dual Core + Conduit HDPE 20mm","m'","A. Tenaga Kerja","L.02","Tukang (Kayu/Batu/Besi/Las/Listrik)","OH",0.04,145000,""],["5.3.1.42","Pemasangan 1 m' Kabel Fiber Optic Dual Core + Conduit HDPE 20mm","m'","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.004,165000,""],["5.3.1.42","Pemasangan 1 m' Kabel Fiber Optic Dual Core + Conduit HDPE 20mm","m'","A. Tenaga Kerja","L.04","Mandor","OH",0.001,185000,""],["5.3.1.42","Pemasangan 1 m' Kabel Fiber Optic Dual Core + Conduit HDPE 20mm","m'","B. Bahan","M.073","Kabel Fiber Optic Dual Core + Conduit HDPE","m'",1.1,35000,""],["5.4.1.1","Pemasangan 1 Unit Master Control Panel Fire Alarm (MCP-FA) 1 Loop","unit","A. Tenaga Kerja","L.01","Pekerja","OH",6.333,115000,""],["5.4.1.1","Pemasangan 1 Unit Master Control Panel Fire Alarm (MCP-FA) 1 Loop","unit","A. Tenaga Kerja","L.02","Tukang (Kayu/Batu/Besi/Las/Listrik)","OH",10.577,145000,""],["5.4.1.1","Pemasangan 1 Unit Master Control Panel Fire Alarm (MCP-FA) 1 Loop","unit","A. Tenaga Kerja","L.03","Kepala Tukang","OH",1.058,165000,""],["5.4.1.1","Pemasangan 1 Unit Master Control Panel Fire Alarm (MCP-FA) 1 Loop","unit","A. Tenaga Kerja","L.04","Mandor","OH",0.353,185000,""],["5.4.1.1","Pemasangan 1 Unit Master Control Panel Fire Alarm (MCP-FA) 1 Loop","unit","B. Bahan","M.074","MCP-FA Fire Alarm Panel 1 Loop","unit",1.1,24000000,""],["5.4.5.1","Pemasangan 1 Unit Server Gateway Network c/w Monitor","unit","A. Tenaga Kerja","L.01","Pekerja","OH",0.876,115000,""],["5.4.5.1","Pemasangan 1 Unit Server Gateway Network c/w Monitor","unit","A. Tenaga Kerja","L.02","Tukang (Kayu/Batu/Besi/Las/Listrik)","OH",1.463,145000,""],["5.4.5.1","Pemasangan 1 Unit Server Gateway Network c/w Monitor","unit","A. Tenaga Kerja","L.03","Kepala Tukang","OH",0.146,165000,""],["5.4.5.1","Pemasangan 1 Unit Server Gateway Network c/w Monitor","unit","A. Tenaga Kerja","L.04","Mandor","OH",0.049,185000,""],["5.4.5.1","Pemasangan 1 Unit Server Gateway Network c/w Monitor","unit","B. Bahan","M.075","Server Gateway Network c/w Monitor","unit",1.05,32000000,""]];
var AHSP_SEMARANG=[["BATU KALI Bulat Utuh","m3",159500.0],["Batu Belah","m3",198000.0],["BATU KALI Pecah 10/15","m3",270000.0],["BATU KALI Pecah 5/7","m3",266574.0],["BATU KALI Pecah 3/5","m3",284246.0],["KERIKIL Timbun","m3",180000.0],["Koral","m3",225000.0],["KERIKIL Beton 2/3","m3",275000.0],["Kerikil","m3",225000.0],["KERIKIL Tras Giling","m3",280000.0],["Bata merah","bh",680.0],["TANAH Padas","m3",120000.0],["KAPUR Pasang","m3",300000.0],["Semen Merah","m3",200000.0],["Semen Portland","kg",1175.0],["PORTLAND CEMENT Merk I 50 kg","zak",58300.0],["PORTLAND CEMENT Merk II 40 kg","zak",46000.0],["PORTLAND CEMENT Merk Il 50 kg","zak",90000.0],["PORTLAND CEMENT Semen Putih 40 kg","zak",100300.0],["PORTLAND CEMENT Semen Putih 50 kg","zak",7700.0],["Semen warna","kg",1900.0],["SIRAP","bh",65000.0],["Genteng Beton Warna standard","bh",9800.0],["Genteng Beton Warna Special","bh",14800.0],["Genteng Beton Warna Khusus","bh",9100.0],["Kerpus Beton Warna Standard","bh",11250.0],["Kerpus Beton Warna Special","bh",13200.0],["Kerpus Beton Warna Khusus","bh",2600.0],["GENTENG TANAH LIAT Vlaam/Plentong","bh",3400.0],["GENTENG TANAH LIAT Kodok","bh",5800.0],["GENTENG TANAH LIAT Kodok Glasu","bh",6500.0],["GENTENG TANAH LIAT Nok kerpus Kodok","bh",12000.0],["GENTENG TANAH LIAT Nok kerpus Kodok Glasur","bh",5100.0],["GENTENG TANAH LIAT·Plentong super besar 18 bh/m2","bh",9000.0],["GENTENG TANAH LIAT Nok kerpus plentong super","bh",15000.0],["GENTENG KACA Vlaam tebal 3 mm","bh",17000.0],["GENTENG KACA Vlaam tebal 5 mm","bh",15000.0],["GENTENG KACA Kodok tebal 3 mm","bh",17500.0],["GENTENG KACA Kodok tebal 5 mm","bh",99500.0],["ASBES GELOMBANG BESAR 200 cm X 102 cm X 5mm","bh",107500.0],["ASBES GELOMBANG BESAR 225 cm X 102 cm X 5 mm","bh",111500.0],["ASBES GELOMBANG BESAR 250 cmX 102 cm X 5mm","bh",144000.0],["ASBES GELOMBANG BESAR 200 cm X 102 cm X 6 mm","bh",130000.0],["ASBES GELOMBANG BESAR 225 cm X 102 cm X 6 mm","bh",130000.0],["ASBES GELOMBANG BESAR 250 cm X 102 cm X 6mm","bh",140000.0],["ASBES GELOMBANG KECIL 150 cm X 105 cm X 4 mm","bh",47800.0],["ASBES GELOMBANG KECIL 180 cm X 105 cm X 4 mm","bh",55800.0],["ASBES GELOMBANG KECIL 210 cm X 105 cm X 4mm","bh",69000.0],["ASBES GELOMBANG KECIL 240 cm X 105 cm X4mm","bh",79000.0],["ASBES GELOMBANG KECIL 270 cmX 105 cm X4mm","bh",91200.0],["ASBES GELOMBANG KECIL 300 cm X 105 cm X4mm","bh",111500.0],["ONDULINE 95 cmx 200cmx0.3mm**)","bh",160000.0],["ONDUVILLA 40cm x 106 cmx 0,3mm**)","bh",95000.0],["Jabes nok-Kerpus Genteng","bh",31000.0],["Jabes nok-Stel Besar","bh",65000.0],["Jabes nok-Paten Besar","bh",43000.0],["Nokstel gelombang harflex-Stel Besar","bh",44000.0],["Nokstel gelombang harflex-Patent Besar","bh",27000.0],["Nokstel gelombang harflex-Plat besar","bh",50000.0],["NOK UNT ONDULINE & ONDUVILLA Ukuran 50cm x 50 cm x 0,3mm**)","lbr",115000.0],["ASBES PLAT 100cm X 100 cm X 3mm","bh",18500.0],["ASBES PLAT 100cm X 100 cm X4 mm","bh",20000.0],["ASBES PLAT 50 cmX 200cmX 3mm","bh",14200.0],["ASBES PLAT 40 cm X 200 cmX 3mm","bh",14000.0],["FIBER PLAT uk.100cm x 100cm x4mm","lbr",250000.0],["ASBES PLAT UNTUK PLAFOND uk.120cmx240cmx4mm","lbr",75000.0],["ASBES PLAT UNTUK PLAFOND uk.122cm x 244cm x 4mm","lbr",77000.0],["GRC BOARD uk.122cmx 244cmx 5mm","lbr",100000.0],["GRC BOARD uk.122cmx244cmx6mm","lbr",145000.0],["GRC BOARD uk.122cmx 244cmx8mm","lbr",195500.0],["GRC BOARD uk.122cmx244cmx10mm","lbr",255000.0],["FIBER GLASS (JABES)180 X 92 cm","bh",58200.0],["FIBER GLASS(JABES)200 X 92 cm","bh",71300.0],["FIBER GLASS (JABES)250 X 92 cm","bh",75000.0],["FIBER GLASS(JABES)180X 105cm","bh",78500.0],["FIBER GLASS(JABES)210X 105 cm","bh",102100.0],["FIBER GLASS(JABES)250X 105 cm","bh",160600.0],["Seng pla","lbr",24800.0],["SENG PLAT BJLS 0,20 lebar 55 cm","lbr",27000.0],["SENG PLAT BJLS 0,28 lebar 55 cm","lbr",70200.0],["SENG PLAT BJLS 0,30 lebar 55 cm","lbr",744000.0],["SENG GELOMBANG BJLS 0,18 panjang 180 cm","lbr",45600.0],["Seng gelombang","lbr",52000.0],["SENG GELOMBANG BJLS 0,30 panjang 180 cm","lbr",60900.0],["SENG GELOMBANG BJLS 0,40 panjang 180 cm","lbr",73000.0],["JATI Papan","m3",28000000.0],["JATI Balok/pesage","m3",25000000.0],["KAMPER Papan","m3",12150000.0],["KAMPER Balok/pesagen","m3",11150000.0],["Kruing Papan","m3",10812500.0],["Kruing Balok","m3",8675000.0],["MERANTI Papan","m3",6900000.0],["MERANTI Balok/pesagen","m3",6600000.0],["LANAN Papan","m3",2047200.0],["LANAN Balok/pesagen","m3",2200000.0],["BENGKIRAI Papan","m3",13212500.0],["BENGKIRAI Balok/pesagen","m3",12237500.0],["Dolken kayu diameter 8-10/400 cm","btg",24000.0],["DOLKEN Kecil 6x7x400 cm","btg",18000.0],["DOLKEN Besar 10x 12x400 cm","btg",31000.0],["DOLKEN Kayu cetakan","m3",2200000.0],["DOLKEN Kayu bakar","m3",150000.0],["Bambu diameter 6-8/600 cm","btg",11000.0],["UBIN (TEGEL BIASA) PC polos 30 X 30 cm","bh",35818.0],["UBIN (TEGEL BIASA) PC polos 20 X 20 cm","bh",1508.0],["UBIN (TEGEL BIASA) PC warna 30 X 30 cm","bh",4445.0],["UBIN (TEGEL BIASA) PC warna 20 X 20 cm","bh",1508.0],["UBIN (TEGEL BIASA) Teraso 20X 20 cm","bh",2300.0],["TEGEL PLINT PC warna 10x20 cm","bh",5300.0],["O TEGEL PLINT PC abu-abu 15x20","bh",6100.0],["UBIN PORSELIN Lokal 11 X 11 putih","dos",43800.0],["UBIN PORSELIN Lokal 11 X 11 warna","dos",46900.0],["UBIN PORSELIN Lokal 15 X 15 putih","dos",48400.0],["UBIN PORSELIN Lokal 15 X 15 warna","dos",49900.0],["MOZAIK PORSELIN 10X 20 cm","bh",1500.0],["MOZAIK PORSELIN 15 X 15 cm","bh",1800.0],["MOZAIK PORSELIN 20x20 cm","bh",2950.0],["MOZAIK PORSELIN 20X 25 cm","bh",3250.0],["KERAMIK 30 X 30 cm","m2",78000.0],["KERAMIK 20 X 20 cm","m2",76000.0],["KERAMIK 33x33 cm","m2",78000.0],["KERAMIK 25x25 cm","m2",75000.0],["KERAMIK 15x20 cm","m2",75000.0],["PARQUET JATI","m2",306600.0],["BATU POROS","m2",115000.0],["BATU TEMPEL HITAM","m2",120000.0],["GRANITO 40x40 cm","bh",41667.0],["GRANITO 30x 30 cm","m2",326400.0],["Marmer","bh",492600.0],["BUIS BETON Ø 10 cm-100 cm","bh",40000.0],["BUIS BETON Ø 20 cm-100 cm","bh",56300.0],["BUIS BETON Ø 30 cm-100 cm","bh",77200.0],["BUIS BETON Ø50 cm-100 cm","bh",141700.0],["BUIS BETON Ø60 cm-100 cm","bh",202900.0],["BUIS BETON Ø 70 cm-100 cm","bh",244400.0],["BUIS BETON U 10 cm-100 cm","bh",30000.0],["BUIS BETON U 15 cm-100 cm","bh",35000.0],["BUIS BETON U 20 cm-100 cm","bh",49200.0],["BUIS BETON U 30 cm-100 cm","bh",58700.0],["BUIS BETON U 50 cm-100 cm","bh",65000.0],["LUBANG ANGIN (ROSTER)PC+PASIR 10x20 cm","bh",9000.0],["LUBANG ANGIN (ROSTER)PC +PASIR 20X 20 cm","bh",15000.0],["LUBANG ANGIN(ROSTER)PC+PASIR 25X 25 cm","bh",16500.0],["LUBANG ANGIN (ROSTER)PC+PASIR 30 X 30 cm","bh",22000.0],["LUBANG ANGIN(ROSTER)PC+PASIR 15 X 25 cm","bh",20000.0],["LUBANG ANGIN (ROSTER)PC +PASIR 15 X 30 cm","bh",20000.0],["Besi Beton Polos","kg",9130.0],["BESI BETON Ø8\"","btg/lonjor",61800.0],["BESI BETON Ø 10\"","btg/lonjor",76000.0],["BESI BETON Ø 12\"","btg/lonjor",110000.0],["BESI BETON Ø16\"","btg/lonjor",195000.0],["besi beton prestress","kg",14000.0],["besi beton ulir","kg",13200.0],["Besi Strip","kg",30000.0],["Besi Profil","kg",14850.0],["BAJA RINGAN Galvalume lebar:7,5cm tbl:1mm pig 6m","btg",145000.0],["BAJA RINGAN Type CT75 Ibr:7,5cm tbl:0.75mm pig 6m","btg",103000.0],["BAJA RINGAN Type CT 75 lbr:7,5cm tbl:0,65mm pig 6m","btg",93000.0],["TYPE RT 12 tinggi:3,5 cm,tebal:0,45mm panjang 6 m","btg",48000.0],["TYPE RT 10 tinggi:3,0 cm,tebal:0,45mm panjang 6 m","btg",42000.0],["HOLLOW GALVANIS LIPAT tinggi 2 cm;tebal:0,3 mm pig 4m","btg",19000.0],["HOLLOW GALVANIS LIPAT tinggi 4 cm:tebal:0,3 mm pig 4m","btg",25000.0],["JARING-JARING BAJA Diameter 4-15","kg",14000.0],["JARING-JARING BAJA Diameter 6-15","kg",14000.0],["JARING-JARING BAJA Kawat Bronjong","kg",12500.0],["BESI SIKU 40X40X4","btg",175000.0],["BESI SIKU 50X 50X5","btg",272500.0],["BESI SIKU 60X 60X6","btg",318500.0],["Kawat beton","kg",18700.0],["KAWAT Harmonika 12 X 45 mm","m2",36500.0],["KAWAT Harmonika 12 X 24 mm","m2",21900.0],["KAWAT Harmonika 14 X 30 mm","m2",21950.0],["KAWAT Harmonika 14 X 35 mm","m2",28700.0],["Kawat Nyamuk Nylon","m2",20310.0],["Kawat Kasa","m2",18800.0],["Saringan pasir","m2",16150.0],["Kawat loket","m2",19300.0],["Kawat duri","m'",120500.0],["Kawat bronjong","kg",15680.0],["Pipa PVC DN 20(1/2\")AW JIS","btg",30000.0],["Pipa PVC DN 25(34\")AW JIS","btg",33200.0],["Pipa PVC DN 32(1\")AW JIS","btg",46000.0],["Pipa PVC DN 40(1/2\")","btg",59500.0],["Pipa PVC DN 63(2\")","btg",85000.0],["Pipa PVC DN 90(3\")","btg",165000.0],["Pipa PVC 4\"","m",292000.0],["Pipa PVC DN 160(6\")","btg",950000.0],["Pipa PVC DN 250(10\")","btg",2300000.0],["Pipa PVC DN 315(12\")","btg",3600000.0],["Pipa PVC DN 20(1/2\")AW JIS #2","btg",155000.0],["Pipa PVC DN 25(%\")AW JIS","btg",205600.0],["Pipa PVC DN 32(1\")AW JIS #2","btg",311300.0],["Pipa PVC DN 40(1/2\") #2","btg",433500.0],["Pipa PVC DN 63(2\") #2","btg",479500.0],["Pipa PVC DN 90(3\") #2","btg",606000.0],["Pipa PVC DN 110(4\")","btg",740000.0],["Pipa PVC DN 160(6\") #2","btg",970000.0],["Pipa PVC DN 200(8\")","btg",1425000.0],["Pipa PVC DN 250(10\") #2","btg",1900000.0],["AKUSTIK-uk:30X30","lbr",6200.0],["AKUSTIK-uk:30X 60","lbr",13900.0],["AKUSTIK-uk:60 X 120","lbr",42000.0],["List Kayu Profi","m'",10100.0],["SOFT BOARD-uk:4'X8","lbr",62500.0],["Gypsum tebal 9 mm","lbr",64300.0],["HARD BOARD-uk:4'X 8'","lbr",51000.0],["GYPROC uk.120cmx240cmx9mm","lbr",60000.0],["PLY WOOD Teak Wood 90X 210x3 mm","lbr",65000.0],["PLY WOOD Teak Wood 120 X 240x 3 mm","lbr",80000.0],["PLY WOOD Teak Wood 90X 210x4 mm","lbr",113700.0],["PLY WOOD Teak Wood 90X 210x9 mm","lbr",115000.0],["PLY WOOD Teak Wood 90X 210x 12 mm","lbr",135000.0],["PLY WOOD Teak Wood 90 X 210x15mm","lbr",200000.0],["PLY WOOD Teak Wood 90X 210x 18 mm","lbr",295000.0],["PLY WOOD Tripleks 120 X 240x3 mm","lbr",62000.0],["Plywood 4mm","lbr",73000.0],["PLY WOOD Tripleks 120X 240x6 mm","lbr",91000.0],["Plywood 9 mm","lbr",99000.0],["PLY WOOD Multipleks 120 X 240x 12 mm","lbr",180000.0],["PLY WOOD Multipleks 120 X 240x 15 mm","lbr",230000.0],["PLY WOOD Multipleks 120 X 240 x 18 mm","lbr",222500.0],["PLY WOOD Formika ukuran pintu","lbr",112500.0],["Cat menie","Itr",26218.0],["Plamuu","kg",27500.0],["Plamuu #2","lbr",3800.0],["KAYU Batu Apung","kg",75000.0],["Cat dasar","kg",66000.0],["Cat dasar #2","kg",65000.0],["KAYU Yunior 66(nippon paint)","kg",41500.0],["Kuas","bh",11000.0],["KAYU Deculux","kg",75000.0],["KAYU Siralax","ons",20000.0],["KAYU Spiritus","ltr",18000.0],["Politur jad","ltr",58600.0],["Kalkarium","kg",4500.0],["Kapur sirih","kg",4250.0],["TEMBOK Plamu","kg",25000.0],["TEMBOK Cat Tembok","kg",26000.0],["TEMBOK Sintex","5kg",125.0],["TEMBOK Danabride","5kg",130000.0],["TEMBOK Catylac","5kg",135000.0],["TEMBOK Mowilex","2.50kg",285000.0],["Menie Besi","ltr",35300.0],["BESI Cat mengkila","kg",59800.0],["BESI Cat","kg",62800.0],["BESI Thinner A","ltr",28500.0],["Pengencer","kg",26600.0],["BESI Thinner Super","Itr",28500.0],["Residu","ltr",26500.0],["BESI kapasitas 550 liter.","bh",783300.0],["BESI kapasitas 1100 liter","bh",1650000.0],["BESI Lem Aica Aibo","kg",28500.0],["Kaca Polos 3 m","m2",82000.0],["Kaca Polos 5 mm","m2",98800.0],["Kaca Es Kabur 3 mm","m2",85000.0],["Kaca Es Kabur 5 mm","m2",95000.0],["Kaca Ray Band 3 mm","m2",85100.0],["Kaca Ray Band 5 mm","m2",112400.0],["KABEL LISTRIK NYA-1X11/2 mm2","m'",2800.0],["KABEL LISTRIK SPLN LMK 1 X 1 1/2 mm2","m'",6200.0],["KABEL LISTRIK SPLN LMK 1 X 4 mm2","m'",7750.0],["KABEL LISTRIK SPLN LMK 1 X 6 mm2","m'",11000.0],["KABEL LISTRIK NYY 2 X 1 1/2 mm2","m'",11700.0],["KABEL LISTRIK PRIMA 2 X 1 1/2 mm2","m'",16500.0],["KABEL LISTRIK PRIMA 2 X 4 mm2","m'",29500.0],["KABEL LISTRIK PRIMA 2 X 6 mm2","m'",39000.0],["KABEL LISTRIK PRIMA 3 X 1 1/2 mm2","m'",16500.0],["KABEL LISTRIK PRIMA 3 X 21/2 mm2","m'",29500.0],["KABEL LISTRIK PRIMA 3 X 4 mm2","m",39000.0],["KABEL LISTRIK PRIMA 3X6mm2","㎡",56000.0],["KABEL LISTRIK NYM 2X11/2 mm2","m'",6900.0],["KABEL LISTRIK PRIMA 2 X 2 1/2 mm2","m'",12160.0],["KABEL LISTRIK PRIMA 2 X 4 mm2 #2","m'",24000.0],["KABEL LISTRIK PRIMA 3X 1 1/2 mm2","m'",14500.0],["KABEL LISTRIK PRIMA 3 X 2 1/2 mm2","m'",23400.0],["KABEL LISTRIK PRIMA 3 X 4 mm2 #2","m'",36000.0],["KABEL LISTRIK PRIMA 3 X 6 mm2","m'",49000.0],["SKAKELAR Out Bauw Seri","bh",25000.0],["SKAKELAR Out Bauw Engke","bh",20000.0],["SKAKELAR Out Bauw Engke #2","bh",25000.0],["SKAKELAR In Bauw Engkel","bh",17500.0],["FUSE BOX(SEKERING KASA) 1 group","bh",50000.0],["FUSE BOX(SEKERING KASA)2 group","bh",60000.0],["FUSE BOX(SEKERING KASA)3 group","bh",90000.0],["STEKER Biasa","bh",22000.0],["STEKER Arde","bh",32500.0],["STEKER T Biasa","bh",15500.0],["STEKER T dengan Arde","bh",35000.0],["FITING Flaon","bh",17000.0],["FITING Gantung","bh",10500.0],["FITING Kap","bh",15000.0],["FITING Kombinasi","bh",10000.0],["STOP KONTAK Arde Outbow Putih","bh",20000.0],["STOP KONTAK Arde Outbow hitam","bh",27500.0],["STOP KONTAK Arde IB","bh",40000.0],["STOP KONTAK Arde Putar","bh",50000.0],["Kunci tanam","bh",125000.0],["KUNCI TANAM Union 2 X slag","bh",200000.0],["Kunci tanam KM","bh",150000.0],["Kunci tanam biasa","bh",137500.0],["KUNCI TANAM Kuda 1 X slag","bh",95000.0],["KUNCI TANAM Kuda 2 X slag","bh",125000.0],["ENGSEL DAN GERENDEL Engsel Angin","bh",30700.0],["ENGSELDAN GERENDEL Kupu-kupu biasa","bh",51600.0],["ENGSEL DAN GERENDEL Nylon kupu-kupu","bh",7500.0],["ENGSEL DAN GERENDEL Espagnoled-","bh",40000.0],["ENGSEL DAN GERENDEL Grendel Tanam luarnegeri","bh",11000.0],["ENGSEL DAN GERENDEL Grendel biasa","bh",8000.0],["Kait Angin","bh",22000.0],["Door Stop","bh",117300.0],["Closet duduk","unit",1850000.0],["Closet Jongkok","unit",165000.0],["WASTAFEL PEDESTAL","bh",950000.0],["WASTAFEL MEJA OVAL","bh",1100000.0],["WASTAFEL GANTUNG BULAT","bh",510000.0],["WASTAFEL GANTUNG SUDUT","bh",650000.0],["WASTAFEL GANTUNG SUDUT KECIL","bh",240000.0],["WASTAFEL BAK CUCI","bh",510000.0],["TEMPAT SABUN GANTUNG","bh",68900.0],["TEMPAT SABUN TANAM","bh",48000.0],["Kran Air","bh",45000.0],["Seal tape","bh",4500.0],["Floor drain","unit",48600.0],["Paku biasa 2\"-5\"","kg",16500.0],["PAKU-payung","kg",20000.0],["PAKU-sekru","kg",550.0],["PAKU-sekru #2","kg",32950.0],["MUR BAUT(kuda-kuda)","kg",13000.0],["ANGKUR BAUT","bh",16660.0],["LEM KAYU","kg",15000.0],["Tali ljuk","kg",37000.0],["POMPA AIR TANGAN Dragon buatan Indonesia","bh",350000.0],["POMPA AIR LISTRIK Sanyo 100 watt","bh",975000.0],["POMPA AIR LISTRIK Shimizu 100 watt","bh",470000.0],["POMPA AIR LISTRIK Shimizu 90 watt","bh",350000.0],["POMPA AIR LISTRIK Dab 125 watt","bh",400000.0],["POMPA AIR LISTRIK Dab 175 watt","bh",425000.0],["PAVING BLOCK SQUARE Abu-abu","m2",85000.0],["PAVING BLOCK SQUARE Merah/hitam","m2",90000.0],["PAVING BLOCK HOLLAND Abu-abu","m2",85000.0],["PAVING BLOCK HOLLAND Merah/hitam","m2",90000.0],["PAVING BLOCK UNIDECOR Abu-abu","m2",85000.0],["PAVING BLOCK UNIDECOR Merah/hitam","m2",90000.0],["PAVING BLOCK U NI Abu-abu","m2",85000.0],["PAVING BLOCK U NI Merah/hitam","m2",90000.0],["PAVING BLOCK TRAPEZ GRASS BLOCK Abu-ab","m2",85000.0],["PAVING BLOCK STANDARD GRASS BLOCK ABU-ABU STANDARD GRASS BLOCK ABU-ABU","bh",13000.0],["PAVING BLOCK BATACO BATACO","bh",4800.0],["PAVING BLOCK KANSTEEN KANSTEEN","m'",21500.0],["KREI 25 MM","m2",45000.0],["Rel Pintu sorong","set",259900.0],["Jendela nako (rangka+kaca 5 mm)","bh",323800.0],["Pintu gulung besi","m2",325000.0],["Rolling door Almunium","m2",275000.0],["Awning Almunium","m2",225000.0],["Kusen Almunium 4\" Putih","m'",103700.0],["ASPAL Binder Course","ton",1092671.0],["ASPAL Binder Course #2","ton",1129807.0],["ASPAL Sand Sheet Emuls","ton",1288980.0],["ASPAL Prime/Tack Coard RC","ltr",22632.0],["ASPAL Prime Coat MC","ltr",22731.0],["ASPAL Prime/Tack Coat Emulsi","ltr",13300.0],["KACA Cermin tebal 5 mm","m2",221400.0],["Kawat jaring","lbr",298400.0],["PAGAR BRC.Pagar BRC 120 A2","lbr",422500.0],["Minyak Beton & bekisting","ltr",16800.0],["Pintu Lipat Besi","m2",400000.0],["Sunscreen Allumunim","m2",376200.0],["Allumunium Foil","m2",12000.0],["Soda api","kg",18800.0],["Sabun","kg",20400.0],["Air","Itr",30.0],["Alang-alang","ikat",25000.0],["Solar(Industri)","ltr",8800.0],["Premium(Industri)","ltr",9400.0],["Pelumas","ltr",37000.0],["Vynil 30x30 cm","bh",6200.0],["Koral Beton(m3","m3",320875.0],["PASIR Urug","m3",250100.0],["PASIR Pasan","m3",159500.0],["KERIKIL Beton 0.5/1(m3","m3",350000.0],["Pasir Beton","m3",220000.0],["Sewa Dump Truck","Jam",210000.0],["Sewa Dump Truck 9 ton","Jam",300000.0],["Sewa ruk Bak Terbuka Engkel","Jam",125000.0],["Sewa Truk Tanki Air","Jam",384900.0],["Sewa Bulldozer 100-150 hp","Jam",632167.0],["Sewa Motor Grade","Jam",383423.0],["Sewa Wheel Loader","Jam",427939.0],["Sewa Excavator","Jam",373454.0],["Sewa Crane 35 ton","Jam",445900.0],["Sewa Flat Bed Truck","Jam",267088.0],["Sewa Baby Roller/Pedestrian","jam",71844.0],["Sewa P.Tire Roller 8-10 ton","Jam",350000.0],["Sewa Baby Roller","Jam",71844.0],["Sewa Vibrator Roller self 7 ton","jam",235996.0],["Sewa Pile Driver/Hammer","Jam",126281.0],["Sewa Water Pump","jam",66100.0],["Sewa Asphalt Sprayer","Jam",787003.0],["Sewa Pick Up single cabin","Jam",40000.0],["Sewa AMP","Jam",6831800.0],["Sewa Asphalt Finishe","Jam",273131.0],["Sewa Concrete Vibrator","Jam",42665.0],["Sewa Compressor","Jam",120000.0],["Sewa Concrete Mixer","Jam",64645.0],["Sewa Concrete Cutter","jam",39000.0],["Sewa Stamper","Jam",35000.0],["Sewa Genset 5-25kva+bbm","Jam",416000.0],["Sewa Alat Pengecat Marka","Jam",300000.0],["Sewa Mesin Las","jam",71400.0],["Sewa Stone Crusher","jam",889709.0],["Sewa Truck Trailler","trip",7250000.0],["Sewa Sewa Pipe Support","hari",110000.0],["Sewa Sewa Scaffolding","hari",110000.0],["Sewa Asp. Distributor","Jam",381600.0],["Sewa sewa crane","hari",4550000.0],["Sewa Mini Excavator","Jam",239761.0],["Sewa Mesin pemotong rumput","Jam",20000.0],["Sewa Concrete Mixing Plant","Jam",750000.0],["Sewa Alat Penghampar Beton","Jam",591500.0],["Sewa CRANE ON TRACK 75-100 TON","Jam",1630000.0],["Sewa Crane 10-15 Ton","Jam",350000.0],["Sewa Pan Mixer","Jam",350300.0]];

