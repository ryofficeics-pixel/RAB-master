/* ===================== TEMPLATE RAB + RAP (.xlsx / Google Sheet) =====================
   Sheet RAB : kiri A-G = RAB (area print), H = level (1 = seksi, S = subtotal, END = akhir), kanan I-S = RAP (tidak dicetak), T-X bantu (tersembunyi).
   Sheet AHSP: katalog analisa (bisa ditambah kode sendiri). Sheet HARGA DASAR: upah & bahan. Sheet SETUP: tanggal, pelaksana, termin.
   Import membaca ISIAN (bukan hasil rumus), menghitung ulang dengan rumus yang sama, lalu membandingkan dengan nilai tersimpan di file. */
let IMPW=[];
const TPL_MARK='RAP-TEMPLATE v1',TPL_R0=8,TPL_AN=1500,TPL_HN=1000;
const TC={no:1,ur:2,sp:3,vo:4,sa:5,hg:6,jm:7,lv:8,kd:9,upM:10,mtM:11,up:12,mt:13,rap:14,jr:15,rbM:16,pl:17,mg:18,ck:19,T:20,U:21,V:22,W:23,X:24};
function catSigEq(it){const C=CAT[it.code];if(!C)return false;if(C.comps.length!==it.comps.length)return false;
 return C.comps.every((c,j)=>{const x=it.comps[j];return x&&x.kat===c.kat&&hk(x.name,x.sat)===hk(c.name,c.sat)&&Math.abs((+x.koef||0)-c.koef)<1e-12})}
async function makeTemplate(){readUI();const wb=new ExcelJS.Workbook();wb.creator=CO&&CO.name||'';
 const A={name:'Arial',size:10},thin={style:'thin',color:{argb:'FFBFBFBF'}},BD={top:thin,left:thin,bottom:thin,right:thin},YEL='FFF2CC',
  put=(ws,a,v,o={})=>{const c=ws.getCell(a);if(v!==undefined&&v!==null)c.value=v;c.font={...A,...(o.font||{})};if(o.fill)c.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF'+o.fill}};if(o.fmt)c.numFmt=o.fmt;if(o.al)c.alignment=o.al;if(o.bd)c.border=BD;return c},
  HD={font:{bold:true},fill:'BDD7EE',bd:1,al:{horizontal:'center',vertical:'middle',wrapText:true}},RH={font:{bold:true},fill:'E2EFDA',bd:1,al:{horizontal:'center',vertical:'middle',wrapText:true}},MN='#,##0';
 const ws=wb.addWorksheet('RAB',{views:[{state:'frozen',ySplit:7,showGridLines:false}]}),aw=wb.addWorksheet('AHSP',{views:[{state:'frozen',ySplit:7,showGridLines:false}]}),hw=wb.addWorksheet('HARGA DASAR',{views:[{state:'frozen',ySplit:5,showGridLines:false}]}),sw=wb.addWorksheet('SETUP',{views:[{showGridLines:false}]});
 /* ---- katalog: bawaan/proyek + analisa per item yang diubah (kode X.n) ---- */
 const rows=CATROWS.map(x=>x.slice(0,10));let xn=0;const codeOf=new Map();
 P.secs.forEach(s=>s.items.forEach(it=>{if(!it.comps.length){codeOf.set(it,it.code&&CAT[it.code]?it.code:'');return}if(it.code&&catSigEq(it)){codeOf.set(it,it.code);return}
  let c;do{c='X.'+(++xn)}while(CAT[c]);codeOf.set(it,c);it.comps.forEach(x=>rows.push([c,String(it.name||'Analisa '+c),String(it.sat||''),x.kat==='Upah'?'A. Tenaga Kerja':x.kat==='Alat'?'C. Peralatan':'B. Bahan','',x.name,x.sat,+x.koef||0,null,'Analisa item (dari HTML)']))}));
 if(rows.length>TPL_AN-60)throw new Error('Katalog '+rows.length+' baris: melebihi kapasitas template.');
 /* ---- harga dasar: semua komponen katalog + P.hsd ---- */
 const HM=new Map();rows.forEach(x=>{const k=hk(x[5],x[6]);if(!HM.has(k))HM.set(k,{kat:katOf(String(x[3])),name:String(x[5]).trim(),sat:String(x[6]).trim(),harga:x[8]==null||x[8]===''?null:+x[8],src:x[8]==null||x[8]===''?'AHSP (harga kosong'+(x[9]?': '+x[9]:'')+')':'AHSP referensi'})});
 Object.entries(P.hsd).forEach(([k,h])=>{HM.set(k,{kat:h.kat,name:h.name,sat:h.sat,harga:h.harga,src:h.src||'Manual'})});
 if(HM.size>TPL_HN-20)throw new Error('Harga dasar '+HM.size+' baris: melebihi kapasitas template.');
 /* ===== RAB ===== */
 const lay=[];P.secs.forEach(s=>{lay.push({t:'sec',s});s.items.forEach(it=>lay.push({t:'it',it}));const ex=Math.max(P.secs.some(x=>x.items.length)?3:10,0);for(let j=0;j<ex;j++)lay.push({t:'it',it:null});lay.push({t:'sub'});lay.push({t:'gap'})});
 if(!P.secs.length){lay.push({t:'sec',s:{name:'SEKSI A (ganti nama)'}});for(let j=0;j<10;j++)lay.push({t:'it',it:null});lay.push({t:'sub'});lay.push({t:'gap'})}
 const E=TPL_R0+lay.length,rg=(c)=>`${cl(c)}$${TPL_R0}:${cl(c)}$${E}`,L=c=>cl(TC[c]);
 put(ws,'A1',CO&&CO.name||'',{font:{bold:true,size:12}});ws.mergeCells('A1:E1');
 put(ws,'A2',P.meta.client||'(nama klien)',{font:{bold:true}});put(ws,'A3',P.meta.addr1||'(alamat)');put(ws,'A4',P.meta.addr2||'');put(ws,'A5',P.meta.project||'(nama proyek)',{font:{bold:true}});
 put(ws,'F2','QUOTATION',{font:{bold:true,size:14},al:{horizontal:'center'}});ws.mergeCells('F2:G2');put(ws,'F3',P.meta.quo||'(no. quotation)',{al:{horizontal:'center'}});ws.mergeCells('F3:G3');put(ws,'F4','TANGGAL',{font:{bold:true}});put(ws,'G4',P.meta.date?': '+P.meta.date:': ');
 /* parameter & ringkasan RAP (kanan, tidak dicetak) */
 const par=[['Margin global (%)',+P.margin||0,'0.##'],['Pembulatan harga satuan RAB (ke atas, Rp)',+P.rs||1,MN],['Overhead (%)',+P.overhead||0,'0.##'],['Pembulatan grand total (digit, ke bawah: 0/3/5/6)',+P.rg||0,'0'],['Disc (Rp)',+P.disc||0,MN]];
 par.forEach(([l,v,f],i)=>{put(ws,'I'+(2+i),l,{font:{bold:true},al:{horizontal:'right'}});put(ws,'J'+(2+i),v,{fill:YEL,bd:1,fmt:f})});
 [['Total RAP',`SUM(${rg(TC.V)})`,MN],['Jumlah RAB',`SUM(${rg(TC.U)})`,MN],['Margin (Rp)','N2-N3',MN],['Margin % thd RAP','IF(N(N2)>0,N4/N2,"")','0.00%'],['Item dicek / bermasalah',`COUNTIF(${rg(TC.ck)},"OK")&" OK / "&(COUNTIF(${rg(TC.ck)},"?*")-COUNTIF(${rg(TC.ck)},"OK"))&" perlu dicek"`,null]].forEach(([l,f,fmt],i)=>{put(ws,'L'+(2+i),l,{font:{bold:true},al:{horizontal:'right'}});ws.mergeCells(`L${2+i}:M${2+i}`);put(ws,'N'+(2+i),{formula:f.replace('N2-N3','N3-N2')},{font:{bold:true},bd:1,fmt:fmt||undefined})});
 put(ws,'I1','RAP (INTERNAL) - kolom I sampai S tidak dicetak; jangan kirim file ini ke klien. Kirim PDF dari area print (A-G).',{font:{bold:true,color:{argb:'FFC00000'}}});
 put(ws,'Z1',TPL_MARK,{font:{color:{argb:'FFFFFFFF'}}});
 ['NO','KETERANGAN','SPEK','Vol','Sat','Harga Satuan','Total'].forEach((h,i)=>put(ws,cl(i+1)+'7',h,HD));
 put(ws,'H7','Level (1=seksi, S=subtotal)',HD);
 ['Kode AHSP','Upah /sat MANUAL','Bahan+alat /sat MANUAL','Upah /sat (dipakai)','Bahan+alat /sat (dipakai)','RAP /sat','Total RAP','Harga RAB MANUAL (override)','Pelaksana','Margin item','CEK'].forEach((h,i)=>put(ws,cl(TC.kd+i)+'7',h,RH));
 ['seksi#','jml RAB','jml RAP','upah AHSP','bahan AHSP'].forEach((h,i)=>put(ws,cl(TC.T+i)+'7',h,{font:{color:{argb:'FF808080'}}}));
 [TC.upM,TC.mtM,TC.rbM].forEach(c=>ws.getCell(cl(c)+'7').fill={type:'pattern',pattern:'solid',fgColor:{argb:'FFFFFF00'}});ws.getRow(7).height=42;
 lay.forEach((x,j)=>{const r=TPL_R0+j,c=k=>L(k)+r;
  const f={
   no:`IF(${c('lv')}=1,CHAR(64+${c('T')}),IF(OR(${c('lv')}<>"",${c('ur')}=""),"",CHAR(64+${c('T')})&"."&COUNTIFS(${L('T')}$${TPL_R0}:${c('T')},${c('T')},${L('lv')}$${TPL_R0}:${c('lv')},"",${L('ur')}$${TPL_R0}:${c('ur')},"?*")))`,
   hg:`IF(UPPER(${c('lv')}&"")="S","Subtotal "&CHAR(64+${c('T')}),IF(OR(${c('lv')}<>"",${c('ur')}=""),"",IF(ISNUMBER(${c('rbM')}),${c('rbM')},IF(N(${c('rap')})>0,CEILING(ROUND(${c('rap')}*(1+$J$2/100),6),MAX(1,N($J$3))),""))))`,
   jm:`IF(UPPER(${c('lv')}&"")="S",SUMIFS(${rg(TC.U)},${rg(TC.T)},${c('T')}),IF(AND(${c('lv')}="",ISNUMBER(${c('vo')}),ISNUMBER(${c('hg')})),${c('vo')}*${c('hg')},""))`,
   up:`IF(OR(${c('lv')}<>"",${c('ur')}=""),"",IF(ISNUMBER(${c('upM')}),${c('upM')},${c('W')}))`,
   mt:`IF(OR(${c('lv')}<>"",${c('ur')}=""),"",IF(ISNUMBER(${c('mtM')}),${c('mtM')},${c('X')}))`,
   rap:`IF(${c('up')}="","",${c('up')}+${c('mt')})`,
   jr:`IF(UPPER(${c('lv')}&"")="S",SUMIFS(${rg(TC.V)},${rg(TC.T)},${c('T')}),IF(AND(${c('lv')}="",ISNUMBER(${c('vo')}),ISNUMBER(${c('rap')})),${c('vo')}*${c('rap')},""))`,
   mg:`IF(AND(${c('lv')}="",ISNUMBER(${c('hg')}),N(${c('rap')})>0),${c('hg')}/${c('rap')}-1,"")`,
   ck:`IF(OR(${c('lv')}<>"",${c('ur')}=""),"",IF(NOT(ISNUMBER(${c('vo')})),"VOLUME KOSONG",IF(${c('sa')}="","SATUAN KOSONG",IF(AND(${c('kd')}<>"",COUNTIF(AHSP!$A:$A,${c('kd')})=0),"KODE TIDAK ADA DI SHEET AHSP",IF(AND(${c('kd')}="",NOT(ISNUMBER(${c('upM')})),NOT(ISNUMBER(${c('mtM')}))),"ISI KODE ATAU UPAH/BAHAN MANUAL",IF(N(${c('rap')})<=0,"RAP 0",IF(AND(${c('kd')}<>"",COUNTIFS(AHSP!$A:$A,${c('kd')},AHSP!$I:$I,"")>0),"ADA HARGA DASAR KOSONG (sheet HARGA DASAR)",IF(AND(ISNUMBER(${c('rbM')}),${c('rbM')}<N(${c('rap')})),"HARGA RAB MANUAL < RAP","OK"))))))))`,
   T:`COUNTIF(${L('lv')}$${TPL_R0}:${c('lv')},1)`,
   U:`IF(AND(${c('lv')}="",ISNUMBER(${c('vo')}),ISNUMBER(${c('hg')})),${c('vo')}*${c('hg')},0)`,
   V:`IF(AND(${c('lv')}="",ISNUMBER(${c('vo')}),ISNUMBER(${c('rap')})),${c('vo')}*${c('rap')},0)`,
   W:`IF(${c('kd')}="",0,SUMIFS(AHSP!$J:$J,AHSP!$A:$A,${c('kd')},AHSP!$D:$D,"A*"))`,
   X:`IF(${c('kd')}="",0,SUMIFS(AHSP!$J:$J,AHSP!$A:$A,${c('kd')},AHSP!$D:$D,"B*")+SUMIFS(AHSP!$J:$J,AHSP!$A:$A,${c('kd')},AHSP!$D:$D,"C*"))`};
  const it=x.it,sec=x.t==='sec',sub=x.t==='sub',gap=x.t==='gap',fill=sec?'DDEBF7':sub?'F2F2F2':undefined,bold=sec||sub;
  for(let k=1;k<=7;k++)put(ws,cl(k)+r,null,{bd:!gap,fill,font:{bold}});
  put(ws,c('no'),{formula:f.no},{bd:!gap,fill,font:{bold},al:{horizontal:'center'}});
  put(ws,c('lv'),sec?1:sub?'S':null,{bd:1,al:{horizontal:'center'},font:{color:{argb:'FF808080'}}});
  if(sec)put(ws,c('ur'),x.s.name||'',{bd:1,fill,font:{bold:true}});
  if(it){put(ws,c('ur'),it.name||'',{bd:1,al:{wrapText:true,vertical:'top'}});put(ws,c('sp'),it.spec||null,{bd:1,al:{wrapText:true,vertical:'top'}});put(ws,c('vo'),+it.vol||null,{bd:1,fmt:'#,##0.###'});put(ws,c('sa'),it.sat||null,{bd:1,al:{horizontal:'center'}})}
  else if(!sec&&!sub&&!gap){put(ws,c('vo'),null,{bd:1,fmt:'#,##0.###'});put(ws,c('sa'),null,{bd:1,al:{horizontal:'center'}})}
  put(ws,c('hg'),{formula:f.hg},{bd:!gap,fill,font:{bold},fmt:MN,al:sub?{horizontal:'right'}:undefined});put(ws,c('jm'),{formula:f.jm},{bd:!gap,fill,font:{bold},fmt:MN});
  const code=it?codeOf.get(it):'';
  put(ws,c('kd'),code||null,{bd:1,fmt:'@',fill:sec||sub||gap?undefined:YEL,al:{horizontal:'center'}});
  put(ws,c('upM'),it&&it.upOv!=null?+it.upOv:null,{bd:1,fill:sec||sub||gap?undefined:YEL,fmt:MN});put(ws,c('mtM'),it&&it.mtOv!=null?+it.mtOv:null,{bd:1,fill:sec||sub||gap?undefined:YEL,fmt:MN});
  if(it&&it.comps.length===0&&it.upOv==null&&it.mtOv==null){/* item tanpa rincian & tanpa manual: biarkan, CEK menandai */}
  ['up','mt','rap'].forEach(k=>put(ws,c(k),{formula:f[k]},{bd:1,fmt:MN}));put(ws,c('jr'),{formula:f.jr},{bd:1,fmt:MN,font:{bold:sub}});
  put(ws,c('rbM'),it&&it.rabOv!=null?+it.rabOv:null,{bd:1,fill:sec||sub||gap?undefined:YEL,fmt:MN});put(ws,c('pl'),it&&it.pel?it.pel:null,{bd:1,fill:sec||sub||gap?undefined:YEL});
  put(ws,c('mg'),{formula:f.mg},{bd:1,fmt:'0.0%'});put(ws,c('ck'),{formula:f.ck},{bd:1,font:{size:8}});
  ['T','U','V','W','X'].forEach(k=>put(ws,c(k),{formula:f[k]},{font:{color:{argb:'FF808080'}}}))});
 put(ws,L('lv')+E,'END',{font:{bold:true,color:{argb:'FFC00000'}},bd:1,al:{horizontal:'center'}});put(ws,'B'+E,'(baris akhir: sisipkan baris baru DI ATAS baris ini)',{font:{italic:true,size:8,color:{argb:'FF808080'}}});
 const G=E+1,tl=[['JUMLAH PEKERJAAN',`SUM(${rg(TC.U)})`],['Overhead',`G${G}*$J$4/100`],['TOTAL ANGGARAN (BELUM PAJAK)',`G${G}+G${G+1}`],['DIBULATKAN',`ROUNDDOWN(G${G+2},-MAX(0,N($J$5)))`],['Disc',`N($J$6)`],['GRAND TOTAL',`G${G+3}-G${G+4}`]];
 tl.forEach(([l,fx],k)=>{put(ws,'B'+(G+k),l,{font:{bold:true}});put(ws,'G'+(G+k),{formula:fx},{font:{bold:true},fmt:MN,bd:1,fill:k===5?'FFFF00':undefined})});
 put(ws,'D'+(G+1),{formula:'$J$4/100'},{fmt:'0.##%'});put(ws,'O'+G,{formula:`SUM(${rg(TC.V)})`},{font:{bold:true},fmt:MN,bd:1});put(ws,'N'+G,'Total RAP',{font:{bold:true},al:{horizontal:'right'}});
 const nt=G+7;['Note :','- Penawaran berlaku 14 hari sejak tanggal penerbitan.','- Total biaya belum termasuk PPN.'].forEach((t,k)=>put(ws,'B'+(nt+k),t,{font:{bold:!k}}));
 put(ws,'B'+(nt+4),'Menyetujui,');put(ws,'F'+(nt+4),'Mengetahui,');put(ws,'B'+(nt+9),'( Owner )');put(ws,'F'+(nt+9),'( ............................ )');
 [[1,7],[2,46],[3,16],[4,9],[5,7],[6,15],[7,17],[8,9],[9,12],[10,13],[11,13],[12,13],[13,13],[14,13],[15,15],[16,15],[17,18],[18,9],[19,34]].forEach(([c,w])=>ws.getColumn(c).width=w);
 for(let c=TC.T;c<=TC.X;c++)ws.getColumn(c).hidden=true;ws.getColumn(26).hidden=true;
 ws.pageSetup={paperSize:9,orientation:'portrait',fitToPage:true,fitToWidth:1,fitToHeight:0,printArea:`A1:G${nt+9}`,margins:{left:.4,right:.4,top:.5,bottom:.5,header:.3,footer:.3}};
 ws.addConditionalFormatting({ref:`A${TPL_R0}:G${E}`,rules:[{type:'expression',formulae:[`$H${TPL_R0}=1`],style:{font:{bold:true},fill:{type:'pattern',pattern:'solid',bgColor:{argb:'FFDDEBF7'}}}},{type:'expression',formulae:[`UPPER($H${TPL_R0}&"")="S"`],style:{font:{bold:true},fill:{type:'pattern',pattern:'solid',bgColor:{argb:'FFF2F2F2'}}}}]});
 ws.addConditionalFormatting({ref:`F${TPL_R0}:F${E}`,rules:[{type:'expression',formulae:[`ISNUMBER($P${TPL_R0})`],style:{font:{color:{argb:'FF9C5700'}},fill:{type:'pattern',pattern:'solid',bgColor:{argb:'FFFFEB9C'}}}}]});
 ws.addConditionalFormatting({ref:`S${TPL_R0}:S${E}`,rules:[{type:'expression',formulae:[`AND($S${TPL_R0}<>"",$S${TPL_R0}<>"OK")`],style:{font:{color:{argb:'FF9C0006'}},fill:{type:'pattern',pattern:'solid',bgColor:{argb:'FFFFC7CE'}}}},{type:'expression',formulae:[`$S${TPL_R0}="OK"`],style:{font:{color:{argb:'FF2E7D32'}}}}]});
 ws.dataValidations.add(`I${TPL_R0}:I${E}`,{type:'list',allowBlank:true,showErrorMessage:false,formulae:[`AHSP!$N$8:$N$${7+TPL_AN}`]});
 ws.dataValidations.add(`Q${TPL_R0}:Q${E}`,{type:'list',allowBlank:true,showErrorMessage:false,formulae:['SETUP!$A$8:$A$47']});
 ws.dataValidations.add(`H${TPL_R0}:H${E}`,{type:'list',allowBlank:true,showErrorMessage:false,formulae:['"1,S"']});
 /* ===== AHSP ===== */
 put(aw,'A1','AHSP: KATALOG ANALISA HARGA SATUAN (koefisien per 1 satuan pekerjaan)',{font:{bold:true,size:13}});
 put(aw,'A2','Harga dasar diambil dari sheet HARGA DASAR (kolom I otomatis). Analisa sendiri: tambah baris di bawah dengan KODE baru (mis. X.10), lalu tulis kode itu juga di kolom N (daftar kode) agar muncul di dropdown.',{font:{italic:true}});
 put(aw,'A3','Kategori: A. Tenaga Kerja (masuk UPAH), B. Bahan / C. Peralatan (masuk BAHAN+ALAT). Komponen + satuan harus sama persis dengan sheet HARGA DASAR.',{font:{italic:true}});
 ['Kode','Uraian pekerjaan','Sat','Kategori','Kode HSD','Komponen','Sat komponen','Koefisien','Harga dasar (Rp)','Biaya /sat pekerjaan (Rp)','Catatan','(kunci)'].forEach((h,i)=>put(aw,cl(i+1)+'7',h,HD));
 put(aw,'N7','Daftar kode (dropdown)',HD);put(aw,'O7','Uraian',HD);aw.getRow(7).height=32;
 for(let i=0;i<TPL_AN;i++){const r=8+i,x=rows[i];
  put(aw,'A'+r,x?String(x[0]):null,{bd:1,fmt:'@'});put(aw,'B'+r,x?x[1]:null,{bd:1});put(aw,'C'+r,x?x[2]:null,{bd:1,al:{horizontal:'center'}});put(aw,'D'+r,x?x[3]:null,{bd:1});put(aw,'E'+r,x?x[4]:null,{bd:1});
  put(aw,'F'+r,x?x[5]:null,{bd:1});put(aw,'G'+r,x?x[6]:null,{bd:1,al:{horizontal:'center'}});put(aw,'H'+r,x?+x[7]:null,{bd:1,fmt:'#,##0.0000##'});
  put(aw,'I'+r,{formula:`IF(F${r}="","",IFERROR(IF(INDEX('HARGA DASAR'!$D:$D,MATCH(L${r},'HARGA DASAR'!$F:$F,0))="","",INDEX('HARGA DASAR'!$D:$D,MATCH(L${r},'HARGA DASAR'!$F:$F,0))),""))`},{bd:1,fmt:MN});
  put(aw,'J'+r,{formula:`IF(OR(A${r}="",NOT(ISNUMBER(H${r})),NOT(ISNUMBER(I${r}))),0,H${r}*I${r})`},{bd:1,fmt:MN});
  put(aw,'K'+r,x&&x[9]?x[9]:null,{bd:1});put(aw,'L'+r,{formula:`IF(F${r}="","",LOWER(TRIM(F${r}))&"|"&LOWER(TRIM(G${r})))`},{font:{color:{argb:'FF808080'}}})}
 const uc=[];rows.forEach(x=>{if(!uc.some(y=>y[0]===String(x[0])))uc.push([String(x[0]),x[1]+' ('+x[2]+')'])});
 for(let i=0;i<TPL_AN;i++){const r=8+i,u=uc[i];put(aw,'N'+r,u?u[0]:null,{bd:1,fmt:'@'});put(aw,'O'+r,u?u[1]:null,{bd:1})}
 [[1,11],[2,40],[3,7],[4,16],[5,8],[6,34],[7,9],[8,11],[9,14],[10,14],[11,30],[12,10],[13,3],[14,11],[15,44]].forEach(([c,w])=>aw.getColumn(c).width=w);aw.getColumn(12).hidden=true;
 aw.dataValidations.add(`D8:D${7+TPL_AN}`,{type:'list',allowBlank:true,showErrorMessage:true,errorTitle:'Kategori',error:'Pilih A. Tenaga Kerja, B. Bahan, atau C. Peralatan',formulae:['"A. Tenaga Kerja,B. Bahan,C. Peralatan"']});
 aw.addConditionalFormatting({ref:`I8:I${7+TPL_AN}`,rules:[{type:'expression',formulae:['AND($F8<>"",$I8="")'],style:{fill:{type:'pattern',pattern:'solid',bgColor:{argb:'FFFFC7CE'}}}}]});
 /* ===== HARGA DASAR ===== */
 put(hw,'A1','HARGA DASAR: upah tukang & harga bahan / sewa alat (ubah di sini saja)',{font:{bold:true,size:13}});
 put(hw,'A2','Harga awal = referensi AHSP Cipta Karya; ganti dengan harga lokal. Baris merah = harga kosong. Tambah komponen baru di baris kosong (komponen + satuan unik).',{font:{italic:true}});
 ['Kategori','Komponen','Sat','Harga (Rp/sat)','Sumber / catatan','(kunci)','CEK'].forEach((h,i)=>put(hw,cl(i+1)+'5',h,HD));
 const HL=[...HM.values()].sort((a,b)=>KATS.indexOf(a.kat)-KATS.indexOf(b.kat)||a.name.localeCompare(b.name));
 for(let i=0;i<TPL_HN;i++){const r=6+i,h=HL[i];put(hw,'A'+r,h?h.kat:null,{bd:1});put(hw,'B'+r,h?h.name:null,{bd:1});put(hw,'C'+r,h?h.sat:null,{bd:1,al:{horizontal:'center'}});put(hw,'D'+r,h&&h.harga>0?h.harga:null,{bd:1,fill:YEL,fmt:MN});put(hw,'E'+r,h?h.src:null,{bd:1});
  put(hw,'F'+r,{formula:`IF(B${r}="","",LOWER(TRIM(B${r}))&"|"&LOWER(TRIM(C${r})))`},{font:{color:{argb:'FF808080'}}});put(hw,'G'+r,{formula:`IF(B${r}="","",IF(COUNTIF($F$6:$F$${5+TPL_HN},F${r})>1,"GANDA",IF(NOT(ISNUMBER(D${r})),"HARGA KOSONG","OK")))`},{bd:1})}
 [[1,10],[2,44],[3,9],[4,16],[5,40],[6,10],[7,14]].forEach(([c,w])=>hw.getColumn(c).width=w);hw.getColumn(6).hidden=true;
 hw.dataValidations.add(`A6:A${5+TPL_HN}`,{type:'list',allowBlank:true,showErrorMessage:false,formulae:['"Upah,Bahan,Alat"']});
 hw.addConditionalFormatting({ref:`G6:G${5+TPL_HN}`,rules:[{type:'expression',formulae:['AND($G6<>"",$G6<>"OK")'],style:{font:{color:{argb:'FF9C0006'}},fill:{type:'pattern',pattern:'solid',bgColor:{argb:'FFFFC7CE'}}}}]});
 /* ===== SETUP ===== */
 put(sw,'A1','SETUP PROYEK (dibaca HTML saat import)',{font:{bold:true,size:13}});
 put(sw,'A3','Tanggal mulai proyek',{font:{bold:true}});put(sw,'B3',P.d1?RAPD(P.d1):null,{fill:YEL,bd:1,fmt:'dd-mmm-yyyy'});
 put(sw,'A4','Tanggal selesai proyek',{font:{bold:true}});put(sw,'B4',P.d2?RAPD(P.d2):null,{fill:YEL,bd:1,fmt:'dd-mmm-yyyy'});
 put(sw,'A7','Daftar pelaksana / mandor (dropdown kolom Pelaksana; satu item boleh beberapa nama dipisah koma, maks 5)',HD);sw.mergeCells('A7:B7');
 const PL=splitPel(P.pel);for(let i=0;i<40;i++)put(sw,'A'+(8+i),PL[i]||null,{bd:1,fill:YEL});
 put(sw,'D7','Termin',HD);put(sw,'E7','% kontrak',HD);put(sw,'F7','Syarat progres kumulatif (%)',HD);
 const TT=(P.termin&&P.termin.length?P.termin:defTermin(4));for(let i=0;i<12;i++){const t=TT[i];put(sw,'D'+(8+i),t?t.name:null,{bd:1,fill:YEL});put(sw,'E'+(8+i),t?t.pct:null,{bd:1,fill:YEL,fmt:'0.##%'});put(sw,'F'+(8+i),t?t.req:null,{bd:1,fill:YEL})}
 put(sw,'D20','Total',{font:{bold:true}});put(sw,'E20',{formula:'SUM(E8:E19)'},{font:{bold:true},fmt:'0.##%'});
 [[1,40],[2,16],[3,3],[4,22],[5,12],[6,16]].forEach(([c,w])=>sw.getColumn(c).width=w);
 return wb.xlsx.writeBuffer()}
const RAPD=s=>{const[a,b,c]=String(s).split('-').map(Number);return new Date(Date.UTC(a,b-1,c))};
/* ---------- IMPORT ---------- */
async function importTemplate(file){const wb=new ExcelJS.Workbook();await wb.xlsx.load(await file.arrayBuffer());
 const ws=wb.getWorksheet('RAB'),aw=wb.getWorksheet('AHSP'),hw=wb.getWorksheet('HARGA DASAR'),sw=wb.getWorksheet('SETUP');
 if(!ws||!aw||!hw)throw new Error('Bukan template RAB+RAP (sheet RAB / AHSP / HARGA DASAR tidak ada). Unduh template dari tombol "Unduh template".');
 const val=c=>{let v=c&&c.value;if(v&&typeof v==='object'&&!(v instanceof Date)){if('result'in v)v=v.result;else if(v.richText)v=v.richText.map(t=>t.text).join('');else if(v.text!=null)v=v.text;else if(v.formula||v.sharedFormula)v=null;else if(v.error)v=null}return v},
  numv=v=>{if(typeof v==='number')return isFinite(v)?v:null;if(typeof v==='string'&&v.trim()!==''){const n=num(v,1);return isNaN(n)?null:n}return null},
  txt=v=>v==null?'':(v instanceof Date?iso(new Date(v.getUTCFullYear(),v.getUTCMonth(),v.getUTCDate())):String(v)).trim(),
  isF=c=>{const v=c&&c.value;return !!(v&&typeof v==='object'&&(v.formula||v.sharedFormula))},
  R=(w,r,c)=>w.getRow(r).getCell(c),W=[],
  numS=(v,where)=>{if(typeof v==='number'&&isFinite(v))return v;if(v!=null&&String(v).trim()!==''&&!(v instanceof Date))W.push(where+': "'+String(v).slice(0,20)+'" bukan angka (di spreadsheet juga dianggap kosong)');return null};
 if(txt(val(R(ws,1,26)))!==TPL_MARK)W.push('penanda template tidak ditemukan (Z1); dibaca dengan tata letak template v1');
 /* katalog */
 const rows=[];for(let r=8;r<=aw.rowCount;r++){const code=txt(val(R(aw,r,1)));if(!code)continue;const kat=txt(val(R(aw,r,4))),nm=txt(val(R(aw,r,6))),k=numS(val(R(aw,r,8)),'AHSP baris '+r+' koefisien');
  if(!nm){W.push('AHSP baris '+r+': komponen kosong (dilewati)');continue}if(!/^[ABC]\./i.test(kat)){W.push('AHSP baris '+r+' ('+code+'): kategori "'+kat+'" tidak dikenal (dianggap B. Bahan)')}
  rows.push([code,txt(val(R(aw,r,2))),txt(val(R(aw,r,3))),/^[ABC]\./i.test(kat)?kat.toUpperCase()[0]+kat.slice(1):'B. Bahan',txt(val(R(aw,r,5))),nm,txt(val(R(aw,r,7))),k==null?0:k,null,txt(val(R(aw,r,11)))])}
 if(!rows.length)throw new Error('Sheet AHSP kosong.');
 /* harga dasar */
 const hsd={};for(let r=6;r<=hw.rowCount;r++){const nm=txt(val(R(hw,r,2)));if(!nm)continue;const sat=txt(val(R(hw,r,3))),k=hk(nm,sat);if(hsd[k]){W.push('HARGA DASAR baris '+r+': "'+nm+' ('+sat+')" ganda, yang pertama dipakai');continue}
  const kt=txt(val(R(hw,r,1)));const h=numS(val(R(hw,r,4)),'HARGA DASAR baris '+r+' harga');hsd[k]={kat:KATS.includes(kt)?kt:'Bahan',name:nm,sat,harga:h!=null&&h>0?h:null,src:txt(val(R(hw,r,5)))||'Sheet'}}
 /* harga katalog utk sheet AHSP ADMIN */
 rows.forEach(x=>{const h=hsd[hk(x[5],x[6])];x[8]=h&&h.harga>0?h.harga:null});
 /* parameter */
 const pr=(r,lab,def)=>{const l=txt(val(R(ws,r,9))).toLowerCase();if(!l.startsWith(lab))W.push('label parameter baris '+r+' bukan "'+lab+'"');const v=numS(val(R(ws,r,10)),'parameter J'+r);return v==null?def:v};
 const p=blank();p.cat=rows;setCat(rows);
 p.margin=pr(2,'margin',0);p.rs=pr(3,'pembulatan harga',1);p.overhead=pr(4,'overhead',0);p.rg=pr(5,'pembulatan grand',0);p.disc=pr(6,'disc',0);
 if(![1,10,100,500,1000].includes(p.rs))W.push('pembulatan harga satuan Rp '+p.rs+' (di HTML pilihan 1/10/100/500/1000; nilai file tetap dipakai)');
 if(![0,3,4,5,6].includes(p.rg))W.push('pembulatan grand total '+p.rg+' digit (nilai file tetap dipakai)');
 p.meta={client:txt(val(R(ws,2,1))).replace(/^\(nama klien\)$/,''),addr1:txt(val(R(ws,3,1))).replace(/^\(alamat\)$/,''),addr2:txt(val(R(ws,4,1))),project:txt(val(R(ws,5,1))).replace(/^\(nama proyek\)$/,''),quo:txt(val(R(ws,3,6))).replace(/^\(no\. quotation\)$/,''),date:txt(val(R(ws,4,7))).replace(/^:\s*/,'')};
 p.hsd=hsd;
 /* baris */
 const secs=[];let cur=null,end=0,afterSub=false;const cmp=[];
 for(let r=TPL_R0;r<=ws.rowCount;r++){const lv=txt(val(R(ws,r,TC.lv))).toUpperCase(),B=txt(val(R(ws,r,TC.ur)));
  if(lv==='END'){end=r;break}if(/^JUMLAH PEKERJAAN/i.test(B)){end=r;break}
  if(lv==='1'){afterSub=false;cur={L:String.fromCharCode(65+Math.min(25,secs.length)),name:B,items:[]};secs.push(cur);continue}
  if(lv==='S'){afterSub=true;continue}if(!B)continue;
  if(afterSub)W.push('RAB baris '+r+' ('+B+'): item di bawah baris Subtotal; tetap dihitung di seksi '+(cur?cur.name:'-')+' (pindahkan ke atas Subtotal agar cetakan rapi)');
  if(lv!==''){W.push('RAB baris '+r+': level "'+lv+'" tidak dikenal (dianggap item)')}
  if(!cur){cur={L:'A',name:'PEKERJAAN',items:[]};secs.push(cur);W.push('item sebelum seksi pertama dimasukkan ke seksi "PEKERJAAN"')}
  const it=newItem();it.name=B;it.spec=txt(val(R(ws,r,TC.sp)));it.vol=numS(val(R(ws,r,TC.vo)),'RAB baris '+r+' volume')||0;it.sat=txt(val(R(ws,r,TC.sa)));it.pel=splitPel(txt(val(R(ws,r,TC.pl)))).join(', ');
  const cv=val(R(ws,r,TC.kd));if(typeof cv==='number'||cv instanceof Date)W.push('RAB baris '+r+': kode AHSP terbaca sebagai angka/tanggal ('+txt(cv)+'); format kolom kode harus Teks');
  const code=txt(cv),u=numS(val(R(ws,r,TC.upM)),'RAB baris '+r+' upah manual'),m=numS(val(R(ws,r,TC.mtM)),'RAB baris '+r+' bahan manual'),rb=numS(val(R(ws,r,TC.rbM)),'RAB baris '+r+' harga RAB manual');
  if(code){if(CAT[code]){it.code=code;it.comps=CAT[code].comps.map(c=>({kat:c.kat,name:c.name,sat:c.sat,koef:c.koef,src:'AHSP',ak:c.koef}))}else{it.code=code;W.push('RAB baris '+r+' ('+B+'): kode "'+code+'" tidak ada di sheet AHSP')}}
  it.upOv=u;it.mtOv=m;it.rabOv=rb;it._row=r;
  cmp.push({it,r,F:numv(val(R(ws,r,TC.hg))),N:numv(val(R(ws,r,TC.rap)))});cur.items.push(it)}
 if(!end)W.push('baris END tidak ditemukan: dibaca sampai baris terakhir');
 p.secs=secs.filter(s=>s.items.length);if(!p.secs.length)throw new Error('Tidak ada item pekerjaan di sheet RAB.');
 secs.filter(s=>!s.items.length).forEach(s=>W.push('seksi "'+s.name+'" kosong (diabaikan)'));
 p.secs.forEach((s,k)=>s.L=String.fromCharCode(65+Math.min(25,k)));
 /* setup */
 if(sw){const d=v=>v instanceof Date?iso(new Date(v.getUTCFullYear(),v.getUTCMonth(),v.getUTCDate())):(typeof v==='number'?iso(new Date(Date.UTC(1899,11,30)+v*864e5)):'');
  const d1=d(val(R(sw,3,2))),d2=d(val(R(sw,4,2)));if(d1)p.d1=d1;else W.push('tanggal mulai (SETUP B3) kosong: pakai '+p.d1);if(d2)p.d2=d2;else W.push('tanggal selesai (SETUP B4) kosong: pakai '+p.d2);
  const pl=[];for(let r=8;r<=47;r++){const n=txt(val(R(sw,r,1)));if(n)pl.push(n)}
  const tm=[];for(let r=8;r<=19;r++){const n=txt(val(R(sw,r,4))),pc=numv(val(R(sw,r,5))),rq=numv(val(R(sw,r,6)));if(!n&&pc==null)continue;tm.push({name:n||('Termin '+(tm.length+1)),pct:pc!=null&&pc>1?pc/100:(pc||0),req:rq||0})}
  if(tm.length)p.termin=tm;p.pel=pl.join(', ')}else W.push('sheet SETUP tidak ada: tanggal, pelaksana, termin default');
 /* pelaksana dari item ikut daftar */
 const PL=splitPel(p.pel);p.secs.forEach(s=>s.items.forEach(it=>splitPel(it.pel).forEach(n=>{if(!PL.some(y=>y.toLowerCase()===n.toLowerCase())&&PL.length<40)PL.push(n)})));p.pel=PL.join(', ');
 for(const s of p.secs)for(const it of s.items)for(const c of it.comps)if(!p.hsd[hk(c.name,c.sat)])p.hsd[hk(c.name,c.sat)]={kat:c.kat,name:c.name,sat:c.sat,harga:null,src:'(tidak ada di HARGA DASAR)'};
 return{p,W,cmp}}
function tplCompare(cmp){const D=[];let nF=0;cmp.forEach(x=>{const c=calc(x.it);if(x.F!=null){nF++;if(Math.abs(x.F-c.rab)>0.5)D.push('baris '+x.r+' '+x.it.name+': harga di file '+fm(x.F)+', hitungan HTML '+fm(c.rab))}});return{D,nF}}
async function tplDownload(){try{say('Membuat template…');await libs();readUI();const b=await makeTemplate();const n=dl(b,'RAB-RAP_'+(P.meta.quo||P.meta.project||'template').replace(/[\\/:*?"<>|]+/g,'_')+'.xlsx',XT);
 say('Template dibuat: '+n+'. Unggah ke Google Drive (buka dengan Google Sheets) atau buka di Excel; isi bersama tim; lalu unduh .xlsx dan klik "Import RAB+RAP".')}catch(e){say('Error template: '+e.message);console.error(e)}}
async function tplImport(file){try{say('Membaca template…');await libs();const r=await importTemplate(file);
 if(!confirm('Import "'+file.name+'"? RAP yang sedang terbuka di halaman ini diganti ('+r.p.secs.reduce((a,s)=>a+s.items.length,0)+' item dari file).')){setCat(P.cat||AHSP_KAT);say('Import dibatalkan.');return}
 P=r.p;autoSchedule(P.secs,(()=>{writeUI();return weeks()})());writeUI();render();const{D,nF}=tplCompare(r.cmp);
 say('Import selesai: '+P.secs.length+' seksi, '+P.secs.reduce((a,s)=>a+s.items.length,0)+' item. '+(nF?(D.length?D.length+' harga beda dengan nilai di file (lihat daftar perhatian)':'Semua '+nF+' harga satuan cocok dengan file.'):'File belum pernah dihitung ulang (tidak ada nilai tersimpan): harga dihitung HTML.')+(r.W.length?' Catatan import: '+r.W.length+'.':'')+' Jadwal otomatis diisi: ubah Start/Finish bila perlu, lalu "Buat Excel".');
 IMPW=r.W.concat(D);renderK()}catch(e){setCat(P&&P.cat||AHSP_KAT);say('Error import: '+e.message);console.error(e)}}
$('tDl').onclick=tplDownload;$('tIm').onclick=()=>{$('tFile').value='';$('tFile').click()};$('tFile').onchange=e=>{const f=e.target.files[0];if(f)tplImport(f)};
