// Pasang di sheet tracking: Extensions > Apps Script > Deploy > Web app (Execute as: Me, Access: Anyone)
const TRACK='1Lv-CYMnE-wv8VB8DyaGlFmdL-Q5h2HAxZy_84wNuORA', KODE='SX-YWII-01', DEF=30; // target awal; diubah lewat dashboard Organizer
const target=()=>+PropertiesService.getScriptProperties().getProperty('TARGET')||DEF;
const today=()=>Utilities.formatDate(new Date(),'Asia/Jakarta','yyyy-MM-dd');
const BAYAR=''; // contoh: 'Transfer ke BANK 123 a.n. NAMA'
function privat(){ // kontak disimpan di spreadsheet TERPISAH, bukan di tracking anonim
  const p=PropertiesService.getScriptProperties(); let id=p.getProperty('PRIV');
  if(!id){const n=SpreadsheetApp.create('SxPerience - Kontak (PRIVAT)');id=n.getId();p.setProperty('PRIV',id);
    n.getSheets()[0].appendRow(['ID','Waktu','Nama','Email','WhatsApp','Jalur','Domisili','Kebutuhan','Donasi','Keterangan','Izin foto','Status']);}
  return SpreadsheetApp.openById(id).getSheets()[0];
}
const safe=v=>{v=String(v==null?'':v).slice(0,200);return /^[=+\-@]/.test(v)?"'"+v:v};
const json=o=>ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const rows=()=>privat().getDataRange().getValues().slice(1);
function doGet(e){
  const d=rows().filter(r=>r[11]==='Terkonfirmasi'), id=e.parameter.id;
  if(id){const r=rows().find(r=>r[0]===id);return json({status:r?r[11]:null});}
  return json({target:target(),volunteers:d.filter(r=>r[5]==='onsite').length,pledges:d.filter(r=>r[8]!=='none').length});
}
function doPost(e){
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try{
    const r=JSON.parse(e.postData.contents), don=r.path==='donasi';
    if(r.action)return admin(r);
    if(!r.name||!/^\S+@\S+\.\S+$/.test(r.email))return json({ok:false,error:'Data tidak lengkap.'});
    if(today()<'2026-12-27'||today()>(don?'2027-01-17':'2027-01-10'))return json({ok:false,error:'Pendaftaran jalur ini belum dibuka atau sudah ditutup.'});
    const d=rows().filter(x=>x[11]==='Terkonfirmasi');
    if(d.some(x=>x[3]===r.email&&x[5]===r.path))return json({ok:false,error:'Email ini sudah terdaftar.'});
    if(!don&&d.filter(x=>x[5]==='onsite').length>=target())return json({ok:false,error:'Kuota volunteer sudah penuh.'});
    const ss=SpreadsheetApp.openById(TRACK), rel=ss.getSheetByName('Data Relawan'), dn=ss.getSheetByName('Donasi & Pledge');
    if(!rel||!dn)return json({ok:false,error:'Tab tracking tidak ditemukan.'});
    const id='SXP-'+Utilities.getUuid().slice(0,6).toUpperCase();
    privat().appendRow([id,new Date(),r.name,r.email,"'"+r.phone,r.path,r.area,r.acc,r.pledge,r.pdesc,r.photo?'Ya':'Tidak','Terkonfirmasi'].map((v,i)=>i===1||i===4?v:safe(v)));
    rel.appendRow([id,'REL-'+id.slice(4),KODE,safe(r.area),don?'Pendukung Donasi':'Relawan Hadir di Lokasi',don?'Tanpa Sesi (Donasi)':'Sesi Penuh (07.50-13.00)','Terkonfirmasi',don?'Donasi Saja':'',don?'Tidak Perlu':'Belum Briefing',safe(r.acc||'Tidak Ada'),'-','']);
    if(r.pledge!=='none')dn.appendRow(['DON-'+id.slice(4),KODE,id,don?'Donasi Jarak Jauh':'Relawan Hadir',r.pledge==='uang'?'Uang Tunai':'Barang Preloved',safe(r.pdesc),'','','Baru Komitmen',0,'-','Yayasan YWII']);
    let email='sent';
    try{MailApp.sendEmail(r.email,'Pendaftaran SxPerience: '+id,'Halo '+r.name+',\n\nPendaftaran SxPerience kamu sudah tercatat.\nID: '+id+'\nJalur: '+(don?'Donasi':'Volunteer di lokasi')+'\nAcara: Minggu, 17 Januari 2027, YWII Depok'+(don?'':'\nKedatangan: 07.50 WIB\nBiaya: Rp35.000 (sementara)')+(r.pledge!=='none'?'\n\nDonasi diserahkan langsung kepada Yayasan YWII, paling lambat 17 Januari 2027.':'')+(!don?'\n\nBiaya volunteer (paling lambat 10 Januari, tulis ID di berita transfer): '+(BAYAR||'info rekening menyusul dari panitia.'):'')+'\n\nPanitia akan menghubungimu lewat WhatsApp atau email.\nStudentsxCEOs Jakarta');}catch(x){email='pending';}
    privat().getRange(privat().getLastRow(),14).setValue(email);
    return json({ok:true,id:id,email:email});
  }finally{lock.releaseLock();}
}
// Kata sandi disimpan di Project Settings > Script properties: PASS_org, PASS_anr, PASS_fin
function admin(q){
  const pw=PropertiesService.getScriptProperties().getProperty('PASS_'+q.role);
  if(!pw||q.pw!==pw)return json({ok:false,error:'Kata sandi salah atau belum diatur.'});
  const s=privat(), i=rows().findIndex(x=>x[0]===q.id), ss=SpreadsheetApp.openById(TRACK);
  const each=(tab,col,fn)=>{const t=ss.getSheetByName(tab),v=t.getDataRange().getValues();for(let n=v.length-1;n>=0;n--)if(v[n][col]===q.id)fn(t,n+1);};
  if(q.action==='target'){const n=+q.value;if(q.role!=='org'||!Number.isInteger(n)||n<1||n>500)return json({ok:false,error:'Tidak diizinkan.'});PropertiesService.getScriptProperties().setProperty('TARGET',String(n));}
  else if(q.action!=='list'){
    if(q.role!=='org'||i<0)return json({ok:false,error:'Tidak diizinkan.'});
    if(q.action==='delete'){s.deleteRow(i+2);each('Data Relawan',0,(t,n)=>t.deleteRow(n));each('Donasi & Pledge',2,(t,n)=>t.deleteRow(n));}
    if(q.action==='cancel'){s.getRange(i+2,12).setValue('Dibatalkan');each('Data Relawan',0,(t,n)=>t.getRange(n,7).setValue('Dibatalkan'));}
    if(q.action==='attend'){const v=['Hadir','Tidak hadir'].includes(q.value)?q.value:'-';s.getRange(i+2,13).setValue(v);each('Data Relawan',0,(t,n)=>t.getRange(n,8).setValue(v));}
  }
  const o=q.role==='org';
  return json({ok:true,target:target(),regs:rows().filter(x=>x[0]).map(x=>({id:x[0],name:o?String(x[2]):'',email:o?String(x[3]):'',phone:o?String(x[4]):'',path:x[5],shift:x[5]==='donasi'?'-':'S1',area:x[6],acc:q.role==='fin'?'':x[7],pledge:x[8],pdesc:String(x[9]),status:x[11]==='Terkonfirmasi'?'confirmed':'cancelled',att:x[12]||'-',email_st:x[13]||'sent'}))});
}
