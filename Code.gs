const PR=PropertiesService.getScriptProperties();
function doGet(e){const a=e.parameter.p==='admin';return HtmlService.createHtmlOutputFromFile(a?'Admin':'Index').setTitle(a?'หลังร้าน':'AURORA Phone Select').addMetaTag('viewport','width=device-width, initial-scale=1')}
function sh_(n){return SpreadsheetApp.openById(PR.getProperty('SS')).getSheetByName(n)}
// รันฟังก์ชันนี้ครั้งเดียว แล้วดูรหัสหลังร้านในบันทึกการทำงาน
function setup(){
 if(PR.getProperty('SS'))return;
 const ss=SpreadsheetApp.create('หลังร้าน - ออเดอร์');
 ss.getSheets()[0].setName('Orders').appendRow(['เลขออเดอร์','เวลา','สินค้า','ราคา','ชื่อ','บ้านเลขที่','หมู่','ตำบล','อำเภอ','จังหวัด','รหัสไปรษณีย์','โทร','สลิป','สถานะ','เลขพัสดุ']);
 const p=ss.insertSheet('Products');p.appendRow(['id','ชื่อ','รายละเอียด','ราคา','รูป','พร้อมขาย']);
 [['iPhone 15','128GB, Pink',24900],['iPhone 15 Pro','256GB, Titanium',34900],['iPhone 16','128GB, Blue',29900],['iPhone 16 Pro','256GB, Desert Titanium',39900]].forEach((x,i)=>p.appendRow([i+1,x[0],x[1],x[2],'',true]));
 ss.insertSheet('Settings').getRange('A1:B4').setValues([['bank',''],['acc',''],['owner',''],['qr','']]);
 PR.setProperties({SS:ss.getId(),DIR:DriveApp.createFolder('สลิปลูกค้า').getId(),PW:Utilities.getUuid().slice(0,12)});
 Logger.log('รหัสหลังร้าน: '+PR.getProperty('PW'));
}
function products_(){return sh_('Products').getDataRange().getValues().slice(1).map(r=>({id:r[0],name:r[1],info:r[2],price:Number(r[3]),img:r[4],on:r[5]===true}))}
function settings_(){return Object.fromEntries(sh_('Settings').getDataRange().getValues().map(r=>[r[0],String(r[1])]))}
function getShop(){return{products:products_().filter(p=>p.on),pay:settings_()}}
function safe_(v){return "'"+String(v||'').slice(0,200)}
function placeOrder(d){
 const p=products_().find(x=>x.id===d.id&&x.on);if(!p)throw new Error('สินค้านี้หมดแล้ว');
 if(!/^data:image\/jpeg;base64,/.test(d.slip)||d.slip.length>3e6)throw new Error('กรุณาแนบรูปสลิป');
 const no='A'+Date.now();
 const f=DriveApp.getFolderById(PR.getProperty('DIR')).createFile(Utilities.newBlob(Utilities.base64Decode(d.slip.split(',')[1]),'image/jpeg',no+'.jpg'));
 sh_('Orders').appendRow([no,new Date(),p.name+' '+p.info,p.price].concat(['a','h','mo','t','am','pv','z','b'].map(k=>safe_(d[k])),[f.getUrl(),'รอตรวจสลิป','']));
 MailApp.sendEmail(Session.getEffectiveUser().getEmail(),'ออเดอร์ใหม่ '+no,p.name+' '+p.price+' บาท\nสลิป: '+f.getUrl());
 return no;
}
function auth_(pw){if(pw!==PR.getProperty('PW'))throw new Error('รหัสไม่ถูกต้อง')}
function adminData(pw){auth_(pw);return{orders:sh_('Orders').getDataRange().getDisplayValues().slice(1).reverse(),products:products_(),pay:settings_()}}
function setOrder(pw,no,status,track){auth_(pw);const s=sh_('Orders'),i=s.getDataRange().getValues().findIndex(r=>r[0]===no);if(i>0)s.getRange(i+1,14,1,2).setValues([[status,safe_(track)]])}
function saveProduct(pw,p){auth_(pw);const s=sh_('Products'),v=s.getDataRange().getValues();let i=v.findIndex(r=>r[0]===p.id);
 const id=i>0?p.id:Math.max(0,...v.slice(1).map(r=>r[0]))+1;if(i<0)i=v.length;
 s.getRange(i+1,1,1,6).setValues([[id,p.name,p.info,Number(p.price),p.img||'',!!p.on]])}
function savePay(pw,d){auth_(pw);sh_('Settings').getRange('B1:B4').setNumberFormat('@').setValues([[d.bank],[d.acc],[d.owner],[d.qr]])}
