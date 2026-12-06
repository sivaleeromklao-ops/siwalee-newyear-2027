/** Google Apps Script: deploy as Web App with least privilege.
 * Script Properties: SPREADSHEET_ID = spreadsheet ID. Do NOT place private data in a public sheet.
 * Worksheet header row (any order): houseNumber, adults, children, giftExchange, giftCount,
 * updatedAt, confirmed, notes, support. Optional central group: separate row with houseNumber='คนส่วนกลาง'.
 * Public output deliberately excludes names, phone numbers, attendee lists and notes/support.
 * Only confirmed=true rows are eligible. A newer timestamp replaces an older row per household.
 */
const SHEET_NAME='ผู้เข้าร่วมงาน';
function doGet(e) {
  try {
    const id=PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
    if (!id) throw Error('Missing SPREADSHEET_ID');
    const sheet=SpreadsheetApp.openById(id).getSheetByName(SHEET_NAME);
    if (!sheet) throw Error('Sheet not found');
    const values=sheet.getDataRange().getValues();
    if(values.length<2) return json_({source:'Google Sheets',updatedAt:null,households:[],communityAttendees:0});
    const headers=values[0].map(x=>String(x).trim());
    const aliases={houseNumber:['houseNumber','บ้านเลขที่'],adults:['adults','ผู้ใหญ่'],children:['children','เด็ก'],giftExchange:['giftExchange','แลกของขวัญ'],giftCount:['giftCount','จำนวนของขวัญ'],updatedAt:['updatedAt','อัปเดตล่าสุด'],confirmed:['confirmed','ยืนยันแล้ว']};
    const col={};Object.keys(aliases).forEach(k=>col[k]=headers.findIndex(h=>aliases[k].includes(h)));
    if(['houseNumber','adults','children','giftExchange','giftCount','updatedAt','confirmed'].some(k=>col[k]<0))throw Error('Missing required columns');
    const get=(r,k)=>r[col[k]];
    const map={};let central=0;let newest=null;
    values.slice(1).forEach(r=>{
      const confirmed=String(get(r,'confirmed')).trim().toLowerCase();
      if(!['true','yes','1','ยืนยัน'].includes(confirmed))return;
      const house=String(get(r,'houseNumber')).trim();
      const a=Number(get(r,'adults')),c=Number(get(r,'children'));
      const unknown=String(get(r,'adults')).trim()===''&&String(get(r,'children')).trim()==='';
      if(!unknown&&(!Number.isSafeInteger(a)||!Number.isSafeInteger(c)||a<0||c<0||a+c<1))return;
      const rawDate=get(r,'updatedAt');const dt=rawDate instanceof Date?rawDate:new Date(rawDate);
      if(!Number.isFinite(dt.getTime()))return;const iso=dt.toISOString();
      if(!newest||iso>newest)newest=iso;
      if(house==='คนส่วนกลาง'){central=a+c;return}
      if(!/^456\/\d+$/.test(house))return;
      const rawGift=String(get(r,'giftExchange')).trim();
      const gift=rawGift==='ร่วม'||rawGift==='เข้าร่วม'?'เข้าร่วม':rawGift==='ไม่ร่วม'||rawGift==='ไม่เข้าร่วม'?'ไม่เข้าร่วม':'ไม่ได้ระบุ';
      const n=Number(get(r,'giftCount'));
      const giftCount=gift==='เข้าร่วม'&&Number.isSafeInteger(n)&&n>=0?n:null;
      const record={houseNumber:house,adults:unknown?null:a,children:unknown?null:c,giftExchange:gift,giftCount,updatedAt:iso};
      if(!map[house]||iso>=map[house].updatedAt)map[house]=record;
    });
    return json_({source:'Google Sheets (confirmed records)',updatedAt:newest,households:Object.values(map),communityAttendees:central});
  }catch(err){return json_({error:'Data unavailable',households:[]})}
}
function json_(data){return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON)}
