/**
 * MODERN SALON - Google Apps Script backend
 * Deploy as Web App: Execute as Me, access Anyone.
 * Change the default admin PIN in Script Properties before production.
 */
const CFG = {
  SHEETS: {
    SETTINGS: 'Salon_Settings', SERVICES: 'Services', BARBERS: 'Barbers',
    SHIFTS: 'Barber_Shifts', CUSTOMERS: 'Customers', APPOINTMENTS: 'Appointments',
    PAYMENTS: 'Payments', HOLIDAYS: 'Holidays', LOGS: 'Activity_Logs'
  },
  SLOT_STEP_MINUTES: 15,
  DEFAULT_OPEN: '07:00',
  DEFAULT_CLOSE: '22:00',
  SESSION_TTL_SECONDS: 21600
};

const HEADERS = {
  Salon_Settings: ['key','value'],
  Services: ['id','name','category','price','duration','active','createdAt'],
  Barbers: ['id','name','phone','active','createdAt'],
  Barber_Shifts: ['id','barberId','dayOfWeek','startTime','endTime','breakStart','breakEnd','active'],
  Customers: ['id','name','phone','createdAt','lastVisit'],
  Appointments: ['id','customerId','customerName','phone','serviceId','serviceName','price','duration','barberId','barberName','date','time','endTime','status','notes','createdAt','updatedAt','cancelReason'],
  Payments: ['id','bookingId','customerName','amount','method','status','paidAt'],
  Holidays: ['id','date','label','barberId'],
  Activity_Logs: ['id','actor','action','entityId','details','createdAt']
};

function doGet(e) {
  // Health check and simple browser test endpoint.
  return json_({ok:true,data:{service:'Modern Salon API',version:'1.0.0',message:'Use POST JSON requests.'}});
}
function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = String(body.action || '');
    const data = route_(action, body);
    return json_({ok:true,data:data});
  } catch (err) {
    return json_({ok:false,error:err && err.message ? err.message : String(err)});
  }
}
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function route_(action, p) {
  switch(action) {
    case 'publicInit': return publicInit_();
    case 'availability': return availability_(p);
    case 'createBooking': return createBooking_(p);
    case 'adminLogin': return adminLogin_(p);
    case 'adminLogout': return adminLogout_(p);
    case 'dashboard': requireAdmin_(p.token); return dashboard_();
    case 'listAppointments': requireAdmin_(p.token); return listAppointments_(p);
    case 'updateAppointment': requireAdmin_(p.token); return updateAppointment_(p);
    case 'rescheduleAppointment': requireAdmin_(p.token); return rescheduleAppointment_(p);
    case 'listBarbers': requireAdmin_(p.token); return {barbers:readRows_(CFG.SHEETS.BARBERS)};
    case 'listServices': requireAdmin_(p.token); return {services:readRows_(CFG.SHEETS.SERVICES)};
    case 'addBarber': requireAdmin_(p.token); return addBarber_(p);
    case 'addService': requireAdmin_(p.token); return addService_(p);
    case 'paymentReport': requireAdmin_(p.token); return paymentReport_();
    default: throw new Error('Unknown action: ' + action);
  }
}

/** Run this once from Apps Script editor. Creates all tabs and demo services/barbers. */
function setupDatabase() { return setupDatabase_(); }
function setupDatabase_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(HEADERS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) sh.appendRow(HEADERS[name]);
    else {
      const existing = sh.getRange(1,1,1,Math.max(sh.getLastColumn(),1)).getValues()[0];
      if (String(existing[0]) !== HEADERS[name][0]) sh.getRange(1,1,1,HEADERS[name].length).setValues([HEADERS[name]]);
    }
    sh.setFrozenRows(1);
  });
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('ADMIN_PIN')) props.setProperty('ADMIN_PIN','246810');
  if (!props.getProperty('SALON_NAME')) props.setProperty('SALON_NAME','MODERN SALON');
  if (!props.getProperty('SALON_PHONE')) props.setProperty('SALON_PHONE','');
  if (!props.getProperty('TIMEZONE')) props.setProperty('TIMEZONE','Asia/Kolkata');
  if (!props.getProperty('OPEN_TIME')) props.setProperty('OPEN_TIME',CFG.DEFAULT_OPEN);
  if (!props.getProperty('CLOSE_TIME')) props.setProperty('CLOSE_TIME',CFG.DEFAULT_CLOSE);
  if (readRows_(CFG.SHEETS.SERVICES).length === 0) {
    [['Haircut','Hair',200,30],['Haircut + Beard','Combo',300,45],['Beard Trim','Beard',100,15],['Hair Wash','Care',150,20],['Facial','Skin',500,45],['Hair Colour','Colour',700,60]].forEach(x=>append_(CFG.SHEETS.SERVICES,[uid_(),x[0],x[1],x[2],x[3],true,new Date()]));
  }
  if (readRows_(CFG.SHEETS.BARBERS).length === 0) {
    [['Rajesh',''],['Kumar',''],['Suresh','']].forEach(x=>append_(CFG.SHEETS.BARBERS,[uid_(),x[0],x[1],true,new Date()]));
  }
  // Default shift: all seven days; edit Barber_Shifts to match actual roster.
  if (readRows_(CFG.SHEETS.SHIFTS).length === 0) {
    readRows_(CFG.SHEETS.BARBERS).forEach(b=>{
      for(let day=0;day<=6;day++) append_(CFG.SHEETS.SHIFTS,[uid_(),b.id,day,'07:00','22:00','13:00','14:00',true]);
    });
  }
  return {message:'Database setup complete',sheets:Object.keys(HEADERS),adminPinHint:'Default PIN is 246810. Change it in Apps Script > Project Settings > Script Properties.'};
}

function publicInit_() {
  const props=PropertiesService.getScriptProperties();
  return {
    services:readRows_(CFG.SHEETS.SERVICES).filter(x=>truth_(x.active)),
    barbers:readRows_(CFG.SHEETS.BARBERS).filter(x=>truth_(x.active)),
    settings:{name:props.getProperty('SALON_NAME')||'MODERN SALON',phone:props.getProperty('SALON_PHONE')||''}
  };
}
function availability_(p) {
  const date=validDate_(p.date), service=getById_(CFG.SHEETS.SERVICES,p.serviceId);
  if(!service || !truth_(service.active)) throw new Error('Selected service is unavailable.');
  const duration=Number(service.duration)||30;
  const barbers=readRows_(CFG.SHEETS.BARBERS).filter(b=>truth_(b.active) && (p.barberId==='ANY'||!p.barberId||b.id===p.barberId));
  const slots=[];
  const props=PropertiesService.getScriptProperties();
  const open=props.getProperty('OPEN_TIME')||CFG.DEFAULT_OPEN, close=props.getProperty('CLOSE_TIME')||CFG.DEFAULT_CLOSE;
  const start=minutes_(open), end=minutes_(close);
  for(let t=start;t+duration<=end;t+=CFG.SLOT_STEP_MINUTES){
    const time=clock_(t), endTime=clock_(t+duration);
    const eligible=barbers.filter(b=>isBarberAvailable_(b.id,date,time,endTime));
    slots.push({time:time,label:formatTime_(time),available:eligible.length>0,availableBarberIds:eligible.map(b=>b.id)});
  }
  return {slots:slots};
}
function isBarberAvailable_(barberId,date,startTime,endTime,ignoreBookingId) {
  const day=new Date(date+'T12:00:00').getDay();
  const shifts=readRows_(CFG.SHEETS.SHIFTS).filter(s=>s.barberId===barberId && Number(s.dayOfWeek)===day && truth_(s.active));
  if(!shifts.length) return false;
  const inShift=shifts.some(s=>minutes_(startTime)>=minutes_(s.startTime) && minutes_(endTime)<=minutes_(s.endTime) &&
    !(s.breakStart && s.breakEnd && overlaps_(startTime,endTime,s.breakStart,s.breakEnd)));
  if(!inShift) return false;
  if(readRows_(CFG.SHEETS.HOLIDAYS).some(h=>h.date===date && (!h.barberId||h.barberId===barberId))) return false;
  const bookings=readRows_(CFG.SHEETS.APPOINTMENTS).filter(a=>a.barberId===barberId && a.date===date && a.id!==ignoreBookingId && !['CANCELLED','NO_SHOW'].includes(String(a.status).toUpperCase()));
  return !bookings.some(a=>overlaps_(startTime,endTime,a.time,a.endTime));
}
function createBooking_(p) {
  const lock=LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const date=validDate_(p.date), service=getById_(CFG.SHEETS.SERVICES,p.serviceId);
    if(!service || !truth_(service.active)) throw new Error('Service not found.');
    const name=String(p.name||'').trim(), phone=String(p.phone||'').replace(/\D/g,'');
    if(name.length<2) throw new Error('Please enter your name.');
    if(!/^[6-9]\d{9}$/.test(phone)) throw new Error('Enter a valid 10-digit Indian mobile number.');
    const start=String(p.time||'');if(!/^\d{2}:\d{2}$/.test(start))throw new Error('Invalid time slot.');
    const end=clock_(minutes_(start)+Number(service.duration));
    const barbers=readRows_(CFG.SHEETS.BARBERS).filter(b=>truth_(b.active) && (p.barberId==='ANY'||!p.barberId||b.id===p.barberId));
    const available=barbers.filter(b=>isBarberAvailable_(b.id,date,start,end));
    if(!available.length) throw new Error('Sorry, this time slot has just been booked. Please choose another slot.');
    // Simple least-booked allocation, then stable name order.
    const todays=readRows_(CFG.SHEETS.APPOINTMENTS).filter(a=>a.date===date && !['CANCELLED','NO_SHOW'].includes(String(a.status).toUpperCase()));
    available.sort((a,b)=>todays.filter(x=>x.barberId===a.id).length-todays.filter(x=>x.barberId===b.id).length || a.name.localeCompare(b.name));
    const barber=available[0];
    let customer=readRows_(CFG.SHEETS.CUSTOMERS).find(c=>c.phone===phone);
    if(!customer){customer={id:uid_(),name:name,phone:phone,createdAt:new Date(),lastVisit:''};append_(CFG.SHEETS.CUSTOMERS,[customer.id,name,phone,customer.createdAt,'']);}
    const id='MS-'+Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyMMdd')+'-'+String(new Date().getTime()).slice(-6);
    append_(CFG.SHEETS.APPOINTMENTS,[id,customer.id,name,phone,service.id,service.name,Number(service.price),Number(service.duration),barber.id,barber.name,date,start,end,'CONFIRMED',String(p.notes||''),new Date(),new Date(),'']);
    log_('CUSTOMER','CREATE_BOOKING',id,{barber:barber.name,date:date,time:start});
    return {bookingId:id,barberName:barber.name,serviceName:service.name,date:date,time:formatTime_(start),whatsappNumber:PropertiesService.getScriptProperties().getProperty('SALON_PHONE')||''};
  } finally {lock.releaseLock();}
}
function adminLogin_(p) {
  const expected=PropertiesService.getScriptProperties().getProperty('ADMIN_PIN')||'246810';
  if(String(p.pin||'')!==expected) throw new Error('Incorrect admin PIN.');
  const token=Utilities.getUuid()+Utilities.getUuid();
  CacheService.getScriptCache().put('admin:'+token,'1',CFG.SESSION_TTL_SECONDS);
  return {token:token,expiresIn:CFG.SESSION_TTL_SECONDS};
}
function requireAdmin_(token) {
  if(!token || CacheService.getScriptCache().get('admin:'+token)!=='1') throw new Error('Admin session expired. Please sign in again.');
}
function adminLogout_(p) {if(p.token)CacheService.getScriptCache().remove('admin:'+p.token);return {message:'Signed out'};}
function dashboard_() {
  const today=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyy-MM-dd');
  const a=readRows_(CFG.SHEETS.APPOINTMENTS).filter(x=>x.date===today);
  const payments=readRows_(CFG.SHEETS.PAYMENTS).filter(x=>String(x.paidAt).slice(0,10)===today && String(x.status).toUpperCase()==='PAID');
  return {todayCount:a.length,pendingCount:a.filter(x=>['PENDING','CONFIRMED'].includes(String(x.status).toUpperCase())).length,completedCount:a.filter(x=>String(x.status).toUpperCase()==='COMPLETED').length,todayRevenue:payments.reduce((s,x)=>s+Number(x.amount||0),0)};
}
function listAppointments_(p) {
  const from=p.dateFrom||'0000-00-00',to=p.dateTo||'9999-99-99';
  const a=readRows_(CFG.SHEETS.APPOINTMENTS).filter(x=>x.date>=from&&x.date<=to).sort((x,y)=>(x.date+x.time).localeCompare(y.date+y.time));
  return {appointments:a};
}
function updateAppointment_(p) {
  const sh=sheet_(CFG.SHEETS.APPOINTMENTS), rows=readRows_(CFG.SHEETS.APPOINTMENTS), a=rows.find(x=>x.id===p.bookingId);
  if(!a)throw new Error('Appointment not found.');
  const status=String(p.status||'').toUpperCase();
  if(!['CONFIRMED','CANCELLED','COMPLETED','NO_SHOW'].includes(status))throw new Error('Invalid status.');
  updateById_(CFG.SHEETS.APPOINTMENTS,a.id,{status:status,updatedAt:new Date(),cancelReason:status==='CANCELLED'?'Cancelled by admin':''});
  if(status==='COMPLETED'){
    const method=String(p.paymentMethod||'UPI').toUpperCase();
    if(!['CASH','UPI','ONLINE'].includes(method))throw new Error('Payment method must be CASH, UPI or ONLINE.');
    const exists=readRows_(CFG.SHEETS.PAYMENTS).some(x=>x.bookingId===a.id);
    if(!exists)append_(CFG.SHEETS.PAYMENTS,[uid_(),a.id,a.customerName,Number(a.price),method,'PAID',new Date()]);
    updateById_(CFG.SHEETS.CUSTOMERS,a.customerId,{lastVisit:a.date});
  }
  log_('ADMIN','UPDATE_APPOINTMENT',a.id,{status:status});
  return {message:'Appointment updated'};
}
function rescheduleAppointment_(p) {
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const a=readRows_(CFG.SHEETS.APPOINTMENTS).find(x=>x.id===p.bookingId);
    if(!a)throw new Error('Appointment not found.');
    if(['CANCELLED','COMPLETED','NO_SHOW'].includes(String(a.status).toUpperCase()))throw new Error('This appointment cannot be rescheduled.');
    const date=validDate_(p.date),time=String(p.time||''),barbers=readRows_(CFG.SHEETS.BARBERS).filter(b=>truth_(b.active)&&(p.barberId==='ANY'||!p.barberId||b.id===p.barberId));
    if(!/^\d{2}:\d{2}$/.test(time))throw new Error('Time must be HH:MM.');
    const end=clock_(minutes_(time)+Number(a.duration));
    const barber=barbers.find(b=>isBarberAvailable_(b.id,date,time,end,a.id));
    if(!barber)throw new Error('No barber is available for this date and time.');
    updateById_(CFG.SHEETS.APPOINTMENTS,a.id,{date:date,time:time,endTime:end,barberId:barber.id,barberName:barber.name,updatedAt:new Date()});
    log_('ADMIN','RESCHEDULE',a.id,{date:date,time:time,barber:barber.name});
    return {message:'Appointment rescheduled',barberName:barber.name};
  }finally{lock.releaseLock();}
}
function addBarber_(p){const name=String(p.name||'').trim();if(!name)throw new Error('Barber name is required.');const id=uid_();append_(CFG.SHEETS.BARBERS,[id,name,String(p.phone||''),true,new Date()]);for(let d=0;d<=6;d++)append_(CFG.SHEETS.SHIFTS,[uid_(),id,d,'07:00','22:00','13:00','14:00',true]);return {id:id};}
function addService_(p){const name=String(p.name||'').trim(),price=Number(p.price),duration=Number(p.duration);if(!name||price<0||!Number.isFinite(price)||duration<5)throw new Error('Enter valid service details.');const id=uid_();append_(CFG.SHEETS.SERVICES,[id,name,String(p.category||'Grooming'),price,duration,true,new Date()]);return {id:id};}
function paymentReport_(){const p=readRows_(CFG.SHEETS.PAYMENTS).filter(x=>String(x.status).toUpperCase()==='PAID');const sum=m=>p.filter(x=>String(x.method).toUpperCase()===m).reduce((s,x)=>s+Number(x.amount||0),0);return {totalCollected:p.reduce((s,x)=>s+Number(x.amount||0),0),cash:sum('CASH'),upi:sum('UPI'),online:sum('ONLINE')};}

/* Helpers */
function ss_(){return SpreadsheetApp.getActiveSpreadsheet();}
function sheet_(name){const sh=ss_().getSheetByName(name);if(!sh)throw new Error('Missing sheet '+name+'. Run setupDatabase first.');return sh;}
function append_(name,row){sheet_(name).appendRow(row);}
function readRows_(name){const sh=sheet_(name),v=sh.getDataRange().getValues();if(v.length<2)return [];const h=v[0];return v.slice(1).filter(r=>r.some(c=>c!==''&&c!==null)).map(r=>{const o={};h.forEach((k,i)=>o[k]=r[i] instanceof Date?Utilities.formatDate(r[i],Session.getScriptTimeZone(),'yyyy-MM-dd HH:mm:ss'):r[i]);return o;});}
function getById_(name,id){return readRows_(name).find(x=>x.id===id);}
function updateById_(name,id,fields){const sh=sheet_(name),v=sh.getDataRange().getValues(),h=v[0],idx=h.indexOf('id');for(let r=1;r<v.length;r++){if(String(v[r][idx])===String(id)){Object.keys(fields).forEach(k=>{const c=h.indexOf(k);if(c>=0)sh.getRange(r+1,c+1).setValue(fields[k]);});return true;}}throw new Error('Record not found: '+id);}
function uid_(){return Utilities.getUuid();}
function truth_(v){return v===true||String(v).toLowerCase()==='true'||String(v)==='1';}
function validDate_(s){s=String(s||'');if(!/^\d{4}-\d{2}-\d{2}$/.test(s))throw new Error('Date must be YYYY-MM-DD.');const d=new Date(s+'T12:00:00');if(isNaN(d.getTime()))throw new Error('Invalid date.');const today=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyy-MM-dd');if(s<today)throw new Error('Past dates cannot be booked.');return s;}
function minutes_(t){const a=String(t||'').split(':').map(Number);if(a.length!==2||!Number.isFinite(a[0])||!Number.isFinite(a[1]))throw new Error('Invalid time.');return a[0]*60+a[1];}
function clock_(m){return String(Math.floor(m/60)%24).padStart(2,'0')+':'+String(m%60).padStart(2,'0');}
function overlaps_(a1,a2,b1,b2){return minutes_(a1)<minutes_(b2)&&minutes_(b1)<minutes_(a2);}
function formatTime_(t){const m=minutes_(t),h=Math.floor(m/60),mm=m%60;return (h%12||12)+':'+String(mm).padStart(2,'0')+(h<12?' AM':' PM');}
function log_(actor,action,id,details){append_(CFG.SHEETS.LOGS,[uid_(),actor,action,id,JSON.stringify(details||{}),new Date()]);}
