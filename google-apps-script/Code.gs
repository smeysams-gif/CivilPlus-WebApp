/**
 * CivilPlus Telegram Mini App backend
 * Serverless deployment: Google Apps Script + Google Sheets + Google Drive.
 * Never place the Telegram bot token in client-side HTML.
 */

const CP = {
  DB_NAME: 'CivilPlus CRM',
  UPLOAD_FOLDER: 'CivilPlus Project Files',
  MAX_FILE_BYTES: 8 * 1024 * 1024,
  MAX_FILES: 5,
  SHEETS: {
    Users: ['id','telegramId','username','firstName','lastName','phone','province','city','customerType','createdAt','updatedAt'],
    Orders: ['id','telegramId','projectName','province','city','projectType','area','floors','description','status','quoteAmount','depositRequired','paidAmount','balance','progress','startDate','endDate','controlApproved','createdAt','updatedAt'],
    Files: ['id','orderId','telegramId','fileName','mimeType','driveFileId','driveUrl','category','createdAt'],
    Payments: ['id','orderId','telegramId','amount','method','proofFileId','proofUrl','status','adminNote','submittedAt','reviewedAt'],
    Installments: ['id','orderId','telegramId','title','amount','dueDate','status','reminderSentFor','createdAt'],
    Messages: ['id','orderId','telegramId','senderRole','senderId','message','createdAt','readAt'],
    Products: ['id','name','description','percent','status','updatedAt'],
    Audit: ['id','actorId','action','targetId','details','createdAt']
  }
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('CivilPlus | پنل مشتریان')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function setupCivilPlus() {
  assertOwnerExecution_();
  const props = PropertiesService.getScriptProperties();
  const effectiveEmail = String(Session.getEffectiveUser().getEmail() || '').trim().toLowerCase();
  if (effectiveEmail && !props.getProperty('OWNER_EMAIL')) {
    props.setProperty('OWNER_EMAIL', effectiveEmail);
  }
  let dbId = props.getProperty('DB_ID');
  let ss;
  if (dbId) {
    ss = SpreadsheetApp.openById(dbId);
  } else {
    ss = SpreadsheetApp.create(CP.DB_NAME);
    dbId = ss.getId();
    props.setProperty('DB_ID', dbId);
  }

  Object.keys(CP.SHEETS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.appendRow(CP.SHEETS[name]);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, CP.SHEETS[name].length)
        .setBackground('#282116').setFontColor('#f5d789').setFontWeight('bold');
    }
  });

  let folderId = props.getProperty('UPLOAD_FOLDER_ID');
  if (!folderId) {
    const folder = DriveApp.createFolder(CP.UPLOAD_FOLDER);
    folderId = folder.getId();
    props.setProperty('UPLOAD_FOLDER_ID', folderId);
  }

  const products = readRecords_('Products');
  if (!products.length) {
    const defaults = [
      ['p1','نرم‌افزار تهیه و ترسیم نقشه‌های اجرایی','تولید نقشه‌های سازه‌ای از خروجی ETABS',0,'در حال توسعه'],
      ['p2','نرم‌افزار طراحی سازه','تحلیل و طراحی سازه‌های بتنی و فولادی',0,'در حال توسعه'],
      ['p3','نقشه‌کشی فونداسیون','تهیه نقشه‌ها و جزئیات اجرایی فونداسیون',0,'در حال توسعه'],
      ['p4','پلاگین ETABS','ابزارهای تخصصی اتصال و اتوماسیون ETABS',0,'در حال توسعه'],
      ['p5','پلاگین قدرتمند CivilPlus','ارتباط هوشمند ETABS و Tekla Structures',0,'در حال توسعه'],
      ['p6','طراحی سقف‌های خرپایی','طراحی و مستندسازی سقف‌های خرپایی',0,'در حال توسعه'],
      ['p7','سازه‌های فضاکار','طراحی و مدل‌سازی سازه‌های فضاکار',0,'در حال توسعه']
    ];
    defaults.forEach(p => appendRecord_('Products', {
      id:p[0], name:p[1], description:p[2], percent:p[3], status:p[4],
      updatedAt:new Date().toISOString()
    }));
  }

  // Keep the scheduled handler private from google.script.run callers.
  ScriptApp.getProjectTriggers().forEach(t => {
    const handler = t.getHandlerFunction();
    if (handler === 'sendPaymentReminders' || handler === 'sendPaymentReminders_') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('sendPaymentReminders_').timeBased().everyDays(1).atHour(9).create();

  return {
    success: true,
    spreadsheetUrl: ss.getUrl(),
    uploadFolderUrl: DriveApp.getFolderById(folderId).getUrl(),
    note: 'Database and upload folder are ready. Set BOT_TOKEN, ADMIN_TELEGRAM_IDS and WEB_APP_URL in Script Properties.'
  };
}

function getCivilPlusSetupStatus() {
  const p = PropertiesService.getScriptProperties();
  return {
    databaseReady: !!p.getProperty('DB_ID'),
    uploadFolderReady: !!p.getProperty('UPLOAD_FOLDER_ID'),
    botTokenReady: !!p.getProperty('BOT_TOKEN'),
    adminIdsReady: !!p.getProperty('ADMIN_TELEGRAM_IDS'),
    webAppUrlReady: !!p.getProperty('WEB_APP_URL')
  };
}

/**
 * Blocks owner-only maintenance functions when they are invoked by visitors
 * through the public Web App. In the Apps Script editor, active and effective
 * users are the project owner; for an anonymous/public Web App visitor the
 * active user's email is unavailable or differs from the deploying owner.
 */
function assertOwnerExecution_() {
  const props = PropertiesService.getScriptProperties();
  const activeEmail = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  const effectiveEmail = String(Session.getEffectiveUser().getEmail() || '').trim().toLowerCase();
  const ownerEmail = String(props.getProperty('OWNER_EMAIL') || '').trim().toLowerCase();
  if (!activeEmail || !effectiveEmail || activeEmail !== effectiveEmail ||
      (ownerEmail && effectiveEmail !== ownerEmail)) {
    throw new Error('این عملیات فقط توسط مالک پروژه از ویرایشگر Google Apps Script قابل اجراست.');
  }
}

function configureTelegramMenu() {
  assertOwnerExecution_();
  const props = PropertiesService.getScriptProperties();
  const token = props.getProperty('BOT_TOKEN');
  const url = props.getProperty('WEB_APP_URL');
  if (!token || !url) throw new Error('BOT_TOKEN و WEB_APP_URL باید در Script Properties تنظیم شوند.');
  const result = telegramRequest_('setChatMenuButton', {
    menu_button: {
      type: 'web_app',
      text: 'پنل CivilPlus',
      web_app: { url: url }
    }
  });
  return result;
}

function testTelegramConnection() {
  assertOwnerExecution_();
  const token = PropertiesService.getScriptProperties().getProperty('BOT_TOKEN');
  if (!token) throw new Error('BOT_TOKEN در Script Properties تنظیم نشده است.');
  return telegramRequest_('getMe', {});
}

/** Public client APIs. Every data operation requires verified Telegram initData. */
function apiBootstrap(initData) {
  const auth = authenticate_(initData);
  const user = findRecord_('Users', 'telegramId', String(auth.user.id));
  const orders = readRecords_('Orders').filter(r => String(r.telegramId) === String(auth.user.id));
  const products = readRecords_('Products');
  const payments = readRecords_('Payments').filter(r => String(r.telegramId) === String(auth.user.id));
  const installments = readRecords_('Installments').filter(r => String(r.telegramId) === String(auth.user.id));
  const messages = readRecords_('Messages').filter(r => String(r.telegramId) === String(auth.user.id));
  const result = {
    success: true,
    telegramUser: {
      id: String(auth.user.id),
      username: auth.user.username || '',
      firstName: auth.user.first_name || '',
      lastName: auth.user.last_name || ''
    },
    isAdmin: isAdmin_(auth.user.id),
    profile: user || null,
    orders: orders,
    products: products,
    payments: payments,
    installments: installments,
    messages: messages
  };
  if (result.isAdmin) {
    result.admin = {
      users: readRecords_('Users'),
      orders: readRecords_('Orders'),
      payments: readRecords_('Payments'),
      installments: readRecords_('Installments'),
      messages: readRecords_('Messages'),
      stats: dashboardStats_()
    };
  }
  return result;
}

function apiRegister(initData, profile) {
  const auth = authenticate_(initData);
  profile = profile || {};
  const required = ['firstName','lastName','phone','province','city','customerType'];
  required.forEach(k => {
    if (!String(profile[k] || '').trim()) throw new Error('همه فیلدهای ضروری ثبت‌نام را تکمیل کنید.');
  });
  const phone = String(profile.phone).replace(/[^\d+]/g, '');
  if (!/^(\+98|0098|0)?9\d{9}$/.test(phone)) throw new Error('شماره تلفن همراه معتبر نیست.');
  const id = String(auth.user.id);
  const existing = findRecord_('Users', 'telegramId', id);
  const record = {
    id: existing ? existing.id : Utilities.getUuid(),
    telegramId: id,
    username: auth.user.username || '',
    firstName: clean_(profile.firstName, 80),
    lastName: clean_(profile.lastName, 100),
    phone: phone,
    province: clean_(profile.province, 80),
    city: clean_(profile.city, 80),
    customerType: clean_(profile.customerType, 30),
    createdAt: existing ? existing.createdAt : new Date().toISOString(),
    updatedAt: new Date().toISOString()
  };
  if (existing) updateRecord_('Users', record.id, record);
  else appendRecord_('Users', record);
  audit_(id, 'register_or_update_profile', record.id, '');
  return { success: true, profile: record };
}

function apiCreateOrder(initData, payload) {
  const auth = authenticate_(initData);
  const userId = String(auth.user.id);
  const profile = findRecord_('Users', 'telegramId', userId);
  if (!profile) throw new Error('ابتدا ثبت‌نام و تکمیل اطلاعات حساب را انجام دهید.');
  payload = payload || {};
  if (!String(payload.projectName || '').trim()) throw new Error('نام پروژه الزامی است.');
  if (!String(payload.projectType || '').trim()) throw new Error('نوع خدمات را انتخاب کنید.');
  const area = payload.area === undefined || payload.area === '' ? 0 : Number(payload.area);
  if (!isFinite(area) || area < 0 || area > 100000000) throw new Error('متراژ پروژه معتبر نیست.');
  const id = Utilities.getUuid();
  const now = new Date().toISOString();
  const record = {
    id:id, telegramId:userId,
    projectName:clean_(payload.projectName, 150),
    province:clean_(payload.province || profile.province, 80),
    city:clean_(payload.city || profile.city, 80),
    projectType:clean_(payload.projectType, 80),
    area:area,
    floors:clean_(payload.floors || '', 30),
    description:clean_(payload.description || '', 3000),
    status:'در انتظار بررسی مدیریت',
    quoteAmount:0, depositRequired:0, paidAmount:0, balance:0,
    progress:0, startDate:'', endDate:'', controlApproved:false,
    createdAt:now, updatedAt:now
  };
  const files = saveUploads_(payload.files || [], id, userId, 'project');
  appendRecord_('Orders', record);
  notifyAdmins_('🆕 سفارش طراحی جدید\nپروژه: '+record.projectName+'\nمشتری: '+profile.firstName+' '+profile.lastName+'\nشناسه سفارش: '+id);
  audit_(userId, 'create_order', id, record.projectName);
  return { success:true, order:record, files:files };
}
function apiSubmitPayment(initData, payload) {
  const auth = authenticate_(initData);
  payload = payload || {};
  const order = findRecord_('Orders', 'id', String(payload.orderId || ''));
  if (!order || String(order.telegramId) !== String(auth.user.id)) throw new Error('پروژه معتبر نیست.');
  const amount = Number(payload.amount || 0);
  if (!(amount > 0)) throw new Error('مبلغ پرداختی معتبر نیست.');
  const files = saveUploads_(payload.files || [], order.id, String(auth.user.id), 'payment');
  if (!files.length) throw new Error('تصویر یا فایل فیش واریزی را بارگذاری کنید.');
  const now = new Date().toISOString();
  const payment = {
    id:Utilities.getUuid(), orderId:order.id, telegramId:String(auth.user.id),
    amount:amount, method:clean_(payload.method || 'واریز بانکی',50),
    proofFileId:files[0].driveFileId, proofUrl:files[0].driveUrl,
    status:'در انتظار تأیید', adminNote:'', submittedAt:now, reviewedAt:''
  };
  appendRecord_('Payments', payment);
  notifyAdmins_('💳 فیش پرداخت جدید\nپروژه: '+order.projectName+'\nمبلغ: '+formatMoney_(amount)+'\nشناسه سفارش: '+order.id);
  audit_(String(auth.user.id), 'submit_payment', payment.id, String(amount));
  return {success:true, payment:payment};
}

function apiSendMessage(initData, payload) {
  const auth = authenticate_(initData);
  payload = payload || {};
  const message = clean_(payload.message || '', 3000);
  if (!message) throw new Error('متن پیام خالی است.');
  let orderId = String(payload.orderId || '');
  let targetId = String(auth.user.id);
  let role = 'customer';
  if (isAdmin_(auth.user.id)) {
    role = 'admin';
    targetId = String(payload.telegramId || '');
    if (!targetId) throw new Error('مشتری پیام مشخص نشده است.');
    if (!findRecord_('Users', 'telegramId', targetId)) {
      throw new Error('مشتری با این شناسه تلگرام در سامانه ثبت نشده است.');
    }
  } else if (orderId) {
    const order = findRecord_('Orders', 'id', orderId);
    if (!order || String(order.telegramId) !== String(auth.user.id)) {
      throw new Error('این پروژه متعلق به حساب شما نیست.');
    }
  }
  const record = {
    id:Utilities.getUuid(), orderId:orderId, telegramId:targetId,
    senderRole:role, senderId:String(auth.user.id),
    message:message, createdAt:new Date().toISOString(), readAt:''
  };
  appendRecord_('Messages', record);
  if (role === 'customer') {
    notifyAdmins_('💬 پیام جدید مشتری\nشناسه تلگرام: '+targetId+'\n'+message);
  } else {
    sendTelegramMessage_(targetId, '💬 پیام جدید از مدیریت CivilPlus:\n'+message);
  }
  audit_(String(auth.user.id), 'send_message', record.id, role);
  return {success:true, message:record};
}
function apiAdminUpdateOrder(initData, payload) {
  const auth = authenticate_(initData);
  requireAdmin_(auth.user.id);
  payload = payload || {};
  const order = findRecord_('Orders', 'id', String(payload.orderId || ''));
  if (!order) throw new Error('سفارش پیدا نشد.');
  const changes = {updatedAt:new Date().toISOString()};
  ['status','startDate','endDate'].forEach(k => {
    if (payload[k] !== undefined) changes[k] = clean_(payload[k], 120);
  });
  if (payload.progress !== undefined) {
    const n = Number(payload.progress);
    if (n < 0 || n > 100 || !isFinite(n)) throw new Error('درصد پیشرفت باید بین صفر تا صد باشد.');
    changes.progress = n;
  }
  ['quoteAmount','depositRequired'].forEach(k => {
    if (payload[k] !== undefined) {
      const n = Number(payload[k]);
      if (n < 0 || !isFinite(n)) throw new Error('مبلغ واردشده معتبر نیست.');
      changes[k] = n;
    }
  });
  if (payload.controlApproved !== undefined) changes.controlApproved = !!payload.controlApproved;
  const paid = Number(order.paidAmount || 0);
  const quote = changes.quoteAmount !== undefined ? changes.quoteAmount : Number(order.quoteAmount || 0);
  changes.balance = Math.max(0, quote - paid);
  updateRecord_('Orders', order.id, changes);
  const updated = findRecord_('Orders', 'id', order.id);
  if (payload.notifyCustomer !== false) {
    sendTelegramMessage_(order.telegramId,
      '📋 به‌روزرسانی پروژه «'+order.projectName+'»\nوضعیت: '+updated.status+
      '\nپیشرفت فیزیکی: '+updated.progress+'٪'+
      (updated.startDate ? '\nشروع: '+updated.startDate : '')+
      (updated.endDate ? '\nپایان: '+updated.endDate : '')+
      (updated.controlApproved ? '\n✅ کنترل نقشه تأیید شده است.' : ''));
  }
  audit_(String(auth.user.id), 'update_order', order.id, JSON.stringify(changes));
  return {success:true, order:updated};
}

function apiAdminReviewPayment(initData, payload) {
  const auth = authenticate_(initData);
  requireAdmin_(auth.user.id);
  payload = payload || {};
  const approved = !!payload.approved;
  const now = new Date().toISOString();
  let payment, order;

  // Serialize payment review so simultaneous admin clicks cannot credit a receipt twice.
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    payment = findRecord_('Payments', 'id', String(payload.paymentId || ''));
    if (!payment) throw new Error('پرداخت پیدا نشد.');
    if (payment.status !== 'در انتظار تأیید') throw new Error('این پرداخت قبلاً بررسی شده است.');
    updateRecord_('Payments', payment.id, {
      status:approved ? 'تأیید شد' : 'رد شد',
      adminNote:clean_(payload.adminNote || '',500),
      reviewedAt:now
    });
    order = findRecord_('Orders', 'id', payment.orderId);
    if (approved && order) {
      const paid = Number(order.paidAmount || 0) + Number(payment.amount || 0);
      const quote = Number(order.quoteAmount || 0);
      updateRecord_('Orders', order.id, {
        paidAmount:paid, balance:Math.max(0, quote-paid), updatedAt:now
      });
    }
  } finally {
    lock.releaseLock();
  }

  const message = approved
    ? '✅ پرداخت شما به مبلغ '+formatMoney_(payment.amount)+' برای پروژه تأیید شد.'
    : '⚠️ پرداخت شما نیاز به بررسی مجدد دارد.\nتوضیح مدیریت: '+clean_(payload.adminNote || 'لطفاً با پشتیبانی تماس بگیرید.',500);
  sendTelegramMessage_(payment.telegramId, message);
  audit_(String(auth.user.id), approved ? 'approve_payment' : 'reject_payment', payment.id, '');
  return {success:true};
}
function apiAdminAddInstallment(initData, payload) {
  const auth = authenticate_(initData);
  requireAdmin_(auth.user.id);
  payload = payload || {};
  const order = findRecord_('Orders', 'id', String(payload.orderId || ''));
  if (!order) throw new Error('پروژه پیدا نشد.');
  const amount = Number(payload.amount || 0);
  const dueDate = String(payload.dueDate || '');
  if (!(amount > 0) || !isFinite(amount) || !/^\d{4}-\d{2}-\d{2}$/.test(dueDate)) {
    throw new Error('مبلغ معتبر و تاریخ سررسید الزامی است.');
  }
  const parsedDate = new Date(dueDate + 'T00:00:00Z');
  if (isNaN(parsedDate.getTime()) || parsedDate.toISOString().slice(0,10) !== dueDate) {
    throw new Error('تاریخ سررسید معتبر نیست.');
  }
  const record = {
    id:Utilities.getUuid(), orderId:order.id, telegramId:order.telegramId,
    title:clean_(payload.title || 'قسط',80), amount:amount,
    dueDate:dueDate, status:'پرداخت‌نشده',
    reminderSentFor:'', createdAt:new Date().toISOString()
  };
  appendRecord_('Installments', record);
  sendTelegramMessage_(order.telegramId, '📅 قسط جدید برای پروژه «'+order.projectName+'» ثبت شد.\nمبلغ: '+formatMoney_(amount)+'\nسررسید: '+record.dueDate);
  audit_(String(auth.user.id), 'add_installment', record.id, order.id);
  return {success:true, installment:record};
}
function apiAdminUpdateProduct(initData, payload) {
  const auth = authenticate_(initData);
  requireAdmin_(auth.user.id);
  payload = payload || {};
  const product = findRecord_('Products', 'id', String(payload.productId || ''));
  if (!product) throw new Error('محصول پیدا نشد.');
  const percent = Number(payload.percent);
  if (!isFinite(percent) || percent < 0 || percent > 100) throw new Error('درصد باید بین صفر تا صد باشد.');
  const changes = {
    percent:percent,
    status:clean_(payload.status || product.status,80),
    updatedAt:new Date().toISOString()
  };
  updateRecord_('Products', product.id, changes);
  return {success:true};
}

function apiAdminDashboard(initData) {
  const auth = authenticate_(initData);
  requireAdmin_(auth.user.id);
  return {
    success:true,
    stats:dashboardStats_(),
    users:readRecords_('Users'),
    orders:readRecords_('Orders'),
    payments:readRecords_('Payments'),
    installments:readRecords_('Installments'),
    messages:readRecords_('Messages'),
    products:readRecords_('Products')
  };
}

/** Daily trigger: sends one reminder when an unpaid installment is within 3 days of its due date. */
function sendPaymentReminders() {
  // Manual invocation is restricted to the project owner in the editor.
  assertOwnerExecution_();
  return sendPaymentReminders_();
}

function sendPaymentReminders_() {
  const rows = readRecords_('Installments');
  const today = new Date();
  const todayKey = Utilities.formatDate(today, 'Asia/Tehran', 'yyyy-MM-dd');
  rows.forEach(item => {
    if (item.status !== 'پرداخت‌نشده' || !item.dueDate) return;
    const due = new Date(String(item.dueDate) + 'T12:00:00');
    const days = Math.floor((Date.UTC(due.getFullYear(),due.getMonth(),due.getDate()) -
      Date.UTC(today.getFullYear(),today.getMonth(),today.getDate())) / 86400000);
    if (days < 0 || days > 3 || item.reminderSentFor === String(item.dueDate)) return;
    const order = findRecord_('Orders','id',String(item.orderId));
    const project = order ? order.projectName : 'پروژه شما';
    sendTelegramMessage_(item.telegramId,
      '⏰ یادآوری پرداخت CivilPlus\n'+project+'\n'+item.title+
      '\nمبلغ: '+formatMoney_(item.amount)+
      '\nسررسید: '+item.dueDate+'\nلطفاً برای تسویه اقدام کنید.');
    updateRecord_('Installments', item.id, {reminderSentFor:String(item.dueDate)});
  });
  return {success:true, checked:rows.length, date:todayKey};
}

/** Telegram authentication and storage helpers. */
function authenticate_(initData) {
  if (!initData) throw new Error('این پنل باید از داخل ربات تلگرام باز شود.');
  const token = PropertiesService.getScriptProperties().getProperty('BOT_TOKEN');
  if (!token) throw new Error('مدیر سیستم هنوز اتصال ربات را در تنظیمات تکمیل نکرده است.');
  const params = parseQuery_(String(initData));
  const receivedHash = params.hash;
  if (!receivedHash) throw new Error('اطلاعات احراز هویت تلگرام معتبر نیست.');
  delete params.hash;
  const dataCheck = Object.keys(params).sort().map(k => k+'='+params[k]).join('\n');
  // Telegram's required secret key is HMAC_SHA256(bot_token, key='WebAppData').
  const secret = Utilities.computeHmacSha256Signature(token, 'WebAppData');
  const calculated = bytesToHex_(Utilities.computeHmacSha256Signature(dataCheck, secret));
  if (!constantTimeEqual_(calculated, receivedHash)) throw new Error('تأیید هویت تلگرام ناموفق بود.');
  const authDate = Number(params.auth_date || 0);
  const now = Math.floor(Date.now()/1000);
  if (!authDate || now-authDate > 86400 || authDate-now > 60) throw new Error('نشست تلگرام منقضی شده است. پنل را دوباره باز کنید.');
  const user = JSON.parse(params.user || '{}');
  if (!user.id) throw new Error('شناسه کاربر تلگرام دریافت نشد.');
  return {user:user, authDate:authDate};
}

function parseQuery_(query) {
  const out = {};
  query.split('&').forEach(part => {
    const i = part.indexOf('=');
    if (i < 0) return;
    const key = decodeURIComponent(part.slice(0,i).replace(/\+/g,' '));
    const value = decodeURIComponent(part.slice(i+1).replace(/\+/g,' '));
    out[key] = value;
  });
  return out;
}

function bytesToHex_(bytes) {
  return bytes.map(b => ('0'+((b+256)%256).toString(16)).slice(-2)).join('');
}

function constantTimeEqual_(a,b) {
  a=String(a||'').toLowerCase(); b=String(b||'').toLowerCase();
  if (a.length !== b.length) return false;
  let diff=0;
  for(let i=0;i<a.length;i++) diff |= a.charCodeAt(i)^b.charCodeAt(i);
  return diff===0;
}

function isAdmin_(telegramId) {
  const raw = PropertiesService.getScriptProperties().getProperty('ADMIN_TELEGRAM_IDS') || '';
  const ids = raw.split(/[,\s;]+/).filter(Boolean);
  return ids.indexOf(String(telegramId)) !== -1;
}

function requireAdmin_(telegramId) {
  if (!isAdmin_(telegramId)) throw new Error('دسترسی مدیریت برای این حساب فعال نیست.');
}

function db_() {
  const id = PropertiesService.getScriptProperties().getProperty('DB_ID');
  if (!id) throw new Error('پایگاه داده هنوز ساخته نشده است؛ تابع setupCivilPlus را اجرا کنید.');
  return SpreadsheetApp.openById(id);
}

function sheet_(name) {
  const sh = db_().getSheetByName(name);
  if (!sh) throw new Error('برگه داده پیدا نشد: '+name);
  return sh;
}

function readRecords_(name) {
  const values = sheet_(name).getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0].map(String);
  return values.slice(1).filter(row => row[0] !== '').map(row => {
    const obj = {};
    headers.forEach((h,i) => obj[h] = normalizeCell_(row[i]));
    return obj;
  });
}

function normalizeCell_(v) {
  return v instanceof Date ? Utilities.formatDate(v,'Asia/Tehran',"yyyy-MM-dd'T'HH:mm:ss") : v;
}

function findRecord_(name, field, value) {
  return readRecords_(name).find(r => String(r[field]) === String(value)) || null;
}

function appendRecord_(name, record) {
  const sh = sheet_(name);
  const headers = CP.SHEETS[name];
  sh.appendRow(headers.map(h => record[h] === undefined ? '' : record[h]));
}

function updateRecord_(name, id, changes) {
  const sh = sheet_(name);
  const values = sh.getDataRange().getValues();
  if (values.length < 2) throw new Error('رکوردی برای به‌روزرسانی وجود ندارد.');
  const headers = values[0].map(String);
  const idCol = headers.indexOf('id');
  for (let r=1;r<values.length;r++) {
    if (String(values[r][idCol]) === String(id)) {
      Object.keys(changes).forEach(key => {
        const c = headers.indexOf(key);
        if (c >= 0) sh.getRange(r+1,c+1).setValue(changes[key]);
      });
      return true;
    }
  }
  throw new Error('رکورد موردنظر پیدا نشد.');
}

function saveUploads_(files, orderId, telegramId, category) {
  if (!Array.isArray(files)) throw new Error('ساختار فایل‌ها معتبر نیست.');
  if (files.length > CP.MAX_FILES) throw new Error('حداکثر '+CP.MAX_FILES+' فایل را در هر بار ارسال کنید.');
  if (!files.length) return [];

  // Validate and decode every file before writing anything to Drive.
  const mimeByExtension = {
    pdf:'application/pdf',
    png:'image/png',
    jpg:'image/jpeg',
    jpeg:'image/jpeg',
    webp:'image/webp',
    zip:'application/zip',
    rar:'application/vnd.rar',
    doc:'application/msword',
    docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    xls:'application/vnd.ms-excel',
    xlsx:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    dwg:'application/octet-stream',
    dxf:'application/octet-stream'
  };
  let total = 0;
  const prepared = files.map(f => {
    if (!f || typeof f !== 'object') throw new Error('ساختار فایل معتبر نیست.');
    const name = String(f.name || 'upload.bin')
      .replace(/[\\/:*?"<>|]/g, '_').trim().slice(0,160);
    const match = name.match(/\.([^.]+)$/);
    const extension = match ? match[1].toLowerCase() : '';
    const mime = mimeByExtension[extension];
    if (!mime) throw new Error('نوع فایل پشتیبانی نمی‌شود: '+name);
    const encoded = String(f.data || '');
    if (!encoded || encoded.length > Math.ceil(CP.MAX_FILE_BYTES / 3) * 4 + 8) {
      throw new Error('حجم یا محتوای فایل معتبر نیست: '+name);
    }
    const bytes = Utilities.base64Decode(encoded);
    if (!bytes.length || bytes.length > CP.MAX_FILE_BYTES) {
      throw new Error('هر فایل باید حداکثر ۸ مگابایت باشد: '+name);
    }
    total += bytes.length;
    if (total > 20*1024*1024) {
      throw new Error('مجموع حجم فایل‌های هر ارسال نباید بیشتر از ۲۰ مگابایت باشد.');
    }
    return {name:name, mime:mime, bytes:bytes};
  });

  const folderId = PropertiesService.getScriptProperties().getProperty('UPLOAD_FOLDER_ID');
  if (!folderId) throw new Error('پوشه فایل‌ها ساخته نشده است؛ setupCivilPlus را اجرا کنید.');
  const folder = DriveApp.getFolderById(folderId);
  const saved = [];
  prepared.forEach(item => {
    const blob = Utilities.newBlob(item.bytes, item.mime, item.name);
    const file = folder.createFile(blob);
    file.setDescription('CivilPlus | '+category+' | order='+orderId+' | telegram='+telegramId);
    const record = {
      id:Utilities.getUuid(), orderId:orderId, telegramId:telegramId,
      fileName:item.name, mimeType:item.mime, driveFileId:file.getId(),
      driveUrl:file.getUrl(), category:category, createdAt:new Date().toISOString()
    };
    appendRecord_('Files', record);
    saved.push(record);
  });
  return saved;
}
function dashboardStats_() {
  const users=readRecords_('Users');
  const orders=readRecords_('Orders');
  const payments=readRecords_('Payments');
  return {
    users:users.length,
    orders:orders.length,
    pendingOrders:orders.filter(x=>x.status==='در انتظار بررسی مدیریت').length,
    activeOrders:orders.filter(x=>x.status!=='تکمیل‌شده' && x.status!=='رد شده').length,
    pendingPayments:payments.filter(x=>x.status==='در انتظار تأیید').length,
    approvedPayments:payments.filter(x=>x.status==='تأیید شد').length
  };
}

function audit_(actorId, action, targetId, details) {
  try {
    appendRecord_('Audit', {
      id:Utilities.getUuid(), actorId:String(actorId), action:action,
      targetId:String(targetId||''), details:String(details||'').slice(0,1000),
      createdAt:new Date().toISOString()
    });
  } catch(e) {}
}

function notifyAdmins_(message) {
  const raw=PropertiesService.getScriptProperties().getProperty('ADMIN_TELEGRAM_IDS')||'';
  raw.split(/[,\s;]+/).filter(Boolean).forEach(id => {
    try { sendTelegramMessage_(id,message); } catch(e) {}
  });
}

function sendTelegramMessage_(chatId, text) {
  return telegramRequest_('sendMessage', {chat_id:String(chatId), text:String(text), disable_web_page_preview:true});
}

function telegramRequest_(method, payload) {
  const token=PropertiesService.getScriptProperties().getProperty('BOT_TOKEN');
  if (!token) throw new Error('BOT_TOKEN در Script Properties تنظیم نشده است.');
  const response=UrlFetchApp.fetch('https://api.telegram.org/bot'+token+'/'+method,{
    method:'post', contentType:'application/json',
    payload:JSON.stringify(payload||{}), muteHttpExceptions:true
  });
  const result=JSON.parse(response.getContentText()||'{}');
  if (!result.ok) throw new Error(result.description||'Telegram API request failed');
  return result;
}

function clean_(value, max) {
  return String(value===undefined||value===null?'':value).replace(/[<>]/g,'').trim().slice(0,max||500);
}

function formatMoney_(value) {
  return Number(value||0).toLocaleString('en-US')+' تومان';
}
