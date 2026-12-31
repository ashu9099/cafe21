// DineFlow QR — Bulletproof Two-Way Google Sheets Backend (100% Free)
// WORKS BOTH inside Google Sheets (Extensions -> Apps Script) AND standalone (script.google.com)!
// DEPLOY: Deploy -> New deployment -> Web app -> Execute as: Me -> Who has access: Anyone
// TIP: You can optionally select "authorizeScript" and click Run once to grant Sheets + Email permissions.

var SPREADSHEET_ID = ''; // Optional: paste an existing Google Sheet ID here, or leave blank to auto-detect/auto-create

function authorizeScript() {
  var ss = getDbSpreadsheet();
  var quota = 0;
  try { quota = MailApp.getRemainingDailyQuota(); } catch (e) {}
  try { ensureTablesSheet(ss); } catch (e) {}
  return 'Authorized! Sheet: ' + ss.getName() + ' (' + ss.getId() + ') | Daily email quota left: ' + quota;
}

function resetScriptAuth() {
  var sp = PropertiesService.getScriptProperties();
  ['SETUP_COMPLETED','ADMIN_PIN_HASH','OWNER_SESSION_TOKEN','OWNER_SESSION_EXP','OTP_RESET_UNTIL'].forEach(function(k) {
    try { sp.deleteProperty(k); } catch (e) {}
  });
  return 'Script auth properties cleared. You can now Save & Sync from your dashboard.';
}

function extractSpreadsheetId(raw) {
  var s = String(raw || '').trim();
  if (!s) return '';
  var m = s.match(/\/d\/([a-zA-Z0-9-_]+)/);
  if (m && m[1]) return m[1];
  return s;
}

function safeEffectiveEmail() {
  try {
    return String(Session.getEffectiveUser().getEmail() || '').trim();
  } catch (e) {
    return '';
  }
}

function getDbSpreadsheet() {
  var cfgId = extractSpreadsheetId(SPREADSHEET_ID);
  if (cfgId) {
    try { return SpreadsheetApp.openById(cfgId); } catch (e) {}
  }
  try {
    var active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return active;
  } catch (e) {}
  var props = PropertiesService.getScriptProperties();
  var savedId = extractSpreadsheetId(props.getProperty('DINEFLOW_SHEET_ID'));
  if (savedId) {
    try { return SpreadsheetApp.openById(savedId); } catch (e) {}
  }
  var created = SpreadsheetApp.create('DineFlow QR Database');
  props.setProperty('DINEFLOW_SHEET_ID', created.getId());
  return created;
}

function doGet(e) {
  var p = (e && e.parameter) ? e.parameter : {};
  var cb = p.callback ? String(p.callback).replace(/[^a-zA-Z0-9_$.]/g, '') : '';
  try {
    var ss = getDbSpreadsheet();
    var mode = String(p.mode || 'full');
    var tableFilter = p.table ? Number(p.table) : 0;

    // Optional GET write fallback (for strict mobile browsers)
    if (p.writeAction && p.writePayload) {
      var lock = LockService.getScriptLock();
      var gotLock = lock.tryLock(10000);
      var mailResGet = null;
      try {
        var wp = JSON.parse(p.writePayload);
        if (p.writeAction === 'alert') upsertAlert(ss, wp);
        if (p.writeAction === 'expense') appendExpense(ss, wp);
        if (p.writeAction === 'offers' && Array.isArray(wp)) {
          replaceSheet(ss, 'Offers',
            ['Offer ID','Title','Badge','Highlight','Start Date','End Date','Details','Active','Discount Type','Discount Value','Min Bill'],
            wp.map(offerToRow));
        }
        if (p.writeAction === 'order') {
          var gOrd = wp.order || wp;
          upsertOrder(ss, gOrd);
          if (wp.customer) upsertCustomerRow(ss, wp.customer);
          mailResGet = sendNewOrderEmail(ss, gOrd, wp.emailTo || '');
        }
        SpreadsheetApp.flush();
      } finally {
        if (gotLock) { try { lock.releaseLock(); } catch (le) {} }
      }
      return jsonOut({ ok: true, written: true, emailSent: Boolean(mailResGet && mailResGet.sent), sheetName: ss.getName(), sheetUrl: ss.getUrl() }, cb);
    }

    if (mode === 'test_email') {
      var priv = readOwnerPrivate(ss);
      var toAddr = String(p.to || priv.ownerEmail || safeEffectiveEmail() || '').trim();
      if (!toAddr) return jsonOut({ ok: false, error: 'No Owner Email configured yet. Save your Owner Email in Settings first.' }, cb);
      var rName = String(p.restaurant || priv.restaurantName || 'DineFlow QR');
      var testBody = 'Success! Your ' + rName + ' restaurant system is connected and will automatically send branded order and approval emails to ' + toAddr + '.';
      sendBrandedMail(ss, toAddr, rName + ' — Test Order Email Connected', testBody, {
        title: 'Email Connection Verified',
        badge: 'CONNECTED',
        badgeColor: '#059669',
        restaurantOverride: rName,
        intro: 'Your automated restaurant email notifications are active and verified.',
        bodyHtml: '<p style="margin:0 0 12px;color:#334155;font-size:14px;line-height:1.6;">Connected recipient: <strong>' + escapeEmailHtml(toAddr) + '</strong></p><p style="margin:0;color:#475569;font-size:13px;line-height:1.6;">You will automatically receive formatted notifications for new orders, owner-approved order modifications, and security alerts.</p>'
      });
      return jsonOut({ ok: true, sentTo: toAddr }, cb);
    }

    if (mode === 'send_otp') {
      var resOtp = handleSendOtp(ss, p.to || '', p.restaurant || '');
      return jsonOut(resOtp, cb);
    }

    if (mode === 'verify_otp') {
      var resVer = handleVerifyOtp(p.otp || '');
      return jsonOut(resVer, cb);
    }

    if (mode === 'ping') {
      return jsonOut({ ok: true, pong: true, sheetName: ss.getName(), sheetUrl: ss.getUrl(), menuCount: readMenu(ss).length, orderCount: readOrders(ss).length, offerCount: readOffers(ss).length, serverTime: new Date().toISOString() }, cb);
    }

    if (mode === 'bootstrap') {
      var pubB = readPublicSettings(ss);
      var privB = readOwnerPrivate(ss);
      var isConf = String(privB.setupCompleted || '').toLowerCase() === 'true' || Boolean(String(pubB.restaurantName || '').trim());
      return jsonOut({
        ok: true,
        mode: 'bootstrap',
        configured: isConf,
        restaurantName: String(pubB.restaurantName || privB.restaurantName || ''),
        restaurantLogo: String(pubB.restaurantLogo || ''),
        hasPassword: Boolean(String(privB.adminPinHash || '').trim()),
        sheetName: ss.getName(),
        sheetUrl: ss.getUrl(),
        serverTime: new Date().toISOString()
      }, cb);
    }

    if (mode === 'owner_login') {
      var loginRes = verifyOwnerAuth(ss, p.pinHash || '', p.ownerToken || '', true);
      if (!loginRes.ok) return jsonOut(loginRes, cb);
      var privL = readOwnerPrivate(ss);
      return jsonOut({
        ok: true,
        mode: 'owner_login',
        authenticated: true,
        ownerToken: loginRes.ownerToken,
        sheetName: ss.getName(),
        sheetUrl: ss.getUrl(),
        serverTime: new Date().toISOString(),
        settings: readPublicSettings(ss),
        ownerProfile: {
          ownerName: String(privL.ownerName || ''),
          ownerEmail: String(privL.ownerEmail || ''),
          autoEmailOrders: String(privL.autoEmailOrders || 'true') !== 'false',
          emailLocked: String(privL.emailLocked || 'false').toLowerCase() === 'true'
        },
        tables: ensureTablesSheet(ss),
        orders: readOrders(ss),
        customers: readCustomers(ss),
        expenses: readExpenses(ss),
        menu: readMenu(ss),
        offers: readOffers(ss),
        alerts: readAlerts(ss)
      }, cb);
    }

    if (mode === 'customer') {
      var reqToken = String(p.tk || '').trim();
      var resolvedTableNum = tableFilter;
      var resolvedTableName = tableFilter > 0 ? ('Table ' + tableFilter) : '';
      if (reqToken) {
        var matchedTable = findActiveTableByToken(ss, reqToken);
        if (!matchedTable) {
          return jsonOut({
            ok: false,
            invalidTableToken: true,
            error: 'This table QR code is invalid or has been deactivated by the restaurant.'
          }, cb);
        }
        resolvedTableNum = Number(matchedTable.number) || 1;
        resolvedTableName = String(matchedTable.name || ('Table ' + resolvedTableNum));
      }
      var allOrders = readOrders(ss);
      var myOrders = resolvedTableNum > 0 ? allOrders.filter(function(o){ return Number(o.table) === resolvedTableNum; }) : [];
      var allAlerts = readAlerts(ss);
      var myAlerts = resolvedTableNum > 0 ? allAlerts.filter(function(a){ return Number(a.table) === resolvedTableNum && (a.type === 'mod_approved' || a.type === 'mod_rejected' || a.type === 'payment_confirmed'); }) : [];
      return jsonOut({
        ok: true,
        mode: 'customer',
        resolvedTable: resolvedTableNum,
        resolvedTableName: resolvedTableName,
        serverTime: new Date().toISOString(),
        settings: readPublicSettings(ss),
        menu: readMenu(ss),
        offers: readOffers(ss),
        orders: myOrders,
        alerts: myAlerts
      }, cb);
    }

    var fullAuth = verifyOwnerAuth(ss, p.pinHash || '', p.ownerToken || '', false);
    if (!fullAuth.ok) return jsonOut({ ok: false, authRequired: true, error: fullAuth.error || 'Owner authentication required.' }, cb);
    var privF = readOwnerPrivate(ss);
    return jsonOut({
      ok: true,
      mode: 'full',
      sheetName: ss.getName(),
      sheetUrl: ss.getUrl(),
      serverTime: new Date().toISOString(),
      settings: readPublicSettings(ss),
      ownerProfile: {
        ownerName: String(privF.ownerName || ''),
        ownerEmail: String(privF.ownerEmail || ''),
        autoEmailOrders: String(privF.autoEmailOrders || 'true') !== 'false',
        emailLocked: String(privF.emailLocked || 'false').toLowerCase() === 'true'
      },
      tables: ensureTablesSheet(ss),
      orders: readOrders(ss),
      customers: readCustomers(ss),
      expenses: readExpenses(ss),
      menu: readMenu(ss),
      offers: readOffers(ss),
      alerts: readAlerts(ss)
    }, cb);
  } catch (err) {
    return jsonOut({ ok: false, error: String(err && err.message ? err.message : err) }, cb);
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  var gotLock = false;
  try {
    gotLock = lock.tryLock(10000);
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : ((e && e.parameter && e.parameter.payload) ? e.parameter.payload : '{}');
    var data = {};
    try { data = JSON.parse(raw || '{}'); } catch (parseErr) { return jsonOut({ ok: false, error: 'Invalid JSON body: ' + String(parseErr) }); }
    var ss = getDbSpreadsheet();
    var action = String(data.action || 'sync_all');

    if (action === 'email_notify' && data.to && data.subject) {
      var notifyBody = String(data.body || '');
      sendBrandedMail(ss, String(data.to).trim(), String(data.subject), notifyBody, {
        title: String(data.subject),
        badge: 'NOTIFICATION',
        badgeColor: '#0d9488',
        intro: 'Automated notification from your restaurant management system.',
        bodyHtml: '<div style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:10px;padding:14px;font-size:13px;color:#334155;line-height:1.7;white-space:pre-line;">' + escapeEmailHtml(notifyBody) + '</div>'
      });
      return jsonOut({ ok: true, emailSent: true, sentTo: String(data.to).trim() });
    } else if (action === 'approved_mod_email' && data.payload) {
      var modMailRes = sendApprovedModEmail(ss, data.payload, data.emailTo || '');
      return jsonOut({ ok: true, emailSent: Boolean(modMailRes && modMailRes.sent), reason: (modMailRes && (modMailRes.reason || modMailRes.error)) || '', sentTo: (modMailRes && modMailRes.to) || '' });
    } else if (action === 'send_otp') {
      return jsonOut(handleSendOtp(ss, data.to || '', data.restaurant || ''));
    } else if (action === 'verify_otp') {
      return jsonOut(handleVerifyOtp(data.otp || ''));
    } else if (action === 'test_email') {
      var privT = readOwnerPrivate(ss);
      var toT = String(data.to || privT.ownerEmail || safeEffectiveEmail() || '').trim();
      if (!toT) return jsonOut({ ok: false, error: 'No Owner Email configured yet.' });
      var rNameT = String(data.restaurant || privT.restaurantName || 'DineFlow QR');
      var testBodyT = 'Success! Your ' + rNameT + ' restaurant system is connected and will automatically send branded order and approval emails to ' + toT + '.';
      sendBrandedMail(ss, toT, rNameT + ' — Test Order Email Connected', testBodyT, {
        title: 'Email Connection Verified',
        badge: 'CONNECTED',
        badgeColor: '#059669',
        restaurantOverride: rNameT,
        intro: 'Your automated restaurant email notifications are active and verified.',
        bodyHtml: '<p style="margin:0 0 12px;color:#334155;font-size:14px;line-height:1.6;">Connected recipient: <strong>' + escapeEmailHtml(toT) + '</strong></p><p style="margin:0;color:#475569;font-size:13px;line-height:1.6;">You will automatically receive formatted notifications for new orders, owner-approved order modifications, and security alerts.</p>'
      });
      return jsonOut({ ok: true, sentTo: toT });
    } else if (action === 'order' && data.payload) {
      var o = data.payload.order || data.payload;
      var cust = data.payload.customer || data.customer;
      upsertOrder(ss, o);
      if (cust) upsertCustomerRow(ss, cust);
      SpreadsheetApp.flush();
      var mailRes = data.skipServerEmail ? { sent: true, reason: 'client_notified' } : sendNewOrderEmail(ss, o, data.emailTo || '');
      return jsonOut({
        ok: true,
        sheetName: ss.getName(),
        sheetUrl: ss.getUrl(),
        ordersSaved: readOrders(ss).length,
        emailSent: Boolean(mailRes && mailRes.sent),
        emailTo: (mailRes && mailRes.to) || '',
        emailReason: (mailRes && (mailRes.error || mailRes.reason)) || '',
        syncedAt: new Date().toISOString()
      });
    } else if (action === 'alert' && data.payload) {
      upsertAlert(ss, data.payload);
    } else if (action === 'expense' && data.payload) {
      appendExpense(ss, data.payload);
    } else if (action === 'offers' && Array.isArray(data.payload)) {
      replaceSheet(ss, 'Offers',
        ['Offer ID','Title','Badge','Highlight','Start Date','End Date','Details','Active','Discount Type','Discount Value','Min Bill'],
        data.payload.map(offerToRow));
    } else if (action === 'owner_login') {
      var postLogin = verifyOwnerAuth(ss, data.pinHash || '', data.ownerToken || '', true);
      if (!postLogin.ok) return jsonOut(postLogin);
      var privPL = readOwnerPrivate(ss);
      return jsonOut({
        ok: true,
        authenticated: true,
        ownerToken: postLogin.ownerToken,
        sheetName: ss.getName(),
        sheetUrl: ss.getUrl(),
        settings: readPublicSettings(ss),
        ownerProfile: {
          ownerName: String(privPL.ownerName || ''),
          ownerEmail: String(privPL.ownerEmail || ''),
          autoEmailOrders: String(privPL.autoEmailOrders || 'true') !== 'false',
          emailLocked: String(privPL.emailLocked || 'false').toLowerCase() === 'true'
        },
        tables: ensureTablesSheet(ss),
        orders: readOrders(ss),
        customers: readCustomers(ss),
        expenses: readExpenses(ss),
        menu: readMenu(ss),
        offers: readOffers(ss),
        alerts: readAlerts(ss)
      });
    } else if (action === 'delete_order') {
      var delOrdAuth = verifyOwnerAuth(ss, data.pinHash || '', data.ownerToken || '', false);
      if (!delOrdAuth.ok) return jsonOut({ ok: false, authRequired: true, error: delOrdAuth.error || 'Owner password required to delete order record.' });
      var targetOrderId = String((data.payload && data.payload.orderId) || data.orderId || '').trim();
      if (!targetOrderId) return jsonOut({ ok: false, error: 'Missing orderId.' });
      var shDelO = ss.getSheetByName('Orders');
      var removedOrd = false;
      if (shDelO && shDelO.getLastRow() >= 2) {
        var oVals = shDelO.getDataRange().getValues();
        for (var oi = oVals.length - 1; oi >= 1; oi--) {
          if (String(oVals[oi][0] || '').trim() === targetOrderId) {
            shDelO.deleteRow(oi + 1);
            removedOrd = true;
          }
        }
      }
      SpreadsheetApp.flush();
      return jsonOut({ ok: true, deleted: removedOrd, orderId: targetOrderId });
    } else if (action === 'create_table') {
      var ctAuth = verifyOwnerAuth(ss, data.pinHash || '', data.ownerToken || '', false);
      if (!ctAuth.ok) return jsonOut({ ok: false, authRequired: true, error: ctAuth.error || 'Owner authorization required to add table.' });
      var existingTbls = ensureTablesSheet(ss);
      var maxNum = 0;
      existingTbls.forEach(function(t) { if (Number(t.number) > maxNum) maxNum = Number(t.number); });
      var newNum = maxNum + 1;
      var newName = String((data.payload && data.payload.name) || ('Table ' + newNum)).trim();
      var newTok = generateSecureTableToken();
      var newTbl = {
        id: 'TBL-' + newNum + '-' + newTok.slice(0, 6).toUpperCase(),
        number: newNum,
        name: newName,
        token: newTok,
        active: true,
        createdAt: Date.now()
      };
      var shTbl = ss.getSheetByName('Tables');
      shTbl.appendRow(tableToRow(newTbl));
      SpreadsheetApp.flush();
      return jsonOut({ ok: true, table: newTbl, tables: readTables(ss) });
    } else if (action === 'delete_table') {
      var dtAuth = verifyOwnerAuth(ss, data.pinHash || '', data.ownerToken || '', false);
      if (!dtAuth.ok) return jsonOut({ ok: false, authRequired: true, error: dtAuth.error || 'Owner password required to delete table.' });
      var targetTid = String((data.payload && data.payload.tableId) || data.tableId || '').trim();
      if (!targetTid) return jsonOut({ ok: false, error: 'Missing tableId.' });
      var shDelT = ss.getSheetByName('Tables');
      var revoked = false;
      if (shDelT && shDelT.getLastRow() >= 2) {
        var tVals = shDelT.getDataRange().getValues();
        for (var ti = 1; ti < tVals.length; ti++) {
          if (String(tVals[ti][0] || '').trim() === targetTid) {
            shDelT.getRange(ti + 1, 5).setValue('No');
            revoked = true;
          }
        }
      }
      SpreadsheetApp.flush();
      return jsonOut({ ok: true, deleted: revoked, tableId: targetTid, tables: readTables(ss) });
    } else if (action === 'delete_full_data') {
      var dfAuth = verifyOwnerAuth(ss, data.pinHash || '', data.ownerToken || '', false);
      if (!dfAuth.ok) return jsonOut({ ok: false, authRequired: true, error: dfAuth.error || 'Owner password required to delete full data.' });
      ['Orders','Customers','Expenses','Alerts','Daily_Summary'].forEach(function(sn){
        try {
          var shClr = ss.getSheetByName(sn);
          if (shClr && shClr.getLastRow() >= 2) {
            shClr.getRange(2, 1, shClr.getLastRow() - 1, shClr.getLastColumn()).clearContent();
          }
        } catch (e) {}
      });
      SpreadsheetApp.flush();
      return jsonOut({ ok: true, deletedFullData: true });
    } else if (action === 'factory_reset') {
      var rstAuth = verifyOwnerAuth(ss, data.pinHash || '', data.ownerToken || '', false);
      if (!rstAuth.ok) return jsonOut({ ok: false, authRequired: true, error: rstAuth.error || 'Owner authorization required for reset.' });
      var spR = PropertiesService.getScriptProperties();
      ['SETUP_COMPLETED','ADMIN_PIN_HASH','OWNER_SESSION_TOKEN','OWNER_SESSION_EXP','OWNER_EMAIL','OWNER_NAME','RESTAURANT_NAME','EMAIL_LOCKED'].forEach(function(k){ try { spR.deleteProperty(k); } catch(e){} });
      ['Settings','Owner_Private','Orders','Customers','Expenses','Menu','Offers','Alerts','Daily_Summary','Tables'].forEach(function(sn){
        try { var shR = ss.getSheetByName(sn); if (shR) shR.clearContents(); } catch (e) {}
      });
      SpreadsheetApp.flush();
      return jsonOut({ ok: true, reset: true });
    } else if (action === 'sync_all' && data.payload) {
      var syncAuth = { ok: true, ownerToken: '' };
      var isInitialSetup = Boolean(data.isInitialSetup) && String(readOwnerPrivate(ss).setupCompleted || '').toLowerCase() !== 'true';
      if (!isInitialSetup) {
        syncAuth = verifyOwnerAuth(ss, data.pinHash || '', data.ownerToken || '', false);
        if (!syncAuth.ok) return jsonOut({ ok: false, authRequired: true, error: syncAuth.error || 'Owner authentication required.' });
      }
      var sheetErrors = [];
      var safeSync = function(label, fn) { runSafeSheetSync(sheetErrors, label, fn); };
      if (data.payload.ownerPrivateConfig) {
        safeSync('Owner_Private', function() {
          var oc = data.payload.ownerPrivateConfig;
          var sp = PropertiesService.getScriptProperties();
          var cleanSheetId = extractSpreadsheetId(oc.sheetId);
          if (cleanSheetId) sp.setProperty('DINEFLOW_SHEET_ID', cleanSheetId);
          if (oc.ownerEmail !== undefined) sp.setProperty('OWNER_EMAIL', String(oc.ownerEmail || '').trim());
          if (oc.ownerName !== undefined) sp.setProperty('OWNER_NAME', String(oc.ownerName || '').trim());
          if (oc.autoEmailOrders !== undefined) sp.setProperty('AUTO_EMAIL_ORDERS', oc.autoEmailOrders ? 'true' : 'false');
          if (oc.emailLocked !== undefined) sp.setProperty('EMAIL_LOCKED', oc.emailLocked ? 'true' : 'false');
          if (oc.restaurantName) sp.setProperty('RESTAURANT_NAME', String(oc.restaurantName));
          if (oc.adminPinHash && String(oc.adminPinHash).trim()) sp.setProperty('ADMIN_PIN_HASH', String(oc.adminPinHash).trim());
          if (oc.setupCompleted) sp.setProperty('SETUP_COMPLETED', 'true');
          var existingPriv = readOwnerPrivate(ss);
          var finalPinHash = String(oc.adminPinHash || existingPriv.adminPinHash || '').trim();
          var finalSetup = (oc.setupCompleted || String(existingPriv.setupCompleted || '').toLowerCase() === 'true') ? 'true' : 'false';
          var finalEmailLocked = (oc.emailLocked !== undefined ? Boolean(oc.emailLocked) : (String(existingPriv.emailLocked || '').toLowerCase() === 'true')) ? 'true' : 'false';
          replaceSheet(ss, 'Owner_Private', ['Key','Value'], [
            ['ownerEmail', String(oc.ownerEmail || '').trim()],
            ['ownerName', String(oc.ownerName || '').trim()],
            ['autoEmailOrders', oc.autoEmailOrders === false ? 'false' : 'true'],
            ['emailLocked', finalEmailLocked],
            ['restaurantName', String(oc.restaurantName || '')],
            ['adminPinHash', finalPinHash],
            ['setupCompleted', finalSetup]
          ]);
        });
      }
      if (Array.isArray(data.payload.offers)) {
        safeSync('Offers', function() {
          replaceSheet(ss, 'Offers',
            ['Offer ID','Title','Badge','Highlight','Start Date','End Date','Details','Active','Discount Type','Discount Value','Min Bill'],
            data.payload.offers.map(offerToRow));
        });
      }
      if (Array.isArray(data.payload.orders)) {
        safeSync('Orders', function() {
          replaceSheet(ss, 'Orders',
            ['Order ID','Date','Table','Customer','WhatsApp','Items JSON','Items Summary','Note','Subtotal','Tax','Total','Order Status','Payment Status','Payment Mode','CreatedAt','Discount','Offer Applied'],
            data.payload.orders.map(orderToRow));
        });
      }
      if (Array.isArray(data.payload.customers)) {
        safeSync('Customers', function() {
          replaceSheet(ss, 'Customers',
            ['Customer ID','Name','WhatsApp','Active Lead','Visits','Total Spent','Last Table','Last Visit','Rating','Feedback'],
            data.payload.customers.map(customerToRow));
        });
      }
      if (Array.isArray(data.payload.expenses)) {
        safeSync('Expenses', function() {
          replaceSheet(ss, 'Expenses',
            ['Expense ID','Frequency','Date','Category','Description','Amount','Payment Mode'],
            data.payload.expenses.map(function(ex) {
              return [ex.id, ex.frequency || 'Daily', ex.date, ex.category, ex.desc || '', ex.amount, ex.mode];
            }));
        });
      }
      if (Array.isArray(data.payload.menu)) {
        safeSync('Menu', function() {
          replaceSheet(ss, 'Menu',
            ['Item ID','Name','Category','Subcategory','Price','Dietary','Available','ImageKey','Description','CustomImage','Visible'],
            data.payload.menu.map(function(m) {
              var cImg = String(m.customImage || '');
              if (cImg.length > 45000) cImg = '';
              return [m.id, m.name, m.category, m.subcategory || '', m.price, m.veg ? 'Veg' : 'Non-Veg', m.available ? 'In Stock' : 'Sold Out', m.imageKey || 'starter', m.desc || '', cImg, m.visible === false ? 'No' : 'Yes'];
            }));
        });
      }
      if (Array.isArray(data.payload.alerts)) {
        safeSync('Alerts', function() {
          replaceSheet(ss, 'Alerts',
            ['Alert ID','Type','Table','Customer','Detail','Method','Resolved','CreatedAt','OrderId','ProposedJSON'],
            data.payload.alerts.map(alertToRow));
        });
      }
      if (Array.isArray(data.payload.dailyArchive)) {
        safeSync('Daily_Summary', function() {
          replaceSheet(ss, 'Daily_Summary',
            ['Date','Total Orders','Gross Sales','Expenses','Net Profit'],
            data.payload.dailyArchive.map(function(d) {
              return [d.date, d.orderCount, d.sales, d.expenses, d.profit];
            }));
        });
      }
      if (Array.isArray(data.payload.tables) && data.payload.tables.length > 0) {
        safeSync('Tables', function() {
          var existingAll = readTables(ss, true);
          var byId = {};
          var byNum = {};
          existingAll.forEach(function(et) {
            byId[String(et.id)] = et;
            if (et.active) byNum[Number(et.number)] = et;
          });
          var mergedRows = [];
          var seenIds = {};
          data.payload.tables.forEach(function(t) {
            var prev = byId[String(t.id)] || byNum[Number(t.number)];
            var finalId = prev ? String(prev.id) : String(t.id);
            var tok = (prev && prev.token) ? prev.token : (t.token && String(t.token).length >= 16 ? String(t.token) : generateSecureTableToken());
            seenIds[finalId] = true;
            mergedRows.push(tableToRow({
              id: finalId,
              number: Number(t.number) || 1,
              name: String(t.name || ('Table ' + (t.number || 1))),
              token: tok,
              active: t.active !== false,
              createdAt: Number((prev && prev.createdAt) || t.createdAt) || Date.now()
            }));
          });
          // Keep inactive/revoked rows so deleted tokens stay permanently revoked
          existingAll.forEach(function(et) {
            if (!et.active && !seenIds[String(et.id)]) {
              mergedRows.push(tableToRow(et));
            }
          });
          replaceSheet(ss, 'Tables', ['Table ID','Table Number','Name','Token','Active','CreatedAt'], mergedRows);
        });
      }
      if (data.payload.publicSettings) {
        safeSync('Settings', function() {
          var ps = data.payload.publicSettings;
          var logoStr = String(ps.restaurantLogo || '');
          if (logoStr.length > 45000) logoStr = '';
          var payQrStr = String(ps.paymentQrImage || '');
          if (payQrStr.length > 45000) payQrStr = '';
          replaceSheet(ss, 'Settings', ['Key','Value'], [
            ['restaurantName', ps.restaurantName || ''],
            ['restaurantLogo', logoStr],
            ['paymentQrImage', payQrStr],
            ['countryCode', ps.countryCode || 'IN'],
            ['customCountryName', ps.customCountryName || ''],
            ['customDialCode', ps.customDialCode || ''],
            ['currency', ps.currency || '₹'],
            ['dialCode', ps.dialCode || '+91'],
            ['taxRate', ps.taxRate || 0],
            ['taxEnabled', ps.taxEnabled === false ? 'false' : 'true'],
            ['customTaxes', JSON.stringify(Array.isArray(ps.customTaxes) ? ps.customTaxes : [])],
            ['upiId', ps.upiId || ''],
            ['paymentLink', ps.paymentLink || ''],
            ['googleMapsReviewUrl', ps.googleMapsReviewUrl || ''],
            ['instagramUrl', ps.instagramUrl || ''],
            ['theme', 'teal'],
            ['tableCount', ps.tableCount || 8]
          ]);
        });
      }
      SpreadsheetApp.flush();
      if (!syncAuth.ownerToken) {
        var issuedTok = verifyOwnerAuth(ss, (data.payload.ownerPrivateConfig && data.payload.ownerPrivateConfig.adminPinHash) || data.pinHash || '', data.ownerToken || '', true);
        if (issuedTok && issuedTok.ownerToken) syncAuth.ownerToken = issuedTok.ownerToken;
      }
      return jsonOut({ ok: true, ownerToken: syncAuth.ownerToken || '', sheetName: ss.getName(), sheetUrl: ss.getUrl(), ordersSaved: readOrders(ss).length, menuSaved: readMenu(ss).length, offersSaved: readOffers(ss).length, tables: readTables(ss), sheetErrors: sheetErrors, syncedAt: new Date().toISOString() });
    }
    SpreadsheetApp.flush();
    return jsonOut({ ok: true, sheetName: ss.getName(), sheetUrl: ss.getUrl(), ordersSaved: readOrders(ss).length, menuSaved: readMenu(ss).length, offersSaved: readOffers(ss).length, syncedAt: new Date().toISOString() });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    if (gotLock) { try { lock.releaseLock(); } catch (e) {} }
  }
}

function runSafeSheetSync(sheetErrors, label, fn) {
  try {
    fn();
  } catch (se) {
    sheetErrors.push(label + ': ' + String(se && se.message ? se.message : se));
  }
}

function handleSendOtp(ss, explicitTo, explicitRest) {
  var privOtp = readOwnerPrivate(ss);
  var otpTo = String(explicitTo || privOtp.ownerEmail || safeEffectiveEmail() || '').trim();
  if (!otpTo) return { ok: false, error: 'No Owner Email saved yet. Enter your Owner Email first.' };
  var otpCode = String(Math.floor(100000 + Math.random() * 900000));
  var spOtp = PropertiesService.getScriptProperties();
  spOtp.setProperty('RESET_OTP_CODE', otpCode);
  spOtp.setProperty('RESET_OTP_EXP', String(Date.now() + 10 * 60 * 1000));
  var rNameOtp = String(explicitRest || privOtp.restaurantName || 'DineFlow QR');
  var otpPlain = 'Your 6-digit password reset OTP for ' + rNameOtp + ' is:\n\n' + otpCode + '\n\nThis code is valid for 10 minutes. If you did not request this, ignore this email.';
  sendBrandedMail(ss, otpTo, '[' + rNameOtp + '] Password Reset OTP: ' + otpCode, otpPlain, {
    title: 'Password Reset Verification',
    badge: 'SECURITY OTP',
    badgeColor: '#d97706',
    restaurantOverride: rNameOtp,
    intro: 'Use the one-time verification code below to reset your Owner Password.',
    bodyHtml: '<div style="text-align:center;margin:18px 0;"><div style="display:inline-block;background:#f0fdfa;border:2px dashed #0d9488;border-radius:14px;padding:16px 32px;font-size:30px;font-weight:800;letter-spacing:8px;color:#0f766e;">' + escapeEmailHtml(otpCode) + '</div></div><p style="margin:0;color:#64748b;font-size:12px;text-align:center;">Valid for <strong>10 minutes</strong>. If you did not request a password reset, you can safely ignore this email.</p>'
  });
  return { ok: true, sentTo: otpTo };
}

function handleVerifyOtp(entered) {
  var spVer = PropertiesService.getScriptProperties();
  var savedOtp = String(spVer.getProperty('RESET_OTP_CODE') || '');
  var expTs = Number(spVer.getProperty('RESET_OTP_EXP') || 0);
  var enteredOtp = String(entered || '').trim();
  if (!savedOtp || Date.now() > expTs || enteredOtp !== savedOtp) {
    return { ok: false, error: 'Invalid or expired OTP. Please request a new OTP.' };
  }
  spVer.deleteProperty('RESET_OTP_CODE');
  spVer.deleteProperty('RESET_OTP_EXP');
  spVer.setProperty('OTP_RESET_UNTIL', String(Date.now() + 15 * 60 * 1000));
  return { ok: true, verified: true };
}

function verifyOwnerAuth(ss, pinHash, token, issueNewToken) {
  var priv = readOwnerPrivate(ss);
  var storedHash = String(priv.adminPinHash || '').trim();
  var sp = PropertiesService.getScriptProperties();
  var savedTok = String(sp.getProperty('OWNER_SESSION_TOKEN') || '').trim();
  var savedExp = Number(sp.getProperty('OWNER_SESSION_EXP') || 0);
  var otpResetUntil = Number(sp.getProperty('OTP_RESET_UNTIL') || 0);
  var now = Date.now();
  var valid = false;
  if (!storedHash) {
    valid = true;
  } else if (otpResetUntil > now) {
    valid = true;
  } else if (token && savedTok && String(token).trim() === savedTok && now < savedExp) {
    valid = true;
  } else if (pinHash && String(pinHash).trim() === storedHash) {
    valid = true;
  }
  if (!valid) {
    return { ok: false, authFailed: true, error: 'Incorrect owner password. Please try again.' };
  }
  var outTok = savedTok && now < savedExp ? savedTok : '';
  if (issueNewToken || !outTok) {
    outTok = 'df_tok_' + now + '_' + Math.floor(100000 + Math.random() * 900000) + '_' + Math.floor(100000 + Math.random() * 900000);
    sp.setProperty('OWNER_SESSION_TOKEN', outTok);
    sp.setProperty('OWNER_SESSION_EXP', String(now + 30 * 24 * 60 * 60 * 1000));
  }
  return { ok: true, ownerToken: outTok };
}

function readOwnerPrivate(ss) {
  var obj = {};
  var sheetRows = [];
  var settingsRows = [];
  try { sheetRows = getRows(ss, 'Owner_Private'); } catch (e) {}
  try { settingsRows = getRows(ss, 'Settings'); } catch (e) {}
  var sheetHasData = sheetRows.length > 0 || settingsRows.length > 0;
  if (sheetHasData) {
    try {
      var props = PropertiesService.getScriptProperties();
      if (props.getProperty('OWNER_EMAIL')) obj.ownerEmail = props.getProperty('OWNER_EMAIL');
      if (props.getProperty('OWNER_NAME')) obj.ownerName = props.getProperty('OWNER_NAME');
      if (props.getProperty('AUTO_EMAIL_ORDERS')) obj.autoEmailOrders = props.getProperty('AUTO_EMAIL_ORDERS');
      if (props.getProperty('EMAIL_LOCKED')) obj.emailLocked = props.getProperty('EMAIL_LOCKED');
      if (props.getProperty('RESTAURANT_NAME')) obj.restaurantName = props.getProperty('RESTAURANT_NAME');
      if (props.getProperty('ADMIN_PIN_HASH')) obj.adminPinHash = props.getProperty('ADMIN_PIN_HASH');
      if (props.getProperty('SETUP_COMPLETED')) obj.setupCompleted = props.getProperty('SETUP_COMPLETED');
    } catch (e) {}
  }
  sheetRows.forEach(function(r) {
    if (r[0] && r[1] !== '' && r[1] !== null && r[1] !== undefined) obj[String(r[0])] = String(r[1]);
  });
  return obj;
}

function readOffers(ss) {
  return getRows(ss, 'Offers').map(function(r) {
    var act = String(r[7] || '').trim().toLowerCase();
    return {
      id: String(r[0] || '').trim(), title: String(r[1] || '').trim(), badge: String(r[2] || 'Special Offer').trim(),
      highlight: String(r[3] || '').trim(), startDate: fmtDateVal(r[4]), endDate: fmtDateVal(r[5]),
      details: String(r[6] || ''), active: ['no','false','0'].indexOf(act) === -1,
      discountType: String(r[8] || 'none').trim() || 'none',
      discountValue: Number(r[9]) || 0,
      minBill: Number(r[10]) || 0
    };
  }).filter(function(item) { return item.id && item.title; });
}

function escapeEmailHtml(s) {
  return String(s === undefined || s === null ? '' : s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function getEmailLogoAsset(ps, rName) {
  var rawLogo = String((ps && ps.restaurantLogo) || '').trim();
  if (!rawLogo) return { logoTdHtml: '', inlineImages: null };
  var imgStyle = 'display:block;width:44px;height:44px;border-radius:10px;background:#ffffff;padding:3px;object-fit:contain;border:1px solid rgba(255,255,255,0.5);';
  if (rawLogo.indexOf('data:image/') === 0 && rawLogo.indexOf(';base64,') !== -1) {
    try {
      var parts = rawLogo.split(';base64,');
      var mime = parts[0].replace('data:', '').trim() || 'image/png';
      var b64 = parts[1].trim();
      var ext = mime.indexOf('jpeg') !== -1 || mime.indexOf('jpg') !== -1 ? 'jpg' : 'png';
      var bytes = Utilities.base64Decode(b64);
      var blob = Utilities.newBlob(bytes, mime, 'restaurant_logo.' + ext);
      return {
        logoTdHtml: '<td width="54" valign="middle" style="padding-right:10px;"><img src="cid:restaurantLogo" alt="' + escapeEmailHtml(rName) + '" width="44" height="44" style="' + imgStyle + '" /></td>',
        inlineImages: { restaurantLogo: blob }
      };
    } catch (e) {
      return { logoTdHtml: '', inlineImages: null };
    }
  }
  if (rawLogo.indexOf('https://') === 0 || rawLogo.indexOf('http://') === 0) {
    return {
      logoTdHtml: '<td width="54" valign="middle" style="padding-right:10px;"><img src="' + escapeEmailHtml(rawLogo) + '" alt="' + escapeEmailHtml(rName) + '" width="44" height="44" style="' + imgStyle + '" /></td>',
      inlineImages: null
    };
  }
  return { logoTdHtml: '', inlineImages: null };
}

function sendBrandedMail(ss, to, subject, plainBody, opts) {
  var built = buildBrandedEmailPayload(ss, opts);
  var mailArgs = {
    to: to,
    subject: subject,
    body: plainBody,
    htmlBody: built.htmlBody
  };
  if (built.inlineImages) {
    mailArgs.inlineImages = built.inlineImages;
    try {
      MailApp.sendEmail(mailArgs);
      return;
    } catch (imgErr) {
      delete mailArgs.inlineImages;
      mailArgs.htmlBody = String(mailArgs.htmlBody || '').replace(built.logoTdHtml || '', '');
    }
  }
  try {
    MailApp.sendEmail(mailArgs);
  } catch (htmlErr) {
    MailApp.sendEmail({ to: to, subject: subject, body: plainBody });
  }
}

function buildBrandedEmailHtml(ss, opts) {
  return buildBrandedEmailPayload(ss, opts).htmlBody;
}

function buildBrandedEmailPayload(ss, opts) {
  var ps = readPublicSettings(ss);
  var priv = readOwnerPrivate(ss);
  var rName = String((opts && opts.restaurantOverride) || ps.restaurantName || priv.restaurantName || 'DineFlow QR');
  var logoAsset = getEmailLogoAsset(ps, rName);
  var ownerName = String(priv.ownerName || '').trim();
  var ownerEmail = String(priv.ownerEmail || '').trim();
  var badgeText = String((opts && opts.badge) || 'UPDATE');
  var badgeColor = String((opts && opts.badgeColor) || '#0d9488');
  var title = String((opts && opts.title) || rName);
  var intro = String((opts && opts.intro) || '');
  var bodyHtml = String((opts && opts.bodyHtml) || '');
  var footerParts = [];
  if (ownerName) footerParts.push('Owner: ' + escapeEmailHtml(ownerName));
  if (ownerEmail) footerParts.push(escapeEmailHtml(ownerEmail));
  if (ps.googleMapsReviewUrl) footerParts.push('<a href="' + escapeEmailHtml(ps.googleMapsReviewUrl) + '" style="color:#0d9488;text-decoration:none;font-weight:600;">Google Reviews</a>');
  if (ps.instagramUrl) footerParts.push('<a href="' + escapeEmailHtml(ps.instagramUrl) + '" style="color:#0d9488;text-decoration:none;font-weight:600;">Instagram</a>');
  var htmlOut = '<!DOCTYPE html><html><body style="margin:0;padding:0;background-color:#f1f5f9;font-family:-apple-system,BlinkMacSystemFont,Segoe UI,Roboto,Helvetica,Arial,sans-serif;">'
    + '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="background-color:#f1f5f9;padding:24px 12px;">'
    + '<tr><td align="center">'
    + '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="max-width:600px;background-color:#ffffff;border-radius:16px;overflow:hidden;border:1px solid #e2e8f0;">'
    + '<tr><td style="background-color:#0d9488;padding:22px 26px;color:#ffffff;">'
    + '<table role="presentation" width="100%" cellspacing="0" cellpadding="0"><tr>'
    + logoAsset.logoTdHtml
    + '<td valign="middle" style="font-size:20px;font-weight:800;letter-spacing:-0.3px;color:#ffffff;">' + escapeEmailHtml(rName) + '</td>'
    + '<td align="right" valign="middle"><span style="display:inline-block;background-color:' + escapeEmailHtml(badgeColor) + ';border:1px solid rgba(255,255,255,0.35);color:#ffffff;font-size:11px;font-weight:700;padding:4px 10px;border-radius:999px;letter-spacing:0.5px;">' + escapeEmailHtml(badgeText) + '</span></td>'
    + '</tr></table>'
    + '<div style="font-size:15px;font-weight:700;margin-top:10px;color:#ffffff;">' + escapeEmailHtml(title) + '</div>'
    + (intro ? '<div style="font-size:12px;color:#ccfbf1;margin-top:4px;line-height:1.45;">' + escapeEmailHtml(intro) + '</div>' : '')
    + '</td></tr>'
    + '<tr><td style="padding:24px 26px;">' + bodyHtml + '</td></tr>'
    + '<tr><td style="background-color:#f8fafc;border-top:1px solid #e2e8f0;padding:16px 26px;text-align:center;font-size:11px;color:#64748b;line-height:1.6;">'
    + '<div style="font-weight:700;color:#334155;">' + escapeEmailHtml(rName) + '</div>'
    + (footerParts.length ? '<div style="margin-top:4px;">' + footerParts.join(' &nbsp;&middot;&nbsp; ') + '</div>' : '')
    + '<div style="margin-top:6px;color:#94a3b8;">Automated email sent securely from your restaurant Google Sheet.</div>'
    + '</td></tr></table></td></tr></table></body></html>';
  return { htmlBody: htmlOut, inlineImages: logoAsset.inlineImages, logoTdHtml: logoAsset.logoTdHtml || '' };
}

function buildOrderItemsTableHtml(items, cur) {
  var rows = (items || []).map(function(i, idx) {
    var bg = idx % 2 === 0 ? '#ffffff' : '#f8fafc';
    var qty = Number(i.qty || 1);
    var price = Number(i.price || 0);
    var lineTotal = (price * qty).toFixed(2);
    return '<tr style="background-color:' + bg + ';">'
      + '<td style="padding:9px 12px;border-bottom:1px solid #e2e8f0;font-size:13px;color:#0f172a;font-weight:600;">' + escapeEmailHtml(i.name || 'Item') + '</td>'
      + '<td align="center" style="padding:9px 10px;border-bottom:1px solid #e2e8f0;font-size:13px;color:#334155;">' + qty + '</td>'
      + '<td align="right" style="padding:9px 12px;border-bottom:1px solid #e2e8f0;font-size:13px;color:#0f172a;font-weight:600;">' + escapeEmailHtml(cur) + lineTotal + '</td>'
      + '</tr>';
  }).join('');
  return '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="border:1px solid #e2e8f0;border-radius:10px;overflow:hidden;margin-top:10px;">'
    + '<tr style="background-color:#f1f5f9;">'
    + '<th align="left" style="padding:8px 12px;font-size:11px;color:#475569;text-transform:uppercase;border-bottom:1px solid #e2e8f0;">Item</th>'
    + '<th align="center" style="padding:8px 10px;font-size:11px;color:#475569;text-transform:uppercase;border-bottom:1px solid #e2e8f0;">Qty</th>'
    + '<th align="right" style="padding:8px 12px;font-size:11px;color:#475569;text-transform:uppercase;border-bottom:1px solid #e2e8f0;">Amount</th>'
    + '</tr>' + (rows || '<tr><td colspan="3" style="padding:12px;text-align:center;color:#94a3b8;font-size:12px;">No items</td></tr>') + '</table>';
}

function sendNewOrderEmail(ss, o, explicitEmail) {
  try {
    var priv = readOwnerPrivate(ss);
    if (String(priv.autoEmailOrders) === 'false') return { sent: false, reason: 'disabled' };
    var to = String(explicitEmail || priv.ownerEmail || safeEffectiveEmail() || '').trim();
    if (!to) return { sent: false, reason: 'no_email' };
    var ps = readPublicSettings(ss);
    var rName = String(ps.restaurantName || priv.restaurantName || 'DineFlow QR');
    var cur = String(ps.currency || '₹');
    var lines = (o.items || []).map(function(i) {
      return '  • ' + i.qty + ' x ' + i.name + ' (' + cur + (Number(i.price || 0) * Number(i.qty || 1)).toFixed(2) + ')';
    }).join('\n');
    var body = rName + ' — New Order Received\n'
      + '--------------------------------\n'
      + 'Order ID: ' + (o.id || '') + '\n'
      + 'Table: Table ' + (o.table || 1) + '\n'
      + 'Customer: ' + (o.customerName || 'Guest') + '\n'
      + 'WhatsApp: ' + (o.customerPhone || 'Not provided') + '\n'
      + (o.note ? 'Kitchen Note: ' + o.note + '\n' : '')
      + '\nItems:\n' + (lines || '  (No items)') + '\n'
      + '--------------------------------\n'
      + 'Subtotal: ' + cur + Number(o.subtotal || 0).toFixed(2) + '\n'
      + (Number(o.discount || 0) > 0 ? 'Offer Discount (' + (o.offerTitle || 'Offer') + '): -' + cur + Number(o.discount).toFixed(2) + '\n' : '')
      + 'Tax & Charges: ' + cur + Number(o.tax || 0).toFixed(2) + '\n'
      + 'FINAL PAYABLE: ' + cur + Number(o.total || 0).toFixed(2) + '\n';

    var metaHtml = '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:10px;padding:12px 14px;font-size:13px;color:#334155;">'
      + '<tr><td style="padding:3px 0;"><strong>Order ID:</strong> ' + escapeEmailHtml(o.id || '') + '</td><td align="right" style="padding:3px 0;"><strong>Table:</strong> Table ' + escapeEmailHtml(o.table || 1) + '</td></tr>'
      + '<tr><td style="padding:3px 0;"><strong>Customer:</strong> ' + escapeEmailHtml(o.customerName || 'Guest') + '</td><td align="right" style="padding:3px 0;"><strong>Phone:</strong> ' + escapeEmailHtml(o.customerPhone || 'Not provided') + '</td></tr>'
      + (o.note ? '<tr><td colspan="2" style="padding:6px 0 2px;color:#b45309;"><strong>Kitchen Note:</strong> ' + escapeEmailHtml(o.note) + '</td></tr>' : '')
      + '</table>';

    var totalsHtml = '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="margin-top:14px;font-size:13px;color:#334155;">'
      + '<tr><td style="padding:4px 0;">Subtotal</td><td align="right" style="padding:4px 0;">' + escapeEmailHtml(cur) + Number(o.subtotal || 0).toFixed(2) + '</td></tr>'
      + (Number(o.discount || 0) > 0 ? '<tr><td style="padding:4px 0;color:#059669;font-weight:600;">Offer Discount (' + escapeEmailHtml(o.offerTitle || 'Offer') + ')</td><td align="right" style="padding:4px 0;color:#059669;font-weight:600;">-' + escapeEmailHtml(cur) + Number(o.discount).toFixed(2) + '</td></tr>' : '')
      + '<tr><td style="padding:4px 0;">Taxes &amp; Charges</td><td align="right" style="padding:4px 0;">' + escapeEmailHtml(cur) + Number(o.tax || 0).toFixed(2) + '</td></tr>'
      + '<tr><td colspan="2" style="padding-top:10px;"><div style="background:#f0fdfa;border:1px solid #99f6e4;border-radius:10px;padding:12px 14px;display:flex;justify-content:space-between;">'
      + '<table role="presentation" width="100%" cellspacing="0" cellpadding="0"><tr><td style="font-size:14px;font-weight:800;color:#0f766e;">Final Payable Amount</td><td align="right" style="font-size:18px;font-weight:800;color:#0f766e;">' + escapeEmailHtml(cur) + Number(o.total || 0).toFixed(2) + '</td></tr></table>'
      + '</div></td></tr></table>';

    sendBrandedMail(
      ss,
      to,
      '[' + rName + '] New Order ' + (o.id || '') + ' — Table ' + (o.table || 1) + ' (' + cur + Number(o.total || 0).toFixed(2) + ')',
      body,
      {
        title: 'New Order Received — ' + (o.id || ''),
        badge: 'NEW ORDER',
        badgeColor: '#0f766e',
        intro: 'A new customer order has been placed at Table ' + (o.table || 1) + '.',
        bodyHtml: metaHtml + buildOrderItemsTableHtml(o.items || [], cur) + totalsHtml
      }
    );
    return { sent: true, to: to };
  } catch (mailErr) {
    return { sent: false, error: String(mailErr && mailErr.message ? mailErr.message : mailErr) };
  }
}

function sendApprovedModEmail(ss, payload, explicitEmail) {
  try {
    var priv = readOwnerPrivate(ss);
    if (String(priv.autoEmailOrders) === 'false') return { sent: false, reason: 'disabled' };
    var to = String(explicitEmail || priv.ownerEmail || safeEffectiveEmail() || '').trim();
    if (!to) return { sent: false, reason: 'no_email' };
    var modAlertId = String(payload.modAlertId || '').trim();
    if (!modAlertId) return { sent: false, reason: 'missing_mod_id' };
    var sp = PropertiesService.getScriptProperties();
    var dedupeKey = 'SENT_MOD_EMAIL_' + modAlertId.replace(/[^a-zA-Z0-9_-]/g, '').slice(0, 60);
    if (sp.getProperty(dedupeKey)) {
      return { sent: false, reason: 'already_sent' };
    }
    var o = payload.order || {};
    var origItems = Array.isArray(payload.originalItems) ? payload.originalItems : [];
    var ps = readPublicSettings(ss);
    var rName = String(ps.restaurantName || priv.restaurantName || 'DineFlow QR');
    var cur = String(ps.currency || '₹');
    var approvedAtStr = String(payload.approvedAtDisplay || Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'UTC', 'dd-MM-yyyy hh:mm a'));

    var origLines = origItems.map(function(i) {
      return '  • ' + i.qty + ' x ' + i.name + ' (' + cur + (Number(i.price || 0) * Number(i.qty || 1)).toFixed(2) + ')';
    }).join('\n');
    var newLines = (o.items || []).map(function(i) {
      return '  • ' + i.qty + ' x ' + i.name + ' (' + cur + (Number(i.price || 0) * Number(i.qty || 1)).toFixed(2) + ')';
    }).join('\n');

    var plainBody = rName + ' — Approved Order Modification\n'
      + '====================================\n'
      + 'Status: APPROVED BY OWNER\n'
      + 'Approved At: ' + approvedAtStr + '\n'
      + 'Order ID: ' + (o.id || '') + '\n'
      + 'Table: Table ' + (o.table || 1) + '\n'
      + 'Customer: ' + (o.customerName || 'Guest') + '\n\n'
      + 'Original Order Details:\n' + (origLines || '  (None)') + '\n\n'
      + 'Approved Modified Order Details:\n' + (newLines || '  (None)') + '\n'
      + '------------------------------------\n'
      + 'Updated Subtotal: ' + cur + Number(o.subtotal || 0).toFixed(2) + '\n'
      + (Number(o.discount || 0) > 0 ? 'Applied Offer (' + (o.offerTitle || 'Discount') + '): -' + cur + Number(o.discount).toFixed(2) + '\n' : '')
      + 'Updated Taxes & Charges: ' + cur + Number(o.tax || 0).toFixed(2) + '\n'
      + 'FINAL PAYABLE AMOUNT: ' + cur + Number(o.total || 0).toFixed(2) + '\n';

    var metaHtml = '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:10px;padding:12px 14px;font-size:13px;color:#334155;">'
      + '<tr><td style="padding:3px 0;"><strong>Order ID:</strong> ' + escapeEmailHtml(o.id || '') + '</td><td align="right" style="padding:3px 0;"><strong>Table:</strong> Table ' + escapeEmailHtml(o.table || 1) + '</td></tr>'
      + '<tr><td style="padding:3px 0;"><strong>Status:</strong> <span style="color:#059669;font-weight:700;">Approved by Owner</span></td><td align="right" style="padding:3px 0;"><strong>Approved:</strong> ' + escapeEmailHtml(approvedAtStr) + '</td></tr>'
      + '<tr><td colspan="2" style="padding:3px 0;"><strong>Customer:</strong> ' + escapeEmailHtml(o.customerName || 'Guest') + (o.customerPhone ? ' (' + escapeEmailHtml(o.customerPhone) + ')' : '') + '</td></tr>'
      + '</table>';

    var bodyHtml = metaHtml
      + '<div style="margin-top:16px;font-size:12px;font-weight:800;color:#64748b;text-transform:uppercase;letter-spacing:0.4px;">Original Order Details</div>'
      + buildOrderItemsTableHtml(origItems, cur)
      + '<div style="margin-top:16px;font-size:12px;font-weight:800;color:#0f766e;text-transform:uppercase;letter-spacing:0.4px;">Approved Modified Order Details</div>'
      + buildOrderItemsTableHtml(o.items || [], cur)
      + '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="margin-top:14px;font-size:13px;color:#334155;">'
      + '<tr><td style="padding:4px 0;">Updated Subtotal</td><td align="right" style="padding:4px 0;">' + escapeEmailHtml(cur) + Number(o.subtotal || 0).toFixed(2) + '</td></tr>'
      + (Number(o.discount || 0) > 0 ? '<tr><td style="padding:4px 0;color:#059669;font-weight:600;">Applied Offer / Discount (' + escapeEmailHtml(o.offerTitle || 'Offer') + ')</td><td align="right" style="padding:4px 0;color:#059669;font-weight:600;">-' + escapeEmailHtml(cur) + Number(o.discount).toFixed(2) + '</td></tr>' : '')
      + '<tr><td style="padding:4px 0;">Updated Taxes &amp; Additional Charges</td><td align="right" style="padding:4px 0;">' + escapeEmailHtml(cur) + Number(o.tax || 0).toFixed(2) + '</td></tr>'
      + '<tr><td colspan="2" style="padding-top:10px;"><div style="background:#f0fdfa;border:1px solid #99f6e4;border-radius:10px;padding:12px 14px;">'
      + '<table role="presentation" width="100%" cellspacing="0" cellpadding="0"><tr><td style="font-size:14px;font-weight:800;color:#0f766e;">Final Payable Amount</td><td align="right" style="font-size:18px;font-weight:800;color:#0f766e;">' + escapeEmailHtml(cur) + Number(o.total || 0).toFixed(2) + '</td></tr></table>'
      + '</div></td></tr></table>';

    sendBrandedMail(
      ss,
      to,
      '[' + rName + '] Modification Approved — ' + (o.id || '') + ' (Table ' + (o.table || 1) + ' · ' + cur + Number(o.total || 0).toFixed(2) + ')',
      plainBody,
      {
        title: 'Order Modification Approved — ' + (o.id || ''),
        badge: 'MODIFICATION APPROVED',
        badgeColor: '#059669',
        intro: 'Owner approved modification for Table ' + (o.table || 1) + '. Updated bill summary below.',
        bodyHtml: bodyHtml
      }
    );
    sp.setProperty(dedupeKey, String(Date.now()));
    return { sent: true, to: to };
  } catch (err) {
    return { sent: false, error: String(err && err.message ? err.message : err) };
  }
}

function generateSecureTableToken() {
  var seed = Utilities.getUuid() + '|' + Utilities.getUuid() + '|' + Date.now() + '|' + Math.random();
  var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, seed);
  return Utilities.base64EncodeWebSafe(digest).replace(/=+$/, '');
}

function tableToRow(t) {
  return [
    String(t.id || ''),
    Number(t.number) || 1,
    String(t.name || ('Table ' + (t.number || 1))),
    String(t.token || ''),
    t.active === false ? 'No' : 'Yes',
    Number(t.createdAt) || Date.now()
  ];
}

function readTables(ss, includeInactive) {
  return getRows(ss, 'Tables').map(function(r) {
    var act = String(r[4] || 'Yes').trim().toLowerCase();
    return {
      id: String(r[0] || '').trim(),
      number: Number(r[1]) || 1,
      name: String(r[2] || ('Table ' + (r[1] || 1))).trim(),
      token: String(r[3] || '').trim(),
      active: ['no','false','0'].indexOf(act) === -1,
      createdAt: Number(r[5]) || Date.now()
    };
  }).filter(function(t) { return t.id && t.token && (includeInactive || t.active); });
}

function ensureTablesSheet(ss) {
  try {
    var existing = readTables(ss, true);
    if (existing.length > 0) return existing.filter(function(t) { return t.active; });
    var lock = LockService.getScriptLock();
    var gotLock = false;
    try {
      gotLock = lock.tryLock(5000);
      var recheck = readTables(ss, true);
      if (recheck.length > 0) return recheck.filter(function(t) { return t.active; });
      var ps = readPublicSettings(ss);
      var initCount = Math.max(1, Math.min(500, Number(ps.tableCount) || 8));
      var rows = [];
      var activeList = [];
      for (var i = 1; i <= initCount; i++) {
        var tok = generateSecureTableToken();
        var tObj = { id: 'TBL-' + i + '-' + tok.slice(0, 6).toUpperCase(), number: i, name: 'Table ' + i, token: tok, active: true, createdAt: Date.now() };
        rows.push(tableToRow(tObj));
        activeList.push(tObj);
      }
      replaceSheet(ss, 'Tables', ['Table ID','Table Number','Name','Token','Active','CreatedAt'], rows);
      return activeList;
    } finally {
      if (gotLock) { try { lock.releaseLock(); } catch (le) {} }
    }
  } catch (tblErr) {
    return [];
  }
}

function findActiveTableByToken(ss, token) {
  var clean = String(token || '').trim();
  if (!clean) return null;
  var active = ensureTablesSheet(ss);
  for (var i = 0; i < active.length; i++) {
    if (String(active[i].token) === clean) return active[i];
  }
  return null;
}

function jsonOut(obj, cb) {
  var body = JSON.stringify(obj);
  if (cb) {
    return ContentService.createTextOutput(cb + '(' + body + ');').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JSON);
}

function fmtDateVal(v) {
  if (!v) return '';
  if (typeof v === 'string') {
    var cleaned = v.replace(/^'+/, '').trim();
    if (/^\d{4}-\d{2}-\d{2}/.test(cleaned)) return cleaned.slice(0, 10);
    return cleaned.slice(0, 10);
  }
  if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime())) {
    var tz = 'UTC';
    try { tz = Session.getScriptTimeZone() || 'UTC'; } catch (e) {}
    return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  }
  return String(v).replace(/^'+/, '').slice(0, 10);
}

function safeCellVal(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'string') {
    if (v.length > 48000) v = v.slice(0, 48000);
    // Prevent Google Sheets from treating phone numbers like "+91 9876543210" as formulas (#ERROR!)
    if (/^[+=@-]/.test(v) && !/^https?:\/\//i.test(v)) {
      return "'" + v;
    }
  }
  return v;
}

function cleanPhoneRead(v) {
  var s = String(v === null || v === undefined ? '' : v).replace(/^'+/, '').trim();
  if (/^#(ERROR|NAME|VALUE|REF|N\/A|DIV\/0)/i.test(s)) return '';
  return s;
}

function offerToRow(item) {
  var sd = String(item.startDate || '').replace(/^'+/, '').trim();
  var ed = String(item.endDate || '').replace(/^'+/, '').trim();
  return [String(item.id || ''), String(item.title || ''), String(item.badge || 'Special Offer'), String(item.highlight || ''),
    sd ? ("'" + sd) : '', ed ? ("'" + ed) : '', String(item.details || ''), item.active === false ? 'No' : 'Yes',
    String(item.discountType || 'none'), Number(item.discountValue) || 0, Number(item.minBill) || 0];
}

function orderToRow(o) {
  var od = String(o.date || '').replace(/^'+/, '').trim();
  return [String(o.id), od ? ("'" + od) : '', Number(o.table) || 1, String(o.customerName || ''), safeCellVal(String(o.customerPhone || '')),
    JSON.stringify(o.items || []), (o.items || []).map(function(i){ return i.qty + 'x ' + i.name; }).join(', '),
    String(o.note || ''), Number(o.subtotal) || 0, Number(o.tax) || 0, Number(o.total) || 0,
    String(o.status || 'New'), String(o.paymentStatus || 'Unpaid'), String(o.paymentMethod || 'Pending'), Number(o.createdAt) || Date.now(),
    Number(o.discount) || 0, String(o.offerTitle || '')];
}

function customerToRow(c) {
  return [String(c.id), String(c.name || ''), safeCellVal(String(c.phone || '')), c.whatsappOptIn ? 'Yes' : 'No',
    Number(c.visits) || 1, Number(c.totalSpent) || 0, Number(c.lastTable) || 1, String(c.lastVisit || ''), c.rating || '', String(c.feedback || '')];
}

function alertToRow(a) {
  return [String(a.id), String(a.type || 'waiter'), Number(a.table) || 1, String(a.customerName || ''),
    String(a.detail || ''), String(a.method || ''), a.resolved ? 'Yes' : 'No', Number(a.createdAt) || Date.now(),
    String(a.orderId || ''), a.proposedItems ? JSON.stringify(a.proposedItems) : ''];
}

function replaceSheet(ss, name, headers, rows) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getMaxColumns() < headers.length) {
    sh.insertColumnsAfter(sh.getMaxColumns(), headers.length - sh.getMaxColumns());
  }
  sh.clearContents();
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  if (rows && rows.length > 0) {
    var cleanRows = rows.map(function(r) {
      var out = [];
      for (var c = 0; c < headers.length; c++) out.push(safeCellVal(r[c]));
      return out;
    });
    sh.getRange(2, 1, cleanRows.length, headers.length).setValues(cleanRows);
  }
}

function upsertOrder(ss, o) {
  var headers = ['Order ID','Date','Table','Customer','WhatsApp','Items JSON','Items Summary','Note','Subtotal','Tax','Total','Order Status','Payment Status','Payment Mode','CreatedAt','Discount','Offer Applied'];
  var sh = ss.getSheetByName('Orders') || ss.insertSheet('Orders');
  if (sh.getMaxColumns() < headers.length) {
    sh.insertColumnsAfter(sh.getMaxColumns(), headers.length - sh.getMaxColumns());
  }
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  }
  var rows = getRows(ss, 'Orders');
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === String(o.id)) {
      sh.getRange(i + 2, 1, 1, headers.length).setValues([orderToRow(o)]);
      return;
    }
  }
  sh.appendRow(orderToRow(o));
}

function upsertCustomerRow(ss, c) {
  var headers = ['Customer ID','Name','WhatsApp','Active Lead','Visits','Total Spent','Last Table','Last Visit','Rating','Feedback'];
  var sh = ss.getSheetByName('Customers') || ss.insertSheet('Customers');
  if (sh.getMaxColumns() < headers.length) {
    sh.insertColumnsAfter(sh.getMaxColumns(), headers.length - sh.getMaxColumns());
  }
  if (sh.getLastRow() === 0) sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  var phoneKey = String(c.phone || '').replace(/\D/g, '');
  var rows = getRows(ss, 'Customers');
  for (var i = 0; i < rows.length; i++) {
    if (phoneKey.length >= 7 && String(rows[i][2]).replace(/\D/g, '') === phoneKey) {
      var updated = {
        id: String(rows[i][0]), name: c.name || String(rows[i][1]), phone: c.phone,
        whatsappOptIn: c.whatsappOptIn, visits: (Number(rows[i][4]) || 0) + 1,
        totalSpent: Number(rows[i][5]) || 0, lastTable: c.lastTable, lastVisit: c.lastVisit,
        rating: c.rating || rows[i][8] || '', feedback: c.feedback || rows[i][9] || ''
      };
      sh.getRange(i + 2, 1, 1, headers.length).setValues([customerToRow(updated)]);
      return;
    }
  }
  sh.appendRow(customerToRow(c));
}

function upsertAlert(ss, a) {
  var headers = ['Alert ID','Type','Table','Customer','Detail','Method','Resolved','CreatedAt','OrderId','ProposedJSON'];
  var sh = ss.getSheetByName('Alerts') || ss.insertSheet('Alerts');
  if (sh.getMaxColumns() < headers.length) {
    sh.insertColumnsAfter(sh.getMaxColumns(), headers.length - sh.getMaxColumns());
  }
  if (sh.getLastRow() === 0) sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  var rows = getRows(ss, 'Alerts');
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === String(a.id)) {
      sh.getRange(i + 2, 1, 1, headers.length).setValues([alertToRow(a)]);
      return;
    }
  }
  sh.appendRow(alertToRow(a));
}

function appendExpense(ss, ex) {
  var sh = ss.getSheetByName('Expenses') || ss.insertSheet('Expenses');
  if (sh.getLastRow() === 0) sh.appendRow(['Expense ID','Frequency','Date','Category','Description','Amount','Payment Mode']);
  sh.appendRow([ex.id, ex.frequency || 'Daily', ex.date, ex.category, ex.desc || '', ex.amount, ex.mode]);
}

function getRows(ss, name) {
  var sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2 || sh.getLastColumn() < 1) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
}

function readOrders(ss) {
  return getRows(ss, 'Orders').map(function(r) {
    var it = []; try { it = JSON.parse(r[5] || '[]'); } catch (e) {}
    return {
      id: String(r[0]), date: fmtDateVal(r[1]), table: Number(r[2]) || 1,
      customerName: String(r[3] || ''), customerPhone: cleanPhoneRead(r[4]),
      items: it, note: String(r[7] || ''), subtotal: Number(r[8]) || 0, tax: Number(r[9]) || 0,
      total: Number(r[10]) || 0, status: String(r[11] || 'New'),
      paymentStatus: String(r[12] || 'Unpaid'), paymentMethod: String(r[13] || 'Pending'),
      createdAt: Number(r[14]) || Date.now(),
      discount: Number(r[15]) || 0, offerTitle: String(r[16] || '')
    };
  });
}

function readCustomers(ss) {
  return getRows(ss, 'Customers').map(function(r) {
    return {
      id: String(r[0]), name: String(r[1] || ''), phone: cleanPhoneRead(r[2]),
      whatsappOptIn: String(r[3]) === 'Yes', visits: Number(r[4]) || 1, totalSpent: Number(r[5]) || 0,
      lastTable: Number(r[6]) || 1, lastVisit: fmtDateVal(r[7]),
      rating: r[8] ? Number(r[8]) : null, feedback: String(r[9] || '')
    };
  });
}

function readExpenses(ss) {
  return getRows(ss, 'Expenses').map(function(r) {
    return {
      id: String(r[0]), frequency: String(r[1] || 'Daily'), date: fmtDateVal(r[2]),
      category: String(r[3] || ''), desc: String(r[4] || ''), amount: Number(r[5]) || 0, mode: String(r[6] || 'Cash')
    };
  });
}

function readMenu(ss) {
  return getRows(ss, 'Menu').map(function(r) {
    var diet = String(r[5] || '').trim().toLowerCase();
    var isNonVeg = ['non-veg','nonveg','false','0','no'].indexOf(diet) !== -1;
    var cImg = String(r[9] || '').trim();
    var visRaw = String(r[10] === undefined || r[10] === null ? 'yes' : r[10]).trim().toLowerCase();
    var isVisible = ['no','false','0','hidden'].indexOf(visRaw) === -1;
    return {
      id: String(r[0]), name: String(r[1] || ''), category: String(r[2] || ''), subcategory: String(r[3] || ''),
      price: Number(r[4]) || 0, veg: !isNonVeg, available: String(r[6]) !== 'Sold Out',
      visible: isVisible,
      imageKey: String(r[7] || 'starter'), desc: String(r[8] || ''),
      customImage: cImg
    };
  });
}

function readAlerts(ss) {
  return getRows(ss, 'Alerts').map(function(r) {
    var prop = null; try { prop = r[9] ? JSON.parse(r[9]) : null; } catch (e) {}
    return {
      id: String(r[0]), type: String(r[1] || 'waiter'), table: Number(r[2]) || 1,
      customerName: String(r[3] || ''), detail: String(r[4] || ''), method: String(r[5] || ''),
      resolved: String(r[6]) === 'Yes', createdAt: Number(r[7]) || Date.now(),
      orderId: String(r[8] || ''), proposedItems: prop
    };
  });
}

function readPublicSettings(ss) {
  var obj = {};
  getRows(ss, 'Settings').forEach(function(r) {
    if (r[0]) {
      var k = String(r[0]);
      var v = r[1];
      if ((k === 'dialCode' || k === 'customDialCode') && typeof v === 'string') v = v.replace(/^'+/, '');
      obj[k] = v;
    }
  });
  return obj;
}