// Restaurant Orders + Uptime Monitor + Forge Social + Lawhati + Booking + CRM + Expenses — Apps Script web app
// Replace MONITOR_KEY below with the value in .monitor-key before deploying.
// Deploy as a NEW VERSION of the existing deployment so the URL stays the same.
var SPREADSHEET_ID = 'YOUR_GOOGLE_SHEET_ID';
var MONITOR_KEY = 'YOUR_MONITOR_KEY';

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function rowsAsObjects(sheet) {
  var values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  var headers = values[0];
  return values.slice(1).map(function (row) {
    var obj = {};
    headers.forEach(function (h, i) { obj[h] = row[i]; });
    return obj;
  });
}

function doPost(e) {
  var data = JSON.parse(e.postData.contents);
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  // --- Restaurant orders (existing behavior, unchanged) ---
  if (data.source === 'restaurant-n8n') {
    var sheet = ss.getSheetByName('orders');
    sheet.appendRow([
      data.order_id || '',
      data.time || new Date().toISOString(),
      data.chat_id || '',
      data.customer || '',
      data.items || '',
      data.total || 0,
      data.status || 'New'
    ]);
    var cell = sheet.getRange(sheet.getLastRow(), 3);
    cell.setNumberFormat('@').setValue(String(data.chat_id || ''));
    return jsonOut({ ok: true, order_id: data.order_id });
  }

  // --- Forge Social leads ---
  if (data.source === 'forge-social') {
    if (data.key !== MONITOR_KEY) {
      return jsonOut({ ok: false, error: 'bad key' });
    }
    if (data.action !== 'addLead') {
      return jsonOut({ ok: false, error: 'unknown action' });
    }
    var lead = data.lead || {};
    var leads = ss.getSheetByName('leads');
    if (!leads) {
      return jsonOut({ ok: false, error: 'leads tab not found' });
    }
    // Column order matches the leads tab header:
    // lead_id, time, client_id, source, channel, sender_id, sender_name,
    // message, intent, lead_class, needs_human, reply, status
    leads.appendRow([
      lead.lead_id || '',
      lead.time || new Date().toISOString(),
      lead.client_id || '',
      lead.source || '',
      lead.channel || '',
      lead.sender_id || '',
      lead.sender_name || '',
      lead.message || '',
      lead.intent || '',
      lead.lead_class || '',
      lead.needs_human === true,
      lead.reply || '',
      lead.status || 'new'
    ]);
    // Keep sender_id as text so numeric-looking IDs keep their exact form.
    var senderCell = leads.getRange(leads.getLastRow(), 6);
    senderCell.setNumberFormat('@').setValue(String(lead.sender_id || ''));
    return jsonOut({ ok: true, recorded: true, lead_id: lead.lead_id || '' });
  }

  // --- Lawhati (لوحتي) painting orders ---
  if (data.source === 'lawhati') {
    if (data.key !== MONITOR_KEY) {
      return jsonOut({ ok: false, error: 'bad key' });
    }
    var ordersSheet = ss.getSheetByName('lawhati_orders');
    var sessionsSheet = ss.getSheetByName('lawhati_sessions');
    if (!ordersSheet || !sessionsSheet) {
      return jsonOut({ ok: false, error: 'lawhati tabs not found' });
    }

    if (data.action === 'addLawhatiOrder') {
      var o = data.order || {};
      // Column order matches lawhati_orders header:
      // order_id, time, chat_id, customer_name, phone, address, size,
      // price, deposit, remaining, photo_file_id, description, status, notes
      ordersSheet.appendRow([
        o.order_id || '',
        o.time || new Date().toISOString(),
        o.chat_id || '',
        o.customer_name || '',
        o.phone || '',
        o.address || '',
        o.size || '',
        o.price || 0,
        o.deposit || 0,
        o.remaining || 0,
        o.photo_file_id || '',
        o.description || '',
        o.status || 'new',
        o.notes || ''
      ]);
      var lastRow = ordersSheet.getLastRow();
      // chat_id and phone as text so exact IDs / leading zeros survive.
      ordersSheet.getRange(lastRow, 3).setNumberFormat('@').setValue(String(o.chat_id || ''));
      ordersSheet.getRange(lastRow, 5).setNumberFormat('@').setValue(String(o.phone || ''));
      return jsonOut({ ok: true, recorded: true, order_id: o.order_id || '' });
    }

    if (data.action === 'getLawhatiOrders') {
      var allOrders = rowsAsObjects(ordersSheet);
      if (data.chat_id) {
        allOrders = allOrders.filter(function (r) {
          return String(r.chat_id) === String(data.chat_id);
        });
      }
      return jsonOut({ ok: true, orders: allOrders.slice(-50) });
    }

    if (data.action === 'updateLawhatiOrder') {
      var values = ordersSheet.getDataRange().getValues();
      var headers = values[0];
      for (var i = 1; i < values.length; i++) {
        if (String(values[i][0]) === String(data.order_id)) {
          var updates = data.updates || {};
          Object.keys(updates).forEach(function (field) {
            var col = headers.indexOf(field);
            if (col >= 0) ordersSheet.getRange(i + 1, col + 1).setValue(updates[field]);
          });
          return jsonOut({ ok: true, order_id: data.order_id });
        }
      }
      return jsonOut({ ok: false, error: 'order not found' });
    }

    if (data.action === 'getLawhatiStats') {
      var statsOrders = rowsAsObjects(ordersSheet);
      var stats = {
        total_orders: statsOrders.length,
        medium: 0, large: 0, with_photo: 0,
        by_status: {},
        total_sales: 0, total_deposits: 0, total_remaining: 0
      };
      statsOrders.forEach(function (r) {
        if (String(r.size) === 'وسط') stats.medium++;
        if (String(r.size) === 'كبير') stats.large++;
        if (r.photo_file_id) stats.with_photo++;
        var st = String(r.status || 'new');
        stats.by_status[st] = (stats.by_status[st] || 0) + 1;
        stats.total_sales += Number(r.price) || 0;
        stats.total_deposits += Number(r.deposit) || 0;
        stats.total_remaining += Number(r.remaining) || 0;
      });
      return jsonOut({ ok: true, stats: stats });
    }

    if (data.action === 'getLawhatiSession') {
      var sessions = rowsAsObjects(sessionsSheet);
      for (var s = 0; s < sessions.length; s++) {
        if (String(sessions[s].chat_id) === String(data.chat_id)) {
          return jsonOut({ ok: true, session: sessions[s] });
        }
      }
      return jsonOut({ ok: true, session: null });
    }

    if (data.action === 'setLawhatiSession') {
      var sValues = sessionsSheet.getDataRange().getValues();
      var row = [String(data.chat_id || ''), data.step || 'idle',
        JSON.stringify(data.data || {}), new Date().toISOString()];
      for (var j = 1; j < sValues.length; j++) {
        if (String(sValues[j][0]) === String(data.chat_id)) {
          sessionsSheet.getRange(j + 1, 1, 1, 4).setValues([row]);
          sessionsSheet.getRange(j + 1, 1).setNumberFormat('@').setValue(String(data.chat_id || ''));
          return jsonOut({ ok: true });
        }
      }
      sessionsSheet.appendRow(row);
      sessionsSheet.getRange(sessionsSheet.getLastRow(), 1)
        .setNumberFormat('@').setValue(String(data.chat_id || ''));
      return jsonOut({ ok: true });
    }

    if (data.action === 'clearLawhatiSession') {
      var cValues = sessionsSheet.getDataRange().getValues();
      for (var k = 1; k < cValues.length; k++) {
        if (String(cValues[k][0]) === String(data.chat_id)) {
          sessionsSheet.deleteRow(k + 1);
          return jsonOut({ ok: true, cleared: true });
        }
      }
      return jsonOut({ ok: true, cleared: false });
    }

    return jsonOut({ ok: false, error: 'unknown action' });
  }


  // --- Booking assistant (عيادة ديمو) ---
  if (data.source === 'booking') {
    if (data.key !== MONITOR_KEY) return jsonOut({ ok: false, error: 'bad key' });
    var bSheet = ss.getSheetByName('bookings');
    var bSessions = ss.getSheetByName('booking_sessions');
    if (!bSheet || !bSessions) return jsonOut({ ok: false, error: 'booking tabs not found' });

    if (data.action === 'addBooking') {
      var b = data.booking || {};
      // Server-side double-booking guard: same date + slot, still confirmed.
      var existing = rowsAsObjects(bSheet);
      for (var x = 0; x < existing.length; x++) {
        if (String(existing[x].date) === String(b.date) &&
            String(existing[x].time_slot) === String(b.time_slot) &&
            String(existing[x].status) === 'confirmed') {
          return jsonOut({ ok: false, error: 'slot_taken' });
        }
      }
      // booking_id,time,chat_id,customer_name,phone,service,date,time_slot,status,notes,reminded
      bSheet.appendRow([b.booking_id||'', b.time||new Date().toISOString(), b.chat_id||'',
        b.customer_name||'', b.phone||'', b.service||'', b.date||'', b.time_slot||'',
        b.status||'confirmed', b.notes||'', b.reminded===true]);
      var lr = bSheet.getLastRow();
      bSheet.getRange(lr,3).setNumberFormat('@').setValue(String(b.chat_id||''));
      bSheet.getRange(lr,5).setNumberFormat('@').setValue(String(b.phone||''));
      bSheet.getRange(lr,7).setNumberFormat('@').setValue(String(b.date||''));
      bSheet.getRange(lr,8).setNumberFormat('@').setValue(String(b.time_slot||''));
      return jsonOut({ ok: true, recorded: true, booking_id: b.booking_id||'' });
    }
    if (data.action === 'getBookings') {
      var all = rowsAsObjects(bSheet);
      if (data.chat_id) all = all.filter(function(r){ return String(r.chat_id)===String(data.chat_id); });
      if (data.date) all = all.filter(function(r){ return String(r.date)===String(data.date); });
      if (data.status) all = all.filter(function(r){ return String(r.status)===String(data.status); });
      return jsonOut({ ok: true, bookings: all.slice(-200) });
    }
    if (data.action === 'updateBooking') {
      var vals = bSheet.getDataRange().getValues(); var heads = vals[0];
      for (var i=1;i<vals.length;i++) {
        if (String(vals[i][0])===String(data.booking_id)) {
          var up = data.updates||{};
          Object.keys(up).forEach(function(f){ var c=heads.indexOf(f);
            if (c>=0) bSheet.getRange(i+1,c+1).setValue(up[f]); });
          return jsonOut({ ok:true, booking_id:data.booking_id });
        }
      }
      return jsonOut({ ok:false, error:'booking not found' });
    }
    if (data.action === 'getBookingStats') {
      var rows = rowsAsObjects(bSheet);
      var tz = 'Africa/Cairo';
      var today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
      var tom = Utilities.formatDate(new Date(Date.now()+86400000), tz, 'yyyy-MM-dd');
      var prices = { 'كشف':300, 'متابعة':150, 'تحاليل':200 };
      var st = { total_bookings: rows.length, by_service:{}, by_status:{},
                 today:0, tomorrow:0, revenue_confirmed:0 };
      rows.forEach(function(r){
        st.by_service[String(r.service)] = (st.by_service[String(r.service)]||0)+1;
        st.by_status[String(r.status||'confirmed')] = (st.by_status[String(r.status||'confirmed')]||0)+1;
        if (String(r.date)===today) st.today++;
        if (String(r.date)===tom) st.tomorrow++;
        if (String(r.status)==='confirmed') st.revenue_confirmed += prices[String(r.service)]||0;
      });
      return jsonOut({ ok:true, stats:st });
    }
    if (data.action === 'getBookingSession') {
      var ssRows = rowsAsObjects(bSessions);
      for (var s=0;s<ssRows.length;s++)
        if (String(ssRows[s].chat_id)===String(data.chat_id))
          return jsonOut({ ok:true, session:ssRows[s] });
      return jsonOut({ ok:true, session:null });
    }
    if (data.action === 'setBookingSession') {
      var sv = bSessions.getDataRange().getValues();
      var row = [String(data.chat_id||''), data.step||'idle',
        JSON.stringify(data.data||{}), new Date().toISOString()];
      for (var j=1;j<sv.length;j++) if (String(sv[j][0])===String(data.chat_id)) {
        bSessions.getRange(j+1,1,1,4).setValues([row]);
        bSessions.getRange(j+1,1).setNumberFormat('@').setValue(String(data.chat_id||''));
        return jsonOut({ ok:true });
      }
      bSessions.appendRow(row);
      bSessions.getRange(bSessions.getLastRow(),1).setNumberFormat('@').setValue(String(data.chat_id||''));
      return jsonOut({ ok:true });
    }
    if (data.action === 'clearBookingSession') {
      var cv = bSessions.getDataRange().getValues();
      for (var k=1;k<cv.length;k++) if (String(cv[k][0])===String(data.chat_id)) {
        bSessions.deleteRow(k+1); return jsonOut({ ok:true, cleared:true });
      }
      return jsonOut({ ok:true, cleared:false });
    }
    return jsonOut({ ok:false, error:'unknown action' });
  }


  // --- CRM lead follow-up ---
  if (data.source === 'crm') {
    if (data.key !== MONITOR_KEY) return jsonOut({ ok: false, error: 'bad key' });
    var cSheet = ss.getSheetByName('crm_leads');
    var cSessions = ss.getSheetByName('crm_sessions');
    if (!cSheet || !cSessions) return jsonOut({ ok: false, error: 'crm tabs not found' });

    if (data.action === 'addCrmLead') {
      var l = data.lead || {};
      // lead_id,time,chat_id,name,phone,interest,lead_class,status,last_contact,followup1_sent,followup2_sent,notes
      cSheet.appendRow([l.lead_id||'', l.time||new Date().toISOString(), l.chat_id||'',
        l.name||'', l.phone||'', l.interest||'', l.lead_class||'cold',
        l.status||'new', l.last_contact||new Date().toISOString(),
        l.followup1_sent===true, l.followup2_sent===true, l.notes||'']);
      var lr = cSheet.getLastRow();
      cSheet.getRange(lr,3).setNumberFormat('@').setValue(String(l.chat_id||''));
      cSheet.getRange(lr,5).setNumberFormat('@').setValue(String(l.phone||''));
      return jsonOut({ ok: true, recorded: true, lead_id: l.lead_id||'' });
    }
    if (data.action === 'getCrmLeads') {
      var all = rowsAsObjects(cSheet);
      if (data.chat_id) all = all.filter(function(r){ return String(r.chat_id)===String(data.chat_id); });
      if (data.status) all = all.filter(function(r){ return String(r.status)===String(data.status); });
      if (data.lead_class) all = all.filter(function(r){ return String(r.lead_class)===String(data.lead_class); });
      return jsonOut({ ok: true, leads: all.slice(-500) });
    }
    if (data.action === 'updateCrmLead') {
      var vals = cSheet.getDataRange().getValues(); var heads = vals[0];
      for (var i=1;i<vals.length;i++) {
        if (String(vals[i][0])===String(data.lead_id)) {
          var up = data.updates||{};
          Object.keys(up).forEach(function(f){ var c=heads.indexOf(f);
            if (c>=0) cSheet.getRange(i+1,c+1).setValue(up[f]); });
          return jsonOut({ ok:true, lead_id:data.lead_id });
        }
      }
      return jsonOut({ ok:false, error:'lead not found' });
    }
    if (data.action === 'getCrmStats') {
      var rows = rowsAsObjects(cSheet);
      var st = { total_leads: rows.length, by_class:{}, by_status:{},
                 followup1_sent:0, followup2_sent:0, hot_open:0 };
      rows.forEach(function(r){
        st.by_class[String(r.lead_class)] = (st.by_class[String(r.lead_class)]||0)+1;
        st.by_status[String(r.status||'new')] = (st.by_status[String(r.status||'new')]||0)+1;
        if (r.followup1_sent===true || String(r.followup1_sent)==='TRUE') st.followup1_sent++;
        if (r.followup2_sent===true || String(r.followup2_sent)==='TRUE') st.followup2_sent++;
        if (String(r.lead_class)==='hot' && ['converted','lost'].indexOf(String(r.status))<0) st.hot_open++;
      });
      return jsonOut({ ok:true, stats:st });
    }
    if (data.action === 'getCrmSession') {
      var ssRows = rowsAsObjects(cSessions);
      for (var s=0;s<ssRows.length;s++)
        if (String(ssRows[s].chat_id)===String(data.chat_id))
          return jsonOut({ ok:true, session:ssRows[s] });
      return jsonOut({ ok:true, session:null });
    }
    if (data.action === 'setCrmSession') {
      var sv = cSessions.getDataRange().getValues();
      var row = [String(data.chat_id||''), data.step||'idle',
        JSON.stringify(data.data||{}), new Date().toISOString()];
      for (var j=1;j<sv.length;j++) if (String(sv[j][0])===String(data.chat_id)) {
        cSessions.getRange(j+1,1,1,4).setValues([row]);
        cSessions.getRange(j+1,1).setNumberFormat('@').setValue(String(data.chat_id||''));
        return jsonOut({ ok:true });
      }
      cSessions.appendRow(row);
      cSessions.getRange(cSessions.getLastRow(),1).setNumberFormat('@').setValue(String(data.chat_id||''));
      return jsonOut({ ok:true });
    }
    if (data.action === 'clearCrmSession') {
      var cv = cSessions.getDataRange().getValues();
      for (var k=1;k<cv.length;k++) if (String(cv[k][0])===String(data.chat_id)) {
        cSessions.deleteRow(k+1); return jsonOut({ ok:true, cleared:true });
      }
      return jsonOut({ ok:true, cleared:false });
    }
    return jsonOut({ ok:false, error:'unknown action' });
  }


  // --- Invoices / Expenses ---
  if (data.source === 'expenses') {
    if (data.key !== MONITOR_KEY) return jsonOut({ ok: false, error: 'bad key' });
    var eSheet = ss.getSheetByName('expenses');
    var eSessions = ss.getSheetByName('expense_sessions');
    if (!eSheet || !eSessions) return jsonOut({ ok: false, error: 'expenses tabs not found' });
    if (data.action === 'addExpense') {
      var e = data.entry || {};
      // entry_id,time,chat_id,type,amount,category,note,photo_file_id,date,status
      eSheet.appendRow([e.entry_id||'', e.time||new Date().toISOString(), e.chat_id||'',
        e.type||'expense', Number(e.amount)||0, e.category||'أخرى', e.note||'',
        e.photo_file_id||'', e.date||'', e.status||'recorded']);
      var lr = eSheet.getLastRow();
      eSheet.getRange(lr,3).setNumberFormat('@').setValue(String(e.chat_id||''));
      eSheet.getRange(lr,8).setNumberFormat('@').setValue(String(e.photo_file_id||''));
      eSheet.getRange(lr,9).setNumberFormat('@').setValue(String(e.date||''));
      return jsonOut({ ok: true, recorded: true, entry_id: e.entry_id||'' });
    }
    if (data.action === 'getExpenses') {
      var all = rowsAsObjects(eSheet);
      if (data.chat_id) all = all.filter(function(r){ return String(r.chat_id)===String(data.chat_id); });
      if (data.type) all = all.filter(function(r){ return String(r.type)===String(data.type); });
      if (data.month) all = all.filter(function(r){ return String(r.date).slice(0,7)===String(data.month); });
      return jsonOut({ ok: true, entries: all.slice(-500) });
    }
    if (data.action === 'updateExpense') {
      var vals = eSheet.getDataRange().getValues(); var heads = vals[0];
      for (var i=1;i<vals.length;i++) {
        if (String(vals[i][0])===String(data.entry_id)) {
          var up = data.updates||{};
          Object.keys(up).forEach(function(f){ var c=heads.indexOf(f);
            if (c>=0) eSheet.getRange(i+1,c+1).setValue(up[f]); });
          return jsonOut({ ok:true, entry_id:data.entry_id });
        }
      }
      return jsonOut({ ok:false, error:'entry not found' });
    }
    if (data.action === 'getExpenseStats') {
      var rows = rowsAsObjects(eSheet);
      var month = data.month ? String(data.month)
        : Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyy-MM');
      var st = { total_entries: rows.length, total_expenses:0, total_invoices:0,
        expense_count:0, invoice_count:0, with_photo:0, net:0,
        month: month, month_expenses:0, month_invoices:0, by_category:{} };
      rows.forEach(function(r){
        var amt = Number(r.amount)||0;
        if (String(r.type)==='invoice') { st.total_invoices+=amt; st.invoice_count++; }
        else { st.total_expenses+=amt; st.expense_count++; }
        if (r.photo_file_id) st.with_photo++;
        if (String(r.date).slice(0,7)===month) {
          if (String(r.type)==='invoice') st.month_invoices+=amt;
          else st.month_expenses+=amt;
          st.by_category[String(r.category||'أخرى')] =
            (st.by_category[String(r.category||'أخرى')]||0)+amt;
        }
      });
      st.net = st.total_invoices - st.total_expenses;
      return jsonOut({ ok:true, stats:st });
    }
    if (data.action === 'getExpenseSession') {
      var ssRows = rowsAsObjects(eSessions);
      for (var s=0;s<ssRows.length;s++)
        if (String(ssRows[s].chat_id)===String(data.chat_id))
          return jsonOut({ ok:true, session:ssRows[s] });
      return jsonOut({ ok:true, session:null });
    }
    if (data.action === 'setExpenseSession') {
      var sv = eSessions.getDataRange().getValues();
      var row = [String(data.chat_id||''), data.step||'idle',
        JSON.stringify(data.data||{}), new Date().toISOString()];
      for (var j=1;j<sv.length;j++) if (String(sv[j][0])===String(data.chat_id)) {
        eSessions.getRange(j+1,1,1,4).setValues([row]);
        eSessions.getRange(j+1,1).setNumberFormat('@').setValue(String(data.chat_id||''));
        return jsonOut({ ok:true });
      }
      eSessions.appendRow(row);
      eSessions.getRange(eSessions.getLastRow(),1).setNumberFormat('@').setValue(String(data.chat_id||''));
      return jsonOut({ ok:true });
    }
    if (data.action === 'clearExpenseSession') {
      var cv = eSessions.getDataRange().getValues();
      for (var k=1;k<cv.length;k++) if (String(cv[k][0])===String(data.chat_id)) {
        eSessions.deleteRow(k+1); return jsonOut({ ok:true, cleared:true });
      }
      return jsonOut({ ok:true, cleared:false });
    }
    return jsonOut({ ok:false, error:'unknown action' });
  }

  // --- Uptime monitor ---
  if (data.source !== 'uptime-monitor' || data.key !== MONITOR_KEY) {
    return jsonOut({ ok: false, error: 'bad source' });
  }

  if (data.action === 'getState') {
    // services + recent checks (last 2000) + incidents, for streak/incident logic
    var checks = rowsAsObjects(ss.getSheetByName('checks'));
    return jsonOut({
      ok: true,
      services: rowsAsObjects(ss.getSheetByName('services')),
      checks: checks.slice(-2000),
      incidents: rowsAsObjects(ss.getSheetByName('incidents'))
    });
  }

  if (data.action === 'logChecks') {
    var cs = ss.getSheetByName('checks');
    (data.checks || []).forEach(function (c) {
      cs.appendRow([c.time, c.service, c.status_code, c.response_ms, c.ok, c.error || '']);
    });
    return jsonOut({ ok: true, logged: (data.checks || []).length });
  }

  if (data.action === 'openIncident') {
    ss.getSheetByName('incidents').appendRow([
      data.id, data.service, data.opened_at, '', '', data.cause || ''
    ]);
    return jsonOut({ ok: true, id: data.id });
  }

  if (data.action === 'closeIncident') {
    var inc = ss.getSheetByName('incidents');
    var values = inc.getDataRange().getValues();
    for (var i = 1; i < values.length; i++) {
      if (String(values[i][0]) === String(data.id)) {
        inc.getRange(i + 1, 4).setValue(data.closed_at);
        inc.getRange(i + 1, 5).setValue(data.duration_min);
        return jsonOut({ ok: true, id: data.id });
      }
    }
    return jsonOut({ ok: false, error: 'incident not found' });
  }

  return jsonOut({ ok: false, error: 'unknown action' });
}
