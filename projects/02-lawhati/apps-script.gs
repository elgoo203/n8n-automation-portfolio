// Restaurant Orders + Uptime Monitor + Forge Social + Lawhati — Apps Script web app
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
