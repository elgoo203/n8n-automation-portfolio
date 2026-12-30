// Restaurant Orders + Uptime Monitor + Forge Social — Apps Script web app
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
