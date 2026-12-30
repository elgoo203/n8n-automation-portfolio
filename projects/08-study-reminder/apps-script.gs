// Study Reminder branch — insert inside doPost(e) BEFORE the uptime-monitor
// branch (same generic style as crm/expenses/support/store).
// Assumes ss, data, jsonOut(), rowsAsObjects(), MONITOR_KEY already exist.
// NOT deployed yet.
if (data.source === 'study') {
  if (data.key !== MONITOR_KEY) return jsonOut({ ok:false, error:'bad key' });
  var NOW = new Date().toISOString();
  var sheet = ss.getSheetByName('study_exams'), sess = ss.getSheetByName('study_sessions');
  if (!sheet || !sess) return jsonOut({ ok:false, error:'study tabs not found' });
  var A = data.action;
  function isTrue(v){ return v === true || String(v) === 'TRUE'; }
  if (A === 'addExam') {
    var e = data.exam || {};
    // exam_id,time,chat_id,subject,exam_date,status,reminder_sent,notes
    sheet.appendRow([e.exam_id||'', e.time||NOW, e.chat_id||'', e.subject||'',
      e.exam_date||'', e.status||'scheduled', e.reminder_sent===true, e.notes||'']);
    var lr = sheet.getLastRow();
    sheet.getRange(lr,3).setNumberFormat('@').setValue(String(e.chat_id||''));
    sheet.getRange(lr,5).setNumberFormat('@').setValue(String(e.exam_date||''));
    return jsonOut({ ok:true, recorded:true, exam_id:e.exam_id||'' });
  }
  if (A === 'getExams') {
    var all = rowsAsObjects(sheet);
    if (data.chat_id) all = all.filter(function(r){ return String(r.chat_id)===String(data.chat_id); });
    if (data.status) all = all.filter(function(r){ return String(r.status)===String(data.status); });
    return jsonOut({ ok:true, exams: all.slice(-500) });
  }
  if (A === 'updateExam') {
    var vals = sheet.getDataRange().getValues(), heads = vals[0];
    for (var i=1;i<vals.length;i++) {
      if (String(vals[i][0]) !== String(data.exam_id)) continue;
      var up = data.updates || {};
      Object.keys(up).forEach(function(f){ var c=heads.indexOf(f);
        if (c>=0) sheet.getRange(i+1,c+1).setValue(up[f]); });
      return jsonOut({ ok:true, exam_id:data.exam_id });
    }
    return jsonOut({ ok:false, error:'exam not found' });
  }
  if (A === 'getStudyStats') {
    var rows = rowsAsObjects(sheet);
    var today = Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyy-MM-dd');
    var tmr = new Date(); tmr.setDate(tmr.getDate()+1);
    var tomorrow = Utilities.formatDate(tmr, 'Africa/Cairo', 'yyyy-MM-dd');
    var st = { total_exams:rows.length, upcoming:0, reminders_sent:0, tomorrow:0, by_status:{} };
    rows.forEach(function(r){
      var s = String(r.status||'scheduled');
      st.by_status[s] = (st.by_status[s]||0)+1;
      if (s==='scheduled' && String(r.exam_date).slice(0,10) >= today) st.upcoming++;
      if (s==='scheduled' && String(r.exam_date).slice(0,10) === tomorrow) st.tomorrow++;
      if (isTrue(r.reminder_sent)) st.reminders_sent++;
    });
    return jsonOut({ ok:true, stats:st });
  }
  if (A === 'getStudySession') {
    var srows = rowsAsObjects(sess);
    for (var s=0;s<srows.length;s++)
      if (String(srows[s].chat_id)===String(data.chat_id))
        return jsonOut({ ok:true, session:srows[s] });
    return jsonOut({ ok:true, session:null });
  }
  if (A === 'setStudySession') {
    var sv = sess.getDataRange().getValues();
    var row = [String(data.chat_id||''), data.step||'idle',
               JSON.stringify(data.data||{}), NOW];
    for (var j=1;j<sv.length;j++)
      if (String(sv[j][0])===String(data.chat_id)) {
        sess.getRange(j+1,1,1,4).setValues([row]);
        sess.getRange(j+1,1).setNumberFormat('@').setValue(row[0]);
        return jsonOut({ ok:true });
      }
    sess.appendRow(row);
    sess.getRange(sess.getLastRow(),1).setNumberFormat('@').setValue(row[0]);
    return jsonOut({ ok:true });
  }
  if (A === 'clearStudySession') {
    var cv = sess.getDataRange().getValues();
    for (var k=1;k<cv.length;k++)
      if (String(cv[k][0])===String(data.chat_id)) {
        sess.deleteRow(k+1);
        return jsonOut({ ok:true, cleared:true });
      }
    return jsonOut({ ok:true, cleared:false });
  }
  return jsonOut({ ok:false, error:'unknown action' });
}
