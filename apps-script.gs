/**
 * AI Video Library logger.
 * @OnlyCurrentDoc  (this script can only touch the spreadsheet it is attached to)
 *
 * It only ADDS rows. It cannot read, change or delete anything.
 */
var ID = /^[A-Za-z0-9_-]{11}$/;
var KEY = 'PASTE-YOUR-PRIVATE-KEY-HERE'; // only devices opened with this key can log

function doPost(e) {
  try {
    var d = JSON.parse(e.postData.contents);
    if (!d || d.key !== KEY) return reply('ignored');
    var t = function (v, n) { return String(v == null ? '' : v).slice(0, n || 200); };
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (d.type === 'note') {
      var text = t(d.text, 4000).trim();
      if (!text) return reply('ignored');
      var hasVid = ID.test(String(d.videoId || ''));
      sheet(ss, 'Notes', ['When', 'Kind', 'Note', 'Video', 'At (min:sec)', 'Device', 'Video link'])
        .appendRow([new Date(), t(d.kind, 30), text, hasVid ? t(d.title) : '', hasVid ? t(d.at, 10) : '', t(d.device, 20),
          hasVid ? 'https://youtu.be/' + d.videoId + (d.secs ? '?t=' + Math.floor(Number(d.secs) || 0) : '') : '']);
      return reply('ok');
    }
    if (!ID.test(String(d.videoId || ''))) return reply('ignored');
    if (d.type === 'watch') {
      var secs = Math.max(0, Math.min(Number(d.seconds) || 0, 6 * 3600));
      sheet(ss, 'Watch log', ['When', 'Video', 'Creator', 'Topics', 'Minutes watched', '% of video', 'Finished', 'Device', 'Video link'])
        .appendRow([new Date(), t(d.title), t(d.creator), t(d.topics), Math.round(secs / 6) / 10,
          Math.max(0, Math.min(Number(d.percent) || 0, 100)), d.completed ? 'Yes' : 'No', t(d.device, 20),
          'https://youtu.be/' + d.videoId]);
    } else if (d.type === 'card') {
      var r = d.rating === 'got' ? 'Got it' : d.rating === 'again' ? 'Review again' : '';
      if (!r) return reply('ignored');
      sheet(ss, 'Study log', ['When', 'Video', 'Question', 'Rating', 'Device'])
        .appendRow([new Date(), t(d.title), t(d.question, 300), r, t(d.device, 20)]);
    } else {
      return reply('ignored');
    }
    return reply('ok');
  } catch (err) {
    return reply('error');
  }
}

function sheet(ss, name, headers) {
  var s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    s.appendRow(headers);
    s.setFrozenRows(1);
    s.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  }
  return s;
}

function reply(msg) {
  return ContentService.createTextOutput(msg);
}
