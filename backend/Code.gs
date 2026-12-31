// name: [day, fee, perHead, maxMembers, cap, slot]. cap 0 = unlimited
const E = {
 'Hands-on Robotics Workshop':[1,350,1,1,50],'COE EV & HV Workshop':[1,350,1,1,50],'Bosch Industry Workshop':[1,500,1,1,50],
 'Line Follower':[1,800,0,3,15],'Robo Race':[1,1000,0,4,15],'Robo Soccer':[1,1000,0,4,16],
 'Project Expo':[2,350,1,3,0,'FN'],'FUSION FORGE':[2,350,1,2,0,'FN'],'Idea Pitch':[2,350,1,3,0,'FN'],
 'Memory Master':[2,250,1,2,0,'FN'],'Word Rush':[2,250,1,2,0,'FN'],'Quiz to Bid':[2,350,1,3,0,'AN'],
 'Riddle Circuit Build':[2,350,1,2,0,'AN'],'IPL Auction':[2,250,1,3,0,'AN'],'Lyric Decode':[2,250,1,2,0,'AN']};
const MIN = {};
MIN['Line Follower'] = 2;
MIN['Robo Race'] = 4;
MIN['Robo Soccer'] = 4;
MIN['Project Expo'] = 2;
MIN['FUSION FORGE'] = 2;
MIN['Idea Pitch'] = 2;
MIN['Memory Master'] = 1;
MIN['Word Rush'] = 1;
MIN['Quiz to Bid'] = 2;
MIN['Riddle Circuit Build'] = 2;
MIN['IPL Auction'] = 2;
MIN['Lyric Decode'] = 2;
const OPEN = new Date('2027-01-05T00:00:00+05:30'), CLOSE = new Date('2027-02-18T23:59:59+05:30');
const TESTING = true; // set false before going live

function sheet() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName('Registrations');
  if (!s) { s = ss.insertSheet('Registrations');
    s.appendRow(['ID','Time','Name','Email','Phone','College','Events','Members','Amount','UTR','Status']); }
  return s;
}
const json = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const clean = v => String(v || '').trim().slice(0, 300).replace(/^[=+\-@]/, "'$&"); // blocks formula injection

function seats(rows) {
  const n = {};
  rows.filter(r => r[10] !== 'Rejected').forEach(r => String(r[6]).split(', ').forEach(e => n[e] = (n[e] || 0) + 1));
  return n;
}
function doGet() {
  const used = seats(sheet().getDataRange().getValues().slice(1)), left = {};
  for (const k in E) if (E[k][4]) left[k] = Math.max(0, E[k][4] - (used[k] || 0));
  return json({ left });
}
function doPost(req) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const d = JSON.parse(req.postData.contents), now = new Date();
    if (!TESTING && (now < OPEN || now > CLOSE)) throw 'Registration is closed.';
    const ev = [...new Set(d.events || [])];
    if (!ev.length || !ev.every(e => E[e])) throw 'Select valid events.';
    if (new Set(ev.map(e => E[e][0])).size > 1) throw 'Each pass covers one day only.';
    const slots = ev.map(e => E[e][5] || e);
    if (E[ev[0]][0] === 2 && new Set(slots).size !== slots.length) throw 'Pick only one event per session.';
    const members = d.members.map(clean).filter(String), size = members.length + 1;
    if (ev.some(e => size > E[e][3] || size < (MIN[e] || 1))) throw 'Team size does not fit a selected event.';
    if (!clean(d.name) || !clean(d.college) || !/^\S+@\S+\.\S+$/.test(d.email) || !/^\d{10}$/.test(d.phone)) throw 'Check your name, college, email and 10-digit phone.';
    if (!/^\d{12}$/.test(d.utr)) throw 'UTR must be 12 digits.';
    const s = sheet(), rows = s.getDataRange().getValues().slice(1), used = seats(rows);
    if (rows.some(r => String(r[9]) === d.utr)) throw 'This UTR is already used.';
    const full = ev.find(e => E[e][4] && (used[e] || 0) >= E[e][4]);
    if (full) throw full + ' is full.';
    let base = ev.reduce((t, e) => t + E[e][1] * (E[e][2] ? size : 1), 0);
    if (slots.includes('FN') && slots.includes('AN')) base -= 50 * size;
    const amount = base  // fees include 18% GST;
    const id = 'CV27-' + Utilities.getUuid().slice(0, 6).toUpperCase();
    s.appendRow([id, now, clean(d.name), clean(d.email), d.phone, clean(d.college), ev.join(', '), members.join(', '), amount, d.utr, 'Pending']);
    return json({ ok: true, id, amount });
  } catch (err) { return json({ ok: false, error: String(err) }); }
  finally { lock.releaseLock(); }
}
// Run once: emails the pass when you set Status to Verified
function setup() { sheet(); ScriptApp.newTrigger('onVerify').forSpreadsheet(SpreadsheetApp.getActive()).onEdit().create(); }
function onVerify(e) {
  const s = e.range.getSheet();
  if (s.getName() !== 'Registrations' || e.range.getColumn() !== 11 || e.value !== 'Verified') return;
  const r = s.getRange(e.range.getRow(), 1, 1, 11).getValues()[0];
  MailApp.sendEmail(r[3], 'Your Chakravyuha ’27 Battle Pass: ' + r[0],
    `Hi ${r[2]},\n\nPayment verified.\nPass ID: ${r[0]}\nEvents: ${r[6]}\n\nBring this email and your College ID.`);
}
