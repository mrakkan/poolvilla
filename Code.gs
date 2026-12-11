// Apps Script รับโหวต + เพิ่มที่พักจากลิงก์ (poolvilla trip)
const SID = '1_F6poQFJDxFRJOg0cvlZOHK76Er_nNyzNw1N9i4sufw';
function sh_(n) { const ss = SpreadsheetApp.openById(SID); return ss.getSheetByName(n) || ss.insertSheet(n); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function votes_() { const o = {}; sh_('votes').getDataRange().getValues().forEach(r => { if (r[0]) o[r[0]] = r[1]; }); return o; }
function villas_() {
  return sh_('villas').getDataRange().getValues().filter(r => r[0] && r[3] !== 'removed').map(r => {
    try { const o = JSON.parse(r[2]); o.id = String(r[0]); o.by = String(r[1]); return o; } catch (e) { return null; }
  }).filter(Boolean);
}
function all_() { return { votes: votes_(), villas: villas_() }; }
function doGet() { return out_(all_()); }

function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.action === 'add') { const r = add_(d); const o = all_(); o.added = r.id; o.error = r.error; return out_(o); }
    if (d.action === 'remove') { remove_(d); return out_(all_()); }
    vote_(d); return out_(all_());
  } catch (err) { const o = all_(); o.error = String(err); return out_(o); }
  finally { lock.releaseLock(); }
}

function vote_(d) {
  const name = String(d.name || '').trim().slice(0, 40), villa = String(d.villa || '');
  if (!name) return;
  const s = sh_('votes'), v = s.getDataRange().getValues();
  const i = v.findIndex(r => String(r[0]).toLowerCase() === name.toLowerCase());
  if (!/^[a-z0-9_-]{1,24}$/i.test(villa)) { if (i >= 0) s.deleteRow(i + 1); }
  else if (i >= 0) s.getRange(i + 1, 2, 1, 2).setValues([[villa, new Date()]]);
  else s.appendRow([name, villa, new Date()]);
}

function remove_(d) {
  const s = sh_('villas'), v = s.getDataRange().getValues();
  const i = v.findIndex(r => String(r[0]) === String(d.id));
  if (i >= 0 && String(v[i][1]).toLowerCase() === String(d.by || '').trim().toLowerCase()) s.getRange(i + 1, 4).setValue('removed');
}

function num_(x) { const n = Math.round(parseFloat(String(x == null ? '' : x).replace(/[^\d.]/g, ''))); return isFinite(n) && n > 0 ? n : null; }

function add_(d) {
  const by = String(d.by || '').trim().slice(0, 40);
  const url = String(d.url || '').trim();
  if (!by) return { error: 'ใส่ชื่อของคุณก่อน' };
  if (!/^https:\/\/[^\s]+$/.test(url)) return { error: 'ลิงก์ต้องขึ้นต้นด้วย https://' };
  const s = sh_('villas'), rows = s.getDataRange().getValues();
  const dup = rows.find(r => r[0] && r[3] !== 'removed' && String(r[4]) === url);
  if (dup) return { id: String(dup[0]), error: 'ที่นี่มีคนแปะไว้แล้ว' };
  let info = {};
  try { info = /poolvilla-plus\.com\/villa\/previewvilla\/\d+\/\d+/.test(url) ? pvp_(url) : generic_(url); } catch (e) { info = {}; }
  info.url = url;
  if (d.name) info.name = String(d.name).slice(0, 60);
  const cap = num_(d.cap); if (cap) info.cap = cap;
  info.p = info.p || {};
  const wk = num_(d.wk), fri = num_(d.fri), sat = num_(d.sat);
  if (wk) { info.p.wk = wk; if (info.p.sun == null) info.p.sun = wk; }
  if (fri) info.p.fri = fri;
  if (sat) { info.p.sat = sat; if (info.p.hol == null) info.p.hol = sat; if (info.p.ny == null) info.p.ny = sat; }
  if (!info.name) return { error: 'ดึงชื่อจากลิงก์นี้ไม่ได้ ใส่ชื่อที่พักเองแล้วลองใหม่' };
  const id = 'x' + Date.now().toString(36);
  s.appendRow([id, by, JSON.stringify(info), '', url, new Date()]);
  return { id: id };
}

function fetch_(u) {
  const r = UrlFetchApp.fetch(u, { muteHttpExceptions: true, followRedirects: true, headers: { 'User-Agent': 'Mozilla/5.0', 'Accept-Language': 'th,en' } });
  return r.getContentText();
}
function meta_(h, p) { const m = h.match(new RegExp('<meta[^>]+(?:property|name)=["\']' + p + '["\'][^>]*content=["\']([^"\']*)', 'i')); return m ? dec_(m[1]) : ''; }
function dec_(s) { return String(s).replace(/&amp;/g, '&').replace(/&quot;/g, '"').replace(/&#0?39;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&nbsp;/g, ' '); }
function text_(h) {
  return dec_(h.replace(/<script[\s\S]*?<\/script>/gi, '').replace(/<style[\s\S]*?<\/style>/gi, '')
    .replace(/<br\s*\/?>/gi, '\n').replace(/<\/(p|div|li|h\d|tr|section|label)>/gi, '\n').replace(/<[^>]+>/g, ' '))
    .split('\n').map(l => l.replace(/\s+/g, ' ').trim()).filter(Boolean);
}
function section_(L, start, ends) {
  const i = L.indexOf(start); if (i < 0) return [];
  const o = []; for (let k = i + 1; k < L.length && o.length < 12; k++) { if (ends.indexOf(L[k]) >= 0) break; o.push(L[k]); } return o;
}

function generic_(url) {
  const h = fetch_(url);
  const t = meta_(h, 'og:title') || ((h.match(/<title[^>]*>([^<]*)/i) || [])[1] || '').trim();
  const desc = meta_(h, 'og:description'), img = meta_(h, 'og:image');
  const o = { name: dec_(t).slice(0, 60), area: desc.slice(0, 80) };
  if (/log ?in|เข้าสู่ระบบ|facebook$/i.test(o.name)) delete o.name;
  if (img && /^https:\/\//.test(img)) o.rimg = [img];
  return o;
}

function pvp_(url) {
  const m = url.match(/previewvilla\/(\d+)\/(\d+)/), hid = m[1], ag = m[2];
  const h = fetch_(url), L = text_(h), T = L.join('\n');
  const o = {};
  const og = meta_(h, 'og:description').split('|')[0].split('·').map(x => x.trim());
  if (og[0]) o.name = og[0];
  const g = (re) => { const x = T.match(re); return x ? x[1] : null; };
  const bb = T.match(/(\d+)\s*ห้องนอน\s+(\d+)\s*ห้องน้ำ/); if (bb) { o.bed = +bb[1]; o.bath = +bb[2]; }
  const hint = h.match(/คนปกติ:\s*(\d+)\s*คน\s*\|\s*สูงสุด:\s*(\d+)\s*คน\s*\|\s*คนเกินเสริมท่านละ:\s*([\d,]+)/);
  if (hint) { o.cap = +hint[1]; o.maxTotal = +hint[2]; o.extra = num_(hint[3]); o.maxExtra = o.maxTotal - o.cap; }
  const loc = g(/ตำแหน่งที่ตั้ง:\s*([^\n]+)/), sea = g(/ระยะห่างจากทะเล:\s*([\d.]+\s*กม)/);
  o.area = [loc, sea ? 'ห่างทะเล ' + sea + '.' : ''].filter(Boolean).join(' · ');
  const dep = g(/ประกันความเสียหาย:\s*([\d,]+)/);
  o.deposit = (dep ? 'ประกันความเสียหาย ' + dep + ' · ' : '') + 'จองผ่านระบบ Pool Villa Plus';
  const yes = k => { const x = T.match(new RegExp(k + ':\\s*([^\\n]+)')); return x ? /^(ได้|มี)/.test(x[1].trim()) : null; };
  o.karaoke = yes('คาราโอเกะ'); o.wifi = yes('WIFI'); o.slide = yes('สไลเดอร์') ? 'มี' : null;
  const am = [];
  [['สไลเดอร์', 'สไลเดอร์'], ['สระเด็ก', 'สระเด็ก'], ['คาราโอเกะ', 'คาราโอเกะ'], ['WIFI', 'Wi-Fi'], ['ห่วงยางแฟนซี', 'ห่วงยางแฟนซี'], ['ที่นอนเสริมคนเกิน', 'ที่นอนเสริม'], ['เตาปิ้งย่าง', 'เตาปิ้งย่าง'], ['สัตว์เลี้ยง', 'รับสัตว์เลี้ยง'], ['โต๊ะพูล', 'โต๊ะพูล']].forEach(a => { if (yes(a[0])) am.push(a[1]); });
  if (o.bed) am.unshift(o.bed + ' ห้องนอน');
  o.am = am; o.pooltable = am.indexOf('โต๊ะพูล') >= 0 ? true : null;
  const heads = ['สระว่ายน้ำ', 'ที่จอดรถ', 'จำนวนเตียง', 'อุปกรณ์ครัว', 'ค่าใช้จ่ายเพิ่มเติม', 'รายละเอียดเพิ่มเติม', 'กฎระเบียบบ้านพัก', 'ภาพบ้านทั้งหมด', 'รีวิวจากลูกค้า'];
  const pool = section_(L, 'สระว่ายน้ำ', heads); o.pool = pool.join(' · ') || 'สระส่วนตัว';
  o.beds = section_(L, 'จำนวนเตียง', heads).join(' · ') || 'ดูที่ลิงก์';
  o.rules = section_(L, 'กฎระเบียบบ้านพัก', heads).concat(section_(L, 'ค่าใช้จ่ายเพิ่มเติม', heads)).slice(0, 6);
  o.extraNote = o.cap ? ('ราคาเหมา ' + o.cap + ' คน · คนเกินคนละ ' + (o.extra || '?') + ' · สูงสุด ' + (o.maxTotal || '?') + ' คน') : 'ดูที่ลิงก์';
  const re = new RegExp('https://s3[^"\'\\s)]*restage/' + hid + '/' + hid + '_(\\d+)\\.webp', 'g'); const seen = {}; let x;
  while ((x = re.exec(h))) seen[x[1]] = x[0];
  o.rimg = Object.keys(seen).sort((a, b) => a - b).slice(0, 40).map(k => seen[k]);
  if (!o.rimg.length) { const im = meta_(h, 'og:image'); if (im) o.rimg = [im]; }
  // prices: next ~75 days
  try {
    const z = d => Utilities.formatDate(d, 'Asia/Bangkok', "yyyy-MM-dd'T'00:00:00'+07:00'");
    const now = new Date(), end = new Date(now.getTime() + 75 * 864e5);
    const api = 'https://poolvilla-plus.com/villa/front-end/home/getprices?start=' + encodeURIComponent(z(now)) + '&end=' + encodeURIComponent(z(end)) + '&houseId=' + hid + '&agentcode=' + ag;
    const P = JSON.parse(fetch_(api)).prices || [];
    const buck = { wk: [], sun: [], fri: [], sat: [] }, capB = { sun: [], fri: [], sat: [] }, blocked = [];
    P.forEach(p => {
      const dt = new Date(p.start + 'T00:00:00+07:00'), dow = Number(Utilities.formatDate(dt, 'Asia/Bangkok', 'u')) % 7; // 0=Sun
      const pr = num_(p.agent_price) || num_(p.owner_price);
      const k = dow === 0 ? 'sun' : dow === 5 ? 'fri' : dow === 6 ? 'sat' : 'wk';
      if (p.maintanence !== 'Available' || !pr || pr > 100000) { if (k !== 'wk' && dt >= now) blocked.push(p.start.slice(5).split('-').reverse().join('/')); return; }
      buck[k].push(pr); if (capB[k] && num_(p.min_people)) capB[k].push(num_(p.min_people));
    });
    const mode = a => { if (!a.length) return null; const c = {}; a.forEach(v => c[v] = (c[v] || 0) + 1); return +Object.keys(c).sort((x, y) => c[y] - c[x])[0]; };
    o.p = { wk: mode(buck.wk), sun: mode(buck.sun), fri: mode(buck.fri), sat: mode(buck.sat) };
    const all = P.map(p => num_(p.agent_price) || 0).filter(v => v && v < 100000);
    o.p.hol = Math.max(o.p.sat || 0, ...all) || null; o.p.ny = o.p.hol;
    const cb = {}; ['sun', 'fri', 'sat'].forEach(k => { const v = mode(capB[k]); if (v && o.cap && v > o.cap) cb[k] = v; });
    if (Object.keys(cb).length) { o.capBy = cb; if (cb.sat) { cb.hol = cb.sat; cb.ny = cb.sat; } }
    if (blocked.length) o.rules.unshift('ศ–อา ที่ไม่ว่าง (75 วันข้างหน้า): ' + blocked.slice(0, 12).join(', '));
    o.post = 'ปฏิทินราคาจากระบบจอง (ดึงเมื่อ ' + Utilities.formatDate(now, 'Asia/Bangkok', 'd/M/yyyy') + ')';
  } catch (e) { }
  o.fbLbl = 'หน้าจอง Pool Villa Plus'; o.tel = 'ผ่านระบบจอง';
  return o;
}

// รันฟังก์ชันนี้ 1 ครั้งในหน้า editor เพื่อขอสิทธิ์ดึงข้อมูลจากเว็บ
function authorize() { UrlFetchApp.fetch('https://poolvilla-plus.com'); sh_('villas'); }
