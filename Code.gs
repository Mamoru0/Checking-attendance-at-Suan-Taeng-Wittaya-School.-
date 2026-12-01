const SHEET_ID = '1vXKG6w26zrNKlxLw7W4V-LN0AKpcf4REFas28vQ0nMw';
const LATE_HOUR = 8;
const LATE_MIN = 0;
const TZ = 'Asia/Bangkok';

// ตั้งค่าโรงเรียน (เปลี่ยนเป็นพิกัดจริง!)
const SCHOOL_LAT = 14.4269608;
const SCHOOL_LNG = 99.9985993;
const RADIUS_M = 100;   // รัศมีที่เช็กชื่อได้ (เมตร)

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('เช็กชื่อเข้าโรงเรียน');
}

function getConfig() {
  return { lat: SCHOOL_LAT, lng: SCHOOL_LNG, radius: RADIUS_M };
}

function getSheet() {
  return SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
}

function todayStr() {
  return Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy');
}

// ระยะทางระหว่างสองพิกัด (เมตร) - สูตร Haversine
function distanceM(lat1, lng1, lat2, lng2) {
  const R = 6371000;
  const toRad = d => d * Math.PI / 180;
  const dLat = toRad(lat2 - lat1);
  const dLng = toRad(lng2 - lng1);
  const a = Math.sin(dLat / 2) ** 2 +
            Math.cos(toRad(lat1)) * Math.cos(toRad(lat2)) * Math.sin(dLng / 2) ** 2;
  return 2 * R * Math.asin(Math.sqrt(a));
}

function checkIn(name, cls, no, lat, lng) {
  if (typeof lat !== 'number' || typeof lng !== 'number') {
    return { ok: false, text: '📍 ยังไม่ได้ตำแหน่ง เปิด GPS แล้วลองใหม่นะ' };
  }

  const dist = Math.round(distanceM(lat, lng, SCHOOL_LAT, SCHOOL_LNG));
  if (dist > RADIUS_M) {
    return { ok: false, text: '📍 คุณอยู่ห่างโรงเรียน ' + dist + ' ม. (ต้องไม่เกิน ' + RADIUS_M + ' ม.)' };
  }

  const sheet = getSheet();
  const rows = sheet.getDataRange().getDisplayValues().slice(1);
  const today = todayStr();

  const dup = rows.some(r => r[1] === String(cls) && r[2] === String(no) && r[3] === today);
  if (dup) return { ok: false, text: '⚠️ วันนี้เช็กชื่อไปแล้วนะ' };

  const now = new Date();
  const time = Utilities.formatDate(now, TZ, 'HH:mm');
  const h = Number(Utilities.formatDate(now, TZ, 'H'));
  const m = Number(Utilities.formatDate(now, TZ, 'm'));
  const late = (h * 60 + m) > (LATE_HOUR * 60 + LATE_MIN);

  sheet.appendRow([
    name, "'" + cls, no, "'" + today, "'" + time,
    late ? 'สาย' : 'ตรงเวลา',
    dist,
    "'" + lat.toFixed(5) + ', ' + lng.toFixed(5)
  ]);

  return {
    ok: true,
    text: late ? '⏰ เช็กชื่อแล้ว แต่วันนี้มาสายนะ (' + time + ')'
               : '✅ เช็กชื่อแล้ว มาตรงเวลา (' + time + ')'
  };
}

function getToday() {
  const today = todayStr();
  return getSheet().getDataRange().getDisplayValues()
    .slice(1)
    .filter(r => r[3] === today);
}
