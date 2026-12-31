const { google } = require('googleapis');
const { OAuth2Client } = require('google-auth-library');

const SHOPS = ['Moe_1', 'Moe_2', 'Moe_3', 'Moe_4'];
const SHOP_LABELS = { Moe_1: 'Moe 1', Moe_2: 'Moe 2', Moe_3: 'Moe 3', Moe_4: 'Moe 4' };
const TAB_NAME = 'USSD_Records';
const HEADERS = [
  'Record_ID', 'Date', 'Time', 'Month', 'Shop',
  'Customer_Phone', 'Service_Type', 'Package_Name', 'Price_MMK',
  'USSD_Code', 'Status', 'Staff_Email', 'Note'
];

function getSheetsClient() {
  const privateKey = (process.env.GOOGLE_PRIVATE_KEY || '').replace(/\\n/g, '\n');
  const auth = new google.auth.JWT(
    process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL,
    null,
    privateKey,
    ['https://www.googleapis.com/auth/spreadsheets']
  );
  return google.sheets({ version: 'v4', auth });
}

async function verifyGoogleToken(idToken) {
  if (!idToken) throw new Error('MISSING_TOKEN');
  const client = new OAuth2Client(process.env.GOOGLE_CLIENT_ID);
  const ticket = await client.verifyIdToken({
    idToken,
    audience: process.env.GOOGLE_CLIENT_ID
  });
  const payload = ticket.getPayload();
  if (!payload || !payload.email || !payload.email_verified) {
    throw new Error('INVALID_TOKEN');
  }
  return {
    email: payload.email.toLowerCase().trim(),
    name: payload.name || payload.email.split('@')[0],
    picture: payload.picture || ''
  };
}

function nowPartsMMT() {
  const iso = new Date(Date.now() + 6.5 * 3600 * 1000).toISOString();
  return {
    date: iso.slice(0, 10),
    time: iso.slice(11, 19),
    month: iso.slice(0, 7)
  };
}

async function ensureUssdSheet(sheets, spreadsheetId) {
  const meta = await sheets.spreadsheets.get({ spreadsheetId });
  const sheetObj = meta.data.sheets.find(s => s.properties.title === TAB_NAME);
  if (!sheetObj) {
    const added = await sheets.spreadsheets.batchUpdate({
      spreadsheetId,
      requestBody: { requests: [{ addSheet: { properties: { title: TAB_NAME } } }] }
    });
    await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: `${TAB_NAME}!A1:M1`,
      valueInputOption: 'RAW',
      requestBody: { values: [HEADERS] }
    });
    return added.data.replies[0].addSheet.properties.sheetId;
  }
  return sheetObj.properties.sheetId;
}

function mapRows(raw) {
  return (raw || []).map((r, i) => ({
    rowIdx: i + 2,
    recordId: String(r[0] || '').trim(),
    date: String(r[1] || '').trim(),
    time: String(r[2] || '').trim(),
    month: String(r[3] || '').trim(),
    shop: String(r[4] || 'Moe_1').trim(),
    customerPhone: String(r[5] || '').trim(),
    serviceType: String(r[6] || '').trim(),
    packageName: String(r[7] || '').trim(),
    priceMMK: Number(String(r[8] || '0').replace(/,/g, '')) || 0,
    ussdCode: String(r[9] || '').trim(),
    status: String(r[10] || 'Dialed').trim(),
    staffEmail: String(r[11] || '').trim(),
    note: String(r[12] || '').trim()
  })).filter(x => x.recordId);
}

function buildSummary(records, todayDate, currentMonth) {
  const summary = {
    todayCount: 0,
    todayMMK: 0,
    monthCount: 0,
    monthMMK: 0,
    successCount: 0,
    byShopMonth: { Moe_1: 0, Moe_2: 0, Moe_3: 0, Moe_4: 0 },
    byServiceMonth: {}
  };

  records.forEach(r => {
    const isFailed = r.status === 'Failed';
    if (r.date === todayDate && !isFailed) {
      summary.todayCount += 1;
      summary.todayMMK += r.priceMMK;
    }
    if (r.month === currentMonth && !isFailed) {
      summary.monthCount += 1;
      summary.monthMMK += r.priceMMK;
      if (summary.byShopMonth[r.shop] !== undefined) summary.byShopMonth[r.shop] += r.priceMMK;
      summary.byServiceMonth[r.serviceType] = (summary.byServiceMonth[r.serviceType] || 0) + 1;
    }
    if (r.status === 'Success') summary.successCount += 1;
  });

  return summary;
}

module.exports = async function handler(req, res) {
  if (req.method === 'OPTIONS') return res.status(200).end();
  if (req.method !== 'POST') return res.status(405).json({ error: 'Method not allowed' });

  try {
    const { idToken, action = 'list', payload = {} } = req.body || {};
    const googleUser = await verifyGoogleToken(idToken);

    const spreadsheetId = process.env.GOOGLE_SHEET_ID;
    const envOwner = (process.env.OWNER_EMAIL || '').toLowerCase().trim();
    const sheets = getSheetsClient();

    const sheetId = await ensureUssdSheet(sheets, spreadsheetId);

    const batch = await sheets.spreadsheets.values.batchGet({
      spreadsheetId,
      ranges: ['Users!A2:F500', `${TAB_NAME}!A2:M5000`]
    });

    const [uRaw, rRaw] = batch.data.valueRanges.map(v => v.values || []);
    const users = uRaw.map(r => ({
      email: (r[0] || '').toLowerCase().trim(),
      name: r[1] || '',
      role: r[2] || 'Staff',
      shop: r[3] || 'Moe_1',
      active: r[4] || 'Block'
    })).filter(u => u.email);

    let currentUser = users.find(u => u.email === googleUser.email);
    if (!currentUser && envOwner && googleUser.email === envOwner) {
      currentUser = { email: envOwner, name: googleUser.name, role: 'Owner', shop: 'All', active: 'Allow' };
    }
    if (!currentUser || currentUser.active !== 'Allow') {
      return res.status(403).json({
        error: 'ACCESS_DENIED',
        message: 'သင့် Gmail အား ဤ Portal သို့ ဝင်ရောက်ခွင့် မပြုထားပါ။ Owner ထံ ဆက်သွယ်ပါ။',
        email: googleUser.email
      });
    }

    const isOwner = currentUser.role === 'Owner';
    const canSeeAll = isOwner || currentUser.shop === 'All';
    const safeUser = {
      email: currentUser.email,
      name: googleUser.name,
      picture: googleUser.picture,
      role: currentUser.role,
      shop: currentUser.shop
    };

    let records = mapRows(rRaw);
    const now = nowPartsMMT();

    function filterVisible(list) {
      const visible = canSeeAll ? list : list.filter(x => x.shop === currentUser.shop || x.staffEmail === currentUser.email);
      return [...visible].reverse().slice(0, 200);
    }

    // ===== 1. CREATE RECORD =====
    if (action === 'create') {
      const { shop, customerPhone, serviceType, packageName, priceMMK, ussdCode, note = '' } = payload;
      const cleanPhone = String(customerPhone || '').replace(/[^\d+]/g, '').trim();
      if (!cleanPhone || cleanPhone.length < 7) {
        return res.status(400).json({ error: 'ဖုန်းနံပါတ် မှန်ကန်စွာ ထည့်ပါ။' });
      }
      const finalShop = (canSeeAll && SHOPS.includes(shop)) ? shop : (SHOPS.includes(currentUser.shop) ? currentUser.shop : 'Moe_1');
      const recordId = 'US-' + Date.now().toString(36).toUpperCase();
      const priceNum = Math.max(0, Math.round(Number(priceMMK) || 0));

      const rec = {
        recordId,
        date: now.date,
        time: now.time,
        month: now.month,
        shop: finalShop,
        customerPhone: cleanPhone,
        serviceType: String(serviceType || '').trim(),
        packageName: String(packageName || '').trim(),
        priceMMK: priceNum,
        ussdCode: String(ussdCode || '').trim(),
        status: 'Dialed',
        staffEmail: currentUser.email,
        note: String(note || '').trim().slice(0, 150)
      };

      await sheets.spreadsheets.values.append({
        spreadsheetId,
        range: `${TAB_NAME}!A:M`,
        valueInputOption: 'RAW',
        requestBody: {
          values: [[
            rec.recordId, rec.date, rec.time, rec.month, rec.shop,
            rec.customerPhone, rec.serviceType, rec.packageName, rec.priceMMK,
            rec.ussdCode, rec.status, rec.staffEmail, rec.note
          ]]
        }
      });

      records.push(rec);
      const visible = filterVisible(records);

      return res.status(200).json({
        ok: true,
        record: rec,
        message: `${rec.customerPhone} — ${rec.packageName} Record သိမ်းပြီးပါပြီ!`,
        user: safeUser,
        todayDate: now.date,
        currentMonth: now.month,
        summary: buildSummary(canSeeAll ? records : visible, now.date, now.month),
        records: visible
      });
    }

    // ===== 2. UPDATE STATUS (Success / Failed / Dialed) =====
    if (action === 'update_status') {
      const { recordId, status, note } = payload;
      const target = records.find(r => r.recordId === recordId);
      if (!target) return res.status(404).json({ error: 'Record ရှာမတွေ့ပါ။' });
      if (!canSeeAll && target.shop !== currentUser.shop && target.staffEmail !== currentUser.email) {
        return res.status(403).json({ error: 'ပြင်ဆင်ခွင့် မရှိပါ။' });
      }
      const allowed = ['Dialed', 'Success', 'Failed'];
      const newStatus = allowed.includes(status) ? status : target.status;
      const newNote = note !== undefined ? String(note).trim().slice(0, 150) : target.note;

      target.status = newStatus;
      target.note = newNote;

      await sheets.spreadsheets.values.update({
        spreadsheetId,
        range: `${TAB_NAME}!K${target.rowIdx}:M${target.rowIdx}`,
        valueInputOption: 'RAW',
        requestBody: { values: [[target.status, target.staffEmail, target.note]] }
      });

      const visible = filterVisible(records);
      return res.status(200).json({
        ok: true,
        message: `Status ကို ${newStatus} ပြောင်းပြီးပါပြီ!`,
        user: safeUser,
        todayDate: now.date,
        currentMonth: now.month,
        summary: buildSummary(canSeeAll ? records : visible, now.date, now.month),
        records: visible
      });
    }

    // ===== 3. DELETE RECORD (Owner Only) =====
    if (action === 'delete') {
      if (!isOwner) return res.status(403).json({ error: 'Owner သာ မှတ်တမ်းဖျက်ခွင့်ရှိပါသည်။' });
      const { recordId } = payload;
      const idx = records.findIndex(r => r.recordId === recordId);
      if (idx === -1) return res.status(404).json({ error: 'Record ရှာမတွေ့ပါ။' });
      const target = records[idx];

      await sheets.spreadsheets.batchUpdate({
        spreadsheetId,
        requestBody: {
          requests: [{
            deleteDimension: {
              range: {
                sheetId,
                dimension: 'ROWS',
                startIndex: target.rowIdx - 1,
                endIndex: target.rowIdx
              }
            }
          }]
        }
      });

      records.splice(idx, 1);
      const visible = filterVisible(records);
      return res.status(200).json({
        ok: true,
        message: 'Record ကို ဖျက်လိုက်ပါပြီ!',
        user: safeUser,
        todayDate: now.date,
        currentMonth: now.month,
        summary: buildSummary(records, now.date, now.month),
        records: visible
      });
    }

    // ===== 4. LIST RECORDS =====
    const visible = filterVisible(records);
    return res.status(200).json({
      ok: true,
      user: safeUser,
      todayDate: now.date,
      currentMonth: now.month,
      summary: buildSummary(canSeeAll ? records : visible, now.date, now.month),
      records: visible
    });

  } catch (err) {
    console.error('USSD API Error:', err);
    if (err.message === 'MISSING_TOKEN' || err.message === 'INVALID_TOKEN') {
      return res.status(401).json({ error: 'UNAUTHORIZED', message: 'Google Sign-In ပြန်လည်ဝင်ရောက်ပါ။' });
    }
    return res.status(500).json({ error: 'SERVER_ERROR', message: err.message || 'Server error' });
  }
};
