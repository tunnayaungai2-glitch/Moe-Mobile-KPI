const { google } = require('googleapis');
const { OAuth2Client } = require('google-auth-library');

const SHOPS = ['Moe_1', 'Moe_2', 'Moe_3', 'Moe_4'];
const SHOP_LABELS = { Moe_1: 'Moe 1', Moe_2: 'Moe 2', Moe_3: 'Moe 3', Moe_4: 'Moe 4' };
const PAYMENTS = ['Cash', 'KPay', 'Wave'];

const REC_TAB = 'USSD_Records';
const REC_HEADERS = [
  'Record_ID', 'Date', 'Time', 'Month', 'Shop',
  'Customer_Phone', 'Service_Type', 'Package_Name', 'Price_MMK',
  'USSD_Code', 'Status', 'Staff_Email', 'Note', 'Payment_Method', 'Tx_Type'
];

const BILL_TAB = 'USSD_Bill_Ledger';
const BILL_HEADERS = [
  'Bill_ID', 'Date', 'Time', 'Month', 'Shop',
  'Type', 'Amount_MMK', 'Staff_Email', 'Note'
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

// Normalize dates strictly to YYYY-MM-DD so daily Opening/Closing carry-forward is always exact
function normDate(v) {
  if (!v) return '';
  const s = String(v).trim();
  let m = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (m) return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return `${m[3]}-${m[1].padStart(2, '0')}-${m[2].padStart(2, '0')}`;
  return s;
}

function inferTxType(serviceType, explicitType) {
  if (explicitType === 'New' || explicitType === 'Renew') return explicitType;
  return String(serviceType || '').toLowerCase().includes('new') ? 'New' : 'Renew';
}

async function ensureSheets(sheets, spreadsheetId) {
  const meta = await sheets.spreadsheets.get({ spreadsheetId });
  const sheetMap = {};
  meta.data.sheets.forEach(s => { sheetMap[s.properties.title] = s.properties.sheetId; });

  const toAdd = [];
  if (sheetMap[REC_TAB] === undefined) toAdd.push(REC_TAB);
  if (sheetMap[BILL_TAB] === undefined) toAdd.push(BILL_TAB);

  if (toAdd.length > 0) {
    const added = await sheets.spreadsheets.batchUpdate({
      spreadsheetId,
      requestBody: {
        requests: toAdd.map(title => ({ addSheet: { properties: { title } } }))
      }
    });
    added.data.replies.forEach((rep, idx) => {
      sheetMap[toAdd[idx]] = rep.addSheet.properties.sheetId;
    });
  }

  const hCheck = await sheets.spreadsheets.values.batchGet({
    spreadsheetId,
    ranges: [`${REC_TAB}!A1:O1`, `${BILL_TAB}!A1:I1`]
  });
  const recH = (hCheck.data.valueRanges[0].values && hCheck.data.valueRanges[0].values[0]) || [];
  const billH = (hCheck.data.valueRanges[1].values && hCheck.data.valueRanges[1].values[0]) || [];

  const updates = [];
  if (recH.length < 15 || !recH[13] || !recH[14]) {
    updates.push({ range: `${REC_TAB}!A1:O1`, values: [REC_HEADERS] });
  }
  if (billH.length === 0) {
    updates.push({ range: `${BILL_TAB}!A1:I1`, values: [BILL_HEADERS] });
  }
  if (updates.length > 0) {
    await sheets.spreadsheets.values.batchUpdate({
      spreadsheetId,
      requestBody: { valueInputOption: 'RAW', data: updates }
    });
  }

  return { recordSheetId: sheetMap[REC_TAB], billSheetId: sheetMap[BILL_TAB] };
}

function mapRecords(raw) {
  return (raw || []).map((r, i) => {
    const dt = normDate(r[1]);
    const svc = String(r[6] || '').trim();
    const pmRaw = String(r[13] || '').trim();
    return {
      rowIdx: i + 2,
      recordId: String(r[0] || '').trim(),
      date: dt,
      time: String(r[2] || '').trim(),
      month: dt ? dt.slice(0, 7) : String(r[3] || '').trim(),
      shop: String(r[4] || 'Moe_1').trim(),
      customerPhone: String(r[5] || '').trim(),
      serviceType: svc,
      packageName: String(r[7] || '').trim(),
      priceMMK: Number(String(r[8] || '0').replace(/,/g, '')) || 0,
      ussdCode: String(r[9] || '').trim(),
      status: String(r[10] || 'Dialed').trim(),
      staffEmail: String(r[11] || '').trim(),
      note: String(r[12] || '').trim(),
      paymentMethod: PAYMENTS.includes(pmRaw) ? pmRaw : 'Cash',
      txType: inferTxType(svc, String(r[14] || '').trim())
    };
  }).filter(x => x.recordId);
}

function mapBills(raw) {
  return (raw || []).map((r, i) => {
    const dt = normDate(r[1]);
    return {
      rowIdx: i + 2,
      billId: String(r[0] || '').trim(),
      date: dt,
      time: String(r[2] || '').trim(),
      month: dt ? dt.slice(0, 7) : String(r[3] || '').trim(),
      shop: String(r[4] || 'Moe_1').trim(),
      type: String(r[5] || 'Topup').trim(),
      amountMMK: Number(String(r[6] || '0').replace(/,/g, '')) || 0,
      staffEmail: String(r[7] || '').trim(),
      note: String(r[8] || '').trim()
    };
  }).filter(x => x.billId);
}

// Today's Closing Bill = Opening (all prior days net) + Today's Topup/Adjust - Today's Success Used
// Therefore Tomorrow's Opening automatically equals Today's Closing!
function buildDailyReport(records, bills, selectedDate, visibleShops) {
  const perShop = {};
  visibleShops.forEach(sh => {
    perShop[sh] = {
      shop: sh,
      label: SHOP_LABELS[sh] || sh,
      openingBill: 0,
      dateTopup: 0,
      dateBillUsed: 0,
      closingBill: 0,
      liveBillBalance: 0,
      newCount: 0,
      newMMK: 0,
      renewCount: 0,
      renewMMK: 0,
      cashCount: 0,
      cashMMK: 0,
      kpayCount: 0,
      kpayMMK: 0,
      waveCount: 0,
      waveMMK: 0,
      successCount: 0,
      successMMK: 0,
      dialedCount: 0,
      dialedMMK: 0,
      failedCount: 0,
      byService: { 'Flexi Renew': 0, 'Flexi New': 0, 'Broadband Renew': 0, 'Broadband New': 0 }
    };
  });

  bills.forEach(b => {
    const s = perShop[b.shop];
    if (!s || !b.date) return;
    s.liveBillBalance += b.amountMMK;
    if (b.date < selectedDate) {
      s.openingBill += b.amountMMK;
    } else if (b.date === selectedDate) {
      s.dateTopup += b.amountMMK;
    }
  });

  records.forEach(r => {
    const s = perShop[r.shop];
    if (!s || !r.date) return;

    if (r.status === 'Success') {
      s.liveBillBalance -= r.priceMMK;
      if (r.date < selectedDate) {
        s.openingBill -= r.priceMMK;
      } else if (r.date === selectedDate) {
        s.dateBillUsed += r.priceMMK;
        s.successCount += 1;
        s.successMMK += r.priceMMK;

        if (r.txType === 'New') {
          s.newCount += 1;
          s.newMMK += r.priceMMK;
        } else {
          s.renewCount += 1;
          s.renewMMK += r.priceMMK;
        }

        if (r.paymentMethod === 'KPay') {
          s.kpayCount += 1;
          s.kpayMMK += r.priceMMK;
        } else if (r.paymentMethod === 'Wave') {
          s.waveCount += 1;
          s.waveMMK += r.priceMMK;
        } else {
          s.cashCount += 1;
          s.cashMMK += r.priceMMK;
        }

        if (s.byService[r.serviceType] !== undefined) {
          s.byService[r.serviceType] += 1;
        }
      }
    } else if (r.date === selectedDate) {
      if (r.status === 'Dialed') {
        s.dialedCount += 1;
        s.dialedMMK += r.priceMMK;
      } else if (r.status === 'Failed') {
        s.failedCount += 1;
      }
    }
  });

  const grand = {
    openingBill: 0, dateTopup: 0, dateBillUsed: 0, closingBill: 0, liveBillBalance: 0,
    newCount: 0, newMMK: 0, renewCount: 0, renewMMK: 0,
    cashCount: 0, cashMMK: 0, kpayCount: 0, kpayMMK: 0, waveCount: 0, waveMMK: 0,
    successCount: 0, successMMK: 0, dialedCount: 0, dialedMMK: 0, failedCount: 0
  };

  visibleShops.forEach(sh => {
    const s = perShop[sh];
    s.closingBill = s.openingBill + s.dateTopup - s.dateBillUsed;
    Object.keys(grand).forEach(k => { grand[k] += s[k]; });
  });

  return { selectedDate, visibleShops, perShop, grand };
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

    const { recordSheetId, billSheetId } = await ensureSheets(sheets, spreadsheetId);

    const batch = await sheets.spreadsheets.values.batchGet({
      spreadsheetId,
      ranges: ['Users!A2:F500', `${REC_TAB}!A2:O5000`, `${BILL_TAB}!A2:I2000`]
    });

    const [uRaw, rRaw, bRaw] = batch.data.valueRanges.map(v => v.values || []);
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

    const role = currentUser.role; // 'Owner' | 'Manager' | 'Staff'
    const isOwner = role === 'Owner';
    const isManager = role === 'Manager';
    const canSeeAllShops = isOwner || isManager || currentUser.shop === 'All';
    const canManageBill = isOwner;             // STRICTLY OWNER ONLY!
    const canExport = isOwner || isManager;    // Manager & Owner can export closing CSV

    const assignedShop = SHOPS.includes(currentUser.shop) ? currentUser.shop : 'Moe_1';
    const visibleShops = canSeeAllShops ? [...SHOPS] : [assignedShop];

    const safeUser = {
      email: currentUser.email,
      name: googleUser.name,
      picture: googleUser.picture,
      role,
      shop: canSeeAllShops ? 'All' : assignedShop,
      canSeeAllShops,
      canManageBill,
      canExport,
      canDelete: isOwner
    };

    const records = mapRecords(rRaw);
    const bills = mapBills(bRaw);
    const now = nowPartsMMT();
    const selectedDate = (payload.date && /^\d{4}-\d{2}-\d{2}$/.test(payload.date)) ? payload.date : now.date;

    function buildResponse(extra = {}) {
      const scopedRecords = canSeeAllShops ? records : records.filter(r => r.shop === assignedShop);
      const scopedBills = canSeeAllShops ? bills : bills.filter(b => b.shop === assignedShop);
      const dailyReport = buildDailyReport(scopedRecords, scopedBills, selectedDate, visibleShops);

      return {
        ok: true,
        user: safeUser,
        todayDate: now.date,
        selectedDate,
        currentMonth: now.month,
        dailyReport,
        records: [...scopedRecords].reverse().slice(0, 300),
        billLedger: [...scopedBills].reverse().slice(0, 150),
        ...extra
      };
    }

    // ===== 1. CREATE PACKAGE RECORD =====
    if (action === 'create') {
      const { shop, customerPhone, serviceType, packageName, priceMMK, ussdCode, paymentMethod, txType, note = '' } = payload;
      const cleanPhone = String(customerPhone || '').replace(/[^\d+]/g, '').trim();
      if (!cleanPhone || cleanPhone.length < 7) {
        return res.status(400).json({ error: 'ဖုန်းနံပါတ် မှန်ကန်စွာ ထည့်ပါ။' });
      }
      if (!PAYMENTS.includes(paymentMethod)) {
        return res.status(400).json({ error: 'Payment Type (Cash / KPay / Wave) ရွေးချယ်ပါ။' });
      }
      const finalShop = (canSeeAllShops && SHOPS.includes(shop)) ? shop : assignedShop;
      const finalTxType = inferTxType(serviceType, txType);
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
        note: String(note || '').trim().slice(0, 150),
        paymentMethod,
        txType: finalTxType
      };

      await sheets.spreadsheets.values.append({
        spreadsheetId,
        range: `${REC_TAB}!A:O`,
        valueInputOption: 'RAW',
        requestBody: {
          values: [[
            rec.recordId, rec.date, rec.time, rec.month, rec.shop,
            rec.customerPhone, rec.serviceType, rec.packageName, rec.priceMMK,
            rec.ussdCode, rec.status, rec.staffEmail, rec.note, rec.paymentMethod, rec.txType
          ]]
        }
      });

      records.push(rec);
      return res.status(200).json(buildResponse({
        record: rec,
        message: `${SHOP_LABELS[finalShop]} • ${rec.customerPhone} (${rec.paymentMethod}) စာရင်းသွင်းပြီးပါပြီ!`
      }));
    }

    // ===== 2. UPDATE STATUS &/OR PAYMENT METHOD =====
    if (action === 'update_status') {
      const { recordId, status, paymentMethod, note } = payload;
      const target = records.find(r => r.recordId === recordId);
      if (!target) return res.status(404).json({ error: 'Record ရှာမတွေ့ပါ။' });
      if (!canSeeAllShops && target.shop !== assignedShop) {
        return res.status(403).json({ error: 'သင့်ဆိုင်ခွဲ၏ Record ကိုသာ ပြင်ဆင်ခွင့်ရှိပါသည်။' });
      }

      const allowedSt = ['Dialed', 'Success', 'Failed'];
      if (status && allowedSt.includes(status)) target.status = status;
      if (paymentMethod && PAYMENTS.includes(paymentMethod)) target.paymentMethod = paymentMethod;
      if (note !== undefined) target.note = String(note).trim().slice(0, 150);

      await sheets.spreadsheets.values.update({
        spreadsheetId,
        range: `${REC_TAB}!K${target.rowIdx}:O${target.rowIdx}`,
        valueInputOption: 'RAW',
        requestBody: {
          values: [[target.status, target.staffEmail, target.note, target.paymentMethod, target.txType]]
        }
      });

      return res.status(200).json(buildResponse({
        message: `${target.customerPhone} ကို ${target.status} (${target.paymentMethod}) ပြောင်းပြီးပါပြီ!`
      }));
    }

    // ===== 3. BILL AMOUNT CONTROL (STRICTLY OWNER ONLY) =====
    if (action === 'topup_bill') {
      if (!canManageBill) {
        return res.status(403).json({ error: 'Owner တစ်ဦးတည်းသာ ဘေလ်ပမာဏကို ထည့်သွင်း/ပြင်ဆင်ခွင့် ရှိပါသည်။' });
      }
      const { shop, type = 'Topup', amountMMK, note = '', billDate } = payload;
      if (!SHOPS.includes(shop)) return res.status(400).json({ error: 'ဆိုင်ခွဲ (Moe 1–4) ရွေးချယ်ပါ။' });

      const useDate = (billDate && /^\d{4}-\d{2}-\d{2}$/.test(billDate)) ? billDate : now.date;
      const rawAmt = Math.round(Number(amountMMK));
      if (!Number.isFinite(rawAmt)) return res.status(400).json({ error: 'ဘေလ်ပမာဏ မှန်ကန်စွာ ထည့်ပါ။' });

      let finalType = 'Topup';
      let finalDelta = rawAmt;
      let finalNote = String(note || '').trim().slice(0, 150);

      if (type === 'SetBalance') {
        if (rawAmt < 0) return res.status(400).json({ error: 'လက်ကျန်ပမာဏသည် 0 ထက် မနည်းရပါ။' });
        const curRep = buildDailyReport(records, bills, useDate, SHOPS);
        const curClosing = curRep.perShop[shop].closingBill;
        finalDelta = rawAmt - curClosing;
        if (finalDelta === 0) {
          return res.status(400).json({ error: `${SHOP_LABELS[shop]} ၏ လက်ကျန်သည် ${rawAmt.toLocaleString('en-US')} Ks ဖြစ်နေပြီးသားပါ။` });
        }
        finalType = 'SetBalance';
        finalNote = finalNote
          ? `${finalNote} (Set=${rawAmt.toLocaleString('en-US')})`
          : `လက်ကျန် ${rawAmt.toLocaleString('en-US')} Ks သတ်မှတ်`;
      } else if (type === 'Adjust') {
        if (rawAmt === 0) return res.status(400).json({ error: 'ညှိနှိုင်းမည့် ပမာဏ (+ သို့ -) ထည့်ပါ။' });
        finalType = 'Adjust';
      } else {
        if (rawAmt <= 0) return res.status(400).json({ error: 'ဖြည့်သွင်းမည့် ဘေလ်ပမာဏ မှန်ကန်စွာ ထည့်ပါ။' });
        finalType = 'Topup';
      }

      const billId = 'BL-' + Date.now().toString(36).toUpperCase();
      const entry = {
        billId,
        date: useDate,
        time: now.time,
        month: useDate.slice(0, 7),
        shop,
        type: finalType,
        amountMMK: finalDelta,
        staffEmail: currentUser.email,
        note: finalNote
      };

      await sheets.spreadsheets.values.append({
        spreadsheetId,
        range: `${BILL_TAB}!A:I`,
        valueInputOption: 'RAW',
        requestBody: {
          values: [[
            entry.billId, entry.date, entry.time, entry.month, entry.shop,
            entry.type, entry.amountMMK, entry.staffEmail, entry.note
          ]]
        }
      });

      bills.push(entry);
      const msg = finalType === 'SetBalance'
        ? `${SHOP_LABELS[shop]} ဘေလ်လက်ကျန်ကို ${rawAmt.toLocaleString('en-US')} Ks သတ်မှတ်ပြီးပါပြီ!`
        : `${SHOP_LABELS[shop]} ဘေလ်ကတ်သို့ ${finalDelta >= 0 ? '+' : ''}${finalDelta.toLocaleString('en-US')} Ks (${finalType}) ထည့်ပြီးပါပြီ!`;
      return res.status(200).json(buildResponse({ message: msg }));
    }

    // ===== 4. DELETE RECORD (OWNER ONLY) =====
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
              range: { sheetId: recordSheetId, dimension: 'ROWS', startIndex: target.rowIdx - 1, endIndex: target.rowIdx }
            }
          }]
        }
      });

      records.splice(idx, 1);
      return res.status(200).json(buildResponse({ message: 'Record ကို ဖျက်လိုက်ပါပြီ!' }));
    }

    // ===== 5. DELETE BILL ENTRY (OWNER ONLY) =====
    if (action === 'delete_bill') {
      if (!isOwner) return res.status(403).json({ error: 'Owner သာ ဘေလ်မှတ်တမ်းဖျက်ခွင့်ရှိပါသည်။' });
      const { billId } = payload;
      const idx = bills.findIndex(b => b.billId === billId);
      if (idx === -1) return res.status(404).json({ error: 'Bill entry ရှာမတွေ့ပါ။' });
      const target = bills[idx];

      await sheets.spreadsheets.batchUpdate({
        spreadsheetId,
        requestBody: {
          requests: [{
            deleteDimension: {
              range: { sheetId: billSheetId, dimension: 'ROWS', startIndex: target.rowIdx - 1, endIndex: target.rowIdx }
            }
          }]
        }
      });

      bills.splice(idx, 1);
      return res.status(200).json(buildResponse({ message: 'ဘေလ်မှတ်တမ်း ဖျက်လိုက်ပါပြီ!' }));
    }

    // ===== 6. LIST & DAILY REPORT =====
    return res.status(200).json(buildResponse());

  } catch (err) {
    console.error('USSD API Error:', err);
    if (err.message === 'MISSING_TOKEN' || err.message === 'INVALID_TOKEN') {
      return res.status(401).json({ error: 'UNAUTHORIZED', message: 'Google Sign-In ပြန်လည်ဝင်ရောက်ပါ။' });
    }
    return res.status(500).json({ error: 'SERVER_ERROR', message: err.message || 'Server error' });
  }
};
