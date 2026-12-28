const { google } = require('googleapis');
const { OAuth2Client } = require('google-auth-library');

const SHOPS = ['Moe_1', 'Moe_2', 'Moe_3'];
const SHOP_LABELS = { Moe_1: 'Moe 1', Moe_2: 'Moe 2', Moe_3: 'Moe 3' };
const TAB_NAME = 'Phone_Inventory';
const HEADERS = [
  'Phone_ID', 'Shop', 'Category', 'Barcode', 'Item_Name',
  'Price_Display', 'Price_Num', 'Cost_Code', 'Market_Price',
  'Condition_Error', 'Status', 'Created_By', 'Created_At',
  'Sold_By', 'Sold_At', 'Sold_Note', 'Transfer_Log'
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

function nowMMT() {
  return new Date(Date.now() + 6.5 * 3600 * 1000).toISOString().replace('T', ' ').slice(0, 19);
}

function extractBasePrice(priceStr) {
  const s = String(priceStr || '').replace(/,/g, '').trim();
  const m = s.match(/^(\d+)/);
  return m ? Number(m[1]) : 0;
}

async function ensurePhoneSheet(sheets, spreadsheetId) {
  const meta = await sheets.spreadsheets.get({ spreadsheetId });
  const sheetObj = meta.data.sheets.find(s => s.properties.title === TAB_NAME);
  if (!sheetObj) {
    const added = await sheets.spreadsheets.batchUpdate({
      spreadsheetId,
      requestBody: { requests: [{ addSheet: { properties: { title: TAB_NAME } } }] }
    });
    await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: `${TAB_NAME}!A1:Q1`,
      valueInputOption: 'RAW',
      requestBody: { values: [HEADERS] }
    });
    return added.data.replies[0].addSheet.properties.sheetId;
  }
  // Ensure Column Q header exists for Transfer_Log
  const hCheck = await sheets.spreadsheets.values.get({
    spreadsheetId,
    range: `${TAB_NAME}!Q1`
  });
  if (!hCheck.data.values || !hCheck.data.values[0] || !hCheck.data.values[0][0]) {
    await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: `${TAB_NAME}!Q1`,
      valueInputOption: 'RAW',
      requestBody: { values: [['Transfer_Log']] }
    });
  }
  return sheetObj.properties.sheetId;
}

function mapRows(raw) {
  return (raw || []).map((r, i) => ({
    rowIdx: i + 2,
    phoneId: String(r[0] || '').trim(),
    shop: String(r[1] || 'Moe_1').trim(),
    category: String(r[2] || 'Second Hand').trim(),
    barcode: String(r[3] || '').trim(),
    itemName: String(r[4] || '').trim(),
    priceDisplay: String(r[5] || '').trim(),
    priceNum: Number(String(r[6] || '').replace(/,/g, '')) || extractBasePrice(r[5]),
    costCode: String(r[7] || '').trim(),         // Col H: Cost_Code (Owner Only)
    marketPrice: String(r[8] || '').trim(),      // Col I: Market_Price
    conditionError: String(r[9] || '').trim(),   // Col J: Condition_Error
    status: String(r[10] || 'Available').trim(), // Col K: Status
    createdBy: String(r[11] || '').trim(),       // Col L: Created_By
    createdAt: String(r[12] || '').trim(),       // Col M: Created_At
    soldBy: String(r[13] || '').trim(),          // Col N: Sold_By
    soldAt: String(r[14] || '').trim(),          // Col O: Sold_At
    soldNote: String(r[15] || '').trim(),        // Col P: Sold_Note
    transferLog: String(r[16] || '').trim()      // Col Q: Transfer_Log
  })).filter(p => p.phoneId && p.itemName);
}

function serializePhone(p, isOwner) {
  const out = {
    phoneId: p.phoneId,
    shop: p.shop,
    shopLabel: SHOP_LABELS[p.shop] || p.shop,
    category: p.category,
    barcode: p.barcode,
    itemName: p.itemName,
    priceDisplay: p.priceDisplay,
    priceNum: p.priceNum,
    marketPrice: p.marketPrice,
    conditionError: p.conditionError,
    status: p.status,
    createdBy: p.createdBy,
    createdAt: p.createdAt,
    soldBy: p.soldBy,
    soldAt: p.soldAt,
    soldNote: p.soldNote,
    transferLog: p.transferLog
  };
  if (isOwner) out.costCode = p.costCode;
  return out;
}

function buildSummary(phones, isOwner) {
  const summary = {
    availableTotal: 0,
    soldOutTotal: 0,
    brandNewAvail: 0,
    secondHandAvail: 0,
    byShopAvail: { Moe_1: 0, Moe_2: 0, Moe_3: 0 },
    byShopSold: { Moe_1: 0, Moe_2: 0, Moe_3: 0 },
    availStockValue: 0
  };
  phones.forEach(p => {
    if (p.status === 'Sold Out') {
      summary.soldOutTotal += 1;
      if (summary.byShopSold[p.shop] !== undefined) summary.byShopSold[p.shop] += 1;
    } else {
      summary.availableTotal += 1;
      if (isOwner) summary.availStockValue += (p.priceNum || 0);
      if (p.category === 'Brand New') summary.brandNewAvail += 1;
      else summary.secondHandAvail += 1;
      if (summary.byShopAvail[p.shop] !== undefined) summary.byShopAvail[p.shop] += 1;
    }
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

    const phoneSheetId = await ensurePhoneSheet(sheets, spreadsheetId);

    const batch = await sheets.spreadsheets.values.batchGet({
      spreadsheetId,
      ranges: ['Users!A2:F500', `${TAB_NAME}!A2:Q5000`]
    });

    const [uRaw, pRaw] = batch.data.valueRanges.map(v => v.values || []);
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
    const canModifyShop = (shop) => isOwner || currentUser.shop === 'All' || currentUser.shop === shop;
    const safeUser = {
      email: currentUser.email,
      name: googleUser.name,
      picture: googleUser.picture,
      role: currentUser.role,
      shop: currentUser.shop
    };

    const phones = mapRows(pRaw);

    // ===== 1. CREATE PHONE =====
    if (action === 'create') {
      const { shop, category, barcode = '', itemName, priceDisplay, costCode = '', marketPrice = '', conditionError = '' } = payload;
      if (!SHOPS.includes(shop)) return res.status(400).json({ error: 'ဆိုင်ခွဲ (Moe 1 / 2 / 3) ရွေးချယ်ပါ။' });
      if (!canModifyShop(shop)) return res.status(403).json({ error: 'သင့်ဆိုင်ခွဲအတွက်သာ ဖုန်းအသစ်ထည့်ခွင့်ရှိပါသည်။' });
      if (!itemName || !String(itemName).trim()) return res.status(400).json({ error: 'ဖုန်းမော်ဒယ်အမည် ထည့်ပါ။' });
      if (!priceDisplay || !String(priceDisplay).trim()) return res.status(400).json({ error: 'ရောင်းဈေး ထည့်ပါ။' });

      let maxNum = 0;
      phones.forEach(p => {
        const m = p.phoneId.match(/^PH-(\d+)$/);
        if (m) maxNum = Math.max(maxNum, Number(m[1]));
      });
      const phoneId = `PH-${String(maxNum + 1).padStart(4, '0')}`;
      const priceNum = extractBasePrice(priceDisplay);
      const now = nowMMT();

      const newPhone = {
        phoneId,
        shop,
        category: category === 'Brand New' ? 'Brand New' : 'Second Hand',
        barcode: String(barcode).trim().toUpperCase(),
        itemName: String(itemName).trim(),
        priceDisplay: String(priceDisplay).trim(),
        priceNum,
        costCode: isOwner ? String(costCode).trim() : '',
        marketPrice: String(marketPrice).trim(),
        conditionError: String(conditionError).trim(),
        status: 'Available',
        createdBy: currentUser.email,
        createdAt: now,
        soldBy: '',
        soldAt: '',
        soldNote: '',
        transferLog: ''
      };

      await sheets.spreadsheets.values.append({
        spreadsheetId,
        range: `${TAB_NAME}!A:Q`,
        valueInputOption: 'RAW',
        requestBody: {
          values: [[
            newPhone.phoneId, newPhone.shop, newPhone.category, newPhone.barcode, newPhone.itemName,
            newPhone.priceDisplay, newPhone.priceNum, newPhone.costCode, newPhone.marketPrice,
            newPhone.conditionError, newPhone.status, newPhone.createdBy, newPhone.createdAt, '', '', '', ''
          ]]
        }
      });
      phones.push(newPhone);

      return res.status(200).json({
        ok: true,
        message: `${newPhone.itemName} (${SHOP_LABELS[shop]}) ကို စာရင်းထည့်ပြီးပါပြီ!`,
        user: safeUser,
        summary: buildSummary(phones, isOwner),
        phones: phones.map(p => serializePhone(p, isOwner))
      });
    }

    // ===== 2. UPDATE PHONE =====
    if (action === 'update') {
      const { phoneId, shop, category, barcode, itemName, priceDisplay, costCode, marketPrice, conditionError } = payload;
      const target = phones.find(p => p.phoneId === phoneId);
      if (!target) return res.status(404).json({ error: 'ဖုန်းစာရင်း ရှာမတွေ့ပါ။' });
      if (!canModifyShop(target.shop) || (shop && !canModifyShop(shop))) {
        return res.status(403).json({ error: 'ဤဆိုင်ခွဲ၏ ဖုန်းကို ပြင်ဆင်ခွင့်မရှိပါ။' });
      }

      target.shop = SHOPS.includes(shop) ? shop : target.shop;
      target.category = category === 'Brand New' ? 'Brand New' : 'Second Hand';
      target.barcode = String(barcode ?? target.barcode).trim().toUpperCase();
      target.itemName = String(itemName ?? target.itemName).trim();
      target.priceDisplay = String(priceDisplay ?? target.priceDisplay).trim();
      target.priceNum = extractBasePrice(target.priceDisplay);
      if (isOwner && costCode !== undefined) target.costCode = String(costCode).trim();
      target.marketPrice = String(marketPrice ?? target.marketPrice).trim();
      target.conditionError = String(conditionError ?? target.conditionError).trim();

      await sheets.spreadsheets.values.update({
        spreadsheetId,
        range: `${TAB_NAME}!A${target.rowIdx}:Q${target.rowIdx}`,
        valueInputOption: 'RAW',
        requestBody: {
          values: [[
            target.phoneId, target.shop, target.category, target.barcode, target.itemName,
            target.priceDisplay, target.priceNum, target.costCode, target.marketPrice,
            target.conditionError, target.status, target.createdBy, target.createdAt,
            target.soldBy, target.soldAt, target.soldNote, target.transferLog
          ]]
        }
      });

      return res.status(200).json({
        ok: true,
        message: `${target.itemName} အချက်အလက် ပြင်ဆင်ပြီးပါပြီ!`,
        user: safeUser,
        summary: buildSummary(phones, isOwner),
        phones: phones.map(p => serializePhone(p, isOwner))
      });
    }

    // ===== 3. TRANSFER SHOP (NEW) =====
    if (action === 'transfer') {
      const { phoneId, toShop, transferNote = '' } = payload;
      const target = phones.find(p => p.phoneId === phoneId);
      if (!target) return res.status(404).json({ error: 'ဖုန်းစာရင်း ရှာမတွေ့ပါ။' });
      if (target.status === 'Sold Out') {
        return res.status(400).json({ error: 'Sold Out ဖြစ်ပြီးသားဖုန်းကို Transfer လုပ်၍မရပါ။' });
      }
      if (!SHOPS.includes(toShop)) {
        return res.status(400).json({ error: 'လွှဲပြောင်းမည့် ဆိုင်ခွဲ (Moe 1 / 2 / 3) ရွေးချယ်ပါ။' });
      }
      if (toShop === target.shop) {
        return res.status(400).json({ error: 'လက်ရှိဆိုင်နှင့် တူနေပါသည်။ အခြားဆိုင်ခွဲ ရွေးပါ။' });
      }
      if (!canModifyShop(target.shop)) {
        return res.status(403).json({ error: 'သင့်ဆိုင်ခွဲရှိ ဖုန်းကိုသာ Transfer လုပ်ခွင့်ရှိပါသည်။' });
      }

      const fromLabel = SHOP_LABELS[target.shop] || target.shop;
      const toLabel = SHOP_LABELS[toShop] || toShop;
      const cleanNote = String(transferNote || '').trim().slice(0, 100);
      const stamp = nowMMT().slice(0, 16);
      const entry = `${stamp}: ${fromLabel} → ${toLabel} (${currentUser.email})${cleanNote ? ' [' + cleanNote + ']' : ''}`;
      const newLog = target.transferLog ? `${entry} | ${target.transferLog}`.slice(0, 500) : entry;

      target.shop = toShop;
      target.transferLog = newLog;

      await sheets.spreadsheets.values.batchUpdate({
        spreadsheetId,
        requestBody: {
          valueInputOption: 'RAW',
          data: [
            { range: `${TAB_NAME}!B${target.rowIdx}`, values: [[target.shop]] },
            { range: `${TAB_NAME}!Q${target.rowIdx}`, values: [[target.transferLog]] }
          ]
        }
      });

      return res.status(200).json({
        ok: true,
        message: `${target.itemName} ကို ${fromLabel} မှ ${toLabel} သို့ Transfer လုပ်ပြီးပါပြီ!`,
        user: safeUser,
        summary: buildSummary(phones, isOwner),
        phones: phones.map(p => serializePhone(p, isOwner))
      });
    }

    // ===== 4. DELETE PHONE (NEW) =====
    if (action === 'delete') {
      const { phoneId } = payload;
      const idx = phones.findIndex(p => p.phoneId === phoneId);
      if (idx === -1) return res.status(404).json({ error: 'ဖုန်းစာရင်း ရှာမတွေ့ပါ။' });
      const target = phones[idx];
      if (!canModifyShop(target.shop)) {
        return res.status(403).json({ error: 'သင့်ဆိုင်ခွဲရှိ ဖုန်းကိုသာ ဖျက်ခွင့်ရှိပါသည်။' });
      }

      await sheets.spreadsheets.batchUpdate({
        spreadsheetId,
        requestBody: {
          requests: [{
            deleteDimension: {
              range: {
                sheetId: phoneSheetId,
                dimension: 'ROWS',
                startIndex: target.rowIdx - 1,
                endIndex: target.rowIdx
              }
            }
          }]
        }
      });

      phones.splice(idx, 1);

      return res.status(200).json({
        ok: true,
        message: `${target.itemName} (${SHOP_LABELS[target.shop]}) ကို စာရင်းထဲမှ ဖျက်လိုက်ပါပြီ!`,
        user: safeUser,
        summary: buildSummary(phones, isOwner),
        phones: phones.map(p => serializePhone(p, isOwner))
      });
    }

    // ===== 5. MARK SOLD OUT =====
    if (action === 'mark_sold') {
      const { phoneId, soldNote = '' } = payload;
      const target = phones.find(p => p.phoneId === phoneId);
      if (!target) return res.status(404).json({ error: 'ဖုန်းစာရင်း ရှာမတွေ့ပါ။' });
      if (!canModifyShop(target.shop)) {
        return res.status(403).json({ error: 'သင့်ဆိုင်ခွဲ၏ ဖုန်းကိုသာ Sold Out လုပ်ခွင့်ရှိပါသည်။' });
      }

      target.status = 'Sold Out';
      target.soldBy = currentUser.email;
      target.soldAt = nowMMT();
      target.soldNote = String(soldNote || '').trim().slice(0, 150);

      await sheets.spreadsheets.values.update({
        spreadsheetId,
        range: `${TAB_NAME}!K${target.rowIdx}:P${target.rowIdx}`,
        valueInputOption: 'RAW',
        requestBody: {
          values: [[target.status, target.createdBy, target.createdAt, target.soldBy, target.soldAt, target.soldNote]]
        }
      });

      return res.status(200).json({
        ok: true,
        message: `${target.itemName} ကို Sold Out မှတ်သားပြီးပါပြီ!`,
        user: safeUser,
        summary: buildSummary(phones, isOwner),
        phones: phones.map(p => serializePhone(p, isOwner))
      });
    }

    // ===== 6. RESTORE TO AVAILABLE =====
    if (action === 'restore') {
      const { phoneId } = payload;
      const target = phones.find(p => p.phoneId === phoneId);
      if (!target) return res.status(404).json({ error: 'ဖုန်းစာရင်း ရှာမတွေ့ပါ။' });
      if (!canModifyShop(target.shop)) {
        return res.status(403).json({ error: 'ပြန်ဖွင့်ခွင့် မရှိပါ။' });
      }

      target.status = 'Available';
      target.soldBy = '';
      target.soldAt = '';
      target.soldNote = '';

      await sheets.spreadsheets.values.update({
        spreadsheetId,
        range: `${TAB_NAME}!K${target.rowIdx}:P${target.rowIdx}`,
        valueInputOption: 'RAW',
        requestBody: {
          values: [[target.status, target.createdBy, target.createdAt, '', '', '']]
        }
      });

      return res.status(200).json({
        ok: true,
        message: `${target.itemName} ကို ရနိုင်သောစာရင်း (Available) ထဲ ပြန်ထည့်ပြီးပါပြီ!`,
        user: safeUser,
        summary: buildSummary(phones, isOwner),
        phones: phones.map(p => serializePhone(p, isOwner))
      });
    }

    // ===== 7. LIST ALL PHONES =====
    return res.status(200).json({
      ok: true,
      user: safeUser,
      summary: buildSummary(phones, isOwner),
      phones: phones.map(p => serializePhone(p, isOwner))
    });

  } catch (err) {
    console.error('Phone API Error:', err);
    if (err.message === 'MISSING_TOKEN' || err.message === 'INVALID_TOKEN') {
      return res.status(401).json({ error: 'UNAUTHORIZED', message: 'Google Sign-In ပြန်လည်ဝင်ရောက်ပါ။' });
    }
    return res.status(500).json({ error: 'SERVER_ERROR', message: err.message || 'Server error' });
  }
};
