const { google } = require('googleapis');
const { OAuth2Client } = require('google-auth-library');

const SHOPS = ['Moe_1', 'Moe_2', 'Moe_3'];
const TAB_NAME = 'Phone_Inventory';
const HEADERS = [
  'Item_ID', 'Shop', 'Category', 'Barcode', 'Item_Name',
  'Sell_Price', 'Base_Price_MMK', 'Market_Price', 'Buy_Price',
  'Condition_Error', 'Status', 'Created_At', 'Created_By',
  'Sold_At', 'Sold_By', 'Sold_Price'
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

function parseBasePrice(priceStr) {
  const clean = String(priceStr || '').replace(/,/g, '').trim();
  const m = clean.match(/^(\d+)/);
  return m ? Number(m[1]) : 0;
}

async function ensurePhoneSheet(sheets, spreadsheetId) {
  const meta = await sheets.spreadsheets.get({ spreadsheetId });
  const exists = meta.data.sheets.some(s => s.properties.title === TAB_NAME);
  if (!exists) {
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId,
      requestBody: { requests: [{ addSheet: { properties: { title: TAB_NAME } } }] }
    });
    await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: `${TAB_NAME}!A1:P1`,
      valueInputOption: 'RAW',
      requestBody: { values: [HEADERS] }
    });
  }
}

function mapRows(raw) {
  return (raw || []).map((r, i) => ({
    rowIdx: i + 2,
    itemId: String(r[0] || '').trim(),
    shop: String(r[1] || '').trim(),
    category: String(r[2] || 'Second Hand').trim(),
    barcode: String(r[3] || '').trim(),
    itemName: String(r[4] || '').trim(),
    sellPrice: String(r[5] || '').trim(),
    basePrice: Number(String(r[6] || '').replace(/,/g, '')) || parseBasePrice(r[5]),
    marketPrice: String(r[7] || '').trim(),
    buyPrice: String(r[8] || '').trim(),
    condition: String(r[9] || '').trim(),
    status: String(r[10] || 'Available').trim(),
    createdAt: String(r[11] || '').trim(),
    createdBy: String(r[12] || '').trim(),
    soldAt: String(r[13] || '').trim(),
    soldBy: String(r[14] || '').trim(),
    soldPrice: String(r[15] || '').trim()
  })).filter(x => x.itemId && x.itemName);
}

function sanitizeForRole(items, isOwner) {
  return items.map(it => {
    const out = {
      itemId: it.itemId,
      shop: it.shop,
      category: it.category,
      barcode: it.barcode,
      itemName: it.itemName,
      sellPrice: it.sellPrice,
      basePrice: it.basePrice,
      marketPrice: it.marketPrice,
      condition: it.condition,
      status: it.status,
      createdAt: it.createdAt,
      createdBy: it.createdBy,
      soldAt: it.soldAt,
      soldBy: it.soldBy,
      soldPrice: it.soldPrice
    };
    if (isOwner) out.buyPrice = it.buyPrice;
    return out;
  });
}

function buildStats(items, isOwner) {
  const byShop = {
    Moe_1: { available: 0, sold: 0, brandNew: 0, secondHand: 0 },
    Moe_2: { available: 0, sold: 0, brandNew: 0, secondHand: 0 },
    Moe_3: { available: 0, sold: 0, brandNew: 0, secondHand: 0 }
  };
  let totalAvailable = 0;
  let totalSold = 0;
  let totalAvailValue = 0;
  let totalSoldValue = 0;

  items.forEach(it => {
    const bucket = byShop[it.shop];
    if (it.status === 'Sold Out') {
      totalSold++;
      if (bucket) bucket.sold++;
      totalSoldValue += parseBasePrice(it.soldPrice || it.sellPrice);
    } else {
      totalAvailable++;
      if (bucket) {
        bucket.available++;
        if (it.category === 'Brand New') bucket.brandNew++;
        else bucket.secondHand++;
      }
      totalAvailValue += it.basePrice || 0;
    }
  });

  const stats = { totalAvailable, totalSold, byShop };
  if (isOwner) {
    stats.totalAvailValue = totalAvailValue;
    stats.totalSoldValue = totalSoldValue;
  }
  return stats;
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

    await ensurePhoneSheet(sheets, spreadsheetId);

    const batch = await sheets.spreadsheets.values.batchGet({
      spreadsheetId,
      ranges: ['Users!A2:F500', `${TAB_NAME}!A2:P5000`]
    });

    const [uRaw, pRaw] = batch.data.valueRanges.map(v => v.values || []);

    const users = uRaw.map((r, i) => ({
      rowIdx: i + 2,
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
    const items = mapRows(pRaw);

    function canModifyShop(shop) {
      return isOwner || currentUser.shop === 'All' || currentUser.shop === shop;
    }

    // ===== 1. CREATE NEW PHONE =====
    if (action === 'create') {
      const { shop, category, barcode = '', itemName, sellPrice, marketPrice = '', buyPrice = '', condition = '' } = payload;
      if (!SHOPS.includes(shop)) return res.status(400).json({ error: 'ဆိုင်ခွဲ (Moe 1 / 2 / 3) မှန်ကန်စွာ ရွေးပါ။' });
      if (!canModifyShop(shop)) return res.status(403).json({ error: 'သင့်ဆိုင်ခွဲအတွက်သာ ဖုန်းအသစ်ထည့်ခွင့်ရှိပါသည်။' });
      if (!itemName || !String(itemName).trim()) return res.status(400).json({ error: 'ဖုန်းအမည် (Item Name) ထည့်ပါ။' });
      if (!sellPrice || !String(sellPrice).trim()) return res.status(400).json({ error: 'ရောင်းဈေး (Price) ထည့်ပါ။' });

      const cleanCat = category === 'Brand New' ? 'Brand New' : 'Second Hand';
      const cleanSell = String(sellPrice).trim();
      const baseNum = parseBasePrice(cleanSell);
      const itemId = 'PH-' + Date.now().toString(36).toUpperCase();
      const ts = nowMMT();

      const row = [
        itemId, shop, cleanCat, String(barcode).trim(), String(itemName).trim(),
        cleanSell, baseNum, String(marketPrice).trim(), isOwner ? String(buyPrice).trim() : '',
        String(condition).trim(), 'Available', ts, currentUser.email, '', '', ''
      ];

      await sheets.spreadsheets.values.append({
        spreadsheetId,
        range: `${TAB_NAME}!A:P`,
        valueInputOption: 'RAW',
        requestBody: { values: [row] }
      });

      items.push({
        rowIdx: items.length + 2,
        itemId, shop, category: cleanCat, barcode: row[3], itemName: row[4],
        sellPrice: cleanSell, basePrice: baseNum, marketPrice: row[7], buyPrice: row[8],
        condition: row[9], status: 'Available', createdAt: ts, createdBy: currentUser.email,
        soldAt: '', soldBy: '', soldPrice: ''
      });

      return res.status(200).json({
        ok: true,
        message: `${row[4]} ကို ${shop.replace('_', ' ')} စာရင်းထဲ ထည့်သွင်းပြီးပါပြီ!`,
        user: { email: currentUser.email, name: googleUser.name, role: currentUser.role, shop: currentUser.shop },
        stats: buildStats(items, isOwner),
        items: sanitizeForRole([...items].reverse(), isOwner)
      });
    }

    // ===== 2. MARK SOLD OUT =====
    if (action === 'mark_sold') {
      const { itemId, soldPrice = '' } = payload;
      const target = items.find(x => x.itemId === itemId);
      if (!target) return res.status(404).json({ error: 'ဖုန်းစာရင်း ရှာမတွေ့ပါ။' });
      if (!canModifyShop(target.shop)) return res.status(403).json({ error: 'သင့်ဆိုင်ခွဲဖုန်းကိုသာ Sold Out လုပ်ခွင့်ရှိပါသည်။' });

      const ts = nowMMT();
      const finalSoldPrice = String(soldPrice || target.sellPrice).trim();

      await sheets.spreadsheets.values.update({
        spreadsheetId,
        range: `${TAB_NAME}!K${target.rowIdx}:P${target.rowIdx}`,
        valueInputOption: 'RAW',
        requestBody: { values: [['Sold Out', target.createdAt, target.createdBy, ts, currentUser.email, finalSoldPrice]] }
      });

      target.status = 'Sold Out';
      target.soldAt = ts;
      target.soldBy = currentUser.email;
      target.soldPrice = finalSoldPrice;

      return res.status(200).json({
        ok: true,
        message: `${target.itemName} ကို Sold Out အဖြစ် မှတ်သားပြီးပါပြီ!`,
        stats: buildStats(items, isOwner),
        items: sanitizeForRole([...items].reverse(), isOwner)
      });
    }

    // ===== 3. RESTORE TO AVAILABLE =====
    if (action === 'restore') {
      const { itemId } = payload;
      const target = items.find(x => x.itemId === itemId);
      if (!target) return res.status(404).json({ error: 'ဖုန်းစာရင်း ရှာမတွေ့ပါ။' });
      if (!canModifyShop(target.shop)) return res.status(403).json({ error: 'ပြန်လည်ပြင်ဆင်ခွင့် မရှိပါ။' });

      await sheets.spreadsheets.values.update({
        spreadsheetId,
        range: `${TAB_NAME}!K${target.rowIdx}:P${target.rowIdx}`,
        valueInputOption: 'RAW',
        requestBody: { values: [['Available', target.createdAt, target.createdBy, '', '', '']] }
      });

      target.status = 'Available';
      target.soldAt = '';
      target.soldBy = '';
      target.soldPrice = '';

      return res.status(200).json({
        ok: true,
        message: `${target.itemName} ကို Available စာရင်းထဲ ပြန်ထည့်ပြီးပါပြီ!`,
        stats: buildStats(items, isOwner),
        items: sanitizeForRole([...items].reverse(), isOwner)
      });
    }

    // ===== 4. UPDATE PHONE (OWNER OR ASSIGNED SHOP) =====
    if (action === 'update') {
      const { itemId, shop, category, barcode, itemName, sellPrice, marketPrice, buyPrice, condition } = payload;
      const target = items.find(x => x.itemId === itemId);
      if (!target) return res.status(404).json({ error: 'ဖုန်းစာရင်း ရှာမတွေ့ပါ။' });
      if (!isOwner && !canModifyShop(target.shop)) return res.status(403).json({ error: 'ပြင်ဆင်ခွင့် မရှိပါ။' });

      const newShop = isOwner && SHOPS.includes(shop) ? shop : target.shop;
      const newCat = category === 'Brand New' ? 'Brand New' : 'Second Hand';
      const newSell = String(sellPrice || target.sellPrice).trim();
      const newBase = parseBasePrice(newSell);
      const newBuy = isOwner ? String(buyPrice ?? target.buyPrice).trim() : target.buyPrice;

      const updatedRow = [
        target.itemId, newShop, newCat, String(barcode ?? target.barcode).trim(),
        String(itemName || target.itemName).trim(), newSell, newBase,
        String(marketPrice ?? target.marketPrice).trim(), newBuy,
        String(condition ?? target.condition).trim()
      ];

      await sheets.spreadsheets.values.update({
        spreadsheetId,
        range: `${TAB_NAME}!A${target.rowIdx}:J${target.rowIdx}`,
        valueInputOption: 'RAW',
        requestBody: { values: [updatedRow] }
      });

      Object.assign(target, {
        shop: newShop, category: newCat, barcode: updatedRow[3], itemName: updatedRow[4],
        sellPrice: newSell, basePrice: newBase, marketPrice: updatedRow[7],
        buyPrice: newBuy, condition: updatedRow[9]
      });

      return res.status(200).json({
        ok: true,
        message: `${target.itemName} အချက်အလက် ပြင်ဆင်ပြီးပါပြီ!`,
        stats: buildStats(items, isOwner),
        items: sanitizeForRole([...items].reverse(), isOwner)
      });
    }

    // ===== 5. LIST ALL PHONES =====
    return res.status(200).json({
      ok: true,
      user: {
        email: currentUser.email,
        name: googleUser.name,
        picture: googleUser.picture,
        role: currentUser.role,
        shop: currentUser.shop
      },
      stats: buildStats(items, isOwner),
      items: sanitizeForRole([...items].reverse(), isOwner)
    });

  } catch (err) {
    console.error('Phones API Error:', err);
    if (err.message === 'MISSING_TOKEN' || err.message === 'INVALID_TOKEN') {
      return res.status(401).json({ error: 'UNAUTHORIZED', message: 'Google Sign-In ပြန်လည်ဝင်ရောက်ပါ။' });
    }
    return res.status(500).json({ error: 'SERVER_ERROR', message: err.message || 'Server error' });
  }
};
