const { google } = require('googleapis');
const { OAuth2Client } = require('google-auth-library');

const SHOPS = ['Moe_1', 'Moe_2', 'Moe_3', 'Moe_4'];
const SHOP_LABELS = { Moe_1: 'Moe 1', Moe_2: 'Moe 2', Moe_3: 'Moe 3', Moe_4: 'Moe 4' };

const DEFAULT_KPI_ROWS = [
  ['PHONE_123', 'Moe 1/2/3', 'Phone', 40000, 100, 1.10, 0.05, 20000, 1.20, 0.0625, 50000, 1.35, 0.085714, 120000, 'NO'],
  ['ACC_123', 'Moe 1/2/3', 'Accessories', 0.40, 10000000, 1.05, 0.175, 35000, 1.15, 0.116666, 70000, 1.35, 0.107143, 150000, 'NO'],
  ['SPARE_4', 'Moe 4', 'Spare Parts', 0.20, 10000000, 1.05, 0.30, 30000, 1.12, 0.25, 60000, 1.20, 0.325, 130000, 'NO'],
  ['MGR_PHONE', 'Manager', 'Phone', 0, 0, 1.05, 0, 20000, 1.15, 0, 50000, 1.30, 0, 100000, 'YES'],
  ['MGR_SALES', 'Manager', 'Sales', 0, 0, 1.05, 0, 20000, 1.10, 0, 50000, 1.25, 0, 100000, 'YES']
];

const DEFAULT_SPLIT_ROWS = [
  ['Moe_1', 0.40, 0.30, 0.30, 0, 0],
  ['Moe_2', 0.40, 0.30, 0.30, 0, 0],
  ['Moe_3', 0.40, 0.30, 0.30, 0, 0],
  ['Moe_4', 0.60, 0.40, 0, 0, 0],
  ['Manager', 1.00, 0, 0, 0, 0]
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

async function ensureStructure(sheets, spreadsheetId, ownerEmail) {
  const meta = await sheets.spreadsheets.get({ spreadsheetId });
  const existing = new Set(meta.data.sheets.map(s => s.properties.title));

  const requiredTabs = ['Users', 'Setup_KPI', 'Setup_Split', 'Daily_Sales', 'Monthly_Baseline'];
  const toCreate = requiredTabs.filter(t => !existing.has(t));

  if (toCreate.length > 0) {
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId,
      requestBody: {
        requests: toCreate.map(title => ({ addSheet: { properties: { title } } }))
      }
    });
  }

  const headerMap = {
    Users: [['Email', 'Name', 'Role', 'Shop', 'Active', 'Last_Login']],
    Setup_KPI: [['Rule_ID', 'Shop_Group', 'Metric', 'GP_Value', 'Ref_Base', 'L1_Target', 'L1_Pool', 'L1_Bonus', 'L2_Target', 'L2_Pool', 'L2_Bonus', 'L3_Target', 'L3_Pool', 'L3_Bonus', 'Is_Fixed']],
    Setup_Split: [['Shop', 'Supervisor_Pct', 'Sales1_Pct', 'Sales2_Pct', 'Sales3_Pct', 'Sales4_Pct']],
    Daily_Sales: [['Entry_ID', 'Date', 'Month', 'Shop', 'Phone_Sold', 'Sales_MMK', 'Submitted_By', 'Updated_At', 'Note']],
    Monthly_Baseline: [['Month', 'Shop', 'Phone_Sold', 'Sales_MMK']]
  };

  for (const tab of requiredTabs) {
    const check = await sheets.spreadsheets.values.get({ spreadsheetId, range: `${tab}!A1:A2` });
    const rows = check.data.values || [];
    if (rows.length === 0) {
      let seed = [...headerMap[tab]];
      if (tab === 'Users' && ownerEmail) {
        seed.push([ownerEmail.toLowerCase().trim(), 'Owner', 'Owner', 'All', 'Allow', '']);
      } else if (tab === 'Setup_KPI') {
        seed = seed.concat(DEFAULT_KPI_ROWS);
      } else if (tab === 'Setup_Split') {
        seed = seed.concat(DEFAULT_SPLIT_ROWS);
      }
      await sheets.spreadsheets.values.update({
        spreadsheetId,
        range: `${tab}!A1`,
        valueInputOption: 'USER_ENTERED',
        requestBody: { values: seed }
      });
    }
  }
}

function num(v) {
  if (v === '' || v === null || v === undefined) return null;
  const n = Number(String(v).replace(/,/g, ''));
  return Number.isFinite(n) ? n : null;
}

function getPrevMonths(ym, count = 3) {
  const [y, m] = ym.split('-').map(Number);
  const res = [];
  for (let i = count; i >= 1; i--) {
    const d = new Date(Date.UTC(y, m - 1 - i, 1));
    res.push(`${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, '0')}`);
  }
  return res;
}

function calcTierBonus(rule) {
  if (rule.isFixed) {
    return {
      l1Bonus: Math.round(rule.l1Bonus),
      l2Bonus: Math.round(rule.l2Bonus),
      l3Bonus: Math.round(rule.l3Bonus)
    };
  }
  return {
    l1Bonus: Math.round(Math.max(0, rule.l1Target - 1) * rule.refBase * rule.gpValue * rule.l1Pool),
    l2Bonus: Math.round(Math.max(0, rule.l2Target - 1) * rule.refBase * rule.gpValue * rule.l2Pool),
    l3Bonus: Math.round(Math.max(0, rule.l3Target - 1) * rule.refBase * rule.gpValue * rule.l3Pool)
  };
}

function evalLevel(actual, target, rule) {
  if (actual === null || actual === undefined) {
    return { pct: null, level: 0, status: 'No Data', bonus: 0, nextLevel: 1, nextTargetPct: rule.l1Target, gapPct: null };
  }
  if (target === null || target === undefined || target <= 0) {
    return { pct: null, level: 0, status: 'Waiting 3 Months', bonus: 0, nextLevel: 1, nextTargetPct: rule.l1Target, gapPct: null };
  }
  const pct = actual / target;
  const { l1Bonus, l2Bonus, l3Bonus } = calcTierBonus(rule);

  if (pct >= rule.l3Target) {
    return { pct, level: 3, status: 'Level 3', bonus: l3Bonus, nextLevel: null, nextTargetPct: rule.l3Target, gapPct: 0 };
  }
  if (pct >= rule.l2Target) {
    return { pct, level: 2, status: 'Level 2', bonus: l2Bonus, nextLevel: 3, nextTargetPct: rule.l3Target, gapPct: rule.l3Target - pct };
  }
  if (pct >= rule.l1Target) {
    return { pct, level: 1, status: 'Level 1', bonus: l1Bonus, nextLevel: 2, nextTargetPct: rule.l2Target, gapPct: rule.l2Target - pct };
  }
  return { pct, level: 0, status: 'No Bonus', bonus: 0, nextLevel: 1, nextTargetPct: rule.l1Target, gapPct: rule.l1Target - pct };
}

function buildAnalytics(kpiRules, splitRules, baselineRows, dailyRows, selectedMonth) {
  const rulesById = {};
  kpiRules.forEach(r => { rulesById[r.ruleId] = r; });

  const splitByShop = {};
  splitRules.forEach(s => { splitByShop[s.shop] = s; });

  // Aggregate daily sales by Month + Shop
  const dailyAgg = {};
  const allMonthsSet = new Set();
  const todayYMD = new Date(Date.now() + 6.5 * 3600 * 1000).toISOString().slice(0, 10); // MMT UTC+6:30
  const currentYM = todayYMD.slice(0, 7);
  allMonthsSet.add(currentYM);

  dailyRows.forEach(r => {
    if (!r.month || !r.shop) return;
    allMonthsSet.add(r.month);
    const key = `${r.month}|${r.shop}`;
    if (!dailyAgg[key]) dailyAgg[key] = { phone: 0, sales: 0, days: 0 };
    dailyAgg[key].phone += r.phone || 0;
    dailyAgg[key].sales += r.sales || 0;
    dailyAgg[key].days += 1;
  });

  // Baseline map
  const baseMap = {};
  baselineRows.forEach(r => {
    if (!r.month || !r.shop) return;
    allMonthsSet.add(r.month);
    baseMap[`${r.month}|${r.shop}`] = { phone: r.phone, sales: r.sales };
  });

  const sortedMonths = Array.from(allMonthsSet).sort();
  const activeMonth = selectedMonth && allMonthsSet.has(selectedMonth)
    ? selectedMonth
    : sortedMonths[sortedMonths.length - 1];

  function getActual(month, shop) {
    const key = `${month}|${shop}`;
    if (dailyAgg[key]) return { phone: dailyAgg[key].phone, sales: dailyAgg[key].sales, source: 'daily', days: dailyAgg[key].days };
    if (baseMap[key]) return { phone: baseMap[key].phone, sales: baseMap[key].sales, source: 'baseline', days: 0 };
    return { phone: null, sales: null, source: 'none', days: 0 };
  }

  function get3MoTarget(month, shop, field) {
    const prev = getPrevMonths(month, 3);
    const vals = prev.map(pm => getActual(pm, shop)[field]).filter(v => v !== null && v !== undefined);
    if (vals.length < 3) return null;
    // Prevent Moe_4 zero-baseline distortion if all 3 are 0
    if (vals.every(v => v === 0)) return null;
    return Math.round((vals[0] + vals[1] + vals[2]) / 3);
  }

  function computeMonth(month) {
    const shopResults = {};
    let totalPhone = 0;
    let totalSales = 0;
    let totalShopBonus = 0;
    let hasAnyPhone = false;
    let hasAnySales = false;

    SHOPS.forEach(shop => {
      const act = getActual(month, shop);
      const isMoe4 = shop === 'Moe_4';
      const phoneRule = rulesById['PHONE_123'];
      const salesRule = isMoe4 ? rulesById['SPARE_4'] : rulesById['ACC_123'];

      const phoneActual = isMoe4 ? null : act.phone;
      const phoneTarget = isMoe4 ? null : get3MoTarget(month, shop, 'phone');
      const phoneEval = isMoe4
        ? { pct: null, level: 0, status: 'N/A', bonus: 0, nextLevel: null, nextTargetPct: null, gapPct: null }
        : evalLevel(phoneActual, phoneTarget, phoneRule);

      const salesActual = act.sales;
      const salesTarget = get3MoTarget(month, shop, 'sales');
      const salesEval = evalLevel(salesActual, salesTarget, salesRule);

      if (!isMoe4 && phoneActual !== null) { totalPhone += phoneActual; hasAnyPhone = true; }
      if (salesActual !== null) { totalSales += salesActual; hasAnySales = true; }

      const shopBonus = (phoneEval.bonus || 0) + (salesEval.bonus || 0);
      totalShopBonus += shopBonus;

      const sp = splitByShop[shop] || { sup: 0.4, s1: 0.3, s2: 0.3, s3: 0, s4: 0 };
      const splitPayout = {
        supervisor: Math.round(shopBonus * sp.sup),
        sales1: Math.round(shopBonus * sp.s1),
        sales2: Math.round(shopBonus * sp.s2),
        sales3: Math.round(shopBonus * sp.s3),
        sales4: Math.round(shopBonus * sp.s4)
      };

      // Combined Arena Score for Gamified Leaderboard
      let arenaScore = 0;
      if (isMoe4) {
        arenaScore = salesEval.pct || 0;
      } else {
        const parts = [phoneEval.pct, salesEval.pct].filter(v => v !== null);
        arenaScore = parts.length > 0 ? parts.reduce((a, b) => a + b, 0) / parts.length : 0;
      }

      const maxLevel = isMoe4 ? salesEval.level : Math.max(phoneEval.level, salesEval.level);
      const totalLevelStars = (phoneEval.level || 0) + (salesEval.level || 0);

      // Estimated GP for Owner insight
      const estPhoneGP = (!isMoe4 && phoneActual) ? phoneActual * (phoneRule.gpValue || 0) : 0;
      const estSalesGP = salesActual ? salesActual * (salesRule.gpValue || 0) : 0;

      shopResults[shop] = {
        shop,
        label: SHOP_LABELS[shop],
        isMoe4,
        daysLogged: act.days,
        phoneActual,
        phoneTarget,
        phoneEval,
        salesActual,
        salesTarget,
        salesEval,
        totalBonus: shopBonus,
        splitPayout,
        arenaScore,
        maxLevel,
        totalLevelStars,
        estGP: Math.round(estPhoneGP + estSalesGP)
      };
    });

    // Manager KPI (Matches Excel: 3-shop phone sum vs 3-mo avg; 4-shop average sales %)
    const mgrPhoneRule = rulesById['MGR_PHONE'];
    const mgrSalesRule = rulesById['MGR_SALES'];
    const prev3 = getPrevMonths(month, 3);
    const prevMgrPhones = prev3.map(pm => {
      const vals = ['Moe_1', 'Moe_2', 'Moe_3'].map(s => getActual(pm, s).phone);
      return vals.some(v => v !== null) ? vals.reduce((a, b) => a + (b || 0), 0) : null;
    }).filter(v => v !== null);
    const mgrPhoneTarget = prevMgrPhones.length === 3 ? Math.round((prevMgrPhones[0] + prevMgrPhones[1] + prevMgrPhones[2]) / 3) : null;
    const mgrPhoneEval = evalLevel(hasAnyPhone ? totalPhone : null, mgrPhoneTarget, mgrPhoneRule);

    const fourShopPcts = SHOPS.map(s => shopResults[s].salesEval.pct);
    const all4HavePct = fourShopPcts.every(v => v !== null);
    const mgrSalesAvgPct = all4HavePct ? fourShopPcts.reduce((a, b) => a + b, 0) / 4 : null;
    const mgrSalesEval = evalLevel(mgrSalesAvgPct, mgrSalesAvgPct !== null ? 1 : null, mgrSalesRule);

    const managerBonus = (mgrPhoneEval.bonus || 0) + (mgrSalesEval.bonus || 0);

    return {
      month,
      shops: shopResults,
      totals: {
        phoneSold: totalPhone,
        salesMMK: totalSales,
        shopBonus: totalShopBonus,
        managerBonus,
        grandBonus: totalShopBonus + managerBonus,
        estTotalGP: SHOPS.reduce((a, s) => a + shopResults[s].estGP, 0)
      },
      manager: {
        phoneActual: hasAnyPhone ? totalPhone : null,
        phoneTarget: mgrPhoneTarget,
        phoneEval: mgrPhoneEval,
        salesAvgPct: mgrSalesAvgPct,
        salesEval: mgrSalesEval,
        totalBonus: managerBonus
      }
    };
  }

  const activeData = computeMonth(activeMonth);
  const monthlySeries = sortedMonths.slice(-12).map(m => {
    const d = computeMonth(m);
    return {
      month: m,
      salesMMK: d.totals.salesMMK,
      phoneSold: d.totals.phoneSold,
      shopBonus: d.totals.shopBonus,
      managerBonus: d.totals.managerBonus,
      grandBonus: d.totals.grandBonus,
      byShopSales: {
        Moe_1: d.shops.Moe_1.salesActual || 0,
        Moe_2: d.shops.Moe_2.salesActual || 0,
        Moe_3: d.shops.Moe_3.salesActual || 0,
        Moe_4: d.shops.Moe_4.salesActual || 0
      },
      byShopBonus: {
        Moe_1: d.shops.Moe_1.totalBonus,
        Moe_2: d.shops.Moe_2.totalBonus,
        Moe_3: d.shops.Moe_3.totalBonus,
        Moe_4: d.shops.Moe_4.totalBonus,
        Manager: d.manager.totalBonus
      }
    };
  });

  // Build Gamified Arena Payload (STRICTLY NO RAW MMK REVENUE OR RAW TARGETS!)
  const arenaList = SHOPS.map(s => {
    const sh = activeData.shops[s];
    const pRule = rulesById['PHONE_123'];
    const sRule = sh.isMoe4 ? rulesById['SPARE_4'] : rulesById['ACC_123'];
    return {
      shop: sh.shop,
      label: sh.label,
      isMoe4: sh.isMoe4,
      daysLogged: sh.daysLogged,
      arenaScorePct: Math.round(sh.arenaScore * 1000) / 10, // e.g. 124.5
      maxLevel: sh.maxLevel,
      totalLevelStars: sh.totalLevelStars,
      phone: sh.isMoe4 ? null : {
        pct: sh.phoneEval.pct !== null ? Math.round(sh.phoneEval.pct * 1000) / 10 : null,
        level: sh.phoneEval.level,
        status: sh.phoneEval.status,
        nextLevel: sh.phoneEval.nextLevel,
        gapPct: sh.phoneEval.gapPct !== null ? Math.round(sh.phoneEval.gapPct * 1000) / 10 : null,
        thresholds: { l1: Math.round(pRule.l1Target * 100), l2: Math.round(pRule.l2Target * 100), l3: Math.round(pRule.l3Target * 100) }
      },
      sales: {
        metricName: sh.isMoe4 ? 'Spare Parts' : 'Accessories',
        pct: sh.salesEval.pct !== null ? Math.round(sh.salesEval.pct * 1000) / 10 : null,
        level: sh.salesEval.level,
        status: sh.salesEval.status,
        nextLevel: sh.salesEval.nextLevel,
        gapPct: sh.salesEval.gapPct !== null ? Math.round(sh.salesEval.gapPct * 1000) / 10 : null,
        thresholds: { l1: Math.round(sRule.l1Target * 100), l2: Math.round(sRule.l2Target * 100), l3: Math.round(sRule.l3Target * 100) }
      }
    };
  }).sort((a, b) => b.arenaScorePct - a.arenaScorePct);

  arenaList.forEach((item, idx) => { item.rank = idx + 1; });

  // Today submission status (safe for everyone to see which shop submitted today)
  const todayStatus = {};
  SHOPS.forEach(s => { todayStatus[s] = false; });
  dailyRows.forEach(r => {
    if (r.date === todayYMD && todayStatus.hasOwnProperty(r.shop)) {
      todayStatus[r.shop] = true;
    }
  });

  return {
    todayYMD,
    activeMonth,
    availableMonths: sortedMonths.reverse(),
    arena: arenaList,
    todayStatus,
    ownerPayload: {
      activeData,
      monthlySeries,
      recentDaily: dailyRows.slice(-60).reverse()
    }
  };
}

module.exports = async function handler(req, res) {
  if (req.method === 'OPTIONS') return res.status(200).end();
  if (req.method !== 'POST') return res.status(405).json({ error: 'Method not allowed' });

  try {
    const { idToken, action = 'dashboard', payload = {} } = req.body || {};
    const googleUser = await verifyGoogleToken(idToken);

    const spreadsheetId = process.env.GOOGLE_SHEET_ID;
    const envOwner = (process.env.OWNER_EMAIL || '').toLowerCase().trim();
    const sheets = getSheetsClient();

    await ensureStructure(sheets, spreadsheetId, envOwner);

    // Load all tabs in one batchGet
    const batch = await sheets.spreadsheets.values.batchGet({
      spreadsheetId,
      ranges: [
        'Users!A2:F500',
        'Setup_KPI!A2:O20',
        'Setup_Split!A2:F20',
        'Daily_Sales!A2:I5000',
        'Monthly_Baseline!A2:D1000'
      ]
    });

    const [uRaw, kRaw, sRaw, dRaw, bRaw] = batch.data.valueRanges.map(v => v.values || []);

    const users = uRaw.map((r, i) => ({
      rowIdx: i + 2,
      email: (r[0] || '').toLowerCase().trim(),
      name: r[1] || '',
      role: r[2] || 'Staff',
      shop: r[3] || 'Moe_1',
      active: r[4] || 'Block',
      lastLogin: r[5] || ''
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

    // Update Last_Login silently on login/dashboard
    if (action === 'dashboard' && currentUser.rowIdx) {
      const nowStr = new Date(Date.now() + 6.5 * 3600 * 1000).toISOString().replace('T', ' ').slice(0, 19);
      sheets.spreadsheets.values.update({
        spreadsheetId,
        range: `Users!F${currentUser.rowIdx}`,
        valueInputOption: 'USER_ENTERED',
        requestBody: { values: [[nowStr]] }
      }).catch(() => {});
    }

    const kpiRules = kRaw.map(r => ({
      ruleId: r[0],
      shopGroup: r[1],
      metric: r[2],
      gpValue: num(r[3]) || 0,
      refBase: num(r[4]) || 0,
      l1Target: num(r[5]) || 1.05,
      l1Pool: num(r[6]) || 0,
      l1Bonus: num(r[7]) || 0,
      l2Target: num(r[8]) || 1.15,
      l2Pool: num(r[9]) || 0,
      l2Bonus: num(r[10]) || 0,
      l3Target: num(r[11]) || 1.30,
      l3Pool: num(r[12]) || 0,
      l3Bonus: num(r[13]) || 0,
      isFixed: String(r[14] || '').toUpperCase() === 'YES'
    })).filter(r => r.ruleId);

    const splitRules = sRaw.map(r => ({
      shop: r[0],
      sup: num(r[1]) || 0,
      s1: num(r[2]) || 0,
      s2: num(r[3]) || 0,
      s3: num(r[4]) || 0,
      s4: num(r[5]) || 0
    })).filter(r => r.shop);

    const dailyRows = dRaw.map((r, i) => ({
      rowIdx: i + 2,
      entryId: r[0],
      date: r[1],
      month: r[2],
      shop: r[3],
      phone: num(r[4]) || 0,
      sales: num(r[5]) || 0,
      submittedBy: r[6] || '',
      updatedAt: r[7] || '',
      note: r[8] || ''
    })).filter(r => r.date && r.shop);

    const baselineRows = bRaw.map(r => ({
      month: r[0],
      shop: r[1],
      phone: num(r[2]),
      sales: num(r[3])
    })).filter(r => r.month && r.shop);

    // ===== ACTION 1: SUBMIT DAILY SALE =====
    if (action === 'submit_daily') {
      const { date, shop, phoneSold, salesMMK, note = '' } = payload;
      if (!date || !/^\d{4}-\d{2}-\d{2}$/.test(date)) {
        return res.status(400).json({ error: 'ရက်စွဲ မှားယွင်းနေပါသည်။' });
      }
      if (!SHOPS.includes(shop)) {
        return res.status(400).json({ error: 'ဆိုင်ခွဲ ရွေးချယ်မှု မှားယွင်းနေပါသည်။' });
      }
      if (currentUser.role !== 'Owner' && currentUser.shop !== 'All' && currentUser.shop !== shop) {
        return res.status(403).json({ error: 'သင့်အား သတ်မှတ်ထားသော ဆိုင်ခွဲအတွက်သာ ဖြည့်ခွင့်ရှိပါသည်။' });
      }

      const month = date.slice(0, 7);
      const isMoe4 = shop === 'Moe_4';
      const phoneVal = isMoe4 ? 0 : Math.max(0, Math.round(Number(phoneSold) || 0));
      const salesVal = Math.max(0, Math.round(Number(salesMMK) || 0));
      const nowStr = new Date(Date.now() + 6.5 * 3600 * 1000).toISOString().replace('T', ' ').slice(0, 19);
      const entryId = `${date}_${shop}`;

      const existingRow = dailyRows.find(r => r.date === date && r.shop === shop);
      const rowValues = [entryId, date, month, shop, phoneVal, salesVal, currentUser.email, nowStr, String(note).slice(0, 150)];

      if (existingRow) {
        await sheets.spreadsheets.values.update({
          spreadsheetId,
          range: `Daily_Sales!A${existingRow.rowIdx}:I${existingRow.rowIdx}`,
          valueInputOption: 'USER_ENTERED',
          requestBody: { values: [rowValues] }
        });
        existingRow.phone = phoneVal;
        existingRow.sales = salesVal;
        existingRow.submittedBy = currentUser.email;
        existingRow.updatedAt = nowStr;
        existingRow.note = String(note).slice(0, 150);
      } else {
        await sheets.spreadsheets.values.append({
          spreadsheetId,
          range: 'Daily_Sales!A:I',
          valueInputOption: 'USER_ENTERED',
          requestBody: { values: [rowValues] }
        });
        dailyRows.push({
          entryId, date, month, shop, phone: phoneVal, sales: salesVal,
          submittedBy: currentUser.email, updatedAt: nowStr, note: String(note).slice(0, 150)
        });
      }

      const analytics = buildAnalytics(kpiRules, splitRules, baselineRows, dailyRows, month);
      return res.status(200).json({
        ok: true,
        message: `${SHOP_LABELS[shop]} (${date}) အရောင်းစာရင်း သိမ်းဆည်းပြီးပါပြီ!`,
        user: { email: currentUser.email, name: googleUser.name, picture: googleUser.picture, role: currentUser.role, shop: currentUser.shop },
        todayYMD: analytics.todayYMD,
        activeMonth: analytics.activeMonth,
        availableMonths: analytics.availableMonths,
        arena: analytics.arena,
        todayStatus: analytics.todayStatus,
        ...(currentUser.role === 'Owner' ? { owner: analytics.ownerPayload, setup: { kpiRules, splitRules }, users } : {})
      });
    }

    // ===== ACTION 2: OWNER SAVE KPI SETUP =====
    if (action === 'save_setup') {
      if (currentUser.role !== 'Owner') {
        return res.status(403).json({ error: 'Owner သာ KPI စည်းမျဉ်းများကို ပြင်ဆင်ခွင့်ရှိပါသည်။' });
      }
      const { kpiRules: newKpi, splitRules: newSplit } = payload;

      // Validate Splits = 100%
      for (const sp of newSplit) {
        const sum = Math.round(((Number(sp.sup) || 0) + (Number(sp.s1) || 0) + (Number(sp.s2) || 0) + (Number(sp.s3) || 0) + (Number(sp.s4) || 0)) * 1000) / 1000;
        if (Math.abs(sum - 1) > 0.001) {
          return res.status(400).json({ error: `${sp.shop} ၏ Bonus Split စုစုပေါင်း 100% ဖြစ်ရပါမည် (လက်ရှိ ${(sum * 100).toFixed(1)}%)။` });
        }
      }

      const kpiMatrix = newKpi.map(r => {
        const calc = calcTierBonus(r);
        return [
          r.ruleId, r.shopGroup, r.metric, Number(r.gpValue) || 0, Number(r.refBase) || 0,
          Number(r.l1Target), Number(r.l1Pool) || 0, calc.l1Bonus,
          Number(r.l2Target), Number(r.l2Pool) || 0, calc.l2Bonus,
          Number(r.l3Target), Number(r.l3Pool) || 0, calc.l3Bonus,
          r.isFixed ? 'YES' : 'NO'
        ];
      });

      const splitMatrix = newSplit.map(s => [
        s.shop, Number(s.sup) || 0, Number(s.s1) || 0, Number(s.s2) || 0, Number(s.s3) || 0, Number(s.s4) || 0
      ]);

      await sheets.spreadsheets.values.update({
        spreadsheetId,
        range: `Setup_KPI!A2:O${kpiMatrix.length + 1}`,
        valueInputOption: 'USER_ENTERED',
        requestBody: { values: kpiMatrix }
      });

      await sheets.spreadsheets.values.update({
        spreadsheetId,
        range: `Setup_Split!A2:F${splitMatrix.length + 1}`,
        valueInputOption: 'USER_ENTERED',
        requestBody: { values: splitMatrix }
      });

      const analytics = buildAnalytics(newKpi, newSplit, baselineRows, dailyRows, payload.selectedMonth);
      return res.status(200).json({
        ok: true,
        message: 'KPI စည်းမျဉ်းနှင့် Bonus Split များကို သိမ်းဆည်းပြီးပါပြီ!',
        todayYMD: analytics.todayYMD,
        activeMonth: analytics.activeMonth,
        availableMonths: analytics.availableMonths,
        arena: analytics.arena,
        todayStatus: analytics.todayStatus,
        owner: analytics.ownerPayload,
        setup: { kpiRules: newKpi, splitRules: newSplit }
      });
    }

    // ===== ACTION 3: OWNER MANAGE USERS =====
    if (action === 'save_user') {
      if (currentUser.role !== 'Owner') {
        return res.status(403).json({ error: 'Owner သာ Access စီမံခွင့်ရှိပါသည်။' });
      }
      const { email, name, role, shop, active } = payload;
      const cleanEmail = String(email || '').toLowerCase().trim();
      if (!cleanEmail || !cleanEmail.includes('@')) {
        return res.status(400).json({ error: 'Gmail လိပ်စာ မှန်ကန်စွာ ထည့်ပါ။' });
      }
      const exist = users.find(u => u.email === cleanEmail);
      const rowData = [cleanEmail, name || cleanEmail.split('@')[0], role || 'Staff', shop || 'Moe_1', active || 'Allow', exist ? exist.lastLogin : ''];

      if (exist) {
        await sheets.spreadsheets.values.update({
          spreadsheetId,
          range: `Users!A${exist.rowIdx}:F${exist.rowIdx}`,
          valueInputOption: 'USER_ENTERED',
          requestBody: { values: [rowData] }
        });
        Object.assign(exist, { name: rowData[1], role: rowData[2], shop: rowData[3], active: rowData[4] });
      } else {
        await sheets.spreadsheets.values.append({
          spreadsheetId,
          range: 'Users!A:F',
          valueInputOption: 'USER_ENTERED',
          requestBody: { values: [rowData] }
        });
        users.push({ email: cleanEmail, name: rowData[1], role: rowData[2], shop: rowData[3], active: rowData[4], lastLogin: '' });
      }
      return res.status(200).json({ ok: true, message: `${cleanEmail} Access သိမ်းဆည်းပြီးပါပြီ!`, users });
    }

    // ===== ACTION 4: DASHBOARD / ARENA FETCH =====
    const analytics = buildAnalytics(kpiRules, splitRules, baselineRows, dailyRows, payload.selectedMonth);

    // Non-Owner receives ZERO raw sales MMK numbers!
    const responseBody = {
      ok: true,
      user: {
        email: currentUser.email,
        name: googleUser.name,
        picture: googleUser.picture,
        role: currentUser.role,
        shop: currentUser.shop
      },
      todayYMD: analytics.todayYMD,
      activeMonth: analytics.activeMonth,
      availableMonths: analytics.availableMonths,
      arena: analytics.arena,
      todayStatus: analytics.todayStatus
    };

    if (currentUser.role === 'Owner') {
      responseBody.owner = analytics.ownerPayload;
      responseBody.setup = { kpiRules, splitRules };
      responseBody.users = users;
    }

    return res.status(200).json(responseBody);

  } catch (err) {
    console.error('KPI API Error:', err);
    if (err.message === 'MISSING_TOKEN' || err.message === 'INVALID_TOKEN') {
      return res.status(401).json({ error: 'UNAUTHORIZED', message: 'Google Sign-In ပြန်လည်ဝင်ရောက်ပါ။' });
    }
    return res.status(500).json({ error: 'SERVER_ERROR', message: err.message || 'Server error' });
  }
};
