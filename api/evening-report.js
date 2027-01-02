const crypto = require('crypto');
const { google } = require('googleapis');
const { OAuth2Client } = require('google-auth-library');

const SHOPS = ['Moe_1', 'Moe_2', 'Moe_3', 'Moe_4'];
const SHOP_LABELS = { Moe_1: 'Moe 1', Moe_2: 'Moe 2', Moe_3: 'Moe 3', Moe_4: 'Moe 4' };
const TAB_NAME = 'Evening_Reports';
const HEADERS = [
  'Report_ID', 'Date', 'Time', 'Month', 'Shop',
  'Staff_Email', 'Staff_Name', 'Stock_Matched', 'Stock_Book_Photos',
  'Transfer_Matched', 'Cash_POS_Matched', 'Cash_POS_Photos', 'Closing_Checklist',
  'Has_Evening_Issue', 'Issue_Detail', 'Issue_Attachments',
  'Has_Next_Day_Tasks', 'Next_Day_Tasks_Detail'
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

function normDate(v) {
  if (!v) return '';
  const s = String(v).trim();
  const m = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (m) return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
  return s;
}

// ===== CLOUDINARY SIGNED API HELPERS =====
function getCloudinaryConfig() {
  return {
    cloudName: (process.env.CLOUDINARY_CLOUD_NAME || '').trim(),
    apiKey: (process.env.CLOUDINARY_API_KEY || '').trim(),
    apiSecret: (process.env.CLOUDINARY_API_SECRET || '').trim()
  };
}

function cloudinarySign(params, apiSecret) {
  const sorted = Object.keys(params)
    .filter(k => params[k] !== undefined && params[k] !== null && params[k] !== '')
    .sort()
    .map(k => `${k}=${params[k]}`)
    .join('&');
  return crypto.createHash('sha1').update(sorted + apiSecret).digest('hex');
}

async function cloudinaryDestroyByUrl(cfg, attachmentUrl) {
  if (!cfg.cloudName || !cfg.apiKey || !cfg.apiSecret) return;
  if (!attachmentUrl || !attachmentUrl.includes('res.cloudinary.com')) return;

  const m = attachmentUrl.split('?')[0].match(/\/(image|video|raw)\/upload\/(?:v\d+\/)?(.+)\.[^./]+$/);
  if (!m) return;

  const resourceType = m[1];
  const publicId = decodeURIComponent(m[2]);
  const timestamp = Math.floor(Date.now() / 1000);
  const signature = cloudinarySign({ public_id: publicId, timestamp }, cfg.apiSecret);

  const form = new FormData();
  form.append('public_id', publicId);
  form.append('timestamp', String(timestamp));
  form.append('api_key', cfg.apiKey);
  form.append('signature', signature);

  await fetch(`https://api.cloudinary.com/v1_1/${encodeURIComponent(cfg.cloudName)}/${resourceType}/destroy`, {
    method: 'POST',
    body: form
  });
}

function sanitizeUrlList(arr, maxCount = 5) {
  if (!Array.isArray(arr)) return [];
  return arr
    .map(u => String(u || '').trim())
    .filter(u => /^https:\/\//i.test(u))
    .slice(0, maxCount);
}

function sanitizeTypedAttachments(arr, maxCount = 5) {
  if (!Array.isArray(arr)) return [];
  return arr
    .map(x => ({
      url: String((x && x.url) || '').trim(),
      type: (x && x.type) === 'audio' ? 'audio' : 'image'
    }))
    .filter(x => /^https:\/\//i.test(x.url))
    .slice(0, maxCount);
}

function parseUrlList(cellVal) {
  return String(cellVal || '')
    .split('|')
    .map(s => s.trim())
    .filter(s => /^https:\/\//i.test(s));
}

function parseTypedAttachments(cellVal) {
  return String(cellVal || '')
    .split('|')
    .map(s => s.trim())
    .filter(Boolean)
    .map(entry => {
      if (entry.startsWith('audio::')) return { type: 'audio', url: entry.slice(7).trim() };
      if (entry.startsWith('image::')) return { type: 'image', url: entry.slice(7).trim() };
      return { type: 'image', url: entry };
    })
    .filter(x => /^https:\/\//i.test(x.url));
}

async function ensureReportSheet(sheets, spreadsheetId) {
  const meta = await sheets.spreadsheets.get({ spreadsheetId });
  const sheetObj = meta.data.sheets.find(s => s.properties.title === TAB_NAME);
  if (!sheetObj) {
    const added = await sheets.spreadsheets.batchUpdate({
      spreadsheetId,
      requestBody: { requests: [{ addSheet: { properties: { title: TAB_NAME } } }] }
    });
    await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: `${TAB_NAME}!A1:R1`,
      valueInputOption: 'RAW',
      requestBody: { values: [HEADERS] }
    });
    return added.data.replies[0].addSheet.properties.sheetId;
  }
  return sheetObj.properties.sheetId;
}

function mapReports(raw) {
  return (raw || []).map((r, i) => {
    const dt = normDate(r[1]);
    const stockPhotos = parseUrlList(r[8]);
    const cashPosPhotos = parseUrlList(r[11]);
    const closingItems = String(r[12] || '').split('||').map(s => s.trim()).filter(Boolean);
    const issueAttachments = parseTypedAttachments(r[15]);

    const rec = {
      rowIdx: i + 2,
      reportId: String(r[0] || '').trim(),
      date: dt,
      time: String(r[2] || '').trim(),
      month: dt ? dt.slice(0, 7) : String(r[3] || '').trim(),
      shop: String(r[4] || 'Moe_1').trim(),
      staffEmail: String(r[5] || '').trim(),
      staffName: String(r[6] || '').trim(),
      stockMatched: String(r[7] || '').trim(),
      stockPhotos,
      transferMatched: String(r[9] || '').trim(),
      cashPosMatched: String(r[10] || '').trim(),
      cashPosPhotos,
      closingItems,
      hasEveningIssue: String(r[13] || '').trim(),
      issueDetail: String(r[14] || '').trim(),
      issueAttachments,
      hasNextDayTasks: String(r[16] || '').trim(),
      nextDayTasksDetail: String(r[17] || '').trim()
    };

    rec.totalMediaCount = stockPhotos.length + cashPosPhotos.length + issueAttachments.length;
    rec.hasMismatch = (
      rec.stockMatched === 'မကိုက်ပါ' ||
      rec.transferMatched === 'မကိုက်ညီပါ' ||
      rec.transferMatched === 'စစ်ဆေးရန်ကျန်သည်' ||
      rec.cashPosMatched === 'မကိုက်ညီပါ'
    );
    rec.hasAlert = (
      rec.hasMismatch ||
      rec.closingItems.length < 3 ||
      rec.hasEveningIssue === 'ရှိပါသည်'
    );
    return rec;
  }).filter(x => x.reportId);
}

function buildOwnerSummary(reports, selectedDate) {
  const byShopToday = {};
  SHOPS.forEach(s => { byShopToday[s] = { submitted: false, count: 0, hasAlert: false, time: '' }; });

  let dateTotal = 0;
  let dateAlerts = 0;
  let dateMismatches = 0;
  let dateMedia = 0;

  reports.forEach(r => {
    if (r.date === selectedDate) {
      dateTotal += 1;
      if (r.hasAlert) dateAlerts += 1;
      if (r.hasMismatch) dateMismatches += 1;
      dateMedia += r.totalMediaCount;
      if (byShopToday[r.shop]) {
        byShopToday[r.shop].submitted = true;
        byShopToday[r.shop].count += 1;
        byShopToday[r.shop].time = r.time.slice(0, 5);
        if (r.hasAlert) byShopToday[r.shop].hasAlert = true;
      }
    }
  });

  const submittedShopsCount = SHOPS.filter(s => byShopToday[s].submitted).length;
  return { selectedDate, submittedShopsCount, dateTotal, dateAlerts, dateMismatches, dateMedia, byShopToday };
}

module.exports = async function handler(req, res) {
  if (req.method === 'OPTIONS') return res.status(200).end();
  if (req.method !== 'POST') return res.status(405).json({ error: 'Method not allowed' });

  try {
    const { idToken, action = 'init', payload = {} } = req.body || {};
    const googleUser = await verifyGoogleToken(idToken);

    const spreadsheetId = process.env.GOOGLE_SHEET_ID;
    const envOwner = (process.env.OWNER_EMAIL || '').toLowerCase().trim();
    const cld = getCloudinaryConfig();

    const sheets = getSheetsClient();
    const sheetId = await ensureReportSheet(sheets, spreadsheetId);

    const batch = await sheets.spreadsheets.values.batchGet({
      spreadsheetId,
      ranges: ['Users!A2:F500', `${TAB_NAME}!A2:R3000`]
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

    const role = currentUser.role;
    const isOwner = role === 'Owner';
    const isManager = role === 'Manager';
    const canPickAnyShop = isOwner || isManager || currentUser.shop === 'All';
    const assignedShop = SHOPS.includes(currentUser.shop) ? currentUser.shop : 'Moe_1';

    const safeUser = {
      email: currentUser.email,
      name: currentUser.name || googleUser.name,
      picture: googleUser.picture,
      role,
      shop: canPickAnyShop ? 'All' : assignedShop,
      canViewReports: isOwner, // STRICTLY OWNER ONLY!
      canPickAnyShop
    };

    const now = nowPartsMMT();

    // ===== 0A. ISSUE SIGNED CLOUDINARY UPLOAD SIGNATURE (DIRECT UP TO 10 MB) =====
    if (action === 'get_upload_signature') {
      if (!cld.cloudName || !cld.apiKey || !cld.apiSecret) {
        return res.status(500).json({
          error: 'Vercel Environment Variables တွင် CLOUDINARY_CLOUD_NAME, CLOUDINARY_API_KEY, CLOUDINARY_API_SECRET မထည့်ရသေးပါ။'
        });
      }

      const { shop, tag = 'media', mimeType = '', fileSize = 0 } = payload;
      const cleanMime = String(mimeType).split(';')[0].trim().toLowerCase();
      const isImg = cleanMime.startsWith('image/');
      const isAud = cleanMime.startsWith('audio/');
      if (!isImg && !isAud) {
        return res.status(400).json({ error: 'ပုံ (Image) သို့မဟုတ် အသံဖိုင် (Audio) သာ တင်ခွင့်ရှိပါသည်။' });
      }
      if (Number(fileSize) > 10 * 1024 * 1024) {
        return res.status(400).json({ error: 'ဖိုင်အရွယ်အစား 10 MB ထက် ကျော်နေပါသည်။' });
      }

      const finalShop = (canPickAnyShop && SHOPS.includes(shop)) ? shop : assignedShop;
      const cleanTag = String(tag).replace(/[^a-z0-9_-]/gi, '').slice(0, 16) || 'media';
      const timestamp = Math.floor(Date.now() / 1000);
      const rand = crypto.randomBytes(3).toString('hex');
      const publicId = `moe_er_${now.date}_${finalShop}_${cleanTag}_${Date.now()}_${rand}`;
      const signature = cloudinarySign({ public_id: publicId, timestamp }, cld.apiSecret);

      return res.status(200).json({
        ok: true,
        uploadUrl: `https://api.cloudinary.com/v1_1/${encodeURIComponent(cld.cloudName)}/auto/upload`,
        apiKey: cld.apiKey,
        timestamp,
        publicId,
        signature,
        type: isAud ? 'audio' : 'image'
      });
    }

    // ===== 0B. SERVER-SIDE VERCEL PROXY UPLOAD TO CLOUDINARY (FALLBACK) =====
    if (action === 'upload_proxy') {
      if (!cld.cloudName || !cld.apiKey || !cld.apiSecret) {
        return res.status(500).json({ error: 'Cloudinary Environment Variables မစုံလင်သေးပါ။' });
      }

      const { shop, tag = 'media', mimeType = '', base64 = '' } = payload;
      const cleanMime = String(mimeType).split(';')[0].trim().toLowerCase();
      const isImg = cleanMime.startsWith('image/');
      const isAud = cleanMime.startsWith('audio/');
      if (!isImg && !isAud) {
        return res.status(400).json({ error: 'ပုံ (Image) သို့မဟုတ် အသံဖိုင် (Audio) သာ တင်ခွင့်ရှိပါသည်။' });
      }

      const rawBase64 = String(base64 || '').trim();
      const approxBytes = Math.floor(rawBase64.length * 0.75);
      if (!rawBase64 || approxBytes > 3.5 * 1024 * 1024) {
        return res.status(400).json({ error: 'Server Proxy Upload အတွက် ဖိုင်အရွယ်အစား 3.2 MB ထက် ကျော်နေပါသည်။' });
      }

      const finalShop = (canPickAnyShop && SHOPS.includes(shop)) ? shop : assignedShop;
      const cleanTag = String(tag).replace(/[^a-z0-9_-]/gi, '').slice(0, 16) || 'media';
      const timestamp = Math.floor(Date.now() / 1000);
      const rand = crypto.randomBytes(3).toString('hex');
      const publicId = `moe_er_${now.date}_${finalShop}_${cleanTag}_${Date.now()}_${rand}`;
      const signature = cloudinarySign({ public_id: publicId, timestamp }, cld.apiSecret);

      const form = new FormData();
      form.append('file', `data:${cleanMime};base64,${rawBase64}`);
      form.append('api_key', cld.apiKey);
      form.append('timestamp', String(timestamp));
      form.append('public_id', publicId);
      form.append('signature', signature);

      const upRes = await fetch(`https://api.cloudinary.com/v1_1/${encodeURIComponent(cld.cloudName)}/auto/upload`, {
        method: 'POST',
        body: form
      });
      const upJson = await upRes.json().catch(() => ({}));
      if (!upRes.ok || !upJson.secure_url) {
        return res.status(500).json({
          error: 'Cloudinary Upload မအောင်မြင်ပါ: ' + ((upJson.error && upJson.error.message) || upRes.status)
        });
      }

      return res.status(200).json({
        ok: true,
        url: upJson.secure_url,
        type: isAud ? 'audio' : 'image'
      });
    }

    const reports = mapReports(rRaw);
    const selectedDate = (payload.date && /^\d{4}-\d{2}-\d{2}$/.test(payload.date)) ? payload.date : now.date;

    // ===== 1. SUBMIT EVENING REPORT (Staff / Manager / Owner) =====
    if (action === 'submit') {
      const {
        shop, stockMatched, stockPhotos = [],
        transferMatched, cashPosMatched, cashPosPhotos = [],
        closingItems = [], hasEveningIssue, issueDetail = '',
        issueAttachments = [], hasNextDayTasks, nextDayTasksDetail = ''
      } = payload;

      const finalShop = (canPickAnyShop && SHOPS.includes(shop)) ? shop : assignedShop;
      if (!stockMatched || !transferMatched || !cashPosMatched || !hasEveningIssue || !hasNextDayTasks) {
        return res.status(400).json({ error: 'မဖြစ်မနေ ဖြည့်ရမည့် (*) မေးခွန်းများကို အပြည့်အစုံ ရွေးချယ်ပါ။' });
      }

      const cleanClosing = Array.isArray(closingItems) ? closingItems.map(x => String(x).trim()).filter(Boolean) : [];
      if (cleanClosing.length === 0) {
        return res.status(400).json({ error: 'ဆိုင်ပိတ်သိမ်းချိန် စစ်ဆေးမှုများကို အမှန်ခြစ်ပေးပါ။' });
      }

      const hasIssueYes = hasEveningIssue === 'ရှိပါသည်';
      const hasNextYes = hasNextDayTasks === 'ရှိပါသည်';
      if (hasIssueYes && !String(issueDetail || '').trim()) {
        return res.status(400).json({ error: 'ဖြစ်ပွားခဲ့သော အရေးကြီးပြသနာကို အသေးစိတ်ဖော်ပြပါ။' });
      }
      if (hasNextYes && !String(nextDayTasksDetail || '').trim()) {
        return res.status(400).json({ error: 'နောက်နေ့ ဆက်လက်လုပ်ဆောင်ရမည့် အလုပ်အသေးစိတ်ဖော်ပြပါ။' });
      }

      const safeStockPhotos = sanitizeUrlList(stockPhotos, 5);
      const safeCashPosPhotos = sanitizeUrlList(cashPosPhotos, 5);
      const safeIssueAtts = hasIssueYes ? sanitizeTypedAttachments(issueAttachments, 5) : [];
      const reportId = 'ER-' + Date.now().toString(36).toUpperCase();

      const row = [
        reportId, now.date, now.time, now.month, finalShop,
        safeUser.email, safeUser.name,
        String(stockMatched).trim(),
        safeStockPhotos.join(' | '),
        String(transferMatched).trim(),
        String(cashPosMatched).trim(),
        safeCashPosPhotos.join(' | '),
        cleanClosing.join(' || '),
        String(hasEveningIssue).trim(),
        hasIssueYes ? String(issueDetail || '').trim().slice(0, 1200) : '',
        safeIssueAtts.map(a => `${a.type}::${a.url}`).join(' | '),
        String(hasNextDayTasks).trim(),
        hasNextYes ? String(nextDayTasksDetail || '').trim().slice(0, 1200) : ''
      ];

      await sheets.spreadsheets.values.append({
        spreadsheetId,
        range: `${TAB_NAME}!A:R`,
        valueInputOption: 'RAW',
        requestBody: { values: [row] }
      });

      const resp = {
        ok: true,
        reportId,
        submittedAt: `${now.date} ${now.time.slice(0, 5)}`,
        shopLabel: SHOP_LABELS[finalShop],
        message: `${SHOP_LABELS[finalShop]} ညနေပိုင်း Report ကို အောင်မြင်စွာ တင်ပြပြီးပါပြီ!`,
        user: safeUser,
        todayDate: now.date
      };

      if (isOwner) {
        const updatedReports = mapReports([...rRaw, row]);
        resp.owner = {
          summary: buildOwnerSummary(updatedReports, selectedDate),
          reports: [...updatedReports].reverse().slice(0, 250)
        };
      }

      return res.status(200).json(resp);
    }

    // ===== 2. DELETE REPORT + CLEAN UP ALL CLOUDINARY FILES (OWNER ONLY) =====
    if (action === 'delete') {
      if (!isOwner) return res.status(403).json({ error: 'Owner တစ်ဦးတည်းသာ Report ဖျက်ခွင့်ရှိပါသည်။' });
      const { reportId } = payload;
      const idx = reports.findIndex(r => r.reportId === reportId);
      if (idx === -1) return res.status(404).json({ error: 'Report ရှာမတွေ့ပါ။' });
      const target = reports[idx];

      const allUrls = [
        ...target.stockPhotos,
        ...target.cashPosPhotos,
        ...target.issueAttachments.map(a => a.url)
      ];
      for (const u of allUrls) {
        try {
          await cloudinaryDestroyByUrl(cld, u);
        } catch (delErr) {
          console.warn('Cloudinary cleanup warning:', delErr.message);
        }
      }

      await sheets.spreadsheets.batchUpdate({
        spreadsheetId,
        requestBody: {
          requests: [{
            deleteDimension: {
              range: { sheetId, dimension: 'ROWS', startIndex: target.rowIdx - 1, endIndex: target.rowIdx }
            }
          }]
        }
      });

      reports.splice(idx, 1);
      return res.status(200).json({
        ok: true,
        message: 'Evening Report နှင့် ပူးတွဲဖိုင်အားလုံးကို ဖျက်လိုက်ပါပြီ!',
        user: safeUser,
        todayDate: now.date,
        selectedDate,
        owner: {
          summary: buildOwnerSummary(reports, selectedDate),
          reports: [...reports].reverse().slice(0, 250)
        }
      });
    }

    // ===== 3. INIT / OWNER LIST =====
    if (!isOwner) {
      const myToday = reports.filter(r => r.date === now.date && r.staffEmail.toLowerCase() === safeUser.email);
      return res.status(200).json({
        ok: true,
        user: safeUser,
        todayDate: now.date,
        mySubmittedTodayCount: myToday.length,
        myLastSubmittedTime: myToday.length ? myToday[myToday.length - 1].time.slice(0, 5) : ''
      });
    }

    return res.status(200).json({
      ok: true,
      user: safeUser,
      todayDate: now.date,
      selectedDate,
      owner: {
        summary: buildOwnerSummary(reports, selectedDate),
        reports: [...reports].reverse().slice(0, 250)
      }
    });

  } catch (err) {
    console.error('Evening Report API Error:', err);
    if (err.message === 'MISSING_TOKEN' || err.message === 'INVALID_TOKEN') {
      return res.status(401).json({ error: 'UNAUTHORIZED', message: 'Google Sign-In ပြန်လည်ဝင်ရောက်ပါ။' });
    }
    return res.status(500).json({ error: 'SERVER_ERROR', message: err.message || 'Server error' });
  }
};
