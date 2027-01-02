const crypto = require('crypto');
const { google } = require('googleapis');
const { OAuth2Client } = require('google-auth-library');

const SHOPS = ['Moe_1', 'Moe_2', 'Moe_3', 'Moe_4'];
const SHOP_LABELS = { Moe_1: 'Moe 1', Moe_2: 'Moe 2', Moe_3: 'Moe 3', Moe_4: 'Moe 4' };
const TAB_NAME = 'Morning_Reports';
const HEADERS = [
  'Report_ID', 'Date', 'Time', 'Month', 'Shop',
  'Staff_Email', 'Staff_Name', 'Cleaning_Done', 'Supplies_Checked', 'Utilities_Status',
  'Parcel_Arrived', 'Arrived_Items', 'Qty_Matched', 'Barcode_Display_Status',
  'Unfinished_Reason', 'Next_Day_Tasks', 'Has_Morning_Issue', 'Issue_Detail',
  'Attachment_URL', 'Attachment_Type'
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

// ===== CLOUDINARY SIGNED API HELPERS (ZERO EXTRA PACKAGES) =====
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

  // Match: https://res.cloudinary.com/<cloud>/(image|video|raw)/upload/v12345/<public_id>.<ext>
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
      range: `${TAB_NAME}!A1:T1`,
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
    const rec = {
      rowIdx: i + 2,
      reportId: String(r[0] || '').trim(),
      date: dt,
      time: String(r[2] || '').trim(),
      month: dt ? dt.slice(0, 7) : String(r[3] || '').trim(),
      shop: String(r[4] || 'Moe_1').trim(),
      staffEmail: String(r[5] || '').trim(),
      staffName: String(r[6] || '').trim(),
      cleaningDone: String(r[7] || '').trim(),
      suppliesChecked: String(r[8] || '').trim(),
      utilitiesStatus: String(r[9] || '').trim(),
      parcelArrived: String(r[10] || '').trim(),
      arrivedItems: String(r[11] || '').trim(),
      qtyMatched: String(r[12] || '').trim(),
      barcodeDisplayStatus: String(r[13] || '').trim(),
      unfinishedReason: String(r[14] || '').trim(),
      nextDayTasks: String(r[15] || '').trim(),
      hasMorningIssue: String(r[16] || '').trim(),
      issueDetail: String(r[17] || '').trim(),
      attachmentUrl: String(r[18] || '').trim(),
      attachmentType: String(r[19] || '').trim()
    };
    rec.hasAlert = (
      rec.cleaningDone === 'မပြီးသေးပါ' ||
      rec.suppliesChecked === 'မစစ်ရသေးပါ' ||
      rec.utilitiesStatus === 'ပြသနာရှိသည်' ||
      rec.qtyMatched === 'မကိုက်ညီပါ' ||
      rec.hasMorningIssue === 'ရှိသည်။'
    );
    return rec;
  }).filter(x => x.reportId);
}

function buildOwnerSummary(reports, selectedDate) {
  const byShopToday = {};
  SHOPS.forEach(s => { byShopToday[s] = { submitted: false, count: 0, hasAlert: false, time: '' }; });

  let dateTotal = 0;
  let dateAlerts = 0;
  let dateParcels = 0;
  let dateAttachments = 0;

  reports.forEach(r => {
    if (r.date === selectedDate) {
      dateTotal += 1;
      if (r.hasAlert) dateAlerts += 1;
      if (r.parcelArrived === 'ရောက်ရှိသည်') dateParcels += 1;
      if (r.attachmentUrl) dateAttachments += 1;
      if (byShopToday[r.shop]) {
        byShopToday[r.shop].submitted = true;
        byShopToday[r.shop].count += 1;
        byShopToday[r.shop].time = r.time.slice(0, 5);
        if (r.hasAlert) byShopToday[r.shop].hasAlert = true;
      }
    }
  });

  const submittedShopsCount = SHOPS.filter(s => byShopToday[s].submitted).length;
  return { selectedDate, submittedShopsCount, dateTotal, dateAlerts, dateParcels, dateAttachments, byShopToday };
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
      ranges: ['Users!A2:F500', `${TAB_NAME}!A2:T3000`]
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

    // ===== 0A. ISSUE SIGNED CLOUDINARY UPLOAD SIGNATURE (DIRECT UPLOAD UP TO 10 MB) =====
    if (action === 'get_upload_signature') {
      if (!cld.cloudName || !cld.apiKey || !cld.apiSecret) {
        return res.status(500).json({
          error: 'Vercel Environment Variables တွင် CLOUDINARY_CLOUD_NAME, CLOUDINARY_API_KEY, CLOUDINARY_API_SECRET မထည့်ရသေးပါ။'
        });
      }

      const { shop, mimeType = '', fileSize = 0 } = payload;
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
      const timestamp = Math.floor(Date.now() / 1000);
      const folder = `moe-mobile/morning-reports/${now.date}`;
      const publicId = `${finalShop}_${Date.now()}`;
      const signature = cloudinarySign({ folder, public_id: publicId, timestamp }, cld.apiSecret);

      return res.status(200).json({
        ok: true,
        uploadUrl: `https://api.cloudinary.com/v1_1/${encodeURIComponent(cld.cloudName)}/auto/upload`,
        apiKey: cld.apiKey,
        timestamp,
        folder,
        publicId,
        signature,
        type: isAud ? 'audio' : 'image'
      });
    }

    // ===== 0B. SERVER-SIDE VERCEL PROXY UPLOAD TO CLOUDINARY (BYPASSES GEO-BLOCK AUTOMATICALLY) =====
    if (action === 'upload_proxy') {
      if (!cld.cloudName || !cld.apiKey || !cld.apiSecret) {
        return res.status(500).json({ error: 'Cloudinary Environment Variables မစုံလင်သေးပါ။' });
      }

      const { shop, mimeType = '', base64 = '' } = payload;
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
      const timestamp = Math.floor(Date.now() / 1000);
      const folder = `moe-mobile/morning-reports/${now.date}`;
      const publicId = `${finalShop}_${Date.now()}`;
      const signature = cloudinarySign({ folder, public_id: publicId, timestamp }, cld.apiSecret);

      const form = new FormData();
      form.append('file', `data:${cleanMime};base64,${rawBase64}`);
      form.append('api_key', cld.apiKey);
      form.append('timestamp', String(timestamp));
      form.append('folder', folder);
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

    // ===== 1. SUBMIT MORNING REPORT (Staff / Manager / Owner) =====
    if (action === 'submit') {
      const {
        shop, cleaningDone, suppliesChecked, utilitiesStatus,
        parcelArrived, arrivedItems = [], qtyMatched = '',
        barcodeDisplayStatus = '', unfinishedReason = '', nextDayTasks = '',
        hasMorningIssue, issueDetail = '', attachmentUrl = '', attachmentType = ''
      } = payload;

      const finalShop = (canPickAnyShop && SHOPS.includes(shop)) ? shop : assignedShop;
      if (!cleaningDone || !suppliesChecked || !utilitiesStatus || !parcelArrived || !hasMorningIssue) {
        return res.status(400).json({ error: 'မဖြစ်မနေ ဖြည့်ရမည့် (*) မေးခွန်းများကို အပြည့်အစုံ ရွေးချယ်ပါ။' });
      }

      const parcelYes = parcelArrived === 'ရောက်ရှိသည်';
      const itemsList = Array.isArray(arrivedItems) ? arrivedItems.map(x => String(x).trim()).filter(Boolean) : [];
      if (parcelYes && (itemsList.length === 0 || !qtyMatched || !barcodeDisplayStatus)) {
        return res.status(400).json({ error: 'ပါဆယ်ရောက်ရှိပါက ပစ္စည်းအမျိုးအစား၊ အရေအတွက်ကိုက်ညီမှုနှင့် ဘားကုဒ်ခင်းကျင်းမှုအဆင့်ကို ဖြည့်ပါ။' });
      }

      const safeUrl = (attachmentUrl && /^https:\/\//i.test(String(attachmentUrl).trim())) ? String(attachmentUrl).trim() : '';
      const safeType = safeUrl ? (attachmentType === 'audio' ? 'audio' : 'image') : '';
      const reportId = 'MR-' + Date.now().toString(36).toUpperCase();

      const row = [
        reportId, now.date, now.time, now.month, finalShop,
        safeUser.email, safeUser.name,
        String(cleaningDone).trim(),
        String(suppliesChecked).trim(),
        String(utilitiesStatus).trim(),
        String(parcelArrived).trim(),
        parcelYes ? itemsList.join(', ') : '',
        parcelYes ? String(qtyMatched).trim() : '',
        parcelYes ? String(barcodeDisplayStatus).trim() : '',
        parcelYes ? String(unfinishedReason || '').trim().slice(0, 500) : '',
        parcelYes ? String(nextDayTasks || '').trim().slice(0, 500) : '',
        String(hasMorningIssue).trim(),
        hasMorningIssue === 'ရှိသည်။' ? String(issueDetail || '').trim().slice(0, 1000) : '',
        hasMorningIssue === 'ရှိသည်။' ? safeUrl : '',
        hasMorningIssue === 'ရှိသည်။' ? safeType : ''
      ];

      await sheets.spreadsheets.values.append({
        spreadsheetId,
        range: `${TAB_NAME}!A:T`,
        valueInputOption: 'RAW',
        requestBody: { values: [row] }
      });

      const resp = {
        ok: true,
        reportId,
        submittedAt: `${now.date} ${now.time.slice(0, 5)}`,
        shopLabel: SHOP_LABELS[finalShop],
        message: `${SHOP_LABELS[finalShop]} မနက်ပိုင်း Report ကို အောင်မြင်စွာ တင်ပြပြီးပါပြီ!`,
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

    // ===== 2. DELETE REPORT + CLEAN UP CLOUDINARY FILE (OWNER ONLY) =====
    if (action === 'delete') {
      if (!isOwner) return res.status(403).json({ error: 'Owner တစ်ဦးတည်းသာ Report ဖျက်ခွင့်ရှိပါသည်။' });
      const { reportId } = payload;
      const idx = reports.findIndex(r => r.reportId === reportId);
      if (idx === -1) return res.status(404).json({ error: 'Report ရှာမတွေ့ပါ။' });
      const target = reports[idx];

      if (target.attachmentUrl) {
        try {
          await cloudinaryDestroyByUrl(cld, target.attachmentUrl);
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
        message: 'Report နှင့် Cloudinary ပူးတွဲဖိုင်ကို ဖျက်လိုက်ပါပြီ!',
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
    console.error('Morning Report API Error:', err);
    if (err.message === 'MISSING_TOKEN' || err.message === 'INVALID_TOKEN') {
      return res.status(401).json({ error: 'UNAUTHORIZED', message: 'Google Sign-In ပြန်လည်ဝင်ရောက်ပါ။' });
    }
    return res.status(500).json({ error: 'SERVER_ERROR', message: err.message || 'Server error' });
  }
};
