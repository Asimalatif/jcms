/* ===================================================================================
   WHATSAPP LOOKUP (JCMS module, whatsapp.html)  -  CHIEF PROCTOR ONLY

   Paste this file into the Apps Script project (NOT into GitHub Pages), add ONE line to doPost
   (see the bottom) and deploy a new version.

   It needs these constants that your project already has (from the old Student Search script):
     STUDENT_SS, STRENGTH_SHEET, STRENGTH_COLS, USERS_SS, USERS_SHEET, CP_COLUMN_HEADER, CP_VALUE,
     normHeader_()
   and the INTERNAL helper getStudentsPersonalInfo4ME_(wanted, skipPhoto).

   Login: the page sends the JCMS username + password with every call (like every other module).
   The server checks them against the Users sheet AND that the "CHIEF PROCTOR" column is "CP".
   Only name, father name, enrollment, section and mobile number are returned (nothing else).
   =================================================================================== */

function waLookup_(p) {
  const username = String(p.username || "").trim().toLowerCase();
  const password = String(p.password || "");
  if (!username || !password) return { ok: false, error: "BAD_LOGIN" };

  /* --- who is this, and is she a Chief Proctor? --- */
  const cache = CacheService.getScriptCache();
  const failKey = "wafail_" + username.replace(/[^a-z0-9]/g, "_").slice(0, 120);
  if (parseInt(cache.get(failKey) || "0", 10) >= 5) return { ok: false, error: "Too many wrong attempts. Try again after 10 minutes." };

  const us = SpreadsheetApp.openById(USERS_SS).getSheetByName(USERS_SHEET);
  if (!us) return { ok: false, error: "Users sheet not found." };
  const ud = us.getDataRange().getDisplayValues();
  const H = ud[0].map(normHeader_);
  const uCol = H.indexOf("USER NAME"), pCol = H.indexOf("PASSWORD"), cpCol = H.indexOf(normHeader_(CP_COLUMN_HEADER));
  if (uCol === -1 || pCol === -1) return { ok: false, error: "User Name / Password column not found in Users sheet." };

  let me = null;
  for (let i = 1; i < ud.length; i++) {
    if (String(ud[i][uCol] || "").trim().toLowerCase() === username && String(ud[i][pCol] || "") === password) { me = ud[i]; break; }
  }
  if (!me) { cache.put(failKey, String(parseInt(cache.get(failKey) || "0", 10) + 1), 600); return { ok: false, error: "BAD_LOGIN" }; }
  cache.remove(failKey);
  if (cpCol === -1 || String(me[cpCol] || "").trim().toUpperCase() !== String(CP_VALUE).toUpperCase())
    return { ok: false, error: "Access denied. WhatsApp Lookup is for the Chief Proctor only." };

  /* --- search (live, nothing cached) --- */
  const query = String(p.query || "").toLowerCase().trim();
  if (!query) return { ok: true, results: [] };

  const sh = SpreadsheetApp.openById(STUDENT_SS).getSheetByName(STRENGTH_SHEET);
  if (!sh || sh.getLastRow() < 2) return { ok: true, results: [] };
  const width = Math.min(STRENGTH_COLS, sh.getLastColumn());
  const data = sh.getRange(1, 1, sh.getLastRow(), width).getDisplayValues();

  const hits = [];
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (String(r[1] || "").toLowerCase().includes(query) ||      // Enroll#
        String(r[2] || "").toLowerCase().includes(query) ||      // Student name
        String(r[3] || "").toLowerCase().includes(query)) hits.push(r);   // Father name
    if (hits.length >= 60) break;                                // keep the answer small
  }
  if (!hits.length) return { ok: true, results: [] };

  const wanted = {};
  hits.forEach(r => { wanted[String(r[1] || "").trim().toUpperCase()] = true; });
  const info = getStudentsPersonalInfo4ME_(wanted, true);        // true = skip photos (not needed here)

  const results = hits.map(row => {
    const pi = info[String(row[1] || "").trim().toUpperCase()] || {};
    const phone = String(pi["StudentContact"] || row[31] || "").trim();
    return {
      enroll: row[1], studentName: row[2], fatherName: row[3], pcs: row[8],
      contact: /^3\d{9}$/.test(phone) ? "0" + phone : phone
    };
  });
  return { ok: true, results: results };
}

/* ===== ADD THIS LINE to doPost, next to the other actions (same style as the idc_list line) =====
   if (p.action === 'wa_search') return <the same JSON-output helper the other lines use>(waLookup_(p));
   ================================================================================================= */
