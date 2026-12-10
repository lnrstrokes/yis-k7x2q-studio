/**
 * YouTube Intel Studio — Google Sheets bridge
 * Author: Olanrewaju Sodiq
 *
 * Paste this whole file into your Apps Script project (replace any old code),
 * then deploy a NEW version. See DEPLOY below. This file answers every action
 * the Studio packager sends:
 *
 *   POST action "replace"  -> write header + rows to a sheet (clears it first)
 *   POST action "append"   -> add rows to a sheet (no header row)
 *   POST action "addbuyer" -> store a buyer hash + tier in the "buyers" tab
 *   GET  action "auth&key=SECRET" -> JSONP: {ok:true} if the SECRET matches
 *   GET  action "counts"   -> JSONP: row counts for T1/T2/T3 (header excluded)
 *   GET  action "tier&h=HASH" -> JSONP: {tier:n} for a buyer hash (0 if none)
 *   GET  action "health"   -> JSONP: {ok:true, brand:...}
 *   GET  action "get_sample_signals&n=20" -> JSONP: first free signal rows
 *        ({rows,count,cap,total}; count never passes the preview_rows cap)
 *   GET  action "get_sample_leads&n=20"   -> JSONP: first free lead rows
 *        ({rows,count,cap,total}; handle, niche, subs only — never email)
 *   GET  action "get_storefront" -> JSONP: brand, preview_rows, tagline,
 *        public_site_url, batch_date, batch_id, plan prices and links
 *        (all read from the "storefront_config" tab, key/value rows)
 *
 * POST always needs the right SECRET in field "key". The reply is plain text:
 * "ok" for a write, "denied" for a wrong SECRET, "error: ..." for other faults.
 * The Studio tests the SECRET with GET action "auth" before it sends rows,
 * so a wrong SECRET stops the push at once, with no rows sent.
 *
 * ============================= DEPLOY =============================
 * 1. Open script.google.com, open the project behind your /exec URL.
 * 2. Delete the old Code.gs contents. Paste this file in its place.
 * 3. Set SECRET below to the same value as "Bridge SECRET" in the Studio.
 *    Keep the quotes. Do not share this value.
 *    Standalone project (not bound to a sheet): also set SPREADSHEET_ID to
 *    your spreadsheet ID — the part of the Sheets URL between /d/ and /edit.
 *    A bound container script can leave SPREADSHEET_ID as ''.
 * 4. Top menu: Deploy -> Manage deployments -> edit the existing web app
 *    (pencil icon). Set Version = "New version". Description: "bridge v2".
 *    Execute as = Me.  Who has access = Anyone.  Click Deploy.
 *    (If you create a NEW deployment instead, the /exec URL changes and you
 *     must paste the new URL into the Studio. Editing keeps the same URL.)
 * 5. In the Studio, press "Check sheet row counts". It must print counts
 *    for T1_signals, T2_leads and T3_full. Then press the push button again.
 *    The push also writes preview_rows=20 to "storefront_config" (it reads
 *    the current config first, so plan prices/links stay as they are —
 *    blank stays blank), then the Studio prints the live sample counts.
 * ==================================================================
 */

// ---- SETTINGS ------------------------------------------------------
var SECRET = 'CHANGE_ME_set_this_to_your_bridge_secret';
var SPREADSHEET_ID = '';            // '' = the spreadsheet this script is bound to
var BUYERS_SHEET = 'buyers';
var CONFIG_SHEET = 'storefront_config';
var TABS = ['T1_signals', 'T2_leads', 'T3_full'];
var SAMPLE_DEFAULT = 20;   // free-sample cap when preview_rows is not set in the sheet

// ---- helpers -------------------------------------------------------
function secretReady_() {
  return !!SECRET && SECRET !== 'CHANGE_ME_set_this_to_your_bridge_secret';
}

function ss_() {
  if (SPREADSHEET_ID) return SpreadsheetApp.openById(SPREADSHEET_ID);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('No spreadsheet found. This script is standalone, so set SPREADSHEET_ID to your spreadsheet ID (the part of the Sheets URL between /d/ and /edit).');
  return ss;
}

function tab_(name) {
  var ss = ss_();
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}

function ssReady_() {
  try { ss_(); return true; } catch (e) { return false; }
}

function okKey_(key) { return secretReady_() && String(key || '') === SECRET; }

function reply_(obj, cb) {
  var body = JSON.stringify(obj);
  if (cb) return ContentService.createTextOutput(cb + '(' + body + ')')
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
  return ContentService.createTextOutput(body)
    .setMimeType(ContentService.MimeType.JSON);
}

function text_(s) {
  return ContentService.createTextOutput(String(s))
    .setMimeType(ContentService.MimeType.TEXT);
}

function parseBody_(e) {
  var raw = (e.postData && e.postData.contents) || '';
  try { return JSON.parse(raw); } catch (err) { return { _badjson: String(err) }; }
}

function countRows_(name) {
  var sh = ss_().getSheetByName(name);
  if (!sh) return 0;
  var last = sh.getLastRow();
  return last > 0 ? last - 1 : 0;   // subtract the header row
}

// ---- storefront config + free sample (public site reads these) ----
function sheetRows_(name) {
  var sh = ss_().getSheetByName(name);
  if (!sh) return { head: [], rows: [] };
  var vals = sh.getDataRange().getValues();
  if (!vals.length) return { head: [], rows: [] };
  var rows = vals.slice(1).filter(function (r) {
    return r.some(function (c) { return c !== '' && c != null; });
  });
  return { head: vals[0].map(function (h) { return String(h || '').trim(); }), rows: rows };
}

function rowObj_(head, row) {
  var o = {};
  head.forEach(function (h, i) { if (h) o[h] = row[i] == null ? '' : row[i]; });
  return o;
}

function config_() {
  var cfg = {};
  var d = sheetRows_(CONFIG_SHEET);
  d.rows.forEach(function (r) {
    var o = rowObj_(d.head, r);
    var k = String(o.key != null ? o.key : (o.Key != null ? o.Key : (r[0] == null ? '' : r[0]))).trim();
    var v = o.value != null ? o.value : (o.Value != null ? o.Value : (r[1] == null ? '' : r[1]));
    if (k) cfg[k] = v == null ? '' : v;
  });
  return cfg;
}

function previewCap_(cfg) {
  var n = parseInt(cfg.preview_rows, 10);
  return n > 0 ? n : SAMPLE_DEFAULT;
}

function sampleCount_(p, cap, total) {
  var want = parseInt(p.n, 10);
  if (!(want > 0)) want = cap;
  return Math.min(want, cap, total);   // never return more than preview_rows
}

function numOr_(v) {
  if (v === '' || v == null) return '';
  var n = parseFloat(v);
  return isNaN(n) ? v : n;
}

function sampleSignals_(p, cb) {
  var cfg = config_();
  var cap = previewCap_(cfg);
  var d = sheetRows_('T1_signals');
  var total = d.rows.length;
  var n = sampleCount_(p, cap, total);
  var rows = d.rows.slice(0, n).map(function (r) {
    var o = rowObj_(d.head, r);
    return {
      channel: o['Channel Name'] || '',
      category: o.Category || '',
      signal: o['Brand Signal'] || '',
      type: o['Primary Signal Type'] || '',
      views: numOr_(o['Snapshot Views']),
      avgDaily: numOr_(o['Avg Daily Views (Lifetime)']),
      published: o['Published Date'] || '',
      title: o['Video Title'] || '',
      url: o['Video URL'] || ''
    };
  });
  return reply_({ ok: true, rows: rows, count: rows.length, cap: cap, total: total }, cb);
}

function sampleLeads_(p, cb) {
  var cfg = config_();
  var cap = previewCap_(cfg);
  var d = sheetRows_('T2_leads');
  var total = d.rows.length;
  var n = sampleCount_(p, cap, total);
  var rows = d.rows.slice(0, n).map(function (r) {
    var o = rowObj_(d.head, r);
    return {
      channel: o['Channel Name'] || '',
      handle: o.Handle || '',
      niche: o.Category || '',
      subs: numOr_(o.Subscribers)
    };
  });
  return reply_({ ok: true, rows: rows, count: rows.length, cap: cap, total: total }, cb);
}

function storefront_(cb) {
  var cfg = config_();
  var plans = [1, 2, 3].map(function (t) {
    return { tier: t, price: cfg['t' + t + '_price'] || '', link: cfg['t' + t + '_link'] || '' };
  });
  plans.push({ tier: 'sub', price: cfg.sub_price || '', link: cfg.sub_link || '' });
  return reply_({
    ok: true,
    brand: cfg.brand || '',
    preview_rows: previewCap_(cfg),
    tagline: cfg.tagline || '',
    public_site_url: cfg.public_site_url || '',
    batch_date: cfg.batch_date || '',
    batch_id: cfg.batch_id || '',
    sub_price: cfg.sub_price || '',
    sub_link: cfg.sub_link || '',
    plans: plans
  }, cb);
}

// ---- GET: auth, counts, tier, health -------------------------------
function doGet(e) {
  try {
    var p = (e && e.parameter) || {};
    var action = String(p.action || '');
    var cb = String(p.cb || '');

    if (action === 'health') {
      return reply_({
        ok: true,
        brand: 'YouTube Intelligence Studio',
        tagline: 'YouTube lead intelligence for brands and creators',
        public_site_url: '',
        ready: secretReady_() && ssReady_()
      }, cb);
    }

    if (action === 'auth') {
      if (!secretReady_()) return reply_({ ok: false, error: 'SECRET is not set in Apps Script — set the SECRET line near the top of the script' }, cb);
      if (!okKey_(p.key)) return reply_({ ok: false, error: 'denied' }, cb);
      try { ss_(); } catch (err) { return reply_({ ok: false, error: String(err) }, cb); }
      return reply_({ ok: true }, cb);
    }

    if (action === 'counts') {
      var out = {};
      TABS.forEach(function (t) { out[t] = countRows_(t); });
      return reply_(out, cb);
    }

    if (action === 'tier') {
      var h = String(p.h || '').toLowerCase();
      var tier = 0;
      var sh = ss_().getSheetByName(BUYERS_SHEET);
      if (h && sh) {
        var vals = sh.getDataRange().getValues();
        for (var i = 0; i < vals.length; i++) {
          if (String(vals[i][0] || '').toLowerCase() === h) {
            tier = parseInt(vals[i][1], 10) || 0;
            break;
          }
        }
      }
      return reply_({ tier: tier }, cb);
    }

    if (action === 'get_sample_signals') return sampleSignals_(p, cb);
    if (action === 'get_sample_leads') return sampleLeads_(p, cb);
    if (action === 'get_storefront') return storefront_(cb);

    return reply_({ ok: false, error: 'unknown action' }, cb);
  } catch (err) {
    return reply_({ ok: false, error: String(err) }, (e && e.parameter && e.parameter.cb) || '');
  }
}

// ---- POST: replace, append, addbuyer -------------------------------
function doPost(e) {
  try {
    var b = parseBody_(e);
    if (b._badjson) return text_('error: ' + b._badjson);
    if (!secretReady_()) return text_('error: SECRET is not set in Apps Script — set the SECRET line near the top of the script');
    if (!okKey_(b.key)) return text_('denied');

    if (b.action === 'replace' || b.action === 'append') {
      var name = String(b.sheet || '');
      if (!name) return text_('error: sheet is empty');
      var rows = b.rows || [];
      var sh = tab_(name);
      if (b.action === 'replace') {
        sh.clearContents();
        if (rows.length) sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
      } else if (rows.length) {
        var start = sh.getLastRow() + 1;
        sh.getRange(start, 1, rows.length, rows[0].length).setValues(rows);
      }
      return text_('ok');
    }

    if (b.action === 'addbuyer') {
      var h = String(b.h || '').toLowerCase();
      if (!h) return text_('error: hash is empty');
      var buyers = tab_(BUYERS_SHEET);
      if (buyers.getLastRow() === 0) buyers.getRange(1, 1, 1, 2).setValues([['hash', 'tier']]);
      var vals = buyers.getDataRange().getValues();
      for (var i = 1; i < vals.length; i++) {
        if (String(vals[i][0] || '').toLowerCase() === h) {
          buyers.getRange(i + 1, 2).setValue(parseInt(b.tier, 10) || 0);
          return text_('ok');
        }
      }
      buyers.appendRow([h, parseInt(b.tier, 10) || 0]);
      return text_('ok');
    }

    return text_('error: unknown action');
  } catch (err) {
    return text_('error: ' + String(err));
  }
}
