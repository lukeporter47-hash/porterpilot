// Specials.gs - finds current specials for the shopping list items, using Gemini with Google Search.
// A separate file in the same Apps Script project. Reuses geminiModels_() and geminiError_() from
// Backend.gs, and the family's GEMINI_API_KEY Script Property (the same key the recipes use).
//
// Two lists use it: 'home' (the Stock shopping list) and 'bar' (the bar shopping list).
// Results are saved in a Specials tab of the household Sheet, so the app loads them instantly and
// the same items are not searched again within 12 hours (unless the person taps "Search again").
//
// Optional rows in the Settings tab of your Sheet (shop names separated by commas):
//   SpecialsShops        shops searched for the home shopping list
//   SpecialsLiquorShops  shops searched for the bar shopping list

var SPECIALS_HEADERS = ['Item', 'Shop', 'Product', 'Price', 'Was', 'ValidUntil', 'Link', 'Checked', 'List'];
var SPECIALS_SHOPS_HOME = ['Woolworths', 'Checkers', 'Clicks', 'Spar', 'Food Lovers Market', 'Dis-Chem', 'Shoprite', 'Pick n Pay', 'Makro'];
var SPECIALS_SHOPS_BAR = ['Spar Liquors', 'Blue Bottle Liquors', 'Liquor City', 'Makro'];
var SPECIALS_FRESH_HOURS = 12;   // items checked more recently than this are not searched again
var SPECIALS_KEEP_DAYS = 7;      // older results are dropped
var SPECIALS_MAX_ITEMS = 12;     // items searched per tap
var SPECIALS_PER_CALL = 6;       // items per AI request (smaller requests give more accurate prices)

function specialsSheet_() {
  var existing = ss_().getSheetByName('Specials');
  if (existing) return existing;
  var sh = ensureSheet_('Specials', SPECIALS_HEADERS);
  sh.getRange('A2:I2000').setNumberFormat('@'); // keep prices and dates exactly as written
  return sh;
}

function specialsShops_(list) {
  var key = list === 'bar' ? 'SpecialsLiquorShops' : 'SpecialsShops';
  var fallback = list === 'bar' ? SPECIALS_SHOPS_BAR : SPECIALS_SHOPS_HOME;
  var custom = String(getSetting_(key) || '').split(',').map(function (s) { return s.trim(); }).filter(Boolean);
  return custom.length ? custom : fallback;
}

function specialsList_(list) { return list === 'bar' ? 'bar' : 'home'; }

// "R 1 299,00", "49.9" and "R49.99" all become "R49.99". Anything that is not a price becomes ''.
function specialsPrice_(v) {
  var s = String(v == null ? '' : v).replace(/[Rr]\s*/g, '').replace(/\s/g, '').replace(',', '.');
  var m = /^\d{1,6}(?:\.\d{1,2})?/.exec(s);
  var n = m ? Number(m[0]) : NaN;
  return n > 0 && n < 100000 ? 'R' + n.toFixed(2) : '';
}

function specialsRows_() {
  var sh = specialsSheet_();
  var n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, SPECIALS_HEADERS.length).getValues().map(function (v, i) {
    return { row: i + 2, item: String(v[0] || ''), shop: String(v[1] || ''), product: String(v[2] || ''), price: String(v[3] || ''),
      was: String(v[4] || ''), until: String(v[5] || ''), link: String(v[6] || ''), checked: String(v[7] || ''), list: String(v[8] || 'home') };
  }).filter(function (r) { return r.item; });
}

function specialsAgeHours_(checked) {
  var t = Date.parse(checked);
  return isNaN(t) ? Infinity : (Date.now() - t) / 3600000;
}

// What the app shows: the saved specials for one list, plus when each item was last searched.
function getSpecials(list) {
  list = specialsList_(list);
  var items = [], checkedAt = {}, latest = '';
  specialsRows_().forEach(function (r) {
    if (r.list !== list) return;
    if (specialsAgeHours_(r.checked) > SPECIALS_KEEP_DAYS * 24) return;
    var key = r.item.toLowerCase();
    if (!checkedAt[key] || r.checked > checkedAt[key]) checkedAt[key] = r.checked;
    if (r.checked > latest) latest = r.checked;
    if (!r.shop) return; // a "nothing found" marker
    items.push({ item: r.item, shop: r.shop, product: r.product, price: r.price, was: r.was, until: r.until, link: r.link });
  });
  return { items: items, checkedAt: checkedAt, latest: latest };
}

// Asks Gemini (with Google Search switched on) for specials on up to 6 items.
function specialsAsk_(key, models, names, shops) {
  var system = 'You find current supermarket and retail specials in South Africa. Search the web for specials, promotions and ' +
    'catalogue deals that are running right now (this week) at these shops only: ' + shops.join(', ') + '. ' +
    'Prices are in South African rand. Use only what you actually find on the shop’s own website, app pages or current catalogue. ' +
    'Never guess or invent a price, a shop or a link. If you find no current special for an item, leave that item out. ' +
    'Give at most 2 of the best-value specials per item, each at a different shop where possible, and prefer the product size the person would normally buy. ' +
    '"shop" must be exactly one of the shop names given. "link" must be the web address of the page where you saw the special. ' +
    '"was" is the normal price if the page shows it, otherwise an empty string. "until" is the end date if shown, otherwise an empty string. ' +
    'Reply with JSON only (no other text), in exactly this shape: ' +
    '{"specials":[{"item":"","shop":"","product":"","price":"R0.00","was":"","until":"","link":""}]}. ' +
    '"item" must be copied exactly from the list the person gives you.';
  var prompt = 'Items we need to buy: ' + names.join('; ') + '.\nFind current specials for them at: ' + shops.join(', ') + '.';
  var payload = JSON.stringify({
    systemInstruction: { parts: [{ text: system }] },
    contents: [{ role: 'user', parts: [{ text: prompt }] }],
    tools: [{ google_search: {} }]
  });

  var lastCode = 0, lastModel = '', body = '';
  for (var i = 0; i < models.length && i < 4 && !body; i++) {
    lastModel = models[i];
    for (var attempt = 0; attempt < 2; attempt++) {
      var res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + models[i] + ':generateContent', {
        method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, muteHttpExceptions: true, payload: payload
      });
      lastCode = res.getResponseCode();
      if (lastCode === 200) { body = res.getContentText(); break; }
      if (lastCode === 400 && /API key/i.test(res.getContentText())) throw new Error(geminiError_(400));
      if ((lastCode === 500 || lastCode === 503) && attempt === 0) { Utilities.sleep(1500); continue; }
      break;
    }
  }
  if (!body) throw new Error(geminiError_(lastCode, lastModel));

  var data = JSON.parse(body);
  var parts = (((data.candidates || [])[0] || {}).content || {}).parts || [];
  var text = parts.filter(function (p) { return !p.thought; }).map(function (p) { return p.text || ''; }).join('');
  var a = text.indexOf('{'), b = text.lastIndexOf('}');
  var json;
  try { json = JSON.parse(text.slice(a, b + 1)); } catch (err) { throw new Error('The AI reply could not be read. Please try again.'); }

  var byName = {};
  names.forEach(function (n) { byName[n.toLowerCase()] = n; });
  var shopByName = {};
  shops.forEach(function (s) { shopByName[s.toLowerCase()] = s; });
  var out = [];
  (Array.isArray(json.specials) ? json.specials : []).forEach(function (s) {
    var item = byName[String(s.item || '').trim().toLowerCase()];
    var shop = shopByName[String(s.shop || '').trim().toLowerCase()];
    var price = specialsPrice_(s.price);
    if (!item || !shop || !price) return; // drop anything we cannot trust
    var link = String(s.link || '').trim();
    out.push({
      item: item, shop: shop, product: String(s.product || '').trim().slice(0, 80), price: price,
      was: specialsPrice_(s.was), until: String(s.until || '').trim().slice(0, 30),
      link: /^https:\/\/[^\s]+$/i.test(link) ? link.slice(0, 500) : ''
    });
  });
  return out;
}

// Searches for specials on the given shopping list items and saves what it finds.
// items: item names from the app's shopping list. list: 'home' or 'bar'. force: search again even if checked recently.
function findSpecials(items, list, force) {
  list = specialsList_(list);
  var key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) throw new Error('The AI key is not set up yet. Add GEMINI_API_KEY in the project settings.');

  var seen = {}, names = [];
  (Array.isArray(items) ? items : []).forEach(function (x) {
    var n = String(x || '').trim().slice(0, 40);
    if (n && !seen[n.toLowerCase()]) { seen[n.toLowerCase()] = true; names.push(n); }
  });
  if (!names.length) throw new Error('There is nothing on the list to search for.');

  // Skip items already searched in the last 12 hours, unless the person asked to search again
  var fresh = {};
  if (!force) {
    specialsRows_().forEach(function (r) {
      if (r.list === list && specialsAgeHours_(r.checked) < SPECIALS_FRESH_HOURS) fresh[r.item.toLowerCase()] = true;
    });
  }
  var todo = names.filter(function (n) { return !fresh[n.toLowerCase()]; }).slice(0, SPECIALS_MAX_ITEMS);
  if (!todo.length) return getSpecials(list);

  var shops = specialsShops_(list);
  var models = geminiModels_(key);
  var found = [], searched = [], failure = null;
  for (var g = 0; g < todo.length; g += SPECIALS_PER_CALL) {
    var group = todo.slice(g, g + SPECIALS_PER_CALL);
    try {
      found = found.concat(specialsAsk_(key, models, group, shops));
      searched = searched.concat(group);
    } catch (err) {
      failure = err;
      break; // keep what the earlier groups found
    }
  }
  if (!searched.length && failure) throw failure;

  var stamp = new Date().toISOString();
  var done = {};
  searched.forEach(function (n) { done[n.toLowerCase()] = true; });
  withLock_(function () {
    var sh = specialsSheet_();
    var all = specialsRows_();
    // Remove the old rows for the items just searched (and anything past the keep period), bottom up
    var drop = all.filter(function (r) {
      return (r.list === list && done[r.item.toLowerCase()]) || specialsAgeHours_(r.checked) > SPECIALS_KEEP_DAYS * 24;
    }).map(function (r) { return r.row; }).sort(function (a, b) { return b - a; });
    drop.forEach(function (row) { sh.deleteRow(row); });

    var rows = found.map(function (f) { return [f.item, f.shop, f.product, f.price, f.was, f.until, f.link, stamp, list]; });
    var hasSpecial = {};
    found.forEach(function (f) { hasSpecial[f.item.toLowerCase()] = true; });
    searched.forEach(function (n) { // a blank-shop row remembers "searched, nothing found"
      if (!hasSpecial[n.toLowerCase()]) rows.push([n, '', '', '', '', '', '', stamp, list]);
    });
    if (rows.length) {
      var start = Math.max(sh.getLastRow(), 1) + 1;
      if (start + rows.length - 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), rows.length + 20);
      sh.getRange(start, 1, rows.length, SPECIALS_HEADERS.length).setNumberFormat('@').setValues(rows);
    }
  });

  var result = getSpecials(list);
  if (failure) result.partial = String(failure.message || failure).replace(/^(Error|Exception):\s*/, '');
  return result;
}
