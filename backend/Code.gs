/**
 * KASTICE backend. Google Apps Script bound to a Google Sheet.
 * Run setup() once, set ADMIN_PASSWORD in Project Settings > Script Properties,
 * then Deploy > New deployment > Web app (Execute as: Me, Access: Anyone).
 */
var SCHEMA = {
  Categories: ['id', 'name', 'state', 'sort'],
  Products: ['id', 'categoryId', 'name', 'description', 'price', 'variations', 'available', 'imageUrl', 'sort'],
  Orders: ['orderId', 'createdAt', 'name', 'phone', 'email', 'fulfillment', 'scheduleDate', 'scheduleTime', 'address',
    'paymentMethod', 'paymentRef', 'proofUrl', 'paymentStatus', 'status', 'total', 'itemsJson', 'notes', 'updatedAt'],
  Messages: ['msgId', 'threadId', 'createdAt', 'sender', 'name', 'email', 'orderId', 'text', 'read'],
  Settings: ['key', 'value'],
  Trash: ['trashId', 'type', 'deletedAt', 'label', 'payload'],
  Content: ['key', 'draft', 'published', 'updatedAt']
};
/** All dates and times are shown in Philippine time, whatever the Apps Script project timezone is set to. */
var TZ = 'Asia/Manila';
var ORDER_STATUS = ['pending', 'confirmed', 'completed', 'cancelled'];
var PAY_STATUS = ['unpaid', 'awaiting', 'verified'];
var CAT_STATE = ['active', 'soon', 'hidden'];
var PUBLIC_KEYS = ['gcashName', 'gcashNumber', 'bankName', 'bankAccountName', 'bankAccountNumber',
  'contactPhone', 'contactEmail', 'instagram', 'facebook', 'aboutStory', 'aboutPhilosophy',
  'heroTitle', 'heroIntro', 'aboutPhoto1', 'aboutPhoto2', 'aboutPhoto3'];
var ADMIN_KEYS = PUBLIC_KEYS.concat(['notifyEmail', 'minOrder']);

/* ---------- one-time setup ---------- */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SCHEMA).forEach(function (n) {
    var s = ss.getSheetByName(n) || ss.insertSheet(n);
    if (s.getLastRow() === 0) {
      s.getRange(1, 1, 1, SCHEMA[n].length).setValues([SCHEMA[n]]).setFontWeight('bold');
      s.setFrozenRows(1);
    }
  });
  if (readAll_('Categories').length === 0) {
    var menu = [
      ['Crookies Series', 'active', ["Campfire S'mores Crookies", 'Dubai Pistachio Chocolate Crookies', 'Dark Biscoffee Crookies', 'Classic Crookies']],
      ['Cookies', 'active', ['White Matcha', 'Classic Chocolate Chips', 'Biscoffee Cookies', 'Macadamia Mix Cookie', "S'mores Overload Cookies", 'Krazy Rocky Road']],
      ['Scoopable Series', 'active', ['Dubai Chocolate Scoop', 'Biscoffee Scoop', 'Nutella Scoop']],
      ['Bars', 'active', ['Revel Bars', 'Triple Chocolate Brownies', "S'mornies", 'Biscoffee Brownies', 'O My Bueno! Brownies']],
      ['Banana O Lala Series', 'active', ['Banana Bread (with oats, nuts, and raisins)', 'Caramel Pili a Banana Muffin', 'Chocolate Banana Muffin']],
      ['Cupcakes', 'active', ['Red Velvet Cheesecake', 'So-more S\'mores']],
      ['Christmas Special', 'active', [['Bibingka', 'Cheese|Nyog|Ube|Plain']]],
      ['Pasta', 'soon', ['Pesto Pasta Tuna', 'Mushroom Tomato Pasta', 'Spaghetti Meatballs']],
      ['Drinks', 'active', ['Spanish Latte']]
    ];
    menu.forEach(function (c, ci) {
      var cid = 'c' + (ci + 1);
      append_('Categories', { id: cid, name: c[0], state: c[1], sort: ci + 1 });
      c[2].forEach(function (p, pi) {
        var name = Array.isArray(p) ? p[0] : p, vars = Array.isArray(p) ? p[1] : '';
        // Price is intentionally blank: orders cannot include a product until you set its price.
        append_('Products', { id: cid + 'p' + (pi + 1), categoryId: cid, name: name, description: '', price: '',
          variations: vars, available: true, imageUrl: '', sort: pi + 1 });
      });
    });
  }
  fixFormats_();
  bust_();
  if (readAll_('Settings').length === 0) {
    ADMIN_KEYS.forEach(function (k) { append_('Settings', { key: k, value: k === 'minOrder' ? 500 : '' }); });
  }
}

/* ---------- site icon (favicon) ---------- */
var FAVICON_B64 = 'iVBORw0KGgoAAAANSUhEUgAAAIAAAACACAYAAADDPmHLAAAPfUlEQVR42u2d63cUZZrAf89bVZ2kkxhALnIXEAGHeAFxQIWREUQGBc84Xmc8s7O3M3v2b9hz9g/Y/bgf3D2Ou86O4wV15oAIIuDgCAqsooKYyP0aueYCJN1V9T77obo6DSISjJLufp+cPg1Fpzrp5/fcnyqE71F+I1MUJ99ZntcW+b7OLU7h1Q2EOMVXNwjiFF/dIIhTfHWDYJzyK0euRjfGKb+6IRCn+OoOCcYpv7q9gXHKr24IjPuIqluMs/7q9gLGKb+6ITBO+dUNgcsBXA7grL+avYDzAM4DOOuvZi/gPIDzAM76q9kLOA/gPIATB4CTqhVx8d95ACcOACcOACcOACcOACcOACcOACcOACcOACcOACcOACcOACcOACcOACcOACcOgGshIj/8Ofr6lgIIUnYA+AP9B8w21DN8zCjqmxqpbagnzOU4efwEURwhCCoAil6saQURIRNkaKitI85HdJ5p58SxNqy1l33PTE2GEaNHkW1spCfsoTvfg4jBxgooxgiq4AcB2WyWro4Oar2AfC7PybbjhLmcA6C/xAt8RITa+nqa581m2p3NZBsbUCMQRYkyBCxasD8BEVQVG8PBz/ewddU6ju09gDEG8Tz4BgAEQdHke23MdcMGs+jhBUya2UykMaoWEYPn+0hk6Th5hr07vmTnXz/k1OGjSD7sF2/lACiRs2c66WrvZH/LbnZ/soPOJ5ax6NePYmo8lAxeQW1o6reF2Fo8r4ad721lxX/+nr07W1Cb+AjVb96AS/1ImA85euAwbUePMWLSWKbdPQPPM4gRjHhE53Ps2vYx21ZvZMfmj+juOpu8uWqpL3I5QH+IoskHay0dp87wweoNtB04UjxmbYTaxDqttVgbYxDyXWfZ9s5G9n3eio0tqnpZ5V8cz1UVLwjIZGvBUxAwCvZcjs/+so2Vz77I1rUbOd/ZVTi3LTvll1UVICKICKfbTnCkdR/GGIy1eMagYrAGxBjUggQZTrWd4PCeA8RRjPTRLytgPI/pc2Yy/Z6ZSMbDeAbbE/Lx2s2sfv5VDrXuRa0mP5erAn4QV1CI6xFd7Z2IpscShaWPNAfoPneefE/PVYEGMG7KJOY/9hCjJk8gDiMyaji0cw+rX3iVgy1fQiGNUC1Huy+jHOCSDloVRDBSarMlYi2xjemrZqSQPNY11jPzgXmMnX4zcRRhLHx14DBrfv8nDu3Zn4QIKmObviwbQfqt1bqQ1Id9JgA/CJj/+MPM+fkigmwtnhq6T59l1e9e5eO/bCprd18xAJRikLhs+Zr+RfqsftRaZi68l3m/XEbtoHo8Y4jP9fDeq6vYsu69C0JEpYhfjmpXJbHwi3RRzPQlIUCu2PAFq5bxUyfyk6cfom5IPTYMyZ/N839vbmTd6ysJc7liiHAe4NpmAIXYrxcdM71AqCLFxtDla/9UqYOHD2Xpb3/Fjc03I2rJqGH3ls9Y+8qf6DzdXpHKL+scQC9x7GoKMlUlU1vDzPvu5uZZzWCEWvE5vKOVDa+t5NiBQ98KkQsB1xKGQvdNtRQA4UrHOZ7nces9dzH/qaVkslkIlTP7j/HuyyvZte1TtMIvnS1LDyCXgaH4AquXVV4Ky8gJY5m3bAGjJowBCx2HjrPyd6+wZf0moiiquKy/IpJA+x2tMo3nQ0cNZ8HTjzDxjltQtWQwrH9pBZve2kAcx5fqMDgABiwV0jflZ7K13P/UMu782Ty8TIae7h62/Hk9f125ljiOkSpQftmGAJPW45pUg2lFKHpRhngZKGbMm82t9/8YUxvgex5ffvQ5bzz3R851nUvGyVSHlKcHEAExWBQrSVveKzyEtAP09U5Qav1jJk9g7mOLaRoxDBPBwZZWNry0go6TpzEVWu5VjgdILTyOism+mpJ/u4Tlp5NEVaWmIcv9Tz7MuOlTyAQBncdPsWnFWnZ++DFGhGqT8gNAoHcUJxgFk27yGAGxJZYvF3CTqatlwaMPMeO+2QS1AdbG+DU1iHjJ8KgKxZSX6dM7//X9pOdvFWMp7gfaYjJQ8ozgiXDb3bN44OllZK9rIMrlIFYamxqYs/g+ps5orirXX9ZJYDEPUEUQjPYmhFYKkJREBFXLyEnjWfjUUhqGXIc1Sk0mwHiGWJSxUyfx0N89xeAR16OqFTfwqTgAbAEAG9tC0idgkuMWTXe6igFg0LAhPPD0I9w0s5kwsIgvyWKoKogSG8uEO6by4DOPkqmrdUngAA4AqLWc7eiAMMT4Js37kwaRSR7FcXBsyWQyzF2yiJnz7yGMQ/AEKzZZKUMRI3g1GUyNz48f+ilzH16I5/sOgAFr/dbS2dGRbAQZU3T36Up30hSSgutPRsO12Tq8IEgsX3vPIyTVgbUxGKhramThk0u56/57ydTWOgAGpCdQJSy0aZNY0AtAMefTdLHTkMvl2LJhIzs3b4MwCQtGDcZ4iJhC86hwLYAqw28czZLfPMHtc2YiYr6tn+QAuBbJn4gU43e6GwJgbPJIvYAWlkIOfLGHlc+/zO5tn+FFgo21ZE1cMBjEghglNsqoqRO5d9lCxkyZWOgpiQNgwDYFJF3QVEQLv5BcmDgIsHdnC2v+8AYnDxwjMD7WJhYvhT6CKXyTRQnjHDfPvp1FTz3CsNEjKroyKMtOoKoWR4JWwBot/jJ+6gFKqoA0ROza+ilv/fdyzhw9DhgUAyqITdrIyWmU2AOp8WieN4t5yxYR1GQqFoIy7QQmz1aTWUBcEgKSvrBcInII+VyO91auY/vGLfTk8yiFCztUkVjxxSCeQGDokZia6xu4e9kCZj/wkwvO4wC4xvoPfB+MSSMAnqbWW/IqlQsSx9SCbRzzzksr2L5uE7nzeRBTXCJFkuogthbjeURqGTxsCPf/Yik3NU91O4EDwfA932fEDSPSEgBjFa/g9lWE0EuSw0tti6cQtO0/zNsvvMbRXXuQSIkVQqOEolgRPBUChUCFWJUxU8ez7LfP0DR0cHIOB8C1rQKCICgmBKLpA6wIkRQGQ9840U+OH9m9n7dfWM7+HS2gEFlbaCIlCaFRwVfBMx7WN0y661YW/82T1Dc1XvUCqgOgv5pBhXZvGv9t4XEFeyCF5VFQq3z6wUe8/eIbHN93mNogA1YQqxBbxGrxdaqK8YTZSxcwd+ki6puuK40wDoBrHRtS5StX5p5TC47CkO3vb+HD1e8Snw8xNrF8z3hoFBfOafH85OrgbFM9C5/5OXMWz6c2W+cAGAh5gabKF0Xk268a7IUgeW3PuW42rVrHltXvovk4aQqpgDHJjMnzsXGEqiW2EYPHjGDOwwsYN2WSA+CaA5BeIl7S+BFN8kPRktbwZVMK4eSx47z1P8tpa92Hpx42VkxNDVEcE2mECQxGwDPC+e4uht88jgf/9nHGT72p7EvDsl0KpVD6pfsfUjhuepcArmixM6kMDEf3H+L1/3iBk3sOYcSQC/PYwGD95JYzGscYa8l4Hl7GMHFOM3OfWELjkKaybhKVIQCa9ACMSVq5pBAklUAgpk9r4gkESUn56QfbePuVFZzrPAvGEBkhQrGAiMGQVAZqYwiEqffNYu6ji3s7hQ6AH6ITUGjs2GSmTyFb73X5emG630e2PlyzgXdfXcWpo8dBFSOC8Ty8dABFjA/4Yhg0fAj3Pr6YGfPvLtuhUfkAUAjoxnj4GR8bxcTWFu/RkzZ+LBaIwRdKbiFyhaFA6OroZO0fXuPTte8TdnSj+RgN40T3IskegRgCknsUNQ69np/+6hEm3/GjsgwF5bMRVDBsv9an6YZheIGfWF3B9aet3HQ62DhsCE1DB/fxPRQxhrPtnXy4aj37tu5AemwyKTQGa2PEJMB5hQ6kWMuNP5rCsn/8JTeMH12YRJcPBN4dMvRfy4nYqTNuY97jS/BqDMZIcaQrKFYtFiFEqclmaW87xcEv9hDm830KNCJCx6kzdLd3MW7SjQwZOpRQE+VjDEYMGsXJEFkVxDB89GjCnhz7Pm8hzOUdAP3m+cXgBz6Z+izTZ93Okl8/wdhbp6E2TyAeXhBgfB/xfYznYQIPCXwymRqGDL0ejWLaT54hDPOI9u06/1NtJ4ijmAm3TCbb1EA+jpK8oHCrWGMEXzyifJ4gk2Hk2NGc6+qi7dAR6urrmTKzmeMHjw7syDrQ//PoQYMHM+3O2xk3bRpTmm9hyMihxL5ifIV8BF4S60VN0t4RUE9QK5ic0nP2PPu+2MOBXa3s3rGLL3fsLC5/fFt/QFXxMwGLn3mMJX//BCbjoRLjiSB42PQ+haQraAEdJ07TuvUTojBm3OQJ/MuT/+QA+C5Sl80ybMQIgppMMatPZgFSzPTTO3Wn8VdUk9fYXmWiSvvp05w8fuKKBznptnG2sZ7H//kfmPeLnxFLPsk/ouTupGpAveTKolgVgyE81832dzaz+c31fLF1+4AGYMDvP3efP8/Bffv6sZjsQ2VQeD7fdY41L73O8PGjmDxrOrl8iDEGzxPCKMTzkg1lUSUOI2pqaxg+biQ9Pd0uB+j/bkDpV+mCUG85mBQE0q+3cT3b3sGJI8cYOWEcjcMGJ57HGIznYaMkLPgi+GLwFLL1Wa6/YShb1mx0ZWD/9gFLv0ouGEn/Xrx9rPbbbVxTmFq372DFcy9yaEcrNrLEmswfxStsFcVaWEm31DXUMX3uLNcHqAQpxWjn+9tY8V8vcnjHbgIvILIWjEeMEhf2FMQ3qCeYYOB/vL5T75U3idLnnR98hACLo8eYfNdthHGSdPqBoBaM7xPnQ2wUOQAq1CXw2eaPyJ/v4VE/w013TicvlnyUJ8j4xDbGGMEzgQsBlShp8tn6yS5e/vdn+Wz9B0hPSK2XIYzi5CplQ1msjTkArs4BFP+0r2U3f/y3Z1nz3HLOHmunTgMkhjjS73w7OxcCyoSGr44c5a3/XU778dPc9eA8Rk6dSLapAdWBf9uZsusDDMDsEBEhyocc3ruPQy17wcLgQYPIZDK8+dxLzgNUS4UQ5UP2f/ElJ9u+onXbdiY2Txn4+cxAnwWUV3JYuFq5AIQf+EThwC4FXRLYr+mAXrAVNNCV7wD4nkNCOewFOQB+kHLRAeDEAeDEAeDEAeBkgAHwvLaI+xiqU57XFnEewIUAJw4AJ9UNgMsDqjP+Ow/gpBcA5wWqz/qdB3ByIQDOC1SX9TsP4OTrADgvUD3W/40ewEFQHcq/bAhwEFS+8l0O4OTyADgvUNnWf0UewEFQucqHPi6uumsIKkfxV5UDOG9QWcq/qiTQQVA5yu9zCHAhoXIU3y8AOBDKV/H9CoADofwU/70A4IAY+Aq/WP4fmMMHDXFcPOoAAAAASUVORK5CYII=';
function faviconUrl_() { return PropertiesService.getScriptProperties().getProperty('FAVICON_URL') || ''; }
/** Lets pages pull in the shared stylesheets: <?!= include('css-tokens'); ?> */
function include(name) { return HtmlService.createHtmlOutputFromFile(name).getContent(); }
function page_(name, title, vars) {
  var tpl = HtmlService.createTemplateFromFile(name); tpl.preview = !!(vars && vars.preview);
  var out = tpl.evaluate().setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  var f = faviconUrl_();
  if (f) out.setFaviconUrl(f);
  return out;
}
/** Run once from the editor: saves the icon to your Drive and remembers its link. */
function setupFavicon() {
  var existing = faviconUrl_(); if (existing) return existing; // already set up (delete the FAVICON_URL property to redo)
  var it = DriveApp.getFoldersByName('Kastice site'), folder = it.hasNext() ? it.next() : DriveApp.createFolder('Kastice site');
  var file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(FAVICON_B64), 'image/png', 'kastice-favicon.png'));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  var url = 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w128';
  PropertiesService.getScriptProperties().setProperty('FAVICON_URL', url);
  return url;
}

/* ---------- web app entry ---------- */
function doPost(e) {
  try { return json_(handle_(JSON.parse((e.postData && e.postData.contents) || '{}'))); }
  catch (err) { return json_({ ok: false, error: String(err.message || err) }); }
}
function doGet(e) {
  var a = e.parameter && e.parameter.action;
  if (e.parameter && e.parameter.page === 'admin') return page_('Admin', 'Kastice Admin');
  if (!a) return page_('Index', 'Kastice', { preview: !!(e.parameter && e.parameter.preview) });
  try { return json_(handle_({ action: a === 'status' ? 'status' : 'menu' })); }
  catch (err) { return json_({ ok: false, error: String(err.message || err) }); }
}
/** The ONLY function the web pages call through google.script.run. It enforces all rules and tokens. */
function apiCall(payload) {
  try { return JSON.stringify(handle_(JSON.parse(String(payload)))); }
  catch (err) { return JSON.stringify({ ok: false, error: String(err.message || err) }); }
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function handle_(d) {
  switch (d.action) {
    case 'menu': return getMenu_();
    case 'status': return { ok: true, adminOnline: isOnline_() };
    case 'placeOrder': return placeOrder_(d);
    case 'trackOrder': return trackOrder_(d);
    case 'sendMessage': return sendMessage_(d);
    case 'getThread': return getThread_(d);
    case 'adminLogin': return adminLogin_(d);
  }
  if (d.action && d.action.indexOf('admin') === 0) {
    if (CacheService.getScriptCache().get('tok_' + d.token) !== '1') throw new Error('Not authorized');
    return adminAction_(d);
  }
  throw new Error('Unknown action');
}

/* ---------- public: menu ---------- */
/** The storefront menu is cached for 2 minutes. Every admin change clears the cache straight away. */
function getMenu_() {
  var cache = CacheService.getScriptCache(), hit = cache.get('menu_v1'), data;
  if (hit) { data = JSON.parse(hit); }
  else {
    data = buildMenu_();
    try { var s = JSON.stringify(data); if (s.length < 90000) cache.put('menu_v1', s, 120); } catch (e) { /* too big to cache, still fine */ }
  }
  data.adminOnline = isOnline_();
  return data;
}
function bust_() { CacheService.getScriptCache().remove('menu_v1'); }
function buildMenu_() {
  var prods = readAll_('Products');
  var cats = readAll_('Categories').filter(function (c) { return c.state !== 'hidden'; }).sort(bySort_);
  return {
    ok: true, minOrder: minOrder_(), settings: publicSettings_(), content: contentEffective_('published'),
    categories: cats.map(function (c) {
      var soon = c.state === 'soon';
      return {
        id: c.id, name: c.name, state: c.state,
        products: prods.filter(function (p) { return p.categoryId === c.id; }).sort(bySort_).map(function (p) {
          var priced = Number(p.price) > 0;
          return {
            id: p.id, name: p.name, description: p.description, imageUrl: p.imageUrl,
            variations: p.variations ? String(p.variations).split('|') : [],
            available: !soon && isTrue_(p.available) && priced,
            price: (soon || !priced) ? null : Number(p.price)
          };
        })
      };
    })
  };
}

/* ---------- public: place order (all rules enforced here) ---------- */
function placeOrder_(d) {
  var name = clean_(d.name, 80), phone = String(d.phone || '').replace(/\D/g, ''), email = clean_(d.email, 120);
  if (!name) throw new Error('Please enter your name.');
  if (phone.length < 10 || phone.length > 13) throw new Error('Please enter a valid mobile number.');
  if (email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Please enter a valid email.');
  if (['pickup', 'delivery'].indexOf(d.fulfillment) < 0) throw new Error('Choose pickup or delivery.');
  if (['gcash', 'bank'].indexOf(d.paymentMethod) < 0) throw new Error('Choose GCash or bank transfer.');
  var tz = TZ, today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d.scheduleDate || '') || d.scheduleDate < today) throw new Error('Choose a valid pickup or delivery date.');
  var address = clean_(d.address, 300);
  if (d.fulfillment === 'delivery' && !address) throw new Error('Please enter a delivery address.');
  throttle_('try_' + normPhone_(phone), 25, 600);
  if (!Array.isArray(d.items) || !d.items.length || d.items.length > 40) throw new Error('Your cart is empty.');

  var cats = {}, prods = {};
  readAll_('Categories').forEach(function (c) { cats[c.id] = c; });
  readAll_('Products').forEach(function (p) { prods[p.id] = p; });
  var total = 0, lines = [];
  d.items.forEach(function (it) {
    var p = prods[it.productId], qty = parseInt(it.qty, 10);
    if (!p) throw new Error('A product in your cart no longer exists.');
    if (!(qty >= 1 && qty <= 50)) throw new Error('Invalid quantity for ' + p.name + '.');
    var c = cats[p.categoryId];
    if (!c || c.state !== 'active') throw new Error(p.name + ' is not available for ordering right now.');
    if (!isTrue_(p.available)) throw new Error(p.name + ' is sold out.');
    var price = Number(p.price);
    if (!(price > 0)) throw new Error(p.name + ' is not available for ordering right now.');
    var vars = p.variations ? String(p.variations).split('|') : [], v = '';
    if (vars.length) {
      v = String(it.variation || '');
      if (vars.indexOf(v) < 0) throw new Error('Please choose an option for ' + p.name + '.');
    }
    total += price * qty;
    lines.push({ productId: p.id, name: p.name, variation: v, qty: qty, unitPrice: price });
  });
  var min = minOrder_();
  if (total < min) throw new Error('The minimum order is ₱' + min + '. Please add ₱' + (min - total) + ' more.');
  throttle_('order_' + normPhone_(phone), 5, 600);
  throttle_('g_order', 40, 3600);

  var proofUrl = '';
  if (d.proof && d.proof.base64) proofUrl = saveFile_(d.proof.base64, d.proof.mime, 'Kastice payment proofs', 'proof').getUrl();
  var ref = clean_(d.paymentRef, 60);
  var orderId = newOrderId_(tz);
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    append_('Orders', {
      orderId: orderId, createdAt: new Date(), name: name, phone: phone, email: email, fulfillment: d.fulfillment,
      scheduleDate: d.scheduleDate, scheduleTime: clean_(d.scheduleTime, 40), address: address, paymentMethod: d.paymentMethod,
      paymentRef: ref, proofUrl: proofUrl, paymentStatus: (proofUrl || ref) ? 'awaiting' : 'unpaid', status: 'pending',
      total: total, itemsJson: JSON.stringify(lines), notes: clean_(d.notes, 300), updatedAt: new Date()
    });
  } finally { lock.release(); }
  try {
    var admin = setting_('notifyEmail', '');
    if (admin) MailApp.sendEmail(admin, 'New Kastice order ' + orderId, name + ' placed an order totaling ₱' + total + '.');
    if (email) MailApp.sendEmail(email, 'We received your Kastice order ' + orderId,
      'Hi ' + name + ', thank you for your pre-order! Order ' + orderId + ' (₱' + total + ') was received. It stays pending until Kastice verifies your payment and confirms it.');
  } catch (e) { /* email is best effort */ }
  return { ok: true, orderId: orderId, total: total, status: 'pending' };
}

/* ---------- public: track order (needs Order ID + phone) ---------- */
function trackOrder_(d) {
  var phone = normPhone_(d.phone);
  if (phone.length < 10) throw new Error('Please enter the mobile number used for the order.');
  throttle_('track_' + phone, 10, 600);
  throttle_('g_track', 300, 3600);
  var o = readAll_('Orders').filter(function (r) { return r.orderId === String(d.orderId || '').trim().toUpperCase(); })[0];
  if (!o || normPhone_(o.phone) !== phone) throw new Error('We could not find an order with those details.');
  return { ok: true, orderId: o.orderId, status: o.status, paymentStatus: o.paymentStatus, fulfillment: o.fulfillment,
    scheduleDate: fmtDate_(o.scheduleDate), scheduleTime: o.scheduleTime, total: o.total, items: JSON.parse(o.itemsJson || '[]') };
}

/* ---------- public: messages (customer to owner) ---------- */
function sendMessage_(d) {
  var text = clean_(d.text, 800), threadId = String(d.threadId || '');
  if (!text) throw new Error('Please type a message.');
  if (!/^[a-f0-9-]{36}$/.test(threadId)) throw new Error('Invalid conversation.');
  throttle_('msg_' + threadId, 6, 60);
  throttle_('g_msg', 120, 3600);
  append_('Messages', { msgId: Utilities.getUuid(), threadId: threadId, createdAt: new Date(), sender: 'customer',
    name: clean_(d.name, 80), email: clean_(d.email, 120), orderId: clean_(d.orderId, 30), text: text, read: false });
  return { ok: true };
}
function getThread_(d) {
  var threadId = String(d.threadId || '');
  return { ok: true, adminOnline: isOnline_(), messages: readAll_('Messages').filter(function (m) { return m.threadId === threadId; })
    .map(function (m) { return { sender: m.sender, text: m.text, createdAt: m.createdAt }; }) };
}

/* ---------- admin ---------- */
function adminLogin_(d) {
  var cache = CacheService.getScriptCache();
  if (Number(cache.get('fails') || 0) >= 5) throw new Error('Too many attempts. Try again in 10 minutes.');
  var pw = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  if (!pw) throw new Error('Admin password is not set yet.');
  if (String(d.password || '') !== pw) { cache.put('fails', String(Number(cache.get('fails') || 0) + 1), 600); throw new Error('Incorrect password.'); }
  var t = Utilities.getUuid(); cache.put('tok_' + t, '1', 21600);
  return { ok: true, token: t };
}

var BUSTERS_ = ['adminSaveCategory', 'adminSaveProduct', 'adminDeleteProduct', 'adminDeleteCategory', 'adminReorder', 'adminRestore', 'adminSettings', 'adminContentPublish'];
function adminAction_(d) {
  try { return adminDo_(d); } finally { if (BUSTERS_.indexOf(d.action) >= 0) bust_(); }
}
function adminDo_(d) {
  switch (d.action) {
    case 'adminAll': {
      var ao = adminDo_({ action: 'adminOrders' }), ac = adminDo_({ action: 'adminCatalog' }), am = adminDo_({ action: 'adminMessages' }),
        as = adminDo_({ action: 'adminSettings' }), at = adminDo_({ action: 'adminTrash' });
      return { ok: true, orders: ao.orders, categories: ac.categories, products: ac.products, messages: am.messages, settings: as.settings, trash: at.items };
    }
    case 'adminHeartbeat': CacheService.getScriptCache().put('admin_seen', String(Date.now()), 150); return { ok: true };
    case 'adminOrders': return { ok: true, orders: readAll_('Orders').map(function (o) {
      o.items = JSON.parse(o.itemsJson || '[]'); o.scheduleDate = fmtDate_(o.scheduleDate); o.phone = fmtPhone_(o.phone); o.paymentRef = String(o.paymentRef); o.createdAt = fmtStamp_(o.createdAt); o.updatedAt = fmtStamp_(o.updatedAt); delete o._row; delete o.itemsJson; return o; }) };
    case 'adminUpdateOrder': {
      var o = findBy_('Orders', 'orderId', d.orderId); if (!o) throw new Error('Order not found');
      var patch = { updatedAt: new Date() };
      if (d.status) { if (ORDER_STATUS.indexOf(d.status) < 0) throw new Error('Bad status'); patch.status = d.status; }
      if (d.paymentStatus) { if (PAY_STATUS.indexOf(d.paymentStatus) < 0) throw new Error('Bad payment status'); patch.paymentStatus = d.paymentStatus; }
      updateRow_('Orders', o._row, patch);
      try {
        var statusChanged = d.status && d.status !== o.status, payVerified = d.paymentStatus === 'verified' && o.paymentStatus !== 'verified';
        if (o.email && (statusChanged || payVerified)) {
          var note = payVerified ? 'your payment for order ' + o.orderId + ' has been verified.' : 'your order ' + o.orderId + ' is now ' + d.status + '.';
          MailApp.sendEmail(o.email, 'Update on your Kastice order ' + o.orderId, 'Hi ' + o.name + ', ' + note + ' Thank you for ordering from Kastice!');
        }
      } catch (err) { /* email is best effort */ }
      return { ok: true };
    }
    case 'adminCatalog': return { ok: true, categories: readAll_('Categories').sort(bySort_), products: readAll_('Products').sort(bySort_) };
    case 'adminSaveCategory': {
      if (CAT_STATE.indexOf(d.state) < 0) throw new Error('Bad category state');
      var name = clean_(d.name, 60); if (!name) throw new Error('Category name is required');
      var c = d.id ? findBy_('Categories', 'id', d.id) : null;
      if (c) updateRow_('Categories', c._row, { name: name, state: d.state, sort: Number(d.sort) || c.sort });
      else append_('Categories', { id: 'c' + Date.now(), name: name, state: d.state, sort: Number(d.sort) || 99 });
      return { ok: true };
    }
    case 'adminSaveProduct': {
      var cat = findBy_('Categories', 'id', d.categoryId); if (!cat) throw new Error('Category not found');
      var pn = clean_(d.name, 80); if (!pn) throw new Error('Product name is required');
      var price = d.price === '' || d.price === null ? '' : Number(d.price);
      if (price !== '' && !(price >= 0)) throw new Error('Invalid price');
      var rec = { categoryId: d.categoryId, name: pn, description: clean_(d.description, 400), price: price,
        variations: clean_(d.variations, 200), available: isTrue_(d.available), imageUrl: clean_(d.imageUrl, 400), sort: Number(d.sort) || 99 };
      var p = d.id ? findBy_('Products', 'id', d.id) : null;
      if (p) updateRow_('Products', p._row, rec); else { rec.id = 'p' + Date.now(); append_('Products', rec); }
      return { ok: true };
    }
    case 'adminUploadImage': {
      var f = saveFile_(d.base64, d.mime, 'Kastice product images', 'img');
      f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      return { ok: true, url: 'https://drive.google.com/thumbnail?id=' + f.getId() + '&sz=w900' };
    }
    case 'adminDeleteProduct': {
      var dp = findBy_('Products', 'id', d.id); if (!dp) throw new Error('Product not found');
      var tp = toTrash_('product', dp.name, pick_('Products', dp));
      delRow_('Products', dp._row); return { ok: true, trashId: tp };
    }
    case 'adminDeleteCategory': {
      var dc = findBy_('Categories', 'id', d.id); if (!dc) throw new Error('Category not found');
      var plist = readAll_('Products').filter(function (r) { return r.categoryId === d.id; });
      var tc = toTrash_('category', dc.name, { category: pick_('Categories', dc), products: plist.map(function (r) { return pick_('Products', r); }) });
      plist.map(function (r) { return r._row; }).sort(function (a, b) { return b - a; }).forEach(function (r) { delRow_('Products', r); });
      delRow_('Categories', dc._row); return { ok: true, trashId: tc, removedProducts: plist.length };
    }
    case 'adminTrash': {
      ensureTrash_();
      var cutoff = Date.now() - 30 * 864e5, keep = [], purge = [];
      readAll_('Trash').forEach(function (r) { (new Date(r.deletedAt).getTime() < cutoff ? purge : keep).push(r); });
      purge.map(function (r) { return r._row; }).sort(function (a, b) { return b - a; }).forEach(function (r) { delRow_('Trash', r); });
      return { ok: true, items: keep.reverse().map(function (r) {
        var n = 0; try { var p = JSON.parse(r.payload); n = p.products ? p.products.length : 0; } catch (e) {}
        return { trashId: r.trashId, type: r.type, label: r.label, deletedAt: fmtStamp_(r.deletedAt), count: n };
      }) };
    }
    case 'adminRestore': {
      ensureTrash_();
      var tr = findBy_('Trash', 'trashId', d.trashId); if (!tr) throw new Error('That item is no longer in Recently deleted.');
      var pl = JSON.parse(tr.payload);
      if (tr.type === 'product') {
        if (!findBy_('Categories', 'id', pl.categoryId)) throw new Error('Its category was deleted. Restore the category first.');
        if (findBy_('Products', 'id', pl.id)) throw new Error('This product already exists.');
        append_('Products', pl);
      } else {
        if (findBy_('Categories', 'id', pl.category.id)) throw new Error('This category already exists.');
        append_('Categories', pl.category);
        var have = {}; readAll_('Products').forEach(function (r) { have[r.id] = 1; });
        pl.products.forEach(function (p) { if (!have[p.id]) append_('Products', p); });
      }
      delRow_('Trash', tr._row); return { ok: true };
    }
    case 'adminContent': return { ok: true, schema: contentSchema_(), defaults: contentDefaults_(), draft: contentEffective_('draft'), published: contentEffective_('published') };
    case 'adminContentSave': return contentSave_(d.changes);
    case 'adminContentPublish': return contentPublish_();
    case 'adminContentDiscard': return contentDiscard_();
    case 'adminContentReset': return contentReset_(d.keys);
    case 'adminReorder': {
      var tn = d.type === 'category' ? 'Categories' : 'Products';
      if (!Array.isArray(d.ids) || d.ids.length > 300) throw new Error('Bad order');
      var byId = {}; readAll_(tn).forEach(function (r) { byId[r.id] = r; });
      d.ids.forEach(function (id, i) { if (byId[id]) updateRow_(tn, byId[id]._row, { sort: i + 1 }); });
      return { ok: true };
    }
    case 'adminSettings': {
      if (d.values) Object.keys(d.values).forEach(function (k) { if (ADMIN_KEYS.indexOf(k) >= 0) setSetting_(k, clean_(d.values[k], 600)); });
      var out = {}; ADMIN_KEYS.forEach(function (k) { out[k] = settingOut_(k); }); return { ok: true, settings: out };
    }
    case 'adminMessages': return { ok: true, messages: readAll_('Messages').map(function (m) { delete m._row; m.createdAt = fmtStamp_(m.createdAt); return m; }) };
    case 'adminReply': {
      var th = readAll_('Messages').filter(function (m) { return m.threadId === d.threadId; });
      if (!th.length) throw new Error('Conversation not found');
      var text = clean_(d.text, 800); if (!text) throw new Error('Please type a reply.');
      append_('Messages', { msgId: Utilities.getUuid(), threadId: d.threadId, createdAt: new Date(), sender: 'admin',
        name: 'Kastice', email: '', orderId: th[0].orderId, text: text, read: true });
      th.forEach(function (m) { if (m.sender === 'customer' && !isTrue_(m.read)) updateRow_('Messages', m._row, { read: true }); });
      return { ok: true };
    }
  }
  throw new Error('Unknown admin action');
}


/* ==========================================================================
   WEBSITE EDITOR (content management)
   All editable website content is described ONCE here (contentSchema_). The admin builds its
   editor forms from this description, and the storefront applies the published values.
   Storage: sheet "Content" with columns key | draft | published | updatedAt.
   Draft: '' = unchanged, 'null' = reset to default, otherwise a JSON value.
   Published: '' = default, otherwise a JSON value.
   ========================================================================== */
var LEGACY_ = { 'about.hero.title': 'heroTitle', 'about.hero.intro': 'heroIntro', 'about.story.text': 'aboutStory', 'about.philosophy.text': 'aboutPhilosophy',
  'about.photos.photo1': 'aboutPhoto1', 'about.photos.photo2': 'aboutPhoto2', 'about.photos.photo3': 'aboutPhoto3' };

function contentSchema_() {
  var T = 'text', A = 'textarea', L = 'link', I = 'image', B = 'toggle', LST = 'list';
  var f = function (key, label, type, def, help, extra) { var o = { key: key, label: label, type: type, def: def, help: help || '' }; for (var k in (extra || {})) o[k] = extra[k]; return o; };
  var sec = function (id, title, help, fields, toggle, toggleDef) { var o = { id: id, title: title, help: help, fields: fields }; if (toggle) { o.toggle = 'sec.' + id + '.on'; o.toggleDef = toggleDef !== false; } return o; };
  return { groups: [
    { id: 'global', title: 'Site-wide', page: 'about', sections: [
      sec('announce', 'Announcement bar', 'A slim message across the top of every page. Good for promos, holiday hours or notices. Turn it off when you do not need it.', [
        f('announce.text', 'Message', T, '', 'Keep it to one short line.', { max: 140 }),
        f('announce.linkLabel', 'Link text (optional)', T, '', 'For example: See the menu', { max: 40 }),
        f('announce.link', 'Link destination', L, '', 'Where the link goes.') ], true, false),
      sec('nav', 'Navigation labels', 'The words in the top navigation bar and cart button.', [
        f('nav.about', 'First tab', T, 'About', '', { max: 20 }), f('nav.menu', 'Second tab', T, 'Menu', '', { max: 20 }),
        f('nav.contact', 'Third tab', T, 'Contact', '', { max: 20 }), f('nav.cart', 'Cart button', T, 'Cart', '', { max: 20 }) ]),
      sec('footer', 'Footer', 'The line at the very bottom of every page.', [ f('footer.tagline', 'Footer text', T, '© KASTICE · Homemade, baked at home', '', { max: 120 }) ]),
      sec('chat', 'Chat greeting', 'The first message customers see when they open Kastice Concierge. The chat answers are still automatic.', [
        f('chat.greeting', 'Greeting', A, 'Hello, lovely! ♡ Welcome to Kastice! How can I help you today?', '', { max: 240 }) ])
    ] },
    { id: 'about', title: 'About page', page: 'about', order: 'order.about', orderDef: ['story', 'philosophy', 'photos', 'hello'], sections: [
      sec('hero', 'Hero (top of the page)', 'The first thing visitors see: headline, intro, two buttons and an optional photo.', [
        f('about.hero.title', 'Headline', T, 'Homemade, baked with care', '', { max: 80 }),
        f('about.hero.intro', 'Intro paragraph', A, 'Kastice is a small home-based baking project, made from a love of baking and sharing homemade treats. Browse the menu and pre-order your favorites.', '', { max: 400 }),
        f('about.hero.btn1.on', 'Show the first button', B, true, ''), f('about.hero.btn1.label', 'First button text', T, 'Explore Our Menu', '', { max: 30 }), f('about.hero.btn1.link', 'First button destination', L, '#menu', ''),
        f('about.hero.btn2.on', 'Show the second button', B, true, ''), f('about.hero.btn2.label', 'Second button text', T, 'Contact', '', { max: 30 }), f('about.hero.btn2.link', 'Second button destination', L, '#contact', ''),
        f('about.hero.image', 'Hero photo (optional)', I, '', 'Replaces the Kastice logo panel. Recommended: portrait photo, about 1000 × 1200 px, JPG or PNG, under 3 MB.') ]),
      sec('story', 'Our story', 'A short story about Kastice.', [
        f('about.story.title', 'Title', T, 'Our story', '', { max: 60 }),
        f('about.story.text', 'Text', A, 'Kastice is a small, student-led baking project that grew out of a love for baking and sharing homemade treats with others.', '', { max: 700 }) ], true),
      sec('philosophy', 'Our philosophy', 'What makes your baking special, plus up to four short tags.', [
        f('about.philosophy.title', 'Title', T, 'Our philosophy', '', { max: 60 }),
        f('about.philosophy.text', 'Text', A, 'Everything is homemade and baked to order, then shared with care.', '', { max: 700 }),
        f('about.philosophy.tag1', 'Tag 1', T, 'Homemade', 'Leave a tag empty to hide it.', { max: 40 }), f('about.philosophy.tag2', 'Tag 2', T, 'Pre-order only', '', { max: 40 }),
        f('about.philosophy.tag3', 'Tag 3', T, '1 to 5 day processing', '', { max: 40 }), f('about.philosophy.tag4', 'Tag 4', T, 'GCash and bank transfer', '', { max: 40 }) ], true),
      sec('photos', 'Photo gallery', 'Three photos of your treats. Recommended: portrait photos, about 800 × 1067 px, JPG or PNG, under 3 MB each.', [
        f('about.photos.title', 'Title', T, 'Fresh from the home kitchen', '', { max: 60 }),
        f('about.photos.photo1', 'Photo 1', I, '', ''), f('about.photos.photo2', 'Photo 2', I, '', ''), f('about.photos.photo3', 'Photo 3', I, '', '') ], true),
      sec('hello', 'Say hello', 'A friendly closing block that points to the Contact page.', [
        f('about.hello.title', 'Title', T, 'Say hello', '', { max: 60 }),
        f('about.hello.text', 'Text', A, 'Questions, or just want to say hi? Head to the Contact page.', '', { max: 300 }),
        f('about.hello.btn', 'Button text', T, 'Contact us', '', { max: 30 }) ], true)
    ] },
    { id: 'menu', title: 'Menu page', page: 'menu', sections: [
      sec('menuhead', 'Page heading', 'The title and intro above your menu. The ₱500 minimum is always enforced by the system, whatever this text says.', [
        f('menu.header.title', 'Title', T, 'Our menu', '', { max: 60 }),
        f('menu.header.lead', 'Intro text', A, 'Everything is homemade and baked to order. The minimum order is ₱500, and orders are processed in 1 to 5 days.', '', { max: 300 }) ])
    ] },
    { id: 'contact', title: 'Contact page', page: 'contact', order: 'order.contact', orderDef: ['info', 'social', 'track', 'howto', 'policy', 'faq'], sections: [
      sec('contacthead', 'Page heading', 'The title and intro at the top of the Contact page.', [
        f('contact.header.title', 'Title', T, 'Contact', '', { max: 60 }),
        f('contact.header.lead', 'Intro text', A, 'Questions about an order or the menu? Send a message and Kastice will get back to you as soon as possible.', '', { max: 300 }) ]),
      sec('info', 'Contact details', 'Labels for the contact block. The phone number and email themselves come from Settings.', [
        f('contact.info.phoneLabel', 'Phone label', T, 'Phone', '', { max: 30 }), f('contact.info.emailLabel', 'Email label', T, 'Email', '', { max: 30 }),
        f('contact.info.pickupLabel', 'Pickup label', T, 'Pickup', '', { max: 30 }),
        f('contact.info.pickupText', 'Pickup text', A, 'Pickup details are arranged with you after you place an order.', '', { max: 300 }) ], true),
      sec('social', 'Social links', 'Shows your Instagram and Facebook buttons. The links themselves come from Settings.', [], true),
      sec('track', 'Order tracking', 'The box where customers look up their order.', [ f('contact.track.title', 'Title', T, 'Track your order', '', { max: 60 }) ], true),
      sec('howto', 'How to order', 'Simple steps that explain how ordering works. Add, remove or reorder steps.', [
        f('contact.howto.title', 'Title', T, 'How to order', '', { max: 60 }),
        f('contact.howto.items', 'Steps', LST, [
          { title: 'Pick your treats', text: 'Add items from the menu to your cart.' }, { title: 'Reach ₱500', text: 'Your cart needs at least ₱500 to check out.' },
          { title: 'Pay and send proof', text: 'Pay by GCash or bank transfer, then upload your proof of payment.' }, { title: 'Pickup or delivery', text: 'Kastice confirms your order once payment is verified.' } ], '',
          { max: 6, itemLabel: 'step', itemFields: [ { k: 'title', label: 'Step title', type: 'text', max: 60 }, { k: 'text', label: 'Description', type: 'textarea', max: 200 } ] }) ], true),
      sec('policy', 'Pre-orders, pickup and delivery', 'Short notes about how orders are handled.', [
        f('contact.policy.title', 'Title', T, 'Pre-orders, pickup and delivery', '', { max: 80 }),
        f('contact.policy.items', 'Notes', LST, [
          { title: 'Pre-orders', text: 'Everything is baked to order and processed in 1 to 5 days.' }, { title: 'Minimum order', text: '₱500 worth of available products per order.' },
          { title: 'Pickup and delivery', text: 'Choose your preferred date at checkout. Pickup or delivery details are arranged with you directly after you order.' } ], '',
          { max: 6, itemLabel: 'note', itemFields: [ { k: 'title', label: 'Heading', type: 'text', max: 60 }, { k: 'text', label: 'Text', type: 'textarea', max: 300 } ] }) ], true),
      sec('faq', 'Questions (FAQ)', 'Common questions and answers. Add, remove or reorder them.', [
        f('contact.faq.title', 'Title', T, 'Questions', '', { max: 60 }),
        f('contact.faq.items', 'Questions and answers', LST, [
          { q: 'What is the minimum order?', a: '₱500 in available products. The cart shows how much more you need.' }, { q: 'How long does an order take?', a: 'Estimated processing time is 1 to 5 days.' },
          { q: 'How do I pay?', a: 'GCash or bank transfer. You will upload your proof of payment, and Kastice verifies it before confirming.' },
          { q: 'Can I change my order?', a: 'Get in touch as soon as possible and Kastice will check what can still be changed.' },
          { q: 'When will Pasta be available?', a: 'Pasta is coming soon. You can see it on the menu, but it cannot be ordered yet.' } ], '',
          { max: 12, itemLabel: 'question', itemFields: [ { k: 'q', label: 'Question', type: 'text', max: 160 }, { k: 'a', label: 'Answer', type: 'textarea', max: 600 } ] }) ], true)
    ] }
  ] };
}

/** Flat lookup of every editable key: { key: { type, def, ... } } including section switches and section order. */
function contentFlat_() {
  if (MEMO_.__flat) return MEMO_.__flat;
  var flat = {};
  contentSchema_().groups.forEach(function (g) {
    if (g.order) flat[g.order] = { key: g.order, type: 'order', def: g.orderDef.slice(), ids: g.orderDef.slice() };
    g.sections.forEach(function (s) {
      if (s.toggle) flat[s.toggle] = { key: s.toggle, type: 'toggle', def: s.toggleDef };
      s.fields.forEach(function (fl) { flat[fl.key] = fl; });
    });
  });
  return (MEMO_.__flat = flat);
}
function contentDefaults_() {
  var flat = contentFlat_(), d = {};
  Object.keys(flat).forEach(function (k) {
    d[k] = flat[k].def;
    if (LEGACY_[k]) { var lv = String(setting_(LEGACY_[k], '') || ''); if (lv) d[k] = lv; }   // carry over wording saved in Settings before the editor existed
  });
  return d;
}
function ensureContent_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName('Content')) {
    var s = ss.insertSheet('Content');
    s.getRange(1, 1, 1, SCHEMA.Content.length).setValues([SCHEMA.Content]).setFontWeight('bold'); s.setFrozenRows(1);
  }
}
function contentRows_() {
  ensureContent_();
  var map = {};
  readAll_('Content').forEach(function (r) { map[r.key] = { draft: String(r.draft || ''), published: String(r.published || '') }; });
  return map;
}
function contentParse_(s) { if (s === '') return undefined; try { return JSON.parse(s); } catch (e) { return undefined; } }
/** which = 'published' (what visitors see) or 'draft' (what the editor shows). Always a complete key -> value map. */
function contentEffective_(which) {
  var d = contentDefaults_(), rows = contentRows_(), out = {};
  Object.keys(d).forEach(function (k) {
    var r = rows[k], v;
    if (which === 'draft' && r && r.draft !== '') { v = r.draft === 'null' ? null : contentParse_(r.draft); }
    else if (r && r.published !== '') { v = contentParse_(r.published); }
    out[k] = (v === undefined || v === null) ? d[k] : v;
  });
  return out;
}
var LINK_RE_ = /^(#(about|menu|contact)|cart|https:\/\/[^\s<>"']{3,300}|tel:[+0-9 ()-]{3,30}|mailto:[^\s@<>"']+@[^\s@<>"']+\.[^\s@<>"']+)$/;
function contentCheck_(f, v) {
  switch (f.type) {
    case 'text': case 'textarea': {
      if (typeof v !== 'string') throw new Error(f.label + ' must be text.');
      var max = f.max || (f.type === 'text' ? 160 : 800);
      if (v.length > max) throw new Error(f.label + ' is too long (max ' + max + ' characters).');
      return v.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, ' ').trim();
    }
    case 'toggle': if (typeof v !== 'boolean') throw new Error('Invalid switch value.'); return v;
    case 'link': if (typeof v !== 'string') throw new Error('Invalid link.'); v = v.trim(); if (v !== '' && !LINK_RE_.test(v)) throw new Error('That link is not valid. Use a page, a web address starting with https://, tel: or mailto:.'); return v;
    case 'image': if (typeof v !== 'string') throw new Error('Invalid image.'); v = v.trim(); if (v !== '' && !/^https:\/\/[^\s<>"']{3,400}$/.test(v)) throw new Error('The image must be an https link or an uploaded photo.'); return v;
    case 'order': {
      if (!Array.isArray(v) || v.length !== f.ids.length) throw new Error('Invalid section order.');
      var seen = {}; v.forEach(function (id) { if (f.ids.indexOf(id) < 0 || seen[id]) throw new Error('Invalid section order.'); seen[id] = 1; }); return v;
    }
    case 'list': {
      if (!Array.isArray(v) || v.length > (f.max || 12)) throw new Error(f.label + ' has too many items (max ' + (f.max || 12) + ').');
      return v.map(function (it) {
        var o = {}; f.itemFields.forEach(function (sf) { o[sf.k] = contentCheck_({ type: sf.type, label: sf.label, max: sf.max }, String((it && it[sf.k]) == null ? '' : it[sf.k])); }); return o;
      });
    }
  }
  throw new Error('Unknown field type.');
}
/** Reads the whole (small) Content sheet, lets `mutate` edit it, writes it back in one go. */
function contentWrite_(mutate) {
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    ensureContent_();
    var s = sh_('Content'), v = s.getDataRange().getValues(); v.shift();
    var map = {}; v.forEach(function (r) { map[r[0]] = { draft: String(r[1] || ''), published: String(r[2] || ''), at: String(r[3] || '') }; });
    mutate(map);
    var keys = Object.keys(map).sort(), stamp = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
    var out = keys.map(function (k) { return [k, map[k].draft, map[k].published, map[k].at || stamp]; });
    var area = s.getRange(2, 1, Math.max(1, s.getMaxRows() - 1), 4); area.clearContent();
    if (out.length) s.getRange(2, 1, out.length, 4).setNumberFormat('@').setValues(out);
    delete MEMO_['Content'];
  } finally { lock.release(); }
}
function contentSave_(changes) {
  if (!changes || typeof changes !== 'object') throw new Error('Nothing to save.');
  var flat = contentFlat_(), defs = contentDefaults_(), clean = {};
  Object.keys(changes).forEach(function (k) {
    if (!flat[k]) throw new Error('Unknown setting: ' + k);
    clean[k] = changes[k] === null ? null : contentCheck_(flat[k], changes[k]);
  });
  contentWrite_(function (map) {
    Object.keys(clean).forEach(function (k) {
      var e = map[k] || (map[k] = { draft: '', published: '', at: '' });
      e.draft = clean[k] === null ? 'null' : JSON.stringify(clean[k]);
      e.at = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
    });
  });
  return { ok: true };
}
function contentPublish_() {
  var n = 0;
  contentWrite_(function (map) {
    Object.keys(map).forEach(function (k) {
      var e = map[k]; if (e.draft === '') return;
      e.published = e.draft === 'null' ? '' : e.draft; e.draft = ''; n++;
      e.at = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
    });
  });
  return { ok: true, published: n };
}
function contentDiscard_() { contentWrite_(function (map) { Object.keys(map).forEach(function (k) { map[k].draft = ''; }); }); return { ok: true }; }
function contentReset_(keys) {
  var flat = contentFlat_(); if (!Array.isArray(keys) || keys.length > 60) throw new Error('Nothing to reset.');
  keys.forEach(function (k) { if (!flat[k]) throw new Error('Unknown setting: ' + k); });
  contentWrite_(function (map) { keys.forEach(function (k) { var e = map[k] || (map[k] = { draft: '', published: '', at: '' }); e.draft = 'null'; }); });
  return { ok: true };
}

/* ---------- helpers ---------- */
function pick_(n, row) { var o = {}; SCHEMA[n].forEach(function (k) { o[k] = row[k]; }); return o; }
function ensureTrash_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName('Trash')) {
    var s = ss.insertSheet('Trash');
    s.getRange(1, 1, 1, SCHEMA.Trash.length).setValues([SCHEMA.Trash]).setFontWeight('bold'); s.setFrozenRows(1);
  }
}
function toTrash_(type, label, payload) {
  ensureTrash_(); var id = Utilities.getUuid();
  append_('Trash', { trashId: id, type: type, deletedAt: new Date(), label: label, payload: JSON.stringify(payload) });
  return id;
}
function sh_(n) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(n); }
var MEMO_ = {};  // raw sheet values, valid only for the current request (globals reset on every request)
function readAll_(n) {
  var v = (MEMO_[n] || (MEMO_[n] = sh_(n).getDataRange().getValues())).slice(), h = v.shift();
  return v.map(function (r, i) { var o = { _row: i + 2 }; h.forEach(function (k, j) { o[k] = r[j]; }); return o; });
}
function delRow_(n, row) { sh_(n).deleteRow(row); delete MEMO_[n]; }
function findBy_(n, col, val) { return readAll_(n).filter(function (r) { return String(r[col]) === String(val); })[0]; }
function safe_(v) { return (typeof v === 'string' && /^[=+\-@]/.test(v)) ? "'" + v : v; }
/* Columns that must stay plain text so Sheets never turns them into numbers or dates
   (phone numbers and references keep their leading zeros, dates stay YYYY-MM-DD). */
var TEXT_COLS = { Orders: ['orderId', 'phone', 'scheduleDate', 'scheduleTime', 'paymentRef'], Messages: ['orderId'], Settings: ['value'], Products: ['variations'], Content: ['key', 'draft', 'published', 'updatedAt'] };
function isText_(n, k) { return (TEXT_COLS[n] || []).indexOf(k) >= 0; }
function cellVal_(n, k, v) { v = v === undefined ? '' : v; return isText_(n, k) ? v : safe_(v); }
function append_(n, o) {
  var s = sh_(n), next = s.getLastRow() + 1;
  SCHEMA[n].forEach(function (k, i) { if (isText_(n, k)) s.getRange(next, i + 1).setNumberFormat('@'); });
  s.appendRow(SCHEMA[n].map(function (k) { return cellVal_(n, k, o[k]); }));
  delete MEMO_[n];
}
function updateRow_(n, row, patch) {
  var s = sh_(n);
  Object.keys(patch).forEach(function (k) {
    var c = SCHEMA[n].indexOf(k); if (c < 0) return;
    var cell = s.getRange(row, c + 1);
    if (isText_(n, k)) cell.setNumberFormat('@');
    cell.setValue(cellVal_(n, k, patch[k]));
  });
  delete MEMO_[n];
}
/** Run from setup(): makes the text columns plain text for existing and future rows. */
function fixFormats_() {
  Object.keys(TEXT_COLS).forEach(function (n) {
    var s = sh_(n); if (!s) return;
    TEXT_COLS[n].forEach(function (k) { var c = SCHEMA[n].indexOf(k); if (c >= 0) s.getRange(2, c + 1, Math.max(1, s.getMaxRows() - 1), 1).setNumberFormat('@'); });
  });
}
function normPhone_(p) { return String(p || '').replace(/\D/g, '').slice(-10); }
function fmtPhone_(v) { var s = String(v == null ? '' : v).replace(/\D/g, ''); return (s.length === 10 && s.charAt(0) === '9') ? '0' + s : String(v == null ? '' : v); }
function settingOut_(k) { var v = setting_(k, ''); return (typeof v === 'number' && (k === 'gcashNumber' || k === 'contactPhone')) ? fmtPhone_(v) : v; }
function setting_(k, def) { var r = findBy_('Settings', 'key', k); return r && r.value !== '' ? r.value : def; }
function setSetting_(k, v) { var r = findBy_('Settings', 'key', k); if (r) updateRow_('Settings', r._row, { value: v }); else append_('Settings', { key: k, value: v }); }
function publicSettings_() { var o = {}; PUBLIC_KEYS.forEach(function (k) { o[k] = settingOut_(k); }); return o; }
function minOrder_() { var m = Number(setting_('minOrder', 500)); return m > 0 ? m : 500; }
function isOnline_() { return !!CacheService.getScriptCache().get('admin_seen'); }
function isTrue_(v) { return v === true || String(v).toUpperCase() === 'TRUE'; }
function bySort_(a, b) { return Number(a.sort) - Number(b.sort); }
function clean_(v, max) { return String(v === undefined || v === null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max); }
function fmtDate_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v); }
function fmtStamp_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm:ss') : String(v); }
function newOrderId_(tz) { return 'KS-' + Utilities.formatDate(new Date(), tz, 'yyMMdd') + '-' + (Math.random().toString(36) + '0000').slice(2, 6).toUpperCase(); }
function throttle_(key, max, secs) {
  var c = CacheService.getScriptCache(), n = Number(c.get(key) || 0);
  if (n >= max) throw new Error('Too many requests. Please wait a moment and try again.');
  c.put(key, String(n + 1), secs);
}
function saveFile_(b64, mime, folder, prefix) {
  if (['image/jpeg', 'image/png', 'image/webp'].indexOf(mime) < 0) throw new Error('Please upload a JPG, PNG or WebP image.');
  var bytes = Utilities.base64Decode(b64);
  if (bytes.length > 3 * 1024 * 1024) throw new Error('Image is too large (3 MB max).');
  var it = DriveApp.getFoldersByName(folder), f = it.hasNext() ? it.next() : DriveApp.createFolder(folder);
  return f.createFile(Utilities.newBlob(bytes, mime, prefix + '-' + Date.now()));
}
