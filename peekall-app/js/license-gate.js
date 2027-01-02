/* PeekAll web (public build) — first-time license activation gate.
 *
 * - Loaded synchronously in <head> BEFORE the app paints. If this device was already
 *   activated, the gate is never shown (the app works 100% offline, no network call).
 * - Otherwise one input appears: [Paste License Key] + [Activate].
 * - One license = up to 2 devices (MAX_DEVICES). Activation checks Gumroad's license
 *   verify API in two steps:
 *     1) increment_uses_count=false — read the current "uses" count and confirm the
 *        purchase is not refunded / chargebacked / disputed.
 *     2) only when uses < 2 — increment_uses_count=true to spend one device slot.
 *   When uses >= 2 we stop here (no increment) and tell the buyer kindly.
 * - On success the key is stored in localStorage and the gate never asks again, so
 *   simply reopening the app on the same browser uses no extra slot.
 *   Documents are never uploaded — the file never leaves the device.
 */
(function () {
  'use strict';

  var PRODUCT_ID = 'GWLm0wd04ivhCmqBmpI6sw=='; /* PeekAll — Gumroad product ID (license key block) */
  var VERIFY_URL = 'https://api.gumroad.com/v2/licenses/verify';
  var STORE_KEY = 'peekall_license_v1';
  var MAX_DEVICES = 2; /* one license = up to 2 devices (e.g. phone + tablet/PC) */
  var KEY_RE = /^[A-Z0-9]{8}-[A-Z0-9]{8}-[A-Z0-9]{8}-[A-Z0-9]{8}$/;

  function readLicense() {
    try {
      var raw = localStorage.getItem(STORE_KEY);
      if (!raw) return null;
      var o = JSON.parse(raw);
      if (o && typeof o.key === 'string' && o.productId === PRODUCT_ID) return o;
    } catch (e) { /* noop */ }
    return null;
  }

  function storeLicense(key, purchase) {
    try {
      localStorage.setItem(STORE_KEY, JSON.stringify({
        key: key,
        productId: PRODUCT_ID,
        email: (purchase && purchase.email) || '',
        activatedAt: new Date().toISOString()
      }));
      return true;
    } catch (e) { return false; }
  }

  function normalizeKey(raw) {
    var v = String(raw || '').replace(/\s+/g, '').toUpperCase();
    if (/^[A-Z0-9]{32}$/.test(v)) {
      v = v.slice(0, 8) + '-' + v.slice(8, 16) + '-' + v.slice(16, 24) + '-' + v.slice(24, 32);
    }
    return v;
  }

  var root = document.documentElement;
  var already = readLicense();
  if (already) {
    root.classList.remove('peekall-checking');
    return;
  }

  var GATE_HTML = '' +
    '<div class="pk-gate-card" role="dialog" aria-modal="true" aria-labelledby="pkGateTitle">' +
      '<div class="pk-gate-brand">' +
        '<img class="pk-gate-icon" src="icons/icon-192.png" alt="">' +
        '<div><div class="pk-gate-name">PeekAll</div><div class="pk-gate-tag">Offline document viewer</div></div>' +
      '</div>' +
      '<h1 id="pkGateTitle">Activate PeekAll</h1>' +
      '<p class="pk-gate-lead">Paste the <b>License Key</b> from your Gumroad receipt. This is a one-time check — after activation PeekAll opens <b>100% offline</b> and never asks again.</p>' +
      '<p class="pk-gate-benefit"><span class="pk-gate-benefit-ic" aria-hidden="true">✓</span><span>Use on <b>up to 2 devices</b> with 1 license (e.g. phone + tablet/PC)</span></p>' +
      '<label class="pk-gate-label" for="pkKeyInput">LICENSE KEY</label>' +
      '<div class="pk-gate-row">' +
        '<input id="pkKeyInput" class="pk-gate-input" type="text" inputmode="text" autocomplete="off" autocapitalize="characters" spellcheck="false" placeholder="XXXXXXXX-XXXXXXXX-XXXXXXXX-XXXXXXXX" aria-describedby="pkGateMsg">' +
        '<button id="pkActivateBtn" class="pk-gate-btn" type="button">Activate</button>' +
      '</div>' +
      '<p id="pkGateMsg" class="pk-gate-msg" role="status" aria-live="polite"></p>' +
      '<details class="pk-gate-help">' +
        '<summary>Where do I find my License Key?</summary>' +
        '<ol>' +
          '<li>Open your <b>Gumroad receipt email</b> — the key is in the <b>License Key</b> section (it looks like <b>XXXXXXXX-XXXXXXXX-XXXXXXXX-XXXXXXXX</b>).</li>' +
          '<li>Or open your <b>Gumroad Library → PeekAll</b> — the key is on the download page.</li>' +
          '<li>Lost the email? Enter the email you used at checkout at <a href="https://gumroad.com/license-key-lookup" target="_blank" rel="noopener">gumroad.com/license-key-lookup</a> and Gumroad will email your receipt with the key.</li>' +
        '</ol>' +
      '</details>' +
      '<p class="pk-gate-foot">One license works on <b>up to 2 devices</b>. Clearing browser data or using a new device counts as a new activation — if you need help, just reply to your Gumroad receipt.<br>Using the Android app? The included <b>PeekAll_v3.7.0_Offline_Android.apk</b> needs no license key — just install it and open your documents.</p>' +
    '</div>';

  function mountGate() {
    if (document.getElementById('pkGate')) return;
    var wrap = document.createElement('div');
    wrap.id = 'pkGate';
    wrap.className = 'pk-gate';
    wrap.innerHTML = GATE_HTML;
    document.body.appendChild(wrap);

    var input = document.getElementById('pkKeyInput');
    var btn = document.getElementById('pkActivateBtn');
    var msgEl = document.getElementById('pkGateMsg');

    function msg(text, kind) {
      msgEl.textContent = text || '';
      msgEl.className = 'pk-gate-msg' + (kind ? ' ' + kind : '');
    }

    function setBusy(busy) {
      btn.disabled = busy;
      input.disabled = busy;
      btn.textContent = busy ? 'Activating…' : 'Activate';
    }

    function unlock() {
      root.classList.remove('peekall-checking');
      try { wrap.remove(); } catch (e) { /* noop */ }
      try { window.dispatchEvent(new Event('resize')); } catch (e) { /* noop */ }
    }

    function activate() {
      var key = normalizeKey(input.value);
      if (!key) {
        msg('Please paste your License Key first.', 'err');
        try { input.focus(); } catch (e) { /* noop */ }
        return;
      }
      if (!KEY_RE.test(key)) {
        msg('That doesn’t look like a full license key yet. A key has 32 letters and digits in 4 groups, for example 6F0E4C97-B72A4E69-A11BF6C4-AF6517E7. Copy the whole key from your Gumroad receipt.', 'err');
        return;
      }
      setBusy(true);
      msg('Checking your license…', 'info');

      function postVerify(increment) {
        var body = new URLSearchParams();
        body.set('product_id', PRODUCT_ID);
        body.set('license_key', key);
        body.set('increment_uses_count', increment ? 'true' : 'false');
        return fetch(VERIFY_URL, {
          method: 'POST',
          headers: { 'Content-Type': 'application/x-www-form-urlencoded', 'Accept': 'application/json' },
          body: body.toString()
        }).then(function (res) {
          return res.json().catch(function () { return null; }).then(function (data) {
            return { res: res, data: data };
          });
        });
      }

      function toCount(v) {
        var n = typeof v === 'number' ? v : parseInt(v, 10);
        return isNaN(n) ? null : n;
      }

      function failMessage(r) {
        var res = r.res, data = r.data;
        if (res.status === 404 || (data && data.success === false)) {
          msg('That license key doesn’t match this product. Please copy the whole key again from your Gumroad receipt — or use gumroad.com/license-key-lookup to have your receipt emailed to you.', 'err');
        } else if (res.status === 429) {
          msg('Too many attempts right now. Please wait a minute and tap Activate again.', 'err');
        } else {
          msg('The license server answered ' + res.status + '. Please try again in a moment.', 'err');
        }
      }

      function inactivePurchase(p) {
        if (p && (p.refunded || p.chargebacked || p.disputed)) {
          msg('This purchase was refunded, so the license is no longer active. Please buy PeekAll again or reply to your Gumroad receipt if you think this is a mistake.', 'err');
          return true;
        }
        return false;
      }

      function maxDevicesReached() {
        msg('This license key has already been activated on 2 devices (maximum reached). Please contact support if you replaced a device. (Just reply to your Gumroad receipt and we’ll reset it for you.)', 'err');
      }

      /* Step 1 — read-only check: is this key valid, active, and below the 2-device limit? */
      postVerify(false).then(function (r) {
        var res = r.res, data = r.data;
        if (!(res.ok && data && data.success)) { failMessage(r); return; }
        var p = data.purchase || {};
        if (inactivePurchase(p)) return;
        var used = toCount(data.uses);
        if (used !== null && used >= MAX_DEVICES) { maxDevicesReached(); return; }

        /* Step 2 — uses < 2: spend one device slot on this device */
        return postVerify(true).then(function (r2) {
          var res2 = r2.res, data2 = r2.data;
          if (!(res2.ok && data2 && data2.success)) { failMessage(r2); return; }
          var p2 = data2.purchase || {};
          if (inactivePurchase(p2)) return;
          var nowUsed = toCount(data2.uses);
          if (nowUsed !== null && nowUsed > MAX_DEVICES) { maxDevicesReached(); return; }
          var saved = storeLicense(key, p2);
          var deviceLabel = (nowUsed !== null && nowUsed > 0) ? (' (device ' + nowUsed + ' of ' + MAX_DEVICES + ')') : '';
          if (saved) {
            msg('✓ Activated on this device' + deviceLabel + '! Opening PeekAll…', 'ok');
          } else {
            /* storage blocked (private mode): still let this session through */
            msg('✓ Activated for this session' + deviceLabel + '. (Your browser blocked local storage, so you may need to paste the key again next time.)', 'ok');
          }
          setTimeout(unlock, 650);
        });
      }).catch(function () {
        msg('Couldn’t reach the license server. Please check your internet connection and tap Activate again. (Internet is only needed for this first activation.)', 'err');
      }).then(function () {
        setBusy(false);
      });
    }

    btn.addEventListener('click', activate);
    input.addEventListener('keydown', function (e) {
      if (e.key === 'Enter') { e.preventDefault(); activate(); }
    });
    try { input.focus(); } catch (e) { /* noop */ }
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', mountGate);
  } else {
    mountGate();
  }
})();
