// 共用：呼叫後端、登入狀態、小工具
(function () {
  var CFG = window.LOTTERY_CONFIG || {};
  var API = CFG.API_URL;

  function api(action, data, opt) {
    var body = Object.assign({ action: action }, data || {});
    var tok = opt && opt.noToken ? null : Auth.token();
    if (tok && !body.token) body.token = tok;
    // 用 text/plain 送出，避免瀏覽器先送 CORS 預檢（Apps Script 不支援）
    return fetch(API, { method: 'POST', body: JSON.stringify(body), redirect: 'follow' })
      .then(function (r) { return r.json(); })
      .then(function (r) {
        if (!r.ok) {
          var e = new Error(r.error || '發生錯誤');
          if (/登入已過期/.test(r.error)) { Auth.clear(); e.expired = true; }
          throw e;
        }
        return r.data;
      });
  }

  var Auth = {
    key: 'lottery.token.' + (location.pathname.split('/').pop() || 'index'),
    token: function () { try { return localStorage.getItem(Auth.key); } catch (e) { return null; } },
    set: function (t) { try { localStorage.setItem(Auth.key, t); } catch (e) { } },
    clear: function () { try { localStorage.removeItem(Auth.key); } catch (e) { } }
  };

  function qs(name) { return new URLSearchParams(location.search).get(name); }
  function $(sel, root) { return (root || document).querySelector(sel); }
  function $$(sel, root) { return Array.prototype.slice.call((root || document).querySelectorAll(sel)); }
  function el(tag, attrs, children) {
    var e = document.createElement(tag);
    Object.keys(attrs || {}).forEach(function (k) {
      if (k === 'class') e.className = attrs[k];
      else if (k === 'text') e.textContent = attrs[k];
      else if (k.slice(0, 2) === 'on') e.addEventListener(k.slice(2), attrs[k]);
      else if (attrs[k] !== false && attrs[k] != null) e.setAttribute(k, attrs[k]);
    });
    (children || []).forEach(function (c) { if (c != null) e.append(c.nodeType ? c : document.createTextNode(String(c))); });
    return e;
  }
  function toast(msg, type) {
    var t = $('#toast') || document.body.appendChild(el('div', { id: 'toast' }));
    t.textContent = msg; t.className = 'show ' + (type || '');
    clearTimeout(toast._t); toast._t = setTimeout(function () { t.className = ''; }, type === 'error' ? 5000 : 2600);
  }
  function fmtTime(iso) {
    if (!iso) return '';
    var d = new Date(iso);
    return ('0' + d.getHours()).slice(-2) + ':' + ('0' + d.getMinutes()).slice(-2) + ':' + ('0' + d.getSeconds()).slice(-2);
  }
  function baseUrl() { return location.href.replace(/[^/]*(\?.*)?(#.*)?$/, ''); }
  function pageUrl(page, eventId, extra) {
    return baseUrl() + page + '?e=' + encodeURIComponent(eventId) + (extra || '');
  }
  function qr(container, text, size) {
    container.innerHTML = '';
    if (!window.qrcode) { container.textContent = text; return; }
    var q = window.qrcode(0, 'M'); q.addData(text); q.make();
    var n = q.getModuleCount(), cell = Math.max(2, Math.floor(size / (n + 2)));
    var img = new Image(); img.src = q.createDataURL(cell, cell); img.width = img.height = size; img.alt = text;
    img.style.imageRendering = 'pixelated';
    container.append(img);
  }
  function uid() { return Date.now().toString(36) + Math.random().toString(36).slice(2, 10); }
  function download(name, text, type) {
    var a = el('a', { href: URL.createObjectURL(new Blob([text], { type: type || 'text/plain' })), download: name });
    document.body.append(a); a.click(); a.remove();
  }
  function csv(rows) {
    return '﻿' + rows.map(function (r) { return r.map(function (v) { v = String(v == null ? '' : v); return /[",\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; }).join(','); }).join('\r\n');
  }

  window.L = { api: api, Auth: Auth, qs: qs, $: $, $$: $$, el: el, toast: toast, fmtTime: fmtTime, pageUrl: pageUrl, baseUrl: baseUrl,
    qr: qr, uid: uid, download: download, csv: csv, CFG: CFG };
})();
