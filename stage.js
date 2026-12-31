/* 抽獎舞台：每秒向後端查詢一次，依畫面狀態播放動畫 */
(function () {
  'use strict';
  var $ = L.$, el = L.el;
  var EID = L.qs('e');
  var EMBED = !!L.qs('embed'), MUTE = !!L.qs('mute'); // PowerPoint 增益集會帶這兩個參數
  var W = 1920, H = 1080;

  /* ---------- 版面縮放：任何尺寸（含 PPT 內嵌）都維持 16:9 ---------- */
  function fit() {
    var s = Math.min(innerWidth / W, innerHeight / H);
    $('#stage').style.transform = 'translate(-50%,-50%) scale(' + s + ')';
  }
  addEventListener('resize', fit); fit();
  var cursorTimer;
  addEventListener('mousemove', function () { document.body.classList.add('cursor'); clearTimeout(cursorTimer); cursorTimer = setTimeout(function () { document.body.classList.remove('cursor'); }, 2500); });
  addEventListener('dblclick', function () { if (EMBED) return; if (!document.fullscreenElement) document.documentElement.requestFullscreen().catch(function () {}); else document.exitFullscreen(); });

  /* ---------- 音效（瀏覽器規定要先點一下才能出聲） ---------- */
  var Sound = {
    ctx: null, roll: null,
    enable: function () {
      try { Sound.ctx = Sound.ctx || new (window.AudioContext || window.webkitAudioContext)(); Sound.ctx.resume(); } catch (e) { }
      $('#soundBtn').classList.add('hide');
    },
    noise: function (sec) {
      var c = Sound.ctx, b = c.createBuffer(1, c.sampleRate * sec, c.sampleRate), d = b.getChannelData(0);
      for (var i = 0; i < d.length; i++) d[i] = Math.random() * 2 - 1;
      return b;
    },
    startRoll: function (ms) {
      if (!Sound.ctx) return; Sound.stopRoll();
      var c = Sound.ctx, t = c.currentTime, src = c.createBufferSource(); src.buffer = Sound.noise(2); src.loop = true;
      var bp = c.createBiquadFilter(); bp.type = 'bandpass'; bp.frequency.value = 180; bp.Q.value = .8;
      var g = c.createGain(); g.gain.value = 0;
      var lfo = c.createOscillator(), lg = c.createGain(); lfo.frequency.value = 16; lg.gain.value = .25; lfo.connect(lg); lg.connect(g.gain);
      g.gain.setValueAtTime(.05, t); g.gain.linearRampToValueAtTime(.55, t + ms / 1000);
      src.connect(bp); bp.connect(g); g.connect(c.destination); src.start(); lfo.start();
      Sound.roll = { src: src, lfo: lfo, g: g };
    },
    stopRoll: function () {
      if (!Sound.roll) return; var r = Sound.roll; Sound.roll = null;
      try { r.g.gain.cancelScheduledValues(0); r.g.gain.setTargetAtTime(0, Sound.ctx.currentTime, .05); setTimeout(function () { r.src.stop(); r.lfo.stop(); }, 300); } catch (e) { }
    },
    tick: function (f) {
      if (!Sound.ctx) return; var c = Sound.ctx, o = c.createOscillator(), g = c.createGain(), t = c.currentTime;
      o.type = 'triangle'; o.frequency.value = f || 880; g.gain.setValueAtTime(.25, t); g.gain.exponentialRampToValueAtTime(.001, t + .18);
      o.connect(g); g.connect(c.destination); o.start(t); o.stop(t + .2);
    },
    fanfare: function () {
      if (!Sound.ctx) return; var c = Sound.ctx, t = c.currentTime;
      [[523.25, 0], [659.25, .12], [783.99, .24], [1046.5, .36], [783.99, .62], [1046.5, .74]].forEach(function (n, i) {
        var o = c.createOscillator(), g = c.createGain(); o.type = i < 4 ? 'sawtooth' : 'triangle'; o.frequency.value = n[0];
        var lp = c.createBiquadFilter(); lp.type = 'lowpass'; lp.frequency.value = 2400;
        var s = t + n[1], len = i === 5 ? 1.6 : .5;
        g.gain.setValueAtTime(0, s); g.gain.linearRampToValueAtTime(.16, s + .02); g.gain.exponentialRampToValueAtTime(.001, s + len);
        o.connect(lp); lp.connect(g); g.connect(c.destination); o.start(s); o.stop(s + len + .05);
      });
      var src = c.createBufferSource(); src.buffer = Sound.noise(1.5); var hp = c.createBiquadFilter(); hp.type = 'highpass'; hp.frequency.value = 5000;
      var g2 = c.createGain(); g2.gain.setValueAtTime(.35, t); g2.gain.exponentialRampToValueAtTime(.001, t + 1.4);
      src.connect(hp); hp.connect(g2); g2.connect(c.destination); src.start(t);
    }
  };
  if (MUTE) $('#soundBtn').classList.add('hide');
  else {
    $('#soundBtn').onclick = Sound.enable;
    addEventListener('click', function (e) { if (e.target.id !== 'soundBtn' && !Sound.ctx) Sound.enable(); });
    if (EMBED) autoSound();
  }
  // PowerPoint 裡如果允許自動播放，就不用先點畫面；不允許時保留按鈕
  function autoSound() {
    try {
      var c = new (window.AudioContext || window.webkitAudioContext)();
      setTimeout(function () { if (c.state === 'running' && !Sound.ctx) { Sound.ctx = c; Sound.enable(); } else c.close(); }, 500);
    } catch (e) { }
  }

  /* ---------- 粒子特效 ---------- */
  var FX = (function () {
    var cv = $('#fx'), g = cv.getContext('2d'), parts = [], conv = null;
    var GOLD = ['#fff3c4', '#ffd76a', '#f2c14e', '#e0a530', '#fff'];
    for (var i = 0; i < 90; i++) parts.push(dust(true));
    function dust(init) {
      return { k: 'dust', x: Math.random() * W, y: init ? Math.random() * H : H + 10, vx: (Math.random() - .5) * .2, vy: -(.15 + Math.random() * .45),
        r: Math.random() * 2.2 + .4, a: Math.random() * .6 + .2, tw: Math.random() * 6 };
    }
    function burst(x, y, n, power) {
      for (var i = 0; i < n; i++) {
        var ang = Math.random() * Math.PI * 2, sp = (Math.random() * .8 + .2) * (power || 18);
        parts.push({ k: 'spark', x: x, y: y, vx: Math.cos(ang) * sp, vy: Math.sin(ang) * sp - 3, r: Math.random() * 3 + 1.2, life: 1, c: GOLD[i % GOLD.length] });
      }
    }
    function confetti(n) {
      var cols = ['#ffd76a', '#f2c14e', '#fff3c4', '#c81d25', '#ffffff', '#e0a530'];
      for (var i = 0; i < n; i++) parts.push({ k: 'conf', x: Math.random() * W, y: -20 - Math.random() * 400, vx: (Math.random() - .5) * 3, vy: 3 + Math.random() * 4,
        w: 8 + Math.random() * 10, h: 4 + Math.random() * 6, rot: Math.random() * 6, vr: (Math.random() - .5) * .3, c: cols[i % cols.length], life: 1 });
    }
    function converge(cx, cy, ms) {
      conv = { cx: cx, cy: cy, t0: performance.now(), ms: ms, list: [] };
      for (var i = 0; i < 260; i++) {
        var ang = Math.random() * Math.PI * 2, d = 500 + Math.random() * 600;
        conv.list.push({ ang: ang, d: d, r: Math.random() * 2.5 + 1, c: GOLD[i % GOLD.length], spin: (Math.random() * .8 + .4) * (i % 2 ? 1 : -1) });
      }
    }
    function stopConverge() { conv = null; }
    function frame(t) {
      g.clearRect(0, 0, W, H);
      g.globalCompositeOperation = 'lighter';
      for (var i = parts.length - 1; i >= 0; i--) {
        var p = parts[i];
        if (p.k === 'dust') {
          p.x += p.vx; p.y += p.vy; p.tw += .05;
          if (p.y < -10) parts[i] = dust(false);
          g.globalAlpha = p.a * (.6 + .4 * Math.sin(p.tw)); g.fillStyle = '#ffd98a'; g.beginPath(); g.arc(p.x, p.y, p.r, 0, 7); g.fill();
        } else if (p.k === 'spark') {
          p.x += p.vx; p.y += p.vy; p.vx *= .965; p.vy = p.vy * .965 + .28; p.life -= .012;
          if (p.life <= 0) { parts.splice(i, 1); continue; }
          g.globalAlpha = p.life; g.fillStyle = p.c; g.beginPath(); g.arc(p.x, p.y, p.r * (0.6 + p.life), 0, 7); g.fill();
        } else if (p.k === 'conf') {
          p.x += p.vx + Math.sin(p.rot) * .8; p.y += p.vy; p.rot += p.vr; if (p.y > H + 30) p.life = 0;
          if (p.life <= 0) { parts.splice(i, 1); continue; }
          g.globalCompositeOperation = 'source-over'; g.globalAlpha = .95; g.save(); g.translate(p.x, p.y); g.rotate(p.rot);
          g.fillStyle = p.c; g.fillRect(-p.w / 2, -p.h / 2 * Math.abs(Math.cos(p.rot * 2)), p.w, p.h * Math.abs(Math.cos(p.rot * 2)) + 1); g.restore();
          g.globalCompositeOperation = 'lighter';
        }
      }
      if (conv) {
        var k = Math.min(1, (t - conv.t0) / conv.ms), e = k * k;
        conv.list.forEach(function (q) {
          var d = q.d * (1 - e) + 20, a = q.ang + q.spin * k * 4;
          g.globalAlpha = .35 + .65 * k; g.fillStyle = q.c; g.beginPath(); g.arc(conv.cx + Math.cos(a) * d * 1.6, conv.cy + Math.sin(a) * d * .7, q.r, 0, 7); g.fill();
        });
        var glow = g.createRadialGradient(conv.cx, conv.cy, 0, conv.cx, conv.cy, 260 * e + 10);
        glow.addColorStop(0, 'rgba(255,230,160,' + (.6 * e) + ')'); glow.addColorStop(1, 'rgba(255,200,100,0)');
        g.globalAlpha = 1; g.fillStyle = glow; g.fillRect(0, 0, W, H);
      }
      g.globalAlpha = 1; g.globalCompositeOperation = 'source-over';
      requestAnimationFrame(frame);
    }
    requestAnimationFrame(frame);
    return { burst: burst, confetti: confetti, converge: converge, stopConverge: stopConverge };
  })();

  /* ---------- 狀態 ---------- */
  var ev = null, offset = 0, shownRev = -1, shownDraw = null, timers = [], rollers = [], regToken = '', pageTimer = null;
  function now() { return Date.now() + offset; }
  function later(fn, ms) { var t = setTimeout(fn, Math.max(0, ms)); timers.push(t); return t; }
  function clearTimers() { timers.forEach(clearTimeout); timers = []; rollers.forEach(function (r) { cancelAnimationFrame(r.id); r.dead = true; }); rollers = []; clearInterval(pageTimer); FX.stopConverge(); Sound.stopRoll(); }
  function show(id) { ['sIdle', 'sDraw', 'sBoard', 'sRegister', 'sSponsors'].forEach(function (s) { $('#' + s).classList.toggle('hide', s !== id); }); }

  function applyEvent(e) {
    ev = e;
    $('#title').textContent = e.name;
    var len = e.name.length; $('#title').style.fontSize = (len > 16 ? Math.max(56, 84 - (len - 16) * 3) : 84) + 'px';
    $('#idleSub').textContent = e.subtitle || '幸運大抽獎';
    $('#rehBadge').classList.toggle('hide', !e.rehearsal);
    if (e.bg_url) {
      if ($('#bgImg').getAttribute('src') !== e.bg_url) { $('#bgImg').src = e.bg_url; }
      $('#bgImg').classList.remove('hide'); $('#bgDefault').classList.add('hide');
    } else { $('#bgImg').classList.add('hide'); $('#bgDefault').classList.remove('hide'); }
    document.title = e.name + '｜抽獎舞台';
  }

  function boardUrl() { return L.pageUrl('board.html', EID); }

  /* ---------- 輪詢 ---------- */
  var fails = 0;
  function poll() {
    var t0 = Date.now();
    L.api('public.stage', { eventId: EID }, { noToken: true }).then(function (s) {
      fails = 0; $('#offline').classList.add('hide');
      offset = Date.parse(s.server_now) - (t0 + Date.now()) / 2;
      applyEvent(s.event);
      apply(s);
    }).catch(function (e) {
      fails++; if (fails >= 3) $('#offline').classList.remove('hide');
      if (/找不到活動/.test(e.message)) { $('#title').textContent = '找不到活動，請確認網址'; }
    }).then(function () { setTimeout(poll, document.hidden ? 3000 : 1000); });
  }

  function apply(s) {
    if (s.scene === 'register') { if (shownRev !== s.rev) { clearTimers(); show('sRegister'); } renderRegister(s); shownRev = s.rev; return; }
    if (s.rev === shownRev) return;
    shownRev = s.rev;
    if (s.scene === 'draw' && s.draw) {
      if (shownDraw === s.draw.draw_id) return; // 同一筆抽獎不重播
      clearTimers(); show('sDraw'); playDraw(s.draw); return;
    }
    clearTimers(); shownDraw = null;
    if (s.scene === 'board') { show('sBoard'); L.qr($('#boardQr'), boardUrl(), 360); return; }
    if (s.scene === 'sponsors') { show('sSponsors'); renderSponsors(s.sponsors || []); return; }
    show('sIdle');
  }

  function renderRegister(s) {
    if (s.regToken && s.regToken !== regToken) {
      regToken = s.regToken;
      L.qr($('#regQr'), L.pageUrl('line.html', EID, '&t=' + encodeURIComponent(regToken)), 380);
    }
    $('#regCount').textContent = s.registered || 0;
    $('#regTimer').textContent = s.regToken ? 'QR Code 每 30 秒自動更新' : '目前未開放登記';
  }
  function renderSponsors(list) {
    var box = $('#sponsorList'); box.replaceChildren();
    list.forEach(function (x) { box.append(el('div', {}, [el('b', { class: 'gold', text: x.sponsor }), el('span', { text: x.prize + ' × ' + x.quantity })])); });
    if (!list.length) box.append(el('div', { text: '感謝所有支持本次活動的貴賓' }));
  }

  /* ---------- 抽獎動畫 ---------- */
  function playDraw(d) {
    shownDraw = d.draw_id;
    var remain = Date.parse(d.reveal_at) - now();
    var instant = remain < 600;
    $('#prizeName').textContent = d.prize;
    var pn = d.prize.length; $('#prizeName').style.fontSize = (pn > 8 ? Math.max(48, 78 - (pn - 8) * 5) : 78) + 'px';
    $('#redrawTag').classList.toggle('hide', !d.replaces);
    $('#redrawTag').textContent = d.replaces ? '棄權重抽（原 ' + d.replaces + '）' : '';
    $('#congrats').classList.add('hide'); $('#hiddenMsg').classList.add('hide'); $('#pager').classList.add('hide');
    $('#sponsorCard').classList.add('hide');
    $('#drawFrame').classList.remove('hide'); $('#drawTag').classList.remove('hide');
    $('#drawTagText').textContent = instant ? '幸運揭曉' : '幸運抽獎';
    var sponsorMs = (!instant && d.sponsor) ? Math.min(4000, remain - 2500) : 0;
    if (sponsorMs > 800) {
      $('#sponsorName').textContent = d.sponsor; $('#sponsorWhat').textContent = '加碼「' + d.prize + '」' + d.count + ' 名';
      $('#sponsorCard').classList.remove('hide'); $('#drawFrame').classList.add('hide'); $('#drawTag').classList.add('hide');
      FX.confetti(80); Sound.tick(660);
      later(function () { $('#sponsorCard').classList.add('hide'); $('#drawFrame').classList.remove('hide'); $('#drawTag').classList.remove('hide'); start(remain - sponsorMs); }, sponsorMs);
    } else start(instant ? 0 : remain);

    function start(D) {
      if (d.hidden) return playHidden(d, D);
      var nums = d.numbers;
      var anim = d.animation;
      if (anim === 'auto') anim = nums.length === 1 ? 'slot' : 'flip';
      if (nums.length === 1 && anim !== 'flip') return playSingle(nums[0], D, anim);
      return playMulti(nums, D);
    }
  }
  function finale(big) {
    $('#drawTagText').textContent = '幸運揭曉';
    $('#congrats').classList.remove('hide');
    FX.burst(W / 2, 560, big ? 320 : 220, big ? 22 : 16);
    later(function () { FX.burst(W / 2 - 520, 520, 120, 12); FX.burst(W / 2 + 520, 520, 120, 12); }, 250);
    FX.confetti(big ? 260 : 180);
    Sound.stopRoll(); Sound.fanfare();
  }

  // 單人：號碼滾輪，由左到右一個一個停下
  function playSingle(num, D, anim) {
    var box = $('#plates'); box.className = 'single'; box.replaceChildren();
    var n = el('div', { class: 'num gold' }); box.append(n);
    var digits = num.split('').map(function (ch) { var s = el('span', { class: 'd roll', text: ch }); n.append(s); return { el: s, ch: ch, stopped: false }; });
    if (D <= 0) { digits.forEach(function (x) { x.el.classList.remove('roll'); }); $('#drawTagText').textContent = '幸運揭曉'; $('#congrats').classList.remove('hide'); return; }
    if (anim === 'burst') {
      n.style.opacity = 0; FX.converge(W / 2, 560, D); Sound.startRoll(D);
      later(function () { FX.stopConverge(); n.style.opacity = 1; digits.forEach(function (x) { x.el.classList.remove('roll'); x.el.classList.add('stop'); }); finale(true); }, D);
      return;
    }
    Sound.startRoll(D);
    var r = { id: 0 }; rollers.push(r);
    var last = 0;
    (function loop(t) {
      if (r.dead) return;
      if (t - last > 55) { last = t; digits.forEach(function (x) { if (!x.stopped) x.el.textContent = /\d/.test(x.ch) ? String(Math.floor(Math.random() * 10)) : x.ch; }); }
      r.id = requestAnimationFrame(loop);
    })(0);
    var len = digits.length;
    digits.forEach(function (x, i) {
      var at = i === len - 1 ? D : D * (0.35 + 0.5 * i / Math.max(1, len - 1));
      later(function () {
        x.stopped = true; x.el.textContent = x.ch; x.el.classList.remove('roll'); x.el.classList.add('stop');
        if (i < len - 1) { Sound.tick(700 + i * 90); FX.burst(W / 2 - (len / 2 - i - .5) * 160, 560, 30, 7); }
        else { cancelAnimationFrame(r.id); r.dead = true; finale(true); }
      }, at);
    });
  }

  // 多人：卡片依序翻開
  function playMulti(nums, D) {
    var per = 50, pages = Math.ceil(nums.length / per);
    var box = $('#plates');
    var draw = function (list, flipNow) {
      var n = list.length, len = Math.max.apply(null, list.map(function (x) { return x.length; }));
      var cols = n <= 5 ? n : n <= 10 ? Math.ceil(n / 2) : n <= 24 ? Math.ceil(n / 3) : n <= 40 ? Math.ceil(n / 4) : Math.ceil(n / 5);
      var rows = Math.ceil(n / cols), gapX = 26, gapY = 18;
      var cw = Math.min(360, (1480 - gapX * (cols - 1)) / cols);
      var ch = Math.min(cw * .56, (390 - gapY * (rows - 1)) / rows);
      var fs = Math.min(ch * .7, cw / (len * .66));
      box.className = 'multi'; box.replaceChildren();
      box.style.width = Math.min(1520, cols * cw + (cols - 1) * gapX + 2) + 'px';
      return list.map(function (num) {
        var front = el('div', { class: 'face front' }, [el('span', { text: '✦' })]);
        var back = el('div', { class: 'face back' }, [el('div', { class: 'num gold', text: num })]);
        [front, back].forEach(function (f) { f.style.width = cw + 'px'; f.style.height = ch + 'px'; f.style.fontSize = fs + 'px'; });
        var card = el('div', { class: 'card' + (flipNow ? ' flipped' : '') }, [el('div', { class: 'inner' }, [front, back])]);
        box.append(card); return card;
      });
    };
    var first = nums.slice(0, per);
    if (D <= 0) { draw(first, true); $('#drawTagText').textContent = '幸運揭曉'; $('#congrats').classList.remove('hide'); paginate(); return; }
    var cards = draw(first, false);
    Sound.startRoll(D);
    // 卡片在最後 40% 的時間裡依序翻開，最後一張剛好在揭曉時間翻開
    var startAt = D * 0.6, step = cards.length > 1 ? (D - startAt) / (cards.length - 1) : 0;
    cards.forEach(function (c, i) {
      later(function () {
        c.classList.add('flipped', 'glow'); if (cards.length <= 12 || i % 3 === 0) Sound.tick(620 + (i % 8) * 60);
        later(function () { c.classList.remove('glow'); }, 700);
        if (i === cards.length - 1) { finale(cards.length <= 10); paginate(); }
      }, startAt + step * i);
    });
    function paginate() {
      if (pages <= 1) return;
      var p = 0; $('#pager').classList.remove('hide'); $('#pager').textContent = '第 1 / ' + pages + ' 頁';
      pageTimer = setInterval(function () {
        p = (p + 1) % pages; draw(nums.slice(p * per, p * per + per), true);
        $('#pager').textContent = '第 ' + (p + 1) + ' / ' + pages + ' 頁';
      }, 8000);
    }
  }

  // 超過顯示上限：不顯示號碼，只顯示查榜提示
  function playHidden(d, D) {
    var box = $('#plates'); box.className = 'single'; box.replaceChildren(el('div', { class: 'num gold', text: '★ ★ ★' }));
    var done = function () {
      $('#drawFrame').classList.add('hide');
      $('#hmPrize').textContent = '「' + d.prize + '」'; $('#hmCount').textContent = d.count;
      $('#hiddenMsg').classList.remove('hide'); L.qr($('#hmQr'), boardUrl(), 260);
      $('#drawTag').classList.add('hide');
      finale(false); $('#congrats').classList.add('hide');
    };
    if (D <= 0) return done();
    FX.converge(W / 2, 560, D); Sound.startRoll(D);
    later(function () { FX.stopConverge(); done(); }, D);
  }

  /* ---------- 啟動 ---------- */
  if (!EID) { $('#title').textContent = '網址缺少活動代碼（?e=…）'; return; }
  poll();
})();
