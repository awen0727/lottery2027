/* 產生給播放人員的 zip：簡報（含抽獎頁）＋一鍵啟動檔 */
(function () {
  'use strict';
  var $ = L.$, el = L.el;
  function msg(t, bad) { $('#msg').textContent = t; $('#msg').className = bad ? 'error' : ''; }
  function get(path, type) {
    return fetch(path, { cache: 'no-cache' }).then(function (r) { if (!r.ok) throw new Error('下載元件失敗，請檢查網路再試一次'); return r[type](); });
  }

  L.api('public.events', {}, { noToken: true }).then(function (list) {
    list.sort(function (a, b) { return a.date < b.date ? 1 : -1; });
    var box = $('#event'), want = L.qs('e');
    box.replaceChildren.apply(box, list.map(function (e) { return el('option', { value: e.event_id, text: e.name + '（' + e.date + '）', selected: e.event_id === want }); }));
    if (!list.length) msg('目前沒有進行中的活動，請先到管理後台建立。', true);
  }).catch(function () { msg('讀不到活動，請檢查網路後重新整理這一頁。', true); });

  function pages(s) {
    s = s.trim(); if (!s) return [];
    var a = s.split(/[\s,，、]+/).filter(Boolean).map(Number);
    if (a.some(function (n) { return !(n >= 1 && Number.isInteger(n)); })) throw new Error('頁碼請填數字，例如 5 或 5, 12');
    return a.filter(function (n, i) { return a.indexOf(n) === i; }).sort(function (x, y) { return x - y; });
  }
  function openPptx(file) {
    if (!file) return get('install/' + encodeURIComponent('抽獎投影片.pptx'), 'arrayBuffer').then(JSZip.loadAsync);
    if (!/\.pptx$/i.test(file.name)) throw new Error('只收 .pptx。請在 PowerPoint 用「另存新檔」存成 .pptx 再試。');
    return file.arrayBuffer().then(JSZip.loadAsync).catch(function () { throw new Error('打不開這份簡報。如果有設密碼，請先取消密碼再試。'); });
  }

  $('#form').onsubmit = function (ev) {
    ev.preventDefault();
    var id = $('#event').value, name = id && $('#event').selectedOptions[0].textContent;
    if (!/^[\w-]+$/.test(id)) return msg('請先選擇活動。', true);
    $('#make').disabled = true; $('#done').classList.add('hide'); msg('製作中，請稍候…');
    Promise.resolve().then(function () {
      var after = pages($('#after').value);
      return Promise.all([openPptx($('#file').files[0]), get('install/manifest.xml', 'text'), get('stage.jpg', 'arrayBuffer'),
        get('pack/start.bat', 'text'), get('pack/backup.bat', 'text'), get('pack/remove.bat', 'text'), after]);
    }).then(function (a) {
      var pptx = a[0], manifest = a[1], addinId = manifest.match(/<Id>(.*?)<\/Id>/)[1];
      return PptxInsert.insert(pptx, { addinId: addinId, version: manifest.match(/<Version>(.*?)<\/Version>/)[1], eventId: id, after: a[6], image: a[2] })
        .then(function (r) {
          return pptx.generateAsync({ type: 'blob', compression: 'DEFLATE' }).then(function (b) {
            var out = new JSZip(), dir = out.folder('抽獎播放包');
            var bat = function (s) { return s.replace(/__ID__/g, addinId).replace(/__STAGE__/g, new URL('../stage.html', location.href).href + '?e=' + id).replace(/\r?\n/g, '\r\n'); };
            dir.file('抽獎簡報.pptx', b);
            dir.file('1 開始播放.bat', bat(a[3])); dir.file('2 備援 只開抽獎畫面.bat', bat(a[4])); dir.file('3 活動後移除.bat', bat(a[5]));
            dir.file('data/manifest.xml', manifest);
            return out.generateAsync({ type: 'blob' });
          }).then(function (z) {
            var link = el('a', { href: URL.createObjectURL(z), download: '抽獎播放包.zip' }); document.body.append(link); link.click(); link.remove();
            setTimeout(function () { URL.revokeObjectURL(link.href); }, 60000);
            $('#done').classList.remove('hide');
            msg('已下載「抽獎播放包.zip」，活動是「' + name + '」。' + (r.updated && $('#file').files[0] ? '這份簡報本來就有抽獎頁，所以只更新活動，沒有再加新的一頁。' : ''));
          });
        });
    }).catch(function (e) { msg(e.message || '製作失敗，請再試一次。', true); }).then(function () { $('#make').disabled = false; });
  };
})();
