/* PowerPoint 內容增益集：選一次活動，記在簡報檔裡，之後直接顯示舞台 */
(function () {
  'use strict';
  var $ = L.$, el = L.el;
  var KEY = 'eventId';
  var doc = null;        // Office.context.document；不在 PowerPoint 裡開啟時是 null
  var eventId = '', editing = false;

  function show(id, on) { $(id).classList.toggle('hide', !on); }
  function status(text, isError) { $('#status').textContent = text; $('#status').className = isError ? 'error' : ''; }

  /* ---------- 畫面 ---------- */
  function render() {
    show('#setup', !eventId); show('#view', !!eventId); show('#change', !!eventId && editing);
    if (!eventId) { $('#view').removeAttribute('src'); loadEvents(); return; }
    // 編輯畫面靜音，避免和放映中的畫面同時出聲
    var src = '../stage.html?e=' + encodeURIComponent(eventId) + '&embed=1' + (editing ? '&mute=1' : '');
    if ($('#view').getAttribute('src') !== src) $('#view').setAttribute('src', src);
  }

  function loadEvents() {
    status('讀取活動中…');
    L.api('public.events', {}, { noToken: true }).then(function (list) {
      list.sort(function (a, b) { return a.date < b.date ? 1 : -1; });
      $('#list').replaceChildren.apply($('#list'), list.map(function (e) {
        return el('button', { type: 'button', onclick: function () { choose(e.event_id); } }, [el('span', { text: e.name }), el('small', { text: e.date })]);
      }));
      status(list.length ? '' : '目前沒有進行中的活動，請先到管理後台建立。');
    }).catch(function () {
      $('#list').replaceChildren(el('button', { type: 'button', text: '重新讀取', onclick: loadEvents }));
      status('讀不到活動，請確認電腦有連上網路。', true);
    });
  }

  function choose(id) {
    eventId = id;
    render();
    if (!doc) return;
    if (id) doc.settings.set(KEY, id); else doc.settings.remove(KEY);
    doc.settings.saveAsync(function (r) {
      if (r.status !== 'succeeded') { eventId = ''; render(); status('活動沒有存進簡報，請再選一次。', true); }
    });
  }

  $('#change').onclick = function () { choose(''); };
  $('#manual').onsubmit = function (e) {
    e.preventDefault();
    var m = $('#url').value.match(/(?:[?&]e=|^\s*)(EVT-[\w-]+)/);
    if (m) choose(m[1]); else status('這不是舞台網址，請到後台的「現場連結」複製。', true);
  };

  /* ---------- 點過舞台後鍵盤會停在增益集裡，把翻頁鍵轉回給 PowerPoint ---------- */
  function onKey(e) {
    if (editing || !doc) return;
    var next = ['ArrowRight', 'ArrowDown', 'PageDown', ' ', 'Enter'].indexOf(e.key) >= 0;
    var prev = ['ArrowLeft', 'ArrowUp', 'PageUp', 'Backspace'].indexOf(e.key) >= 0;
    if (!next && !prev) return;
    e.preventDefault();
    doc.goToByIdAsync(next ? Office.Index.Next : Office.Index.Previous, Office.GoToType.Index, function () {});
  }
  $('#view').addEventListener('load', function () {
    try { $('#view').contentWindow.addEventListener('keydown', onKey); } catch (e) { }
  });

  /* ---------- 啟動 ---------- */
  function startWithoutOffice() { eventId = L.qs('e') || ''; render(); }
  if (!window.Office) { startWithoutOffice(); return; }
  Office.onReady(function (info) {
    if (!info || !info.host) { startWithoutOffice(); return; }
    doc = Office.context.document;
    eventId = doc.settings.get(KEY) || '';
    doc.addHandlerAsync(Office.EventType.ActiveViewChanged, function (a) { editing = a.activeView === 'edit'; render(); });
    doc.getActiveViewAsync(function (r) { editing = r.status === 'succeeded' && r.value === 'edit'; render(); });
  });
})();
