/* 把抽獎增益集放進 .pptx（全部在瀏覽器裡處理） */
(function () {
  'use strict';
  var P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
  var R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  var REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
  var CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
  var P14 = 'http://schemas.microsoft.com/office/powerpoint/2010/main';
  var WE = 'http://schemas.microsoft.com/office/webextensions/webextension/2010/11';
  var HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

  function parse(s) {
    var d = new DOMParser().parseFromString(s.replace(/^\uFEFF/, ''), 'application/xml');
    if (d.getElementsByTagName('parsererror').length) throw new Error('簡報內容讀不出來');
    return d;
  }
  function text(zip, path) { var f = zip.file(path); return f ? f.async('string') : Promise.reject(new Error('這不是正常的 .pptx 檔')); }
  // 不建立資料夾項目，保持和 PowerPoint 存檔一樣的結構
  function put(zip, path, data) { zip.file(path, data, { createFolders: false }); }
  function save(zip, path, doc) {
    var s = new XMLSerializer().serializeToString(doc).replace(/^<\?xml[^>]*\?>\s*/, '');
    put(zip, path, HEAD + s);
  }
  function list(doc, ns, name) { return Array.prototype.slice.call(doc.getElementsByTagNameNS(ns, name)); }
  // 關聯的 Target 可能是 /ppt/x、x 或 ../x
  function resolve(base, target) {
    if (target[0] === '/') return target.slice(1);
    var parts = base.split('/').slice(0, -1);
    target.split('/').forEach(function (p) { if (p === '..') parts.pop(); else if (p !== '.') parts.push(p); });
    return parts.join('/');
  }
  function relsOf(path) { return path.replace(/([^/]+)$/, '_rels/$1.rels'); }
  function freeRelId(doc) {
    var used = list(doc, REL, 'Relationship').map(function (x) { return x.getAttribute('Id'); }), n = 1;
    while (used.indexOf('rLot' + n) >= 0) n++;
    return 'rLot' + n;
  }
  function addRel(doc, type, target) {
    var e = doc.createElementNS(REL, 'Relationship'), id = freeRelId(doc);
    e.setAttribute('Id', id); e.setAttribute('Type', type); e.setAttribute('Target', target);
    doc.documentElement.appendChild(e);
    return id;
  }

  function webextXml(addinId, version, eventId) {
    return HEAD + '<we:webextension xmlns:we="' + WE + '" xmlns:r="' + R + '" id="{' + crypto.randomUUID().toUpperCase() + '}">' +
      '<we:reference id="' + addinId + '" version="' + version + '" store="developer" storeType="Registry"/><we:alternateReferences/>' +
      '<we:properties><we:property name="eventId" value="&quot;' + eventId + '&quot;"/></we:properties><we:bindings/><we:snapshot r:embed="rId1"/></we:webextension>';
  }
  function slideXml(cx, cy) {
    var xfrm = '<a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/>';
    return HEAD + '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="' + R + '" xmlns:p="' + P + '" showMasterSp="0"><p:cSld>' +
      '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree>' +
      '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
      '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:we="' + WE + '" xmlns:pca="http://schemas.microsoft.com/office/powerpoint/2013/contentapp" Requires="we pca">' +
      '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="抽獎舞台"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>' +
      '<p:xfrm>' + xfrm + '</p:xfrm><a:graphic><a:graphicData uri="' + WE + '"><we:webextensionref r:id="rId2"/></a:graphicData></a:graphic></p:graphicFrame></mc:Choice>' +
      '<mc:Fallback><p:pic><p:nvPicPr><p:cNvPr id="2" name="抽獎舞台"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId3"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
      '<p:spPr><a:xfrm>' + xfrm + '</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic></mc:Fallback></mc:AlternateContent>' +
      '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>';
  }
  function relsXml(rows) {
    return HEAD + '<Relationships xmlns="' + REL + '">' + rows.map(function (r) { return '<Relationship Id="' + r[0] + '" Type="' + r[1] + '" Target="' + r[2] + '"/>'; }).join('') + '</Relationships>';
  }

  // 已經有抽獎頁：只換活動，不再插入
  function retarget(zip, addinId, eventId) {
    var xmls = Object.keys(zip.files).filter(function (n) { return /^ppt\/.*\.xml$/.test(n) && !/^ppt\/(slideLayouts|slideMasters|theme|charts|notes)/.test(n); });
    return Promise.all(xmls.map(function (n) {
      return zip.file(n).async('string').then(function (s) {
        if (s.toLowerCase().indexOf(addinId.toLowerCase()) < 0 || s.indexOf('webextension') < 0) return 0;
        var d = parse(s), props = list(d, WE, 'properties')[0];
        if (!props) return 0;
        list(props, WE, 'property').forEach(function (p) { if (p.getAttribute('name') === 'eventId') p.remove(); });
        var e = d.createElementNS(WE, 'we:property'); e.setAttribute('name', 'eventId'); e.setAttribute('value', JSON.stringify(eventId));
        props.appendChild(e); save(zip, n, d);
        return 1;
      });
    })).then(function (a) { return a.reduce(function (x, y) { return x + y; }, 0); });
  }

  /* opt: { addinId, version, eventId, after: [頁碼…]（空陣列＝最後）, image: ArrayBuffer(jpg) } */
  function insert(zip, opt) {
    var main, doc, rels, types, layout;
    return retarget(zip, opt.addinId, opt.eventId).then(function (n) {
      if (n) return { updated: n };
      return text(zip, '_rels/.rels').then(function (s) {
        var r = list(parse(s), REL, 'Relationship').filter(function (x) { return /\/officeDocument$/.test(x.getAttribute('Type')); })[0];
        if (!r) throw new Error('這不是正常的 .pptx 檔');
        main = resolve('', r.getAttribute('Target'));
        return Promise.all([text(zip, main), text(zip, relsOf(main)), text(zip, '[Content_Types].xml')]);
      }).then(function (a) {
        doc = parse(a[0]); rels = parse(a[1]); types = parse(a[2]);
        return pickLayout(zip, types);
      }).then(function (l) { layout = l; return add(); });
    });

    function add() {
      var ids = list(doc, P, 'sldIdLst')[0], sz = list(doc, P, 'sldSz')[0];
      if (!ids) {
        ids = doc.createElementNS(P, 'p:sldIdLst');
        var before = list(doc, P, 'sldSz')[0]; before.parentNode.insertBefore(ids, before);
      }
      var slides = list(ids, P, 'sldId'), count = slides.length;
      var after = opt.after.length ? opt.after : [count];
      after.forEach(function (n) { if (n > count) throw new Error('簡報只有 ' + count + ' 頁，沒有第 ' + n + ' 頁'); });
      var nextId = Math.max.apply(null, [255].concat(slides.map(function (s) { return Number(s.getAttribute('id')); }))) + 1;
      var dir = main.replace(/[^/]+$/, ''), num = 1;
      put(zip, dir + 'media/lottery-stage.jpg', opt.image);
      if (!list(types, CT, 'Default').some(function (d) { return d.getAttribute('Extension').toLowerCase() === 'jpg'; })) {
        var df = types.createElementNS(CT, 'Default'); df.setAttribute('Extension', 'jpg'); df.setAttribute('ContentType', 'image/jpeg');
        types.documentElement.insertBefore(df, types.documentElement.firstChild);
      }
      after.forEach(function (n) {
        while (zip.file(dir + 'slides/slideLottery' + num + '.xml')) num++;
        var slide = dir + 'slides/slideLottery' + num + '.xml', ext = dir + 'webextensions/lottery' + num + '.xml';
        put(zip, slide, slideXml(sz.getAttribute('cx'), sz.getAttribute('cy')));
        put(zip, relsOf(slide), relsXml([['rId1', R + '/slideLayout', '/' + layout],
          ['rId2', 'http://schemas.microsoft.com/office/2011/relationships/webextension', '/' + ext], ['rId3', R + '/image', '/' + dir + 'media/lottery-stage.jpg']]));
        put(zip, ext, webextXml(opt.addinId, opt.version, opt.eventId));
        put(zip, relsOf(ext), relsXml([['rId1', R + '/image', '/' + dir + 'media/lottery-stage.jpg']]));
        [[slide, 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml'], [ext, 'application/vnd.ms-office.webextension+xml']].forEach(function (t) {
          var o = types.createElementNS(CT, 'Override'); o.setAttribute('PartName', '/' + t[0]); o.setAttribute('ContentType', t[1]); types.documentElement.appendChild(o);
        });
        var item = doc.createElementNS(P, 'p:sldId'), id = nextId++;
        item.setAttribute('id', id); item.setAttributeNS(R, 'r:id', addRel(rels, R + '/slide', '/' + slide));
        var prev = slides[n - 1] || null;
        ids.insertBefore(item, prev ? prev.nextSibling : ids.firstChild);
        // 簡報有分「章節」時，新的一頁也要登記進同一章節
        var mark = prev && list(doc, P14, 'sldId').filter(function (s) { return s.getAttribute('id') === prev.getAttribute('id'); })[0];
        if (mark) { var m = doc.createElementNS(P14, 'p14:sldId'); m.setAttribute('id', id); mark.parentNode.insertBefore(m, mark.nextSibling); }
      });
      save(zip, main, doc); save(zip, relsOf(main), rels); save(zip, '[Content_Types].xml', types);
      return { added: after.length };
    }
  }
  function pickLayout(zip, types) {
    var paths = list(types, CT, 'Override').filter(function (o) { return /slideLayout\+xml$/.test(o.getAttribute('ContentType')); })
      .map(function (o) { return o.getAttribute('PartName').slice(1); }).filter(function (p) { return zip.file(p); });
    if (!paths.length) throw new Error('簡報裡找不到版面配置');
    return Promise.all(paths.map(function (p) { return zip.file(p).async('string'); })).then(function (all) {
      var i = all.findIndex(function (s) { return /<p:sldLayout[^>]*\stype="blank"/.test(s); });
      return paths[i < 0 ? 0 : i];
    });
  }

  window.PptxInsert = { insert: insert };
})();
