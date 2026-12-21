/*
 * APSCA document converter: Word (.docx) to clean HTML.
 *
 * Reads a .docx built from the APSCA templates (GOV, POL, PRO, REF) and
 * returns semantic HTML (real headings, lists and tables) wrapped in
 * <div class="apsca-doc">, ready for the apsca-doc.css stylesheet.
 *
 * The templates format headings by hand (font, size, color) rather than with
 * Word's Heading styles, so this reads that formatting:
 *   Work Sans, 40pt+ ............ document title (h1)
 *   Work Sans, caps, teal ....... eyebrow (POLICY, PROCEDURE ...)
 *   Work Sans, navy, 13.5pt+ .... section heading ("1  Purpose")
 *   Work Sans, navy, 11.5-13pt .. part heading ("Part A: ...")
 *   Work Sans, teal ............. sub-section heading ("4.1  ...")
 *   Work Sans, navy, body size .. caps label ("Document control")
 *   "4.1.1<tab>text" ............ numbered clause
 *   "•<tab>text", "1.<tab>text" . bullet / numbered list (nesting by indent)
 * Word's own Heading 1-3 styles and list numbering are also understood.
 *
 * Runs entirely in the browser (or Node, for testing). Needs JSZip and a
 * DOMParser.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.ApscaDocConverter = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  var R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  var A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  var VML = 'urn:schemas-microsoft-com:vml';

  var NAVY = '1B2C43';
  var TEAL_DARK = '006F7E';
  var GREY_META = '6B747D';

  /* ---------- small helpers ---------- */

  function esc(s) {
    return String(s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function kids(node, name) {
    var out = [];
    if (!node) return out;
    for (var c = node.firstChild; c; c = c.nextSibling) {
      if (c.nodeType === 1 && c.namespaceURI === W && (!name || c.localName === name)) out.push(c);
    }
    return out;
  }
  function kid(node, name) {
    var k = kids(node, name);
    return k.length ? k[0] : null;
  }
  function wAttr(node, name) {
    if (!node) return null;
    var v = node.getAttributeNS(W, name);
    if (v === null || v === '') v = node.getAttribute('w:' + name);
    return v === '' ? null : v;
  }
  function isOn(node) {
    // <w:b/> is on; <w:b w:val="0"/> or "false" is off
    if (!node) return false;
    var v = wAttr(node, 'val');
    return !(v === '0' || v === 'false' || v === 'none');
  }
  function slug(s) {
    return s
      .toLowerCase()
      .replace(/&/g, ' and ')
      .replace(/[^a-z0-9]+/g, '-')
      .replace(/^-+|-+$/g, '')
      .slice(0, 80);
  }
  function normColor(c) {
    return c && c !== 'auto' ? c.toUpperCase() : null;
  }

  /* ---------- styles: resolve run defaults from paragraph styles ---------- */

  function readStyles(doc) {
    var map = {};
    if (!doc) return map;
    var styles = doc.getElementsByTagNameNS(W, 'style');
    for (var i = 0; i < styles.length; i++) {
      var s = styles[i];
      var id = wAttr(s, 'styleId');
      var nameEl = kid(s, 'name');
      var basedOn = kid(s, 'basedOn');
      map[id] = {
        id: id,
        name: nameEl ? (wAttr(nameEl, 'val') || '') : '',
        basedOn: basedOn ? wAttr(basedOn, 'val') : null,
        rPr: kid(s, 'rPr'),
        pPr: kid(s, 'pPr')
      };
    }
    return map;
  }

  function runPropsFrom(rPr, into) {
    if (!rPr) return into;
    var f = kid(rPr, 'rFonts');
    if (f) {
      var font = wAttr(f, 'ascii') || wAttr(f, 'hAnsi');
      if (font) into.font = font;
    }
    var sz = kid(rPr, 'sz');
    if (sz && wAttr(sz, 'val')) into.size = parseInt(wAttr(sz, 'val'), 10) / 2;
    var col = kid(rPr, 'color');
    if (col && normColor(wAttr(col, 'val'))) into.color = normColor(wAttr(col, 'val'));
    if (kid(rPr, 'b')) into.bold = isOn(kid(rPr, 'b'));
    if (kid(rPr, 'i')) into.italic = isOn(kid(rPr, 'i'));
    if (kid(rPr, 'caps')) into.caps = isOn(kid(rPr, 'caps'));
    if (kid(rPr, 'vanish')) into.hidden = isOn(kid(rPr, 'vanish'));
    var va = kid(rPr, 'vertAlign');
    if (va) into.vert = wAttr(va, 'val');
    return into;
  }

  function styleRunProps(styles, id, depth) {
    var s = styles[id];
    if (!s || depth > 10) return {};
    var base = s.basedOn ? styleRunProps(styles, s.basedOn, depth + 1) : {};
    return runPropsFrom(s.rPr, Object.assign({}, base));
  }

  /* ---------- numbering (Word's own lists) ---------- */

  function readNumbering(doc) {
    var abstract = {}, nums = {};
    if (!doc) return { fmt: function () { return null; } };
    var abs = doc.getElementsByTagNameNS(W, 'abstractNum');
    for (var i = 0; i < abs.length; i++) {
      var levels = {};
      kids(abs[i], 'lvl').forEach(function (l) {
        var nf = kid(l, 'numFmt');
        levels[wAttr(l, 'ilvl')] = nf ? wAttr(nf, 'val') : 'bullet';
      });
      abstract[wAttr(abs[i], 'abstractNumId')] = levels;
    }
    var ns = doc.getElementsByTagNameNS(W, 'num');
    for (var j = 0; j < ns.length; j++) {
      var a = kid(ns[j], 'abstractNumId');
      nums[wAttr(ns[j], 'numId')] = a ? wAttr(a, 'val') : null;
    }
    return {
      fmt: function (numId, ilvl) {
        var lv = abstract[nums[numId]];
        return lv ? lv[ilvl || '0'] || 'bullet' : null;
      }
    };
  }

  /* ---------- the converter ---------- */

  function Converter(ctx) {
    this.ctx = ctx; // { styles, numbering, rels, media, options }
    this.warnings = [];
    this.meta = { eyebrow: '', title: '', subline: '', ref: '', version: '' };
    this.stats = { headings: 0, tables: 0, clauses: 0, lists: 0, images: 0, links: 0 };
    this.logoSeen = false;
    this.headingKinds = {}; // filled in a first pass
    this.seenTitle = false;
    this.seenSection = false;
  }

  Converter.prototype.warn = function (msg) {
    if (this.warnings.indexOf(msg) === -1) this.warnings.push(msg);
  };

  /* Collect the text segments of a paragraph, keeping bold, italic, links, images. */
  Converter.prototype.segments = function (p, defaults) {
    var self = this;
    var segs = [];
    var first = null; // props of the first run with visible text
    var images = [];

    function walk(node, href) {
      for (var c = node.firstChild; c; c = c.nextSibling) {
        if (c.nodeType !== 1) continue;
        var ln = c.localName;
        if (c.namespaceURI !== W) {
          // drawings and VML images inside runs
          if (ln === 'blip' && c.namespaceURI === A) {
            var rid = c.getAttributeNS(R, 'embed') || c.getAttribute('r:embed');
            if (rid) images.push(rid);
          } else if (ln === 'imagedata' && c.namespaceURI === VML) {
            var rid2 = c.getAttributeNS(R, 'id') || c.getAttribute('r:id');
            if (rid2) images.push(rid2);
          }
          walk(c, href);
          continue;
        }
        if (ln === 'pPr' || ln === 'rPr' || ln === 'del' || ln === 'moveFrom' || ln === 'instrText' ||
            ln === 'delText' || ln === 'footnoteReference' || ln === 'endnoteReference' || ln === 'commentReference') continue;
        if (ln === 'hyperlink') {
          var id = c.getAttributeNS(R, 'id') || c.getAttribute('r:id');
          var target = id && self.ctx.rels[id] ? self.ctx.rels[id] : null;
          var anchor = wAttr(c, 'anchor');
          walk(c, target || (anchor ? null : href));
          continue;
        }
        if (ln === 'r') {
          var props = runPropsFrom(kid(c, 'rPr'), Object.assign({}, defaults));
          if (props.hidden) continue;
          for (var t = c.firstChild; t; t = t.nextSibling) {
            if (t.nodeType !== 1) continue;
            if (t.namespaceURI !== W) { walk(t, href); continue; }
            var tl = t.localName;
            var text = null;
            if (tl === 't') text = t.textContent;
            else if (tl === 'tab' || tl === 'ptab') text = '\t';
            else if (tl === 'br' || tl === 'cr') {
              if (wAttr(t, 'type') === 'page') continue;
              text = '\n';
            } else if (tl === 'noBreakHyphen') text = '\u2011';
            else if (tl === 'softHyphen') text = '';
            else if (tl === 'sym') {
              text = '\u2022'; // Symbol-font characters are almost always bullets
            } else if (tl === 'drawing' || tl === 'pict' || tl === 'object') {
              walk(t, href);
              continue;
            }
            if (text === null || text === '') continue;
            if (!first && /\S/.test(text)) first = props;
            segs.push({
              text: text,
              b: !!props.bold,
              i: !!props.italic,
              sup: props.vert === 'superscript',
              sub: props.vert === 'subscript',
              href: href || null,
              props: props
            });
          }
          continue;
        }
        // ins, smartTag, sdt, sdtContent, fldSimple, customXml, moveTo ...
        walk(c, href);
      }
    }
    walk(p, null);
    return { segs: segs, first: first || defaults, images: images };
  };

  Converter.prototype.paraInfo = function (p) {
    var pPr = kid(p, 'pPr');
    var styleId = null, styleName = '';
    var numId = null, ilvl = null, left = 0, hanging = 0, border = false, jc = null;
    if (pPr) {
      var ps = kid(pPr, 'pStyle');
      if (ps) styleId = wAttr(ps, 'val');
      var np = kid(pPr, 'numPr');
      if (np) {
        var ni = kid(np, 'numId'), il = kid(np, 'ilvl');
        numId = ni ? wAttr(ni, 'val') : null;
        ilvl = il ? wAttr(il, 'val') : '0';
        if (numId === '0') numId = null;
      }
      var ind = kid(pPr, 'ind');
      if (ind) {
        left = parseInt(wAttr(ind, 'left') || wAttr(ind, 'start') || '0', 10) || 0;
        hanging = parseInt(wAttr(ind, 'hanging') || '0', 10) || 0;
      }
      border = !!kid(pPr, 'pBdr');
      var j = kid(pPr, 'jc');
      if (j) jc = wAttr(j, 'val');
    }
    var st = styleId ? this.ctx.styles[styleId] : null;
    if (st) styleName = (st.name || '').toLowerCase();
    var defaults = styleRunProps(this.ctx.styles, styleId || 'Normal', 0);
    var s = this.segments(p, defaults);
    var text = s.segs.map(function (x) { return x.text; }).join('');
    return {
      node: p, styleId: styleId, styleName: styleName, numId: numId, ilvl: ilvl,
      left: left, hanging: hanging, border: border, jc: jc,
      segs: s.segs, first: s.first, images: s.images, text: text
    };
  };

  /* Decide what a paragraph is. */
  Converter.prototype.classify = function (info, inTable) {
    var t = info.text.replace(/\u00a0/g, ' ');
    var trimmed = t.trim();
    var f = info.first || {};
    var font = (f.font || '').toLowerCase();
    var isWorkSans = font.indexOf('work sans') !== -1;
    var size = f.size || 10;
    var color = f.color || null;

    if (!trimmed && !info.images.length) return { kind: 'empty' };
    if (!trimmed && info.images.length) return { kind: 'image' };

    // Word's own styles first (future-proof: templates may move to real styles)
    var sn = info.styleName;
    if (sn === 'title') return { kind: 'title' };
    var hm = /^heading (\d)$/.exec(sn);
    if (hm) return { kind: 'heading', level: 'W' + hm[1] };

    if (!inTable && isWorkSans) {
      if (size >= 20) return { kind: 'title' };
      if (!this.seenTitle && (f.caps || trimmed === trimmed.toUpperCase()) && color === TEAL_DARK && size <= 11)
        return { kind: 'eyebrow' };
      if (color === TEAL_DARK) return { kind: 'heading', level: 'C' };
      if (size >= 13.5) return { kind: 'heading', level: 'A' };
      if (size >= 11.5) return { kind: 'heading', level: 'B' };
      if (trimmed.length < 60) return { kind: 'label' };
    }

    if (this.seenTitle && !this.seenSection && !this.meta.subline && color === GREY_META && /\|/.test(trimmed))
      return { kind: 'subline' };

    // Numbered clause: 4.1.1<tab>text
    var cm = /^\s*(\d+(?:\.\d+)+)\.?\t+([\s\S]*)$/.exec(t);
    if (cm) return { kind: 'clause', number: cm[1] };

    // Word list numbering
    if (info.numId) {
      var fmt = this.ctx.numbering.fmt(info.numId, info.ilvl);
      return { kind: 'li', list: fmt === 'bullet' || fmt === 'none' ? 'ul' : 'ol', level: parseInt(info.ilvl || '0', 10) * 360 + info.left, strip: 0 };
    }
    // Typed bullets and numbers: "•<tab>", "1.<tab>", "a)<tab>"
    var bm = /^\s*([\u2022\u00b7\u25aa\u25e6\u2013\u2014\-\u25cf\u25cb\u2023\u2043\uf0b7o])\t+/.exec(t);
    if (bm) return { kind: 'li', list: 'ul', level: info.left || 360, strip: bm[0].length };
    var nm = /^\s*(\d{1,3}|[a-z]|[ivx]{1,5})[.)]\t+/.exec(t);
    if (nm) {
      var start = /^\d+$/.test(nm[1]) ? parseInt(nm[1], 10) : null;
      var type = /^\d+$/.test(nm[1]) ? null : (/^[ivx]+$/.test(nm[1]) && nm[1] !== 'i' ? 'i' : 'a');
      if (nm[1] === 'i' && info.left > 700) type = 'i';
      return { kind: 'li', list: 'ol', level: info.left || 360, strip: nm[0].length, start: start, type: type };
    }

    if (/^in practice\b/i.test(trimmed)) return { kind: 'practice' };
    if (color === GREY_META) return { kind: 'note' };
    return { kind: 'p' };
  };

  /* Turn segments into inline HTML, merging runs with the same formatting. */
  Converter.prototype.inline = function (segs, stripChars, noBold) {
    var out = segs.map(function (s) { var o = Object.assign({}, s); if (noBold) o.b = false; return o; });
    // strip a typed bullet/number prefix
    var n = stripChars || 0;
    while (n > 0 && out.length) {
      if (out[0].text.length <= n) { n -= out[0].text.length; out.shift(); }
      else { out[0].text = out[0].text.slice(n); n = 0; }
    }
    // merge
    var merged = [];
    out.forEach(function (s) {
      var last = merged[merged.length - 1];
      if (last && last.b === s.b && last.i === s.i && last.sup === s.sup && last.sub === s.sub && last.href === s.href) last.text += s.text;
      else merged.push(s);
    });
    var self = this;
    var html = '';
    var openHref = null;
    merged.forEach(function (s) {
      var txt = s.text;
      if (!txt) return;
      var body = esc(txt.replace(/\t+/g, ' ')).replace(/\n/g, '<br>');
      // keep whitespace outside tags so "<strong>word</strong> next" stays tidy
      var lead = body.match(/^\s*/)[0], trail = body.match(/\s*$/)[0];
      var core = body.slice(lead.length, body.length - trail.length);
      if (core) {
        if (s.sup) core = '<sup>' + core + '</sup>';
        if (s.sub) core = '<sub>' + core + '</sub>';
        if (s.i) core = '<em>' + core + '</em>';
        if (s.b) core = '<strong>' + core + '</strong>';
      }
      var piece = lead + core + trail;
      if (s.href !== openHref) {
        if (openHref) html += '</a>';
        if (s.href) {
          html += '<a href="' + esc(s.href) + '">';
          self.stats.links++;
        }
        openHref = s.href;
      }
      html += piece;
    });
    if (openHref) html += '</a>';
    return html.replace(/\s{2,}/g, ' ').trim();
  };

  Converter.prototype.imageHtml = function (rid, isLogo) {
    var opts = this.ctx.options;
    if (isLogo) {
      var src = opts.logoUrl || this.ctx.media[rid] || '';
      return '<img class="doc-logo" src="' + esc(src) + '" alt="APSCA, Association of Professional Social Compliance Auditors">';
    }
    this.stats.images++;
    this.warn('The document has an image in the body. It is embedded in the HTML. For the website, upload it to the Media Library and swap in its address.');
    return '<img src="' + esc(this.ctx.media[rid] || '') + '" alt="">';
  };

  /* ---------- block rendering ---------- */

  Converter.prototype.renderBlocks = function (nodes, inTable) {
    var self = this;
    var html = [];
    var listStack = []; // { tag, level }
    var liOpen = false;

    function closeLists(toDepth) {
      while (listStack.length > toDepth) {
        html.push('</li></' + listStack.pop().tag + '>');
      }
      liOpen = listStack.length > 0;
    }

    nodes.forEach(function (node) {
      var ln = node.localName;
      if (ln === 'tbl') {
        closeLists(0);
        html.push(self.renderTable(node, inTable));
        return;
      }
      if (ln === 'sdt') {
        closeLists(0);
        html.push(self.renderBlocks(kids(kid(node, 'sdtContent')), inTable));
        return;
      }
      if (ln !== 'p') return;

      var info = self.paraInfo(node);
      var c = self.classify(info, inTable);

      if (c.kind === 'li') {
        var level = c.level;
        // find depth for this indent
        while (listStack.length && listStack[listStack.length - 1].level > level + 20) {
          html.push('</li></' + listStack.pop().tag + '>');
        }
        var top = listStack[listStack.length - 1];
        if (top && Math.abs(top.level - level) <= 20 && top.tag !== c.list) {
          html.push('</li></' + listStack.pop().tag + '>');
          top = listStack[listStack.length - 1];
        }
        if (!top || top.level < level - 20) {
          var attrs = '';
          if (c.list === 'ol' && c.start && c.start !== 1) attrs += ' start="' + c.start + '"';
          if (c.list === 'ol' && c.type) attrs += ' type="' + c.type + '"';
          html.push('<' + c.list + attrs + '><li>');
          listStack.push({ tag: c.list, level: level });
          self.stats.lists++;
        } else {
          html.push('</li><li>');
        }
        liOpen = true;
        html.push(self.inline(info.segs, c.strip));
        return;
      }

      // a plain paragraph straight after a list item, indented to the item's
      // text, continues that item
      if (liOpen && c.kind === 'p' && info.left && listStack.length &&
          info.left >= listStack[listStack.length - 1].level - 20 && !info.hanging) {
        html.push('<br>' + self.inline(info.segs));
        return;
      }
      closeLists(0);

      switch (c.kind) {
        case 'empty':
          return;
        case 'image':
          info.images.forEach(function (rid) {
            var isLogo = !self.logoSeen && !self.seenSection;
            if (isLogo) self.logoSeen = true;
            html.push(isLogo ? self.imageHtml(rid, true) : '<p>' + self.imageHtml(rid, false) + '</p>');
          });
          return;
        case 'eyebrow':
          self.meta.eyebrow = info.text.trim();
          html.push('<p class="doc-eyebrow">' + self.inline(info.segs, 0, true) + '</p>');
          return;
        case 'title':
          if (self.seenTitle) {
            html.push('<h2>' + self.inline(info.segs, 0, true) + '</h2>');
            return;
          }
          self.seenTitle = true;
          self.meta.title = info.text.replace(/\s+/g, ' ').trim();
          html.push('<h1>' + self.inline(info.segs, 0, true) + '</h1>');
          return;
        case 'subline':
          self.meta.subline = info.text.replace(/\s+/g, ' ').trim();
          var parts = self.meta.subline.split('|').map(function (x) { return x.trim(); });
          self.meta.ref = parts[0] || '';
          var vm = /version\s*([\w.]+)/i.exec(self.meta.subline);
          self.meta.version = vm ? vm[1] : '';
          html.push('<p class="doc-subline">' + parts.map(esc).join(' <span class="sep" aria-hidden="true">|</span> ') + '</p>');
          return;
        case 'label':
          html.push('<p class="doc-label">' + self.inline(info.segs, 0, true) + '</p>');
          return;
        case 'heading':
          self.seenSection = true;
          self.stats.headings++;
          var tag = self.headingTag(c.level);
          var raw = self.inline(info.segs, 0, true);
          var hm = /^(\d+(?:\.\d+)*)\s+([\s\S]+)$/.exec(raw);
          if (hm) raw = '<span class="sec-no">' + hm[1] + '</span> ' + hm[2];
          var id = slug(info.text.replace(/^\s*[\d.]+\s*/, ''));
          var cls = { A: 'h-section', W1: 'h-section', B: 'h-part', W2: 'h-part' }[c.level] || 'h-sub';
          html.push('<' + tag + ' class="' + cls + '"' + (id ? ' id="' + id + '"' : '') + '>' + raw + '</' + tag + '>');
          return;
        case 'clause':
          self.stats.clauses++;
          var body = self.inline(info.segs);
          var num = c.number;
          body = body.replace(new RegExp('^(<strong>)?' + num.replace(/\./g, '\\.') + '\\.?(</strong>)?\\s*'), '');
          html.push('<p class="clause"><span class="clause-no">' + esc(num) + '</span><span class="clause-text">' + body + '</span></p>');
          return;
        case 'practice':
          var pr = self.inline(info.segs);
          if (!/^<(strong|em)>/.test(pr)) pr = pr.replace(/^(In practice:?)/i, '<strong>$1</strong>');
          html.push('<div class="in-practice"><p>' + pr + '</p></div>');
          return;
        case 'note':
          html.push('<p class="doc-note">' + self.inline(info.segs) + '</p>');
          return;
        default:
          var inl = self.inline(info.segs);
          if (info.images.length) {
            inl += info.images.map(function (rid) { return ' ' + self.imageHtml(rid, false); }).join('');
          }
          html.push('<p>' + inl + '</p>');
      }
    });
    closeLists(0);
    return html.join('\n').replace(/\n?(<\/?(?:ul|ol|li)[^>]*>)\n?/g, '$1');
  };

  Converter.prototype.headingTag = function (kind) {
    var order = this.headingOrder;
    var idx = order.indexOf(kind);
    if (idx === -1) idx = order.length - 1;
    return 'h' + Math.min(6, idx + 2);
  };

  /* ---------- tables ---------- */

  function cellFill(tc) {
    var tcPr = kid(tc, 'tcPr');
    var shd = tcPr ? kid(tcPr, 'shd') : null;
    var f = shd ? wAttr(shd, 'fill') : null;
    return f && f !== 'auto' && f.toUpperCase() !== 'FFFFFF' ? f.toUpperCase() : null;
  }

  Converter.prototype.cellText = function (tc) {
    var self = this;
    return kids(tc, 'p').map(function (p) { return self.paraInfo(p).text; }).join(' ').replace(/\s+/g, ' ').trim();
  };

  Converter.prototype.renderTable = function (tbl, nested) {
    var self = this;
    var rows = kids(tbl, 'tr');
    if (!rows.length) return '';

    // Masthead: a borderless layout table with the title and the logo
    if (!this.seenTitle && !nested) {
      var hasTitle = false;
      var all = tbl.getElementsByTagNameNS(W, 'p');
      for (var i = 0; i < all.length; i++) {
        var inf = this.paraInfo(all[i]);
        if (this.classify(inf, false).kind === 'title') { hasTitle = true; break; }
      }
      if (hasTitle) return this.renderMasthead(tbl);
    }

    this.stats.tables++;
    var firstCol = rows.map(function (r) { var c = kids(r, 'tc')[0]; return c ? self.cellText(c) : ''; });
    var isDocControl = !nested && firstCol.some(function (t) { return /^document number$/i.test(t); });

    // build a grid, resolving vertical merges
    var grid = rows.map(function (r) {
      return kids(r, 'tc').map(function (tc) {
        var tcPr = kid(tc, 'tcPr');
        var gs = tcPr ? kid(tcPr, 'gridSpan') : null;
        var vm = tcPr ? kid(tcPr, 'vMerge') : null;
        return {
          tc: tc,
          span: gs ? parseInt(wAttr(gs, 'val'), 10) || 1 : 1,
          vmerge: vm ? (wAttr(vm, 'val') === 'restart' ? 'restart' : 'continue') : null,
          rowspan: 1,
          fill: cellFill(tc)
        };
      });
    });
    // rowspan: count continuing cells below each restart, by grid column
    grid.forEach(function (row, ri) {
      var col = 0;
      row.forEach(function (cell) {
        cell.col = col;
        col += cell.span;
      });
    });
    grid.forEach(function (row, ri) {
      row.forEach(function (cell) {
        if (cell.vmerge !== 'restart') return;
        for (var r = ri + 1; r < grid.length; r++) {
          var below = grid[r].filter(function (c) { return c.col === cell.col; })[0];
          if (below && below.vmerge === 'continue') cell.rowspan++;
          else break;
        }
      });
    });

    // header row?
    var tblPr = kid(tbl, 'tblPr');
    var first = rows[0];
    var trPr = kid(first, 'trPr');
    var repeatHeader = trPr && kid(trPr, 'tblHeader');
    var firstRowFilled = grid[0].length > 1 && grid[0].every(function (c) { return !!c.fill; });
    var otherRowsFilled = grid.length > 1 && grid[1].every(function (c) { return !!c.fill; });
    var hasHeader = !isDocControl && grid.length > 1 && (repeatHeader || (firstRowFilled && !otherRowsFilled));
    if (!hasHeader && !isDocControl && grid.length > 1 && grid[0].length > 1) {
      // all-bold first row also counts
      var allBold = grid[0].every(function (c) {
        var segs = [];
        kids(c.tc, 'p').forEach(function (p) { segs = segs.concat(self.paraInfo(p).segs); });
        var vis = segs.filter(function (s) { return /\S/.test(s.text); });
        return vis.length && vis.every(function (s) { return s.b; });
      });
      if (allBold) hasHeader = true;
    }

    var out = [];
    out.push('<div class="table-wrap"><table' + (isDocControl ? ' class="doc-control"' : '') + '>');
    grid.forEach(function (row, ri) {
      if (ri === 0 && hasHeader) out.push('<thead>');
      if ((ri === 1 && hasHeader) || (ri === 0 && !hasHeader)) out.push('<tbody>');
      out.push('<tr>');
      row.forEach(function (cell, ci) {
        if (cell.vmerge === 'continue') return;
        var content = self.renderCell(cell.tc);
        var attrs = '';
        if (cell.span > 1) attrs += ' colspan="' + cell.span + '"';
        if (cell.rowspan > 1) attrs += ' rowspan="' + cell.rowspan + '"';
        var isTh = (ri === 0 && hasHeader) || (isDocControl && ci === 0) ||
          (ci === 0 && cell.fill && row.length > 1 && !(row[1] && row[1].fill));
        if (isTh) content = content.replace(/<\/?strong>/g, '');
        if (ri === 0 && hasHeader) {
          out.push('<th scope="col"' + attrs + '>' + content + '</th>');
        } else if (isDocControl && ci === 0) {
          out.push('<th scope="row"' + attrs + '>' + content + '</th>');
        } else if (ci === 0 && cell.fill && row.length > 1 && !(row[1] && row[1].fill)) {
          out.push('<th scope="row"' + attrs + '>' + content + '</th>');
        } else {
          out.push('<td' + attrs + '>' + content + '</td>');
        }
      });
      out.push('</tr>');
      if (ri === 0 && hasHeader) out.push('</thead>');
    });
    out.push('</tbody></table></div>');

    if (isDocControl) {
      var self2 = this;
      rows.forEach(function (r) {
        var cs = kids(r, 'tc');
        if (cs.length < 2) return;
        var k = self2.cellText(cs[0]).toLowerCase(), v = self2.cellText(cs[1]);
        if (k === 'document number' && !self2.meta.ref) self2.meta.ref = v;
        if (k === 'version' && !self2.meta.version) self2.meta.version = v;
        if (k === 'document title' && !self2.meta.title) self2.meta.title = v;
        if (k === 'visibility') self2.meta.visibility = v;
        if (k === 'next review' || k === 'next review date') self2.meta.nextReview = v;
        if (k === 'approved by') self2.meta.approvedBy = v;
      });
    }
    return out.join('');
  };

  Converter.prototype.renderCell = function (tc) {
    var blocks = kids(tc).filter(function (n) { return n.localName === 'p' || n.localName === 'tbl' || n.localName === 'sdt'; });
    var html = this.renderBlocks(blocks, true);
    // a single plain paragraph does not need its <p>
    var m = /^<p>([\s\S]*)<\/p>$/.exec(html);
    if (m && m[1].indexOf('<p') === -1) return m[1];
    return html;
  };

  Converter.prototype.renderMasthead = function (tbl) {
    var self = this;
    var textParts = [], logo = '';
    kids(tbl, 'tr').forEach(function (tr) {
      kids(tr, 'tc').forEach(function (tc) {
        kids(tc).forEach(function (n) {
          if (n.localName !== 'p') return;
          var info = self.paraInfo(n);
          var c = self.classify(info, false);
          if (c.kind === 'image' || (info.images.length && !info.text.trim())) {
            if (!self.logoSeen) {
              self.logoSeen = true;
              logo = self.imageHtml(info.images[0], true);
            }
            return;
          }
          var html = self.renderBlocks([n], false);
          if (html) textParts.push(html);
        });
      });
    });
    return '<header class="doc-masthead"><div class="doc-masthead-text">' + textParts.join('\n') + '</div>' + logo + '</header>';
  };

  /* First pass: which heading styles does this document use, in rank order? */
  Converter.prototype.scanHeadings = function (body) {
    var self = this;
    var found = {};
    var ps = body.getElementsByTagNameNS(W, 'p');
    for (var i = 0; i < ps.length; i++) {
      // headings never sit inside tables
      var anc = ps[i].parentNode, inTbl = false;
      while (anc && anc !== body) { if (anc.localName === 'tc') { inTbl = true; break; } anc = anc.parentNode; }
      if (inTbl) continue;
      var info = this.paraInfo(ps[i]);
      var c = this.classify(info, false);
      if (c.kind === 'title') this.seenTitle = true;
      if (c.kind === 'heading') found[c.level] = true;
    }
    this.seenTitle = false;
    var rank = ['W1', 'A', 'W2', 'B', 'W3', 'C', 'W4', 'W5', 'W6'];
    this.headingOrder = rank.filter(function (k) { return found[k]; });
    if (!this.headingOrder.length) this.headingOrder = ['A'];
  };

  Converter.prototype.convert = function (body) {
    this.scanHeadings(body);
    var nodes = kids(body).filter(function (n) { return n.localName !== 'sectPr'; });
    var inner = this.renderBlocks(nodes, false);

    // wrap a masthead built from loose paragraphs (REF-style files)
    if (inner.indexOf('doc-masthead') === -1 && this.seenTitle) {
      var cut = -1;
      var sub = inner.indexOf('<p class="doc-subline">');
      if (sub !== -1) cut = inner.indexOf('</p>', sub) + 4;
      else if (inner.indexOf('</h1>') !== -1) cut = inner.indexOf('</h1>') + 5;
      if (cut > 0) {
        var head = inner.slice(0, cut), rest = inner.slice(cut);
        var logo = '';
        head = head.replace(/<img class="doc-logo"[^>]*>/, function (m) { logo = m; return ''; });
        inner = '<header class="doc-masthead"><div class="doc-masthead-text">' + head.trim() + '</div>' + logo + '</header>\n' + rest;
      }
    }
    // the logo is always wanted, even if the Word file had none
    if (inner.indexOf('doc-logo') === -1 && this.ctx.options.logoUrl) {
      inner = inner.replace('</div></header>', '</div>' + this.imageHtml(null, true) + '</header>');
    }
    return inner;
  };

  /* ---------- checks for things that should not go on the website ---------- */

  function checks(conv, html, text) {
    if (/\[[^\]]{3,}\]/.test(text)) conv.warn('Square-bracket placeholders found, for example "[...]". Check the document is final.');
    if (/remove before (publication|approval)|not for publication|working draft|draft for review/i.test(text))
      conv.warn('The document still contains draft wording or drafting notes ("draft", "remove before publication"). Remove them in Word and convert again.');
    if (/working notes/i.test(text)) conv.warn('The document contains working notes (for example an "Open items" annex). These usually should not be published.');
    if (conv.meta.visibility && !/public/i.test(conv.meta.visibility))
      conv.warn('Document control says Visibility is "' + conv.meta.visibility + '", not Public. Only Public documents go on the website.');
    if (conv.meta.nextReview !== undefined && (!/\b(19|20)\d{2}\b/.test(conv.meta.nextReview) || /years?\b/i.test(conv.meta.nextReview)))
      conv.warn('Next review in the document control table is "' + conv.meta.nextReview + '". It must be an actual date (the effective date plus the review cycle), not a rule such as "three years from approval". Fix it in Word and convert again.');
    if (conv.meta.approvedBy !== undefined && !/board|president|ceo|chief|director|committee|council|lead|head|chair|function|officer|manager/i.test(conv.meta.approvedBy))
      conv.warn('Approved by in the document control table is "' + conv.meta.approvedBy + '". Write the role or body that approved it (for example Board of Directors, or President & CEO), not a person\'s name. Fix it in Word and convert again.');
    if (!conv.meta.title) conv.warn('No document title was recognized. Was this file built from an APSCA template?');
    if (!conv.stats.headings) conv.warn('No section headings were recognized. Check the preview carefully.');
  }

  /* ---------- public API ---------- */

  function readFile(zip, path) {
    var f = zip.file(path);
    return f ? f.async('string') : Promise.resolve(null);
  }

  function parseXml(str) {
    if (!str) return null;
    var Parser = (typeof DOMParser !== 'undefined') ? DOMParser : null;
    if (!Parser) throw new Error('No DOMParser available');
    return new Parser().parseFromString(str, 'application/xml');
  }

  function mimeFor(path) {
    var ext = path.split('.').pop().toLowerCase();
    return { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', svg: 'image/svg+xml', webp: 'image/webp' }[ext] || null;
  }

  /**
   * convert(arrayBuffer, options) -> Promise<{ html, meta, warnings, stats }>
   * options.logoUrl: address of the APSCA logo to use in the title block
   * options.JSZip: JSZip constructor (defaults to the global one)
   */
  function convert(data, options) {
    options = options || {};
    var JSZipCtor = options.JSZip || (typeof JSZip !== 'undefined' ? JSZip : null);
    if (!JSZipCtor) return Promise.reject(new Error('JSZip is not loaded'));
    var zip;
    return JSZipCtor.loadAsync(data)
      .catch(function () { throw new Error('This does not look like a Word (.docx) file. Old .doc files need saving as .docx first.'); })
      .then(function (z) {
        zip = z;
        if (!zip.file('word/document.xml')) throw new Error('This does not look like a Word (.docx) file.');
        return Promise.all([
          readFile(zip, 'word/document.xml'),
          readFile(zip, 'word/styles.xml'),
          readFile(zip, 'word/numbering.xml'),
          readFile(zip, 'word/_rels/document.xml.rels')
        ]);
      })
      .then(function (files) {
        var docXml = parseXml(files[0]);
        var relsXml = parseXml(files[3]);
        var rels = {}, mediaPaths = {};
        if (relsXml) {
          var rs = relsXml.getElementsByTagName('Relationship');
          for (var i = 0; i < rs.length; i++) {
            var id = rs[i].getAttribute('Id'), target = rs[i].getAttribute('Target'), type = rs[i].getAttribute('Type') || '';
            if (/hyperlink$/.test(type)) rels[id] = target;
            else if (/image$/.test(type)) mediaPaths[id] = 'word/' + target.replace(/^\.?\//, '').replace(/^\/word\//, '');
          }
        }
        var media = {};
        var jobs = Object.keys(mediaPaths).map(function (id) {
          var p = mediaPaths[id], mime = mimeFor(p), f = zip.file(p);
          if (!f || !mime) return Promise.resolve();
          return f.async('base64').then(function (b64) { media[id] = 'data:' + mime + ';base64,' + b64; });
        });
        return Promise.all(jobs).then(function () {
          var ctx = {
            styles: readStyles(parseXml(files[1])),
            numbering: readNumbering(parseXml(files[2])),
            rels: rels,
            media: media,
            options: options
          };
          var conv = new Converter(ctx);
          var body = docXml.getElementsByTagNameNS(W, 'body')[0];
          var inner = conv.convert(body);
          var footer = [conv.meta.title, conv.meta.ref, conv.meta.version ? 'Version ' + conv.meta.version : '']
            .filter(Boolean).map(esc).join(' &middot; ');
          var html = '<div class="apsca-doc" lang="en">\n' + inner + '\n' +
            (footer ? '<footer class="doc-footer">' + footer + '</footer>\n' : '') + '</div>';
          var plain = body.textContent || '';
          checks(conv, html, plain);
          conv.meta.slug = slug([conv.meta.title, conv.meta.ref].filter(function (x) { return x && !/x{3}/i.test(x); }).join(' '));
          return { html: html, meta: conv.meta, warnings: conv.warnings, stats: conv.stats };
        });
      });
  }

  return { convert: convert, version: '1.0.0' };
});
