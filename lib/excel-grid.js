/*!
 * ExcelGrid v1.1.0 – Pure JavaScript Excel-like Data Grid
 * MIT License
 */
(function (root, factory) {
  if (typeof define === 'function' && define.amd) {
    define([], factory);
  } else if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.ExcelGrid = factory();
  }
}(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  /* ═══════════════════════════════════════════════════════════════════
     Utilities
  ═══════════════════════════════════════════════════════════════════ */
  var _uidCounter = 0;

  function clamp(v, lo, hi) { return Math.max(lo, Math.min(hi, v)); }

  function colLetter(i) {
    var s = '', n = i;
    do { s = String.fromCharCode(65 + (n % 26)) + s; n = Math.floor(n / 26) - 1; } while (n >= 0);
    return s;
  }

  function letterToCol(s) {
    var n = 0;
    for (var i = 0; i < s.length; i++) n = n * 26 + s.charCodeAt(i) - 64;
    return n - 1;
  }

  function fmtNum(v, d) {
    var n = parseFloat(v);
    if (isNaN(n)) return v;
    return n.toLocaleString('th-TH', { minimumFractionDigits: d, maximumFractionDigits: d });
  }
  function fmtCurr(v) { return '฿' + fmtNum(v, 2); }
  function fmtPct(v)  { return fmtNum(v, 2) + '%'; }

  function escHtml(s) {
    return String(s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;')
      .replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  /* ═══════════════════════════════════════════════════════════════════
     Formula Engine
  ═══════════════════════════════════════════════════════════════════ */
  var FF = {
    SUM  : function() { return [].slice.call(arguments).flat(3).reduce(function(s,v){return s+(+v||0);},0); },
    AVG  : function() { var a=[].slice.call(arguments).flat(3).map(function(v){return +v||0;}); return a.reduce(function(s,v){return s+v;},0)/a.length; },
    MIN  : function() { return Math.min.apply(null,[].slice.call(arguments).flat(3).map(function(v){return +v||0;})); },
    MAX  : function() { return Math.max.apply(null,[].slice.call(arguments).flat(3).map(function(v){return +v||0;})); },
    COUNT: function() { return [].slice.call(arguments).flat(3).filter(function(v){return v!==''&&v!=null;}).length; },
    ROUND: function(v,d) { d=d||0; return Math.round(+v*Math.pow(10,d))/Math.pow(10,d); },
    IF   : function(c,t,f) { return c ? t : f; },
    ABS  : function(v) { return Math.abs(+v); },
    SQRT : function(v) { return Math.sqrt(+v); },
    INT  : function(v) { return Math.floor(+v); },
    MOD  : function(v,d) { return (+v)%(+d); }
  };

  var _evalGuard = new Set();

  function getCellRaw(rowData, key, ri, allData, cols) {
    var gk = ri + '_' + key, raw = rowData ? rowData[key] : undefined;
    if (typeof raw === 'string' && raw[0] === '=') {
      if (_evalGuard.has(gk)) return '#CIRC';
      _evalGuard.add(gk);
      try { return evalFormula(raw, rowData, ri, allData, cols); }
      finally { _evalGuard.delete(gk); }
    }
    return raw == null ? '' : raw;
  }

  function evalFormula(formula, rowData, ri, allData, cols) {
    if (!formula || formula[0] !== '=') return formula;
    var ex = formula.slice(1).trim();
    ex = ex.replace(/\b([A-Z]+)(\d+):([A-Z]+)(\d+)\b/g, function(_, c1, r1, c2, r2) {
      var vals = [];
      for (var r = Math.min(+r1-1,+r2-1); r <= Math.max(+r1-1,+r2-1); r++)
        for (var c = Math.min(letterToCol(c1),letterToCol(c2)); c <= Math.max(letterToCol(c1),letterToCol(c2)); c++) {
          var col = cols[c];
          if (col && allData[r]) { var v = getCellRaw(allData[r], col.key, r, allData, cols); vals.push(isNaN(+v) ? JSON.stringify(v) : +v||0); }
        }
      return '[' + vals.join(',') + ']';
    });
    Object.keys(FF).forEach(function(fn) {
      ex = ex.replace(new RegExp('\\b' + fn + '\\s*\\(', 'g'), '_F.' + fn + '(');
    });
    var ks = cols.map(function(c){return c.key;}).sort(function(a,b){return b.length-a.length;});
    ks.forEach(function(key) {
      var v = getCellRaw(rowData, key, ri, allData, cols);
      var n = parseFloat(v);
      ex = ex.replace(new RegExp('\\b' + key + '\\b', 'g'), isNaN(n) ? JSON.stringify(v == null ? '' : String(v)) : n);
    });
    ex = ex.replace(/\b([A-Z]+)(\d+)\b/g, function(_, cs, rs) {
      var ci = letterToCol(cs), rowI = parseInt(rs) - 1;
      var col = cols[ci];
      if (!col || !allData[rowI]) return 0;
      var v = getCellRaw(allData[rowI], col.key, rowI, allData, cols);
      return isNaN(+v) ? JSON.stringify(v) : +v||0;
    });
    try { var _F = FF; return Function('_F', '"use strict";return(' + ex + ')')(_F); }
    catch(e) { return '#ERR'; }
  }

  function adjustFormula(f, dR, dC) {
    if (!f || f[0] !== '=') return f;
    return f.replace(/(\$?)([A-Z]+)(\$?)(\d+)/g, function(_, ac, col, ar, row) {
      var nc = ac ? col : colLetter(Math.max(0, letterToCol(col) + dC));
      var nr = ar ? +row : Math.max(1, +row + dR);
      return (ac||'') + nc + (ar||'') + nr;
    });
  }

  /* ═══════════════════════════════════════════════════════════════════
     JSON Highlighter
  ═══════════════════════════════════════════════════════════════════ */
  function highlightJson(obj) {
    var str = JSON.stringify(obj, null, 2);
    return escHtml(str)
      .replace(/"([^"]+)"(\s*:)/g, '<span class="jk">"$1"</span>$2')
      .replace(/:\s*"(=[^"]+)"/g, ': <span class="jf">"$1"</span>')
      .replace(/:\s*"([^"]*)"/g, ': <span class="js">"$1"</span>')
      .replace(/:\s*(-?\d+\.?\d*)/g, ': <span class="jn">$1</span>')
      .replace(/:\s*(true|false)/g, ': <span class="jb">$1</span>')
      .replace(/:\s*(null)/g, ': <span class="jnull">$1</span>');
  }

  /* ═══════════════════════════════════════════════════════════════════
     ExcelGrid Class
  ═══════════════════════════════════════════════════════════════════ */
  function ExcelGrid(hostId, cfg) {
    this._uid = 'eg' + (++_uidCounter);
    this.host = typeof hostId === 'string' ? document.getElementById(hostId) : hostId;
    if (!this.host) throw new Error('ExcelGrid: host element not found: ' + hostId);

    this.columns = (cfg.columns || []).map(function(c, i) {
      return {
        key       : c.key || ('col' + i),
        label     : c.label || c.key,
        type      : c.type || 'text',
        width     : c.width || 120,
        minWidth  : c.minWidth || 40,
        editable  : c.editable !== false,
        sortable  : c.sortable !== false,
        filterable: c.filterable !== false,
        align     : c.align || ExcelGrid.prototype._defAlign(c.type),
        format    : c.format || null,
        options   : c.options || null,
        required  : c.required || false,
        hidden    : c.hidden || false
      };
    });

    this.opts = Object.assign({
      rowHeight   : 28,
      overscan    : 6,
      showRowNums : true,
      freezeCols  : 0,      // number of frozen columns from left
      showSummary : true    // show summary/total footer row
    }, cfg.options || {});

    this._onSave   = cfg.onSave   || null;
    this._onChange = cfg.onChange || null;

    this._seed = 0;
    this._rawData = (cfg.data || []).map(this._wrap.bind(this));
    this._data = this._rawData.slice();

    this.sel = null; this.active = null; this.editCell = null; this.editEl = null;
    this.filterVals = {};
    this._colFilters = {};
    this.sortState = { col: null, dir: 'asc' };
    this.colWidths = {};
    this.columns.forEach(function(c) { this.colWidths[c.key] = c.width; }.bind(this));
    this.vsStart = 0; this.vsEnd = 0; this.vsOffsetTop = 0;
    this._selDrag = false; this._fillDrag = false; this._fillSrc = null;
    this._fillPrev = new Set(); this._fillTargets = [];
    this._resizeDrag = false; this._resizeCol = null;
    this._cpCol = null; this._cpValItems = [];
    this._currentJsonData = null; this._currentJsonTab = 'all';
    this._pendingSave = false;
    this.summaryWrap = null;
    this._undoStack = []; this._redoStack = [];

    this._hDocMM    = this._docMM.bind(this);
    this._hDocMU    = this._docMU.bind(this);
    this._hDocKD    = this._docKD.bind(this);
    this._hDocCopy  = this._docCopy.bind(this);
    this._hDocPaste = this._docPaste.bind(this);
    this._hDocClick = this._docClick.bind(this);

    this._build();
    this._buildOverlays();
    this._bindEvents();
    this._bindPanelEvents();
    this._render();
  }

  ExcelGrid.prototype._wrap = function(d) {
    return { _id: this._seed++, _state: 'clean', _orig: JSON.parse(JSON.stringify(d)), data: d };
  };

  ExcelGrid.prototype._defAlign = function(t) {
    return (t === 'number' || t === 'currency' || t === 'percent' || t === 'integer') ? 'right' : 'left';
  };

  /* ── Build DOM ────────────────────────────────────────────────────── */
  ExcelGrid.prototype._build = function() {
    var uid = this._uid;
    this.host.innerHTML = '';
    this.host.style.cssText = 'display:flex;flex-direction:column';

    var w = document.createElement('div');
    w.className = 'eg-wrapper'; w.style.flex = '1'; w.style.minHeight = '0';
    this.host.appendChild(w); this.wrap = w;

    // Toolbar
    w.insertAdjacentHTML('beforeend',
      '<div class="eg-toolbar">' +
        '<button class="eg-btn primary" id="' + uid + 'Save">💾 บันทึก + ดู JSON</button>' +
        '<button class="eg-btn" id="' + uid + 'Add">＋ เพิ่มแถว</button>' +
        '<span class="eg-sep"></span>' +
        '<button class="eg-btn info" id="' + uid + 'ShowJson">{ } ดูข้อมูล JSON</button>' +
        '<div class="eg-toolbar-right">' +
          '<button class="eg-btn" id="' + uid + 'ExportCSV">⬇ CSV</button>' +
          '<button class="eg-btn" id="' + uid + 'ExportXLS">⬇ Excel</button>' +
        '</div>' +
      '</div>' +
      '<div class="eg-fbar">' +
        '<span class="cell-addr" id="' + uid + 'Addr">—</span>' +
        '<span class="fbar-eq">ƒ</span>' +
        '<input class="eg-formula-inp" id="' + uid + 'FbarInp" spellcheck="false" placeholder="ค่า หรือ สูตร เช่น =LOAN_AMOUNT/INSTALLMENTS">' +
      '</div>'
    );

    // Viewport — contains ONE table: thead (sticky) + tbody + tfoot (sticky)
    var vp = document.createElement('div');
    vp.className = 'eg-viewport'; vp.tabIndex = 0; w.appendChild(vp); this.viewport = vp;
    this.hdrWrap = null;   // no longer a separate element
    this.summaryWrap = null;

    // Statusbar
    w.insertAdjacentHTML('beforeend',
      '<div class="eg-statusbar">' +
        '<span id="' + uid + 'StatusLeft">—</span>' +
        '<span id="' + uid + 'StatusRight" style="color:#aaa;font-size:11px"></span>' +
      '</div>'
    );

    this.addrEl  = w.querySelector('#' + uid + 'Addr');
    this.fbarInp = w.querySelector('#' + uid + 'FbarInp');
    this.statusL = w.querySelector('#' + uid + 'StatusLeft');
    this.statusR = w.querySelector('#' + uid + 'StatusRight');
  };

  /* ── Build Overlays ───────────────────────────────────────────────── */
  ExcelGrid.prototype._buildOverlays = function() {
    var uid = this._uid, c = document.body;

    // Column Panel
    var cp = document.createElement('div');
    cp.className = 'eg-col-panel'; cp.id = uid + 'ColPanel';
    cp.innerHTML =
      '<div class="cp-section">' +
        '<div class="cp-item disabled" data-cp="ins-left"><span class="cp-icon">⬅</span><span class="cp-label">Insert column left</span></div>' +
        '<div class="cp-item disabled" data-cp="ins-right"><span class="cp-icon">➡</span><span class="cp-label">Insert column right</span></div>' +
        '<div class="cp-item" data-cp="remove"><span class="cp-icon">🗑</span><span class="cp-label">Remove column</span></div>' +
      '</div>' +
      '<div class="cp-section">' +
        '<div class="cp-item" data-cp="clear"><span class="cp-icon">⌫</span><span class="cp-label">Clear column</span></div>' +
        '<div class="cp-item" data-cp="readonly" id="' + uid + 'CpReadonly"><span class="cp-icon">🔒</span><span class="cp-label">Read only</span><span class="cp-check" id="' + uid + 'CpReadonlyCheck" style="display:none">✓</span></div>' +
        '<div class="cp-item" data-cp="alignment" style="position:relative"><span class="cp-icon">⇔</span><span class="cp-label">Alignment</span><span class="cp-arrow">›</span>' +
          '<div class="cp-align-sub">' +
            '<div class="cp-item" data-align="left"><span class="cp-icon">⬤</span><span class="cp-label">Left</span></div>' +
            '<div class="cp-item" data-align="center"><span class="cp-icon">◎</span><span class="cp-label">Center</span></div>' +
            '<div class="cp-item" data-align="right"><span class="cp-icon">⬤</span><span class="cp-label" style="text-align:right;flex:1">Right</span></div>' +
          '</div>' +
        '</div>' +
      '</div>' +
      '<div class="cp-filter-section">' +
        '<div class="cp-filter-label">Filter by condition:</div>' +
        '<select class="cp-cond-sel" id="' + uid + 'CpCondSel">' +
          '<option value="">None</option><option value="contains">Contains</option><option value="not_contains">Does not contain</option>' +
          '<option value="equals">Equals</option><option value="not_equals">Does not equal</option>' +
          '<option value="starts">Starts with</option><option value="ends">Ends with</option>' +
          '<option value="empty">Is empty</option><option value="not_empty">Is not empty</option>' +
          '<option value="gt">Greater than</option><option value="lt">Less than</option>' +
          '<option value="gte">Greater than or equal</option><option value="lte">Less than or equal</option>' +
        '</select>' +
        '<input class="cp-cond-val" id="' + uid + 'CpCondVal" placeholder="Value…">' +
      '</div>' +
      '<div class="cp-filter-section" style="padding-top:4px">' +
        '<div class="cp-filter-label">Filter by value:</div>' +
        '<input class="cp-val-search" id="' + uid + 'CpValSearch" placeholder="Search">' +
        '<div class="cp-val-actions"><a id="' + uid + 'CpSelAll">Select all</a><a id="' + uid + 'CpClearAll">Clear</a></div>' +
        '<div class="cp-val-list" id="' + uid + 'CpValList"></div>' +
      '</div>' +
      '<div class="cp-footer"><button class="cp-btn cancel" id="' + uid + 'CpCancel">Cancel</button><button class="cp-btn ok" id="' + uid + 'CpOk">OK</button></div>';
    c.appendChild(cp); this.colPanel = cp;

    // Context Menu
    var ctx = document.createElement('div');
    ctx.className = 'eg-ctx'; ctx.id = uid + 'Ctx';
    ctx.innerHTML = '<ul>' +
      '<li data-action="copy">📋 คัดลอก <kbd>Ctrl+C</kbd></li>' +
      '<li data-action="paste">📌 วาง <kbd>Ctrl+V</kbd></li>' +
      '<li class="sep"></li>' +
      '<li data-action="ins-above">⬆ แทรกแถวด้านบน</li>' +
      '<li data-action="ins-below">⬇ แทรกแถวด้านล่าง</li>' +
      '<li data-action="dup">🗐 ทำซ้ำแถว</li>' +
      '<li class="sep"></li>' +
      '<li data-action="clear-cells">⌫ ล้างเซลล์ที่เลือก</li>' +
      '<li data-action="del" class="danger">✕ ลบแถว</li>' +
    '</ul>';
    c.appendChild(ctx); this.ctxMenu = ctx;

    // JSON Overlay
    var ov = document.createElement('div');
    ov.className = 'json-overlay'; ov.id = uid + 'JsonOverlay';
    ov.innerHTML =
      '<div class="json-panel">' +
        '<div class="json-header"><h3><span class="json-icon">{ }</span> JSON Data</h3><button class="json-close" id="' + uid + 'JsonClose">✕</button></div>' +
        '<div class="json-tabs" id="' + uid + 'JsonTabs">' +
          '<button class="json-tab active" data-tab="all">ข้อมูลทั้งหมด <span class="tab-badge" id="' + uid + 'BadgeAll">0</span></button>' +
          '<button class="json-tab" data-tab="new">➕ เพิ่มใหม่ <span class="tab-badge" id="' + uid + 'BadgeNew">0</span></button>' +
          '<button class="json-tab" data-tab="modified">✏️ แก้ไข <span class="tab-badge" id="' + uid + 'BadgeMod">0</span></button>' +
          '<button class="json-tab" data-tab="deleted">🗑 ลบ <span class="tab-badge" id="' + uid + 'BadgeDel">0</span></button>' +
        '</div>' +
        '<div class="json-content"><pre class="json-pre" id="' + uid + 'JsonPre"></pre></div>' +
        '<div class="json-footer">' +
          '<span class="rows-info" id="' + uid + 'JsonRowsInfo"></span>' +
          '<div class="json-footer-btns">' +
            '<button class="jbtn copy" id="' + uid + 'JsonCopy">📋 Copy JSON</button>' +
            '<button class="jbtn close-btn" id="' + uid + 'JsonCloseBtn">ปิด</button>' +
          '</div>' +
        '</div>' +
      '</div>';
    c.appendChild(ov); this.jsonOverlay = ov;
  };

  /* ── Freeze helper ────────────────────────────────────────────────── */
  ExcelGrid.prototype._frozenLeft = function(ci) {
    // Returns px offset for sticky frozen column ci
    var vc = this.columns.filter(function(c){return !c.hidden;});
    var rnw = this.opts.showRowNums ? (this.opts.rowNumWidth || 48) : 0;
    var left = rnw;
    for (var i = 0; i < ci; i++) left += this.colWidths[vc[i].key];
    return left;
  };

  /* ── Header HTML — returns <thead> only (shared colgroup in _fullTableHTML) ── */
  ExcelGrid.prototype._hdrHTML = function() {
    var self = this;
    var vc = this.columns.filter(function(c){return !c.hidden;});
    var rnFrSt = this.opts.freezeCols > 0 ? 'position:sticky;left:0;z-index:12;background:#f0f0f0;' : 'background:#f0f0f0;';
    var fr = this.opts.showRowNums ? '<th class="eg-rh" style="' + rnFrSt + '"></th>' : '';
    var hr = this.opts.showRowNums ? '<th class="eg-rh" style="' + rnFrSt + '">#</th>' : '';

    vc.forEach(function(col, ci) {
      var fv = self.filterVals[col.key] || '';
      var frozen = ci < self.opts.freezeCols;
      var frozenLast = ci === self.opts.freezeCols - 1;
      var frozenSt = frozen ? 'position:sticky;left:' + self._frozenLeft(ci) + 'px;z-index:11;background:#f8f8f8;' : '';
      fr += '<th style="' + frozenSt + '"><input class="eg-filter-inp" data-fcol="' + col.key + '" value="' + fv.replace(/"/g,'&quot;') + '" placeholder="กรอง…"></th>';

      var sc = self.sortState.col === col.key ? (self.sortState.dir === 'asc' ? 'sorted-asc' : 'sorted-desc') : '';
      var si = self.sortState.col === col.key ? (self.sortState.dir === 'asc' ? '▲' : '▼') : '';
      var ro = !col.editable ? 'col-readonly' : '';
      var hdrSt = 'width:' + self.colWidths[col.key] + 'px;' + (frozen ? 'position:sticky;left:' + self._frozenLeft(ci) + 'px;z-index:11;' : '');
      var shadow = frozenLast ? ' eg-frozen-last' : '';
      hr += '<th class="' + sc + ' ' + ro + shadow + '" data-scol="' + col.key + '" style="' + hdrSt + '">' +
        '<span class="eg-col-label">' + escHtml(col.label) + ' <span class="eg-sort-icon">' + si + '</span></span>' +
        '<button class="eg-col-menu-btn" data-cmenu="' + col.key + '" title="Column options">⋮</button>' +
        '<span class="eg-resize-handle" data-rcol="' + col.key + '"></span>' +
        '</th>';
    });
    return '<thead class="eg-thead"><tr class="eg-filter-row">' + fr + '</tr><tr class="eg-col-row">' + hr + '</tr></thead>';
  };

  /* ── Body rows — returns <tr> rows only, with virtual-scroll phantom rows ── */
  ExcelGrid.prototype._bodyHTML = function() {
    var vc = this.columns.filter(function(c){return !c.hidden;});
    var cnt = this._data.filter(function(r){return r._state !== 'deleted';}).length;
    var cols = (this.opts.showRowNums ? 1 : 0) + vc.length;
    var rnSticky = this.opts.freezeCols > 0 ? 'style="position:sticky;left:0;z-index:3;background:#f0f0f0"' : '';
    var rows = '';

    // Phantom top row
    var topH = this.vsStart * this.opts.rowHeight;
    if (topH > 0) rows += '<tr class="eg-phantom"><td colspan="' + cols + '" style="height:' + topH + 'px;padding:0;border:none"></td></tr>';

    for (var ri = this.vsStart; ri < this.vsEnd; ri++) {
      var row = this._data[ri];
      if (!row || row._state === 'deleted') continue;
      var sc = row._state === 'new' ? 'row-new' : row._state === 'modified' ? 'row-mod' : '';
      rows += '<tr class="eg-row ' + sc + '" data-rid="' + ri + '">';
      if (this.opts.showRowNums) rows += '<td class="eg-rn-cell" ' + rnSticky + '>' + (ri+1) + '</td>';
      for (var ci = 0; ci < vc.length; ci++) { rows += this._cellHTML(row, ri, vc[ci], ci); }
      rows += '</tr>';
    }

    // Phantom bottom row
    var botH = Math.max(0, (cnt - this.vsEnd) * this.opts.rowHeight);
    if (botH > 0) rows += '<tr class="eg-phantom"><td colspan="' + cols + '" style="height:' + botH + 'px;padding:0;border:none"></td></tr>';

    return rows;
  };

  ExcelGrid.prototype._cellHTML = function(row, ri, col, ci) {
    var raw = row.data[col.key];
    var isF = typeof raw === 'string' && raw[0] === '=';
    var dv  = this._getDisp(row, ri, col);
    var isA = this.active && this.active.row === ri && this.active.col === ci;
    var inS = this._inSel(ri, ci);
    var inFP= this._fillPrev.has(ri + '_' + ci);
    var mod = (row._state === 'modified' && row.data[col.key] !== row._orig[col.key]) ? 'cell-mod' : '';
    var ro  = !col.editable ? 'readonly-cell' : '';

    // Freeze pane sticky
    var frozen = ci < this.opts.freezeCols;
    var frozenLast = ci === this.opts.freezeCols - 1;
    var frozenSt = frozen ? 'position:sticky;left:' + this._frozenLeft(ci) + 'px;z-index:2;' : '';
    var frozenCls = frozen ? ('eg-frozen' + (frozenLast ? ' eg-frozen-last' : '')) : '';

    var cls = 'eg-cell al-' + (col.align||'left') + ' ' + (isF?'has-formula':'') + ' ' +
              (isA?'active':'') + ' ' + (inS?'selected':'') + ' ' + (inFP?'fill-preview':'') + ' ' +
              mod + ' ' + ro + ' ' + frozenCls;
    var inner = col.type === 'checkbox'
      ? '<input type="checkbox" class="eg-checkbox" ' + (dv?'checked':'') + ' disabled>'
      : '<span class="eg-cell-inner">' + escHtml(String(dv === null || dv === undefined ? '' : dv)) + '</span>';
    var fh = isA ? '<span class="eg-fill-handle" data-fh="1"></span>' : '';
    return '<td class="' + cls + '" data-row="' + ri + '" data-col="' + ci + '" style="' + frozenSt + '">' + inner + fh + '</td>';
  };

  /* ── Summary HTML — returns <tfoot> only ─────────────────────────── */
  ExcelGrid.prototype._summaryHTML = function() {
    var self = this;
    var vc = this.columns.filter(function(c){return !c.hidden;});
    var rows = self._data.filter(function(r){return r._state !== 'deleted';});
    var rnSticky = this.opts.freezeCols > 0 ? 'position:sticky;left:0;z-index:9;' : '';
    var rnCell = this.opts.showRowNums
      ? '<td class="eg-summary-rn" style="' + rnSticky + '">Σ</td>' : '';

    var cells = vc.map(function(col, ci) {
      var isNum = (col.type==='number'||col.type==='currency'||col.type==='percent'||col.type==='integer');
      var label = '';
      if (isNum && rows.length) {
        var sum = 0;
        rows.forEach(function(row) {
          var v = self._getVal(row, self._data.indexOf(row), col);
          var n = parseFloat(v); if (!isNaN(n)) sum += n;
        });
        label = self._fmt(sum, col);
      } else if (ci === 0) {
        label = rows.length + ' แถว';
      }
      var frozen = ci < self.opts.freezeCols;
      var frozenLast = ci === self.opts.freezeCols - 1;
      var frozenSt = frozen ? 'position:sticky;left:' + self._frozenLeft(ci) + 'px;z-index:8;' : '';
      var frozenCls = frozen ? ('eg-frozen' + (frozenLast ? ' eg-frozen-last' : '')) : '';
      return '<td class="eg-summary-cell al-' + (col.align||'left') + ' ' + frozenCls + '" style="' + frozenSt + '">' +
        '<span class="eg-cell-inner">' + (label ? escHtml(String(label)) : '') + '</span></td>';
    }).join('');

    return '<tfoot class="eg-tfoot"><tr class="eg-summary-row">' + rnCell + cells + '</tr></tfoot>';
  };

  /* ── Full table HTML — single <table> with colgroup + thead + tbody + tfoot ── */
  ExcelGrid.prototype._fullTableHTML = function() {
    var self = this, vc = this.columns.filter(function(c){return !c.hidden;});
    var rnw = this.opts.rowNumWidth || 48;
    var cg = (this.opts.showRowNums ? '<col style="width:' + rnw + 'px">' : '') +
      vc.map(function(c){return '<col style="width:' + self.colWidths[c.key] + 'px">';}).join('');
    return '<table class="eg-tbl" id="' + this._uid + 'TBL">' +
      '<colgroup>' + cg + '</colgroup>' +
      this._hdrHTML() +
      '<tbody class="eg-tbody" id="' + this._uid + 'TB">' + this._bodyHTML() + '</tbody>' +
      (this.opts.showSummary ? this._summaryHTML() : '') +
      '</table>';
  };

  /* ── Render ───────────────────────────────────────────────────────── */
  ExcelGrid.prototype._render = function() {
    this._computeVS();
    this.viewport.innerHTML = this._fullTableHTML();
    this._updateStatus();
  };

  ExcelGrid.prototype._rerender = function() {
    this._computeVS();
    var tbody = this.viewport.querySelector('#' + this._uid + 'TB');
    if (tbody) {
      tbody.innerHTML = this._bodyHTML();
    } else {
      this.viewport.innerHTML = this._fullTableHTML();
    }
    this._updateSummary();
    this._updateStatus();
  };

  ExcelGrid.prototype._updateSummary = function() {
    if (!this.opts.showSummary) return;
    var tbl = this.viewport.querySelector('#' + this._uid + 'TBL');
    if (!tbl) return;
    var tf = tbl.querySelector('tfoot');
    if (tf) tf.outerHTML = this._summaryHTML();
    else tbl.insertAdjacentHTML('beforeend', this._summaryHTML());
  };

  ExcelGrid.prototype._computeVS = function() {
    var st = this.viewport.scrollTop || 0, h = this.opts.rowHeight;
    var cnt = this._data.filter(function(r){return r._state !== 'deleted';}).length;
    var vis = Math.ceil((this.viewport.clientHeight || 500) / h) + 1;
    var ov = this.opts.overscan;
    this.vsStart = Math.max(0, Math.floor(st / h) - ov);
    this.vsEnd   = Math.min(cnt, this.vsStart + vis + ov * 2);
    this.vsOffsetTop = this.vsStart * h;
    this._totalH = cnt * h;
  };

  ExcelGrid.prototype._applyVSOffset = function() { /* phantom rows in _bodyHTML handle scroll height */ };

  /* ── Display / raw value ──────────────────────────────────────────── */
  ExcelGrid.prototype._getDisp = function(row, ri, col) {
    var val = this._getVal(row, ri, col);
    return this._fmt(val, col);
  };

  ExcelGrid.prototype._getVal = function(row, ri, col) {
    var raw = row.data[col.key];
    if (typeof raw === 'string' && raw[0] === '=') {
      return evalFormula(raw, row.data, ri, this._data.map(function(r){return r.data;}), this.columns);
    }
    return raw;
  };

  ExcelGrid.prototype._fmt = function(val, col) {
    if (val === null || val === undefined || val === '') return '';
    switch (col.format || col.type) {
      case 'currency': return fmtCurr(val);
      case 'percent':  return fmtPct(val);
      case 'number':   return fmtNum(val, 2);
      case 'integer':  return fmtNum(val, 0);
      case 'checkbox': return val;
      case 'dropdown':
        if (col.options) { var o = col.options.find(function(x){return x.value===val||x===val;}); return o ? (o.label||o) : val; }
        return val;
      default: return val;
    }
  };

  /* ── Bind Events ──────────────────────────────────────────────────── */
  ExcelGrid.prototype._bindEvents = function() {
    var self = this, uid = this._uid;

    // Scroll — single table, just recompute virtual scroll
    this.viewport.addEventListener('scroll', function() {
      self._computeVS(); self._rerender();
    });

    // Mousedown — selection / fill handle start
    this.viewport.addEventListener('mousedown', function(e){ self._vpMD(e); });

    // Double-click — start inline edit
    this.viewport.addEventListener('dblclick', function(e) {
      var td = e.target.closest('[data-row][data-col]');
      if (td) { e.preventDefault(); self._startEdit(+td.dataset.row, +td.dataset.col); }
    });

    // Keydown on viewport
    this.viewport.addEventListener('keydown', function(e){ self._kd(e); });

    // Right-click — select cell THEN show context menu
    this.viewport.addEventListener('contextmenu', function(e) {
      e.preventDefault();
      var td = e.target.closest('[data-row][data-col]');
      if (td) {
        var ri = +td.dataset.row, ci = +td.dataset.col;
        self._commitEdit();
        self._setActive(ri, ci);
        self._showCtx(e.clientX, e.clientY, ri, ci);
      }
    });

    this.ctxMenu.addEventListener('click', function(e) {
      var li = e.target.closest('[data-action]'); if (li) self._ctxAct(li.dataset.action);
    });

    // Header — sort / col-menu via click on viewport (header is inside viewport now)
    this.viewport.addEventListener('click', function(e) {
      var mb = e.target.closest('[data-cmenu]');
      if (mb) { e.stopPropagation(); self._openColPanel(mb.dataset.cmenu, mb); return; }
      var th = e.target.closest('[data-scol]');
      if (th && !e.target.dataset.rcol && !e.target.dataset.fh) self._sort(th.dataset.scol);
    });
    // Filter inputs (inside thead, inside viewport)
    this.viewport.addEventListener('input', function(e) {
      var inp = e.target.closest('[data-fcol]');
      if (inp) self._filterInline(inp.dataset.fcol, inp.value);
    });

    // Formula bar
    this.fbarInp.addEventListener('keydown', function(e) {
      if (e.key === 'Enter') { e.preventDefault();
        if (self.editCell) self._commitFromFbar(self.fbarInp.value);
        else if (self.active) self._setCellVal(self.active.row, self.active.col, self.fbarInp.value);
      }
      if (e.key === 'Escape') { self._cancelEdit(); self.viewport.focus(); }
    });
    this.fbarInp.addEventListener('focus', function() {
      if (self.active && !self.editCell) self._startEdit(self.active.row, self.active.col, null, true);
    });

    // Toolbar
    this.wrap.querySelector('#' + uid + 'Save').onclick      = function(){ self._saveAndShow(); };
    this.wrap.querySelector('#' + uid + 'Add').onclick       = function(){ self._addRow(); };
    this.wrap.querySelector('#' + uid + 'ShowJson').onclick  = function(){ self._showJsonPanel('all'); };
    this.wrap.querySelector('#' + uid + 'ExportCSV').onclick = function(){ self._exportCSV(); };
    this.wrap.querySelector('#' + uid + 'ExportXLS').onclick = function(){ self._exportXLS(); };

    // Document-level
    document.addEventListener('mousemove', this._hDocMM);
    document.addEventListener('mouseup',   this._hDocMU);
    document.addEventListener('keydown',   this._hDocKD);
    document.addEventListener('copy',      this._hDocCopy);
    document.addEventListener('paste',     this._hDocPaste);
    document.addEventListener('mousedown',  this._hDocClick);
  };

  ExcelGrid.prototype._docMM = function(e) {
    if (this._selDrag) {
      var td = e.target.closest('[data-row][data-col]');
      if (td && this.active) {
        this.sel = { r1: this.active.row, c1: this.active.col, r2: +td.dataset.row, c2: +td.dataset.col };
        this._rerender();
      }
    }
    if (this._fillDrag && this._fillSrc) {
      var td2 = e.target.closest('[data-row][data-col]');
      if (td2) this._updateFP(+td2.dataset.row, +td2.dataset.col);
    }
    if (this._resizeDrag) {
      var dX = e.clientX - this._resizeStartX;
      var col = this.columns.find(function(c){ return c.key === this._resizeCol; }.bind(this));
      if (col) { this.colWidths[col.key] = Math.max(col.minWidth, this._resizeStartW + dX); this._render(); }
    }
  };

  ExcelGrid.prototype._docMU = function() {
    if (this._fillDrag) { this._applyFill(); this._fillDrag = false; }
    this._selDrag = false; this._resizeDrag = false;
  };

  ExcelGrid.prototype._docKD = function(e) {
    if (document.activeElement === this.viewport || this.editEl) this._kd(e);
  };

  ExcelGrid.prototype._docCopy = function(e) {
    if (document.activeElement === this.viewport) { e.preventDefault(); this._copy(e); }
  };

  ExcelGrid.prototype._docPaste = function(e) {
    if (document.activeElement === this.viewport) { e.preventDefault(); this._paste(e); }
  };

  ExcelGrid.prototype._docClick = function(e) {
    if (!this.ctxMenu.contains(e.target))   this._hideCtx();
    if (!this.colPanel.contains(e.target) && !e.target.closest('[data-cmenu]')) this._closeColPanel();
  };

  /* ── Column Panel Events ──────────────────────────────────────────── */
  ExcelGrid.prototype._bindPanelEvents = function() {
    var self = this, uid = this._uid, cp = this.colPanel;

    var condSel = cp.querySelector('#' + uid + 'CpCondSel');
    var condVal = cp.querySelector('#' + uid + 'CpCondVal');
    condSel.onchange = function() {
      var needsVal = ['contains','not_contains','equals','not_equals','starts','ends','gt','lt','gte','lte'];
      condVal.classList.toggle('visible', needsVal.indexOf(condSel.value) >= 0);
    };
    cp.querySelector('#' + uid + 'CpValSearch').oninput = function(e){ self._filterValList(e.target.value); };
    cp.querySelector('#' + uid + 'CpSelAll').onclick   = function(){ self._toggleAllValList(true); };
    cp.querySelector('#' + uid + 'CpClearAll').onclick = function(){ self._toggleAllValList(false); };
    cp.addEventListener('click', function(e) {
      var item  = e.target.closest('[data-cp]');    if (item)  self._cpAction(item.dataset.cp);
      var align = e.target.closest('[data-align]'); if (align) { self._cpSetAlign(align.dataset.align); self._closeColPanel(); }
    });
    cp.querySelector('#' + uid + 'CpOk').onclick    = function(){ self._applyColPanel(); };
    cp.querySelector('#' + uid + 'CpCancel').onclick = function(){ self._closeColPanel(); };

    var ov = this.jsonOverlay;
    ov.querySelector('#' + uid + 'JsonClose').onclick    = function(){ self._closeJsonPanel(); };
    ov.querySelector('#' + uid + 'JsonCloseBtn').onclick = function(){ self._closeJsonPanel(); };
    ov.onclick = function(e){ if (e.target === ov) self._closeJsonPanel(); };
    ov.querySelector('#' + uid + 'JsonCopy').onclick = function(){ self._copyJson(); };
    ov.querySelector('#' + uid + 'JsonTabs').addEventListener('click', function(e) {
      var t = e.target.closest('[data-tab]'); if (t) self._showJsonPanel(t.dataset.tab);
    });
  };

  /* ── Column Panel ─────────────────────────────────────────────────── */
  ExcelGrid.prototype._openColPanel = function(colKey, anchor) {
    this._cpCol = colKey;
    var col = this.columns.find(function(c){return c.key === colKey;});
    if (!col) return;
    var uid = this._uid, cp = this.colPanel;
    var saved = this._colFilters[colKey] || {};
    cp.querySelector('#' + uid + 'CpCondSel').value = saved.cond || '';
    cp.querySelector('#' + uid + 'CpCondVal').value = saved.condVal || '';
    var needsVal = ['contains','not_contains','equals','not_equals','starts','ends','gt','lt','gte','lte'];
    cp.querySelector('#' + uid + 'CpCondVal').classList.toggle('visible', needsVal.indexOf(saved.cond||'') >= 0);
    var roc = cp.querySelector('#' + uid + 'CpReadonlyCheck');
    roc.style.display = !col.editable ? 'inline' : 'none';
    cp.querySelector('#' + uid + 'CpReadonly').classList.toggle('active', !col.editable);
    this._buildValList(colKey, saved.selected);
    var rect = anchor.getBoundingClientRect();
    cp.style.top  = (rect.bottom + 4) + 'px';
    cp.style.left = Math.min(rect.left, window.innerWidth - 290) + 'px';
    cp.classList.add('open');
    cp.querySelector('#' + uid + 'CpValSearch').value = '';
    this._filterValList('');
  };

  ExcelGrid.prototype._buildValList = function(colKey, savedSet) {
    var self = this;
    var col = this.columns.find(function(c){return c.key === colKey;});
    var uniqueVals = Array.from(new Set(
      this._rawData.filter(function(r){return r._state !== 'deleted';})
        .map(function(r){
          var v = self._getDisp(r, self._rawData.indexOf(r), col);
          return String(v === null || v === undefined ? '' : v);
        })
    )).sort(function(a,b){return a.localeCompare(b,'th');});
    this._cpValItems = uniqueVals.map(function(v){
      return { val: v, checked: savedSet ? savedSet.has(v) : true };
    });
    this._renderValList(this._cpValItems);
  };

  ExcelGrid.prototype._renderValList = function(items) {
    var self = this, uid = this._uid;
    var list = this.colPanel.querySelector('#' + uid + 'CpValList');
    list.innerHTML = items.map(function(item, i) {
      return '<div class="cp-val-item" data-vi="' + i + '">' +
        '<input type="checkbox" ' + (item.checked?'checked':'') + ' data-vi="' + i + '">' +
        '<span>' + escHtml(item.val || '(ว่าง)') + '</span></div>';
    }).join('');
    list.querySelectorAll('input[type=checkbox]').forEach(function(cb) {
      cb.onchange = function(e){ var idx = +e.target.dataset.vi; if (self._cpValItems[idx]) self._cpValItems[idx].checked = e.target.checked; };
    });
  };

  ExcelGrid.prototype._filterValList = function(search) {
    var self = this, uid = this._uid;
    var lo = search.toLowerCase();
    var filtered = this._cpValItems.filter(function(item){
      return !search || item.val.toLowerCase().indexOf(lo) >= 0;
    });
    var list = this.colPanel.querySelector('#' + uid + 'CpValList');
    list.innerHTML = filtered.map(function(item) {
      var origIdx = self._cpValItems.indexOf(item);
      return '<div class="cp-val-item" data-vi="' + origIdx + '">' +
        '<input type="checkbox" ' + (item.checked?'checked':'') + ' data-vi="' + origIdx + '">' +
        '<span>' + escHtml(item.val || '(ว่าง)') + '</span></div>';
    }).join('');
    list.querySelectorAll('input[type=checkbox]').forEach(function(cb) {
      cb.onchange = function(e){ var idx = +e.target.dataset.vi; if (self._cpValItems[idx]) self._cpValItems[idx].checked = e.target.checked; };
    });
  };

  ExcelGrid.prototype._toggleAllValList = function(checked) {
    var uid = this._uid;
    this._cpValItems.forEach(function(item){ item.checked = checked; });
    this.colPanel.querySelectorAll('#' + uid + 'CpValList input[type=checkbox]').forEach(function(cb){ cb.checked = checked; });
  };

  ExcelGrid.prototype._cpAction = function(action) {
    var colKey = this._cpCol, uid = this._uid;
    var col = this.columns.find(function(c){return c.key === colKey;});
    if (!col) return;
    switch (action) {
      case 'clear':
        this._data.forEach(function(row){
          if (row._state !== 'deleted') { row.data[colKey] = ''; if (row._state === 'clean') row._state = 'modified'; }
        });
        this._closeColPanel(); this._rerender(); break;
      case 'readonly':
        col.editable = !col.editable;
        this.colPanel.querySelector('#' + uid + 'CpReadonlyCheck').style.display = !col.editable ? 'inline' : 'none';
        this.colPanel.querySelector('#' + uid + 'CpReadonly').classList.toggle('active', !col.editable);
        this._render(); break;
      case 'remove':
        col.hidden = true; this._closeColPanel(); this._render(); break;
    }
  };

  ExcelGrid.prototype._cpSetAlign = function(align) {
    var col = this.columns.find(function(c){return c.key === this._cpCol;}.bind(this));
    if (col) { col.align = align; this._rerender(); }
  };

  ExcelGrid.prototype._applyColPanel = function() {
    var uid = this._uid, colKey = this._cpCol;
    var cond    = this.colPanel.querySelector('#' + uid + 'CpCondSel').value;
    var condVal = this.colPanel.querySelector('#' + uid + 'CpCondVal').value;
    var selected = new Set(this._cpValItems.filter(function(i){return i.checked;}).map(function(i){return i.val;}));
    this._colFilters[colKey] = { cond: cond, condVal: condVal, selected: selected };
    this._applyAllFilters(); this._closeColPanel();
  };

  ExcelGrid.prototype._closeColPanel = function() { this.colPanel.classList.remove('open'); };

  /* ── Apply all filters ────────────────────────────────────────────── */
  ExcelGrid.prototype._applyAllFilters = function() {
    var self = this;
    this._data = this._rawData.filter(function(row) {
      if (row._state === 'deleted') return false;
      for (var k in self.filterVals) {
        if (!self.filterVals[k]) continue;
        if (String(row.data[k]||'').toLowerCase().indexOf(self.filterVals[k].toLowerCase()) < 0) return false;
      }
      for (var fk in self._colFilters) {
        var f = self._colFilters[fk];
        var col = self.columns.find(function(c){return c.key === fk;});
        if (!col) continue;
        var ri = self._rawData.indexOf(row);
        var dv = String(self._getDisp(row, ri, col) != null ? self._getDisp(row, ri, col) : '');
        var rv = row.data[fk];
        if (f.selected && f.selected.size > 0 && !f.selected.has(dv)) return false;
        if (f.cond) {
          var cv = f.condVal || '', n = parseFloat(rv), cn = parseFloat(cv);
          switch (f.cond) {
            case 'contains':     if (dv.toLowerCase().indexOf(cv.toLowerCase()) < 0)  return false; break;
            case 'not_contains': if (dv.toLowerCase().indexOf(cv.toLowerCase()) >= 0) return false; break;
            case 'equals':       if (dv.toLowerCase() !== cv.toLowerCase())            return false; break;
            case 'not_equals':   if (dv.toLowerCase() === cv.toLowerCase())            return false; break;
            case 'starts':       if (!dv.toLowerCase().startsWith(cv.toLowerCase()))   return false; break;
            case 'ends':         if (!dv.toLowerCase().endsWith(cv.toLowerCase()))     return false; break;
            case 'empty':        if (dv.trim() !== '')  return false; break;
            case 'not_empty':    if (dv.trim() === '')  return false; break;
            case 'gt':  if (isNaN(n)||isNaN(cn)||n<=cn) return false; break;
            case 'lt':  if (isNaN(n)||isNaN(cn)||n>=cn) return false; break;
            case 'gte': if (isNaN(n)||isNaN(cn)||n<cn)  return false; break;
            case 'lte': if (isNaN(n)||isNaN(cn)||n>cn)  return false; break;
          }
        }
      }
      return true;
    });
    this._rerender();
  };

  /* ── Viewport mousedown ───────────────────────────────────────────── */
  ExcelGrid.prototype._vpMD = function(e) {
    if (e.button !== 0) return;
    this._hideCtx(); // close context menu on any left-click in viewport
    // Column resize handle (in sticky thead)
    var rh = e.target.closest('[data-rcol]');
    if (rh) { this._startResize(e, rh.dataset.rcol); return; }
    // Fill handle
    if (e.target.dataset.fh) {
      e.preventDefault(); e.stopPropagation();
      this._fillDrag = true;
      this._fillSrc = { row: this.active.row, col: this.active.col };
      this._clearFP(); return;
    }
    var td = e.target.closest('[data-row][data-col]'); if (!td) return;
    e.preventDefault();
    var ri = +td.dataset.row, ci = +td.dataset.col;
    if (e.shiftKey && this.active) {
      this.sel = { r1: this.active.row, c1: this.active.col, r2: ri, c2: ci };
      this._rerender();
    } else {
      this._commitEdit(); this._setActive(ri, ci); this._selDrag = true;
    }
    this.viewport.focus();
  };

  /* ── Fill Handle ──────────────────────────────────────────────────── */
  ExcelGrid.prototype._updateFP = function(tr, tc) {
    this._clearFP();
    var src = this._fillSrc; if (!src) return;
    var dR = tr - src.row, dC = tc - src.col, cells = [], self = this;
    if (Math.abs(dR) >= Math.abs(dC)) {
      var step = dR >= 0 ? 1 : -1;
      for (var r = src.row + step; r !== tr + step; r += step) cells.push({row:r, col:src.col});
    } else {
      var step2 = dC >= 0 ? 1 : -1;
      for (var c = src.col + step2; c !== tc + step2; c += step2) cells.push({row:src.row, col:c});
    }
    cells.forEach(function(cell) {
      var k = cell.row + '_' + cell.col; self._fillPrev.add(k);
      var el = self.viewport.querySelector('[data-row="' + cell.row + '"][data-col="' + cell.col + '"]');
      if (el) el.classList.add('fill-preview');
    });
    this._fillTargets = cells;
  };

  ExcelGrid.prototype._clearFP = function() {
    var self = this;
    this._fillPrev.forEach(function(k) {
      var p = k.split('_');
      var el = self.viewport.querySelector('[data-row="' + p[0] + '"][data-col="' + p[1] + '"]');
      if (el) el.classList.remove('fill-preview');
    });
    this._fillPrev.clear(); this._fillTargets = [];
  };

  ExcelGrid.prototype._applyFill = function() {
    var cells = this._fillTargets || []; if (!cells.length) { this._clearFP(); return; }
    var src = this._fillSrc, srcRow = this._data[src.row];
    var vc = this.columns.filter(function(c){return !c.hidden;});
    var srcCol = vc[src.col]; if (!srcRow || !srcCol) { this._clearFP(); return; }
    var srcVal = srcRow.data[srcCol.key];
    var isV = cells[0].col === src.col, self = this;
    var entries = [];
    cells.forEach(function(t) {
      var tRow = self._data[t.row], tCol = vc[t.col];
      if (!tRow || !tCol || !tCol.editable) return;
      var nv;
      if (typeof srcVal === 'string' && srcVal[0] === '=') {
        nv = adjustFormula(srcVal, isV ? t.row-src.row : 0, !isV ? t.col-src.col : 0);
      } else { nv = srcVal; }
      entries.push({ri:t.row, key:tCol.key, oldVal:tRow.data[tCol.key], newVal:nv});
      tRow.data[tCol.key] = nv; if (tRow._state === 'clean') tRow._state = 'modified';
    });
    this._pushUndo(entries);
    this._clearFP(); this._rerender();
  };

  ExcelGrid.prototype._detectStep = function(sr, sc, isV) {
    var vc = this.columns.filter(function(c){return !c.hidden;}), col = vc[sc]; if (!col) return 0;
    var pr = isV ? sr-1 : sr, pc = isV ? sc : sc-1;
    if (pr < 0 || pc < 0) return 0;
    var pRow = this._data[pr], pCol = vc[pc]; if (!pRow || !pCol) return 0;
    var v1 = pRow.data[pCol.key], v2 = this._data[sr] && this._data[sr].data[col.key];
    return (typeof v1 === 'number' && typeof v2 === 'number') ? v2 - v1 : 0;
  };

  /* ── Undo / Redo ──────────────────────────────────────────────────── */
  ExcelGrid.prototype._pushUndo = function(entries) {
    if (!entries || !entries.length) return;
    this._undoStack.push(entries);
    if (this._undoStack.length > 200) this._undoStack.shift();
    this._redoStack = [];
  };
  ExcelGrid.prototype._undo = function() {
    if (!this._undoStack.length) return;
    var entries = this._undoStack.pop();
    entries.forEach(function(e) {
      var row = this._data[e.ri];
      if (row) { row.data[e.key] = e.oldVal; if (row._state !== 'new') row._state = 'modified'; }
    }, this);
    this._redoStack.push(entries);
    this._rerender(); this._updateSummary();
  };
  ExcelGrid.prototype._redo = function() {
    if (!this._redoStack.length) return;
    var entries = this._redoStack.pop();
    entries.forEach(function(e) {
      var row = this._data[e.ri];
      if (row) { row.data[e.key] = e.newVal; if (row._state !== 'new') row._state = 'modified'; }
    }, this);
    this._undoStack.push(entries);
    this._rerender(); this._updateSummary();
  };

  /* ── Keyboard ─────────────────────────────────────────────────────── */
  ExcelGrid.prototype._kd = function(e) {
    var editing = !!this.editCell, ctrl = e.ctrlKey || e.metaKey;
    if (editing) {
      if (e.key === 'Escape') { this._cancelEdit(); e.preventDefault(); }
      if (e.key === 'Enter')  { e.preventDefault(); this._commitEdit(); this._moveActive(1, 0); }
      if (e.key === 'Tab')    { e.preventDefault(); this._commitEdit(); this._moveActive(0, e.shiftKey?-1:1); }
      return;
    }
    if (ctrl) {
      switch (e.key.toUpperCase()) {
        case 'C': this._copy(null);       e.preventDefault(); return;
        case 'V': this._pasteFallback();  e.preventDefault(); return;
        case 'A': this._selAll();         e.preventDefault(); return;
        case 'Z': e.preventDefault(); if (e.shiftKey) this._redo(); else this._undo(); return;
        case 'Y': e.preventDefault(); this._redo(); return;
      }
    }
    switch (e.key) {
      case 'ArrowUp':    e.preventDefault(); this._moveActive(-1, 0); return;
      case 'ArrowDown':  e.preventDefault(); this._moveActive( 1, 0); return;
      case 'ArrowLeft':  e.preventDefault(); this._moveActive(0, -1); return;
      case 'ArrowRight': e.preventDefault(); this._moveActive(0,  1); return;
      case 'Tab':        e.preventDefault(); this._moveActive(0, e.shiftKey?-1:1); return;
      case 'Enter': case 'F2':
        e.preventDefault(); if (this.active) this._startEdit(this.active.row, this.active.col); return;
      case 'Delete': case 'Backspace': e.preventDefault(); this._clearSel(); return;
      case 'Escape': this._cancelEdit(); return;
      default:
        if (!editing && this.active && e.key.length === 1 && !ctrl)
          this._startEdit(this.active.row, this.active.col, e.key);
    }
  };

  /* ── Selection ────────────────────────────────────────────────────── */
  ExcelGrid.prototype._setActive = function(ri, ci) {
    this.active = { row:ri, col:ci }; this.sel = { r1:ri, c1:ci, r2:ri, c2:ci };
    this._updateFbar(); this._rerender(); this._scrollIntoView();
  };
  ExcelGrid.prototype._moveActive = function(dR, dC) {
    if (!this.active) return;
    var vc = this.columns.filter(function(c){return !c.hidden;});
    var cnt = this._data.filter(function(r){return r._state !== 'deleted';}).length;
    this._setActive(clamp(this.active.row+dR, 0, cnt-1), clamp(this.active.col+dC, 0, vc.length-1));
  };
  ExcelGrid.prototype._inSel = function(ri, ci) {
    if (!this.sel) return false;
    var r1=Math.min(this.sel.r1,this.sel.r2), r2=Math.max(this.sel.r1,this.sel.r2);
    var c1=Math.min(this.sel.c1,this.sel.c2), c2=Math.max(this.sel.c1,this.sel.c2);
    return ri>=r1&&ri<=r2&&ci>=c1&&ci<=c2;
  };
  ExcelGrid.prototype._selAll = function() {
    var vc = this.columns.filter(function(c){return !c.hidden;});
    var cnt = this._data.filter(function(r){return r._state !== 'deleted';}).length;
    if (!cnt||!vc.length) return;
    this.sel = {r1:0,c1:0,r2:cnt-1,c2:vc.length-1}; this._rerender();
  };
  ExcelGrid.prototype._scrollIntoView = function() {
    if (!this.active) return;
    var vp = this.viewport, h = this.opts.rowHeight, top = this.active.row * h;
    // Offset by sticky thead so active row isn't hidden under the header
    var thead = vp.querySelector('thead.eg-thead');
    var hdrH = thead ? thead.offsetHeight : 58;
    if (top < vp.scrollTop + hdrH) vp.scrollTop = Math.max(0, top - hdrH);
    if (top + h > vp.scrollTop + vp.clientHeight) vp.scrollTop = top + h - vp.clientHeight;
  };
  ExcelGrid.prototype._clearSel = function() {
    if (!this.sel) return;
    var vc = this.columns.filter(function(c){return !c.hidden;});
    var r1=Math.min(this.sel.r1,this.sel.r2), r2=Math.max(this.sel.r1,this.sel.r2);
    var c1=Math.min(this.sel.c1,this.sel.c2), c2=Math.max(this.sel.c1,this.sel.c2);
    var entries = [];
    for (var ri=r1; ri<=r2; ri++) for (var ci=c1; ci<=c2; ci++) {
      var row=this._data[ri], col=vc[ci];
      var ov = row&&col ? row.data[col.key] : null;
      if (row&&col&&col.editable && !(typeof ov==='string'&&ov[0]==='=')){
        entries.push({ri:ri, key:col.key, oldVal:ov, newVal:''});
        row.data[col.key]=''; if(row._state==='clean')row._state='modified';
      }
    }
    this._pushUndo(entries);
    this._rerender();
  };

  /* ── Editing ──────────────────────────────────────────────────────── */
  ExcelGrid.prototype._startEdit = function(ri, ci, initChar, fromFbar) {
    if (this.editCell) this._commitEdit();
    var row = this._data[ri];
    var vc = this.columns.filter(function(c){return !c.hidden;}), col = vc[ci];
    if (!row || !col || !col.editable) return;
    var raw = row.data[col.key];
    // Formula cells are read-only — show formula bar but block inline editing
    if (typeof raw === 'string' && raw[0] === '=') return;
    this.editCell = { row:ri, col:ci };
    var cellEl = this.viewport.querySelector('[data-row="' + ri + '"][data-col="' + ci + '"]');
    if (!cellEl) return;
    var cr = cellEl.getBoundingClientRect(), vr = this.viewport.getBoundingClientRect();
    var inp, self = this;
    if (col.type === 'dropdown' && col.options) {
      inp = document.createElement('select'); inp.className = 'eg-editor';
      col.options.forEach(function(o) {
        var el = document.createElement('option');
        el.value = typeof o === 'object' ? o.value : o;
        el.textContent = typeof o === 'object' ? o.label : o;
        if (el.value === raw) el.selected = true;
        inp.appendChild(el);
      });
    } else if (col.type === 'date') {
      inp = document.createElement('input'); inp.type = 'date'; inp.className = 'eg-editor'; inp.value = raw || '';
    } else if (col.type === 'checkbox') {
      row.data[col.key] = !row.data[col.key]; if (row._state === 'clean') row._state = 'modified';
      this.editCell = null; this._rerender(); return;
    } else {
      inp = document.createElement('input'); inp.type = 'text'; inp.className = 'eg-editor';
      inp.value = fromFbar ? (raw||'') : (initChar||raw||''); inp.autocomplete='off'; inp.spellcheck=false;
    }
    Object.assign(inp.style, {
      position: 'absolute',
      left: (cr.left - vr.left + this.viewport.scrollLeft) + 'px',
      top:  (cr.top  - vr.top  + this.viewport.scrollTop)  + 'px',
      width:  Math.max(cr.width, 60) + 'px',
      height: cr.height + 'px'
    });
    this.viewport.appendChild(inp); this.editEl = inp;
    if (!fromFbar) this.fbarInp.value = initChar || raw || '';
    inp.focus(); if (inp.type === 'text') inp.select();
    inp.addEventListener('keydown', function(e) {
      if (e.key === 'Enter')  { e.preventDefault(); self._commitEdit(); self._moveActive(1,0); }
      if (e.key === 'Tab')    { e.preventDefault(); self._commitEdit(); self._moveActive(0, e.shiftKey?-1:1); }
      if (e.key === 'Escape') { self._cancelEdit(); self.viewport.focus(); }
    });
    inp.addEventListener('input', function(){ self.fbarInp.value = inp.value; });
    inp.addEventListener('blur', function() {
      setTimeout(function(){ if (self.editCell && document.activeElement !== self.fbarInp) self._commitEdit(); }, 120);
    });
  };

  ExcelGrid.prototype._commitEdit = function() {
    if (!this.editCell || !this.editEl) return;
    var ri=this.editCell.row, ci=this.editCell.col, row=this._data[ri];
    var vc=this.columns.filter(function(c){return !c.hidden;}), col=vc[ci];
    if (row && col) {
      var nv = this._coerce(this.editEl.value, col.type);
      var ov = row.data[col.key];
      if (nv !== ov) {
        this._pushUndo([{ri:ri, key:col.key, oldVal:ov, newVal:nv}]);
        row.data[col.key]=nv; if(row._state==='clean')row._state='modified';
      }
    }
    this._cleanEdit(); this._updateFbar(); this._rerender();
  };

  ExcelGrid.prototype._commitFromFbar = function(val) {
    if (!this.active) return;
    var ri=this.active.row, ci=this.active.col, row=this._data[ri];
    var vc=this.columns.filter(function(c){return !c.hidden;}), col=vc[ci];
    if (row && col && col.editable) {
      row.data[col.key] = val[0]==='=' ? val : this._coerce(val, col.type);
      if (row._state==='clean') row._state='modified';
    }
    this._cleanEdit(); this._rerender(); this.viewport.focus();
  };

  ExcelGrid.prototype._cancelEdit = function() { this._cleanEdit(); this._rerender(); };
  ExcelGrid.prototype._cleanEdit = function() {
    if (this.editEl) { this.editEl.remove(); this.editEl = null; } this.editCell = null;
  };
  ExcelGrid.prototype._coerce = function(val, type) {
    if (val == null) return '';
    if (typeof val === 'string' && val[0] === '=') return val;
    switch (type) {
      case 'number': case 'currency': case 'percent': return val==='' ? null : (isNaN(+val) ? val : +val);
      case 'checkbox': return val==='true'||val===true||val==='1';
      default: return String(val);
    }
  };
  ExcelGrid.prototype._setCellVal = function(ri, ci, val) {
    var row=this._data[ri]; var vc=this.columns.filter(function(c){return !c.hidden;}), col=vc[ci];
    if (!row||!col||!col.editable) return;
    var nv = val[0]==='=' ? val : this._coerce(val, col.type);
    var ov = row.data[col.key];
    if (nv !== ov) this._pushUndo([{ri:ri, key:col.key, oldVal:ov, newVal:nv}]);
    row.data[col.key] = nv;
    if (row._state==='clean') row._state='modified';
    this._cleanEdit(); this._rerender();
  };

  /* ── Formula bar ──────────────────────────────────────────────────── */
  ExcelGrid.prototype._updateFbar = function() {
    if (!this.active) { this.addrEl.textContent = '—'; this.fbarInp.value = ''; return; }
    var vc = this.columns.filter(function(c){return !c.hidden;});
    var col = vc[this.active.col], row = this._data[this.active.row];
    this.addrEl.textContent = colLetter(this.active.col) + (this.active.row+1);
    this.fbarInp.value = (row && col) ? (row.data[col.key] != null ? row.data[col.key] : '') : '';
  };

  /* ── Clipboard ────────────────────────────────────────────────────── */
  ExcelGrid.prototype._copy = function(e) {
    var t = this._selTSV();
    if (e && e.clipboardData) e.clipboardData.setData('text/plain', t);
    else if (navigator.clipboard) navigator.clipboard.writeText(t).catch(function(){});
    this._lastClip = t;
  };
  ExcelGrid.prototype._selTSV = function() {
    var s = this.sel || (this.active ? {r1:this.active.row,c1:this.active.col,r2:this.active.row,c2:this.active.col} : null);
    if (!s) return '';
    var vc = this.columns.filter(function(c){return !c.hidden;}), self = this;
    var r1=Math.min(s.r1,s.r2), r2=Math.max(s.r1,s.r2);
    var c1=Math.min(s.c1,s.c2), c2=Math.max(s.c1,s.c2);
    return Array.from({length:r2-r1+1}, function(_,i) {
      var row = self._data[r1+i];
      return Array.from({length:c2-c1+1}, function(_,j) {
        var col = vc[c1+j]; return (row&&col) ? (row.data[col.key]!=null?row.data[col.key]:'') : '';
      }).join('\t');
    }).join('\r\n');
  };
  ExcelGrid.prototype._paste = function(e) {
    var t = (e&&e.clipboardData||window.clipboardData) ? (e.clipboardData||window.clipboardData).getData('text') : this._lastClip||'';
    if (t) this._pasteText(t);
  };
  ExcelGrid.prototype._pasteFallback = function() {
    var self = this;
    if (navigator.clipboard && navigator.clipboard.readText)
      navigator.clipboard.readText().then(function(t){self._pasteText(t);}).catch(function(){if(self._lastClip)self._pasteText(self._lastClip);});
    else if (this._lastClip) this._pasteText(this._lastClip);
  };
  ExcelGrid.prototype._pasteText = function(text) {
    if (!this.active) return;
    var self = this, vc = this.columns.filter(function(c){return !c.hidden;});
    var entries = [];
    text.replace(/\r\n/g,'\n').replace(/\r/g,'\n').trimEnd().split('\n').forEach(function(line, ri) {
      var ar = self.active.row + ri;
      while (ar >= self._data.length) self._addRow(true);
      line.split('\t').forEach(function(val, ci) {
        var ac=self.active.col+ci, col=vc[ac], row=self._data[ar];
        var existingVal = row && col ? row.data[col.key] : null;
        if (!row||!col||!col.editable||(typeof existingVal==='string'&&existingVal[0]==='=')) return;
        var nv = val[0]==='=' ? val : self._coerce(val, col.type);
        entries.push({ri:ar, key:col.key, oldVal:existingVal, newVal:nv});
        row.data[col.key] = nv;
        if (row._state==='clean') row._state='modified';
      });
    });
    this._pushUndo(entries);
    this._rerender();
  };

  /* ── Row management ───────────────────────────────────────────────── */
  ExcelGrid.prototype._addRow = function(silent) {
    var d = {};
    // Copy formulas from last visible row, adjusted to new row index
    var visRows = this._data.filter(function(r){return r._state !== 'deleted';});
    var srcRow = visRows[visRows.length - 1];
    var newIdx = this._data.length;
    var srcIdx = srcRow ? this._data.indexOf(srcRow) : -1;
    this.columns.forEach(function(c) {
      var v = srcRow ? srcRow.data[c.key] : '';
      d[c.key] = (typeof v === 'string' && v[0] === '=')
        ? adjustFormula(v, newIdx - srcIdx, 0)
        : '';
    });
    var row = this._wrap(d); row._state = 'new';
    this._rawData.push(row); this._data.push(row);
    if (!silent) { this._rerender(); this._setActive(this._data.length-1, 0); }
  };
  ExcelGrid.prototype._insertAt = function(idx, above) {
    var at = above ? idx : idx + 1;
    var srcRow = this._data[idx];
    var d = {};
    this.columns.forEach(function(c) {
      var v = srcRow ? srcRow.data[c.key] : '';
      d[c.key] = (typeof v === 'string' && v[0] === '=')
        ? adjustFormula(v, at - idx, 0)
        : '';
    });
    var row = this._wrap(d); row._state = 'new';
    this._rawData.splice(at,0,row); this._data.splice(at,0,row); this._rerender();
  };
  ExcelGrid.prototype._deleteRow = function(idx) {
    var row = this._data[idx]; if (!row) return;
    if (row._state === 'new') { this._data.splice(idx,1); this._rawData.splice(this._rawData.indexOf(row),1); }
    else row._state = 'deleted';
    this._rerender();
  };
  ExcelGrid.prototype._dupRow = function(idx) {
    var src = this._data[idx]; if (!src) return;
    var copy = JSON.parse(JSON.stringify(src.data)); delete copy.ID; delete copy.id;
    var row = this._wrap(copy); row._state = 'new';
    this._data.splice(idx+1,0,row); this._rawData.push(row); this._rerender();
  };

  /* ── Sort / Filter ────────────────────────────────────────────────── */
  ExcelGrid.prototype._sort = function(colKey) {
    if (this.sortState.col === colKey) this.sortState.dir = this.sortState.dir==='asc'?'desc':'asc';
    else this.sortState = { col:colKey, dir:'asc' };
    var dir = this.sortState.dir === 'asc' ? 1 : -1;
    this._data.sort(function(a,b) {
      var va=a.data[colKey], vb=b.data[colKey];
      if (typeof va==='number'&&typeof vb==='number') return (va-vb)*dir;
      return String(va||'').localeCompare(String(vb||''),'th')*dir;
    });
    this._render();
  };
  ExcelGrid.prototype._filterInline = function(colKey, val) {
    this.filterVals[colKey] = val; this._applyAllFilters();
  };

  /* ── Column resize ────────────────────────────────────────────────── */
  ExcelGrid.prototype._startResize = function(e, colKey) {
    e.preventDefault(); e.stopPropagation();
    this._resizeDrag = true; this._resizeCol = colKey; this._resizeStartX = e.clientX;
    var col = this.columns.find(function(c){return c.key === colKey;});
    this._resizeStartW = col ? (this.colWidths[colKey]||col.width) : 120;
  };

  /* ── Context menu ─────────────────────────────────────────────────── */
  ExcelGrid.prototype._showCtx = function(x, y, row, col) {
    this._ctxTarget = {row:row, col:col};
    // Clamp to viewport
    var cw = this.ctxMenu.offsetWidth || 190;
    var ch = this.ctxMenu.offsetHeight || 240;
    this.ctxMenu.style.left = Math.min(x, window.innerWidth  - cw - 4) + 'px';
    this.ctxMenu.style.top  = Math.min(y, window.innerHeight - ch - 4) + 'px';
    this.ctxMenu.classList.add('open');
  };
  ExcelGrid.prototype._hideCtx = function() { this.ctxMenu.classList.remove('open'); };
  ExcelGrid.prototype._ctxAct = function(action) {
    var t = this._ctxTarget || {}; this._hideCtx();
    switch (action) {
      case 'copy':        this._copy(null); break;
      case 'paste':       this._pasteFallback(); break;
      case 'ins-above':   this._insertAt(t.row, true); break;
      case 'ins-below':   this._insertAt(t.row, false); break;
      case 'dup':         this._dupRow(t.row); break;
      case 'clear-cells': this._clearSel(); break;
      case 'del':         this._deleteRow(t.row); break;
    }
  };

  /* ── Status bar ───────────────────────────────────────────────────── */
  ExcelGrid.prototype._updateStatus = function() {
    var total = this._data.filter(function(r){return r._state !== 'deleted';}).length;
    var nw  = this._rawData.filter(function(r){return r._state==='new';}).length;
    var mod = this._rawData.filter(function(r){return r._state==='modified';}).length;
    var del = this._rawData.filter(function(r){return r._state==='deleted';}).length;
    var dirty = [];
    if (nw)  dirty.push('<span style="color:#27ae60">+' + nw  + ' ใหม่</span>');
    if (mod) dirty.push('<span style="color:#f39c12">✎ ' + mod + ' แก้ไข</span>');
    if (del) dirty.push('<span style="color:#c0392b">✕ ' + del + ' ลบ</span>');
    this.statusL.innerHTML = total + ' แถว' + (dirty.length ? ' &nbsp;·&nbsp; ' + dirty.join(' &nbsp;·&nbsp; ') : '');
    var ha = this.active ? colLetter(this.active.col) + (this.active.row+1) : '';
    this.statusR.textContent = ha;
  };

  /* ── Save + JSON Panel ────────────────────────────────────────────── */
  ExcelGrid.prototype._saveAndShow = function() {
    this._pendingSave = true;
    if (this._onSave) this._onSave(this.getChanges());
    this._showJsonPanel('all');
  };

  ExcelGrid.prototype._showJsonPanel = function(tab) {
    var uid = this._uid;
    this.jsonOverlay.querySelectorAll('.json-tab').forEach(function(t){
      t.classList.toggle('active', t.dataset.tab === tab);
    });
    var allRows = this._rawData.filter(function(r){return r._state!=='deleted';});
    var newRows = this._rawData.filter(function(r){return r._state==='new';});
    var modRows = this._rawData.filter(function(r){return r._state==='modified';});
    var delRows = this._rawData.filter(function(r){return r._state==='deleted';});
    this.jsonOverlay.querySelector('#'+uid+'BadgeAll').textContent = allRows.length;
    this.jsonOverlay.querySelector('#'+uid+'BadgeNew').textContent = newRows.length;
    this.jsonOverlay.querySelector('#'+uid+'BadgeMod').textContent = modRows.length;
    this.jsonOverlay.querySelector('#'+uid+'BadgeDel').textContent = delRows.length;

    var data, label, payload;
    switch (tab) {
      case 'new':      data=newRows.map(function(r){return r.data;});                                 label='เพิ่มใหม่ '+data.length+' แถว'; break;
      case 'modified': data=modRows.map(function(r){return {_original:r._orig,_updated:r.data};});   label='แก้ไข '+data.length+' แถว'; break;
      case 'deleted':  data=delRows.map(function(r){return r.data;});                                 label='ลบ '+data.length+' แถว'; break;
      default:         data=allRows.map(function(r){return r.data;});                                 label='ทั้งหมด '+data.length+' แถว';
    }
    payload = (tab==='all') ? {total:allRows.length,data:data} : (tab==='modified') ? {changes:data} : {rows:data};

    var pre = this.jsonOverlay.querySelector('#'+uid+'JsonPre');
    pre.innerHTML = data.length
      ? highlightJson(payload)
      : '<div class="json-empty"><div class="json-empty-icon">{ }</div><div>ไม่มีข้อมูล</div></div>';
    this.jsonOverlay.querySelector('#'+uid+'JsonRowsInfo').textContent = label;
    this._currentJsonData = payload; this._currentJsonTab = tab;
    this.jsonOverlay.classList.add('open');
  };

  ExcelGrid.prototype._closeJsonPanel = function() {
    this.jsonOverlay.classList.remove('open');
    if (this._pendingSave) {
      this._pendingSave = false;
      this._rawData = this._rawData.filter(function(r){return r._state!=='deleted';});
      this._rawData.forEach(function(r){r._state='clean'; r._orig=JSON.parse(JSON.stringify(r.data));});
      this._data = this._rawData.slice();
      this._rerender();
    }
  };

  ExcelGrid.prototype._copyJson = function() {
    var uid = this._uid, self = this, text = JSON.stringify(this._currentJsonData, null, 2);
    if (navigator.clipboard) {
      navigator.clipboard.writeText(text).then(function() {
        var btn = self.jsonOverlay.querySelector('#'+uid+'JsonCopy');
        btn.textContent = '✓ Copied!'; btn.classList.add('copied');
        setTimeout(function(){ btn.textContent='📋 Copy JSON'; btn.classList.remove('copied'); }, 2000);
      });
    }
  };

  /* ── Export ───────────────────────────────────────────────────────── */
  ExcelGrid.prototype._exportCSV = function() {
    var self = this, vc = this.columns.filter(function(c){return !c.hidden;});
    var hdr = vc.map(function(c){return '"'+c.label+'"';}).join(',');
    var rows = this._data.filter(function(r){return r._state!=='deleted';}).map(function(row,ri) {
      return vc.map(function(col){var v=self._getDisp(row,ri,col);return '"'+String(v!=null?v:'').replace(/"/g,'""')+'"';}).join(',');
    });
    this._dl([hdr].concat(rows).join('\r\n'), 'export.csv', 'text/csv;charset=utf-8;');
  };
  ExcelGrid.prototype._exportXLS = function() {
    var self = this, vc = this.columns.filter(function(c){return !c.hidden;});
    var hdr = vc.map(function(c){return c.label;}).join('\t');
    var rows = this._data.filter(function(r){return r._state!=='deleted';}).map(function(row,ri) {
      return vc.map(function(col){var v=self._getDisp(row,ri,col);return v!=null?v:'';}).join('\t');
    });
    this._dl([hdr].concat(rows).join('\r\n'), 'export.xls', 'application/vnd.ms-excel');
  };
  ExcelGrid.prototype._dl = function(content, filename, mime) {
    var a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob(['\uFEFF'+content], {type:mime}));
    a.download = filename; a.click(); URL.revokeObjectURL(a.href);
  };

  /* ══════════════════════════════════════════════════════════════════
     Public API
  ══════════════════════════════════════════════════════════════════ */
  ExcelGrid.prototype.getData    = function() {
    return this._rawData.filter(function(r){return r._state!=='deleted';}).map(function(r){return r.data;});
  };
  ExcelGrid.prototype.getChanges = function() {
    return {
      inserted: this._rawData.filter(function(r){return r._state==='new';}).map(function(r){return r.data;}),
      updated:  this._rawData.filter(function(r){return r._state==='modified';}).map(function(r){return {_original:r._orig,_updated:r.data};}),
      deleted:  this._rawData.filter(function(r){return r._state==='deleted';}).map(function(r){return r.data;})
    };
  };
  ExcelGrid.prototype.setData = function(data) {
    this._seed = 0;
    this._rawData = (data||[]).map(this._wrap.bind(this));
    this._data = this._rawData.slice();
    this.sel = null; this.active = null;
    this._render();
  };
  ExcelGrid.prototype.showJsonPanel = function(tab) { this._showJsonPanel(tab||'all'); };
  ExcelGrid.prototype.save         = function() { this._saveAndShow(); };
  ExcelGrid.prototype.exportCSV    = function() { this._exportCSV(); };
  ExcelGrid.prototype.exportExcel  = function() { this._exportXLS(); };
  ExcelGrid.prototype.destroy      = function() {
    document.removeEventListener('mousemove', this._hDocMM);
    document.removeEventListener('mouseup',   this._hDocMU);
    document.removeEventListener('keydown',   this._hDocKD);
    document.removeEventListener('copy',      this._hDocCopy);
    document.removeEventListener('paste',     this._hDocPaste);
    document.removeEventListener('mousedown',  this._hDocClick);
    if (this.colPanel)    this.colPanel.remove();
    if (this.ctxMenu)     this.ctxMenu.remove();
    if (this.jsonOverlay) this.jsonOverlay.remove();
    this.host.innerHTML = '';
  };

  return ExcelGrid;
}));
