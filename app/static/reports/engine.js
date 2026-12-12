/* ============================================================
 * 财务报表核心引擎（DOM 无关）
 * 供「损益表制作」「负债表制作」「财务报表汇总」共用
 * 依赖：window.APP_CONFIG / window.TEMPLATE_BASE64 / 全局 XLSX
 * 逻辑与原 reports/app.js 完全一致，仅去掉界面绑定并参数化。
 * ============================================================ */
(function () {
  'use strict';

  var CFG = window.APP_CONFIG;

  function colToNum(col) {
    var n = 0;
    for (var i = 0; i < col.length; i++) n = n * 26 + (col.charCodeAt(i) - 64);
    return n;
  }
  function numToCol(n) {
    var s = '';
    while (n > 0) { var r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }
  function addr(col, row) { return col + row; }
  function cellValue(ws, address) {
    var c = ws && ws[address];
    return c && c.v !== undefined && c.v !== null ? c.v : null;
  }
  function numValue(cell) {
    if (!cell || cell.v === null || cell.v === undefined || cell.v === '') return null;
    if (typeof cell.v === 'number') return isFinite(cell.v) ? cell.v : null;
    var n = Number(String(cell.v).replace(/,/g, ''));
    return isFinite(n) ? n : null;
  }
  function text(v) { return v === null || v === undefined ? '' : String(v).trim(); }
  function normalizeName(s) {
    var t = text(s);
    (CFG.normalize.replacements || []).forEach(function (pair) { t = t.replace(pair[0], pair[1]); });
    return t;
  }
  function looseName(s) {
    return normalizeName(s)
      .replace(CFG.normalize.looseStripPrefix, '')
      .replace(CFG.normalize.looseStripParen, '');
  }
  function hasOwn(obj, key) { return Object.prototype.hasOwnProperty.call(obj, key); }
  function lookupAlias(name, aliases) {
    var n = normalizeName(name);
    if (hasOwn(aliases, n)) return aliases[n];
    var l = looseName(n);
    var keys = Object.keys(aliases);
    for (var i = 0; i < keys.length; i++) {
      if (looseName(keys[i]) === l) return aliases[keys[i]];
    }
    return undefined;
  }

  function detectMonth(ws, type, fileName) {
    var sc = type === 'balance' ? CFG.balance.source : CFG.income.source;
    var raw = cellValue(ws, sc.dateCell);
    if (raw !== null) {
      var s = String(raw);
      var m = s.match(/(\d{1,2})\s*月/);
      if (m) { var a = +m[1]; if (a >= 1 && a <= 12) return a; }
      m = s.match(/(\d{4})(\d{2})/);
      if (m) { var b = +m[2]; if (b >= 1 && b <= 12) return b; }
      m = s.match(/^\d{1,2}$/);
      if (m) { var c = +m[0]; if (c >= 1 && c <= 12) return c; }
    }
    var groups = String(fileName).match(/\d{1,2}/g) || [];
    for (var i = groups.length - 1; i >= 0; i--) {
      var d = +groups[i];
      if (d >= 1 && d <= 12) return d;
    }
    return null;
  }

  function pickName(ws, cols, row) {
    for (var i = 0; i < cols.length; i++) {
      var v = text(cellValue(ws, addr(cols[i], row)));
      if (v) return v;
    }
    return '';
  }

  function parseBalanceSheet(wb, entry) {
    var ws = wb.Sheets[wb.SheetNames[0]];
    var sc = CFG.balance.source;
    var out = {
      type: 'balance', name: entry.name, fileId: entry.id,
      month: entry.month || detectMonth(ws, 'balance', entry.name),
      asset: [], liab: [], netBases: {}
    };
    for (var r = sc.firstDataRow; r <= sc.lastDataRow; r++) {
      var an = pickName(ws, sc.assetNameCols, r);
      var av = numValue(ws[addr(sc.assetValueCol, r)]);
      var ab = numValue(ws[addr(sc.assetBeginCol || 'D', r)]);
      if (an && !/[:：]$/.test(an) && (av !== null || ab !== null)) {
        out.asset.push({ row: r, name: an, value: av, begin: ab });
      }
      var ln = pickName(ws, sc.liabNameCols, r);
      var lv = numValue(ws[addr(sc.liabValueCol, r)]);
      var lb = numValue(ws[addr(sc.liabBeginCol || 'I', r)]);
      if (ln && !/[:：]$/.test(ln) && (lv !== null || lb !== null)) {
        out.liab.push({ row: r, name: ln, value: lv, begin: lb });
      }
    }
    out.asset.forEach(function (it) {
      var n = normalizeName(it.name);
      if (/净额$/.test(n)) out.netBases[n.replace(/净额$/, '')] = true;
    });
    return out;
  }

  function parseIncomeSheet(wb, entry) {
    var ws = wb.Sheets[wb.SheetNames[0]];
    var sc = CFG.income.source;
    var out = {
      type: 'income', name: entry.name, fileId: entry.id,
      month: entry.month || detectMonth(ws, 'income', entry.name),
      items: []
    };
    for (var r = sc.firstDataRow; r <= sc.lastDataRow; r++) {
      var group = text(cellValue(ws, sc.groupCol + r));
      var prefix = text(cellValue(ws, sc.prefixCol + r));
      var name = text(cellValue(ws, sc.nameCol + r));
      var full = '';
      if (group && group !== '—' && group !== '-') full = group;
      else if (prefix && name) full = prefix + name;
      else if (prefix) full = prefix;
      else if (name) full = name;
      var val = numValue(ws[addr(sc.valueCol, r)]);
      if (full && val !== null) out.items.push({ row: r, name: full, value: val });
    }
    return out;
  }

  function balanceRowMap(ws, start) {
    var bc = CFG.balance.block, tc = CFG.balance.templateCols;
    var map = { asset: {}, liab: {}, start: start };
    for (var r = start + bc.dataStartOffset; r <= start + bc.dataEndOffset; r++) {
      var an = text(cellValue(ws, tc.assetName + r));
      if (an) map.asset[normalizeName(an)] = r;
      var ln = text(cellValue(ws, tc.liabName + r));
      if (ln) map.liab[normalizeName(ln)] = r;
    }
    return map;
  }

  function findTemplateRow(map, targetName) {
    var key = normalizeName(targetName);
    if (map[key]) return map[key];
    var l = looseName(key);
    var keys = Object.keys(map);
    for (var i = 0; i < keys.length; i++) {
      if (looseName(keys[i]) === l) return map[keys[i]];
    }
    return null;
  }

  var BORDER_THIN = { style: 'thin', color: { rgb: 'FF7F7F7F' } };
  var BOX_BORDER = { top: BORDER_THIN, bottom: BORDER_THIN, left: BORDER_THIN, right: BORDER_THIN };

  function frameCell(cell) {
    var s = Object.assign({}, cell.s || {}, { border: BOX_BORDER });
    cell.s = s;
    if (cell.v === null || cell.v === undefined) { cell.t = 's'; cell.v = ''; }
    return cell;
  }

  function rebuildBalanceSheet(ws, months) {
    var bc = CFG.balance.block;
    var tplStart = bc.firstStartRow;
    var proto = [];
    for (var off = 0; off <= bc.dataEndOffset; off++) {
      var row = {};
      for (var c = 1; c <= 8; c++) {
        var srcAddr = XLSX.utils.encode_cell({ r: tplStart + off - 1, c: c - 1 });
        if (ws[srcAddr]) row[c] = Object.assign({}, ws[srcAddr]);
      }
      proto.push(row);
    }
    Object.keys(ws).forEach(function (k) { if (k.charAt(0) !== '!') delete ws[k]; });
    months.forEach(function (m, idx) {
      var start = bc.firstStartRow + bc.step * idx;
      for (var off = 0; off <= bc.dataEndOffset; off++) {
        for (var c = 1; c <= 8; c++) {
          if (!proto[off][c]) continue;
          var cell = Object.assign({}, proto[off][c]);
          if (c === 4 || c === 8) {
            if (off === bc.headerOffset) {
              cell = Object.assign({}, cell, { t: 's', v: m + '月期未数' });
              delete cell.f; delete cell.w;
            } else {
              cell = Object.assign({}, cell, { t: 's', v: '' });
              delete cell.f; delete cell.w;
            }
          }
          frameCell(cell);
          ws[XLSX.utils.encode_cell({ r: start + off - 1, c: c - 1 })] = cell;
        }
      }
      var lastRow = start + bc.dataEndOffset - 1;
      for (var r = start; r <= lastRow; r++) {
        for (var cc = 1; cc <= 8; cc++) {
          var a = XLSX.utils.encode_cell({ r: r - 1, c: cc - 1 });
          if (!ws[a]) ws[a] = frameCell({ t: 's', v: '' });
          else frameCell(ws[a]);
        }
      }
    });
    var finalRow = bc.firstStartRow + bc.step * Math.max(0, months.length - 1) + bc.dataEndOffset;
    ws['!ref'] = 'A1:H' + finalRow;
  }

  function incomeRowMap(ws) {
    var ic = CFG.income, map = {};
    for (var r = ic.dataStartRow; r <= ic.dataEndRow; r++) {
      var n = text(cellValue(ws, ic.nameCol + r));
      if (n) map[normalizeName(n)] = r;
    }
    return map;
  }

  function writeValue(ws, address, value) {
    var old = ws[address];
    var cell = old ? Object.assign({}, old) : { t: 'n' };
    cell.t = 'n'; cell.v = value;
    delete cell.f; delete cell.w;
    ws[address] = cell;
  }
  function blankValue(ws, address) {
    var old = ws[address];
    if (!old) return;
    var cell = Object.assign({}, old, { t: 's', v: '' });
    delete cell.f; delete cell.w;
    ws[address] = cell;
  }

  function groupByMonth(rows) {
    var g = {};
    rows.forEach(function (p) {
      var m = p.month;
      if (!m) return;
      if (!g[m]) g[m] = [];
      g[m].push(p);
    });
    return g;
  }

  function rowPreview(month, file, side, item, target, targetAddr, value, status, note) {
    return {
      month: month + '月', file: file, side: side === 'asset' ? '资产' : '负债权益',
      source: item.name + ' (' + item.row + '行)', target: target || '—',
      cell: targetAddr || '—', value: value === '' ? '' : value, status: status, note: note
    };
  }
  function iPreview(month, file, item, target, cell, value, status, note) {
    return {
      month: month + '月', file: file, side: '损益',
      source: item.name + ' (' + item.row + '行)', target: target || '—',
      cell: cell || '—', value: value === '' ? '' : value, status: status, note: note
    };
  }

  function loadTemplate() {
    var bin = atob(window.TEMPLATE_BASE64);
    var bytes = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    return XLSX.read(bytes, { type: 'array', cellFormula: true, cellStyles: true });
  }

  /**
   * 构建工作簿
   * options: { balance: parsedBalance[], income: parsedIncome[], keepFormula: boolean }
   * 返回 { wb, preview }
   */
  function buildWorkbook(options) {
    var keepFormula = options.keepFormula !== false;
    var wb = loadTemplate();
    var bs = wb.Sheets[CFG.sheets.balance];
    var is = wb.Sheets[CFG.sheets.income];
    var preview = { balance: [], income: [] };
    var bGroup = groupByMonth(options.balance || []);
    var iGroup = groupByMonth(options.income || []);

    /* --- 资产负债表 --- */
    var bMonths = Object.keys(bGroup).map(Number).sort(function (a, b) { return a - b; });
    if (bMonths.length) rebuildBalanceSheet(bs, bMonths);
    bMonths.forEach(function (m, idx) {
      var list = bGroup[m];
      var map = balanceRowMap(bs, CFG.balance.block.firstStartRow + CFG.balance.block.step * idx);
      var tc = CFG.balance.templateCols;
      list.forEach(function (p) {
        ['asset', 'liab'].forEach(function (side) {
          var aliases = side === 'asset' ? CFG.balance.aliasesAsset : CFG.balance.aliasesLiab;
          var valueCol = side === 'asset' ? tc.assetValue : tc.liabValue;
          var beginCol = side === 'asset' ? tc.assetBegin : tc.liabBegin;
          (p[side] || []).forEach(function (it) {
            var n = normalizeName(it.name);
            var base = n.replace(/净额$/, '');
            var isGross = base !== n;
            if (isGross && p.netBases && p.netBases[base]) return;
            var target = lookupAlias(it.name, aliases);
            if (target === undefined && !isGross) target = lookupAlias(base, aliases);
            if (target === undefined) {
              preview.balance.push(rowPreview(m, p.name, side, it, null, null, '', 'warn', '未配置映射'));
              return;
            }
            if (target === null) return;
            var row = findTemplateRow(side === 'asset' ? map.asset : map.liab, target);
            if (!row) {
              preview.balance.push(rowPreview(m, p.name, side, it, target, null, '', 'warn', '模板无对应行'));
              return;
            }
            var targetAddr = addr(valueCol, row);
            writeValue(bs, targetAddr, it.value);
            if (it.begin !== null && it.begin !== undefined) writeValue(bs, addr(beginCol, row), it.begin);
            preview.balance.push(rowPreview(m, p.name, side, it, target, targetAddr, it.value, 'ok', '已写入'));
          });
        });
      });
    });

    /* --- 损益表 --- */
    var ic = CFG.income;
    var iMap = incomeRowMap(is);
    for (var mc = ic.monthFirstCol; mc <= ic.monthLastCol; mc++) {
      var cl = numToCol(mc);
      for (var rr = ic.dataStartRow; rr <= ic.dataEndRow; rr++) blankValue(is, addr(cl, rr));
    }
    Object.keys(iGroup).map(Number).sort(function (a, b) { return a - b; }).forEach(function (m) {
      var list = iGroup[m];
      var p = list[list.length - 1];
      var colNum = ic.monthFirstCol + m - 1;
      if (colNum > ic.monthLastCol) return;
      var colLetter = numToCol(colNum);
      p.items.forEach(function (it) {
        var target = lookupAlias(it.name, ic.aliases);
        if (target === undefined) {
          preview.income.push(iPreview(m, p.name, it, null, colLetter + '列', '', 'warn', '未配置映射'));
          return;
        }
        if (target === null) return;
        var row = findTemplateRow(iMap, target);
        if (!row) {
          preview.income.push(iPreview(m, p.name, it, target, colLetter + '列', '', 'warn', '模板无对应行'));
          return;
        }
        var targetAddr = addr(colLetter, row);
        if (keepFormula && ic.calcFormulas && ic.calcFormulas[row]) {
          var f = ic.calcFormulas[row].replace(/\{col\}/g, colLetter);
          var c = is[targetAddr] ? Object.assign({}, is[targetAddr]) : { t: 'n' };
          c.f = f; c.t = 'n'; delete c.v; delete c.w;
          is[targetAddr] = c;
          preview.income.push(iPreview(m, p.name, it, target, targetAddr, '=' + f, 'formula', '计算行'));
          return;
        }
        writeValue(is, targetAddr, it.value);
        preview.income.push(iPreview(m, p.name, it, target, targetAddr, it.value, 'ok', '已写入'));
      });
    });

    return { wb: wb, preview: preview };
  }

  /** 只保留指定子表（按顺序）；同时清掉指向已删子表的 defined names，避免 Excel 报修复 */
  function keepOnlySheets(wb, names) {
    var originalNames = wb.SheetNames.slice(); // 裁剪前的表名顺序，供定义名称判断
    var kept = {};
    names.forEach(function (n) { if (wb.Sheets[n]) kept[n] = wb.Sheets[n]; });
    wb.Sheets = kept;
    wb.SheetNames = names.filter(function (n) { return !!kept[n]; });
    // 模板里可能带有指向被删子表的定义名称（如打印区域/筛选），清掉以免损坏文件
    var wbn = wb.Workbook;
    if (wbn && wbn.Names) {
      // SheetJS 结构：{ Name, Sheet(索引), Ref }；Sheet 指向被删子表的定义项要清掉
      wbn.Names = wbn.Names.filter(function (nd) {
        if (nd.Sheet === undefined || nd.Sheet === null) return true; // 全局名称保留
        var sn = originalNames[nd.Sheet];
        return !!sn && names.indexOf(sn) >= 0;
      });
    }
  }

  /** 把一个 xlsx 的第一个子表追加进工作簿（用于合并费用汇总表） */
  function appendSheetFromBuffer(wb, buffer, sheetName) {
    var other = XLSX.read(buffer, { type: 'array', cellFormula: true, cellStyles: true });
    var name = other.SheetNames[0];
    XLSX.utils.book_append_sheet(wb, other.Sheets[name], sheetName || name);
  }

  function writeWorkbook(wb) {
    return XLSX.write(wb, { bookType: 'xlsx', type: 'array', cellFormula: true, cellStyles: true });
  }

  function downloadWorkbook(wb, filename) {
    var out = writeWorkbook(wb);
    var blob = new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url; a.download = filename; a.style.display = 'none';
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 1500);
  }

  window.FinEngine = {
    config: CFG,
    detectMonth: detectMonth,
    parseBalanceSheet: parseBalanceSheet,
    parseIncomeSheet: parseIncomeSheet,
    buildWorkbook: buildWorkbook,
    keepOnlySheets: keepOnlySheets,
    appendSheetFromBuffer: appendSheetFromBuffer,
    writeWorkbook: writeWorkbook,
    downloadWorkbook: downloadWorkbook,
    normalizeName: normalizeName,
    lookupAlias: lookupAlias
  };
})();
