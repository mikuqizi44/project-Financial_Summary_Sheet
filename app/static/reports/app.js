/* ============================================================
 * 财务报表批量汇总工具 — 主逻辑
 * 依赖：xlsx.full.min.js / template-base64.js / config.js
 * ============================================================ */
(function () {
  'use strict';

  var CFG = window.APP_CONFIG;
  var state = {
    files: { balance: [], income: [] },
    parsed: { balance: [], income: [] },
    workbook: null,
    preview: { balance: [], income: [] },
    seq: 0
  };

  /* ---------------- 基础工具 ---------------- */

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
    (CFG.normalize.replacements || []).forEach(function (pair) {
      t = t.replace(pair[0], pair[1]);
    });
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
    return undefined; // 未配置，区别于显式 null（跳过）
  }

  /* ---------------- 月份识别 ---------------- */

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

  /* ---------------- 散表解析 ---------------- */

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

  /* ---------------- 模板结构访问 ---------------- */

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

  // 以模板"第一个资产负债表块"为项目样板，按上传月份重建子表。
  // 每个月份一个独立块块（含表头、项目、公式、边框），未导入月份整块删除。
  var BORDER_THIN = { style: 'thin', color: { rgb: 'FF7F7F7F' } };
  var BOX_BORDER = { top: BORDER_THIN, bottom: BORDER_THIN, left: BORDER_THIN, right: BORDER_THIN };

  function frameCell(cell) {
    var s = Object.assign({}, cell.s || {}, { border: BOX_BORDER });
    cell.s = s;
    // 空单元格必须是空字符串，不能是 null（否则导出成非法 XML）
    if (cell.v === null || cell.v === undefined) {
      cell.t = 's'; cell.v = '';
    }
    return cell;
  }

  function rebuildBalanceSheet(ws, months) {
    var bc = CFG.balance.block;
    var tplStart = bc.firstStartRow; // 模板第一个块（1月块）作为唯一项目样板
    var proto = [];
    for (var off = 0; off <= bc.dataEndOffset; off++) {
      var row = {};
      for (var c = 1; c <= 8; c++) {
        var srcAddr = XLSX.utils.encode_cell({ r: tplStart + off - 1, c: c - 1 });
        if (ws[srcAddr]) row[c] = Object.assign({}, ws[srcAddr]);
      }
      proto.push(row);
    }

    // 清空整张子表（含原有 9 个月的数据）
    Object.keys(ws).forEach(function (k) { if (k.charAt(0) !== '!') delete ws[k]; });

    months.forEach(function (m, idx) {
      var start = bc.firstStartRow + bc.step * idx;
      for (var off = 0; off <= bc.dataEndOffset; off++) {
        for (var c = 1; c <= 8; c++) {
          if (!proto[off][c]) continue;
          var cell = Object.assign({}, proto[off][c]);
          if (c === 4 || c === 8) {
            if (off === bc.headerOffset) {
              // 标题行写成 "<m>月期未数"，并清掉模板里的 =D4 之类的公式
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
      // 补齐边框：即使模板某些格子为空，也画出完整外框
      var lastRow = start + bc.dataEndOffset - 1;
      for (var r = start; r <= lastRow; r++) {
        for (var cc = 1; cc <= 8; cc++) {
          var a = XLSX.utils.encode_cell({ r: r - 1, c: cc - 1 });
          if (!ws[a]) {
            ws[a] = frameCell({ t: 's', v: '' });
          } else {
            frameCell(ws[a]);
          }
        }
      }
      // 每块有内容的区域是 start..start+26，确保末行闭合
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

  /* ---------------- 写单元格 ---------------- */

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

  /* ---------------- 构建汇总 ---------------- */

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

  function build() {
    var keepFormula = document.getElementById('optKeepFormula').checked;

    var bin = atob(window.TEMPLATE_BASE64);
    var bytes = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    var wb = XLSX.read(bytes, { type: 'array', cellFormula: true, cellStyles: true });
    var bs = wb.Sheets[CFG.sheets.balance];
    var is = wb.Sheets[CFG.sheets.income];
    if (!bs || !is) throw new Error('模板中找不到目标子表，请检查 config.js 的 sheets 配置');

    var bGroup = groupByMonth(state.parsed.balance);
    var iGroup = groupByMonth(state.parsed.income);
    var months = [];
    Object.keys(bGroup).concat(Object.keys(iGroup)).forEach(function (m) {
      m = +m;
      if (months.indexOf(m) < 0) months.push(m);
    });
    months.sort(function (a, b) { return a - b; });
    if (!months.length) throw new Error('没有可写入的月份，请检查月份识别结果');

    var preview = { balance: [], income: [] };

    /* --- 资产负债表：只保留上传月份，按第一个块的项目样板重建 --- */
    var bMonths = Object.keys(bGroup).map(Number).sort(function (a, b) { return a - b; });
    if (bMonths.length) rebuildBalanceSheet(bs, bMonths);
    bMonths.forEach(function (m, idx) {
      var list = bGroup[m];
      var map = balanceRowMap(bs, CFG.balance.block.firstStartRow + CFG.balance.block.step * idx);
      var tc = CFG.balance.templateCols;
      list.forEach(function (p) {
        if (list.length > 1) log('警告：' + m + '月资产负债表有多个文件（' + p.name + '），以最后一个为准', 'w');
        ['asset', 'liab'].forEach(function (side) {
          var aliases = side === 'asset' ? CFG.balance.aliasesAsset : CFG.balance.aliasesLiab;
          var nameCol = side === 'asset' ? tc.assetName : tc.liabName;
          var valueCol = side === 'asset' ? tc.assetValue : tc.liabValue;
          var beginCol = side === 'asset' ? tc.assetBegin : tc.liabBegin;
          (p[side] || []).forEach(function (it) {
            var n = normalizeName(it.name);
            var base = n.replace(/净额$/, '');
            var isGross = base !== n;
            if (isGross && p.netBases && p.netBases[base]) return; // 毛额让位给净额

            var target = lookupAlias(it.name, aliases);
            if (target === undefined && !isGross) target = lookupAlias(base, aliases);
            if (target === undefined) {
              preview.balance.push(rowPreview(m, p.name, side, it, null, null, '', 'warn', '未配置映射'));
              log('未映射：' + it.name + '（' + m + '月 ' + p.name + '）', 'w');
              return;
            }
            if (target === null) return; // 模板无此项，静默跳过

            var row = findTemplateRow(side === 'asset' ? map.asset : map.liab, target);
            if (!row) {
              preview.balance.push(rowPreview(m, p.name, side, it, target, null, '', 'warn', '模板无对应行'));
              log('模板无对应行：' + it.name + ' → ' + target, 'w');
              return;
            }
            var targetAddr = addr(valueCol, row);
            writeValue(bs, targetAddr, it.value);
            // 年初数也按散表填写（若有）
            if (it.begin !== null && it.begin !== undefined) {
              writeValue(bs, addr(beginCol, row), it.begin);
            }
            preview.balance.push(rowPreview(m, p.name, side, it, target, targetAddr, it.value, 'ok', '已写入'));
          });
        });
      });
    });

    /* --- 损益表汇总：先清空所有月份数据，再只填上传月份 --- */
    var ic = CFG.income;
    var iMap = incomeRowMap(is);
    // 清空全部月份列（未导入月份整列留空、不计算不填充）
    for (var mc = ic.monthFirstCol; mc <= ic.monthLastCol; mc++) {
      var cl = numToCol(mc);
      for (var rr = ic.dataStartRow; rr <= ic.dataEndRow; rr++) blankValue(is, addr(cl, rr));
    }

    Object.keys(iGroup).map(Number).sort(function (a, b) { return a - b; }).forEach(function (m) {
      var list = iGroup[m];
      if (list.length > 1) log('警告：' + m + '月损益表有多个文件（' + list.map(function (x) { return x.name; }).join('、') + '），以最后一个为准', 'w');
      var p = list[list.length - 1];
      var colNum = ic.monthFirstCol + m - 1;
      if (colNum > ic.monthLastCol) {
        log('月份 ' + m + ' 超出模板月份列范围，已跳过', 'e');
        return;
      }
      var colLetter = numToCol(colNum);
      p.items.forEach(function (it) {
        var target = lookupAlias(it.name, ic.aliases);
        if (target === undefined) {
          preview.income.push(iPreview(m, p.name, it, null, colLetter + '列', '', 'warn', '未配置映射'));
          log('未映射：' + it.name + '（' + m + '月 ' + p.name + '）', 'w');
          return;
        }
        if (target === null) return;
        var row = findTemplateRow(iMap, target);
        if (!row) {
          preview.income.push(iPreview(m, p.name, it, target, colLetter + '列', '', 'warn', '模板无对应行'));
          log('模板无对应行：' + it.name + ' → ' + target, 'w');
          return;
        }
        var targetAddr = addr(colLetter, row);
        if (keepFormula && ic.calcFormulas && ic.calcFormulas[row]) {
          // 计算行：按当前月份列重建公式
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

    state.preview = preview;
    state.workbook = wb;
    renderPreview('balance');
    renderPreview('income');
    document.getElementById('btnDownload').disabled = false;
    log('汇总完成：资产负债表 ' + preview.balance.length + ' 项，损益表 ' + preview.income.length + ' 项', 's');
    return wb;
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

  /* ---------------- 渲染 ---------------- */

  // 日志只输出到浏览器控制台，界面不再展示
  function log(msg, cls) {
    if (window.console && console.log) console.log('[汇总工具]', msg);
  }
  function escapeHtml(s) {
    return String(s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }

  function renderFileList() {
    var box = document.getElementById('fileList');
    var all = state.files.balance.concat(state.files.income);
    document.getElementById('fileCount').textContent = all.length + ' 个文件';
    if (!all.length) {
      box.innerHTML = '<div class="empty">尚未导入文件</div>';
      return;
    }
    box.innerHTML = all.map(function (f) {
      var isIncome = f.type === 'income';
      var opts = '';
      for (var m = 1; m <= 12; m++) {
        opts += '<option value="' + m + '"' + (f.month === m ? ' selected' : '') + '>' + m + '月</option>';
      }
      if (!f.month) opts = '<option value="0" selected>未识别</option>' + opts;
      return '<div class="file-row">' +
        '<span class="badge ' + (isIncome ? 'income' : '') + '">' + (isIncome ? '损益' : '负债') + '</span>' +
        '<span class="fname" title="' + escapeHtml(f.name) + '">' + escapeHtml(f.name) + '</span>' +
        '<select data-id="' + f.id + '" title="修改月份">' + opts + '</select>' +
        '<button class="remove" data-id="' + f.id + '" title="移除">×</button>' +
        '</div>';
    }).join('');
  }

  function renderPreview(kind) {
    var box = document.getElementById('tab-' + kind);
    var rows = state.preview[kind];
    if (!rows || !rows.length) {
      box.innerHTML = '<div class="empty">暂无数据</div>';
      return;
    }
    var html = '<div class="table-wrap"><table class="preview"><thead><tr>' +
      '<th>月份</th><th>源文件</th><th>类别</th><th>散表项目</th><th>模板项目</th><th>目标单元格</th><th>写入值 / 公式</th><th>状态</th>' +
      '</tr></thead><tbody>';
    rows.forEach(function (r) {
      var v = typeof r.value === 'number' ? r.value.toLocaleString('zh-CN', { maximumFractionDigits: 2 }) : r.value;
      html += '<tr>' +
        '<td>' + escapeHtml(r.month) + '</td>' +
        '<td class="muted">' + escapeHtml(r.file) + '</td>' +
        '<td>' + escapeHtml(r.side) + '</td>' +
        '<td>' + escapeHtml(r.source) + '</td>' +
        '<td>' + escapeHtml(r.target) + '</td>' +
        '<td>' + escapeHtml(r.cell) + '</td>' +
        '<td class="num">' + escapeHtml(v) + '</td>' +
        '<td><span class="chip ' + r.status + '" title="' + escapeHtml(r.note) + '">' + escapeHtml(r.note) + '</span></td>' +
        '</tr>';
    });
    html += '</tbody></table></div>';
    box.innerHTML = html;
  }

  /* ---------------- 文件导入 ---------------- */

  function addFiles(type, fileList) {
    var arr = Array.from(fileList).filter(function (f) { return /\.(xls|xlsx)$/i.test(f.name); });
    if (!arr.length) { log('未找到有效的 .xls / .xlsx 文件', 'w'); return; }

    var pending = arr.map(function (file) {
      return file.arrayBuffer().then(function (buf) {
        var wb = XLSX.read(buf, { type: 'array', cellFormula: true });
        var entry = {
          id: ++state.seq,
          type: type,
          name: file.name,
          file: file,
          month: detectMonth(wb.Sheets[wb.SheetNames[0]], type, file.name)
        };
        state.files[type].push(entry);
        var parsed = type === 'balance' ? parseBalanceSheet(wb, entry) : parseIncomeSheet(wb, entry);
        entry.month = parsed.month;
        state.parsed[type].push(parsed);
        log('已导入 ' + (type === 'balance' ? '资产负债表' : '损益表') + '：' + file.name +
          (parsed.month ? ' → ' + parsed.month + '月' : ' → 月份未识别，请手动选择'), parsed.month ? 's' : 'w');
      }).catch(function (e) {
        log('读取失败：' + file.name + '（' + e.message + '）', 'e');
      });
    });

    Promise.all(pending).then(function () {
      renderFileList();
      invalidate();
    });
  }

  function invalidate() {
    state.workbook = null;
    state.preview = { balance: [], income: [] };
    document.getElementById('btnDownload').disabled = true;
    document.getElementById('tab-balance').innerHTML = '<div class="empty">导入文件并点击「生成汇总预览」后，这里会显示各月写入明细。</div>';
    document.getElementById('tab-income').innerHTML = '<div class="empty">暂无数据</div>';
  }

  /* ---------------- 事件绑定 ---------------- */

  function bindDropzone(dropId, inputId, type) {
    var dz = document.getElementById(dropId);
    var input = document.getElementById(inputId);
    dz.addEventListener('click', function () { input.click(); });
    input.addEventListener('change', function () {
      addFiles(type, input.files);
      input.value = '';
    });
    ['dragenter', 'dragover'].forEach(function (ev) {
      dz.addEventListener(ev, function (e) { e.preventDefault(); dz.classList.add('dragover'); });
    });
    ['dragleave', 'drop'].forEach(function (ev) {
      dz.addEventListener(ev, function (e) { e.preventDefault(); dz.classList.remove('dragover'); });
    });
    dz.addEventListener('drop', function (e) { addFiles(type, e.dataTransfer.files); });
  }

  document.addEventListener('DOMContentLoaded', function () {
    document.getElementById('versionTag').textContent = 'v' + CFG.version;
    document.getElementById('tplName').textContent = CFG.templateFile;

    bindDropzone('dropBalance', 'fileBalance', 'balance');
    bindDropzone('dropIncome', 'fileIncome', 'income');

    document.getElementById('fileList').addEventListener('change', function (e) {
      if (!e.target.matches('select[data-id]')) return;
      var id = +e.target.getAttribute('data-id');
      var m = +e.target.value;
      var f = state.files.balance.concat(state.files.income).filter(function (x) { return x.id === id; })[0];
      if (!f) return;
      f.month = m || null;
      state.parsed[f.type].forEach(function (p) { if (p.fileId === id) p.month = m || null; });
      invalidate();
      log(f.name + ' 月份已改为 ' + (m ? m + '月' : '未识别'));
    });

    document.getElementById('fileList').addEventListener('click', function (e) {
      if (!e.target.matches('button.remove')) return;
      var id = +e.target.getAttribute('data-id');
      ['balance', 'income'].forEach(function (t) {
        state.files[t] = state.files[t].filter(function (x) { return x.id !== id; });
        state.parsed[t] = state.parsed[t].filter(function (x) { return x.fileId !== id; });
      });
      renderFileList();
      invalidate();
      log('已移除文件 #' + id);
    });

    document.getElementById('btnBuild').addEventListener('click', function () {
      try {
        document.getElementById('btnBuild').disabled = true;
        document.getElementById('progress').hidden = false;
        document.getElementById('progress').textContent = '正在生成…';
        setTimeout(function () {
          try { build(); }
          catch (e) {
            log('生成失败：' + e.message, 'e');
          }
          finally {
            document.getElementById('btnBuild').disabled = false;
            document.getElementById('progress').hidden = true;
          }
        }, 30);
      } catch (e) {
        log('生成失败：' + e.message, 'e');
        document.getElementById('btnBuild').disabled = false;
        document.getElementById('progress').hidden = true;
      }
    });

    document.getElementById('btnDownload').addEventListener('click', function () {
      if (!state.workbook) return;
      var out = XLSX.write(state.workbook, { bookType: 'xlsx', type: 'array', cellFormula: true, cellStyles: true });
      var blob = new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      var url = URL.createObjectURL(blob);
      var a = document.createElement('a');
      a.href = url;
      a.download = '创振财务报表汇总-' + new Date().toISOString().slice(0, 10) + '.xlsx';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(function () { URL.revokeObjectURL(url); }, 1000);
      log('已下载汇总工作簿', 's');
    });

    document.getElementById('btnReset').addEventListener('click', function () {
      state.files = { balance: [], income: [] };
      state.parsed = { balance: [], income: [] };
      state.workbook = null;
      state.preview = { balance: [], income: [] };
      renderFileList();
      invalidate();
      log('已清空');
    });

    document.querySelectorAll('.tab').forEach(function (tab) {
      tab.addEventListener('click', function () {
        document.querySelectorAll('.tab').forEach(function (t) { t.classList.remove('active'); });
        document.querySelectorAll('.tab-pane').forEach(function (p) { p.classList.remove('active'); });
        tab.classList.add('active');
        document.getElementById('tab-' + tab.getAttribute('data-tab')).classList.add('active');
      });
    });

    // 导入清单变化后控制"生成"按钮可用性
    var origRender = renderFileList;
    renderFileList = function () {
      origRender();
      var all = state.files.balance.concat(state.files.income);
      document.getElementById('btnBuild').disabled = !all.length;
    };
    renderFileList();

    log('就绪。模板：' + CFG.templateFile, 's');
  });

  /* 调试 / 二次封装接口：可在浏览器控制台或自动化测试中直接调用 */
  window.__FIN_TEST__ = {
    state: state,
    build: build,
    addParsed: function (type, parsed) { state.parsed[type].push(parsed); },
    parseBalanceSheet: parseBalanceSheet,
    parseIncomeSheet: parseIncomeSheet,
    detectMonth: detectMonth,
    normalizeName: normalizeName,
    lookupAlias: lookupAlias
  };
})();
