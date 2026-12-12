/* 创振财务工作台：左侧导航 + 五个制作模块。费用流程调用本机 API，报表流程用 FinEngine。 */
(function () {
  'use strict';

  var E = window.FinEngine;
  var $ = function (id) { return document.getElementById(id); };

  var state = {
    year: '', files: [], mappings: [], preset_count: 0, preset_source: '',
    detail_count: 0, gaps: [], gap_count: 0, summary: [],
    detail_preview: []
  };
  var mappingDraft = [];
  var draftSeq = 0;
  var toastTimer = null;

  // 两个报表模块各自的文件与结果（跨模块复用，供「财务报表汇总」合并）
  var reportState = {
    income: { files: [], parsed: [], wb: null, preview: [] },
    balance: { files: [], parsed: [], wb: null, preview: [] }
  };
  var combinedWb = null;

  /* ---------------- 通用工具 ---------------- */
  function esc(v) {
    return String(v === null || v === undefined ? '' : v)
      .replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }
  function toast(msg, error) {
    var box = $('toast');
    box.textContent = msg;
    box.className = error ? 'toast error' : 'toast';
    box.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { box.hidden = true; }, 6500);
  }
  async function api(path, options) {
    var res = await fetch(path, options);
    var data;
    try { data = await res.json(); } catch (e) { throw new Error('服务返回异常（' + res.status + '）'); }
    if (!data.ok) {
      var err = new Error(data.message || '请求失败');
      err.data = data;
      throw err;
    }
    return data;
  }
  function jsonBody(body, method) {
    return { method: method || 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) };
  }
  async function downloadFile(path) {
    var res = await fetch(path);
    var type = res.headers.get('content-type') || '';
    if (type.indexOf('application/json') >= 0) {
      var d = await res.json();
      var e = new Error(d.message || '导出失败'); e.data = d; throw e;
    }
    if (!res.ok) throw new Error('下载失败（' + res.status + '）');
    var cd = res.headers.get('content-disposition') || '';
    var m = cd.match(/filename\*=UTF-8''([^;]+)/i) || cd.match(/filename="?([^";]+)"?/i);
    var name = m ? decodeURIComponent(m[1]) : '导出文件.xlsx';
    var url = URL.createObjectURL(await res.blob());
    var a = document.createElement('a');
    a.href = url; a.download = name; a.style.display = 'none';
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 2000);
    return name;
  }
  function num(v) { return typeof v === 'number' ? v.toLocaleString('zh-CN', { maximumFractionDigits: 2 }) : v; }

  /* ---------------- 历史记录（localStorage） ---------------- */
  var HISTORY_KEY = 'cz_finance_history';
  function historyAdd(type, filename) {
    var list = [];
    try { list = JSON.parse(localStorage.getItem(HISTORY_KEY) || '[]'); } catch (e) { list = []; }
    list.unshift({ time: new Date().toLocaleString('zh-CN'), type: type, filename: filename });
    localStorage.setItem(HISTORY_KEY, JSON.stringify(list.slice(0, 200)));
  }
  function historyRender() {
    var list = [];
    try { list = JSON.parse(localStorage.getItem(HISTORY_KEY) || '[]'); } catch (e) { list = []; }
    var tbody = $('historyTable').querySelector('tbody');
    tbody.innerHTML = list.length
      ? list.map(function (r) {
          return '<tr><td>' + esc(r.time) + '</td><td>' + esc(r.type) + '</td><td>' + esc(r.filename) + '</td></tr>';
        }).join('')
      : '<tr><td colspan="3" class="empty">还没有导出记录</td></tr>';
  }

  /* ---------------- 导航切换 ---------------- */
  function showView(view) {
    // 费用子项（expense-plain / expense-mapped）共用主视图 view-expense
    var isExpense = view.indexOf('expense') === 0;
    var mainView = isExpense ? 'expense' : view;
    document.querySelectorAll('.view').forEach(function (v) { v.hidden = (v.id !== 'view-' + mainView); });
    document.querySelectorAll('.nav-item, .nav-sub button, .nav-group-head').forEach(function (b) { b.classList.remove('active'); });
    var navBtn = document.querySelector('.nav-item[data-view="' + view + '"], .nav-sub button[data-view="' + view + '"]');
    if (navBtn) navBtn.classList.add('active');

    if (isExpense) {
      $('expenseGroupBtn').classList.add('active');
      $('expenseCaret').classList.add('open');
      $('expenseSub').classList.add('open');
      var sub = view === 'expense-plain' ? 'expense-plain' : 'expense-mapped';
      switchSubTab(sub);
    }
    if (view === 'history') historyRender();
    if (view === 'combined') renderComboStatus();
    if (view === 'guide' && (state.year || state.files.length)) syncYearInputs();
  }
  function switchSubTab(sub) {
    document.querySelectorAll('.sub-tab').forEach(function (b) { b.classList.toggle('active', b.dataset.sub === sub); });
    $('sub-expense-plain').hidden = (sub !== 'expense-plain');
    $('sub-expense-mapped').hidden = (sub !== 'expense-mapped');
    document.querySelectorAll('.nav-sub button').forEach(function (b) {
      b.classList.toggle('active', b.dataset.view === sub);
    });
  }

  /* ---------------- 损益表 / 负债表制作（共用逻辑） ---------------- */
  function bindReportModule(cfg) {
    var drop = $(cfg.drop), input = $(cfg.input), type = cfg.type;
    var st = reportState[type];

    drop.addEventListener('click', function () { input.click(); });
    input.addEventListener('change', function () { addReportFiles(cfg, input.files); input.value = ''; });
    ['dragenter', 'dragover'].forEach(function (ev) {
      drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add('dragover'); });
    });
    ['dragleave', 'drop'].forEach(function (ev) {
      drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove('dragover'); });
    });
    drop.addEventListener('drop', function (e) { addReportFiles(cfg, e.dataTransfer.files); });

    $(cfg.list).addEventListener('change', function (e) {
      if (!e.target.matches('select[data-id]')) return;
      var id = +e.target.dataset.id, m = +e.target.value;
      st.files.forEach(function (f) { if (f.id === id) f.month = m || null; });
      st.parsed.forEach(function (p) { if (p.fileId === id) p.month = m || null; });
      st.wb = null; $(cfg.download).disabled = true;
    });
    $(cfg.list).addEventListener('click', function (e) {
      if (!e.target.matches('button.remove')) return;
      var id = +e.target.dataset.id;
      st.files = st.files.filter(function (f) { return f.id !== id; });
      st.parsed = st.parsed.filter(function (p) { return p.fileId !== id; });
      renderReportFiles(cfg);
      invalidateReport(cfg);
    });
    $(cfg.build).addEventListener('click', function () { buildReport(cfg); });
    $(cfg.download).addEventListener('click', function () { downloadReport(cfg); });
    $(cfg.reset).addEventListener('click', function () {
      st.files = []; st.parsed = []; st.wb = null; st.preview = [];
      renderReportFiles(cfg); invalidateReport(cfg);
    });
  }

  function addReportFiles(cfg, fileList) {
    var st = reportState[cfg.type];
    var arr = Array.prototype.slice.call(fileList).filter(function (f) { return /\.(xls|xlsx)$/i.test(f.name); });
    if (!arr.length) { toast('未找到有效的 .xls / .xlsx 文件', true); return; }
    var pending = arr.map(function (file) {
      return file.arrayBuffer().then(function (buf) {
        var wb = XLSX.read(buf, { type: 'array', cellFormula: true });
        var ws = wb.Sheets[wb.SheetNames[0]];
        var entry = {
          id: (reportState.seq = (reportState.seq || 0) + 1), name: file.name,
          month: E.detectMonth(ws, cfg.type, file.name)
        };
        st.files.push(entry);
        var parsed = cfg.type === 'balance'
          ? E.parseBalanceSheet(wb, entry) : E.parseIncomeSheet(wb, entry);
        entry.month = parsed.month;
        st.parsed.push(parsed);
      }).catch(function (e) { toast('读取失败：' + file.name + '（' + e.message + '）', true); });
    });
    Promise.all(pending).then(function () {
      renderReportFiles(cfg);
      invalidateReport(cfg);
      toast('已导入 ' + arr.length + ' 个文件');
    });
  }

  function renderReportFiles(cfg) {
    var st = reportState[cfg.type], box = $(cfg.list);
    if (!st.files.length) { box.innerHTML = '<div class="empty">尚未导入文件</div>'; return; }
    box.innerHTML = st.files.map(function (f) {
      var opts = '';
      for (var m = 1; m <= 12; m++) opts += '<option value="' + m + '"' + (f.month === m ? ' selected' : '') + '>' + m + '月</option>';
      if (!f.month) opts = '<option value="0" selected>未识别</option>' + opts;
      return '<div class="file-row"><span class="badge">' + (cfg.type === 'balance' ? '负债' : '损益') + '</span>' +
        '<span class="fname" title="' + esc(f.name) + '">' + esc(f.name) + '</span>' +
        '<select data-id="' + f.id + '">' + opts + '</select>' +
        '<button class="remove" data-id="' + f.id + '" title="移除">×</button></div>';
    }).join('');
  }

  function invalidateReport(cfg) {
    var st = reportState[cfg.type];
    st.wb = null;
    $(cfg.download).disabled = true;
    $(cfg.build).disabled = !st.files.length;
    $(cfg.preview).innerHTML = '<div class="empty">导入文件并点「生成预览」后显示</div>';
    $(cfg.count).textContent = '';
  }

  function buildReport(cfg) {
    var st = reportState[cfg.type];
    var opts = { balance: [], income: [], keepFormula: true };
    if (cfg.type === 'balance') {
      opts.balance = st.parsed;
      if ($('incKeepFormula')) opts.keepFormula = $('incKeepFormula').checked;
    } else {
      opts.income = st.parsed;
    }
    try {
      var built = E.buildWorkbook(opts);
      E.keepOnlySheets(built.wb, [cfg.sheet]);
      st.wb = built.wb;
      st.preview = cfg.type === 'balance' ? built.preview.balance : built.preview.income;
      renderReportPreview(cfg, st.preview);
      $(cfg.download).disabled = false;
      $(cfg.count).textContent = '（' + st.preview.length + ' 项）';
      toast('生成完成：' + st.preview.length + ' 项写入');
      renderComboStatus();
    } catch (e) { toast('生成失败：' + e.message, true); }
  }

  function renderReportPreview(cfg, rows) {
    var box = $(cfg.preview);
    if (!rows || !rows.length) { box.innerHTML = '<div class="empty">暂无数据</div>'; return; }
    var html = '<div class="table-wrap"><table><thead><tr><th>月份</th><th>源文件</th><th>类别</th><th>散表项目</th><th>模板项目</th><th>单元格</th><th>写入值/公式</th><th>状态</th></tr></thead><tbody>';
    rows.forEach(function (r) {
      html += '<tr><td>' + esc(r.month) + '</td><td>' + esc(r.file) + '</td><td>' + esc(r.side) + '</td>' +
        '<td>' + esc(r.source) + '</td><td>' + esc(r.target) + '</td><td>' + esc(r.cell) + '</td>' +
        '<td class="num">' + esc(num(r.value)) + '</td><td><span class="chip ' + r.status + '">' + esc(r.note) + '</span></td></tr>';
    });
    box.innerHTML = html + '</tbody></table></div>';
  }

  function downloadReport(cfg) {
    var st = reportState[cfg.type];
    if (!st.wb) { toast('请先生成预览', true); return; }
    var d = new Date().toISOString().slice(0, 10);
    var name = (cfg.type === 'balance' ? '创振资产负债表汇总-' : '创振损益表汇总-') + d + '.xlsx';
    E.downloadWorkbook(st.wb, name);
    historyAdd(cfg.type === 'balance' ? '负债表制作' : '损益表制作', name);
  }

  /* ---------------- 费用汇总：后端状态与文件 ---------------- */
  async function loadState(skipDraft) {
    var d = await api('/api/state');
    state = d.state;
    syncYearInputs();
    renderPlainStats();
    renderMappedStats();
    renderFilesModal();
    renderGaps();
    if (!skipDraft) syncMappingDraft();
    if (!$('mappingModal').hidden) renderMappingTable();
    renderMapPreview();
    renderPlainPreview();
  }

  function syncYearInputs() {
    $('plainYear').value = state.year || '';
    $('mapYear').value = state.year || '';
    $('plainYearHint').textContent = state.year ? '当前汇总年份已生效' : '请先填写并保存汇总年份';
    $('mapYearHint').textContent = state.year ? '当前汇总年份已生效' : '请先填写并保存汇总年份';
  }
  async function saveYear(inputId) {
    try {
      var d = await api('/api/settings/year', jsonBody({ year: $(inputId).value }));
      await loadState();
      toast('年份已保存：' + d.year);
    } catch (e) { toast(e.message, true); }
  }
  function renderPlainStats() {
    var sel = state.files.filter(function (f) { return f.selected; }).length;
    $('plainStats').innerHTML = [
      '已导入文件 <b>' + state.files.length + '</b>', '参与计算 <b>' + sel + '</b>',
      '明细行 <b>' + state.detail_count + '</b>'
    ].map(function (t) { return '<span class="stat">' + t + '</span>'; }).join('');
    $('plainImportHint').textContent = state.files.length ? '已导入 ' + state.files.length + ' 个文件，勾选 ' + sel + ' 个参与计算' : '仅读取你选择的文件';
    $('plainParse').disabled = !state.files.length;
  }
  function renderMappedStats() {
    $('mapStats').innerHTML = [
      '已导入文件 <b>' + state.files.length + '</b>',
      '明细行 <b>' + state.detail_count + '</b>',
      '待填手工分类 <b style="color:' + (state.gap_count ? '#b45309' : '#059669') + '">' + state.gap_count + '</b>',
      '映射规则 <b>' + state.mappings.length + '</b>',
      '固定模版 <b>' + (state.preset_count || 0) + '</b> 条'
    ].map(function (t) { return '<span class="stat">' + t + '</span>'; }).join('');
    $('mapPresetHint').textContent = '当前固定模版：' +
      (state.preset_source === 'saved' ? '你上次保存的模版' : '内置 Sheet3 模版') + '（' + (state.preset_count || 0) + ' 条）';
  }
  function categoryOptions(sel) {
    return '<option value="">未识别</option>' + ['财务费用', '经营费用', '管理费用', '销售费用'].map(function (c) {
      return '<option value="' + c + '"' + (c === sel ? ' selected' : '') + '>' + c + '</option>';
    }).join('');
  }
  function renderFilesModal() {
    var tbody = $('filesTable').querySelector('tbody');
    if (!state.files.length) {
      tbody.innerHTML = '<tr><td colspan="7" class="empty">还没有文件，点下方「＋ 添加单个文件」导入</td></tr>';
    } else {
      tbody.innerHTML = state.files.map(function (f) {
        var cls = f.read_status === '读取成功' ? 'style="color:#059669"'
          : f.read_status === '读取失败' ? 'style="color:#b91c1c"' : 'style="color:#b45309"';
        return '<tr><td><input type="checkbox" class="file-check" data-id="' + f.id + '"' + (f.selected ? ' checked' : '') + '></td>' +
          '<td title="' + esc(f.rel_path) + '">' + esc(f.file_name) + '</td>' +
          '<td><select class="file-category" data-id="' + f.id + '">' + categoryOptions(f.category) + '</select></td>' +
          '<td><input type="number" class="file-month" data-id="' + f.id + '" min="1" max="12" value="' + (f.month || '') + '" style="width:60px"></td>' +
          '<td ' + cls + '>' + esc(f.read_status) + '</td><td class="hint">' + esc(f.note || '') + '</td>' +
          '<td><button class="btn btn-text file-delete" data-id="' + f.id + '">删除</button></td></tr>';
      }).join('');
    }
    $('filesModalHint').textContent = state.files.length ? '共 ' + state.files.length + ' 个文件' : '';
  }
  async function uploadFiles(input, keepRelative) {
    if (!input.files || !input.files.length) return;
    var form = new FormData();
    Array.prototype.slice.call(input.files).forEach(function (f) {
      form.append('files', f, keepRelative ? (f.webkitRelativePath || f.name) : f.name);
    });
    try {
      var d = await api('/api/import/files', { method: 'POST', body: form });
      await loadState(true);
      toast('导入完成：' + d.files.length + ' 个文件' + (d.skipped.length ? '，跳过 ' + d.skipped.length + ' 个' : ''));
    } catch (e) { toast(e.message, true); }
    input.value = '';
  }
  function bindFileImport(prefix) {
    $(prefix + 'ImportFolder').onclick = function () { $(prefix + 'FolderInput').click(); };
    $(prefix + 'ImportFiles').onclick = function () { $(prefix + 'FilesInput').click(); };
    $(prefix + 'FolderInput').onchange = function (e) { uploadFiles(e.target, true); };
    $(prefix + 'FilesInput').onchange = function (e) { uploadFiles(e.target, false); };
    $(prefix + 'ViewFiles').onclick = function () { $('filesModal').hidden = false; renderFilesModal(); };
    $(prefix + 'SaveYear').onclick = function () { saveYear(prefix + 'Year'); };
  }

  function renderGaps() {
    var tbody = $('mapGapsTable').querySelector('tbody');
    var gaps = state.gaps || [];
    $('mapGapsHint').textContent = gaps.length
      ? '以下 ' + gaps.length + ' 个明细科目还没有手工表分类，请点「2 · 手工分类」补全；补全前不能导出。'
      : '所有参与计算的明细科目都有手工表分类，可以直接导出。';
    tbody.innerHTML = gaps.length
      ? gaps.map(function (g) {
          return '<tr><td>' + esc(g.subject) + '</td><td>' + esc(g.category) + '</td><td>' + g.row_count + '</td><td class="num">' + Number(g.amount).toFixed(2) + '</td></tr>';
        }).join('')
      : '<tr><td colspan="4" class="empty">没有缺失项</td></tr>';
  }
  function renderMapPreview() {
    var data = state.summary || [];
    var table = $('mapPreviewTable');
    var months = Array.from({ length: 12 }, function (_, i) { return (i + 1) + '月'; });
    table.querySelector('thead').innerHTML = '<tr><th>序号</th><th>费用大类</th><th>手工表分类</th><th>年度合计</th>' + months.map(function (m) { return '<th>' + m + '</th>'; }).join('') + '</tr>';
    if (!data.length) {
      table.querySelector('tbody').innerHTML = '<tr><td colspan="16" class="empty">尚无已分类数据</td></tr>';
      return;
    }
    var rows = data.map(function (r) {
      return [r.seq, r.major, r.class_name, Number(r.year_total).toFixed(2)]
        .concat(r.months.map(function (v) { return v ? Number(v).toFixed(2) : '-'; }));
    });
    table.querySelector('tbody').innerHTML = rows.map(function (r) {
      return '<tr>' + r.map(function (v, i) { return '<td class="' + (i >= 3 ? 'num' : '') + '">' + esc(v) + '</td>'; }).join('') + '</tr>';
    }).join('');
  }

  function renderPlainPreview() {
    var data = (state.detail_preview || []).slice(0, 150);
    var table = $('plainPreviewTable');
    if (!table) return;
    table.querySelector('thead').innerHTML =
      '<tr><th>年份</th><th>月份</th><th>期间</th><th>费用类别</th><th>明细科目</th><th>映射科目（手工表分类）</th><th>本期发生额</th><th>源文件名称</th></tr>';
    if (!data.length) {
      table.querySelector('tbody').innerHTML = '<tr><td colspan="8" class="empty">尚无明细数据，请先解析费用散表</td></tr>';
      return;
    }
    table.querySelector('tbody').innerHTML = data.map(function (d) {
      var cells = [d.year, d.month, d.period, d.category, d.subject,
        d.class_name || '—', num(d.amount), d.source_file];
      return '<tr>' + cells.map(function (v, i) {
        return '<td class="' + (i === 6 ? 'num' : '') + '">' + esc(v) + '</td>';
      }).join('') + '</tr>';
    }).join('');
  }

  /* ---------------- 手工分类弹窗（逻辑与旧版一致） ---------------- */
  function syncMappingDraft() {
    mappingDraft = state.mappings.map(function (m) {
      return { _key: 's' + m.id, id: m.id, subject: m.subject, class_name: m.class_name, major: m.major };
    });
  }
  function nextDraftKey() { draftSeq += 1; return 'n' + Date.now() + '_' + draftSeq; }
  function renderMappingTable(invalidIds) {
    var tbody = $('mapEditTable').querySelector('tbody');
    if (!mappingDraft.length) {
      tbody.innerHTML = '<tr><td colspan="4" class="empty">映射表为空，点「＋ 添加行」或批量导入</td></tr>';
      return;
    }
    var invalid = invalidIds || [];
    tbody.innerHTML = mappingDraft.map(function (m) {
      var mark = invalid.indexOf(m._key) >= 0 ? ' style="background:#fef2f2"' : '';
      return '<tr' + mark + '>' +
        '<td><input type="text" class="map-field" data-key="' + m._key + '" data-field="subject" value="' + esc(m.subject) + '" style="width:100%" placeholder="明细科目"></td>' +
        '<td><input type="text" class="map-field" data-key="' + m._key + '" data-field="class_name" value="' + esc(m.class_name) + '" style="width:100%" placeholder="留空则不能完成"></td>' +
        '<td><input type="text" class="map-field" data-key="' + m._key + '" data-field="major" value="' + esc(m.major) + '" style="width:100%" placeholder="财务/经营/管理/销售费用"></td>' +
        '<td><button class="btn btn-text map-delete" data-key="' + m._key + '">删除</button></td></tr>';
    }).join('');
  }
  async function exitMapping() {
    var invalid = mappingDraft.filter(function (m) {
      return !String(m.subject || '').trim() || !String(m.class_name || '').trim();
    }).map(function (m) { return m._key; });
    if (invalid.length) {
      renderMappingTable(invalid);
      toast('还有 ' + invalid.length + ' 行「明细科目 / 手工表分类」为空，已标红；补全后再完成', true);
      return;
    }
    try {
      var rows = mappingDraft.map(function (m) {
        return { subject: String(m.subject).trim(), class_name: String(m.class_name).trim(), major: String(m.major || '').trim() };
      });
      var d = await api('/api/mappings/save-all', jsonBody({ rows: rows }));
      $('mappingModal').hidden = true;
      await loadState();
      toast('手工分类已保存：' + d.saved + ' 条');
    } catch (e) { toast(e.message, true); }
  }
  async function openMapping() {
    try {
      await api('/api/mappings/refresh', { method: 'POST' });
      await loadState(true);
      syncMappingDraft();
      renderMappingTable();
      $('mappingModal').hidden = false;
    } catch (e) { toast(e.message, true); }
  }

  /* ---------------- 财务报表汇总 ---------------- */
  function renderComboStatus() {
    var b = reportState.balance.files.length, i = reportState.income.files.length;
    var g = state.gap_count || 0;
    $('comboStatus').innerHTML =
      '<div class="combo-card"><b>创振-损益表汇总</b><span class="state ' + (i ? 'ok' : 'bad') + '">' + (i ? '已导入 ' + i + ' 个散表' : '未导入散表') + '</span></div>' +
      '<div class="combo-card"><b>创振-资产负债表</b><span class="state ' + (b ? 'ok' : 'bad') + '">' + (b ? '已导入 ' + b + ' 个散表' : '未导入散表') + '</span></div>' +
      '<div class="combo-card"><b>费用汇总表</b><span class="state ' + (g === 0 && state.detail_count ? 'ok' : 'bad') + '">' +
        (state.detail_count ? (g === 0 ? '已解析，分类齐全' : '还有 ' + g + ' 个科目缺分类') : '未解析费用明细') + '</span></div>';
  }
  async function buildCombined() {
    try {
      if (!reportState.income.parsed.length && !reportState.balance.parsed.length) {
        toast('请先在「损益表制作」或「负债表制作」里导入散表', true); return;
      }
      if (!state.detail_count) { toast('请先在费用汇总表里解析明细', true); return; }
      if (state.gap_count > 0) { toast('还有 ' + state.gap_count + ' 个科目缺手工分类，请先补全', true); return; }

      var built = E.buildWorkbook({
        balance: reportState.balance.parsed, income: reportState.income.parsed, keepFormula: true
      });
      E.keepOnlySheets(built.wb, ['创振-资产负债表', '创振-损益表汇总']);

      // 费用汇总表来自后端导出的 xlsx，读取后作为第三个子表追加
      var res = await fetch('/api/export/summary');
      if (!res.ok) {
        var d = await res.json().catch(function () { return {}; });
        throw new Error(d.message || '费用汇总表导出失败');
      }
      E.appendSheetFromBuffer(built.wb, await res.arrayBuffer(), '费用汇总表');

      combinedWb = built.wb;
      $('comboDownload').disabled = false;
      var rows = built.preview.balance.length + built.preview.income.length;
      $('comboPreview').innerHTML = '<div class="hint-box">已生成 ' + built.wb.SheetNames.length + ' 个子表：' +
        built.wb.SheetNames.join(' / ') + '；报表写入 ' + rows + ' 项。点「下载汇总工作簿」保存。</div>';
      toast('汇总工作簿已生成');
    } catch (e) { toast('生成失败：' + e.message, true); }
  }
  function downloadCombined() {
    if (!combinedWb) { toast('请先生成汇总工作簿', true); return; }
    var name = '创振财务报表汇总-' + new Date().toISOString().slice(0, 10) + '.xlsx';
    E.downloadWorkbook(combinedWb, name);
    historyAdd('财务报表汇总', name);
  }

  /* ---------------- 事件绑定 ---------------- */
  function bind() {
    document.querySelectorAll('.nav-item[data-view], .nav-sub button[data-view], .guide-card[data-goto]').forEach(function (b) {
      b.addEventListener('click', function () { showView(b.dataset.view || b.dataset.goto); });
    });
    $('expenseGroupBtn').addEventListener('click', function () {
      var sub = $('expenseSub');
      sub.classList.toggle('open');
      $('expenseCaret').classList.toggle('open', sub.classList.contains('open'));
    });
    document.querySelectorAll('.sub-tab').forEach(function (b) {
      b.addEventListener('click', function () { switchSubTab(b.dataset.sub); });
    });

    bindReportModule({
      type: 'income', drop: 'incDrop', input: 'incInput', list: 'incList', build: 'incBuild',
      download: 'incDownload', reset: 'incReset', preview: 'incPreview', count: 'incCount', sheet: '创振-损益表汇总'
    });
    bindReportModule({
      type: 'balance', drop: 'balDrop', input: 'balInput', list: 'balList', build: 'balBuild',
      download: 'balDownload', reset: 'balReset', preview: 'balPreview', count: 'balCount', sheet: '创振-资产负债表'
    });

    bindFileImport('plain');
    bindFileImport('map');

    $('plainParse').onclick = async function () {
      try {
        var d = await api('/api/parse', { method: 'POST' });
        var name = await downloadFile('/api/export/details');
        await loadState(true);
        $('plainPreviewBox').open = true;
        toast('解析 ' + d.count + ' 行明细，已下载：' + name);
        historyAdd('无手工类汇总表', name);
      } catch (e) { toast(e.message, true); }
    };
    $('mapParse').onclick = async function () {
      try {
        var d = await api('/api/parse', { method: 'POST' });
        var r = await api('/api/mappings/refresh', { method: 'POST' });
        await loadState();
        toast('解析 ' + d.count + ' 行；补充 ' + r.added + ' 条待分类科目；当前缺分类 ' + (state.gap_count) + ' 条');
      } catch (e) { toast(e.message, true); }
    };
    $('mapOpenMapping').onclick = openMapping;
    $('mapExport').onclick = async function () {
      if (state.gap_count > 0) {
        $('mapGapsPanel').hidden = false;
        renderGaps();
        toast('还有 ' + state.gap_count + ' 个明细科目没有手工表分类，已停下：请先补全', true);
        return;
      }
      try {
        var name = await downloadFile('/api/export/summary');
        $('mapPreviewBox').open = true;
        await loadState(true);
        toast('月度汇总表已下载：' + name);
        historyAdd('手工类月度汇总表', name);
      } catch (e) {
        if (e.data && e.data.code === 'MAPPING_INCOMPLETE') {
          $('mapGapsPanel').hidden = false; await loadState(true); renderGaps();
        }
        toast(e.message, true);
      }
    };

    /* 文件明细弹窗交互 */
    $('filesClose').onclick = function () { $('filesModal').hidden = true; };
    $('filesAddBtn').onclick = function () { $('filesAddInput').click(); };
    $('filesAddInput').onchange = function (e) { uploadFiles(e.target, false); };
    $('filesTable').addEventListener('change', async function (e) {
      var el = e.target, id = el.dataset.id;
      if (!id) return;
      var body = null;
      if (el.classList.contains('file-check')) body = { selected: el.checked };
      else if (el.classList.contains('file-category')) body = { category: el.value };
      else if (el.classList.contains('file-month')) body = { month: el.value };
      if (body) {
        try { await api('/api/files/' + id, jsonBody(body, 'PUT')); await loadState(true); }
        catch (err) { toast(err.message, true); }
      }
    });
    $('filesTable').addEventListener('click', async function (e) {
      if (!e.target.classList.contains('file-delete')) return;
      try { await api('/api/files/' + e.target.dataset.id, { method: 'DELETE' }); await loadState(true); }
      catch (err) { toast(err.message, true); }
    });

    /* 手工分类弹窗交互 */
    $('mapModalDone').onclick = exitMapping;
    $('mapModalX').onclick = exitMapping;
    $('mapLoadPreset').onclick = async function () {
      try {
        var d = await api('/api/preset/apply', { method: 'POST' });
        await loadState();
        syncMappingDraft(); renderMappingTable();
        toast('已加载固定模版：新增 ' + d.added + '、更新 ' + d.updated + ' 条');
      } catch (e) { toast(e.message, true); }
    };
    $('mapSavePreset').onclick = async function () {
      var rows = mappingDraft.map(function (m) {
        return { subject: String(m.subject || '').trim(), class_name: String(m.class_name || '').trim(), major: String(m.major || '').trim() };
      });
      try {
        var d = await api('/api/preset/save', jsonBody({ rows: rows }));
        await loadState(true);
        toast('固定模版已保存：' + d.saved + ' 条');
      } catch (e) { toast(e.message, true); }
    };
    $('mapBatchBtn').onclick = function () { $('mapBatchInput').click(); };
    $('mapBatchInput').onchange = async function (e) {
      var file = e.target.files[0]; if (!file) return;
      var form = new FormData(); form.append('file', file); form.append('mode', 'append');
      try {
        var d = await api('/api/mappings/import', { method: 'POST', body: form });
        await loadState(); syncMappingDraft(); renderMappingTable();
        toast('批量导入完成：新增 ' + d.added + '，更新 ' + d.updated);
      } catch (err) { toast(err.message, true); }
      e.target.value = '';
    };
    $('mapAddRowBtn').onclick = function () {
      var n = parseInt($('mapAddRows').value, 10);
      if (!isFinite(n) || n < 1) n = 1; if (n > 200) n = 200;
      for (var k = 0; k < n; k++) mappingDraft.push({ _key: nextDraftKey(), subject: '', class_name: '', major: '' });
      renderMappingTable();
      var wrap = $('mapEditTable').closest('.table-wrap'); if (wrap) wrap.scrollTop = wrap.scrollHeight;
      toast('已添加 ' + n + ' 行');
    };
    $('mapEditTable').addEventListener('input', function (e) {
      if (!e.target.classList.contains('map-field')) return;
      var row = mappingDraft.filter(function (m) { return m._key === e.target.dataset.key; })[0];
      if (row) row[e.target.dataset.field] = e.target.value;
    });
    $('mapEditTable').addEventListener('click', function (e) {
      if (!e.target.classList.contains('map-delete')) return;
      mappingDraft = mappingDraft.filter(function (m) { return m._key !== e.target.dataset.key; });
      renderMappingTable();
    });

    $('comboBuild').onclick = buildCombined;
    $('comboDownload').onclick = downloadCombined;
    $('historyClear').onclick = function () {
      localStorage.removeItem(HISTORY_KEY); historyRender(); toast('历史记录已清空');
    };
  }

  document.addEventListener('DOMContentLoaded', function () {
    bind();
    invalidateReport({ type: 'income', download: 'incDownload', build: 'incBuild', preview: 'incPreview', count: 'incCount' });
    invalidateReport({ type: 'balance', download: 'balDownload', build: 'balBuild', preview: 'balPreview', count: 'balCount' });
    loadState().catch(function (e) { toast(e.message, true); });
  });

  /* 调试 / 二次封装接口：可在浏览器控制台或自动化测试中直接调用 */
  window.__WB_TEST__ = {
    state: state,
    reportState: reportState,
    inject: function (type, parsed) {
      reportState[type].parsed.push(parsed);
      reportState[type].files.push({ id: parsed.fileId || 1, name: parsed.name, month: parsed.month });
    },
    showView: showView,
    buildCombined: buildCombined
  };
})();
