/* 单页面交互：先导入文件，再决定导出明细表或费用汇总表。所有请求只访问本机服务。 */
const CATEGORIES = ["财务费用", "经营费用", "管理费用", "销售费用"];
let state = { year: "", files: [], mappings: [], detail_count: 0, gaps: [], gap_count: 0, summary: [] };
let mappingDraft = [];  // 手工分类弹窗内的本地草稿；点「完成」统一校验后落库
let toastTimer = null;

function $(id) { return document.getElementById(id); }

function escAttr(value) {
  return String(value ?? "").replace(/&/g, "&amp;").replace(/"/g, "&quot;")
    .replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

async function api(path, options = {}) {
  const res = await fetch(path, options);
  let data;
  try { data = await res.json(); } catch (e) { throw new Error(`服务返回异常（${res.status}）`); }
  if (!data.ok) {
    const err = new Error(data.message || "请求失败");
    err.data = data;
    throw err;
  }
  return data;
}

function jsonBody(body, method = "POST") {
  return { method, headers: { "Content-Type": "application/json" }, body: JSON.stringify(body) };
}

function toast(message, error = false) {
  const box = $("toast");
  box.textContent = message;
  box.className = error ? "toast error" : "toast";
  box.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { box.hidden = true; }, 6000);
}

async function downloadFile(path) {
  const res = await fetch(path);
  const type = res.headers.get("content-type") || "";
  if (type.includes("application/json")) {
    const data = await res.json();
    const err = new Error(data.message || "导出失败");
    err.data = data;
    throw err;
  }
  if (!res.ok) throw new Error(`下载失败（${res.status}）`);
  const cd = res.headers.get("content-disposition") || "";
  const match = cd.match(/filename\*=UTF-8''([^;]+)/i) || cd.match(/filename="?([^";]+)"?/i);
  const name = match ? decodeURIComponent(match[1]) : "导出文件.xlsx";
  const url = URL.createObjectURL(await res.blob());
  const a = document.createElement("a");
  a.href = url; a.download = name; a.style.display = "none";
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}

function categoryOptions(selected) {
  return `<option value="">未识别</option>` + CATEGORIES.map(c =>
    `<option value="${c}" ${c === selected ? "selected" : ""}>${c}</option>`).join("");
}

function renderYear() {
  $("yearInput").value = state.year || "";
  $("yearHint").textContent = state.year ? "当前汇总年份已生效" : "请先填写并保存汇总年份";
}

function renderFileTable() {
  const tbody = $("fileTable").querySelector("tbody");
  if (!state.files.length) {
    tbody.innerHTML = `<tr><td colspan="7" class="hint" style="text-align:center">还没有文件，点下方「＋ 添加单个文件」导入</td></tr>`;
    return;
  }
  tbody.innerHTML = state.files.map(f => {
    const cls = f.read_status === "读取成功" ? "status-ok"
      : f.read_status === "读取失败" ? "status-bad" : "status-wait";
    return `<tr>
      <td><input type="checkbox" class="file-check" data-id="${f.id}" ${f.selected ? "checked" : ""}></td>
      <td title="${f.rel_path}">${f.file_name}</td>
      <td><select class="file-category" data-id="${f.id}">${categoryOptions(f.category)}</select></td>
      <td><input type="number" class="file-month" data-id="${f.id}" min="1" max="12" value="${f.month ?? ""}" style="width:60px"></td>
      <td class="${cls}">${f.read_status}</td>
      <td class="hint">${f.note || ""}</td>
      <td><button class="btn btn-text file-delete" data-id="${f.id}">删除</button></td>
    </tr>`;
  }).join("");
}

function renderGaps() {
  const tbody = $("gapsTable").querySelector("tbody");
  const gaps = state.gaps || [];
  $("gapsHint").textContent = gaps.length
    ? `以下 ${gaps.length} 个明细科目还没有手工表分类，请在「新增手工分类」里补全；补全前不能导出费用汇总表。`
    : "所有参与计算的明细科目都有手工表分类，可以直接导出费用汇总表。";
  tbody.innerHTML = gaps.length
    ? gaps.map(g => `<tr><td class="subject">${g.subject}</td><td>${g.category}</td><td>${g.row_count}</td><td class="num">${Number(g.amount).toFixed(2)}</td></tr>`).join("")
    : `<tr><td colspan="4" class="hint" style="text-align:center">没有缺失项</td></tr>`;
}

function renderStats() {
  const selected = state.files.filter(f => f.selected).length;
  $("stats").innerHTML = [
    `已导入文件 <b>${state.files.length}</b>`,
    `参与计算 <b>${selected}</b>`,
    `明细行 <b>${state.detail_count}</b>`,
    `待填手工分类 <b class="${state.gap_count ? 'status-bad' : 'status-ok'}">${state.gap_count}</b>`,
    `映射规则 <b>${state.mappings.length}</b>`,
    `固定模版 <b>${state.preset_count ?? 0}</b> 条`,
  ].map(t => `<span class="stat">${t}</span>`).join("");
  const hint = $("presetHint");
  if (hint) {
    const src = state.preset_source === "saved" ? "你上次保存的模版" : "内置 Sheet3 模版";
    hint.textContent = `当前固定模版：${src}（${state.preset_count ?? 0} 条）`;
  }
}

function renderDetailPreview() {
  const tbody = $("detailTable").querySelector("tbody");
  const rows = state.detail_preview || [];
  tbody.innerHTML = rows.length
    ? rows.map(d => `<tr><td>${d.year}</td><td>${d.month}</td><td>${d.period}</td><td>${d.category}</td>
        <td class="subject">${d.subject}</td><td class="num">${Number(d.amount).toFixed(2)}</td><td>${d.source_file}</td></tr>`).join("")
    : `<tr><td colspan="7" class="hint" style="text-align:center">尚无明细数据，请先点按钮1解析</td></tr>`;
}

function renderSummary() {
  const data = state.summary || [];
  const table = $("summaryTable");
  const months = Array.from({ length: 12 }, (_, i) => `${i + 1}月`);
  table.querySelector("thead").innerHTML =
    `<tr><th>动态序号</th><th>费用大类</th><th>手工表分类名称</th><th>年度合计</th>${months.map(m => `<th>${m}</th>`).join("")}</tr>`;
  if (!data.length) {
    table.querySelector("tbody").innerHTML =
      `<tr><td colspan="16" class="hint" style="text-align:center">尚无已分类数据，补全手工表分类后显示</td></tr>`;
    return;
  }
  const total = Array.from({ length: 12 }, (_, i) => data.reduce((s, r) => s + (r.months[i] || 0), 0));
  const totalRow = ["合计", "", "", total.reduce((a, b) => a + b, 0).toFixed(2)]
    .concat(total.map(v => v ? Number(v).toFixed(2) : "-"));
  const rows = data.map(r => [r.seq, r.major, r.class_name, Number(r.year_total).toFixed(2)]
    .concat(r.months.map(v => v ? Number(v).toFixed(2) : "-")));
  table.querySelector("tbody").innerHTML = [totalRow, ...rows].map((r, i) =>
    `<tr ${i === 0 ? 'style="background:#fff2cc;font-weight:600"' : ""}>${r.map((v, j) =>
      `<td class="${j >= 3 ? "num" : ""}">${v}</td>`).join("")}</tr>`).join("");
}

function renderMappingTable(invalidIds = []) {
  const tbody = $("mappingEditTable").querySelector("tbody");
  if (!mappingDraft.length) {
    tbody.innerHTML = `<tr><td colspan="4" class="hint" style="text-align:center">映射表为空，点「＋ 添加行」或批量导入模板</td></tr>`;
    return;
  }
  const invalid = new Set(invalidIds);
  tbody.innerHTML = mappingDraft.map(m => {
    const key = m._key;
    const mark = invalid.has(key) ? ' style="background:#fef2f2"' : "";
    return `<tr${mark}>
    <td><input type="text" class="map-field" data-key="${key}" data-field="subject" value="${escAttr(m.subject)}" style="width:100%" placeholder="明细科目"></td>
    <td><input type="text" class="map-field" data-key="${key}" data-field="class_name" value="${escAttr(m.class_name)}" style="width:100%" placeholder="留空则不能完成"></td>
    <td><input type="text" class="map-field" data-key="${key}" data-field="major" value="${escAttr(m.major)}" style="width:100%" placeholder="财务/经营/管理/销售费用"></td>
    <td><button class="btn btn-text map-delete" data-key="${key}">删除</button></td>
  </tr>`;
  }).join("");
}

function syncMappingDraft() {
  mappingDraft = state.mappings.map(m => ({
    _key: `s${m.id}`, id: m.id,
    subject: m.subject, class_name: m.class_name, major: m.major
  }));
}

let draftSeq = 0;
function nextDraftKey() { draftSeq += 1; return `n${Date.now()}_${draftSeq}`; }

function renderAll(skipMappingTable = false) {
  renderYear();
  const hasFiles = state.files.length > 0;
  $("lockedCard").hidden = hasFiles;
  $("actionSection").hidden = !hasFiles;
  $("summaryCard").hidden = !hasFiles;
  const selected = state.files.filter(f => f.selected).length;
  $("importHint").textContent = hasFiles
    ? `已导入 ${state.files.length} 个文件，勾选 ${selected} 个参与计算`
    : "";
  $("actionHint").textContent = hasFiles && selected ? `当前勾选 ${selected} 个文件` : "请在文件明细里至少勾选一个文件";
  $("fileModalHint").textContent = hasFiles ? `共 ${state.files.length} 个文件` : "";
  renderFileTable(); renderGaps(); renderStats(); renderDetailPreview(); renderSummary();
  if (!skipMappingTable) syncMappingDraft();
  if (!$("mappingModal").hidden) renderMappingTable();
}

async function loadState(skipMappingTable = false) {
  const data = await api("/api/state");
  state = data.state;
  renderAll(skipMappingTable);
}

async function run(path, options, successFn, skipMappingTable = false) {
  try {
    const data = await api(path, options);
    await loadState(skipMappingTable);
    if (successFn) await successFn(data);
  } catch (err) {
    toast(err.message, true);
  }
}

async function uploadFiles(input, keepRelative) {
  if (!input.files || !input.files.length) return;
  const form = new FormData();
  [...input.files].forEach(f => form.append("files", f, keepRelative ? (f.webkitRelativePath || f.name) : f.name));
  try {
    const data = await api("/api/import/files", { method: "POST", body: form });
    toast(`导入完成：${data.files.length} 个文件${data.skipped.length ? `，跳过 ${data.skipped.length} 个` : ""}`);
    await loadState();
  } catch (err) { toast(err.message, true); }
  input.value = "";
}

document.addEventListener("DOMContentLoaded", () => {
  loadState().catch(err => toast(err.message, true));

  /* 年份 */
  $("saveYearBtn").onclick = () => run("/api/settings/year", jsonBody({ year: $("yearInput").value }),
    d => toast(`年份已保存：${d.year}`));

  /* 文件导入 */
  $("importFolderBtn").onclick = () => $("folderInput").click();
  $("folderInput").onchange = e => uploadFiles(e.target, true);
  $("viewFilesBtn").onclick = () => { $("filesModal").hidden = false; renderFileTable(); };
  $("closeFilesBtn").onclick = () => { $("filesModal").hidden = true; };
  $("addSingleFileBtn").onclick = () => $("addFileInput").click();
  $("addFileInput").onchange = e => uploadFiles(e.target, false);

  /* 文件明细：单行局部更新，不联动其他行 */
  $("fileTable").addEventListener("change", e => {
    const el = e.target;
    const id = el.dataset.id;
    if (!id) return;
    let body = null;
    if (el.classList.contains("file-check")) body = { selected: el.checked };
    else if (el.classList.contains("file-category")) body = { category: el.value };
    else if (el.classList.contains("file-month")) body = { month: el.value };
    if (body) run(`/api/files/${id}`, jsonBody(body, "PUT"), null, true);
  });
  $("fileTable").addEventListener("click", e => {
    if (e.target.classList.contains("file-delete")) {
      run(`/api/files/${e.target.dataset.id}`, { method: "DELETE" });
    }
  });

  /* 按钮1：解析 + 自动补齐映射 + 导出明细 */
  $("parseBtn").onclick = async () => {
    try {
      const parsed = await api("/api/parse", { method: "POST" });
      const refreshed = await api("/api/mappings/refresh", { method: "POST" });
      await downloadFile("/api/export/details");
      toast(`解析 ${parsed.count} 行明细；自动补充 ${refreshed.added} 条待填手工分类的映射科目` +
        (parsed.warnings.length ? `\n提示：${parsed.warnings.slice(0, 2).join("；")}` : ""));
      await loadState(true);
    } catch (err) { toast(err.message, true); }
  };

  /* 按钮2：手工表分类 */
  $("mappingBtn").onclick = () => { $("mappingPanel").hidden = !$("mappingPanel").hidden; };
  $("templateBtn").onclick = async () => {
    try { await downloadFile("/api/export/mapping-template"); }
    catch (err) { toast(err.message, true); }
  };
  $("openMappingModalBtn").onclick = async () => {
    // 打开前先把明细里缺失的科目补成手工表分类为空的行，确保缺口科目出现在弹窗列表里
    try { await api("/api/mappings/refresh", { method: "POST" }); }
    catch (err) { toast(err.message, true); return; }
    await loadState(true);
    syncMappingDraft();
    renderMappingTable();
    $("mappingModal").hidden = false;
  };

  /* 退出：统一校验。明细科目或手工表分类为空都不能退出；校验通过才整体落库。叉叉走同一逻辑。 */
  const exitMapping = async () => {
    const invalid = mappingDraft
      .filter(m => !String(m.subject || "").trim() || !String(m.class_name || "").trim())
      .map(m => m._key);
    if (invalid.length) {
      renderMappingTable(invalid);
      toast(`还有 ${invalid.length} 行「明细科目 / 手工表分类」为空，已标红；补全后再点退出`, true);
      return;
    }
    try {
      const rows = mappingDraft.map(m => ({
        id: m.id || null, subject: String(m.subject).trim(),
        class_name: String(m.class_name).trim(), major: String(m.major || "").trim()
      }));
      const d = await api("/api/mappings/save-all", jsonBody({ rows }));
      $("mappingModal").hidden = true;
      toast(`手工表分类已保存：${d.saved} 条`);
      await loadState();
    } catch (err) { toast(err.message, true); }
  };
  $("closeMappingBtn").onclick = exitMapping;
  $("closeMappingXBtn").onclick = exitMapping;

  $("showGapsBtn").onclick = () => {
    $("gapsPanel").hidden = !$("gapsPanel").hidden;
    renderGaps();
  };

  /* 映射弹窗：编辑只改本地草稿，不落库 */
  $("mappingEditTable").addEventListener("input", e => {
    const el = e.target;
    if (!el.classList.contains("map-field")) return;
    const row = mappingDraft.find(m => m._key === el.dataset.key);
    if (row) row[el.dataset.field] = el.value;
  });
  $("mappingEditTable").addEventListener("click", e => {
    if (!e.target.classList.contains("map-delete")) return;
    mappingDraft = mappingDraft.filter(m => m._key !== e.target.dataset.key);
    renderMappingTable();
  });

  /* 自定义一次添加几行（默认 1）：空行可直接添加，不校验 */
  $("addMappingRowBtn").onclick = () => {
    let n = parseInt($("addRowsInput").value, 10);
    if (!Number.isFinite(n) || n < 1) n = 1;
    if (n > 200) n = 200;
    $("addRowsInput").value = n;
    for (let i = 0; i < n; i++) {
      mappingDraft.push({ _key: nextDraftKey(), id: null, subject: "", class_name: "", major: "" });
    }
    renderMappingTable();
    const wrap = $("mappingEditTable").closest(".table-wrap");
    if (wrap) wrap.scrollTop = wrap.scrollHeight;
    toast(`已添加 ${n} 行，可直接填写；点「完成」时统一校验`);
  };
  /* 加载固定模版：后端把模版规则并入映射表，再同步到草稿显示 */
  $("loadPresetBtn").onclick = async () => {
    try {
      const d = await api("/api/preset/apply", { method: "POST" });
      await loadState();
      syncMappingDraft();
      renderMappingTable();
      const src = d.source === "saved" ? "你上次保存的模版" : "内置 Sheet3 模版";
      toast(`已加载${src}：新增 ${d.added} 条、更新 ${d.updated} 条（共 ${d.total} 条）`);
    } catch (err) { toast(err.message, true); }
  };

  /* 保存固定模版：把当前映射表里科目+分类都填好的行存为模版 */
  $("savePresetBtn").onclick = async () => {
    const rows = mappingDraft.map(m => ({
      subject: String(m.subject || "").trim(),
      class_name: String(m.class_name || "").trim(),
      major: String(m.major || "").trim()
    }));
    try {
      const d = await api("/api/preset/save", jsonBody({ rows }));
      await loadState(true);
      toast(`固定模版已保存：${d.saved} 条；下次点「加载固定模版」即可恢复`);
    } catch (err) { toast(err.message, true); }
  };

  $("batchImportBtn").onclick = () => $("batchMapFileInput").click();
  $("batchMapFileInput").onchange = async e => {
    const file = e.target.files[0];
    if (!file) return;
    const form = new FormData();
    form.append("file", file);
    form.append("mode", "append");
    try {
      const d = await api("/api/mappings/import", { method: "POST", body: form });
      toast(`批量导入完成：新增 ${d.added}，更新 ${d.updated}，跳过 ${d.skipped}` +
        (d.conflicts.length ? `；重复科目 ${d.conflicts.length} 处，保留首条` : ""));
      await loadState();
      syncMappingDraft();
      renderMappingTable();
    } catch (err) { toast(err.message, true); }
    e.target.value = "";
  };

  /* 按钮3：有缺失分类就停下来，否则直接导出费用汇总表 */
  $("summaryBtn").onclick = async () => {
    if (state.gap_count > 0) {
      $("mappingPanel").hidden = false;
      $("gapsPanel").hidden = false;
      renderGaps();
      toast(`还有 ${state.gap_count} 个明细科目没有手工表分类，已停下：请先在按钮2补全后再导出\n` +
        (state.gaps.slice(0, 3).map(g => g.subject).join("\n")), true);
      return;
    }
    try {
      await downloadFile("/api/export/summary");
      toast("费用汇总表已开始下载");
    } catch (err) {
      if (err.data && err.data.code === "MAPPING_INCOMPLETE") {
        $("mappingPanel").hidden = false;
        $("gapsPanel").hidden = false;
        await loadState(true);
        renderGaps();
      }
      toast(err.message, true);
    }
  };
});
