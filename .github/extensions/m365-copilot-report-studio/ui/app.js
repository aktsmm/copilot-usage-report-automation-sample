"use strict";
// 画面の描画は、すべて textContent で行う（HTML として解釈しない）。
const token = document.querySelector('meta[name="canvas-token"]').content;
const $ = (id) => document.getElementById(id);
const PLAN_TEXT = {
  A: "プラン A: Graph で取得し、Graph で SharePoint へ配置",
  B: "プラン B: 手動 CSV（input）を使い、Graph で SharePoint へ配置",
  C: "プラン C: Graph で取得し、PC の同期フォルダーへ配置",
  D: "プラン D: 手動 CSV（input）を使い、PC の同期フォルダーへ配置（Graph は使わない）",
  PrepareOnly: "配置しない（ローカルに出力だけ）",
};
const STEP_MARK = { start: "…", done: "✓", skipped: "－", failed: "✗" };
let latest = null;
let polling = null;
let applyArmedUntil = 0;
let settingsUserToggled = false;

function el(tag, props, ...children) {
  const node = document.createElement(tag);
  if (props) for (const [key, value] of Object.entries(props)) { if (key === "class") node.className = value; else node[key] = value; }
  for (const child of children) node.append(child);
  return node;
}

async function api(path, body) {
  const options = body === undefined ? {} : { method: "POST", headers: { "Content-Type": "application/json", "X-Canvas-Token": token }, body: JSON.stringify(body) };
  const response = await fetch(path, options);
  const json = await response.json().catch(() => ({}));
  if (!response.ok) throw new Error(json.error || `HTTP ${response.status}`);
  return json;
}

function setMessage(id, text, kind) {
  const node = $(id);
  node.textContent = text || "";
  node.className = "message" + (kind ? " " + kind : "");
}

const fmt = (n) => Number(n || 0).toLocaleString("ja-JP");

function renderBadges(status) {
  const badges = $("badges");
  badges.replaceChildren();
  badges.append(el("span", { class: "badge plan", textContent: PLAN_TEXT[status.resolved.plan] || status.resolved.plan }));
  badges.append(el("span", { class: "badge", textContent: `取得元: ${status.resolved.source}` }));
  badges.append(el("span", { class: "badge", textContent: `所属取得: ${status.config.masterSourceMode || "localCsv"}` }));
  badges.append(el("span", { class: "badge", textContent: `配置先: ${status.resolved.publish}` }));
}

function renderInput(status) {
  const list = $("inputInfo");
  list.replaceChildren();
  const add = (label, value) => { list.append(el("dt", { textContent: label }), el("dd", { textContent: value })); };
  if (status.input) {
    add("input の CSV", `${status.input.name}（${status.input.count} 件中の最新）`);
    add("行数（目安）", `${fmt(status.input.rows)} 行`);
    add("更新日時", new Date(status.input.modifiedAt).toLocaleString("ja-JP"));
    add("サイズ", `${fmt(status.input.sizeKb)} KB`);
  } else {
    add("input の CSV", "なし（管理センターの CSV を ./input に入れると、手動 CSV のプランが使えます）");
  }
  add("config.json", status.configExists ? "あり" : "なし（「サンプルデータでお試し準備」または下の「設定を保存」で作れます）");
  if (status.config.masterSourceMode === "graph") {
    add("所属の一覧（dept-master.csv）", `Graph から一括取得（現在ファイル: ${status.masterExists ? "あり" : "本実行時に自動生成"}）`);
  } else {
    add("所属の一覧（dept-master.csv）", status.masterExists ? "あり" : "なし（「サンプルデータでお試し準備」で架空サンプルを作れます）");
  }
  if (status.accountHints) {
    const h = status.accountHints;
    const hintText = `所属取得=${h.master ? "設定あり ✓" : "未設定"} ／ レポート取得=${h.report ? "設定あり ✓" : "未設定"} ／ SPO配置=${h.publish ? "設定あり ✓" : "未設定"}`;
    add("アカウント自動選択（.env / 環境変数）", h.master || h.report || h.publish ? `${hintText}（変更はリポジトリ直下の .env を編集）` : `${hintText}（リポジトリ直下の .env に書くと自動選択・自動切替が有効になります）`);
  }
  add("推奨・現在のプラン", PLAN_TEXT[status.resolved.plan] || status.resolved.plan);
  if (status.latestCheck) add("直近の権限チェック", `${status.latestCheck.checkedAt}（推奨: ${status.latestCheck.recommendedPlan}）`);
}

function renderBannerAndSettingsState(status) {
  const banner = $("readyBanner");
  const details = $("settingsDetails");
  const title = $("settingsTitle");
  if (status.configExists) {
    const hints = status.accountHints || {};
    const authNote = status.resolved.source === "graph" || status.config.masterSourceMode === "graph"
      ? (hints.master || hints.report ? "（アカウント自動選択も設定済み ✓）" : "（実行時にブラウザーサインインが開きます）")
      : "（サインイン不要のローカル構成）";
    banner.className = "banner ready";
    banner.textContent = `✓ 設定はこのフォルダーに保存済みです${authNote}。今月分は下の「▶ 今月分を本実行」ボタンを押すだけで実行できます！`;
    title.textContent = "4. 初期設定・アカウント自動切替・権限チェック（保存済み ✓ — 変更時のみクリックして開く）";
    if (!settingsUserToggled) details.open = false;
  } else {
    banner.className = "banner setup";
    banner.textContent = "初回セットアップ：まずは「サンプルデータでお試し準備」を押して試すか、下の「4. 初期設定」を保存してください（一度保存すれば次回からはボタン 1 つで実行できます）。";
    title.textContent = "4. 初期設定・アカウント自動切替・権限チェック（初回設定）";
    if (!settingsUserToggled) details.open = true;
  }
  const acctForm = $("accountForm");
  if (acctForm && status.accountHints) {
    const h = status.accountHints;
    acctForm.elements.masterAccount.placeholder = h.master ? "現在: 設定あり ✓（変更する場合のみ入力）" : "例: user@contoso.com";
    acctForm.elements.reportAccount.placeholder = h.report ? "現在: 設定あり ✓（変更する場合のみ入力）" : "例: exchange-admin@contoso.com";
    acctForm.elements.publishAccount.placeholder = h.publish ? "現在: 設定あり ✓（変更する場合のみ入力）" : "PC同期フォルダー配置（プランC・D）では空欄のままでOK";
  }
}

function renderSteps(status) {
  const showStep0 = status.config && status.config.masterSourceMode === "graph";
  const step0Item = $("step0Item");
  if (step0Item) step0Item.hidden = !showStep0;
  const steps = status.job && status.job.kind === "pipeline" && status.job.state === "running" ? status.job.steps : [];
  const finished = status.latestRun && !(status.job && status.job.state === "running") ? status.latestRun.steps : [];
  const source = steps.length ? steps : finished;
  for (const li of $("steps").querySelectorAll("li")) {
    let entry = source.find((s) => String(s.step) === li.dataset.step);
    if (!entry && li.dataset.step === "0" && showStep0 && status.latestRun && status.latestRun.state === "Succeeded" && !(status.job && status.job.state === "running")) {
      entry = { status: status.latestRun.apply ? "done" : "skipped" };
    }
    const state = entry ? entry.status : "";
    li.className = state === "start" ? "running" : state;
    li.querySelector(".mark").textContent = STEP_MARK[state] || "・";
  }
  if (status.latestRun && status.latestRun.state === "Failed" && !(status.job && status.job.state === "running")) {
    const n = /(\d)/.exec(status.latestRun.failedStep);
    if (n) { const li = $("steps").querySelector(`li[data-step="${n[1]}"]`); if (li) { li.className = "failed"; li.querySelector(".mark").textContent = STEP_MARK.failed; } }
  }
}

function renderMarkdown(text, container) {
  const root = el("div", { class: "md" });
  let table = null;
  for (const line of text.split(/\r?\n/)) {
    if (line.startsWith("|")) {
      const cells = line.split("|").slice(1, -1).map((c) => c.trim());
      if (cells.every((c) => /^-+$/.test(c))) continue;
      if (!table) { table = el("table"); root.append(table); }
      const row = el("tr");
      for (const cell of cells) row.append(el(table.rows.length === 0 ? "th" : "td", { textContent: cell }));
      table.append(row);
      continue;
    }
    table = null;
    const heading = /^(#{1,3})\s+(.*)$/.exec(line);
    if (heading) root.append(el(heading[1].length === 1 ? "h3" : "h4", { textContent: heading[2] }));
    else if (line.trim()) root.append(el("p", { textContent: line }));
  }
  container.append(root);
}

function renderResult(status) {
  const body = $("resultBody");
  body.replaceChildren();
  const run = status.latestRun;
  if (!run) { body.append(el("p", { class: "muted", textContent: "まだ実行していません。" })); return; }
  const kind = run.apply ? "本実行" : "dry-run（確認だけ）";
  body.append(el("p", { textContent: `${kind}: ${run.state}（${run.startedAt}、${run.durationSeconds} 秒、プラン ${run.plan}）` }));
  if (run.state === "Failed") {
    body.append(el("p", { class: "message error", textContent: `${run.failedStep} で止まりました: ${run.errorMessage}` }));
    return;
  }
  const check = run.countsMatch ? "✓ 一致" : "✗ 不一致（公開を止めてください）";
  body.append(el("p", { class: "message " + (run.countsMatch ? "ok" : "error"), textContent: `総件数 ${fmt(run.inputRows)} = 公開 ${fmt(run.publicRows)} + 隔離 ${fmt(run.quarantineCount)}　${check}` }));
  if (run.summaryHtml) {
    body.append(el("div", null, el("a", {
      class: "btn-link",
      href: "/latest-summary.html",
      target: "_blank",
      rel: "noopener noreferrer",
      textContent: "📊 完成したサマリーレポート（HTML）を別タブで開く",
    })));
  }
  if (run.quarantineCount > 0) body.append(el("p", { class: "muted", textContent: "隔離した行（所属の一覧にない、部門が空、UPN の重複など）は、公開されません。隔離 CSV は、output/quarantine に残ります（個人情報を含むため、共有しないでください）。" }));

  if (Array.isArray(run.licenses) && run.licenses.length) {
    body.append(el("h3", { textContent: "ライセンスの割り当て状況" }));
    const lcards = el("div", { class: "cards" });
    for (const lic of run.licenses) {
      lcards.append(el("div", { class: "card" }, el("b", { textContent: lic.skuPartNumber }), el("span", { textContent: `有効 ${fmt(lic.enabledUnits)} ／ 割当済 ${fmt(lic.consumedUnits)} ／ 未割当 ${fmt(lic.availableUnits)}（${lic.assignmentRatePercent}%）` })));
    }
    body.append(lcards);
  }

  if (run.top.length) {
    body.append(el("h3", { textContent: "利用上位 3 部門" }));
    const cards = el("div", { class: "cards" });
    run.top.forEach((t, i) => cards.append(el("div", { class: "card" }, el("span", { textContent: `第 ${i + 1} 位` }), el("b", { textContent: t.department }), el("span", { textContent: `プロンプト ${fmt(t.totalPrompts)}（利用者 ${fmt(t.users)} 人、1 人あたり ${t.promptsPerUser}）` }))));
    body.append(cards);
  }
  body.append(el("h3", { textContent: "急伸部門（前回比）" }));
  if (run.surge.length) {
    const cards = el("div", { class: "cards" });
    for (const s of run.surge) cards.append(el("div", { class: "card" }, el("b", { textContent: s.department }), el("span", { textContent: `${fmt(s.previous)} → ${fmt(s.current)}（+${Math.round(s.growthRate * 1000) / 10}%）` })));
    body.append(cards);
  } else body.append(el("p", { class: "muted", textContent: "該当なし、または前回の集計がないため比較できません。" }));

  if (run.departments.length) {
    body.append(el("h3", { textContent: "部門別の件数" }));
    const table = el("table");
    table.append(el("tr", null, el("th", { textContent: "部門" }), el("th", { textContent: "公開した行数" }), el("th", { textContent: "配置" })));
    for (const d of run.departments) {
      const upload = run.uploads.find((u) => u.department === d.department);
      table.append(el("tr", null, el("td", { textContent: d.department }), el("td", { class: "n", textContent: fmt(d.rows) }), el("td", { textContent: upload ? `${upload.status}${upload.replaced ? "（上書き）" : "（新規）"}` : "－" })));
    }
    body.append(table);
  }
  if (run.summaryHtml) body.append(el("p", { class: "muted", textContent: `サーバー不要のサマリー（HTML）: output/summary/${run.summaryHtml}（ダブルクリックで開けます）` }));
  if (status.summaryMarkdown) { body.append(el("h3", { textContent: "サマリー（Markdown）" })); renderMarkdown(status.summaryMarkdown, body); }
}

function renderChecks(status) {
  const list = $("checks");
  list.replaceChildren();
  const check = status.latestCheck;
  if (!check) return;
  for (const c of check.checks) list.append(el("li", null, el("span", { class: "status " + c.status, textContent: c.status }), el("b", { textContent: c.name + "　" }), el("span", { textContent: c.detail })));
}

function fillForm(status) {
  const form = $("configForm");
  if (form.dataset.dirty === "1") return;
  for (const [key, value] of Object.entries(status.config)) {
    if (form.elements[key]) form.elements[key].value = typeof value === "boolean" ? String(value) : value;
  }
}

function render(status) {
  latest = status;
  const running = !!(status.job && status.job.state === "running");
  renderBadges(status);
  renderBannerAndSettingsState(status);
  renderInput(status);
  renderSteps(status);
  renderResult(status);
  renderChecks(status);
  fillForm(status);
  for (const id of ["sampleButton", "dryRunButton", "applyButton", "saveButton", "checkLocalButton", "checkGraphButton", "saveAccountButton", "clearAccountButton"]) {
    if ($(id)) $(id).disabled = running;
  }
  if (running) setMessage("runMessage", status.job.kind === "pipeline" ? "実行中です…（Graph を使う場合は、ブラウザーのサインインが開くことがあります）" : "診断中です…（サインインが必要な場合があります）");
  else if (status.job && status.job.state === "failed") setMessage("runMessage", status.job.message || "失敗しました。", "error");
  else if (status.job && status.job.state === "done") setMessage("runMessage", "完了しました。", "ok");
  if (running && !polling) polling = setInterval(refresh, 1500);
  if (!running && polling) { clearInterval(polling); polling = null; }
}

async function refresh() {
  try { render(await api("/api/status")); } catch (error) { setMessage("runMessage", error.message, "error"); }
}

async function start(path, body) {
  try { setMessage("runMessage", ""); render(await api(path, body)); } catch (error) { setMessage("runMessage", error.message, "error"); }
}

$("sampleButton").addEventListener("click", async () => {
  try {
    const res = await api("/api/prepare-sample", {});
    render(res);
    const files = Array.isArray(res.preparedFiles) && res.preparedFiles.length ? `（作成: ${res.preparedFiles.join("、")}）` : "（既存のファイルをそのまま使います）";
    setMessage("runMessage", `お試し準備ができました${files}。続けて「確認だけ（dry-run）」または「本実行」を押して試せます。`, "ok");
  } catch (error) { setMessage("runMessage", error.message, "error"); }
});
$("dryRunButton").addEventListener("click", () => start("/api/run", { dryRun: true }));
$("applyButton").addEventListener("click", () => {
  const button = $("applyButton");
  if (Date.now() > applyArmedUntil) {
    applyArmedUntil = Date.now() + 6000;
    button.textContent = "もう一度押すと、本実行します";
    button.classList.add("confirm");
    setTimeout(() => { if (Date.now() >= applyArmedUntil) { button.textContent = "▶ 今月分を本実行"; button.classList.remove("confirm"); } }, 6100);
    return;
  }
  applyArmedUntil = 0;
  button.textContent = "▶ 今月分を本実行";
  button.classList.remove("confirm");
  start("/api/run", { dryRun: false });
});
$("settingsDetails").addEventListener("toggle", () => { settingsUserToggled = true; });
$("checkLocalButton").addEventListener("click", () => start("/api/check", { checkGraph: false }));
$("checkGraphButton").addEventListener("click", () => start("/api/check", { checkGraph: true }));
$("configForm").addEventListener("input", () => { $("configForm").dataset.dirty = "1"; });
$("configForm").addEventListener("submit", async (event) => {
  event.preventDefault();
  const f = $("configForm").elements;
  const minUsers = Number(f.minUsers.value);
  try {
    settingsUserToggled = false;
    render(await api("/api/config", {
      sourceMode: f.sourceMode.value,
      publishMode: f.publishMode.value,
      masterSourceMode: f.masterSourceMode.value,
      useExistingConsent: f.useExistingConsent.value === "true",
      emptyDepartmentLabel: f.emptyDepartmentLabel.value.trim(),
      siteUrl: f.siteUrl.value.trim(),
      localPublishDirectory: f.localPublishDirectory.value.trim(),
      minUsers,
    }));
    $("configForm").dataset.dirty = "0";
    setMessage("configMessage", "設定を保存しました。", "ok");
    setMessage("runMessage", "設定を保存しました！上の「▶ 今月分を本実行」または「確認だけ（dry-run）」から実行できます。", "ok");
  } catch (error) { setMessage("configMessage", error.message, "error"); }
});
$("accountForm").addEventListener("submit", async (event) => {
  event.preventDefault();
  const f = $("accountForm").elements;
  const payload = {};
  if (f.masterAccount.value.trim() !== "") payload.masterAccount = f.masterAccount.value.trim();
  if (f.reportAccount.value.trim() !== "") payload.reportAccount = f.reportAccount.value.trim();
  if (f.publishAccount.value.trim() !== "") payload.publishAccount = f.publishAccount.value.trim();
  if (Object.keys(payload).length === 0) {
    setMessage("accountMessage", "変更する欄にメールアドレスを入力してから保存してください（全消去は「アカウント設定をクリア」を押します）。", "error");
    return;
  }
  try {
    render(await api("/api/accounts", payload));
    f.masterAccount.value = "";
    f.reportAccount.value = "";
    f.publishAccount.value = "";
    setMessage("accountMessage", ".env にアカウント自動選択設定を保存しました（画面にはマスク表示されます）。", "ok");
  } catch (error) { setMessage("accountMessage", error.message, "error"); }
});
$("clearAccountButton").addEventListener("click", async () => {
  try {
    render(await api("/api/accounts", { masterAccount: "", reportAccount: "", publishAccount: "" }));
    const f = $("accountForm").elements;
    f.masterAccount.value = "";
    f.reportAccount.value = "";
    f.publishAccount.value = "";
    setMessage("accountMessage", ".env のアカウント設定をすべてクリアしました。", "ok");
  } catch (error) { setMessage("accountMessage", error.message, "error"); }
});

refresh();
