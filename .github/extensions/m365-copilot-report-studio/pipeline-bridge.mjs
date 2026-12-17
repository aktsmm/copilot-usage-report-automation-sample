// 固定の PowerShell スクリプトを実行し、個人情報を含まない結果だけを取り出す。
// ブラウザーや Copilot からの入力は、許可した項目だけを検証して使い、コマンド文字列としては受け取らない。
import { spawn } from "node:child_process";
import { createReadStream, promises as fs } from "node:fs";
import path from "node:path";

export class BridgeError extends Error {
    constructor(code, message) {
        super(message);
        this.code = code;
    }
}

const SOURCE_MODES = ["auto", "graph", "localCsv"];
const PUBLISH_MODES = ["auto", "graph", "localFolder", "prepareOnly"];
const MASTER_SOURCE_MODES = ["localCsv", "graph"];
const EMAIL_PATTERN = /[^\s"'<>]+@[^\s"'<>]+/g;
const SUMMARY_NAME = /^department-summary-\d{4}-\d{2}-\d{2}\.(md|html)$/;
const DEFAULT_CONFIG = {
    sourceMode: "auto",
    publishMode: "auto",
    masterSourceMode: "localCsv",
    useExistingConsent: false,
    emptyDepartmentLabel: "",
    siteUrl: "",
    localPublishDirectory: "",
    minUsers: 3,
};

// 保存できる設定項目と、値の検証。ここにない項目は、受け付けない。
const CONFIG_VALIDATORS = {
    sourceMode: (v) => SOURCE_MODES.includes(v) || "sourceMode は、auto、graph、localCsv のどれかにしてください。",
    publishMode: (v) => PUBLISH_MODES.includes(v) || "publishMode は、auto、graph、localFolder、prepareOnly のどれかにしてください。",
    masterSourceMode: (v) => MASTER_SOURCE_MODES.includes(v) || "masterSourceMode は、localCsv または graph にしてください。",
    useExistingConsent: (v) => typeof v === "boolean" || "useExistingConsent は、true か false で指定してください。",
    emptyDepartmentLabel: (v) =>
        typeof v === "string" && v.length <= 60 && !/[@<>:"/\\|?*\x00-\x1f]/.test(v) ||
        "emptyDepartmentLabel に使えない文字が含まれています。",
    siteUrl: (v) =>
        typeof v === "string" && v.length <= 300 && (v === "" || /^https:\/\/[A-Za-z0-9.-]+(\/[^\s"'<>\\^`{|}\x00-\x1f]*)?$/.test(v)) ||
        "siteUrl は、https で始まる SharePoint サイトの URL にしてください（空にもできます）。",
    localPublishDirectory: (v) =>
        typeof v === "string" && (v === "" || /^[^\x00-\x1f"<>|*?]{1,260}$/.test(v)) || "localPublishDirectory に使えない文字が含まれています。",
    minUsers: (v) => (Number.isInteger(v) && v >= 1 && v <= 1000) || "minUsers は 1 から 1000 の整数にしてください。",
};

export function redact(value, limit = 300) {
    return String(value ?? "").replace(EMAIL_PATTERN, "<redacted>").slice(0, limit);
}

const num = (v) => (Number.isFinite(Number(v)) ? Number(v) : 0);
const str = (v, limit = 200) => redact(v, limit);

function pickDepartments(list) {
    return (Array.isArray(list) ? list : list ? [list] : []).slice(0, 500);
}

// 実行結果（latest-run.json）から、表示してよい項目だけを取り出す。
export function sanitizeRun(raw) {
    if (!raw || typeof raw !== "object") return null;
    const summaryName = (v) => (typeof v === "string" && SUMMARY_NAME.test(v) ? v : "");
    return {
        state: str(raw.State, 30),
        apply: raw.Apply === true,
        plan: str(raw.Plan, 20),
        sourceMode: str(raw.SourceMode, 20),
        publishMode: str(raw.PublishMode, 20),
        startedAt: str(raw.StartedAt, 40),
        inputFile: str(path.basename(String(raw.InputFile ?? "")), 160),
        inputRows: num(raw.InputRows),
        publicRows: num(raw.PublicRows),
        quarantineCount: num(raw.QuarantineCount),
        countsMatch: raw.CountsMatch === true,
        departments: pickDepartments(raw.Departments).map((d) => ({ department: str(d.Department, 120), rows: num(d.Rows) })),
        uploads: pickDepartments(raw.Uploads).map((d) => ({ department: str(d.Department, 120), rows: num(d.Rows), status: str(d.Status, 30), replaced: d.Replaced === true })),
        licenses: pickDepartments(raw.Licenses).slice(0, 10).map((l) => ({
            skuPartNumber: str(l.SkuPartNumber, 80),
            enabledUnits: num(l.EnabledUnits),
            consumedUnits: num(l.ConsumedUnits),
            availableUnits: num(l.AvailableUnits),
            assignmentRatePercent: num(l.AssignmentRatePercent),
        })),
        top: pickDepartments(raw.Top).slice(0, 3).map((d) => ({ department: str(d.Department, 120), users: num(d.Users), totalPrompts: num(d.TotalPrompts), promptsPerUser: num(d.PromptsPerUser) })),
        surge: pickDepartments(raw.Surge).slice(0, 3).map((d) => ({ department: str(d.Department, 120), previous: num(d.Previous), current: num(d.Current), growthRate: num(d.GrowthRate) })),
        summaryMarkdown: summaryName(raw.SummaryMarkdown),
        summaryHtml: summaryName(raw.SummaryHtml),
        steps: pickDepartments(raw.Steps).map((s) => ({ step: num(s.Step), title: str(s.Title, 160), status: str(s.Status, 20), seconds: num(s.Seconds) })),
        durationSeconds: num(raw.DurationSeconds),
        failedStep: str(raw.FailedStep, 30),
        errorMessage: redact(raw.ErrorMessage, 400),
    };
}

export function sanitizeCheck(raw) {
    if (!raw || typeof raw !== "object") return null;
    return {
        checkedAt: str(raw.CheckedAt, 40),
        graphChecked: raw.GraphChecked === true,
        check1: str(raw.Check1, 20),
        check2: str(raw.Check2, 20),
        sourceMode: str(raw.SourceMode, 20),
        publishMode: str(raw.PublishMode, 20),
        recommendedPlan: str(raw.RecommendedPlan, 20),
        checks: pickDepartments(raw.Checks).map((c) => ({ name: str(c.Name, 160), status: str(c.Status, 20), detail: redact(c.Detail, 500) })),
    };
}

async function readJson(file) {
    try {
        return JSON.parse((await fs.readFile(file, "utf8")).replace(/^\uFEFF/, ""));
    } catch {
        return null;
    }
}

// 行数の目安（改行の数から、ヘッダーを除く）。内容は、読み取らない。
async function countRows(file) {
    let newlines = 0;
    let lastByte = 10;
    let size = 0;
    for await (const chunk of createReadStream(file)) {
        size += chunk.length;
        let at = chunk.indexOf(10);
        while (at !== -1) {
            newlines++;
            at = chunk.indexOf(10, at + 1);
        }
        lastByte = chunk[chunk.length - 1];
    }
    if (size === 0) return 0;
    const lines = lastByte === 10 ? newlines : newlines + 1;
    return Math.max(0, lines - 1);
}

export function planLetter(sourceMode, publishMode) {
    return ({ "graph/graph": "A", "localCsv/graph": "B", "graph/localFolder": "C", "localCsv/localFolder": "D" })[`${sourceMode}/${publishMode}`] ?? "PrepareOnly";
}

export function createBridge({ repoRoot, pwsh, fallbackPwsh = process.platform === "win32" ? "powershell.exe" : "", log = () => {}, timeoutMs = 15 * 60 * 1000 }) {
    const scripts = {
        pipeline: path.join(repoRoot, "scripts", "Invoke-ReportPipeline.ps1"),
        check: path.join(repoRoot, "scripts", "Test-ReportEnvironment.ps1"),
    };
    const configPath = path.join(repoRoot, "config.json");
    const samplePath = path.join(repoRoot, "config.sample.json");
    const envFilePath = path.join(repoRoot, ".env");
    const envSamplePath = path.join(repoRoot, ".env.sample");
    const explicitPwsh = typeof pwsh === "string" && pwsh !== "" && pwsh !== "auto";
    let activeShell = explicitPwsh ? pwsh : "pwsh";
    const canFallback = !explicitPwsh && Boolean(fallbackPwsh);
    let job = null; // 直近の実行（実行中を含む）
    let running = false;

    async function readConfig() {
        const raw = await readJson(configPath);
        const config = { ...DEFAULT_CONFIG };
        if (raw && typeof raw === "object") {
            for (const key of Object.keys(DEFAULT_CONFIG)) if (raw[key] !== undefined && raw[key] !== null) config[key] = raw[key];
        }
        const dataDirectory = typeof raw?.dataDirectory === "string" && raw.dataDirectory ? raw.dataDirectory : "./output";
        const inputDirectory = typeof raw?.inputDirectory === "string" && raw.inputDirectory ? raw.inputDirectory : "./input";
        const masterSetting = typeof raw?.masterPath === "string" && raw.masterPath ? raw.masterPath : "./data/dept-master.csv";
        return {
            exists: raw !== null,
            config,
            dataDirectory: path.resolve(repoRoot, dataDirectory),
            inputDirectory: path.resolve(repoRoot, inputDirectory),
            masterPath: path.resolve(repoRoot, masterSetting),
        };
    }

    async function fileExists(target) {
        try {
            return (await fs.stat(target)).isFile();
        } catch {
            return false;
        }
    }

    async function latestInput(directory) {
        let entries;
        try {
            entries = await fs.readdir(directory, { withFileTypes: true });
        } catch {
            return null;
        }
        const files = [];
        for (const entry of entries) {
            if (!entry.isFile() || !entry.name.toLowerCase().endsWith(".csv")) continue;
            const stat = await fs.stat(path.join(directory, entry.name));
            files.push({ name: entry.name, mtimeMs: stat.mtimeMs, size: stat.size });
        }
        if (files.length === 0) return null;
        files.sort((a, b) => b.mtimeMs - a.mtimeMs || (a.name < b.name ? 1 : -1));
        const latest = files[0];
        return {
            name: latest.name,
            sizeKb: Math.round(latest.size / 1024),
            modifiedAt: new Date(latest.mtimeMs).toISOString(),
            rows: await countRows(path.join(directory, latest.name)),
            count: files.length,
        };
    }

    function resolveModes(config, input) {
        const source = config.sourceMode === "auto" ? (input ? "localCsv" : "graph") : config.sourceMode;
        let publish = config.publishMode;
        if (publish === "auto") {
            if (config.localPublishDirectory) publish = "localFolder";
            else if (config.siteUrl && !/contoso\.sharepoint\.com/.test(config.siteUrl)) publish = "graph";
            else publish = "prepareOnly";
        }
        return { source, publish, plan: planLetter(source, publish) };
    }

    async function readSummaryMarkdown(dataDirectory, run) {
        if (!run?.summaryMarkdown) return "";
        const summaryDirectory = path.join(dataDirectory, "summary");
        const file = path.join(summaryDirectory, run.summaryMarkdown);
        if (path.dirname(file) !== summaryDirectory) return "";
        try {
            return (await fs.readFile(file, "utf8")).replace(/^\uFEFF/, "").slice(0, 200_000);
        } catch {
            return "";
        }
    }

    async function readAccountHints() {
        const map = {};
        let envFileExists = false;
        try {
            const text = (await fs.readFile(envFilePath, "utf8")).replace(/^\uFEFF/, "");
            envFileExists = true;
            for (const rawLine of text.split(/\r?\n/)) {
                const line = rawLine.trim();
                if (!line || line.startsWith("#")) continue;
                const eq = line.indexOf("=");
                if (eq <= 0) continue;
                const key = line.slice(0, eq).trim().toUpperCase();
                let val = line.slice(eq + 1).trim();
                if ((val.startsWith('"') && val.endsWith('"')) || (val.startsWith("'") && val.endsWith("'"))) {
                    if (val.length >= 2) val = val.slice(1, -1).trim();
                }
                if (!(key in map)) map[key] = val;
            }
        } catch {
            envFileExists = false;
        }
        const hasVar = (name) => Boolean((process.env[name] ?? map[name] ?? "").trim());
        // メールアドレス文字列そのものは画面や応答に出さず、設定有無（真偽値）だけを返す。
        return {
            envFileExists,
            master: hasVar("COPILOT_MASTER_ACCOUNT"),
            report: hasVar("COPILOT_REPORT_ACCOUNT"),
            publish: hasVar("COPILOT_PUBLISH_ACCOUNT"),
        };
    }

    async function getStatus() {
        const state = await readConfig();
        const input = await latestInput(state.inputDirectory);
        const modes = resolveModes(state.config, input);
        const summaryDirectory = path.join(state.dataDirectory, "summary");
        const run = sanitizeRun(await readJson(path.join(summaryDirectory, "latest-run.json")));
        const check = sanitizeCheck(await readJson(path.join(summaryDirectory, "latest-environment-check.json")));
        return {
            configExists: state.exists,
            masterExists: await fileExists(state.masterPath),
            accountHints: await readAccountHints(),
            config: state.config,
            input,
            resolved: modes,
            latestRun: run,
            latestCheck: check,
            summaryMarkdown: await readSummaryMarkdown(state.dataDirectory, run),
            job: job ? { kind: job.kind, state: job.state, startedAt: job.startedAt, steps: job.steps, message: job.message } : null,
        };
    }

    async function readSummaryHtml() {
        const state = await readConfig();
        const summaryDirectory = path.join(state.dataDirectory, "summary");
        const candidates = ["latest-summary.html"];
        const latestRun = await readJson(path.join(summaryDirectory, "latest-run.json"));
        if (typeof latestRun?.SummaryHtml === "string" && SUMMARY_NAME.test(latestRun.SummaryHtml)) {
            candidates.push(latestRun.SummaryHtml);
        }
        for (const name of candidates) {
            const target = path.join(summaryDirectory, name);
            if (path.dirname(target) !== summaryDirectory) continue;
            try {
                return (await fs.readFile(target, "utf8")).replace(/^\uFEFF/, "");
            } catch {
                // try next candidate
            }
        }
        return null;
    }

    async function updateAccountHints(input) {
        if (!input || typeof input !== "object" || Array.isArray(input)) {
            throw new BridgeError("invalid_accounts", "アカウント設定は、オブジェクトで指定してください。");
        }
        if (running) throw new BridgeError("busy", "実行中は、アカウント設定を変更できません。");
        const keyMap = {
            masterAccount: "COPILOT_MASTER_ACCOUNT",
            reportAccount: "COPILOT_REPORT_ACCOUNT",
            publishAccount: "COPILOT_PUBLISH_ACCOUNT",
        };
        const keys = Object.keys(input);
        if (keys.length === 0) throw new BridgeError("invalid_accounts", "保存する項目がありません。");
        for (const key of keys) {
            if (!(key in keyMap)) throw new BridgeError("invalid_accounts", `この項目は変更できません: ${key}`);
            const val = input[key];
            if (typeof val !== "string" || val.length > 200) {
                throw new BridgeError("invalid_accounts", `${key} の形式が正しくありません。`);
            }
            const trimmed = val.trim();
            if (trimmed !== "" && !/^[^\s"'<>@\x00-\x1f]+@[^\s"'<>@\x00-\x1f]+\.[^\s"'<>@\x00-\x1f]+$/.test(trimmed)) {
                throw new BridgeError("invalid_accounts", "メールアドレス（UPN）の形式で入力してください（クリアする場合は空欄にします）。");
            }
        }
        const current = {
            COPILOT_MASTER_ACCOUNT: "",
            COPILOT_REPORT_ACCOUNT: "",
            COPILOT_PUBLISH_ACCOUNT: "",
        };
        try {
            const existingText = (await fs.readFile(envFilePath, "utf8")).replace(/^\uFEFF/, "");
            for (const rawLine of existingText.split(/\r?\n/)) {
                const line = rawLine.trim();
                if (!line || line.startsWith("#")) continue;
                const eq = line.indexOf("=");
                if (eq <= 0) continue;
                const k = line.slice(0, eq).trim().toUpperCase();
                let v = line.slice(eq + 1).trim();
                if ((v.startsWith('"') && v.endsWith('"')) || (v.startsWith("'") && v.endsWith("'"))) {
                    if (v.length >= 2) v = v.slice(1, -1).trim();
                }
                if (k in current) current[k] = v;
            }
        } catch {
            // create new .env
        }
        for (const key of keys) {
            current[keyMap[key]] = input[key].trim();
        }
        const outLines = [
            "# サインイン自動選択・自動切替用のアカウント設定（Git 管理対象外・パスワードは書かないでください）",
            `COPILOT_MASTER_ACCOUNT=${current.COPILOT_MASTER_ACCOUNT}`,
            `COPILOT_REPORT_ACCOUNT=${current.COPILOT_REPORT_ACCOUNT}`,
            `COPILOT_PUBLISH_ACCOUNT=${current.COPILOT_PUBLISH_ACCOUNT}`,
            "",
        ];
        const temporary = `${envFilePath}.${process.pid}.tmp`;
        await fs.writeFile(temporary, outLines.join("\n"), "utf8");
        await fs.rename(temporary, envFilePath);
        log(".env のアカウント自動選択設定を更新しました。");
        return getStatus();
    }

    async function updateConfig(input) {
        if (!input || typeof input !== "object" || Array.isArray(input)) throw new BridgeError("invalid_config", "設定は、オブジェクトで指定してください。");
        const keys = Object.keys(input);
        if (keys.length === 0) throw new BridgeError("invalid_config", "保存する項目がありません。");
        for (const key of keys) {
            const validator = CONFIG_VALIDATORS[key];
            if (!validator) throw new BridgeError("invalid_config", `この項目は、変更できません: ${key}`);
            const result = validator(input[key]);
            if (result !== true) throw new BridgeError("invalid_config", result);
        }
        if (running) throw new BridgeError("busy", "実行中は、設定を変更できません。");
        let base = await readJson(configPath);
        if (!base || typeof base !== "object") base = (await readJson(samplePath)) ?? {};
        const next = { ...base, ...input };
        const temporary = `${configPath}.${process.pid}.tmp`;
        await fs.writeFile(temporary, JSON.stringify(next, null, 2) + "\n", "utf8");
        await fs.rename(temporary, configPath);
        log(`config.json を更新しました（${keys.join("、")}）。`);
        return getStatus();
    }

    function buildShellArgs(script, args) {
        const prefix = process.platform === "win32"
            ? ["-NoLogo", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", script]
            : ["-NoLogo", "-NoProfile", "-File", script];
        return [...prefix, ...args];
    }

    function run(kind, script, args, onLine) {
        if (running) return Promise.reject(new BridgeError("busy", "別の実行が進行中です。終わるまで、お待ちください。"));
        running = true;
        job = { kind, state: "running", startedAt: new Date().toISOString(), steps: [], message: "" };
        const current = job;
        const launch = (shellExe, allowFallback) => new Promise((resolve) => {
            let child;
            try {
                child = spawn(shellExe, buildShellArgs(script, args), { cwd: repoRoot, shell: false, windowsHide: true, stdio: ["ignore", "pipe", "pipe"] });
            } catch (error) {
                if (error?.code === "ENOENT" && allowFallback && fallbackPwsh && shellExe !== fallbackPwsh) {
                    activeShell = fallbackPwsh;
                    log("PowerShell 7（pwsh）が見つからないため、Windows PowerShell（powershell.exe）に切り替えます。");
                    resolve(launch(fallbackPwsh, false));
                    return;
                }
                current.state = "failed";
                current.message = "PowerShell を起動できませんでした。";
                running = false;
                resolve(current);
                return;
            }
            let buffer = "";
            let stderrBuffer = "";
            let settled = false;
            const timer = setTimeout(() => {
                current.message = "時間切れのため、停止しました。";
                child.kill();
            }, timeoutMs);
            child.stdout.setEncoding("utf8");
            child.stderr.setEncoding("utf8");
            child.stdout.on("data", (chunk) => {
                buffer += chunk;
                let at;
                while ((at = buffer.indexOf("\n")) !== -1) {
                    onLine(buffer.slice(0, at).replace(/\r$/, ""), current);
                    buffer = buffer.slice(at + 1);
                }
            });
            child.stderr.on("data", (chunk) => {
                if (stderrBuffer.length < 2000) stderrBuffer += chunk;
            });
            child.on("error", (error) => {
                clearTimeout(timer);
                if (settled) return;
                if (error.code === "ENOENT" && allowFallback && fallbackPwsh && shellExe !== fallbackPwsh) {
                    settled = true;
                    activeShell = fallbackPwsh;
                    log("PowerShell 7（pwsh）が見つからないため、Windows PowerShell（powershell.exe）に切り替えます。");
                    resolve(launch(fallbackPwsh, false));
                    return;
                }
                settled = true;
                current.state = "failed";
                current.message = error.code === "ENOENT"
                    ? "PowerShell（pwsh / powershell.exe）が見つかりません。環境を確認してから、もう一度実行してください。"
                    : "PowerShell の起動に失敗しました。";
                running = false;
                resolve(current);
            });
            child.on("close", (code) => {
                clearTimeout(timer);
                if (settled) return;
                settled = true;
                if (buffer) onLine(buffer.replace(/\r$/, ""), current);
                if (current.state === "running") current.state = code === 0 ? "done" : "failed";
                if (code !== 0 && !current.message) {
                    const errDetail = redact(stderrBuffer.trim().replace(/\s+/g, " "), 240);
                    current.message = errDetail
                        ? `終了コード ${code} で止まりました: ${errDetail}`
                        : `終了コード ${code} で止まりました。詳細は、実行結果（失敗したステップ）を確認してください。`;
                }
                running = false;
                resolve(current);
            });
        });
        return launch(activeShell, canFallback && activeShell !== fallbackPwsh);
    }

    // 表示するのは、ステップの進行を示す行だけ。ほかの出力は、捨てる。
    // 子プロセスの出力は、コンソールの文字コード（Windows では cp932）で届くため、ステップ名は番号から固定の文字列にする。
    const STEP_TITLES = {
        0: "所属一覧とライセンス数の一括取得（Graph）",
        1: "取得（Graph）または input の CSV の取り込み",
        2: "部門別出力・隔離・公開前の検査",
        3: "配置（SharePoint または同期フォルダー）",
        4: "サマリーの作成",
    };
    function pipelineLine(line, current) {
        const match = /^##STEP ([0-4])\/4 (start|done|skipped)\b/.exec(line);
        if (!match) return;
        const step = Number(match[1]);
        const existing = current.steps.find((s) => s.step === step);
        const entry = existing ?? { step, status: "", title: STEP_TITLES[step] };
        entry.status = match[2];
        if (!existing) current.steps.push(entry);
    }

    async function prepareSample() {
        if (running) throw new BridgeError("busy", "実行中は、サンプルの準備を行えません。");
        const created = [];
        if (!(await fileExists(configPath))) {
            await fs.copyFile(samplePath, configPath);
            created.push("config.json");
        }
        if (!(await fileExists(envFilePath)) && (await fileExists(envSamplePath))) {
            await fs.copyFile(envSamplePath, envFilePath);
            created.push(".env");
        }
        const state = await readConfig();
        const masterSample = path.join(repoRoot, "data", "dept-master.sample.csv");
        if (!(await fileExists(state.masterPath)) && (await fileExists(masterSample))) {
            await fs.mkdir(path.dirname(state.masterPath), { recursive: true });
            await fs.copyFile(masterSample, state.masterPath);
            created.push("data/dept-master.csv");
        }
        const existingInput = await latestInput(state.inputDirectory);
        const exportSample = path.join(repoRoot, "data", "sample-export.csv");
        if (!existingInput && (await fileExists(exportSample))) {
            await fs.mkdir(state.inputDirectory, { recursive: true });
            await fs.copyFile(exportSample, path.join(state.inputDirectory, "FastCopilotActivityUserDetail_sample.csv"));
            created.push("input/FastCopilotActivityUserDetail_sample.csv");
        }
        log(created.length ? `サンプルデータを準備しました（${created.join("、")}）。` : "設定と入力ファイルはすでに揃っています。");
        const status = await getStatus();
        return { ...status, preparedFiles: created };
    }

    async function runPipeline({ dryRun = true } = {}) {
        if (typeof dryRun !== "boolean") throw new BridgeError("invalid_input", "dryRun は、true か false で指定してください。");
        const args = dryRun ? [] : ["-Apply"];
        log(`一括実行を開始します（${dryRun ? "dry-run" : "本実行"}）。`);
        const result = await run("pipeline", scripts.pipeline, args, pipelineLine);
        const status = await getStatus();
        if (result.state === "failed" && status.latestRun?.state === "Failed" && status.latestRun.errorMessage) {
            result.message = `${status.latestRun.failedStep || "エラー"}: ${status.latestRun.errorMessage}`;
            if (job === result) job.message = result.message;
        }
        return { ...status, job: { kind: result.kind, state: result.state, startedAt: result.startedAt, steps: result.steps, message: result.message } };
    }

    async function runEnvironmentCheck({ checkGraph = true, switchAccount = false } = {}) {
        if (typeof checkGraph !== "boolean" || typeof switchAccount !== "boolean") throw new BridgeError("invalid_input", "checkGraph と switchAccount は、true か false で指定してください。");
        const args = [];
        if (checkGraph) args.push("-CheckGraph");
        if (checkGraph && switchAccount) args.push("-SwitchAccount");
        log(`環境と権限の診断を開始します（${checkGraph ? "Graph の確認①②あり" : "この PC の状態のみ"}）。`);
        const result = await run("check", scripts.check, args, () => {});
        const status = await getStatus();
        return { ...status, job: { kind: result.kind, state: result.state, startedAt: result.startedAt, steps: result.steps, message: result.message } };
    }

    return { getStatus, prepareSample, updateConfig, updateAccountHints, readSummaryHtml, runPipeline, runEnvironmentCheck, isRunning: () => running };
}
