// 127.0.0.1 の空きポートだけで待ち受ける、画面用の小さな HTTP サーバー。
// 状態を変える操作（POST）は、画面を表示するたびに埋め込むランダムなトークン（X-Canvas-Token）と、Host と Origin の検証を必須にする。
import { createServer } from "node:http";
import { randomBytes, timingSafeEqual } from "node:crypto";
import { promises as fs } from "node:fs";
import path from "node:path";
import { BridgeError } from "./pipeline-bridge.mjs";

const STATIC_FILES = {
    "/app.js": ["app.js", "text/javascript; charset=utf-8"],
    "/style.css": ["style.css", "text/css; charset=utf-8"],
};
const MAX_BODY_BYTES = 16 * 1024;
const MAX_TOKENS = 32;

const SECURITY_HEADERS = {
    "Cache-Control": "no-store",
    "X-Content-Type-Options": "nosniff",
    "Referrer-Policy": "no-referrer",
    "Content-Security-Policy":
        "default-src 'none'; script-src 'self'; style-src 'self'; connect-src 'self'; img-src 'self' data:; base-uri 'none'; form-action 'none'",
};

function sendJson(res, status, body) {
    const text = JSON.stringify(body);
    res.writeHead(status, { ...SECURITY_HEADERS, "Content-Type": "application/json; charset=utf-8", "Content-Length": Buffer.byteLength(text) });
    res.end(text);
}

function readBody(req) {
    return new Promise((resolve, reject) => {
        const chunks = [];
        let size = 0;
        req.on("data", (chunk) => {
            size += chunk.length;
            if (size > MAX_BODY_BYTES) {
                reject(new BridgeError("too_large", "要求が大きすぎます。"));
                req.destroy();
                return;
            }
            chunks.push(chunk);
        });
        req.on("end", () => resolve(Buffer.concat(chunks).toString("utf8")));
        req.on("error", reject);
    });
}

export function createStudioServer({ bridge, uiDirectory, log = () => {} }) {
    const tokens = new Set();
    let server = null;
    let port = 0;
    const assets = new Map();

    function newToken() {
        const token = randomBytes(32).toString("hex");
        tokens.add(token);
        if (tokens.size > MAX_TOKENS) tokens.delete(tokens.values().next().value);
        return token;
    }

    function validToken(candidate) {
        if (typeof candidate !== "string" || candidate.length !== 64) return false;
        const given = Buffer.from(candidate);
        for (const token of tokens) {
            if (timingSafeEqual(given, Buffer.from(token))) return true;
        }
        return false;
    }

    const allowedHosts = () => new Set([`127.0.0.1:${port}`, `localhost:${port}`]);
    const allowedOrigins = () => new Set([`http://127.0.0.1:${port}`, `http://localhost:${port}`]);

    // 403 にする理由を返す（問題がなければ null）。
    function rejectReason(req, mutating) {
        if (!allowedHosts().has(String(req.headers.host ?? "").toLowerCase())) return "host";
        if (mutating) {
            if (!allowedOrigins().has(String(req.headers.origin ?? "").toLowerCase())) return "origin";
            if (!validToken(req.headers["x-canvas-token"])) return "token";
            if (!/^application\/json\b/i.test(String(req.headers["content-type"] ?? ""))) return "content-type";
        }
        return null;
    }

    async function handleApi(req, res, pathname) {
        const raw = await readBody(req);
        let body = {};
        if (raw.trim()) {
            try {
                body = JSON.parse(raw);
            } catch {
                return sendJson(res, 400, { error: "JSON の形式が正しくありません。" });
            }
        }
        if (pathname === "/api/config") return sendJson(res, 200, await bridge.updateConfig(body));
        if (pathname === "/api/accounts") return sendJson(res, 200, await bridge.updateAccountHints(body));
        if (pathname === "/api/prepare-sample") return sendJson(res, 200, await bridge.prepareSample());
        if (pathname === "/api/run" || pathname === "/api/check") {
            if (bridge.isRunning()) throw new BridgeError("busy", "別の実行が進行中です。終わるまで、お待ちください。");
            // 長い処理なので、開始だけを返し、画面は /api/status で進行を確認する。
            const started = pathname === "/api/run"
                ? bridge.runPipeline({ dryRun: body.dryRun !== false })
                : bridge.runEnvironmentCheck({ checkGraph: body.checkGraph !== false, switchAccount: body.switchAccount === true });
            started.catch((error) => log(`実行に失敗しました: ${error?.message ?? error}`));
            await Promise.race([started.catch(() => {}), new Promise((resolve) => setTimeout(resolve, 50))]);
            return sendJson(res, 202, await bridge.getStatus());
        }
        return sendJson(res, 404, { error: "見つかりません。" });
    }

    async function handle(req, res) {
        const url = new URL(req.url ?? "/", "http://127.0.0.1");
        const mutating = req.method === "POST";
        if (req.method !== "GET" && req.method !== "POST") return sendJson(res, 405, { error: "許可されていないメソッドです。" });
        const reason = rejectReason(req, mutating);
        if (reason) return sendJson(res, 403, { error: "拒否されました。", reason });
        try {
            if (mutating) {
                if (!url.pathname.startsWith("/api/")) return sendJson(res, 404, { error: "見つかりません。" });
                return await handleApi(req, res, url.pathname);
            }
            if (url.pathname === "/") {
                const html = assets.get("index.html").replace("__TOKEN__", newToken());
                res.writeHead(200, { ...SECURITY_HEADERS, "Content-Type": "text/html; charset=utf-8", "Content-Length": Buffer.byteLength(html) });
                return res.end(html);
            }
            if (url.pathname === "/api/status") return sendJson(res, 200, await bridge.getStatus());
            if (url.pathname === "/latest-summary.html") {
                const summaryHtml = await bridge.readSummaryHtml?.();
                if (!summaryHtml) return sendJson(res, 404, { error: "サマリー HTML がまだ作成されていません。" });
                res.writeHead(200, {
                    "Cache-Control": "no-store",
                    "X-Content-Type-Options": "nosniff",
                    "Referrer-Policy": "no-referrer",
                    "Content-Security-Policy": "default-src 'none'; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'",
                    "Content-Type": "text/html; charset=utf-8",
                    "Content-Length": Buffer.byteLength(summaryHtml),
                });
                return res.end(summaryHtml);
            }
            const asset = STATIC_FILES[url.pathname];
            if (asset) {
                const body = assets.get(asset[0]);
                res.writeHead(200, { ...SECURITY_HEADERS, "Content-Type": asset[1], "Content-Length": Buffer.byteLength(body) });
                return res.end(body);
            }
            return sendJson(res, 404, { error: "見つかりません。" });
        } catch (error) {
            if (error instanceof BridgeError) return sendJson(res, error.code === "busy" ? 409 : 400, { error: error.message, code: error.code });
            log(`要求の処理に失敗しました: ${error?.message ?? error}`);
            return sendJson(res, 500, { error: "内部エラーが発生しました。" });
        }
    }

    async function start() {
        for (const name of ["index.html", "app.js", "style.css"]) assets.set(name, await fs.readFile(path.join(uiDirectory, name), "utf8"));
        server = createServer((req, res) => {
            handle(req, res).catch((error) => {
                log(`予期しないエラー: ${error?.message ?? error}`);
                if (!res.headersSent) sendJson(res, 500, { error: "内部エラーが発生しました。" });
            });
        });
        await new Promise((resolve, reject) => {
            server.once("error", reject);
            server.listen(0, "127.0.0.1", resolve);
        });
        port = server.address().port;
        return { port, url: `http://127.0.0.1:${port}/` };
    }

    async function close() {
        if (!server) return;
        const closing = server;
        server = null;
        await new Promise((resolve) => {
            closing.close(() => resolve());
            closing.closeAllConnections?.();
        });
    }

    return { start, close, get port() { return port; } };
}
