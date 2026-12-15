import path from "node:path";
import { fileURLToPath } from "node:url";
import { createCanvas, CanvasError, joinSession } from "@microsoft/copilot-sdk/extension";
import manifest from "./extension.json" with { type: "json" };
import { BridgeError, createBridge } from "./pipeline-bridge.mjs";
import { createStudioServer } from "./server.mjs";

const here = path.dirname(fileURLToPath(import.meta.url));
const repoRoot = path.resolve(here, "..", "..", "..");
const [declaration] = manifest.canvases;

let session;
const log = (message) => {
    // stdout は、JSON-RPC 専用なので、利用者への通知は session.log だけで行う。
    Promise.resolve(session?.log(message, { ephemeral: true })).catch(() => {});
};
const bridge = createBridge({ repoRoot, log });
const servers = new Map(); // instanceId → { studio, url }

async function ensureServer(instanceId) {
    let entry = servers.get(instanceId);
    if (!entry) {
        const studio = createStudioServer({ bridge, uiDirectory: path.join(here, "ui"), log });
        const { url } = await studio.start();
        entry = { studio, url };
        servers.set(instanceId, entry);
    }
    return entry;
}

const asCanvasError = (error) => (error instanceof BridgeError ? new CanvasError(error.code, error.message) : error);

const actionHandlers = {
    get_status: async () => bridge.getStatus(),
    prepare_sample: async () => {
        try {
            return await bridge.prepareSample();
        } catch (error) {
            throw asCanvasError(error);
        }
    },
    update_config: async ({ input }) => {
        try {
            return await bridge.updateConfig(input ?? {});
        } catch (error) {
            throw asCanvasError(error);
        }
    },
    run_environment_check: async ({ input }) => {
        try {
            return await bridge.runEnvironmentCheck({ checkGraph: input?.checkGraph ?? true, switchAccount: input?.switchAccount ?? false });
        } catch (error) {
            throw asCanvasError(error);
        }
    },
    run_pipeline: async ({ input }) => {
        try {
            return await bridge.runPipeline({ dryRun: input?.dryRun ?? true });
        } catch (error) {
            throw asCanvasError(error);
        }
    },
};

session = await joinSession({
    canvases: {
        definitions: [
            createCanvas({
                ...declaration,
                actions: declaration.actions?.map((action) => {
                    const handler = Object.hasOwn(actionHandlers, action.name) ? actionHandlers[action.name] : undefined;
                    if (typeof handler !== "function") throw new Error(`extension.json で宣言された action「${action.name}」に、ハンドラーがありません。`);
                    return { ...action, handler };
                }),
                open: async (ctx) => {
                    const { url } = await ensureServer(ctx.instanceId);
                    return { url, title: declaration.displayName, status: "ローカルで待ち受け中（127.0.0.1）" };
                },
                onClose: async (ctx) => {
                    const entry = servers.get(ctx.instanceId);
                    if (entry) {
                        servers.delete(ctx.instanceId);
                        await entry.studio.close();
                    }
                },
            }),
        ],
    },
});
