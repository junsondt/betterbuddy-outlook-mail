// 在开发电脑上模拟平台运行插件。邮件服务的接口也是模拟的，不会真的收发邮件。
import { mkdtempSync } from 'node:fs';
import { registerHooks } from 'node:module';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const sdk = `export const defineClawPlugin = (plugin) => plugin; export const toolFailureDetails = (report) => ({ failure: report });`;
registerHooks({
  resolve(specifier, context, next) {
    if (specifier === '@claw-company/plugin-sdk') {
      return { url: `data:text/javascript,${encodeURIComponent(sdk)}`, shortCircuit: true };
    }
    return next(/^\.\.?\/[\w/-]+$/.test(specifier) ? `${specifier}.ts` : specifier, context);
  },
});

export async function loadPlugin(config) {
  const plugin = (await import('../index.ts')).default;
  const host = { config, ctx: undefined, tools: new Map(), prompts: [], logs: [], prompted: [] };
  const log = (message) => host.logs.push(message);
  plugin.register({
    get pluginConfig() { return host.config; },
    logger: { info: log, warn: log, error: log },
    runtime: { getCallContext: () => host.ctx },
    registerTool: (tool) => host.tools.set(tool.name, tool),
    registerPromptContribution: (item) => host.prompts.push(item),
  });
  host.call = async (name, args = {}, overrides = {}) => {
    host.prompted = [];
    host.ctx = context(host, overrides);
    return host.tools.get(name).execute('call-1', args);
  };
  return host;
}

export const files = new Map();

function context(host, overrides) {
  const workspaceDir = mkdtempSync(join(tmpdir(), 'mail-plugin-'));
  return {
    agentId: 'a', sessionId: 's', authenticatedUserId: 'u-1', senderId: 'u-1', senderUsername: 'me@example.com',
    workspaceDir, workspacePathPrefix: 'files/', registered: [],
    async registerFile(path) { this.registered.push(path); },
    endpointIo: {
      resolveDefaultEndpoint: () => ({ type: 'session' }),
      async fileOp({ path, maxChars }) {
        if (!files.has(path)) return { ok: false, error: 'not found' };
        return { ok: true, text: files.get(path).slice(0, maxChars) };
      },
    },
    async requestCheckpoint(request) {
      host.prompted.push(request.payload.commandSummary);
      return { decision: 'allow' };
    },
    ...overrides,
  };
}

/** 用 routes 代替真实网络。每个 route 收到 { url, method, headers, body }，返回 [状态码, 内容, 响应头]，不处理时返回 undefined。 */
export function fakeNetwork(...routes) {
  const requests = [];
  globalThis.fetch = async (input, init = {}) => {
    const request = {
      url: new URL(input), method: init.method ?? 'GET', headers: new Headers(init.headers), body: String(init.body ?? ''),
    };
    requests.push(request);
    for (const route of routes) {
      const result = await route(request);
      if (!result) continue;
      const [status, content, headers] = result;
      const body = content instanceof Uint8Array || typeof content === 'string' ? content : JSON.stringify(content);
      return new Response([202, 200].includes(status) && !body ? null : body, { status, headers });
    }
    throw new TypeError(`unexpected request ${request.method} ${input}`);
  };
  return requests;
}
