// 两个邮件插件共用的代码：身份、报错、网络请求、发送确认。outlook-mail 和 google-mail 里各有一份，内容相同。
import { createHash } from 'node:crypto';
import {
  toolFailureDetails,
  type ClawPluginApi,
  type ToolCallContext,
  type ToolFailureReport,
} from '@claw-company/plugin-sdk';
import type { OutgoingMail } from './mime';

export type RawConfig = Record<string, unknown>;

/** 正常的结果说明，例如“没有得到用户同意”。原样返回给 AI，不算工具失败。 */
export class Notice extends Error {}

/** 邮件服务出错。message 只有在 bad_request 时会交给 AI，其他类别由平台说明。 */
export class MailError extends Error {
  failure: ToolFailureReport;

  constructor(message: string, failure: ToolFailureReport) {
    super(message);
    this.failure = failure;
  }
}

/** 所有工具都经过这里：先确认当前用户，再执行，最后把错误转成平台要求的格式。 */
export async function runTool(
  api: ClawPluginApi,
  tool: string,
  work: (ctx: ToolCallContext, raw: RawConfig) => Promise<unknown>,
): Promise<unknown> {
  const ctx = api.runtime.getCallContext();
  const raw = api.pluginConfig ?? {};
  if (!ctx?.authenticatedUserId) return '没有识别到当前用户，请登录后再试。';
  if (ctx.channel?.sessionType === 'group') return '群聊里的内容所有人都能看到，不能在群聊里处理个人邮件，请私聊我。';
  try {
    const result = await work(ctx, raw);
    api.logger.info(`${tool} user=${ctx.authenticatedUserId} ok`);
    return result;
  } catch (error) {
    if (error instanceof Notice) return error.message;
    if (!(error instanceof MailError)) throw error;
    const { category, code, httpStatus } = error.failure;
    api.logger.warn(`${tool} user=${ctx.authenticatedUserId} failed ${category} ${httpStatus ?? ''} ${code ?? ''}`);
    return {
      content: [{ type: 'text', text: error.message }],
      isError: true,
      details: toolFailureDetails(error.failure),
    };
  }
}

export function text(raw: RawConfig, key: string): string {
  return String(raw[key] ?? '').trim();
}

export function requireText(raw: RawConfig, key: string, label: string): string {
  const value = text(raw, key);
  if (!value) throw new Notice(`插件配置里没有填写“${label}”，请联系管理员补充。`);
  return value;
}

/** 当前用户可以用来对照的标识：平台账号 ID；登录名只有确认是本人时才算。 */
function identitiesOf(ctx: ToolCallContext): string[] {
  const id = ctx.authenticatedUserId;
  if (!id) return [];
  const login = ctx.senderId === id ? ctx.senderUsername : undefined;
  return [id, login].filter((item): item is string => Boolean(item)).map((item) => item.trim().toLowerCase());
}

const splitList = (value: string) => value.split(/[,，;；\s]+/).filter(Boolean);

/** 企业模式：由平台识别出的用户决定打开哪个邮箱，AI 不能指定。 */
export function mailboxOfUser(ctx: ToolCallContext, raw: RawConfig): string {
  const table = new Map<string, string>();
  for (const pair of splitList(text(raw, 'accountMap'))) {
    const at = pair.indexOf('=');
    const mailbox = pair.slice(at + 1);
    if (at < 1 || !isEmail(mailbox)) throw new Notice('插件配置里的“账号对照表”格式不对，应为 登录名=邮箱，请联系管理员修改。');
    table.set(pair.slice(0, at).toLowerCase(), mailbox);
  }
  const identities = identitiesOf(ctx);
  for (const identity of identities) {
    const mailbox = table.get(identity);
    if (mailbox) return mailbox;
  }
  const login = identities[1];
  if (login && isEmail(login)) return login;
  throw new Notice(
    `当前账号没有对应的邮箱。请管理员在插件配置的“账号对照表”里增加一项：${ctx.authenticatedUserId}=邮箱地址`,
  );
}

/** 个人模式：令牌只属于一个邮箱，必须确认当前用户在允许名单里，避免共享连接时看到别人的邮件。 */
export function assertAllowedUser(ctx: ToolCallContext, raw: RawConfig): void {
  const allowed = splitList(requireText(raw, 'allowedUsers', '允许使用的登录名')).map((item) => item.toLowerCase());
  if (identitiesOf(ctx).some((identity) => allowed.includes(identity))) return;
  throw new Notice(
    `当前账号不在这个邮箱连接的“允许使用的登录名”里，不能使用。如果这是您自己的邮箱，请在连接里填写您的登录名，或者填写 ${ctx.authenticatedUserId}`,
  );
}

const EMAIL = /^[A-Za-z0-9.!#$%&'*+/=?^_`{|}~-]+@[A-Za-z0-9-]+(\.[A-Za-z0-9-]+)+$/;

export function isEmail(value: string): boolean {
  return value.length <= 254 && EMAIL.test(value);
}

/** 检查 AI 填写的收件人，去掉重复的。 */
export function addressList(value: unknown): string[] {
  const seen = new Map<string, string>();
  for (const item of Array.isArray(value) ? value : []) {
    const address = String(item).trim();
    if (!isEmail(address)) throw new Notice(`“${address}”不是有效的邮箱地址，邮件没有发送。`);
    seen.set(address.toLowerCase(), address);
  }
  return [...seen.values()];
}

export interface Original {
  subject: string;
  from: string[];
  replyTo: string[];
  to: string[];
  cc: string[];
}

/** 决定回复发给谁：优先用 replyTo；回复自己发出的邮件时，发给原来的收件人。 */
export function replyRecipients(original: Original, self: string, replyAll: boolean): { to: string[]; cc: string[] } {
  const used = new Set([self.toLowerCase()]);
  const take = (list: string[]) =>
    list.filter((address) => {
      const key = address.toLowerCase();
      if (!isEmail(address) || used.has(key)) return false;
      used.add(key);
      return true;
    });
  let to = take(original.replyTo.length ? original.replyTo : original.from);
  if (!to.length) to = take(original.to);
  if (!to.length) throw new Notice('原邮件里没有可以回复的地址，邮件没有发送。');
  return { to, cc: replyAll ? take([...original.to, ...original.cc]) : [] };
}

export function replySubject(subject: string): string {
  return /^(re|回复|答复)\s*[:：]/i.test(subject) ? subject : `Re: ${subject}`;
}

export function quoteOriginal(body: string, from: string, date: string, original: string): string {
  const quoted = clip(original, 20_000).replace(/\r\n?/g, '\n').split('\n').map((line) => `> ${line}`).join('\n');
  const time = date.replace(/^(\d{4}-\d\d-\d\d)T(\d\d:\d\d).*$/, '$1 $2（UTC）');
  return `${body}\n\n${time}，${from} 写道：\n${quoted}\n`;
}

/** 从 In-Reply-To、References 这类邮件头里取出邮件编号，丢掉其他内容。 */
export function messageIds(...values: (string | undefined)[]): string[] {
  const all = values.flatMap((value) => value?.match(/<[^<>\s]+>/g) ?? []);
  return [...new Set(all)].slice(-20);
}

export function clip(value: string, max: number): string {
  return value.length > max ? `${value.slice(0, max)}\n……（共 ${value.length} 字，后面的已省略）` : value;
}

export function assertNotCron(ctx: ToolCallContext): void {
  if (ctx.triggeredByCron) throw new Notice('定时任务里没有人确认，不能发送邮件。');
}

/** 弹窗请用户核对完整的收件人、附件和正文。只有明确允许才返回，否则抛出 Notice。 */
export async function confirmSend(ctx: ToolCallContext, mail: OutgoingMail, body: string, note = ''): Promise<void> {
  const lines = [
    `发件人：${mail.from}`,
    `收件人：${mail.to.join('、') || '（无）'}`,
    ...(mail.cc.length ? [`抄送：${mail.cc.join('、')}`] : []),
    ...(mail.bcc.length ? [`密送：${mail.bcc.join('、')}`] : []),
    `主题：${mail.subject}`,
    ...mail.attachments.map((file) => `附件：${file.path}（${Math.ceil(file.bytes.length / 1024)} KB）`),
    '',
    clip(body, 3000),
    ...(note ? ['', note] : []),
  ];
  const answer = await ctx.requestCheckpoint?.({
    type: 'confirm',
    payload: { commandSummary: `发送邮件\n${lines.join('\n')}`, riskNote: '发出后不能撤回。' },
  });
  if (!answer) throw new Notice('当前渠道不能弹窗确认，邮件没有发送。请到 BetterBuddy 网页上操作。');
  if (answer.decision !== 'allow') throw new Notice('没有得到用户同意，邮件没有发送。');
}

export interface HttpRequest {
  method?: 'GET' | 'POST';
  headers?: Record<string, string>;
  body?: string | Uint8Array<ArrayBuffer>;
  timeoutMs?: number;
  stopSignal?: AbortSignal;
  /** 这次请求会发出邮件。中途出错时不能确定有没有成功，要报告成 timeout，让 AI 先查已发送邮件。 */
  sends?: boolean;
}

export interface HttpResponse {
  status: number;
  headers: Headers;
  bytes: Buffer;
}

export async function http(url: string, request: HttpRequest = {}): Promise<HttpResponse> {
  const timeout = AbortSignal.timeout(request.timeoutMs ?? 30_000);
  try {
    const response = await fetch(url, {
      method: request.method ?? 'GET',
      headers: request.headers,
      body: request.body,
      signal: request.stopSignal ? AbortSignal.any([timeout, request.stopSignal]) : timeout,
    });
    const bytes = Buffer.from(await response.arrayBuffer());
    if (response.status >= 500) {
      throw new MailError('邮件服务出错了', {
        category: request.sends ? 'timeout' : 'unavailable',
        httpStatus: response.status,
      });
    }
    if (response.status === 429) throw rateLimited(response.headers, 429);
    return { status: response.status, headers: response.headers, bytes };
  } catch (error) {
    if (error instanceof MailError || request.stopSignal?.aborted) throw error;
    if (timeout.aborted) throw new MailError('邮件服务没有按时返回', { category: 'timeout' });
    throw new MailError('连不上邮件服务', { category: request.sends ? 'timeout' : 'unavailable' });
  }
}

export function rateLimited(headers: Headers, httpStatus: number): MailError {
  const retryAfterSeconds = Number(headers.get('retry-after')) || undefined;
  return new MailError('邮件服务限流了', { category: 'rate_limited', httpStatus, retryAfterSeconds });
}

export function parseJson(bytes: Buffer): any {
  try {
    return JSON.parse(bytes.toString('utf8'));
  } catch {
    return {};
  }
}

/** 平台要求错误码只用大写字母、数字和下划线。 */
export function errorCode(value: unknown): string | undefined {
  return String(value ?? '').replace(/[^A-Za-z0-9]+/g, '_').toUpperCase().slice(0, 60) || undefined;
}

// 访问令牌只放在内存里，不写进 api.runtime.state（那里是明文保存的）。
const tokens = new Map<string, { token: string; expiresAt: number }>();

export function secretKey(...parts: string[]): string {
  return createHash('sha256').update(JSON.stringify(parts)).digest('hex');
}

export async function cachedToken(
  key: string,
  load: () => Promise<{ token: string; expiresInSeconds: number }>,
): Promise<string> {
  const now = Date.now();
  const hit = tokens.get(key);
  if (hit && hit.expiresAt > now) return hit.token;
  for (const [oldKey, item] of tokens) if (item.expiresAt <= now) tokens.delete(oldKey);
  const { token, expiresInSeconds } = await load();
  tokens.set(key, { token, expiresAt: Date.now() + (expiresInSeconds - 120) * 1000 });
  return token;
}

export function forgetToken(key: string): void {
  tokens.delete(key);
}

/** 时间参数必须带时区，避免服务器和用户时区不同时查错日期。 */
export function parseTime(value: unknown, name: string): Date | undefined {
  if (value === undefined || value === null || value === '') return undefined;
  const time = new Date(String(value));
  if (!/T.*(Z|[+-]\d{2}:\d{2})$/.test(String(value)) || Number.isNaN(time.getTime())) {
    throw new Notice(`${name} 要写成带时区的时间，例如 2026-12-01T00:00:00+08:00。`);
  }
  return time;
}

/** 邮件编号只会包含这些字符。提前检查，避免拼出别的接口地址。 */
export function messageId(value: unknown): string {
  const id = String(value ?? '');
  if (!/^[A-Za-z0-9_=+/-]{1,1000}$/.test(id)) throw new Notice('邮件编号不对，请使用搜索结果里的 id。');
  return encodeURIComponent(id);
}

export function pickAttachment<T>(list: T[], value: unknown): T {
  const item = list[Number(value) - 1];
  if (!item) throw new Notice(`没有第 ${value} 个附件，这封邮件共有 ${list.length} 个附件。`);
  return item;
}

export const MAX_DOWNLOAD_BYTES = 25 * 1024 * 1024;

export function assertDownloadable(size: number): void {
  if (size > MAX_DOWNLOAD_BYTES) throw new Notice('附件超过 25 MB，不能保存，请直接在邮箱里下载。');
}
