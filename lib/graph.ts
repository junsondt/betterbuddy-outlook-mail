// Microsoft Graph 邮件接口。只负责登录、请求和整理数据，工具在 index.ts 里登记。
import type { ToolCallContext } from '@claw-company/plugin-sdk';
import { buildMime, type OutgoingMail } from './mime';
import {
  assertAllowedUser, assertDownloadable, cachedToken, clip, errorCode, forgetToken, http, isEmail, MailError,
  mailboxOfUser, messageId, messageIds, Notice, parseJson, pickAttachment, requireText, secretKey, text,
  type HttpRequest, type HttpResponse, type Original, type RawConfig,
} from './shared';

const GRAPH = 'https://graph.microsoft.com/v1.0';
const DELEGATED_SCOPE = [
  'https://graph.microsoft.com/Mail.Read',
  'https://graph.microsoft.com/Mail.Send',
  'https://graph.microsoft.com/User.Read',
  'offline_access',
].join(' ');

/** Graph 对单次请求的大小有限制，附件又要经过两层 base64，所以合计只允许 2 MB。 */
export const MAX_ATTACHMENT_BYTES = 2 * 1024 * 1024;

const FOLDERS: Record<string, string> = {
  inbox: 'inbox', sent: 'sentitems', drafts: 'drafts', junk: 'junkemail', deleted: 'deleteditems', archive: 'archive',
};
export const FOLDER_NAMES = [...Object.keys(FOLDERS), 'all'];

export interface SearchOptions {
  query?: string;
  from?: string;
  folder: string;
  unreadOnly: boolean;
  since?: Date;
  until?: Date;
  limit: number;
}

interface Person {
  emailAddress?: { name?: string; address?: string };
}

const address = (person?: Person) => person?.emailAddress?.address ?? '';
const addresses = (people?: Person[]) => (people ?? []).map(address).filter(Boolean);
const show = (person?: Person) => {
  const name = person?.emailAddress?.name;
  return name && name !== address(person) ? `${name} <${address(person)}>` : address(person);
};

export class OutlookMailbox {
  private readonly root: string;
  private readonly tokenKey: string;
  private readonly tokenForm: Record<string, string>;
  private readonly tenantId: string;
  private readonly stopSignal?: AbortSignal;
  private readonly fixedAddress?: string;

  constructor(ctx: ToolCallContext, raw: RawConfig) {
    this.stopSignal = ctx.abortSignal;
    this.tenantId = requireText(raw, 'tenantId', '租户 ID');
    if (!/^[A-Za-z0-9.-]+$/.test(this.tenantId)) throw new Notice('插件配置里的“租户 ID”格式不对，请联系管理员修改。');
    const client_id = requireText(raw, 'clientId', '应用程序 ID');

    if (text(raw, 'authMode') === 'personal') {
      assertAllowedUser(ctx, raw);
      this.root = '/me';
      this.tokenForm = {
        grant_type: 'refresh_token',
        client_id,
        refresh_token: requireText(raw, 'refreshToken', '刷新令牌'),
        scope: DELEGATED_SCOPE,
      };
    } else {
      this.fixedAddress = mailboxOfUser(ctx, raw);
      this.root = `/users/${encodeURIComponent(this.fixedAddress)}`;
      this.tokenForm = {
        grant_type: 'client_credentials',
        client_id,
        client_secret: requireText(raw, 'clientSecret', '客户端密码'),
        scope: 'https://graph.microsoft.com/.default',
      };
    }
    this.tokenKey = secretKey(this.tenantId, ...Object.values(this.tokenForm));
  }

  private token(): Promise<string> {
    return cachedToken(this.tokenKey, async () => {
      const response = await http(`https://login.microsoftonline.com/${this.tenantId}/oauth2/v2.0/token`, {
        method: 'POST',
        headers: { 'content-type': 'application/x-www-form-urlencoded' },
        body: new URLSearchParams(this.tokenForm).toString(),
        stopSignal: this.stopSignal,
      });
      const data = parseJson(response.bytes);
      if (response.status !== 200 || !data.access_token) {
        // 不要把 error_description 返回出去，里面可能有租户信息。错误码写进日志，方便管理员查原因。
        const code = data.error_codes?.[0] ? `AADSTS${data.error_codes[0]}` : errorCode(data.error);
        throw new MailError('微软没有接受登录信息', { category: 'auth', httpStatus: response.status, code });
      }
      return { token: String(data.access_token), expiresInSeconds: Number(data.expires_in) || 3600 };
    });
  }

  private async call(pathOrUrl: string, request: HttpRequest = {}): Promise<HttpResponse> {
    const url = pathOrUrl.startsWith('/') ? `${GRAPH}${pathOrUrl}` : pathOrUrl;
    // 翻页地址由 Graph 返回，仍然检查一遍，避免把令牌发到别的地址。
    if (!url.startsWith(`${GRAPH}/`)) throw new MailError('翻页地址不对', { category: 'internal' });
    const response = await http(url, {
      ...request,
      stopSignal: this.stopSignal,
      headers: {
        prefer: 'outlook.body-content-type="text", IdType="ImmutableId"',
        ...request.headers,
        authorization: `Bearer ${await this.token()}`,
      },
    });
    const httpStatus = response.status;
    if (httpStatus < 300) return response;

    const detail = parseJson(response.bytes).error ?? {};
    const code = errorCode(detail.code);
    if (httpStatus === 401) {
      forgetToken(this.tokenKey);
      throw new MailError('微软不接受这个令牌', { category: 'auth', httpStatus, code });
    }
    if (httpStatus === 403) throw new MailError('没有访问这个邮箱的权限', { category: 'permission', httpStatus, code });
    const reason = `${detail.code ?? ''} ${detail.message ?? ''}`.trim().slice(0, 500);
    throw new MailError(`Outlook 没有接受请求：${reason || `HTTP ${httpStatus}`}`, { category: 'bad_request', httpStatus, code });
  }

  private async json(pathOrUrl: string): Promise<any> {
    return parseJson((await this.call(pathOrUrl)).bytes);
  }

  async address(): Promise<string> {
    if (this.fixedAddress) return this.fixedAddress;
    const me = await this.json('/me?$select=mail,userPrincipalName');
    const found = [me.mail, me.userPrincipalName].find((item) => isEmail(String(item ?? '')));
    if (!found) throw new Notice('没有取得这个账号的邮箱地址。');
    return found;
  }

  async search(options: SearchOptions) {
    const { since, until, limit } = options;
    const clean = (value?: string) => (value ?? '').replace(/["\\]/g, ' ').trim();
    const query = clean(options.query);
    const from = clean(options.from);
    const useSearch = Boolean(query || from);
    const params: Record<string, string> = {
      $select: 'id,subject,from,toRecipients,receivedDateTime,isRead,hasAttachments,bodyPreview',
      $top: String(useSearch ? 50 : limit),
    };
    if (useSearch) {
      // $search 不和 $filter、$orderby 一起用。日期按天放宽一天，再在下面精确筛选。
      const day = (time: Date, shift: number) => new Date(time.getTime() + shift * 86_400_000).toISOString().slice(0, 10);
      const clauses = [
        query,
        from && (/\s/.test(from) ? `from:\\"${from}\\"` : `from:${from}`),
        since && `received>=${day(since, -1)}`,
        until && `received<=${day(until, 1)}`,
      ];
      params.$search = `"${clauses.filter(Boolean).join(' ')}"`;
    } else {
      // 排序用到的字段必须写在筛选条件的最前面，否则 Graph 会报 InefficientFilter。
      const filters = [`receivedDateTime ge ${(since ?? new Date(0)).toISOString()}`];
      if (until) filters.push(`receivedDateTime lt ${until.toISOString()}`);
      if (options.unreadOnly) filters.push('isRead eq false');
      params.$filter = filters.join(' and ');
      params.$orderby = 'receivedDateTime desc';
    }
    const keep = (message: any) => {
      const received = Date.parse(message.receivedDateTime);
      return (!since || received >= since.getTime())
        && (!until || received < until.getTime())
        && (!options.unreadOnly || message.isRead === false);
    };

    const folder = options.folder === 'all' ? '' : `/mailFolders/${FOLDERS[options.folder] ?? 'inbox'}`;
    const found: any[] = [];
    let next: string | undefined = `${this.root}${folder}/messages?${encodeQuery(params)}`;
    for (let page = 0; next && page < 5 && found.length <= limit; page += 1) {
      const data: any = await this.json(next);
      found.push(...(data.value ?? []).filter(keep));
      next = data['@odata.nextLink'];
      if (!useSearch && found.length >= limit) break;
    }
    return {
      hasMore: found.length > limit || Boolean(next),
      messages: found.slice(0, limit).map((message) => ({
        id: message.id,
        from: show(message.from),
        to: (message.toRecipients ?? []).slice(0, 10).map(show),
        subject: message.subject ?? '',
        received: message.receivedDateTime,
        unread: message.isRead === false,
        hasAttachments: Boolean(message.hasAttachments),
        preview: String(message.bodyPreview ?? '').slice(0, 200),
      })),
    };
  }

  private message(id: unknown): Promise<any> {
    const select = 'id,subject,from,replyTo,toRecipients,ccRecipients,receivedDateTime,body,internetMessageId,internetMessageHeaders';
    return this.json(`${this.root}/messages/${messageId(id)}?$select=${select}`);
  }

  private async attachments(id: unknown): Promise<any[]> {
    const path = `${this.root}/messages/${messageId(id)}/attachments?$select=id,name,contentType,size,isInline`;
    return (await this.json(path)).value ?? [];
  }

  async read(id: unknown) {
    const [message, files] = await Promise.all([this.message(id), this.attachments(id)]);
    return {
      id: message.id,
      subject: message.subject ?? '',
      from: show(message.from),
      to: (message.toRecipients ?? []).map(show),
      cc: (message.ccRecipients ?? []).map(show),
      received: message.receivedDateTime,
      body: clip(String(message.body?.content ?? ''), 50_000),
      attachments: files.map((file, index) => ({
        number: index + 1, name: file.name, contentType: file.contentType, size: file.size, inline: Boolean(file.isInline),
      })),
    };
  }

  async download(id: unknown, number: unknown): Promise<{ name: string; bytes: Buffer }> {
    const file = pickAttachment(await this.attachments(id), number);
    const type = String(file['@odata.type'] ?? '');
    if (type.endsWith('referenceAttachment')) throw new Notice('这个附件是云盘链接，不是文件，请在 Outlook 里打开。');
    assertDownloadable(Number(file.size) || 0);
    const path = `${this.root}/messages/${messageId(id)}/attachments/${messageId(file.id)}/$value`;
    const { bytes } = await this.call(path, { timeoutMs: 120_000 });
    // 作为附件转来的邮件没有扩展名，内容是邮件原文。
    const name = String(file.name || 'attachment');
    return { name: type.endsWith('itemAttachment') && !/\.\w{2,4}$/.test(name) ? `${name}.eml` : name, bytes };
  }

  async original(id: unknown): Promise<Original & { body: string; fromText: string; date: string; inReplyTo?: string; references: string[] }> {
    const message = await this.message(id);
    const earlier = (message.internetMessageHeaders ?? []).find((item: any) => /^references$/i.test(item.name))?.value;
    return {
      subject: message.subject ?? '',
      from: addresses([message.from]),
      replyTo: addresses(message.replyTo),
      to: addresses(message.toRecipients),
      cc: addresses(message.ccRecipients),
      body: String(message.body?.content ?? ''),
      fromText: show(message.from),
      date: message.receivedDateTime ?? '',
      inReplyTo: messageIds(message.internetMessageId)[0],
      references: messageIds(earlier, message.internetMessageId),
    };
  }

  /** 用邮件原文发送：收件人完全由插件写明，和用户在弹窗里核对的一致。 */
  async send(mail: OutgoingMail): Promise<void> {
    await this.token(); // 先登录。登录失败时邮件肯定没有发出，不会报告成“不确定”。
    await this.call(`${this.root}/sendMail`, {
      method: 'POST',
      headers: { 'content-type': 'text/plain' },
      body: Buffer.from(buildMime(mail)).toString('base64'),
      timeoutMs: 120_000,
      sends: true,
    });
  }
}

function encodeQuery(params: Record<string, string>): string {
  return Object.entries(params).map(([key, value]) => `${key}=${encodeURIComponent(value)}`).join('&');
}
