import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import test from 'node:test';
import { fakeNetwork, files, loadPlugin } from './harness.mjs';

const company = { tenantId: 'tenant', clientId: 'client', clientSecret: 'SECRET-VALUE' };
const personal = {
  authMode: 'personal', tenantId: 'tenant', clientId: 'client', refreshToken: 'REFRESH-VALUE', allowedUsers: 'me@example.com',
};
const person = (address, name = address) => ({ emailAddress: { name, address } });
const original = {
  id: 'AAMk=', subject: '报价', from: person('li@partner.com', '李四'), replyTo: [],
  toRecipients: [person('Me@example.com'), person('wang@example.com')], ccRecipients: [person('zhao@example.com')],
  receivedDateTime: '2026-12-01T02:00:00Z', body: { contentType: 'text', content: '第一行\r\n第二行' },
  internetMessageId: '<abc@partner.com>', internetMessageHeaders: [{ name: 'References', value: '<old@partner.com>\r\n <old2@partner.com>' }],
};
const token = ({ url }) => url.host === 'login.microsoftonline.com' && [200, { access_token: 'ACCESS', expires_in: 3600 }];
const graph = (path, reply) => (request) =>
  request.url.host === 'graph.microsoft.com' && decodeURIComponent(request.url.pathname) === `/v1.0${path}` && reply(request);
const sent = (requests) => {
  const request = requests.find((item) => item.url.pathname.endsWith('/sendMail'));
  return request && Buffer.from(request.body, 'base64').toString();
};
const USER = '/users/me@example.com';

test('清单、工具名和固定提示符合指南', async () => {
  const manifest = JSON.parse(readFileSync(new URL('../claw.plugin.json', import.meta.url), 'utf8'));
  const host = await loadPlugin(company);
  assert.equal((await import('../index.ts')).default.id, manifest.id);
  assert.match(manifest.id, /^[a-z0-9][a-z0-9-]{0,62}[a-z0-9]$/);
  assert.equal(host.tools.size, 5);
  for (const tool of host.tools.values()) {
    assert.match(tool.name, /^outlook_mail_[a-z_]+$/);
    assert.equal(tool.parameters.type, 'object');
    assert.equal(tool.dangerLevel, /send|reply/.test(tool.name) ? 'dangerous' : 'safe');
  }
  for (const item of host.prompts) assert.ok(item.render().length <= item.maxTokens * 4);
});

test('没有关键词时用 $filter，只查当前用户的邮箱', async () => {
  const host = await loadPlugin(company);
  const requests = fakeNetwork(token, graph(`${USER}/mailFolders/inbox/messages`, () =>
    [200, { value: [{ ...original, isRead: false, bodyPreview: '你好' }] }]));
  const result = await host.call('outlook_mail_search', { unread_only: true, since: '2026-12-01T00:00:00+08:00' });
  assert.equal(result.messages[0].from, '李四 <li@partner.com>');
  assert.equal(result.hasMore, false);
  const query = requests.at(-1).url.searchParams;
  assert.equal(query.get('$filter'), 'receivedDateTime ge 2026-11-30T16:00:00.000Z and isRead eq false');
  assert.equal(query.get('$search'), null);
  assert.equal(requests.at(-1).headers.get('authorization'), 'Bearer ACCESS');
});

test('有关键词时用 $search，再精确筛选时间和未读', async () => {
  const host = await loadPlugin(company);
  const item = (id, receivedDateTime, isRead) => ({ ...original, id, receivedDateTime, isRead });
  const requests = fakeNetwork(token, graph(`${USER}/messages`, ({ url }) => url.searchParams.has('$skip')
    ? [200, { value: [item('d', '2026-12-02T00:00:00Z', false)] }]
    : [200, {
      value: [item('a', '2026-12-04T00:00:00Z', false), item('b', '2026-12-03T00:00:00Z', false), item('c', '2026-12-03T00:00:00Z', true)],
      '@odata.nextLink': `https://graph.microsoft.com/v1.0${USER}/messages?$skip=3`,
    }]));
  const result = await host.call('outlook_mail_search', {
    query: '报价 "x', from: '李 四', folder: 'all', unread_only: true, since: '2026-12-01T00:00:00Z', until: '2026-12-04T00:00:00Z',
  });
  assert.deepEqual(result.messages.map((message) => message.id), ['b', 'd']);
  const query = requests.find((item) => item.url.searchParams.has('$search')).url.searchParams;
  assert.equal(query.get('$search'), '"报价  x from:\\"李 四\\" received>=2026-11-30 received<=2026-12-05"');
  assert.equal(query.get('$filter'), null);
  assert.equal(query.get('$orderby'), null);
});

test('翻页地址不是 Graph 时不发送令牌', async () => {
  const host = await loadPlugin(company);
  const requests = fakeNetwork(token, graph(`${USER}/messages`, () => [200, { value: [], '@odata.nextLink': 'https://evil.test/x' }]));
  const result = await host.call('outlook_mail_search', { query: 'x', folder: 'all' });
  assert.equal(result.details.failure.category, 'internal');
  assert.ok(requests.every((item) => item.url.host !== 'evil.test'));
});

test('识别不到用户、登录名对不上、群聊时拒绝，不发出请求', async () => {
  const host = await loadPlugin(company);
  const requests = fakeNetwork();
  assert.match(await host.call('outlook_mail_search', {}, { authenticatedUserId: null }), /没有识别到当前用户/);
  assert.match(await host.call('outlook_mail_search', {}, { senderId: 'u-2' }), /没有对应的邮箱.*u-1=/);
  assert.match(await host.call('outlook_mail_search', {}, { senderUsername: 'admin' }), /没有对应的邮箱/);
  assert.match(await host.call('outlook_mail_search', {}, { channel: { type: 'teams', sessionType: 'group', conversationId: 'c' } }), /群聊/);
  host.config = { ...personal, allowedUsers: 'other@example.com' };
  assert.match(await host.call('outlook_mail_search'), /不能使用/);
  host.config = { ...personal, allowedUsers: '' };
  assert.match(await host.call('outlook_mail_search'), /没有填写/);
  assert.equal(requests.length, 0);
});

test('对照表支持登录名和平台账号 ID', async () => {
  const host = await loadPlugin({ ...company, accountMap: 'Admin=boss@example.com, u-9=nine@example.com' });
  const seen = [];
  fakeNetwork(token, ({ url }) => { seen.push(decodeURIComponent(url.pathname)); return [200, { value: [] }]; });
  await host.call('outlook_mail_search', {}, { senderUsername: 'admin' });
  await host.call('outlook_mail_search', {}, { authenticatedUserId: 'u-9', senderId: 'x', senderUsername: 'admin' });
  assert.deepEqual(seen, ['/v1.0/users/boss@example.com/mailFolders/inbox/messages', '/v1.0/users/nine@example.com/mailFolders/inbox/messages']);
});

test('发送邮件：弹窗内容和实际发出的一致', async () => {
  const host = await loadPlugin(company);
  const pdf = Buffer.from([0x25, 0x50, 0x44, 0x46, 0, 255, 1]);
  files.set('files/uploads/报价 单.pdf', pdf.toString('base64'));
  files.set('files/note.txt', 'abcd');
  const requests = fakeNetwork(token, graph(`${USER}/sendMail`, () => [202, '']));
  const subject = `关于年度报价的说明，请查收${'长'.repeat(60)}`;
  const result = await host.call('outlook_mail_send', {
    to: ['li@partner.com', 'LI@partner.com'], cc: ['wang@example.com'], bcc: ['zhao@example.com'],
    subject: `${subject}\r\nBcc: evil@evil.test`, body: '您好：\n附件是报价。', attachments: ['files/uploads/报价 单.pdf', 'files/note.txt'],
  });
  assert.match(result, /已提交发送/);
  assert.match(host.prompted[0], /收件人：LI@partner.com\n抄送：wang@example.com\n密送：zhao@example.com/);
  assert.match(host.prompted[0], /附件：files\/uploads\/报价 单.pdf/);
  const mime = sent(requests);
  assert.equal(mime.match(/^Bcc:/gm).length, 1);
  assert.ok(mime.split('\r\n').every((line) => line.length <= 200));
  assert.ok(mime.includes(pdf.toString('base64')) && mime.includes(Buffer.from('abcd').toString('base64')));
  assert.equal(requests.at(-1).headers.get('content-type'), 'text/plain');
  if (process.env.MIME_OUT) writeFileSync(process.env.MIME_OUT, mime);
});

test('没有得到同意、渠道不能弹窗、定时任务、地址不对、附件太大时都不发送', async () => {
  const host = await loadPlugin(company);
  const requests = fakeNetwork(token);
  const mail = { to: ['li@partner.com'], subject: 's', body: 'b' };
  const send = (args, overrides) => host.call('outlook_mail_send', { ...mail, ...args }, overrides);
  assert.match(await send({}, { requestCheckpoint: async () => ({ decision: 'deny' }) }), /没有得到用户同意/);
  assert.match(await send({}, { requestCheckpoint: async () => null }), /不能弹窗/);
  assert.match(await send({}, { requestCheckpoint: undefined }), /不能弹窗/);
  assert.match(await send({}, { triggeredByCron: true }), /定时任务/);
  assert.match(await send({ to: ['a@b.com\r\nBcc: x@y.com'] }), /不是有效的邮箱地址/);
  assert.match(await send({ attachments: ['files/none'] }), /没有读到附件/);
  files.set('files/big.bin', 'A'.repeat(4_000_000));
  assert.match(await send({ attachments: ['files/big.bin'] }), /不能超过 2 MB/);
  assert.ok(requests.every((item) => !item.url.pathname.endsWith('/sendMail')));
});

test('回复全部：排除自己，带上原文和对话编号', async () => {
  const host = await loadPlugin(company);
  const requests = fakeNetwork(token, graph(`${USER}/messages/AAMk=`, () => [200, original]), graph(`${USER}/sendMail`, () => [202, '']));
  await host.call('outlook_mail_reply', { id: 'AAMk=', body: '收到', reply_all: true });
  const mime = sent(requests);
  assert.match(mime, /^To: li@partner.com\r$/m);
  assert.match(mime, /^Cc: wang@example.com,\r\n zhao@example.com\r$/m);
  assert.match(mime, /^In-Reply-To: <abc@partner.com>\r$/m);
  assert.match(mime, /^References: <old@partner.com>\r\n <old2@partner.com>\r\n <abc@partner.com>\r$/m);
  const body = Buffer.from(mime.split('\r\n\r\n')[1], 'base64').toString();
  assert.equal(body, '收到\r\n\r\n2026-12-01 02:00（UTC），李四 <li@partner.com> 写道：\r\n> 第一行\r\n> 第二行\r\n');
  await host.call('outlook_mail_reply', { id: 'AAMk=', body: '收到' });
  assert.doesNotMatch(host.prompted[0], /抄送/);
});

test('阅读邮件和保存附件，附件名不能跳出目录', async () => {
  const host = await loadPlugin(company);
  const list = [
    { '@odata.type': '#microsoft.graph.fileAttachment', id: 'F1', name: '../../evil‮.pdf', contentType: 'application/pdf', size: 3 },
    { '@odata.type': '#microsoft.graph.referenceAttachment', id: 'F2', name: 'link', size: 3 },
  ];
  fakeNetwork(token, graph(`${USER}/messages/AAMk=`, () => [200, original]),
    graph(`${USER}/messages/AAMk=/attachments`, () => [200, { value: list }]),
    graph(`${USER}/messages/AAMk=/attachments/F1/$value`, () => [200, new Uint8Array([1, 0, 255])]));
  const mail = await host.call('outlook_mail_read', { id: 'AAMk=' });
  assert.equal(mail.attachments[1].number, 2);
  const result = await host.call('outlook_mail_save_attachment', { id: 'AAMk=', number: 1 });
  const [, name] = /files\/mail-attachments\/([^/\\]+)$/.exec(result);
  assert.match(name, /^[0-9a-f]{6}-1-_.*evil_\.pdf$/);
  assert.deepEqual([...readFileSync(host.ctx.registered[0])], [1, 0, 255]);
  assert.match(await host.call('outlook_mail_save_attachment', { id: 'AAMk=', number: 2 }), /云盘链接/);
  assert.match(await host.call('outlook_mail_save_attachment', { id: 'AAMk=', number: 3 }), /共有 2 个附件/);
  assert.match(await host.call('outlook_mail_read', { id: '../x' }), /编号不对/);
});

test('失败时报告正确的类别，不泄露密钥', async () => {
  const host = await loadPlugin({ ...company, clientSecret: 'SECRET-OTHER' });
  fakeNetwork(() => [401, { error: 'invalid_client', error_codes: [7000215], error_description: 'tenant detail' }]);
  const auth = await host.call('outlook_mail_search');
  assert.deepEqual(auth.details.failure, { category: 'auth', httpStatus: 401, code: 'AADSTS7000215' });
  host.config = company;
  const cases = [
    [401, 'auth'], [403, 'permission'], [404, 'bad_request'], [429, 'rate_limited'], [503, 'unavailable'],
  ];
  for (const [status, category] of cases) {
    fakeNetwork(token, () => [status, { error: { code: 'ErrorX', message: 'why' } }, { 'retry-after': '7' }]);
    const result = await host.call('outlook_mail_search');
    assert.equal(result.isError, true);
    assert.equal(result.details.failure.category, category);
    if (status === 429) assert.equal(result.details.failure.retryAfterSeconds, 7);
    if (status === 404) assert.match(result.content[0].text, /ErrorX why/);
  }
  const mail = { to: ['li@partner.com'], subject: 's', body: 'b' };
  fakeNetwork(token, () => [503, '']);
  assert.equal((await host.call('outlook_mail_send', mail)).details.failure.category, 'timeout');
  fakeNetwork(token);
  assert.equal((await host.call('outlook_mail_send', mail)).details.failure.category, 'timeout');
  assert.doesNotMatch(JSON.stringify([host.logs, auth]), /SECRET|ACCESS|tenant detail/);
});

test('个人授权：用刷新令牌登录，访问 /me', async () => {
  const host = await loadPlugin(personal);
  const requests = fakeNetwork(token,
    graph('/me', () => [200, { mail: null, userPrincipalName: 'me@outlook.com' }]), graph('/me/sendMail', () => [202, '']));
  await host.call('outlook_mail_send', { to: ['li@partner.com'], subject: 's', body: 'b' });
  const form = new URLSearchParams(requests[0].body);
  assert.equal(form.get('grant_type'), 'refresh_token');
  assert.equal(form.get('client_secret'), null);
  assert.match(sent(requests), /^From: me@outlook.com\r$/m);
});
