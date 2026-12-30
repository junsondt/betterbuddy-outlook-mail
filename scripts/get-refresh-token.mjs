// 在自己的电脑上取得 Outlook 刷新令牌：node scripts/get-refresh-token.mjs
// 登录在微软的网页上完成，令牌只显示在这个窗口里，不会发到别处。
import { createHash, randomBytes } from 'node:crypto';
import { createServer } from 'node:http';
import { createInterface } from 'node:readline/promises';

const input = createInterface({ input: process.stdin, output: process.stdout });
const tenant = (await input.question('租户 ID（个人 outlook.com 邮箱填 consumers）：')).trim();
const clientId = (await input.question('应用程序 ID：')).trim();
input.close();
if (!/^[A-Za-z0-9.-]+$/.test(tenant) || !clientId) throw new Error('租户 ID 或应用程序 ID 没有填对。');

const scope = 'https://graph.microsoft.com/Mail.Read https://graph.microsoft.com/Mail.Send https://graph.microsoft.com/User.Read offline_access';
const base = `https://login.microsoftonline.com/${tenant}/oauth2/v2.0`;
const verifier = randomBytes(48).toString('base64url');
const state = randomBytes(16).toString('base64url');

const server = createServer();
await new Promise((resolve) => server.listen(0, 'localhost', resolve));
const redirectUri = `http://localhost:${server.address().port}`;

const url = `${base}/authorize?${new URLSearchParams({
  client_id: clientId,
  response_type: 'code',
  redirect_uri: redirectUri,
  scope,
  state,
  code_challenge: createHash('sha256').update(verifier).digest('base64url'),
  code_challenge_method: 'S256',
  prompt: 'select_account',
})}`;
console.log(`\n用浏览器打开下面的地址并登录：\n\n${url}\n`);

const code = await new Promise((resolve, reject) => {
  server.on('request', (request, response) => {
    const query = new URL(request.url, redirectUri).searchParams;
    response.setHeader('content-type', 'text/plain; charset=utf-8');
    if (query.get('state') !== state) return response.writeHead(404).end();
    response.end('已经收到，请回到命令行窗口。');
    if (query.get('code')) resolve(query.get('code'));
    else reject(new Error(`没有授权成功：${query.get('error')} ${query.get('error_description') ?? ''}`));
  });
});
server.close();
server.closeAllConnections();

const response = await fetch(`${base}/token`, {
  method: 'POST',
  body: new URLSearchParams({
    grant_type: 'authorization_code', client_id: clientId, code, redirect_uri: redirectUri, code_verifier: verifier, scope,
  }),
});
const data = await response.json();
if (!data.refresh_token) throw new Error(`没有取得刷新令牌：${data.error} ${data.error_description ?? ''}`);
console.log(`\n刷新令牌（相当于密码，只粘贴到 BetterBuddy 的连接里）：\n\n${data.refresh_token}\n`);
