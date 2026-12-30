// 生成邮件原文（MIME）。两个邮件插件各有一份，内容相同。
import { randomUUID } from 'node:crypto';

export interface OutgoingFile {
  /** 工作区里的路径，只用来给用户核对。 */
  path: string;
  name: string;
  contentType: string;
  bytes: Uint8Array;
}

/** 收件人必须先用 addressList 或 replyRecipients 检查过。 */
export interface OutgoingMail {
  from: string;
  to: string[];
  cc: string[];
  bcc: string[];
  subject: string;
  body: string;
  attachments: OutgoingFile[];
  inReplyTo?: string;
  references?: string[];
}

/** 换行会让一个邮件头变成两个，必须去掉。 */
export function oneLine(value: string): string {
  return value.replace(/[\u0000-\u001f\u007f\u2028\u2029]+/g, ' ').trim();
}

/** 含中文的邮件头按 RFC 2047 编码，每段不超过 75 个字符，不从字的中间断开。 */
export function encodeHeader(value: string): string {
  const clean = oneLine(value);
  if (/^[\x20-\x7e]*$/.test(clean) && !clean.includes('=?') && clean.length <= 200) return clean;
  const words: string[] = [];
  let chunk = '';
  for (const char of clean) {
    if (Buffer.byteLength(chunk + char) > 45) {
      words.push(chunk);
      chunk = '';
    }
    chunk += char;
  }
  words.push(chunk);
  return words.map((word) => `=?UTF-8?B?${Buffer.from(word).toString('base64')}?=`).join('\r\n ');
}

function base64Lines(bytes: Uint8Array): string {
  return Buffer.from(bytes).toString('base64').replace(/.{76}(?=.)/g, '$&\r\n');
}

/** RFC 5987 编码的文件名，各种邮箱都能正确显示中文。 */
function encodeFileName(name: string): string {
  return encodeURIComponent(name).replace(/['()*!]/g, (c) => `%${c.charCodeAt(0).toString(16).toUpperCase()}`);
}

export function buildMime(mail: OutgoingMail): string {
  const addresses = (name: string, list: string[]) => (list.length ? [`${name}: ${list.join(',\r\n ')}`] : []);
  const headers = [
    `From: ${mail.from}`,
    ...addresses('To', mail.to),
    ...addresses('Cc', mail.cc),
    ...addresses('Bcc', mail.bcc),
    `Subject: ${encodeHeader(mail.subject)}`,
    `Date: ${new Date().toUTCString().replace('GMT', '+0000')}`,
    ...(mail.inReplyTo ? [`In-Reply-To: ${mail.inReplyTo}`] : []),
    ...(mail.references?.length ? [`References: ${mail.references.join('\r\n ')}`] : []),
    'MIME-Version: 1.0',
  ];
  const body = [
    'Content-Type: text/plain; charset=UTF-8',
    'Content-Transfer-Encoding: base64',
    '',
    base64Lines(Buffer.from(mail.body.replace(/\r\n?|\n/g, '\r\n'))),
  ];
  if (!mail.attachments.length) return [...headers, ...body, ''].join('\r\n');

  const boundary = `mail-${randomUUID()}`;
  const parts = mail.attachments.flatMap((file) => [
    `--${boundary}`,
    `Content-Type: ${file.contentType}`,
    'Content-Transfer-Encoding: base64',
    `Content-Disposition: attachment; filename*=UTF-8''${encodeFileName(file.name)}`,
    '',
    base64Lines(file.bytes),
  ]);
  return [
    ...headers,
    `Content-Type: multipart/mixed; boundary="${boundary}"`,
    '',
    `--${boundary}`,
    ...body,
    ...parts,
    `--${boundary}--`,
    '',
  ].join('\r\n');
}
