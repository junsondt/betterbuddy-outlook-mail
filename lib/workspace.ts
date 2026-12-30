// 读写当前对话的工作区。两个邮件插件各有一份，内容相同。
import { createHash } from 'node:crypto';
import { mkdir, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import type { ToolCallContext } from '@claw-company/plugin-sdk';
import type { OutgoingFile } from './mime';
import { Notice } from './shared';

const TEXT_TYPES: Record<string, string> = {
  txt: 'text/plain', md: 'text/markdown', csv: 'text/csv', html: 'text/html', htm: 'text/html',
  json: 'application/json', xml: 'application/xml', ics: 'text/calendar', log: 'text/plain',
  yaml: 'text/plain', yml: 'text/plain', tsv: 'text/plain', svg: 'image/svg+xml',
};
const BINARY_TYPES: Record<string, string> = {
  pdf: 'application/pdf', png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif',
  webp: 'image/webp', zip: 'application/zip', doc: 'application/msword', xls: 'application/vnd.ms-excel',
  ppt: 'application/vnd.ms-powerpoint',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
};

/** 去掉路径和特殊字符。邮件里的附件名由发件人决定，不能直接当文件名用。 */
export function safeFileName(name: string): string {
  const clean = name
    .slice(0, 1000)
    .replace(/[\u0000-\u001f\u007f\u200e\u200f\u202a-\u202e\u2066-\u2069\\/:*?"<>|]/g, '_')
    .replace(/^[.\s]+|[.\s]+$/g, '');
  if (clean.length <= 75) return clean || 'attachment';
  const extension = /\.[A-Za-z0-9]{1,10}$/.exec(clean)?.[0] ?? '';
  return clean.slice(0, 75 - extension.length) + extension;
}

/** 平台对文本文件返回原文，对二进制文件返回 base64。 */
function toBytes(extension: string, content: string): Buffer {
  const isBase64 = content.length % 4 === 0 && /^[A-Za-z0-9+/]+={0,2}$/.test(content);
  return isBase64 && !(extension in TEXT_TYPES) ? Buffer.from(content, 'base64') : Buffer.from(content, 'utf8');
}

export async function readFiles(ctx: ToolCallContext, paths: unknown, maxBytes: number): Promise<OutgoingFile[]> {
  const files: OutgoingFile[] = [];
  let total = 0;
  for (const item of Array.isArray(paths) ? paths : []) {
    const path = String(item);
    const result = await ctx.endpointIo.fileOp({ op: 'read', path, maxChars: Math.ceil(maxBytes * 1.4) });
    if (!result.ok) throw new Notice(`没有读到附件 ${path}：${result.error}。邮件没有发送。`);
    const name = safeFileName(path.split(/[\\/]/).pop() ?? '');
    const extension = /\.([A-Za-z0-9]+)$/.exec(name)?.[1].toLowerCase() ?? '';
    const bytes = toBytes(extension, result.text);
    total += bytes.length;
    if (total > maxBytes) {
      throw new Notice(`附件合计不能超过 ${maxBytes / 1024 / 1024} MB，邮件没有发送。可以改为发送文件的共享链接。`);
    }
    const contentType = TEXT_TYPES[extension] ?? BINARY_TYPES[extension] ?? 'application/octet-stream';
    files.push({ path, name, contentType, bytes });
  }
  return files;
}

/** 保存收到的附件。文件名前加上邮件的短编号，不同邮件的同名附件不会互相覆盖。 */
export async function saveFile(
  ctx: ToolCallContext,
  messageId: string,
  index: number,
  name: string,
  bytes: Uint8Array,
): Promise<string> {
  const onUserDevice = ctx.endpointIo.resolveDefaultEndpoint().type === 'device';
  if (!ctx.workspaceDir || !ctx.registerFile || onUserDevice) {
    throw new Notice('当前工作区在用户的电脑上，不能保存附件，请改用云端工作区。');
  }
  const prefix = createHash('sha256').update(messageId).digest('hex').slice(0, 6);
  const fileName = `${prefix}-${index}-${safeFileName(name)}`;
  const directory = join(ctx.workspaceDir, 'mail-attachments');
  await mkdir(directory, { recursive: true });
  const file = join(directory, fileName);
  await writeFile(file, bytes);
  await ctx.registerFile(file);
  return `${ctx.workspacePathPrefix ?? ''}mail-attachments/${fileName}`;
}
