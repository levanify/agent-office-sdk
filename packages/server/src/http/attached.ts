import type { Context } from 'hono'
import type { FileSent } from '../actions/moving-files.ts'

export const named = (how: 'attachment' | 'inline', name: string): string =>
  `${how}; filename="${name.replace(/[^\w .()-]/g, '_')}"; filename*=UTF-8''${encodeURIComponent(name).replace(/['()*]/g, (x) => `%${x.charCodeAt(0).toString(16).toUpperCase()}`)}`
export const attached = (c: Context, { bytes, type, name }: FileSent): Response =>
  c.body(new Uint8Array(bytes), 200, { 'content-type': type, 'content-disposition': named('attachment', name) })
