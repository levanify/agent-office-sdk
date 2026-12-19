import { createHash } from 'node:crypto'

export const typeOfView = 'text/html;profile=mcp-app'
export const addressOfView = (html: string): string => `ui://office/file-${createHash('sha256').update(html).digest('hex').slice(0, 12)}.html`
export const isOurView = (address: string): boolean => /^ui:\/\/office\/file(-[0-9a-f]{12})?\.html$/.test(address)
