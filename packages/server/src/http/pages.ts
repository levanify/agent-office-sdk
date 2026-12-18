import { createHash } from 'node:crypto'
import type { Context } from 'hono'

export interface Html { readonly markup: string }
const escaped = (text: string): string => text.replace(/[&<>"']/g, (x) => `&#${x.charCodeAt(0)};`)
type Part = string | number | Html | readonly Html[] | undefined
const shown = (part: Part): string => (part === undefined ? '' : typeof part === 'string' || typeof part === 'number' ? escaped(String(part)) : 'markup' in part ? part.markup : part.map((p) => p.markup).join(''))
export const html = (texts: TemplateStringsArray, ...parts: readonly Part[]): Html => ({ markup: texts.map((text, i) => text + shown(parts[i])).join('') })

const style = `
:root { color-scheme: light dark; --ink: #1d232b; --soft: #5b6673; --line: #d5dae0; --ground: #f5f6f8; --sheet: #fff; --main: #1f5fbf; --bad: #a3241c }
@media (prefers-color-scheme: dark) { :root { --ink: #e8ebef; --soft: #a2adb9; --line: #3a424c; --ground: #14181d; --sheet: #1d232a; --main: #6ea3f0; --bad: #f0968f } }
* { box-sizing: border-box } body { margin: 0; min-height: 100vh; display: grid; place-items: center; padding: 24px; background: var(--ground); color: var(--ink); font: 16px/1.5 system-ui, sans-serif }
main { width: 100%; max-width: 440px; background: var(--sheet); border: 1px solid var(--line); border-radius: 12px; padding: 28px } h1 { margin: 0 0 12px; font-size: 22px; line-height: 1.25 }
p { margin: 0 0 14px } small, .soft { color: var(--soft); font-size: 14px } .bad { color: var(--bad) } label { display: block; margin: 0 0 14px; font-size: 14px }
input { display: block; width: 100%; margin-top: 4px; padding: 10px 12px; font: inherit; color: inherit; background: transparent; border: 1px solid var(--line); border-radius: 8px }
button, .press { display: block; width: 100%; margin: 0 0 10px; padding: 11px 14px; font: inherit; text-align: center; text-decoration: none; cursor: pointer; color: var(--ink); background: transparent; border: 1px solid var(--line); border-radius: 8px }
.main { color: var(--sheet); background: var(--main); border-color: var(--main) } ul { margin: 0 0 14px; padding-left: 20px } :focus-visible { outline: 3px solid var(--main); outline-offset: 2px }`
const styleHash = (): string => createHash('sha256').update(style).digest('base64')

export const inWords = (at: Date): string => new Intl.DateTimeFormat('en-GB', { timeZone: 'UTC', day: 'numeric', month: 'long', year: 'numeric' }).format(at)
export const hidden = (values: Readonly<Record<string, string>>): readonly Html[] => Object.entries(values).map(([name, value]) => html`<input type="hidden" name="${name}" value="${value}">`)
export function page(c: Context, title: string, body: Html, options: { readonly status?: 200 | 400 | 403 | 404 | 429; readonly goesTo?: string } = {}): Response {
  c.header('content-security-policy', `default-src 'none'; style-src 'sha256-${styleHash()}'; form-action 'self'${options.goesTo === undefined ? '' : ` ${options.goesTo}`}; frame-ancestors 'none'; base-uri 'none'`)
  return c.html(`<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>${escaped(title)}</title><style>${style}</style></head><body><main>${html`<h1>${title}</h1>${body}`.markup}</main></body></html>`, options.status ?? 200)
}
