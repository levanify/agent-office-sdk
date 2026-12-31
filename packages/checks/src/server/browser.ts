import { Buffer } from 'node:buffer'
import { Schema } from 'effect'

export interface Page {
  readonly status: number
  readonly text: string
  readonly headers: Headers
  readonly json: unknown
}
export class Browser {
  readonly origin: string
  readonly #cookies = new Map<string, string>()
  readonly #always: Readonly<Record<string, string>>
  constructor(origin: string, always: Readonly<Record<string, string>> = {}) {
    this.origin = origin
    this.#always = always
  }
  get cookies(): ReadonlyMap<string, string> {
    return this.#cookies
  }
  async send(
    method: string,
    path: string,
    body?: unknown,
    headers: Readonly<Record<string, string>> = {},
  ): Promise<Page> {
    const isForm = body instanceof URLSearchParams,
      isBytes = body instanceof Uint8Array
    const answer = await fetch(new URL(path, this.origin), {
      method,
      redirect: 'manual',
      headers: {
        ...(method === 'GET' ? {} : { origin: this.origin }),
        ...(body === undefined || isForm
          ? {}
          : { 'content-type': isBytes ? 'application/octet-stream' : 'application/json' }),
        ...(this.#cookies.size === 0 ? {} : { cookie: [...this.#cookies].map(([n, v]) => `${n}=${v}`).join('; ') }),
        ...this.#always,
        ...headers,
      },
      ...(body === undefined ? {} : { body: isForm ? body : isBytes ? Buffer.from(body) : JSON.stringify(body) }),
    })
    for (const line of answer.headers.getSetCookie()) {
      const [pair = ''] = line.split(';'),
        at = pair.indexOf('='),
        value = pair.slice(at + 1)
      if (value === '') this.#cookies.delete(pair.slice(0, at))
      else this.#cookies.set(pair.slice(0, at), value)
    }
    const text = await answer.text()
    return {
      status: answer.status,
      text,
      headers: answer.headers,
      json: (answer.headers.get('content-type') ?? '').startsWith('application/json') ? jsonFrom(text) : undefined,
    }
  }
  get(path: string, headers?: Readonly<Record<string, string>>): Promise<Page> {
    return this.send('GET', path, undefined, headers)
  }
  post(path: string, body: unknown, headers?: Readonly<Record<string, string>>): Promise<Page> {
    return this.send('POST', path, body, headers)
  }
  submit(page: Page, button: string, more: Readonly<Record<string, string>> = {}): Promise<Page> {
    const form = [...page.text.matchAll(/<form[^>]*action="([^"]*)"[^>]*>(.*?)<\/form>/gs)].find((f) =>
        f[2]?.includes(button),
      ),
      inside = form?.[2] ?? ''
    if (form === undefined)
      throw new Error(`There is no button "${button}" on this page: ${page.text.slice(page.text.indexOf('<main>'))}`)
    const fields = [...inside.matchAll(/<input type="hidden" name="([^"]*)" value="([^"]*)">/g)].map(
        (m): [string, string] => [m[1] ?? '', plain(m[2] ?? '')],
      ),
      pressed = [...inside.matchAll(/<button([^>]*)>([^<]*)<\/button>/g)].find((b) => b[2] === button)?.[1] ?? ''
    const name = /name="([^"]*)"/.exec(pressed)?.[1],
      value = /value="([^"]*)"/.exec(pressed)?.[1]
    return this.post(
      plain(form[1] ?? ''),
      new URLSearchParams([
        ...fields,
        ...Object.entries(more),
        ...(name === undefined ? [] : [[name, plain(value ?? '')]]),
      ]),
    )
  }
}
const plain = (text: string): string =>
  text.replace(/&#(\d+);/g, (_all, code: string) => String.fromCharCode(Number(code)))
const jsonFrom = (text: string): unknown => Schema.decodeUnknownSync(Schema.Unknown)(JSON.parse(text))
