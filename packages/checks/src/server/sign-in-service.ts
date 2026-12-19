import { createHash, createSign, generateKeyPairSync, randomUUID, type KeyObject } from 'node:crypto'
import { createServer, type Server } from 'node:http'

export interface Somebody { readonly sub: string; readonly email: string; readonly email_verified: boolean; readonly name: string }
interface Asked { readonly nonce: string; readonly challenge: string; readonly redirect: string; readonly who: Somebody }
export type Spoils = Readonly<Record<string, unknown>> & { readonly otherKey?: boolean }

const coded = (value: unknown): string => Buffer.from(JSON.stringify(value)).toString('base64url')
export class SignInService {
  readonly #server: Server
  readonly #codes = new Map<string, Asked>()
  readonly #keys = generateKeyPairSync('rsa', { modulusLength: 2048 })
  readonly #others = generateKeyPairSync('rsa', { modulusLength: 2048 })
  #who: Somebody = { sub: '1', email: 'x@acme.test', email_verified: true, name: 'X' }
  #spoils: Spoils = {}
  #issuer = ''
  #isSilent = false
  constructor() {
    this.#server = createServer((request, response) => {
      const url = new URL(request.url ?? '/', this.issuer), parts: Buffer[] = []
      request.on('data', (part: Buffer) => { parts.push(part) })
      request.on('end', () => {
        if (this.#isSilent) return
        const { status, body, location } = this.#answer(url, new URLSearchParams(Buffer.concat(parts).toString('utf8')))
        response.writeHead(status, { 'content-type': 'application/json', ...(location === undefined ? {} : { location }) }).end(JSON.stringify(body ?? {}))
      })
    })
  }
  get issuer(): string { return this.#issuer }
  isUsedBy(who: Somebody): void { this.#who = who }
  saysNothing(isSilent: boolean): void { this.#isSilent = isSilent }
  spoil(spoils: Spoils): void { this.#spoils = spoils }
  async start(): Promise<void> {
    await new Promise<void>((go) => { this.#server.listen(0, '127.0.0.1', go) })
    const at = this.#server.address()
    this.#issuer = `http://127.0.0.1:${typeof at === 'object' && at !== null ? at.port : 0}`
  }
  async stop(): Promise<void> { await new Promise<void>((go) => { this.#server.close(() => { go() }); this.#server.closeAllConnections() }) }
  #answer(url: URL, form: URLSearchParams): { readonly status: number; readonly body?: unknown; readonly location?: string } {
    const of = (name: string): string => url.searchParams.get(name) ?? ''
    if (url.pathname === '/.well-known/openid-configuration') return { status: 200, body: { issuer: this.issuer, authorization_endpoint: `${this.issuer}/authorize`, token_endpoint: `${this.issuer}/token`, jwks_uri: `${this.issuer}/keys` } }
    if (url.pathname === '/keys') return { status: 200, body: { keys: [{ ...this.#keys.publicKey.export({ format: 'jwk' }), kid: 'k1', alg: 'RS256', use: 'sig' }] } }
    if (url.pathname === '/authorize') {
      const code = randomUUID()
      this.#codes.set(code, { nonce: of('nonce'), challenge: of('code_challenge'), redirect: of('redirect_uri'), who: this.#who })
      return { status: 302, location: `${of('redirect_uri')}?${new URLSearchParams({ code, state: of('state') }).toString()}` }
    }
    const asked = this.#codes.get(form.get('code') ?? '')
    if (url.pathname !== '/token' || asked === undefined || form.get('redirect_uri') !== asked.redirect || createHash('sha256').update(form.get('code_verifier') ?? '').digest('base64url') !== asked.challenge) return { status: 400, body: { error: 'invalid_grant' } }
    const now = Math.floor(Date.now() / 1000), { otherKey, ...claims } = this.#spoils
    return { status: 200, body: { access_token: 'x', token_type: 'Bearer', id_token: signed({ iss: this.issuer, aud: 'office', iat: now, exp: now + 300, nonce: asked.nonce, ...asked.who, ...claims }, otherKey === true ? this.#others.privateKey : this.#keys.privateKey) } }
  }
}
function signed(claims: unknown, key: KeyObject): string {
  const text = `${coded({ alg: 'RS256', kid: 'k1', typ: 'JWT' })}.${coded(claims)}`
  return `${text}.${createSign('RSA-SHA256').update(text).sign(key).toString('base64url')}`
}
