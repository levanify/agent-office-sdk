import { readFile } from 'node:fs/promises'
import { createServer, type IncomingMessage, type ServerResponse } from 'node:http'
import { basename, extname, join } from 'node:path'
import { text } from 'node:stream/consumers'
import { Asked, ExampleAgent } from './example-agent.ts'
import { ExamplePeople, type OfficeKey, type Person } from './example-people.ts'
import { isMissing } from './run.ts'

export interface ExampleChat { readonly office: string; readonly key: OfficeKey; readonly port: number; readonly folder: string; readonly person: Person; readonly pause?: () => Promise<void>; readonly report: (error: unknown) => void }
const kinds: Readonly<Record<string, string>> = { '.js': 'text/javascript', '.css': 'text/css', '.wasm': 'application/wasm' }
const rulesFor = (office: string): string => `default-src 'self'; script-src 'self' 'wasm-unsafe-eval'; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:; connect-src 'self' ${office} ${office.replace(/^http/, 'ws')}; worker-src 'self' blob:; frame-src blob:; object-src 'none'; base-uri 'none'; frame-ancestors 'none'`

export async function startExampleChat({ office, key, port, folder, person, pause = () => Promise.resolve(), report }: ExampleChat): Promise<{ readonly address: string; readonly close: () => Promise<void> }> {
  const people = new ExamplePeople(office, key)
  const page = async (response: ServerResponse): Promise<void> => {
    const html = (await readFile(join(folder, 'chat.html'), 'utf8')).replace('<head>', `<head><meta name="office-server" content="${office}">`)
    response.writeHead(200, { 'content-type': 'text/html', 'content-security-policy': rulesFor(office), 'cache-control': 'no-cache' }).end(html)
  }
  const chat = async (request: IncomingMessage, response: ServerResponse): Promise<void> => {
    const asked = Asked.parse(JSON.parse(await text(request))), door = await people.agentOf(person)
    response.writeHead(200, { 'content-type': 'application/x-ndjson', 'cache-control': 'no-store' })
    await new ExampleAgent(door, (line) => { response.write(`${JSON.stringify(line)}\n`) }, pause).answer(asked).catch((error: unknown) => { people.forgetAgentOf(person); throw error })
    response.end()
  }
  const answer = async (request: IncomingMessage, response: ServerResponse): Promise<void> => {
    const { pathname } = new URL(request.url ?? '/', 'http://localhost'), own = request.method === 'POST' && (request.headers.origin === undefined || new URL(request.headers.origin).host === request.headers.host)
    if (own && pathname === '/office-token') response.writeHead(200, { 'content-type': 'text/plain', 'cache-control': 'no-store' }).end(await people.tokenFor(person))
    else if (own && pathname === '/chat') await chat(request, response)
    else if (request.method === 'GET' && pathname === '/') await page(response)
    else if (request.method === 'GET' && pathname.startsWith('/assets/')) response.writeHead(200, { 'content-type': kinds[extname(pathname)] ?? 'application/octet-stream' }).end(await readFile(join(folder, 'assets', basename(pathname))))
    else response.writeHead(404).end()
  }
  const server = createServer((request, response) => {
    answer(request, response).catch((error: unknown) => {
      if (response.headersSent) { report(error); response.destroy(); return }
      if (isMissing(error)) { response.writeHead(404).end(); return }
      report(error)
      response.writeHead(500).end()
    })
  })
  await new Promise<void>((go, fail) => { server.once('error', fail); server.listen(port, '127.0.0.1', go) })
  const at = server.address()
  return { address: `http://localhost:${typeof at === 'object' && at !== null ? at.port : port}`, close: () => new Promise((done) => { server.close(() => { done() }); server.closeAllConnections() }) }
}
