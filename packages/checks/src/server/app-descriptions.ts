import { execFile } from 'node:child_process'
import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { createServer } from 'node:https'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { getCACertificates, setDefaultCACertificates } from 'node:tls'
import { promisify } from 'node:util'

export interface Answering { readonly status?: number; readonly type?: string; readonly body: string; readonly goesTo?: string }
export interface AppWebsite { readonly host: string; readonly answer: (path: string, its: Answering) => void; readonly asked: () => number; readonly close: () => Promise<void> }
export async function appWebsite(): Promise<AppWebsite> {
  const folder = await mkdtemp(join(tmpdir(), 'app-website-')), [keyFile, certFile] = [join(folder, 'key.pem'), join(folder, 'cert.pem')]
  await promisify(execFile)('openssl', ['req', '-x509', '-newkey', 'rsa:2048', '-nodes', '-keyout', keyFile, '-out', certFile, '-days', '2', '-subj', '/CN=localhost', '-addext', 'subjectAltName=DNS:localhost'])
  const [key, cert] = [await readFile(keyFile, 'utf8'), await readFile(certFile, 'utf8')], answers = new Map<string, Answering>(), counted = { asked: 0 }
  await rm(folder, { recursive: true })
  setDefaultCACertificates([...getCACertificates('default'), cert])
  const server = createServer({ key, cert }, (asked, answer) => {
    counted.asked++
    const its = answers.get(asked.url ?? '') ?? { status: 404, body: '' }
    answer.writeHead(its.status ?? 200, { 'content-type': its.type ?? 'application/json', ...(its.goesTo === undefined ? {} : { location: its.goesTo }) })
    answer.end(its.body)
  })
  await new Promise<void>((done) => { server.listen(0, 'localhost', done) })
  const at = server.address()
  if (typeof at !== 'object' || at === null) throw new Error('The website has no port')
  return { host: `localhost:${at.port}`, answer: (path, its) => { answers.set(path, its) }, asked: () => counted.asked, close: async () => { server.closeAllConnections(); await new Promise<void>((done) => { server.close(() => { done() }) }) } }
}
