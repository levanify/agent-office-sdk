import { once } from 'node:events'
import { createServer } from 'node:http'
import { buffer } from 'node:stream/consumers'

export interface SmallService {
  readonly port: number
  readonly origin: string
  readonly stop: () => Promise<void>
}
export async function smallService(answer: (request: Request) => Response | Promise<Response>): Promise<SmallService> {
  const server = createServer((incoming, outgoing) => {
    const replies = async (): Promise<void> => {
      const { method = 'GET', url = '/', headers } = incoming,
        body = new Uint8Array(await buffer(incoming)),
        given = Object.entries(headers).flatMap(([name, value]): [string, string][] =>
          typeof value === 'string' ? [[name, value]] : [],
        ),
        request = new Request(`http://${headers.host ?? 'localhost'}${url}`, {
          method,
          headers: new Headers(given),
          ...(method === 'GET' || method === 'HEAD' ? {} : { body }),
        }),
        said = await answer(request)
      outgoing.writeHead(said.status, Object.fromEntries(said.headers)).end(new Uint8Array(await said.arrayBuffer()))
    }
    void replies()
  })
  server.listen(0, '127.0.0.1')
  await once(server, 'listening')
  const at = server.address()
  if (at === null || typeof at === 'string') throw new Error('The service has no port')
  return {
    port: at.port,
    origin: `http://127.0.0.1:${at.port}`,
    stop: async () => {
      const closed = once(server, 'close')
      server.close()
      server.closeAllConnections()
      await closed
    },
  }
}
