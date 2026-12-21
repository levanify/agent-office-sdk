import { once } from 'node:events'
import { build, preview } from 'vite'
import { fileURLToPath } from 'node:url'

export async function start() {
  const root = fileURLToPath(new URL('.', import.meta.url))
  await build({ root, logLevel: 'error', build: { target: 'esnext' } })
  const server = await preview({ root, logLevel: 'error', preview: { host: '127.0.0.1', port: 0 } })
  const address = server.resolvedUrls?.local[0]
  if (address === undefined) {
    await server.close()
    throw Error('Missing Vite preview address')
  }
  return { address, close: () => server.close() }
}

const live = await start()
try {
  const end = once(process.stdin, 'end')
  process.stdin.resume()
  process.stdout.write(live.address + '\n')
  await end
} finally {
  await live.close()
}
