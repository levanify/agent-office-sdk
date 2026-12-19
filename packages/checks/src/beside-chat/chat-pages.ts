export const hostPage = (sandbox: string): string => `<!doctype html><html lang="en"><head><meta charset="utf-8"><title>A chat app</title><link rel="icon" href="data:,"><style>
body { margin: 0; padding: 12px; background: #eceef2 } body.dark { background: #101216 } iframe { display: block; width: 100%; height: 60px; border: 0; border-radius: 12px; box-shadow: 0 0 0 1px rgb(128 128 128 / 25%) } body.full { padding: 0 } body.full iframe { height: 100vh !important; border-radius: 0 }
</style></head><body><iframe id="outer" title="Sandbox" sandbox="allow-scripts allow-same-origin allow-forms"></iframe><script>
const outer = document.getElementById('outer')
addEventListener('message', ({ source, origin, data }) => { if (source === outer.contentWindow && origin === ${JSON.stringify(sandbox)}) hears(JSON.stringify(data)) })
globalThis.tell = (message) => outer.contentWindow.postMessage(message, ${JSON.stringify(sandbox)})
globalThis.begin = () => { outer.src = ${JSON.stringify(`${sandbox}/sandbox.html`)} }
</script></body></html>`

export const sandboxPage = (host: string): string => `<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="color-scheme" content="light dark"><title>Sandbox</title><style>html, body { margin: 0; width: 100%; height: 100vh; overflow: hidden; background: transparent } iframe { display: block; width: 100%; height: 100%; border: 0; color-scheme: inherit }</style></head><body><script>
const inner = document.createElement('iframe')
inner.setAttribute('sandbox', 'allow-scripts allow-same-origin allow-forms')
inner.title = 'The file'
document.body.append(inner)
addEventListener('message', ({ source, origin, data }) => {
  if (source === parent && origin === ${JSON.stringify(host)}) {
    if (data.method === 'ui/notifications/sandbox-resource-ready') { const page = inner.contentDocument; page.open(); page.write(data.params.html); page.close() } else inner.contentWindow.postMessage(data, '*')
  } else if (source === inner.contentWindow && !String(data?.method).startsWith('ui/notifications/sandbox-')) parent.postMessage(data, ${JSON.stringify(host)})
})
parent.postMessage({ jsonrpc: '2.0', method: 'ui/notifications/sandbox-proxy-ready', params: {} }, ${JSON.stringify(host)})
</script></body></html>`

export const strictest = "default-src 'none'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; img-src 'self' data:; font-src 'self'; media-src 'self' data:; connect-src 'none'; frame-src 'none'; object-src 'none'; base-uri 'self'"
