export const chatHost = `<!doctype html><html lang="en"><head><meta charset="utf-8"><title>A chat app</title><style>
body { margin: 0; padding: 12px; font: 15px system-ui; background: #e9e9ee } body.dark { background: #16181c } iframe { display: block; width: 100%; height: 60px; border: 0; border-radius: 10px }
</style></head><body><iframe id="view" title="The file" sandbox="allow-scripts"></iframe><script>
globalThis.host = { heard: [], sizes: [], opened: [], answers: [] }
globalThis.show = ({ html, capabilities, context, input, result, cancelled }) => {
  const frame = document.getElementById('view'), rules = "default-src 'none'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; connect-src 'self'; img-src 'self' data:; font-src 'self'; media-src 'self' data:; frame-src 'none'; object-src 'none'; base-uri 'self'"
  document.body.className = context.theme
  const send = (message) => frame.contentWindow.postMessage({ jsonrpc: '2.0', ...message }, '*')
  globalThis.tell = send
  addEventListener('message', async ({ source, data }) => {
    if (source !== frame.contentWindow) return
    const answer = (reply) => send({ id: data.id, result: reply }), no = (message) => send({ id: data.id, error: { code: -32000, message } })
    if (data.method === undefined) { host.answers.push(data.id); return }
    host.heard.push(data.method)
    if (data.method === 'ui/initialize') answer({ protocolVersion: '2026-01-26', hostInfo: { name: 'a-chat-app', version: '1' }, hostCapabilities: capabilities, hostContext: context })
    if (data.method === 'ui/notifications/initialized') { send({ method: 'ui/notifications/tool-input', params: { arguments: input } }); send(cancelled ? { method: 'ui/notifications/tool-cancelled', params: { reason: 'The person stopped it' } } : { method: 'ui/notifications/tool-result', params: result }) }
    if (data.method === 'ui/notifications/size-changed') { host.sizes.push(data.params); if (!context.containerDimensions?.height) frame.style.height = data.params.height + 'px' }
    if (data.method === 'tools/call') { if (capabilities.serverTools) answer(await callServer(data.params)); else no('Not supported') }
    if (data.method === 'ui/open-link') { if (capabilities.openLinks) { host.opened.push(data.params.url); answer({}) } else no('Not supported') }
  })
  if (context.containerDimensions?.height) frame.style.height = context.containerDimensions.height + 'px'
  frame.srcdoc = html.replace('<head>', '<head><meta http-equiv="Content-Security-Policy" content="' + rules + '">')
}
</script></body></html>`
