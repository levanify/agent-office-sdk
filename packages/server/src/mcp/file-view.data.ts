export const fileViewAddress = 'ui://office/file.html'
export const fileViewType = 'text/html;profile=mcp-app'
export const fileView = `<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>Agent Office</title><style>
:root { color-scheme: light dark; --ink: var(--color-text-primary, light-dark(#1d232b, #e8ebef)); --soft: var(--color-text-secondary, light-dark(#5b6673, #a2adb9)); --line: var(--color-border-primary, light-dark(#d5dae0, #3a424c)); --sheet: var(--color-background-primary, light-dark(#fff, #1d232a)) }
* { box-sizing: border-box } body { margin: 0; color: var(--ink); background: var(--sheet); font: 15px/1.45 var(--font-sans, system-ui, sans-serif) }
header { display: flex; gap: 8px; align-items: center; padding: 10px 12px; border-bottom: 1px solid var(--line) } h1 { flex: 1; margin: 0; font-size: 15px; font-weight: 600; overflow: hidden; text-overflow: ellipsis; white-space: nowrap }
button { font: inherit; color: inherit; background: transparent; border: 1px solid var(--line); border-radius: 8px; padding: 6px 12px; cursor: pointer } button:disabled { opacity: .45; cursor: default } :focus-visible { outline: 2px solid currentColor; outline-offset: 2px }
main { padding: 12px } img { display: block; width: 100%; height: auto; border: 1px solid var(--line); background: #fff } .wide { overflow-x: auto } table { border-collapse: collapse; font-size: 13px } td { border: 1px solid var(--line); padding: 3px 8px; white-space: nowrap } p { margin: 0 0 8px } .soft { color: var(--soft) }
</style></head><body><header><h1 id="title">Agent Office</h1><button id="before" aria-label="Page before" disabled>&#8249;</button><button id="after" aria-label="Page after" disabled>&#8250;</button><button id="open" disabled>Open</button></header><main id="shown" aria-live="polite"><p class="soft">Opening the file</p></main><script>
(() => {
  const at = (id) => document.getElementById(id), shown = at('shown'), waiting = new Map(), pages = [undefined]
  let number = 0, file, place, url, page = 0, round = 0
  const send = (message) => parent.postMessage({ jsonrpc: '2.0', ...message }, '*')
  const ask = (method, params) => new Promise((resolve, reject) => { const id = ++number; waiting.set(id, { resolve, reject }); send({ id, method, params }) })
  const line = (text, look) => { const p = document.createElement('p'); p.textContent = text; if (look) p.className = look; return p }
  const read = async (what, more) => { const reply = await ask('tools/call', { name: 'fetch', arguments: { id: file, what, ...(place ? { place } : {}), ...more } }); if (reply.isError || !reply.structuredContent) throw new Error(reply.structuredContent?.error?.message ?? 'This cannot be shown here'); return reply.structuredContent }
  const textOf = (cell) => cell.state === 'empty' ? '' : String(cell.shown ?? cell.value ?? cell.lastKnown ?? cell.error ?? '')
  const inWords = async () => {
    const reply = await read('content', { limit: 100 }), parts = []
    if (reply.cells) { const box = document.createElement('div'), table = document.createElement('table'); box.className = 'wide'; for (const row of reply.cells) { const tr = table.insertRow(); for (const cell of row) tr.insertCell().textContent = textOf(cell) } box.append(table); parts.push(box) }
    for (const { text } of reply.text ?? []) parts.push(line(text))
    if (reply.next) parts.push(line('There is more. Open the file to see all of it.', 'soft'))
    at('title').textContent = reply.title ?? ''; shown.replaceChildren(...(parts.length ? parts : [line('This file is empty', 'soft')]))
  }
  const draw = async () => {
    const mine = ++round
    try {
      const reply = await read('picture', pages[page] ? { after: pages[page] } : {})
      if (mine !== round) return
      const img = new Image(); img.alt = (reply.title ?? 'The file') + ', page ' + (page + 1); img.onload = sized; img.src = 'data:image/png;base64,' + reply.picture
      at('title').textContent = reply.title ?? ''; pages[page + 1] = reply.next
      shown.replaceChildren(img, ...(reply.notExact?.length ? [line('Not shown exactly: ' + reply.notExact.join(', '), 'soft')] : []))
    } catch (first) { if (mine === round) await inWords().catch((error) => shown.replaceChildren(line(error.message))) }
    at('before').disabled = page === 0; at('after').disabled = !pages[page + 1]; sized()
  }
  const sized = () => send({ method: 'ui/notifications/size-changed', params: { width: document.documentElement.scrollWidth, height: document.documentElement.scrollHeight } })
  const take = (context) => { for (const [name, value] of Object.entries(context?.styles?.variables ?? {})) if (value) document.documentElement.style.setProperty(name, value); if (context?.theme) document.documentElement.style.colorScheme = context.theme }
  at('before').onclick = () => { page--; draw() }; at('after').onclick = () => { page++; draw() }; at('open').onclick = () => ask('ui/open-link', { url }).catch(() => shown.prepend(line(url)))
  addEventListener('message', (event) => {
    const message = event.data
    if (event.source !== parent || message?.jsonrpc !== '2.0') return
    const its = message.method === undefined ? waiting.get(message.id) : undefined
    if (its) { waiting.delete(message.id); if (message.error) its.reject(new Error(message.error.message)); else its.resolve(message.result) }
    if (message.method === 'ui/notifications/tool-input') { file = message.params?.arguments?.id; place = message.params?.arguments?.place }
    if (message.method === 'ui/notifications/tool-result') {
      const result = message.params ?? {}; url = result.structuredContent?.url; at('open').disabled = !url
      if (result.isError || !file) shown.replaceChildren(line(result.structuredContent?.error?.message ?? 'This file cannot be shown')); else if (String(file).startsWith('a_')) draw(); else shown.replaceChildren(line('This is a folder. Open it to see what is inside.'))
      sized()
    }
    if (message.method === 'ui/notifications/host-context-changed') take(message.params)
    if (message.method === 'ui/resource-teardown' || message.method === 'ping') send({ id: message.id, result: {} })
  })
  ask('ui/initialize', { protocolVersion: '2026-01-26', appInfo: { name: 'agent-office', version: '1' }, appCapabilities: {} }).then((result) => { take(result?.hostContext); send({ method: 'ui/notifications/initialized', params: {} }) }).catch(() => undefined)
})()
</script></body></html>`
