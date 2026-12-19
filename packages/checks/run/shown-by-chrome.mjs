export async function shownWhile(page, go) {
  const line = await page.context().newCDPSession(page), frames = new Map(), over = new Promise((done) => { line.once('Tracing.tracingComplete', done) })
  line.on('Tracing.dataCollected', ({ value }) => { for (const { name, ph, args } of value) if (name === 'PipelineReporter' && ph === 'b' && args.frame_reporter !== undefined) { const { state, frame_sequence: n, frame_source: from } = args.frame_reporter; if (state.startsWith('STATE_PRESENTED') || state === 'STATE_DROPPED') frames.set(`${from}:${n}`, state) } })
  await line.send('Tracing.start', { transferMode: 'ReportEvents', traceConfig: { includedCategories: ['disabled-by-default-devtools.timeline.frame'] } })
  const value = await go()
  await line.send('Tracing.end')
  await over
  await line.detach()
  const states = [...frames.values()], dropped = states.filter((state) => state === 'STATE_DROPPED').length
  return { value, shown: states.length - dropped, dropped }
}

export async function picturesWhile(page, go) {
  const line = await page.context().newCDPSession(page), pictures = []
  line.on('Page.screencastFrame', ({ data, sessionId }) => { pictures.push(data); line.send('Page.screencastFrameAck', { sessionId }).catch(() => undefined) })
  await line.send('Page.startScreencast', { format: 'png', everyNthFrame: 1 })
  await go()
  await page.waitForTimeout(300)
  await line.send('Page.stopScreencast')
  await line.detach()
  return pictures
}
