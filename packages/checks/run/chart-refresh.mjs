import { equal, ok } from 'node:assert/strict'
import { Schema } from 'effect'
import { Address, ArtifactId, isRefusal } from '@office/core'
import { deck, emptyDeck, readDeck, writeDeck } from '@office/deck'
import { openChart, shelfContext } from '@office/draw'
import { emptyWorkbook, sheet, valueAt } from '@office/sheet'

const edit = (kind, target, name, input, context) => {
  const prepared = kind.listed(name).prepare(target, input, context)
  if (isRefusal(prepared)) throw new Error(name + ' ' + prepared.message)
  const done = prepared.run(target)
  if (isRefusal(done)) throw new Error(name + ' ' + done.message)
}
const artifactId = Schema.decodeUnknownSync(ArtifactId),
  addressIn = Schema.decodeUnknownSync(Address)
const elapsed = (start) => Math.round((performance.now() - start) * 10) / 10
const group = {
  name: 'Markets',
  ids: 'Sheet1!A1:A3',
  x: 'Sheet1!B1:B3',
  y: 'Sheet1!C1:C3',
  size: 'Sheet1!D1:D3',
  texts: 'Sheet1!E1:E3',
}
for (const count of [1, 10, 100]) {
  for (const shared of [true, false]) {
    const books = new Map(),
      file = emptyDeck('Refresh'),
      firstHeap = process.memoryUsage().heapUsed
    let reads = 0,
      bytes = 0,
      revision = 1
    const context = shelfContext((id, address) => {
      const cells = valueAt(books.get(id), address)
      ok(cells)
      reads++
      bytes += Buffer.byteLength(JSON.stringify(cells))
      return { ...cells, artifact: artifactId(id), address: addressIn(address), revision }
    })
    const change = (book, size) =>
      edit(
        sheet,
        book,
        'setCells',
        {
          at: 'Sheet1!A1',
          values: [
            ['a', 1, 2, size, 'East'],
            ['b', 2, 3, 4, 'West'],
            ['c', 3, 4, 5, 'North'],
          ],
        },
        context,
      )
    for (let i = 1; i <= count; i++) {
      const artifact = 'a_market' + (shared ? 1 : i)
      if (!books.has(artifact)) {
        const book = emptyWorkbook('Markets')
        change(book, 3)
        books.set(artifact, book)
      }
      edit(deck, file, 'addSlide', { layout: 'Blank', where: 'end' }, context)
      edit(
        deck,
        file,
        'addChart',
        { on: 'Slide ' + i, kind: 'bubble', name: 'Markets', data: { artifact, points: [group] } },
        context,
      )
    }
    const changed = performance.now()
    for (const book of books.values()) change(book, 19)
    revision++
    const changeMs = elapsed(changed)
    reads = 0
    bytes = 0
    const update = performance.now()
    edit(deck, file, 'updateLinks', { links: 'all' }, context)
    const refreshMs = elapsed(update),
      save = performance.now()
    const saved = writeDeck(file).bytes
    const exportMs = elapsed(save),
      read = performance.now(),
      reopened = readDeck(saved).deck
    for (let i = 1; i <= count; i++) {
      const at = reopened.charts.find('Slide ' + i + '/Markets')
      if (isRefusal(at)) throw new Error(at.message)
      const result = openChart(reopened.charts.files(at))
      equal(result.kind, 'editable')
      equal(result.chart.spec.plot.series[0].size.values[0], 19)
    }
    console.log(
      JSON.stringify({
        count,
        sources: books.size,
        shared,
        reads,
        bytes,
        changeMs,
        refreshMs,
        exportMs,
        reopenAndVerifyMs: elapsed(read),
        pptxBytes: saved.length,
        heapChange: process.memoryUsage().heapUsed - firstHeap,
      }),
    )
  }
}
